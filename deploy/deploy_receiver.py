#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""گیرندهٔ استقرار خودکار مغایرت‌گیر (Windows/Linux).

بعد از هر push به شاخهٔ main در گیت‌هاب:
  1) وب‌هوک گیت‌هاب به POST /deploy این گیرنده می‌رسد (با امضای HMAC چک می‌شود)،
  2) یا به‌صورت خودکار هر چند ثانیه/دقیقه یک بار origin/main چک می‌شود،
  3) اگر تغییر بود: git pull --ff-only، نصب وابستگی‌ها (اگر requirements.txt
     عوض شده باشد) و ری‌استارت برنامه (uvicorn روی APP_PORT).

فقط از کتابخانهٔ استاندارد پایتون استفاده می‌کند. اجرا:
    python deploy/deploy_receiver.py --secret YOUR_SECRET
یا با متغیر محیطی DEPLOY_SECRET / APP_PORT / REPO_DIR / RECEIVER_POLL_SECONDS.
"""
from __future__ import annotations

import argparse
import hashlib
import hmac
import json
import os
import signal
import subprocess
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

REPO_DIR = Path(os.environ.get("REPO_DIR") or Path(__file__).resolve().parent.parent)
APP_PORT = int(os.environ.get("APP_PORT") or "8000")
LOG_FILE = REPO_DIR / "deploy.log"

_lock = threading.Lock()
_secret = ""
_app_log_handles: list = []


def log(msg: str) -> None:
    line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    print(line, flush=True)
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as fh:
            fh.write(line + "\n")
    except OSError:
        pass


def run_git(*args: str, timeout: int = 180) -> subprocess.CompletedProcess:
    return subprocess.run(["git", "-C", str(REPO_DIR), *args],
                          capture_output=True, text=True, timeout=timeout)


def git_head(rev: str = "HEAD") -> str:
    r = run_git("rev-parse", rev)
    return r.stdout.strip() if r.returncode == 0 else ""


# ---------------------------------------------------------------------------
# مدیریت پروسهٔ برنامه (uvicorn)
# ---------------------------------------------------------------------------

def listening_pids(port: int) -> list[int]:
    pids: set[int] = set()
    try:
        if os.name == "nt":
            out = subprocess.run(["netstat", "-ano", "-p", "TCP"],
                                 capture_output=True, text=True, timeout=30).stdout
            for line in out.splitlines():
                parts = line.split()
                if len(parts) >= 5 and parts[1].endswith(f":{port}") and parts[3] == "LISTENING":
                    try:
                        pids.add(int(parts[4]))
                    except ValueError:
                        pass
        else:
            out = subprocess.run(["ss", "-ltnp", f"sport = :{port}"],
                                 capture_output=True, text=True, timeout=30).stdout
            for token in out.replace(",", " ").split():
                if token.startswith("pid="):
                    try:
                        pids.add(int(token[4:]))
                    except ValueError:
                        pass
    except Exception as e:  # noqa: BLE001
        log(f"خطا در پیدا کردن پروسه روی پورت {port}: {e}")
    pids.discard(os.getpid())
    return sorted(pids)


def kill_port(port: int) -> None:
    for pid in listening_pids(port):
        try:
            if os.name == "nt":
                subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"],
                               capture_output=True, timeout=30)
            else:
                os.kill(pid, signal.SIGTERM)
            log(f"پروسهٔ قبلی (pid={pid}) روی پورت {port} متوقف شد")
        except Exception as e:  # noqa: BLE001
            log(f"توقف pid={pid} ناموفق: {e}")
    # صبر تا پورت آزاد شود
    deadline = time.time() + 8
    while listening_pids(port) and time.time() < deadline:
        time.sleep(0.4)


def start_app() -> bool:
    try:
        log_fh = open(REPO_DIR / "app.log", "ab")
        _app_log_handles.append(log_fh)
        kwargs = dict(cwd=str(REPO_DIR), stdin=subprocess.DEVNULL,
                      stdout=log_fh, stderr=subprocess.STDOUT)
        if os.name == "nt":
            kwargs["creationflags"] = (
                subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP)
        else:
            kwargs["start_new_session"] = True
        proc = subprocess.Popen(
            [sys.executable, "-m", "uvicorn", "app.main:app",
             "--host", "0.0.0.0", "--port", str(APP_PORT)], **kwargs)
        log(f"برنامه استارت شد (pid={proc.pid}, پورت {APP_PORT})")
        return True
    except Exception as e:  # noqa: BLE001
        log(f"استارت برنامه ناموفق: {e}")
        return False


def ensure_app_running() -> None:
    if not listening_pids(APP_PORT):
        log(f"روی پورت {APP_PORT} برنامه‌ای نیست؛ استارت می‌کنم…")
        start_app()
    else:
        log(f"برنامه روی پورت {APP_PORT} در حال اجراست")


def restart_app() -> None:
    kill_port(APP_PORT)
    time.sleep(0.5)
    start_app()


# ---------------------------------------------------------------------------
# استقرار: pull + وابستگی‌ها + ری‌استارت
# ---------------------------------------------------------------------------

def deploy(reason: str) -> bool:
    with _lock:
        try:
            before = git_head()
            r = run_git("fetch", "origin", "main")
            if r.returncode != 0:
                log(f"[{reason}] fetch ناموفق: {(r.stderr or r.stdout).strip()[:300]}")
                return False
            remote = git_head("origin/main")
            if not remote or remote == before:
                log(f"[{reason}] تغییری روی origin/main نیست (HEAD={before[:8]})")
                return False
            r = run_git("pull", "--ff-only", "origin", "main")
            if r.returncode != 0:
                log(f"[{reason}] pull ناموفق: {(r.stderr or r.stdout).strip()[:300]}")
                return False
            after = git_head()
            log(f"[{reason}] آپدیت شد: {before[:8]} -> {after[:8]}")
            # اگر requirements.txt عوض شده بود، وابستگی‌ها را نصب کن
            diff = run_git("diff", "--name-only", before, after)
            if diff.returncode == 0 and "requirements.txt" in diff.stdout.splitlines():
                log("requirements.txt تغییر کرده؛ نصب وابستگی‌ها…")
                pip = subprocess.run(
                    [sys.executable, "-m", "pip", "install", "-q", "-r", "requirements.txt"],
                    cwd=str(REPO_DIR), capture_output=True, text=True, timeout=900)
                if pip.returncode != 0:
                    log(f"نصب وابستگی‌ها ناموفق: {(pip.stderr or pip.stdout).strip()[-300:]}")
                    return False
                log("وابستگی‌ها نصب شدند")
            restart_app()
            log(f"[{reason}] استقرار تمام شد (HEAD={after[:8]})")
            return True
        except Exception as e:  # noqa: BLE001
            log(f"[{reason}] خطای استقرار: {e}")
            return False


def poll_loop(interval: int) -> None:
    while True:
        time.sleep(interval)
        try:
            r = run_git("fetch", "origin", "main", timeout=120)
            if r.returncode != 0:
                log(f"[poll] fetch ناموفق: {(r.stderr or r.stdout).strip()[:200]}")
                continue
            if git_head("origin/main") and git_head("origin/main") != git_head():
                deploy("polling")
        except Exception as e:  # noqa: BLE001
            log(f"[poll] خطا: {e}")


# ---------------------------------------------------------------------------
# سرور وب‌هوک
# ---------------------------------------------------------------------------

class Handler(BaseHTTPRequestHandler):
    server_version = "MoghayeratgirDeploy/1.0"

    def log_message(self, fmt, *args):  # خروجی پیش‌فرض پرحجم است؛ در لاگ خودمان می‌نویسیم
        pass

    def _send_json(self, code: int, obj) -> None:
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path.rstrip("/") in ("/health", ""):
            self._send_json(200, {"ok": True, "head": git_head()[:12],
                                  "app_port": APP_PORT, "repo_dir": str(REPO_DIR)})
        else:
            self._send_json(404, {"ok": False, "error": "not found"})

    def do_POST(self):
        if self.path.rstrip("/") != "/deploy":
            self._send_json(404, {"ok": False, "error": "not found"})
            return
        length = int(self.headers.get("Content-Length") or 0)
        body = self.rfile.read(length) if length else b""
        # بررسی امضای گیت‌هاب (X-Hub-Signature-256)
        sig = self.headers.get("X-Hub-Signature-256") or ""
        expected = "sha256=" + hmac.new(_secret.encode("utf-8"), body,
                                         hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expected):
            log("وب‌هوک با امضای نامعتبر رد شد")
            self._send_json(403, {"ok": False, "error": "invalid signature"})
            return
        event = self.headers.get("X-GitHub-Event") or ""
        try:
            payload = json.loads(body.decode("utf-8") or "{}")
        except Exception:
            payload = {}
        ref = payload.get("ref", "")
        if event != "push" or ref != "refs/heads/main":
            self._send_json(200, {"ok": True, "ignored": True, "event": event, "ref": ref})
            return
        log(f"وب‌هوک push دریافت شد (ref={ref})؛ استقرار شروع می‌شود…")
        threading.Thread(target=deploy, args=("webhook",), daemon=True).start()
        self._send_json(202, {"ok": True, "deploying": True})


def main() -> int:
    global _secret
    ap = argparse.ArgumentParser(description="گیرندهٔ استقرار خودکار مغایرت‌گیر")
    ap.add_argument("--host", default=os.environ.get("RECEIVER_HOST", "0.0.0.0"))
    ap.add_argument("--port", type=int, default=int(os.environ.get("RECEIVER_PORT") or "9010"))
    ap.add_argument("--secret", default=os.environ.get("DEPLOY_SECRET", ""),
                    help="رمز وب‌هوک (همان رمزی که در تنظیمات Webhook گیت‌هاب می‌گذارید)")
    ap.add_argument("--poll-seconds", type=int,
                    default=int(os.environ.get("RECEIVER_POLL_SECONDS") or "60"))
    ap.add_argument("--no-poll", action="store_true", help="بدون چک دوره‌ای (فقط وب‌هوک)")
    ap.add_argument("--no-autostart", action="store_true",
                    help="هنگام استارت گیرنده، برنامه را خودکار بالا نیاور")
    args = ap.parse_args()

    _secret = args.secret or ""
    if not _secret:
        print("هشدار: رمز وب‌هوک خالی است! با --secret یا DEPLOY_SECRET تنظیمش کنید.",
              file=sys.stderr)

    log("=" * 60)
    log(f"گیرندهٔ استقرار خودکار شروع شد: repo={REPO_DIR} app_port={APP_PORT} "
        f"webhook_port={args.port} poll={0 if args.no_poll else args.poll_seconds}s")
    if not REPO_DIR.exists():
        log(f"پوشهٔ ریپو پیدا نشد: {REPO_DIR}")
        return 1
    if not args.no_autostart:
        ensure_app_running()
    if not args.no_poll and args.poll_seconds > 0:
        threading.Thread(target=poll_loop, args=(args.poll_seconds,), daemon=True).start()
        log(f"چک دوره‌ای هر {args.poll_seconds} ثانیه فعال است")

    server = ThreadingHTTPServer((args.host, args.port), Handler)
    log(f"در حال گوش دادن روی {args.host}:{args.port} … (Ctrl+C برای توقف)")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        log("گیرنده متوقف شد")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
