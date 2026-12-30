@echo off
REM گیرنده استقرار خودکار مغایرت‌گیر
REM همین رمز را در تنظیمات Webhook گیت‌هاب هم وارد کنید:
REM   GitHub repo > Settings > Webhooks > Add webhook > Secret
set DEPLOY_SECRET=CHANGE_ME_STRONG_SECRET
cd /d "%~dp0.."
REM اگر pythonw پیدا نشد، به جای pythonw از python استفاده کنید (پنجره ترمینال باز می‌ماند)
pythonw deploy\deploy_receiver.py
