# MHmachine — Clinical Lab Data Studio

اپلیکیشن دسکتاپ استخراج و ثبت نتایج آزمایشگاهی (SPEP / UPEP / Immunology / Interpretation) از گزارش‌های PDF به فایل اکسل بیماران، با ممیزی سه‌مرحله‌ای خوانش و ثبت ردپای کامل (Traceability).

## اجرا به‌صورت دسکتاپ

### روش ۱ — فایل آمادهٔ `.exe` (ویندوز)

1. به تب [Actions](https://github.com/soot2017-hash/MHmachine/actions) بروید
2. آخرین اجرای موفق **Build Desktop App** را باز کنید
3. از بخش **Artifacts** فایل `MHmachine-Windows` را دانلود کنید
4. `MHmachine.exe` را اجرا کنید (نیازی به نصب پایتون ندارد)

> نکته: برای خواندن صفحات اسکن‌شده، نصب [Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki) اختیاری است؛ بدون آن، صفحات متنی عادی به‌خوبی پردازش می‌شوند.

### روش ۲ — اجرا از سورس

```bash
pip install -r requirements.txt
python indigo_lab_machine.py
```

پایتون ۳.۱۰ یا جدیدتر لازم است. (ماژول‌های `paddleocr` و `pytesseract` اختیاری هستند و فقط برای OCR صفحات اسکن‌شده به‌کار می‌روند.)

## ساخت `.exe` به‌صورت دستی

```bash
pip install -r requirements.txt pyinstaller
pyinstaller --onefile --windowed --name MHmachine indigo_lab_machine.py
```

خروجی: `dist/MHmachine.exe`

## ساخت خودکار

هر پوش به `main`، بیلد ویندوز را در GitHub Actions اجرا و `MHmachine.exe` را به‌عنوان Artifact منتشر می‌کند.

## خروجی‌ها

خروجی‌های برنامه در پوشهٔ `outputs` کنار فایل برنامه ذخیره می‌شوند: Excel (.xlsx)، PDF، Word (.docx)، CSV و Text. خروجی Excel شامل سه شیت است: `Patients_Result`، `Traceability` و `Audit_Review`.
