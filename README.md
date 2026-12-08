# MHmachine — Clinical Lab Data Studio

اپلیکیشن دسکتاپ استخراج و ثبت نتایج آزمایشگاهی (SPEP / UPEP / Immunology / Interpretation) از گزارش‌های PDF به فایل اکسل بیماران، با ممیزی سه‌مرحله‌ای خوانش و ثبت ردپای کامل (Traceability).

## اجرا به‌صورت دسکتاپ

### روش ۱ — فایل آمادهٔ `.exe` (ویندوز)

1. به تب [Actions](https://github.com/soot2017-hash/MHmachine/actions) بروید
2. آخرین اجرای موفق **Build Desktop App** را باز کنید
3. از بخش **Artifacts** فایل `MHmachine-Windows` را دانلود کنید
4. `MHmachine.exe` را اجرا کنید (نیازی به نصب پایتون ندارد)

### روش ۲ — اجرا از سورس

```bash
python indigo_lab_machine.py
```

برنامه در اولین اجرا، وابستگی‌های لازم (pandas، openpyxl، pypdf، pypdfium2، rapidocr-onnxruntime، python-docx، fpdf2) را به‌صورت خودکار و بی‌صدا از PyPI نصب می‌کند؛ نیازی به نصب دستی نیست. اگر سیستم آفلاین باشد، قابلیت‌های وابسته به آن کتابخانه‌ها غیرفعال می‌شوند و بقیهٔ برنامه کار می‌کند.

## ساخت `.exe` به‌صورت دستی

```bash
pip install -r requirements.txt pyinstaller
pyinstaller --onefile --windowed --name MHmachine indigo_lab_machine.py
```

خروجی: `dist/MHmachine.exe`

## ساخت خودکار

هر پوش به `main`، بیلد ویندوز را در GitHub Actions اجرا و `MHmachine.exe` را به‌عنوان Artifact منتشر می‌کند.

## OCR

موتور OCR این نسخه **RapidOCR (ONNX Runtime)** است که کاملاً آفلاین کار می‌کند و به Tesseract یا Paddle نیاز ندارد. صفحات اسکن‌شده به‌صورت خودکار از پایپ‌لاین OCR می‌گذرند و نتایج با برچسب منبع استخراج در شیت `Traceability` ثبت می‌شوند.

## خروجی‌ها

خروجی‌های برنامه در پوشهٔ `outputs` کنار فایل برنامه ذخیره می‌شوند: Excel (.xlsx)، PDF، Word (.docx)، CSV و Text. خروجی Excel شامل سه شیت است: `Patients_Result`، `Traceability` و `Audit_Review`.
