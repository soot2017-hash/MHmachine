# MHmachine — Clinical Lab Data Studio

اپلیکیشن دسکتاپ استخراج و ثبت نتایج آزمایشگاهی (SPEP / UPEP / Immunology / Interpretation) از گزارش‌های PDF به فایل اکسل بیماران، با ممیزی سه‌مرحله‌ای خوانش و ثبت ردپای کامل (Traceability).

## اجرا به‌صورت دسکتاپ

### روش ۱ — فایل آمادهٔ `.exe` (ویندوز)

1. به تب [Actions](https://github.com/soot2017-hash/MHmachine/actions) بروید
2. آخرین اجرای موفق **Build Desktop App** را باز کنید
3. از بخش **Artifacts** فایل `MHmachine-Windows` را دانلود کنید
4. `MHmachine.exe` را اجرا کنید (نیازی به نصب پایتون ندارد)

> نکته: برای خواندن صفحات اسکن‌شده، نصب [Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki) اختیاری است؛ بدون آن، صفحات متنی عادی به‌خوبی پردازش می‌شوند.

### پایپ‌لاین OCR

در پنجرهٔ برنامه چک‌باکس **OCR Pipeline** وجود دارد. وقتی فعال شود، همهٔ صفحات PDF از این پایپ‌لاین می‌گذرند:

1. **رندر با کیفیت بالا** — هر صفحه با مقیاس 3x به تصویر تبدیل می‌شود (pypdfium2)
2. **پیش‌پردازش** — سیاه‌وسفیدسازی، تنظیم کنتراست خودکار و شارپ‌کردن تصویر
3. **OCR دو-موتوره** — PaddleOCR و Tesseract به‌موازات اجرا می‌شوند و متن کامل‌تر انتخاب می‌شود (`ocr_dual_pass`)؛ اگر فقط یک موتور در دسترس باشد، همان استفاده می‌شود (`ocr_single_pass`)
4. **تحویل به استخراج‌گرها** — خروجی با همان فرمت صفحات متنی به پارسرهای سه‌مرحله‌ای (SPEP/UPEP/Immunology/Interpretation) داده می‌شود و نتایج به‌عنوان خروجی OCR علامت‌گذاری می‌شوند

صفحاتی که هیچ موتوری نتواند بخواند، به‌عنوان `scan_unreadable` ثبت می‌شوند؛ برنامه هیچ مرحلهٔ بازبینی دستی ندارد و همهٔ مقادیر خوانده‌شده مستقیماً در خروجی نوشته می‌شوند. یادداشت‌های ممیزی (مغایرت خوانش، خارج از بازه و…) فقط به‌عنوان اطلاعات در شیت‌های `Traceability` و `Audit_Review` ثبت می‌شوند و جلوی هیچ مقداری را نمی‌گیرند.

### روش ۲ — اجرا از سورس

```bash
pip install -r requirements.txt
python indigo_lab_machine.py
```

پایتون ۳.۱۰ یا جدیدتر لازم است. ماژول‌های `paddleocr` و `pytesseract` اختیاری هستند و فقط موتورهای پایپ‌لاین OCR برای صفحات اسکن‌شده را فعال می‌کنند.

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
