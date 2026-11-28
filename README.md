# OMR Grader & Report Cards

Automatic grading of scanned multiple-choice answer sheets (Persian school format) and printable report cards in Excel — built for a real lower-secondary school and used to grade 100+ students per exam.

**Pipeline:** scanned PDF → Python + OpenCV reads every bubble → Excel results per class → one master Excel produces two A5 report cards per landscape A4 page.

## Features
- Reads scanned PDFs page by page (PyMuPDF), finds the answer grid automatically and fixes rotated / upside-down scans.
- Detects filled, blank and double-marked answers. The fill threshold adapts to each sheet, so light pencil marks are read too; faint or half-erased marks, sheets whose rows were not all found, and name/page count mismatches are flagged for a human check.
- Check images mark every bubble that was read (green), double marks (yellow) and faint marks (red circle).
- Picks the answer key by grade from the class code in the file name (`پاسخبرگ 701.pdf` → grade 7).
- All settings live in one place, the Excel file: answer keys, subjects, negative marking, how double marks count, fill threshold (auto or fixed).
- Per-subject correct / wrong / blank, percentage with or **without negative marking** (switchable), class & grade averages and ranks.
- Report card: school header and logo, results table, a mini answer sheet (✓ correct key, ✗ wrong answer, hatching for the chosen option) and a bar chart (student vs class vs grade average).
- Black-and-white-printer friendly, Persian digits, configurable font.
- One double-click: `run.bat` installs dependencies on first run, grades every answer-sheet PDF in the folder and rebuilds the report cards.

## Usage
1. Install Python 3 (tick *Add python.exe to PATH*).
2. Run `run.bat` once: it creates `کارنامه.xlsx` if needed. Enter the answer keys in its **کلیدها** (keys) sheet: one row per grade, الف/ب/ج/د or 1–4 per question.
3. Fill the yellow cells of the **تنظیمات** (settings) sheet in `کارنامه.xlsx` and the student names (in sheet order) in **اسامی**; save and close.
4. Scan each class into one PDF named `پاسخبرگ <class>.pdf` and put it in the folder.
5. Double-click `run.bat`, then open `کارنامه.xlsx` and print the **کارنامه** sheet.

## Tech
Python · OpenCV · NumPy · PyMuPDF · openpyxl

No student data is included in this repository.

---

## راهنمای فارسی

1. پایتون را نصب کنید و هنگام نصب، تیک گزینه‌ی افزودن به مسیر سیستم را بزنید.
2. یک بار `run.bat` را اجرا کنید تا «کارنامه.xlsx» ساخته شود. کلید هر پایه را در شیت «کلیدها» وارد کنید: برای هر پایه یک ردیف، و برای هر سؤال الف، ب، ج یا د (یا ۱ تا ۴).
3. در همان فایل، خانه‌های زرد شیت «تنظیمات» (از جمله نمره‌ی منفی، حساب دوگزینه‌ای‌ها و حساسیت تشخیص) و اسم دانش‌آموزان را در شیت «اسامی» به ترتیب برگه‌ها وارد کنید. بعد فایل را ببندید.
4. برگه‌های هر کلاس را در یک فایل پی‌دی‌اف با اسم «پاسخبرگ» همراه کد کلاس اسکن کنید و در همین پوشه بگذارید.
5. روی فایل `run.bat` دو بار کلیک کنید. سؤال‌هایی که در فایل نتایج زرد شده‌اند (دوگزینه‌ای یا کم‌رنگ) را با تصویرهای پوشه‌ی `check_` مقایسه کنید. سپس «کارنامه.xlsx» را باز کنید و شیت «کارنامه» را چاپ بگیرید.
