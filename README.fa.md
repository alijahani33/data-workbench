[English](README.md) | [فارسی](README.fa.md)

# Data Workbench

**مهارت عامل (Agent Skill) و مجموعه ابزارهای خط فرمان پایتون بدون وابستگی خارجی برای پروفایلینگ، پاک‌سازی، قالب‌بندی حرفه‌ای و انتقال داده‌های اکسل (`.xlsx`)، فایل‌های CSV/TSV، JSON/JSONL و پایگاه‌های داده SQL.**

[![CI](https://github.com/alijahani33/data-workbench/actions/workflows/ci.yml/badge.svg)](https://github.com/alijahani33/data-workbench/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg?logo=python&logoColor=white)](https://www.python.org/)
[![Dependencies: Zero](https://img.shields.io/badge/Dependencies-Zero%20(Stdlib%20Only)-2EA44F.svg)](#نصب-و-راه‌اندازی)
[![Agent Skills Spec](https://img.shields.io/badge/Agent%20Skills-Compatible-6E56CF.svg)](SKILL.md)

---

## چرا `data-workbench`؟

مدل‌های زبانی بزرگ در طراحی جریان کار داده توانمند هستند، اما اسکریپت‌های تولیدشده به‌صورت موردی اغلب باعث خراب شدن انکودینگ، بازنویسی ناخواسته فایل‌های خام، حذف بی‌ضابطه رکوردها یا خطا در پردازش متون فارسی و فایل‌های اکسل می‌شوند. **`data-workbench`** استاندارد Agent Skill ([`SKILL.md`](SKILL.md)) را با چهار اسکریپت قطعی (Deterministic) و آزموده‌شده ترکیب می‌کند:

- **بدون وابستگی خارجی (Stdlib-First):** صرفاً با کتابخانه استاندارد پایتون 3.10+ اجرا می‌شود — شامل خواندن، نوشتن و استایل‌دهی بومی فایل‌های OOXML `.xlsx`. در صورت نصب بودن `openpyxl` به‌صورت خودکار از آن برای امکانات تکمیلی استفاده می‌کند.
- **ایمنی غیرمخرب و گزارش تطبیق (Reconciliation):** هرگز فایل خام ورودی را بازنویسی نمی‌کند مگر اینکه پرچم `--in-place` صریحاً مشخص شود. گزارش دقیق قبل/بعد (`rows_in`، `rows_out`، `nulls_fixed`، `duplicates_removed`، `formulas_neutralized`) تولید کرده و رکوردهای تکراری حذف‌شده را با `--audit-dropped` برای ممیزی ذخیره می‌کند.
- **محافظت در برابر تزریق فرمول (OWASP Formula Injection):** سلول‌های مخرب یا مشکوک با پیشوندهای `=`، `+`، `@`، `\t`، `\r` و `-` غیرعددی را هم در مرحله پاک‌سازی (`--sanitize-formulas`) و هم در خروجی اکسل (`--safe-formulas`) خنثی می‌کند.
- **کوئری‌های SQLite فقط‌خواندنی به‌صورت پیش‌فرض:** اسکریپت [`db_bridge.py`](scripts/db_bridge.py) پایگاه داده SQLite را در حالت فقط‌خواندنی (`?mode=ro` و `PRAGMA query_only=ON`) باز می‌کند و برای اجرای دستورات تغییردهنده نیاز به پرچم صریح `--allow-write` دارد.
- **پشتیبانی درجه‌یک از فارسی/عربی و اکسل راست‌به‌چپ (RTL):** نویسه‌های عربی/فارسی را یکدست می‌کند (`ي`/`ى` ← `ی`، `ك` ← `ک`)، ارقام فارسی و عربی (`۰-۹`، `٠-٩`) را به ارقام لاتین (`0-9`) تبدیل می‌کند، خروجی CSV سازگار با اکسل (`--output-encoding utf-8-sig`) می‌سازد و کاربرگ‌های بومی راست‌به‌چپ (`--rtl`) تولید می‌کند.
- **معماری Progressive Disclosure برای Agent Skill:** با هدایت هوشمند عامل از [`SKILL.md`](SKILL.md) به اسکریپت‌ها، راهنماهای تخصصی در [`references/`](references/) و الگوهای آماده در [`examples/`](examples/)، مصرف کانتکست را بهینه نگه می‌دارد.

---

## معماری و خط لوله (Pipeline)

`data-workbench` یک خط لوله ۵ مرحله‌ای قطعی را دنبال می‌کند تا هر تبدیل ابتدا تشخیص داده شود و در پایان اعتبارسنجی گردد:

```mermaid
flowchart LR
    A["1. پروفایلینگ و تشخیص (profile_data.py)"] --> B["2. طراحی اسکیما و تنظیمات (cleaning-config.json)"]
    B --> C["3. پاک‌سازی و تبدیل (clean_transform.py)"]
    C --> D1["4a. بارگذاری و تحلیل SQL (db_bridge.py)"]
    C --> D2["4b. ساخت گزارش اکسل حرفه‌ای (excel_formatter.py)"]
    D1 --> D2
    D1 --> E["5. تطبیق و اعتبارسنجی (validate / re-profile)"]
    D2 --> E
```

---

## نصب و راه‌اندازی

`data-workbench` مطابق با استاندارد باز [**Agent Skills**](https://agentskills.io) (`SKILL.md` + `scripts/` + `references/` + `examples/`) طراحی شده است. بنابراین با **تمام دستیارهای هوش مصنوعی** (Claude Code، Cursor، OpenAI Codex، Gemini CLI، GitHub Copilot، Windsurf، OpenCode، Antigravity و هر ابزار سازگار دیگر) کار می‌کند و همچنین به‌صورت **مستقل در ترمینال (Standalone Python CLI)** قابل استفاده است.

### روش ۱: نصب یک‌دستوره برای همه هوش مصنوعی‌ها (پیشنهادی)

این دستور به‌صورت خودکار اسکیل را برای ابزار هوش مصنوعی شما نصب می‌کند:

```bash
npx skills add alijahani33/data-workbench
```

### روش ۲: نصب دستی (`git clone`) بر اساس ابزار هوش مصنوعی شما

کافی است مخزن را در پوشه `skills` ابزار مورد نظرتان (در سطح پروژه یا سراسری) کلون کنید:

| دستیار هوش مصنوعی / پلتفرم | مسیر در سطح پروژه | مسیر سراسری (Global) |
| :--- | :--- | :--- |
| **استاندارد عمومی (Universal)** | `.agents/skills/data-workbench` | — |
| **Claude Code** | `.claude/skills/data-workbench` | `~/.claude/skills/data-workbench` |
| **Cursor** | `.cursor/skills/data-workbench` | `~/.cursor/skills/data-workbench` |
| **OpenAI Codex** | `.codex/skills/data-workbench` | `~/.codex/skills/data-workbench` |
| **GitHub Copilot (VS Code)** | `.github/skills/data-workbench` | `~/.copilot/skills/data-workbench` |
| **Gemini CLI / Antigravity** | `.agents/skills/data-workbench` | `~/.gemini/skills/data-workbench` *(یا `~/.gemini/config/skills/data-workbench`)* |
| **Windsurf** | `.windsurf/skills/data-workbench` | `~/.codeium/windsurf/skills/data-workbench` |

مثال:

```bash
git clone https://github.com/alijahani33/data-workbench.git <your-skills-dir>/data-workbench
```

### روش ۳: استفاده مستقیم بدون هوش مصنوعی (Standalone Python CLI)

هر چهار اسکریپت را می‌توانید مستقیم از ترمینال روی فایل‌های خود اجرا کنید:

```bash
git clone https://github.com/alijahani33/data-workbench.git
cd data-workbench
python scripts/profile_data.py your_file.xlsx --format md
```

### نصب اختیاری `openpyxl`

هر چهار اسکریپت **صددرصد بدون نیاز به کتابخانه خارجی** و صرفاً با کتابخانه استاندارد پایتون کار می‌کنند. در صورت تمایل برای استفاده از `openpyxl` به‌عنوان موتور اکسل، می‌توانید آن را به‌صورت اختیاری نصب کنید:

```bash
pip install openpyxl
```

موتور خروجی اکسل را می‌توان به‌صورت صریح با `excel_formatter.py --engine auto|openpyxl|stdlib` انتخاب کرد.

---

## شروع سریع و مرجع خط فرمان (CLI)

دستورات زیر را از پوشه `data-workbench` اجرا کنید (یا مسیر کامل `scripts/<script>.py` را وارد نمایید).

| اسکریپت | کاربرد | پرچم‌ها و زیردستورهای کلیدی |
| :--- | :--- | :--- |
| [`scripts/profile_data.py`](scripts/profile_data.py) | بررسی فایل‌های CSV/TSV/XLSX/JSON/JSONL/SQLite، تشخیص انکودینگ، جداکننده، مقادیر خالی، ردیف‌های تکراری، ناهنجاری‌های فارسی/عربی و ریسک تزریق فرمول | `--sheet`، `--encoding`، `--delimiter`، `--format json\|md`، `--output/-o`، `--max-rows`، `--sample-values` |
| [`scripts/clean_transform.py`](scripts/clean_transform.py) | حذف فاصله‌های اضافی، یکسان‌سازی نام ستون‌ها، تاریخ‌ها و اعداد، نرمال‌سازی فارسی/عربی، مدیریت مقادیر خالی، حذف تکراری‌ها با فایل ممیزی، فیلتر و خنثی‌سازی فرمول | `--output/-o`، `--in-place`، `--config/-c`، `--output-encoding utf-8-sig`، `--trim`، `--collapse-spaces`، `--normalize-columns`، `--normalize-persian`، `--date-columns`، `--numeric-columns`، `--missing-strategy`، `--deduplicate`، `--dedup-subset`، `--dedup-keep`، `--audit-dropped`، `--sanitize-formulas`، `--report-output` |
| [`scripts/excel_formatter.py`](scripts/excel_formatter.py) | تولید فایل‌های اکسل مدیریتی با سطر عنوان ثابت (Freeze)، فیلتر خودکار، راه‌راه سطری، برگه خلاصه KPI، قالب‌بندی ارز/درصد/تاریخ، نمای راست‌به‌چپ و ایمنی فرمول | `--output/-o`، `--sheet-name`، `--input-sheet`، `--query`، `--all-sheets`، `--extra-sheet`، `--rtl`، `--safe-formulas`، `--summary`، `--currency-columns`، `--currency-symbol`، `--percent-columns`، `--date-columns`، `--header-color`، `--engine` |
| [`scripts/db_bridge.py`](scripts/db_bridge.py) | بررسی پایگاه‌های داده SQLite، ورود فایل‌ها با کلید اصلی و ایندکس (`replace`/`append`/`upsert`)، اجرای کوئری فقط‌خواندنی و خروجی مستقیم، تولید DDL و اعتبارسنجی قیود | زیردستورها: `inspect`، `import`، `query`، `ddl`، `validate` (`--dialect sqlite\|postgres\|mysql`، `--allow-write`، `--format json\|csv\|md\|xlsx`) |

### مثال‌های آماده اجرا

#### ۱. پروفایلینگ یک دیتاست ناشناخته

```bash
python scripts/profile_data.py raw_sales.csv --format md
python scripts/profile_data.py workbook.xlsx --sheet Sales --format json --output profile.json --max-rows 50000
```

#### ۲. پاک‌سازی، نرمال‌سازی فارسی/عربی، حذف تکراری‌ها و گزارش تطبیق

```bash
python scripts/clean_transform.py raw.csv \
  --output cleaned.csv \
  --output-encoding utf-8-sig \
  --trim --collapse-spaces --normalize-columns --normalize-persian \
  --date-columns auto --numeric-columns auto --sanitize-formulas \
  --missing-strategy mode --deduplicate --dedup-keep first \
  --audit-dropped dropped_dups.csv \
  --report-output reconcile.json
```

یا اجرای تکرارپذیر با فایل پیکربندی JSON ([`examples/cleaning-config.example.json`](examples/cleaning-config.example.json)):

```bash
python scripts/clean_transform.py raw.xlsx \
  --sheet RawData \
  --config examples/cleaning-config.example.json \
  --output cleaned.xlsx \
  --output-sheet Cleaned \
  --report-output reconcile.json
```

#### ۳. ساخت گزارش اکسل حرفه‌ای (یا راست‌به‌چپ فارسی)

```bash
python scripts/excel_formatter.py cleaned.csv \
  --output report.xlsx \
  --sheet-name Sales \
  --summary --safe-formulas \
  --currency-columns total_amount --currency-symbol "$" \
  --percent-columns margin_pct \
  --date-columns order_date \
  --header-color 1F4E78
```

برای گزارش‌های راست‌به‌چپ فارسی یا خروجی مستقیم از کوئری SQLite:

```bash
python scripts/excel_formatter.py analytics.db \
  --query "SELECT * FROM sales_summary" \
  --output persian_report.xlsx \
  --sheet-name "خلاصه فروش" \
  --rtl --safe-formulas --summary \
  --extra-sheet Raw=cleaned.csv
```

#### ۴. بارگذاری در SQLite، اعتبارسنجی، تولید DDL و خروجی اکسل از SQL

```bash
# ورود فایل CSV پاک‌سازی‌شده به SQLite همراه با کلید اصلی و ایندکس
python scripts/db_bridge.py import cleaned.csv \
  --db warehouse.db --table sales \
  --mode replace --pk order_id --index customer_id,order_date --normalize-columns

# بررسی اسکیما و اعتبارسنجی کلید اصلی، NOT NULL و کلیدهای خارجی (کد خروج 0 = معتبر، 1 = خطا)
python scripts/db_bridge.py inspect warehouse.db --format md --sample 5
python scripts/db_bridge.py validate warehouse.db --table sales --pk order_id --not-null order_id,order_date --format md

# تولید دستور CREATE TABLE برای PostgreSQL، MySQL یا SQLite
python scripts/db_bridge.py ddl cleaned.csv \
  --table sales --dialect postgres --pk order_id --not-null order_id,order_date \
  --normalize-columns --output schema.sql

# اجرای کوئری تحلیلی فقط‌خواندنی و ذخیره مستقیم در فایل اکسل
python scripts/db_bridge.py query warehouse.db \
  --sql "SELECT customer_id, SUM(amount) AS total FROM sales GROUP BY customer_id" \
  --format xlsx --output customer_totals.xlsx --limit 1000
```

برای مشاهده سه سناریوی کامل از ابتدا تا انتها (اکسل نامرتب به گزارش مدیریتی، چند فایل CSV به SQLite و تحلیل SQL، و پاک‌سازی فروش فارسی با خروجی RTL) به [`examples/workflows.md`](examples/workflows.md) مراجعه کنید.

---

## ساختار مخزن

```text
data-workbench/
├── SKILL.md                                  # نقطه ورود Agent Skill، قوانین ایمنی و خط لوله
├── README.md                                 # مستندات انگلیسی
├── README.fa.md                              # مستندات فارسی
├── CONTRIBUTING.md                           # راهنمای مشارکت و چک‌لیست PR
├── CHANGELOG.md                              # تاریخچه نسخه‌ها
├── LICENSE                                   # مجوز MIT
├── scripts/
│   ├── profile_data.py                       # اسکریپت پروفایلینگ و تشخیص ناهنجاری داده
│   ├── clean_transform.py                    # اسکریپت پاک‌سازی، نرمال‌سازی و حذف تکراری‌ها
│   ├── excel_formatter.py                    # اسکریپت ساخت فایل اکسل استایل‌دهی‌شده (OOXML / openpyxl)
│   └── db_bridge.py                          # اسکریپت ETL برای SQLite، کوئری، تولید DDL و اعتبارسنجی
├── references/
│   ├── data-cleaning-and-quality.md          # راهنمای کیفیت داده، پر کردن مقادیر خالی و قواعد فارسی
│   ├── excel-and-csv-playbook.md             # راهنمای UTF-8/BOM، اکسل RTL و ایمنی فرمول OWASP
│   └── database-and-sql-patterns.md          # الگوهای DDL برای SQLite/PostgreSQL/MySQL و اعتبارسنجی
├── examples/
│   ├── cleaning-config.example.json          # نمونه فایل پیکربندی JSON برای پاک‌سازی تکرارپذیر
│   └── workflows.md                          # سناریوهای کامل و چندمرحله‌ای آماده اجرا
└── tests/
    └── test_data_workbench.py                # مجموعه تست‌های unittest بدون وابستگی خارجی
```

دسترسی سریع: [`SKILL.md`](SKILL.md) · [`scripts/`](scripts/) · [`references/`](references/) · [`examples/`](examples/) · [`tests/`](tests/) · [`CONTRIBUTING.md`](CONTRIBUTING.md) · [`CHANGELOG.md`](CHANGELOG.md) · [`LICENSE`](LICENSE)

---

## اجرای تست‌ها

مجموعه تست‌ها با ماژول استاندارد `unittest` پایتون و دایرکتوری‌های موقت ایزوله پیاده‌سازی شده و نیازی به هیچ بسته خارجی ندارد:

```bash
python -m unittest discover -s tests -v
```

در GitHub Actions تمام تست‌ها به‌صورت خودکار روی سیستم‌عامل‌های Linux، Windows و macOS و نسخه‌های Python 3.10 تا 3.13 اجرا می‌شوند.

---

## مشارکت در پروژه

از مشارکت شما استقبال می‌کنیم! لطفاً پیش از ارسال Pull Request راهنمای [`CONTRIBUTING.md`](CONTRIBUTING.md) را مطالعه کنید. اصول کلیدی مشارکت:

1. حفظ اصل **بدون وابستگی خارجی (Stdlib-First)** (هر کتابخانه اختیاری باید جایگزین استاندارد داشته باشد).
2. حفظ رفتار غیرمخرب و تکرارپذیر در تمام تبدیل‌های داده.
3. افزودن یا به‌روزرسانی تست‌ها در [`tests/test_data_workbench.py`](tests/test_data_workbench.py) و اطمینان از موفقیت `python -m unittest discover -s tests -v`.

---

## مجوز (License)

این پروژه تحت [مجوز MIT](LICENSE) منتشر شده است. Copyright (c) 2026 AliJahani33.
