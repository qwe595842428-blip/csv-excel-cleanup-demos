# CSV / Excel cleanup demos (audit log, no silent deletes)

Public demo files for the fixed-scope service described here:

- [DEV.to article](https://dev.to/chengwenzhao/dont-silently-drop-rows-how-i-clean-messy-csvs-and-excel-files-with-an-audit-log-437j)
- [Hashnode article](https://chengwenzhao.hashnode.dev/don-t-silently-drop-rows-how-i-clean-messy-csvs-and-excel-files-with-an-audit-log)
- [Medium article](https://medium.com/@qwe595842428/dont-silently-drop-rows-how-i-clean-messy-csvs-and-excel-files-with-an-audit-log-392c1d77f05a)
- [Substack article](https://chengwenzhao.substack.com/p/dont-silently-drop-rows-how-i-clean)

I am **Chengwen Zhao (Eason)**. I work remotely from China (UTC+8) on small CSV / Excel cleanups and single-purpose Python scripts. This is a new public offer. I am not listing reviews or client names I do not have.

The sample files are **fictional demonstration data**, not real customer records.

## What the scripts do

### 1. `clean_orders.py` — merge, normalize, and dedupe order exports

Reads several Excel / CSV exports, aligns common column aliases (English and Chinese), normalizes dates / amounts / quantities, and writes one workbook with:

- a cleaned detail sheet
- removed duplicates on a separate sheet (nothing is silently deleted)
- rows that failed to parse on an exceptions sheet
- simple summary sheets
- a short processing note

Default output sheet names are in Chinese (`清洗明细`, `重复已剔除`, `异常待核`, and so on). I can deliver English tab names on a paid job if you want them.

**Requires:** Python 3.8+, `pandas`, `openpyxl`.

```bash
pip install pandas openpyxl
python3 clean_orders.py --out cleaned_orders.xlsx \
  samples/01_shopee_export.xlsx \
  samples/02_lazada_orders.csv \
  samples/03_offline_sales.xlsx \
  --source-map shopee=samples/01_shopee_export.xlsx,lazada=samples/02_lazada_orders.csv,offline=samples/03_offline_sales.xlsx
```

On the fictional demo set this is meant to produce about 17 cleaned rows, 5 duplicates set aside, and 0 exceptions. Re-run it and inspect the duplicate / exception sheets before trusting any totals.

### 2. `inquiry_triage.py` — score a CSV of B2B inquiries

A zero-dependency Python 3 standard-library script that reads a CSV of inquiries, assigns a simple Grade A / B / C, and writes a sorted CSV plus a short markdown summary. It organizes data for your review. It does not contact buyers or suppliers, and it does not quote prices on anyone's behalf.

```bash
python3 inquiry_triage.py samples/sample_inquiries.csv
```

## Scope I will and will not take

- I do structured CSV / Excel cleanup, merges, dedupe, and small single-purpose scripts.
- I do not do scanned-image PDF typing, unlimited web research, or invent business rules you have not confirmed.
- I start from a 5–10 row anonymized sample and confirm output rules before any payment.

## Paid work (optional)

- Single cleanup / merge (up to 5 files / ~20k rows): **$25–$40 USD** fixed, 1–2 days
- Custom reusable Python script + docs: **$60–$120 USD** fixed (or $15–$25/hr), 1–2 days

Email **qwe595842428@gmail.com** with (1) a 5–10 row anonymized sample or a column/row-count description, and (2) the output you want (`.xlsx`, `.csv`, or `.py`). I will confirm the exact rules before starting.
