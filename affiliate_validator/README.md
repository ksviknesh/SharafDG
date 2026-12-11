# Affiliate Order Validator

One-click replacement for the old OMS validation routine (reorder columns, save as `Data.xlsx`, run `Step1.exe`, run `Step2.exe`).

## How to use
1. Download `AffiliateValidator.exe` (see "Get the app" below). No install needed.
2. Double-click it. Click **Browse...** and choose the OMS export, exactly as downloaded from OMS.
   - No need to reorder columns, rename the file or use `Ref.xlsx`.
3. Click **Run**. `ValidatorFile.xlsx` is saved next to the OMS file after a few seconds.
4. Read the summary in the window: lines read, orders out, dropped lines, and orders by status and brand.

Optional:
- **Ref.xlsx**: lists any columns DG Lab added or removed, for information only.
- **Old ValidatorFile to compare**: checks the new result order by order against an older ValidatorFile (line-level files are rolled up to orders first).

## What it does
| Rule | Detail |
|---|---|
| Website orders only | Keeps order numbers starting with `W`. Drops POS (`SI...`) and GRS (`grs_...`) orders. |
| Split orders merged | `W6197830-A` and `-B` become `W6197830`. |
| One status per order | If any part of an order is Cancelled, the whole order is Cancelled. |
| Unfinished orders | Statuses other than Delivered / Collected / Cancelled (e.g. New, Invoiced) become Cancelled, because they are not payable. |
| One row per order | No duplicate orders. Line items are rolled up into their order. |
| Apple flag | An order is `Apple` if **any** of its line items has OMS Brand = Apple, otherwise `Non-Apple`. |
| Output | 4 columns: Order Number, Channel, Order Status, Brand. Orders in the sequence they appear in the OMS file. |

The only required OMS columns are **Order Number, Channel, Order Status, Brand**. If DG Lab renames one, the app names the missing column instead of failing silently.

## Browser version (no install, works where .exe downloads are blocked)
`web/AffiliateValidator.html` is the same tool as a single offline web page: double-click it, choose the OMS export, click Run, then Download.
The file is processed inside the browser and never uploaded. Build it with `python web/build_web.py path/to/xlsx.full.min.js` (SheetJS from `npm pack xlsx@0.18.5`).

## Get the app
Every change pushed to this folder triggers a GitHub Actions build: **Actions → Build Affiliate Validator (Windows) → latest run → Artifacts → AffiliateValidator-windows**.

Windows may show "Windows protected your PC" on first run, because the app isn't code-signed. Click **More info → Run anyway**, or ask IT to allow it.

## For developers
```bash
pip install -r requirements.txt pytest
python -m pytest -q tests
python app.py                                         # run the window
python validator_core.py Data.xlsx ValidatorFile.xlsx  # command-line, no window
```
Never commit real OMS data. It holds customer names, phone numbers and emails, and this repository is public.
