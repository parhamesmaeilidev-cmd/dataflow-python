# DataFlow | Inventory snapshot comparison

Personal portfolio project by **Parham Esmaeili** · Python 3.12 · Tkinter · openpyxl · AI-assisted development

Compare two local stock exports and identify what changed without connecting to a live store. [Download the example report](sample-report.xlsx). All example records are fictional.

![DataFlow desktop preview](preview.png)

## Try it
Extract the folder. With Python 3.12 including Tk installed on Windows, run `Start.bat`. First launch creates a local virtual environment and installs dependencies from PyPI. No network connection is needed for comparisons.

Alternatively, from this folder with a Python environment active:

```sh
python -m pip install -r requirements.txt
python -m unittest -v
python app.py
```

Choose **Run demo** or browse for Previous and Current, then **Compare**. Check **Review** before using results. **Export Excel** saves all rows, not just the 500-row previews. Use Excel or LibreOffice to recalculate formulas. Treat reports as snapshots: rerun after correcting the input files.

## Demo walkthrough
5 changed, 2 added, 1 removed, 3 unchanged; 3 flagged input rows. DF-106 still costs 18 per pack but pack size drops from six to four. Unit cost increases from 3 to 4.50 (+50%). DF-112 occurs twice; neither row is selected as a winner. DF-113 has missing or invalid data.

## Input contract
Use trusted, small, values-only XLSX (first sheet) or comma-separated UTF-8 CSV files. First row: SKU, Name, Price, Stock; optional Pack and EAN. Header case and order do not matter. Other columns are ignored. Use identical schemas, currency and tax basis. Store identifiers as text. No currency conversion or live synchronisation.

- SKU: case-sensitive, up to 64 ASCII letters or digits plus dot, slash, underscore and hyphen; start with a letter or number. Outer spaces are stripped. Matching is by SKU, not EAN.
- Price: nonnegative pack price with decimal point and up to four decimal places. Stock: whole nonnegative packs. Pack: positive units per pack; defaults to one if column absent.
- EAN: if the column exists, each value must pass the EAN-8 or EAN-13 checksum. This does not verify registration. Duplicate EANs or SKUs within a file are flagged.
- Any changed tracked field counts. Invalid rows block that SKU on both sides, not an automatic removal. Missing or mistyped SKUs cannot be linked reliably: verify additions and removals manually. Each file must contain at least one valid row. A zero base price has no percentage change.
- No automatic corrections. Review the reports before operational use. Do not publish confidential exports.
