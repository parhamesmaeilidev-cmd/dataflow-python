"""Local inventory snapshot comparison. Never guess a duplicate's winner."""

import csv
import re
from collections import Counter
from decimal import Decimal
from pathlib import Path
from openpyxl import load_workbook

FIELDS = "sku name price stock pack ean".split()
STATES = ["Changed", "Added", "Removed", "Unchanged"]


def valid_ean(code):
    return (
        bool(re.fullmatch(r"(?:[0-9]{8}|[0-9]{13})", code))
        and sum(int(x) * (1 if i % 2 == 0 else 3) for i, x in enumerate(code[::-1]))
        % 10
        == 0
    )


def source(path):
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as f:
            yield from csv.reader(f, strict=True)
    elif path.suffix.lower() == ".xlsx":
        wb = load_workbook(path, read_only=True, keep_links=False)
        try:
            for row in wb.worksheets[0].rows:
                if any(c.data_type in ("f", "e") for c in row):
                    raise ValueError(
                        "Excel formulas or errors found. Export values only."
                    )
                yield [c.value for c in row]
        finally:
            wb.close()
    else:
        raise ValueError("Choose a .csv or .xlsx file.")


def read(path, label):
    rows = source(path)
    headers = [str(x).strip().lower() for x in next(rows, [])]
    if len(set(headers)) != len(headers) or not set(FIELDS[:4]) <= set(headers):
        raise ValueError(
            label + ": use unique headers including SKU, Name, Price, Stock."
        )
    records = []
    for i, row in enumerate(rows, 2):
        values = ["" if v is None else str(v).strip() for v in row]
        if not any(values):
            continue
        data = dict(zip(headers, values + [""] * len(headers)))
        records.append(
            (
                i,
                [data.get(k, "1" if k == "pack" else "") for k in FIELDS],
                len(values) > len(headers),
            )
        )
    counts = Counter(r[0] for _, r, _ in records)
    eans = Counter(r[5] for _, r, _ in records)
    items, problems = {}, []
    for i, fields, extra in records:
        sku, name, price, stock, pack, ean = fields
        errors = []
        if extra:
            errors.append("Extra fields")
        if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._/-]{0,63}", sku):
            errors.append("Missing or invalid SKU")
        if sku and counts[sku] > 1:
            errors.append("Duplicate SKU")
        if not name:
            errors.append("Missing name")
        if not re.fullmatch(r"[0-9]{1,10}(?:\.[0-9]{1,4})?", price):
            errors.append("Invalid price")
        if not re.fullmatch(r"[0-9]{1,10}", stock):
            errors.append("Invalid stock")
        if not re.fullmatch(r"[0-9]{1,9}", pack) or int(pack) < 1:
            errors.append("Invalid pack")
        if "ean" in headers and not valid_ean(ean):
            errors.append("Missing or invalid EAN")
        if ean and eans[ean] > 1:
            errors.append("Duplicate EAN")
        if errors:
            problems.append(
                [label, i, sku, "; ".join(errors), name, price, stock, pack, ean]
            )
        else:
            items[sku] = (name, Decimal(price), int(stock), int(pack), ean)
    if not items:
        raise ValueError(
            label + ": no usable products. Check headers and values against the demo."
        )
    return items, problems


def compare(previous, current):
    old, first = read(previous, "Previous")
    new, second = read(current, "Current")
    issues = first + second
    blocked = {r[2] for r in issues}
    results = []
    for key in sorted((old.keys() | new.keys()) - blocked):
        a, b = old.get(key), new.get(key)
        state = (
            "Added"
            if not a
            else "Removed" if not b else "Changed" if a != b else "Unchanged"
        )
        a, b = a or (None,) * 5, b or (None,) * 5
        results.append(
            [
                key,
                b[0] or a[0],
                state,
                a[1],
                b[1],
                None,
                a[2],
                b[2],
                None,
                a[3],
                b[3],
                None,
                None,
                None,
                a[4],
                b[4],
                a[0],
            ]
        )
    return results, issues
