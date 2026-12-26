import csv
from engine import source, compare, valid_ean, Counter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


def code(n):
    return next(f"2000{n:03}{j}" for j in range(10) if valid_ean(f"2000{n:03}{j}"))


if __name__ == "__main__":
    rows = list(source("previous.csv"))
    for n, row in enumerate(rows[1:], 1):
        row[-1] = code(n)
    with open("previous.csv", "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(rows)
    w = Workbook()
    s = w.active
    s.title = "Stock"
    s.append(rows[0])
    s.sheet_view.showGridLines = False
    for i, (p, q, k) in enumerate(
        [
            (27, 12, 6),
            (27, 0, 10),
            (12, 9, 1),
            (16, 25, 4),
            (9, 12, 1),
            (18, 26, 4),
            (10, 15, 2),
            (25, 4, 1),
        ],
        1,
    ):
        a, b, *_, e = rows[i]
        s.append([a, b, p, q, k, e])
    for row in [
        ["DF-110", "Ceramic cup", 14, 32, 2, code(10)],
        ["DF-111", "Felt pouch", 6, 45, 1, code(11)],
        ["DF-112", "Card", 4, 2, 1, code(12)],
        ["DF-112", "Card", 5, 2, 1, code(12)],
        ["DF-113", "", 8, None, 1, "123"],
    ]:
        s.append(row)
    for c in "ABCDEF":
        s.column_dimensions[c].width = 23 if c == "B" else 15
    for c in s[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="103454")
    s.freeze_panes = "A2"
    s.print_options.horizontalCentered = True
    w.save("current.xlsx")
    r, i = compare("previous.csv", "current.xlsx")
    print(Counter(x[2] for x in r), i)
