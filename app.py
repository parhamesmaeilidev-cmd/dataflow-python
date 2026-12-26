import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from collections import Counter
from engine import compare, STATES
from report import export

ROOT = Path(__file__).resolve().parent
BG = "#eff4f8"
NAVY = "#102e49"
GREEN = "#00786d"
MUTED = "#47617b"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DataFlow  |  Inventory comparison")
        self.geometry("1060x690")
        self.minsize(890, 560)
        self.configure(bg=BG)
        self.paths = [None, None]
        self.result = None
        self.files = []
        self.cards = []

        def bar(parent, colour=BG, pad=0):
            box = tk.Frame(parent, bg=colour)
            box.pack(fill="x", pady=pad)
            return box

        def label(parent, text, size=11, fg=NAVY):
            return tk.Label(
                parent,
                text=text,
                bg=parent["bg"],
                fg=fg,
                font=("Segoe UI", size, "bold"),
            )

        def button(parent, text, action, bg=GREEN):
            b = tk.Button(
                parent,
                text=text,
                command=action,
                bg=bg,
                fg="white",
                font=("Segoe UI", 10, "bold"),
                relief="flat",
                cursor="hand2",
                padx=15,
                pady=7,
                borderwidth=0,
            )
            b.pack(side="right", padx=4)
            return b

        head = bar(self, NAVY)
        label(head, "DataFlow", 20, "white").pack(side="left", padx=24, pady=14)
        label(head, "INVENTORY   /   SNAPSHOT REVIEW", 10, "#9ed3dc").pack(side="left")
        label(head, "LOCAL FILES ONLY", 9, "#79e5c9").pack(side="right", padx=24)
        panel = tk.Frame(self, bg=BG)
        panel.pack(fill="both", expand=True, padx=24, pady=12)
        line = bar(panel)
        label(line, "Compare stock lists", 16).pack(side="left")
        button(line, "Compare", self.run)
        button(line, "Run demo", self.demo, NAVY)
        line = bar(panel, pad=10)
        for i, title in enumerate(["01   Previous", "02   Current"]):
            f = tk.Frame(line, bg="white")
            f.pack(side="left", expand=True, fill="both", padx=3)
            label(f, title, 10, MUTED).pack(side="left", padx=10, pady=12)
            button(f, "Browse", lambda i=i: self.browse(i), MUTED)
            l = label(f, "Select CSV or XLSX", 10)
            l.pack(side="left")
            self.files.append(l)
        label(
            panel,
            "Required: SKU, Name, Price, Stock     /     Optional: Pack, EAN     /     Use one currency and the same tax basis.",
            10,
            MUTED,
        ).pack(anchor="w")
        line = bar(panel, pad=12)
        for title, color in zip(
            STATES + ["Flagged rows"], ["#165fc0", GREEN, "#b04437", MUTED, "#995100"]
        ):
            card = tk.Frame(line, bg="white")
            card.pack(side="left", fill="both", expand=True, padx=3)
            v = label(card, "–", 18, color)
            v.pack(side="left", padx=9, pady=10)
            self.cards.append(v)
            label(card, title, 10).pack(side="left", padx=3)
        self.save_btn = button(footer := bar(panel), "Export Excel", self.save)
        self.note = label(footer, "Try the demo or choose two files.", 10, MUTED)
        self.note.pack(side="left")
        self.save_btn.config(state="disabled")
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "Treeview",
            rowheight=29,
            background="white",
            foreground=NAVY,
            fieldbackground="white",
            font=("Segoe UI", 10),
        )
        style.configure(
            "Treeview.Heading",
            background=NAVY,
            foreground="white",
            font=("Segoe UI", 10, "bold"),
            padding=6,
        )
        tabs = ttk.Notebook(panel)
        tabs.pack(fill="both", expand=True, pady=10)
        self.tables = []
        for title, cols, widths in [
            (
                "Inventory",
                [
                    "SKU",
                    "Product",
                    "Status",
                    "Before",
                    "Now",
                    "Price %",
                    "Stock",
                    "Delta",
                    "Unit cost",
                ],
                [90, 180, 110, 85, 85, 85, 75, 70, 90],
            ),
            ("Review", ["Source", "Row", "SKU", "Reason"], [120, 70, 120, 520]),
        ]:
            box = tk.Frame(tabs)
            tabs.add(box, text="   " + title + "   ")
            tree = ttk.Treeview(box, columns=cols, show="headings")
            self.tables.append(tree)
            for name, width in zip(cols, widths):
                tree.heading(name, text=name)
                tree.column(name, width=width, minwidth=50, anchor="center")
            for axis, side in [("vertical", "right"), ("horizontal", "bottom")]:
                a = "y" if axis == "vertical" else "x"
                scroll = ttk.Scrollbar(
                    box, orient=axis, command=getattr(tree, a + "view")
                )
                scroll.pack(side=side, fill=a)
                tree.configure(**{a + "scrollcommand": scroll.set})
            tree.pack(fill="both", expand=True)
            tree.tag_configure("stripe", background="#edf5fa")
            tree.tag_configure("review", background="#fff2de")

    def reset(self):
        self.result = None
        self.save_btn.config(state="disabled")
        self.note.config(text="Select both files and click Compare.")
        for t in self.tables:
            t.delete(*t.get_children())
        for c in self.cards:
            c.config(text="–")
        for l, p in zip(self.files, self.paths):
            if p:
                l.config(
                    text=(
                        p.name
                        if len(p.name) <= 23
                        else p.name[:13] + "..." + p.name[-6:]
                    )
                )

    def browse(self, i):
        p = filedialog.askopenfilename(filetypes=[("Stock files", "*.csv *.xlsx")])
        if p:
            self.paths[i] = Path(p)
            self.reset()

    def demo(self):
        self.paths = [ROOT / "previous.csv", ROOT / "current.xlsx"]
        self.run()

    def run(self):
        self.reset()
        if not all(self.paths):
            return
        try:
            if self.paths[0].samefile(self.paths[1]):
                raise ValueError("Choose two different files.")
            self.result = compare(*self.paths)
        except Exception as e:
            messagebox.showerror("Check your files", str(e))
            return
        rows, issues = self.result
        counts = Counter(x[2] for x in rows)
        for c, value in zip(self.cards, [counts[k] for k in STATES] + [len(issues)]):
            c.config(text=value)
        for i, r in enumerate(rows[:500]):
            a, b = r[3:5]
            both = r[2] in ("Changed", "Unchanged")
            price = lambda x: "–" if x is None else f"{x:.4f}".rstrip("0").rstrip(".")
            vals = r[:3] + [
                price(a),
                price(b),
                f"{b/a-1:+.2%}" if both and a else "–",
                r[7] if b is not None else "–",
                f"{r[7]-r[6]:+}" if both else "–",
                price(b / r[10]) if b is not None else "–",
            ]
            self.tables[0].insert(
                "", "end", values=vals, tags=("stripe" if i % 2 else "plain",)
            )
        for r in issues[:500]:
            self.tables[1].insert("", "end", values=r[:4], tags=("review",))
        self.note.config(
            text=f"{len(rows)} SKUs compared   /   Preview: first 500 per tab. Export includes all rows."
        )
        self.save_btn.config(state="normal")

    def save(self):
        p = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile="inventory-report.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not p:
            return
        try:
            if Path(p).suffix.lower() != ".xlsx" or any(
                Path(p).resolve() == x.resolve() for x in self.paths
            ):
                raise ValueError("Choose a different .xlsx output file.")
            export(p, self.result)
            messagebox.showinfo("Report saved", p)
        except Exception as e:
            messagebox.showerror("Export failed", str(e))


if __name__ == "__main__":
    App().mainloop()
