import csv
import re
import statistics
import zipfile
from collections import Counter
from pathlib import Path
from xml.sax.saxutils import escape
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

NUMERIC_COLS = {"Stock", "Price", "@ qty", "Min Qty", "Number of Terminations"}
RANGE_SPECIAL_COLS = {"Resistance", "Power (Watts)", "Tolerance"}
DEFAULT_VISIBLE = [
    "DK Part #",
    "Mfr Part #",
    "Mfr",
    "Description",
    "Resistance",
    "Tolerance",
    "Power (Watts)",
    "Stock",
    "Price",
    "Min Qty",
    "Package",
    "Product Status",
]


def parse_number(val: str) -> float | None:
    cleaned = (val or "").replace(",", "").replace("$", "").strip()
    try:
        return float(cleaned) if cleaned else None
    except ValueError:
        return None


def parse_resistance_ohms(val: str) -> float | None:
    if not val or not val.strip():
        return None
    s = val.strip().replace(",", "")
    m = re.search(r"(\d+(?:\.\d+)?)\s*([a-zA-Z]*)", s)
    if not m:
        return None
    num = float(m.group(1))
    unit = m.group(2)
    unit_lower = unit.lower()
    if unit_lower.startswith("g"):
        return num * 1e9
    if unit.startswith("M") or unit_lower in ("meg", "megohm", "megohms", "mohm", "mohms", "m"):
        if unit.startswith("m") and "ohm" in unit_lower and not unit.startswith("M"):
            return num * 1e-3
        return num * 1e6
    if unit_lower.startswith("k"):
        return num * 1e3
    return num


def parse_power_watts(val: str) -> float | None:
    if not val or not val.strip():
        return None
    s = val.strip().lower().replace(",", "")
    m = re.search(r"(\d+(?:\.\d+)?)\s*w", s)
    if m:
        return float(m.group(1))
    m_frac = re.search(r"(\d+)\s*/\s*(\d+)", s)
    if m_frac and float(m_frac.group(2)) != 0:
        return float(m_frac.group(1)) / float(m_frac.group(2))
    m_num = re.search(r"^\s*(\d+(?:\.\d+)?)\s*$", s)
    return float(m_num.group(1)) if m_num else None


def parse_tolerance(val: str) -> float | None:
    if not val or not val.strip():
        return None
    m = re.search(r"(\d+(?:\.\d+)?)", val.replace(",", ""))
    return float(m.group(1)) if m else None


def parse_col_value(col: str, val: str) -> float | None:
    if col == "Resistance":
        return parse_resistance_ohms(val)
    if col == "Power (Watts)":
        return parse_power_watts(val)
    if col == "Tolerance":
        return parse_tolerance(val)
    return parse_number(val)


def col_letter(idx: int) -> str:
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def export_xlsx_stdlib(filepath: Path, columns: list[str], rows: list[dict[str, str]]) -> None:
    """Write a valid .xlsx Excel workbook using only Python's standard library."""
    def clean_xml(text: str) -> str:
        return re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", text)

    def make_row(r_idx: int, values: list[tuple[str, str]], is_header: bool = False) -> str:
        cells = []
        for c_idx, (col_name, val) in enumerate(values, start=1):
            ref = f"{col_letter(c_idx)}{r_idx}"
            raw = "" if val is None else str(val)
            num = parse_number(raw) if (not is_header and col_name in NUMERIC_COLS) else None
            if num is not None:
                cells.append(f'<c r="{ref}"><v>{num}</v></c>')
            else:
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(clean_xml(raw))}</t></is></c>')
        return f'<row r="{r_idx}">{"".join(cells)}</row>'

    sheet_rows = [make_row(1, [(c, c) for c in columns], is_header=True)]
    for idx, row in enumerate(rows, start=2):
        sheet_rows.append(make_row(idx, [(c, row.get(c, "")) for c in columns]))

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(sheet_rows)}</sheetData>'
        '</worksheet>'
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '</Types>'
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Resistors" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(filepath, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)


class ResistorViewerApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Resistor CSV Viewer, From-To Filter & Excel Exporter")
        self.root.geometry("1220x680")

        self.base_dir = Path(__file__).resolve().parent if "__file__" in globals() else Path.cwd()
        self.headers: list[str] = []
        self.original_rows: list[dict[str, str]] = []
        self.filtered_rows: list[dict[str, str]] = []
        self.visible_cols: list[str] = []
        self.active_filters: list[str] = []
        self.sort_state = {"col": None, "asc": True}

        self._build_ui()
        self._autoload_csv()

    def _build_ui(self) -> None:
        top = ttk.Frame(self.root, padding=10)
        top.pack(fill="x")

        ttk.Button(top, text="Open CSV", command=self.open_csv).pack(side="left")
        ttk.Button(top, text="All Columns", command=self.show_all_columns).pack(side="left", padx=(6, 0))
        ttk.Button(top, text="Key Columns", command=self.show_key_columns).pack(side="left", padx=(6, 0))
        ttk.Button(top, text="Summary Stats", command=self.show_summary).pack(side="left", padx=(6, 0))

        self.file_label = ttk.Label(top, text="No file loaded", foreground="gray")
        self.file_label.pack(side="left", padx=12)

        self.count_label = ttk.Label(top, text="Rows: 0 / 0", font=("Segoe UI", 10, "bold"))
        self.count_label.pack(side="right")

        # --- From-To Filter Controls ---
        flt = ttk.LabelFrame(
            self.root,
            text="From - To Filter (Leave From or To blank for open-ended range; click headers to sort)",
            padding=10,
        )
        flt.pack(fill="x", padx=10, pady=(0, 8))

        ttk.Label(flt, text="Column:").grid(row=0, column=0, padx=(0, 5))
        self.col_var = tk.StringVar(value="Resistance")
        self.col_combo = ttk.Combobox(flt, textvariable=self.col_var, state="readonly", width=24)
        self.col_combo["values"] = ["ALL COLUMNS"]
        self.col_combo.grid(row=0, column=1, padx=(0, 12))

        ttk.Label(flt, text="From:").grid(row=0, column=2, padx=(0, 5))
        self.from_var = tk.StringVar()
        from_entry = ttk.Entry(flt, textvariable=self.from_var, width=20)
        from_entry.grid(row=0, column=3, padx=(0, 12))
        from_entry.bind("<Return>", lambda _e: self.apply_from_to_filter())

        ttk.Label(flt, text="To:").grid(row=0, column=4, padx=(0, 5))
        self.to_var = tk.StringVar()
        to_entry = ttk.Entry(flt, textvariable=self.to_var, width=20)
        to_entry.grid(row=0, column=5, padx=(0, 12))
        to_entry.bind("<Return>", lambda _e: self.apply_from_to_filter())

        ttk.Button(flt, text="Filter (From - To)", command=self.apply_from_to_filter).grid(row=0, column=6, padx=4)
        ttk.Button(flt, text="Reset", command=self.reset_filters).grid(row=0, column=7, padx=4)

        self.filter_label = ttk.Label(flt, text="Active Filters: None", foreground="#1f4e79")
        self.filter_label.grid(row=1, column=0, columnspan=8, sticky="w", pady=(6, 0))

        table_frame = ttk.Frame(self.root, padding=(10, 0, 10, 8))
        table_frame.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(table_frame, show="headings")
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        bottom = ttk.Frame(self.root, padding=10)
        bottom.pack(fill="x")

        self.export_visible_only = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            bottom, text="Export only visible columns", variable=self.export_visible_only
        ).pack(side="left")

        ttk.Button(bottom, text="Export Excel (.xlsx)", command=self.export_excel).pack(side="right", padx=5)
        ttk.Button(bottom, text="Export CSV (.csv)", command=self.export_csv).pack(side="right", padx=5)

    def _autoload_csv(self) -> None:
        preferred = [
            "through_hole_resistors (1)_2.csv",
            "through_hole_resistors (1).csv",
            "through_hole_resistors.csv",
        ]
        for name in preferred:
            p = self.base_dir / name
            if p.exists():
                self.load_csv(p)
                return
        for p in sorted(self.base_dir.glob("*.csv")):
            if not p.name.startswith(("cleaned_", "filtered_")):
                self.load_csv(p)
                return

    def open_csv(self) -> None:
        path = filedialog.askopenfilename(
            initialdir=str(self.base_dir),
            title="Select Resistors CSV",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        )
        if path:
            self.load_csv(Path(path))

    def load_csv(self, filepath: Path) -> None:
        try:
            with filepath.open("r", encoding="utf-8-sig", newline="") as f:
                reader = csv.DictReader(f)
                headers = [h.strip() for h in (reader.fieldnames or [])]
                raw_rows = [
                    {h.strip(): (v.strip() if v is not None else "") for h, v in r.items()}
                    for r in reader
                ]
        except Exception as e:
            messagebox.showerror("Load Error", f"Could not read CSV:\n{e}")
            return

        if not headers or not raw_rows:
            messagebox.showwarning("Empty File", "The selected CSV has no data.")
            return

        seen = set()
        unique_rows = []
        for r in raw_rows:
            sig = tuple(r.get(h, "") for h in headers)
            if sig not in seen:
                seen.add(sig)
                unique_rows.append(r)

        self.headers = headers
        self.original_rows = unique_rows
        self.filtered_rows = list(unique_rows)
        key_cols = [c for c in DEFAULT_VISIBLE if c in headers]
        self.visible_cols = key_cols if key_cols else list(headers)
        self.active_filters = []
        self.sort_state = {"col": None, "asc": True}

        self.file_label.config(text=f"Loaded: {filepath.name}", foreground="green")
        self.col_combo["values"] = ["ALL COLUMNS"] + headers
        self.col_var.set("Resistance" if "Resistance" in headers else headers[0])
        self._refresh_table()

    def show_all_columns(self) -> None:
        if self.headers:
            self.visible_cols = list(self.headers)
            self._refresh_table()

    def show_key_columns(self) -> None:
        if self.headers:
            cols = [c for c in DEFAULT_VISIBLE if c in self.headers]
            self.visible_cols = cols if cols else list(self.headers)
            self._refresh_table()

    def _is_range_column(self, col: str) -> bool:
        if col in NUMERIC_COLS or col in RANGE_SPECIAL_COLS:
            return True
        non_empty = [r.get(col, "").strip() for r in self.filtered_rows if r.get(col, "").strip()]
        if not non_empty:
            return False
        parsed_ok = sum(1 for v in non_empty if parse_number(v) is not None)
        return parsed_ok >= 0.8 * len(non_empty)

    def apply_from_to_filter(self) -> None:
        if not self.original_rows:
            messagebox.showwarning("No Data", "Open a CSV file first.")
            return

        col = self.col_var.get()
        from_text = self.from_var.get().strip()
        to_text = self.to_var.get().strip()

        if not from_text and not to_text:
            messagebox.showinfo("Empty Filter", "Enter a From value, a To value, or both.")
            return

        # Text search across all columns when ALL COLUMNS is selected
        if col == "ALL COLUMNS":
            if from_text and to_text:
                messagebox.showwarning(
                    "Select a Column",
                    "Please choose a specific column (such as Resistance, Price, or Stock) for a From - To range.",
                )
                return
            needle = (from_text or to_text).lower()
            self.filtered_rows = [
                r for r in self.filtered_rows if any(needle in v.lower() for v in r.values())
            ]
            self.active_filters.append(f"[ALL COLUMNS contains '{from_text or to_text}']")
        elif self._is_range_column(col):
            low = parse_col_value(col, from_text) if from_text else None
            high = parse_col_value(col, to_text) if to_text else None

            if from_text and low is None:
                messagebox.showerror("Invalid From Value", f"'{from_text}' is not a valid value for '{col}'.")
                return
            if to_text and high is None:
                messagebox.showerror("Invalid To Value", f"'{to_text}' is not a valid value for '{col}'.")
                return
            if low is not None and high is not None and low > high:
                messagebox.showerror("Invalid Range", "The 'From' value cannot be greater than the 'To' value.")
                return

            def in_range(row: dict[str, str]) -> bool:
                cell_val = parse_col_value(col, row.get(col, ""))
                if cell_val is None:
                    return False
                if low is not None and cell_val < low:
                    return False
                if high is not None and cell_val > high:
                    return False
                return True

            self.filtered_rows = [r for r in self.filtered_rows if in_range(r)]
            range_desc = f"{from_text or 'min'} -> {to_text or 'max'}"
            self.active_filters.append(f"[{col}: {range_desc}]")
        else:
            # Text column: single value searches substring; both values filter alphabetically from -> to
            if from_text and to_text:
                low_s, high_s = from_text.lower(), to_text.lower()
                if low_s > high_s:
                    messagebox.showerror("Invalid Range", "'From' text comes after 'To' text alphabetically.")
                    return
                self.filtered_rows = [
                    r for r in self.filtered_rows if low_s <= r.get(col, "").strip().lower() <= high_s
                ]
                self.active_filters.append(f"[{col}: {from_text} -> {to_text}]")
            else:
                needle = (from_text or to_text).lower()
                self.filtered_rows = [r for r in self.filtered_rows if needle in r.get(col, "").lower()]
                self.active_filters.append(f"[{col} contains '{from_text or to_text}']")

        self.from_var.set("")
        self.to_var.set("")
        self._refresh_table()

    def reset_filters(self) -> None:
        if not self.original_rows:
            return
        self.filtered_rows = list(self.original_rows)
        self.active_filters = []
        self.sort_state = {"col": None, "asc": True}
        self.from_var.set("")
        self.to_var.set("")
        self._refresh_table()

    def sort_by(self, col: str) -> None:
        if not self.filtered_rows:
            return
        asc = not self.sort_state["asc"] if self.sort_state["col"] == col else True
        self.sort_state = {"col": col, "asc": asc}

        if self._is_range_column(col):
            non_null = [r for r in self.filtered_rows if parse_col_value(col, r.get(col, "")) is not None]
            nulls = [r for r in self.filtered_rows if parse_col_value(col, r.get(col, "")) is None]
            non_null.sort(key=lambda r: parse_col_value(col, r.get(col, "")) or 0.0, reverse=not asc)
            self.filtered_rows = non_null + nulls
        else:
            self.filtered_rows.sort(key=lambda r: r.get(col, "").lower(), reverse=not asc)

        self._refresh_table()

    def show_summary(self) -> None:
        if not self.filtered_rows:
            messagebox.showinfo("Summary", "No rows to summarize.")
            return
        prices = [p for p in (parse_number(r.get("Price", "")) for r in self.filtered_rows) if p is not None]
        mfrs = Counter(r.get("Mfr", "") for r in self.filtered_rows if r.get("Mfr", ""))
        lines = [f"Showing {len(self.filtered_rows)} of {len(self.original_rows)} rows\n"]
        if prices:
            lines.append(
                f"Price -> Mean: {statistics.mean(prices):.4f} | Median: {statistics.median(prices):.4f} | "
                f"Min: {min(prices):.4f} | Max: {max(prices):.4f}\n"
            )
        if mfrs:
            lines.append("Top Manufacturers:")
            for m, c in mfrs.most_common(10):
                lines.append(f"  - {m}: {c}")
        messagebox.showinfo("Dataset Summary", "\n".join(lines))

    def _refresh_table(self) -> None:
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = self.visible_cols

        for col in self.visible_cols:
            arrow = ""
            if self.sort_state["col"] == col:
                arrow = " ▲" if self.sort_state["asc"] else " ▼"
            self.tree.heading(col, text=f"{col}{arrow}", command=lambda c=col: self.sort_by(c))
            self.tree.column(col, width=130, minwidth=80, anchor="w")

        for r in self.filtered_rows:
            self.tree.insert("", "end", values=[r.get(c, "") for c in self.visible_cols])

        self.count_label.config(
            text=f"Rows: {len(self.filtered_rows)} / {len(self.original_rows)} | Cols: {len(self.visible_cols)}"
        )
        self.filter_label.config(
            text="Active Filters: " + (" AND ".join(self.active_filters) if self.active_filters else "None")
        )

    def _export_cols(self) -> list[str]:
        return self.visible_cols if self.export_visible_only.get() else self.headers

    def export_excel(self) -> None:
        if not self.filtered_rows:
            messagebox.showwarning("No Data", "No rows to export.")
            return
        save_path = filedialog.asksaveasfilename(
            initialdir=str(self.base_dir),
            initialfile="filtered_resistors.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return
        cols = self._export_cols()
        try:
            export_xlsx_stdlib(Path(save_path), cols, self.filtered_rows)
            messagebox.showinfo("Saved", f"Exported {len(self.filtered_rows)} rows to:\n{save_path}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Could not save Excel file:\n{e}")

    def export_csv(self) -> None:
        if not self.filtered_rows:
            messagebox.showwarning("No Data", "No rows to export.")
            return
        save_path = filedialog.asksaveasfilename(
            initialdir=str(self.base_dir),
            initialfile="filtered_resistors.csv",
            defaultextension=".csv",
            filetypes=[("CSV File", "*.csv")],
        )
        if not save_path:
            return
        cols = self._export_cols()
        try:
            with Path(save_path).open("w", encoding="utf-8", newline="") as f:
                writer = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
                writer.writeheader()
                writer.writerows(self.filtered_rows)
            messagebox.showinfo("Saved", f"Exported {len(self.filtered_rows)} rows to:\n{save_path}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Could not save CSV file:\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = ResistorViewerApp(root)
    root.mainloop()