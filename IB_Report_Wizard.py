# ============================================================
# Minimal UI Pipeline Runner (single-file, main-driven)
# - Pick 5 input files (Avnet Report..Target IB Products)
# - Edit config (JSON) inline
# - Filter Avnet Reportby date and by Target IB Products Report values
# - Add one column from HP Report and one from SAP MP1
# - Add multiple columns from MBP Report
# - Add FSE columns by Country (configurable constants)
# - Save results with timestamp + log, auto-open folder
# ============================================================

# 1) Imports
import os
import logging
import pandas as pd
from datetime import datetime , date
import tkinter as tk
from tkinter import (
    BooleanVar, Checkbutton, Frame, StringVar, Tk, Toplevel, Label, RIGHT,
    filedialog, messagebox,ttk
)
from copy import deepcopy
from tkinter.font import nametofont
from collections import Counter


# 2) Hard-coded defaults (user can edit in UI)
DEFAULT_CONFIG = {
    # Step 1: which columns to keep from Avnet Report
    "report1_keep": ["ShipDate", "Material Description", "12NC (Avnet)", "SerialNo", "Ship To Address", "OA Number"],

    # Avnet Report date filter
    "report1_date_filters": {
        "enabled": True,
        "date_col": "ShipDate",
        "min_year": 2025,
        "min_month": 1
    },

    # Report1←Report5 value filter
    "filter_r1_r5": {
        "enabled": True,
        "r1_field": "12NC (Avnet)",  # field in Avnet Report
        "r5_field": "12NC"        # field in Target IB Products Report
    },

    # Joins
    "r2": {
        "left_key":  "SerialNo",       # in Avnet Report/base
        "right_key": "SerialNumber",   # in HP Report
        "value_col": "TechInfo_PrimMACAddr",
        "dest_name": "TechID"
    },

    "r3": {
        "left_key":  "OA Number",      # in Avnet Report/base
        "right_key": "SD Document",    # in SAP MP1
        "value_col": "Item (SD)",
        "dest_name": "Line"
    },

    # MBP Report: multiple columns to bring
    "r4": {
        "left_key":  "OA Number",
        "right_key": "SSD Sales Order",
        # If a string with commas sneaks in, we'll split it at runtime.
        "value_cols": ["Material" , "Serial Number (Sales Order)" , "FU Country (ZB)"],
        # We'll rename any columns that exist in the merge result:
        "rename": {"Material": "6N", "Serial Number (Sales Order)": "SN", "FU Country (ZB)": "Country"}
    },

    # Post: add two FSE columns by Country
    "FSE_columns": {
        "country_col": "Country",
        "first": {
            "name": "Primary FSE",
            "values": {"US": "Shane Zundel", "CA": "Ben Knappett"}
        },
        "second": {
            "name": "Secondry FSE",
            "values": {"US": "Gregory Gorring", "CA": "Ben Knappett"}
        }
    }
}

# ------ Utility Functions-------

# 1. Minimal loader (no extra helpers elsewhere) ---
def load_any(path, **kwargs):
    """
    Read CSV or Excel (xlsx/xlsm/xls/xlsb) as strings, first sheet only for Excel.
    - Preserves IDs (leading zeros, no scientific notation)
    - Works with macro-enabled .xlsm and legacy .xls
    """
    ext = os.path.splitext(path)[1].lower()

    if ext == ".csv":
        return pd.read_csv(
            path,
            dtype="string",        # keep IDs intact
            keep_default_na=False, # "NA" stays literal text; empty cells still become NA
            na_filter=True,
            **kwargs
        )

    # Excel family: force first sheet
    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        try:
            return pd.read_excel(
                path,
                sheet_name=0,       # first worksheet only
                dtype="string",
                keep_default_na=False,
                engine="openpyxl",  # handles xlsx/xlsm/xltx/xltm
                **kwargs
            )
        except ImportError as e:
            raise ImportError(
                "Reading .xlsx/.xlsm requires 'openpyxl'. Install it and try again."
            ) from e

    if ext == ".xls":
        try:
            return pd.read_excel(
                path, sheet_name=0, dtype="string", keep_default_na=False, engine="xlrd", **kwargs
            )
        except Exception as e:  # broader than ImportError
            raise RuntimeError(
                "Reading .xls requires 'xlrd' < 2.0 (or convert the file to .xlsx)."
            ) from e

    raise ValueError(f"Unsupported file type: {ext or '(no extension)'}")

# 2. Clean OA Number
def clean_oa_number(df, col, src_name="DataFrame"):
    if col not in df.columns:
         raise KeyError(f"{src_name} is missing required column: {col}")

    s_raw = df[col].astype("string")

    # 1) Strip leading/trailing blanks
    s = s_raw.str.strip()

    # 2) Remove hyphens
    s = s.str.replace("-", "", regex=False)
    s = s.str.replace(r"\s+", "", regex=True)

    # 3) Remove all non-digit characters (just in case)
    digits = s.str.replace(r"\D", "", regex=True)

    # 4) Save cleaned 
    df[col] = digits
    return df

# 3.Clean Serial No
def clean_serial_no (df, col, src_name="DataFrame"):
    if col not in df.columns:
        raise KeyError(f"{src_name} is missing required column: {col}")


    s_raw = df[col].astype("string")

    # 1) Strip leading/trailing blanks
    s = s_raw.str.strip()

    # 2) Remove hyphens
    s = s.str.replace("-", "", regex=False)
    s = s.str.replace(r"\s+", "", regex=True)

    # 4) Save cleaned 
    df[col] = s
    return df


# 4. Clean 12NC Column 
def clean_12nc_column(df, col, src_name="DataFrame"):
    if col not in df.columns:
        raise KeyError(f"{src_name} is missing required column: {col}")

    s_raw = df[col].astype("string")

    # 1) Strip outer spaces
    s = s_raw.str.strip()

    # 2) Remove hyphens and ALL whitespace (inside too)
    s = s.str.replace("-", "", regex=False)
    s = s.str.replace(r"\s+", "", regex=True)

    # 3) Keep digits only (defensive against stray chars)
    digits = s.str.replace(r"\D", "", regex=True)

    # 4) If more than 12 digits → invalid; if fewer → left-pad with zeros
    len_digits = digits.str.len()
    too_long = len_digits > 12

    cleaned = digits.where(~too_long)  # keep only those not too long
    cleaned = cleaned.fillna("")       # protect zfill
    cleaned = cleaned.str.zfill(12)    # pad to exactly 12

    # 5) Final validity: exactly 12 digits and not marked too_long
    valid = (~too_long) & cleaned.str.fullmatch(r"\d{12}")

    # 6) Write back; keep an audit column
    df[col] = cleaned
    # Optional: log quick stats (if you use logging)
    try:
        bad = (~valid).sum()
        if bad:
            logging.warning("12NC cleanup: %d invalid rows (too long or not 12 digits after cleaning).", bad)
    except Exception:
        pass

    return df



# 5. Helper coercions
def ensure_string(df, cols):
        for c in cols:
            if c in df.columns:
                df[c] = df[c].astype("string")
        return df

def coerce_dates(df, cols):
        for c in cols:
            if c in df.columns:
                df[c] = pd.to_datetime(df[c], errors="coerce")
        return df

# 6. Scrollable Frame
class ScrollFrame(ttk.Frame):
    """A ttk.Frame inside a scrollable Canvas with a vertical scrollbar."""
    def __init__(self, parent, **kwargs):
        super().__init__(parent, **kwargs)

        self.canvas = tk.Canvas(self, highlightthickness=0)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.vsb.set)

        self.vsb.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        # The real content goes in this child frame:
        self.body = ttk.Frame(self.canvas)
        self._body_id = self.canvas.create_window((0, 0), window=self.body, anchor="nw")

        # Keep scrollregion and width synced
        self.body.bind("<Configure>", self._on_body_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)

        # Mouse wheel only when hovering
        self.body.bind("<Enter>", lambda e: self._bind_mousewheel())
        self.body.bind("<Leave>", lambda e: self._unbind_mousewheel())

    def _on_body_configure(self, event):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event):
        # Make inner frame width follow canvas width
        self.canvas.itemconfigure(self._body_id, width=event.width)

    # Cross-platform wheel support
    def _on_mousewheel(self, event):
        if event.delta:  # Windows/macOS
            self.canvas.yview_scroll(int(-event.delta / 120), "units")
        else:            # Linux: Button-4/5
            if event.num == 4:
                self.canvas.yview_scroll(-3, "units")
            elif event.num == 5:
                self.canvas.yview_scroll(3, "units")

    def _bind_mousewheel(self):
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)  # Win/mac
        self.canvas.bind_all("<Button-4>", self._on_mousewheel)    # Linux up
        self.canvas.bind_all("<Button-5>", self._on_mousewheel)    # Linux down

    def _unbind_mousewheel(self):
        self.canvas.unbind_all("<MouseWheel>")
        self.canvas.unbind_all("<Button-4>")
        self.canvas.unbind_all("<Button-5>")

# 7. Read headers
def read_headers(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        cols = pd.read_csv(path, nrows=0).columns
    elif ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        cols = pd.read_excel(path, nrows=0, sheet_name=0, engine="openpyxl").columns
    elif ext == ".xls":
        cols = pd.read_excel(path, nrows=0, sheet_name=0, engine="xlrd").columns
    else:
        raise ValueError(f"Unsupported file type for headers: {ext or '(no extension)'}")
    return [str(c).strip() for c in cols]


# 8. Listbox helpers
def to_listbox(lb: tk.Listbox, values: list[str], preselect: list[str] | None = None):
    lb.delete(0, "end")
    for v in values:
        lb.insert("end", v)
    if preselect:
        idxs = [i for i, v in enumerate(values) if v in preselect]
        for i in idxs:
            lb.selection_set(i)

# Get selected items from a listboxs
def selected_from_listbox(lb: tk.Listbox) -> list[str]:
    return [lb.get(i) for i in lb.curselection()]

# 9. Year/Month ranges

def years_range(start: int = 2000, end: int | None = None) -> list[str]:
    """Inclusive list of years as strings, from start..end (defaults to current year)."""
    if end is None:
        end = date.today().year
    if start > end:
        # choose: swap or raise; swapping is friendliest for UI
        start, end = end, start
    return [str(y) for y in range(start, end + 1)]

def months_range() -> list[str]:
    return [str(m) for m in range(1, 13)]

# 10. Pick and Order widget
class PickAndOrder(ttk.Frame):
    def __init__(self, parent, all_items, preselect=None,
                 title_left="Available", title_right="Selected", height=12, width=34):
        super().__init__(parent)
        self.all_items = [str(x) for x in all_items]
        self.selected = [x for x in (preselect or []) if x in self.all_items]
        self.filter_var = tk.StringVar(value="")

        # Layout
        self.columnconfigure(0, weight=1)
        self.columnconfigure(2, weight=1)

        # Left (available)
        ttk.Label(self, text=title_left).grid(row=0, column=0, sticky="w")
        ent = ttk.Entry(self, textvariable=self.filter_var, width=width)
        ent.grid(row=1, column=0, sticky="we", pady=(0,4))
        self.lb_avail = tk.Listbox(self, selectmode="extended", height=height, width=width, exportselection=False)
        self.lb_avail.grid(row=2, column=0, sticky="nsew")

        # Middle buttons
        mid = ttk.Frame(self)
        mid.grid(row=2, column=1, padx=8)
        ttk.Button(mid, text="Add →", command=self._add).grid(row=0, column=0, pady=2, sticky="ew")
        ttk.Button(mid, text="← Remove", command=self._remove).grid(row=1, column=0, pady=2, sticky="ew")
        ttk.Separator(mid, orient="horizontal").grid(row=2, column=0, sticky="ew", pady=6)
        ttk.Button(mid, text="Add All »", command=self._add_all).grid(row=3, column=0, pady=2, sticky="ew")
        ttk.Button(mid, text="« Clear", command=self._clear).grid(row=4, column=0, pady=2, sticky="ew")
        ttk.Separator(mid, orient="horizontal").grid(row=5, column=0, sticky="ew", pady=6)
        ttk.Button(mid, text="↑ Up", command=self._move_up).grid(row=6, column=0, pady=2, sticky="ew")
        ttk.Button(mid, text="↓ Down", command=self._move_down).grid(row=7, column=0, pady=2, sticky="ew")

        # Right (selected)
        ttk.Label(self, text=title_right).grid(row=0, column=2, sticky="w")
        self.lb_sel = tk.Listbox(self, selectmode="extended", height=height, width=width, exportselection=False)
        self.lb_sel.grid(row=2, column=2, sticky="nsew")

        # Bindings
        self.filter_var.trace_add("write", lambda *_: self._refresh_avail())
        self.lb_avail.bind("<Double-Button-1>", lambda e: self._add())
        self.lb_sel.bind("<Double-Button-1>", lambda e: self._remove())

        # Init
        self._refresh_all()

    # Public method
    def get_selected(self) -> list[str]:
        """Return selected items in the order they appear on the right."""
        return [self.lb_sel.get(i) for i in range(self.lb_sel.size())]

    # Internals
    def _refresh_avail(self):
        filt = self.filter_var.get().strip().lower()
        chosen = set(self.get_selected())
        avail = [x for x in self.all_items if x not in chosen and (filt in x.lower())]
        self.lb_avail.delete(0, "end")
        for x in avail:
            self.lb_avail.insert("end", x)

    def _refresh_selected(self):
        self.lb_sel.delete(0, "end")
        for x in self.selected:
            self.lb_sel.insert("end", x)

    def _refresh_all(self):
        # right first from self.selected; left from all_items minus selected
        self._refresh_selected()
        self._refresh_avail()

    def _add(self):
        picks = [self.lb_avail.get(i) for i in self.lb_avail.curselection()]
        for p in picks:
            if p not in self.selected:
                self.selected.append(p)
        self._refresh_all()

    def _remove(self):
        picks = set(self.lb_sel.get(i) for i in self.lb_sel.curselection())
        self.selected = [x for x in self.selected if x not in picks]
        self._refresh_all()

    def _add_all(self):
        # add everything currently visible in the left
        all_left = [self.lb_avail.get(i) for i in range(self.lb_avail.size())]
        for p in all_left:
            if p not in self.selected:
                self.selected.append(p)
        self._refresh_all()

    def _clear(self):
        self.selected = []
        self._refresh_all()

    def _move_up(self):
        sel_idx = list(self.lb_sel.curselection())
        if not sel_idx: return
        for i in sel_idx:
            if i == 0: continue
            self.selected[i-1], self.selected[i] = self.selected[i], self.selected[i-1]
        # keep selection on moved items
        self._refresh_selected()
        for i in [max(0, j-1) for j in sel_idx]:
            self.lb_sel.selection_set(i)

    def _move_down(self):
        sel_idx = list(self.lb_sel.curselection())
        if not sel_idx: return
        for i in reversed(sel_idx):
            if i >= len(self.selected)-1: continue
            self.selected[i+1], self.selected[i] = self.selected[i], self.selected[i+1]
        self._refresh_selected()
        for i in [min(len(self.selected)-1, j+1) for j in sel_idx]:
            self.lb_sel.selection_set(i)


# 3) Program Execution (main)
def main():

    # Timestamp for this run
    ts = datetime.now().strftime("%m-%d-%Y__%H-%M-%S")   # e.g., 8-21-2025__14-03-09

    # metrics collector
    metrics = {
        "timestamp": ts,
        "files": {},
        "rows_raw": {},
        "rows_after_filter": None,
        "join_matches": {},   # per-lookup and per-column for MBP
    }
    
    # --- TK init ---
    root = Tk()
    # Make everything larger
    root.call("tk", "scaling", 1.2)             # 1.0–1.4 is typical; tweak to taste

    nametofont("TkDefaultFont").configure(size=13)
    nametofont("TkTextFont").configure(size=13)
    nametofont("TkHeadingFont").configure(size=13)

    # Ensure ttk widgets use the bigger default
    ttk.Style(root).configure(".", font=nametofont("TkDefaultFont"))

    root.withdraw()
    root.attributes("-topmost", True)

    # --- Welcome / start ---
    proceed = messagebox.askyesno(
        "Welcome To the IB Report Wizard",
        "This Wizard will:\n"
        "• Let you pick 5 files (4 Data sources and 1 Filter)\n"
        "• Let you set the configuration \n"
        "• Filter The leading Avnet Report by date & by Target IB products\n"
        "• Enrich from HP, MP1 & MBP Reports\n"
        "• Add FSE columns per Country\n\n"
        "Let the Magic Begin?"
    )
    if not proceed:
        return

    # --- Pick files (Avnet Report..Target IB Products Report) ---
    def pick_file(title):
        path = filedialog.askopenfilename(
            title=title,
            filetypes=[
            ("Data files", "*.csv *.xlsx *.xls *.xlsm"),
            ("CSV", "*.csv"),
            ("Excel", "*.xlsx *.xls *.xlsm"),
            ("All files", "*.*"),
            ],
        )
        if not path:
            raise FileNotFoundError(f"No file selected for: {title}")
        return path

    try:
        r1_path = pick_file("Choose Leading Avnet Report")
        r2_path = pick_file("Choose HP Report")
        r3_path = pick_file("Choose MP1 Report")
        r4_path = pick_file("Choose MBP Report")
        r5_path = pick_file("Choose Target IB Products List")
    except Exception as e:
        messagebox.showerror("Error", str(e))
        return

    # Confirm selection
    confirm = messagebox.askyesno(
        "Confirm",
        "Proceed with these files?\n\n"
        f"Avnet Report: {os.path.basename(r1_path)}\n"
        f"HP Report: {os.path.basename(r2_path)}\n"
        f"MP1 Report: {os.path.basename(r3_path)}\n"
        f"MBP Report: {os.path.basename(r4_path)}\n"
        f"Target IB Products List: {os.path.basename(r5_path)}\n"
    )
    if not confirm:
        messagebox.showinfo("Cancelled", "Operation cancelled.")
        return   

    # record file names
    metrics["files"] = {
        "Avnet Report": os.path.basename(r1_path),
        "HP Report": os.path.basename(r2_path),
        "MP1 Report": os.path.basename(r3_path),
        "MBP Report": os.path.basename(r4_path),
        "Target IB Products": os.path.basename(r5_path),
    }


    # Folder where the first data file lives
    data_dir = os.path.abspath(os.path.dirname(r1_path))

    # Parent of that folder (the "father folder")
    parent_dir = os.path.dirname(data_dir) or os.getcwd()

    # Results folder in the parent directory
    results_dir = os.path.join(parent_dir, f"Results_{ts}")
    os.makedirs(results_dir, exist_ok=True)

    log_path = os.path.join(results_dir, f"log_{ts}.txt")
    logging.basicConfig(
    filename=log_path,
    level=logging.INFO,
    format="%(asctime)s | %(message)s",
    )
    logging.info("Run started.")


    # === Build choices from ACTUAL headers ===
    try:
        r1_cols = read_headers(r1_path)
        r2_cols = read_headers(r2_path)
        r3_cols = read_headers(r3_path)
        r4_cols = read_headers(r4_path)
        r5_cols = read_headers(r5_path)
    except Exception as e:
        messagebox.showerror("Header Read Error", f"Could not read headers: {e}")
        return

    # Preselections from DEFAULT_CONFIG
    cfg_defaults = deepcopy(DEFAULT_CONFIG)
    r1_keep_default = cfg_defaults["report1_keep"]
    r1_date = cfg_defaults["report1_date_filters"]
    r1r5 = cfg_defaults["filter_r1_r5"]
    r2d = cfg_defaults["r2"]
    r3d = cfg_defaults["r3"]
    r4d = cfg_defaults["r4"]
    fse_d = cfg_defaults["FSE_columns"]

    # ---------------- Step 1: Select columns from dropdowns ----------------
    sel = {
        "r1_keep": list(r1_keep_default),
        "date_enabled": bool(r1_date["enabled"]),
        "date_col": r1_date["date_col"],
        "min_year": str(r1_date["min_year"]),
        "min_month": str(r1_date["min_month"]),
        "r1r5_enabled": bool(r1r5["enabled"]),
        "r1_field": r1r5["r1_field"],
        "r5_field": r1r5["r5_field"],
        "r2_left": r2d["left_key"],
        "r2_right": r2d["right_key"],
        "r2_value": r2d["value_col"],
        "r3_left": r3d["left_key"],
        "r3_right": r3d["right_key"],
        "r3_value": r3d["value_col"],
        "r4_left": r4d["left_key"],
        "r4_right": r4d["right_key"],
        "r4_values": list(r4d["value_cols"]),
        "country_col": fse_d.get("country_col", "Country"),
        # FSE user inputs (US/CA only)
        "fse_us_primary": fse_d["first"]["values"].get("US", ""),
        "fse_ca_primary": fse_d["first"]["values"].get("CA", ""),
        "fse_us_secondary": fse_d["second"]["values"].get("US", ""),
        "fse_ca_secondary": fse_d["second"]["values"].get("CA", ""),
    }

    # Fix any defaults not present in headers
    def pick_valid(val, choices, fallback=None):
        return val if val in choices else (fallback if fallback is not None else (choices[0] if choices else ""))

    sel["date_col"] = pick_valid(sel["date_col"], r1_cols)
    sel["r1_field"] = pick_valid(sel["r1_field"], r1_cols)
    sel["r5_field"] = pick_valid(sel["r5_field"], r5_cols)
    sel["r2_left"]  = pick_valid(sel["r2_left"], r1_cols)
    sel["r2_right"] = pick_valid(sel["r2_right"], r2_cols)
    sel["r2_value"] = pick_valid(sel["r2_value"], r2_cols)
    sel["r3_left"]  = pick_valid(sel["r3_left"], r1_cols)
    sel["r3_right"] = pick_valid(sel["r3_right"], r3_cols)
    sel["r3_value"] = pick_valid(sel["r3_value"], r3_cols)
    sel["r4_left"]  = pick_valid(sel["r4_left"], r1_cols)
    sel["r4_right"] = pick_valid(sel["r4_right"], r4_cols)
    sel["country_col"] = pick_valid(sel["country_col"], r1_cols + r4_cols + ["Country"])

    # UI
    win1 = Toplevel(root)
    win1.title("Step 1 — Field Configuration")
    win1.geometry("1000x700")
    win1.attributes("-topmost", True)

    sf1 = ScrollFrame(win1)
    sf1.pack(fill="both", expand=True, padx=12, pady=12)
    frm = sf1.body  # <- build your UI on this frame (grid/labels/etc.)

    row = 0
    def label(text):
        nonlocal row
        Label(frm, text=text, font=("Arial", 11, "bold")).grid(row=row, column=0, sticky="w", pady=(12,4))
        row += 1

    def add_combo(lbl, values, var_val):
        nonlocal row
        Label(frm, text=lbl).grid(row=row, column=0, sticky="e", padx=(10,6), pady=3)
        var = StringVar(value=var_val)
        cb = ttk.Combobox(frm, values=values, textvariable=var, state="readonly", width=45)
        cb.grid(row=row, column=1, sticky="w", padx=(0,10), pady=3)

        # Windows / macOS wheel → scroll the canvas instead of changing the combo
        cb.bind("<MouseWheel>", lambda e: "break")
        row += 1
        return var

    def add_check(lbl, init=False):
        nonlocal row
        var = BooleanVar(value=init)
        Checkbutton(frm, text=lbl, variable=var).grid(row=row, column=0, columnspan=2, sticky="w", padx=10, pady=3)
        row += 1
        return var

    
    # R1 keep list (pick & order)
    label("Avnet Report — Columns to keep")
    r1_picker = PickAndOrder(frm, r1_cols, preselect=sel["r1_keep"],
                            title_left="Available", title_right="Selected (output order)")
    r1_picker.grid(row=row, column=0, columnspan=2, sticky="we", padx=4)
    row += 1


    # Date filter
    label("Avnet Report — Date filter")
    v_date_en = add_check("Enable date filter", sel["date_enabled"])
    v_date_col = add_combo("Date column:", r1_cols, sel["date_col"])
    v_year = add_combo("Minimum year (YYYY):", years_range(), sel["min_year"])
    v_month = add_combo("Minimum month (1-12):", months_range(), sel["min_month"])

    # R1 <- R5 filter
    label("Filter Avnet Report by values present in Target IB Products Report")
    v_r1r5_en = add_check("Enable keep-only filter", sel["r1r5_enabled"])
    v_r1_field = add_combo("Avnet Report field:", r1_cols, sel["r1_field"])
    v_r5_field = add_combo("Target IB Products field:", r5_cols, sel["r5_field"])

    # R2
    label("HP Report — Single column lookup")
    v_r2_left  = add_combo("Base (Avnet) key:", r1_cols, sel["r2_left"])
    v_r2_right = add_combo("HP key:", r2_cols, sel["r2_right"])
    v_r2_value = add_combo("HP column to bring:", r2_cols, sel["r2_value"])

    # R3
    label("SAP MP1 — Single column lookup")
    v_r3_left  = add_combo("Base (Avnet) key:", r1_cols, sel["r3_left"])
    v_r3_right = add_combo("SAP MP1 key:", r3_cols, sel["r3_right"])
    v_r3_value = add_combo("SAP MP1 column to bring:", r3_cols, sel["r3_value"])

    # R4 (multi-column)
    label("MBP Report — Multi-column lookup")
    v_r4_left  = add_combo("Base (Avnet) key:", r1_cols, sel["r4_left"])
    v_r4_right = add_combo("SAP MBP key:", r4_cols, sel["r4_right"])

    label("MBP Report — Columns to bring")
    r4_picker = PickAndOrder(frm, r4_cols, preselect=sel["r4_values"],
                         title_left="Available", title_right="Selected (merge → rename)")
    r4_picker.grid(row=row, column=0, columnspan=2, sticky="we", padx=4)
    row += 1

    # FSE
    label("Post — FSE columns (by Country)")
    v_country_col = add_combo("Country column in base:", list(dict.fromkeys(["Country"] + r1_cols + r4_cols)), sel["country_col"])

    Label(frm, text="Primary FSE (US):").grid(row=row, column=0, sticky="e", padx=(10,6), pady=3)
    v_us_p = StringVar(value=sel["fse_us_primary"])
    ttk.Entry(frm, textvariable=v_us_p, width=48).grid(row=row, column=1, sticky="w", pady=3) 
    row += 1
    Label(frm, text="Primary FSE (CA):").grid(row=row, column=0, sticky="e", padx=(10,6), pady=3)
    v_ca_p = StringVar(value=sel["fse_ca_primary"])
    ttk.Entry(frm, textvariable=v_ca_p, width=48).grid(row=row, column=1, sticky="w", pady=3)
    row += 1
    Label(frm, text="Secondary FSE (US):").grid(row=row, column=0, sticky="e", padx=(10,6), pady=3)
    v_us_s = StringVar(value=sel["fse_us_secondary"])
    ttk.Entry(frm, textvariable=v_us_s, width=48).grid(row=row, column=1, sticky="w", pady=3)
    row += 1
    Label(frm, text="Secondary FSE (CA):").grid(row=row, column=0, sticky="e", padx=(10,6), pady=3)
    v_ca_s = StringVar(value=sel["fse_ca_secondary"])
    ttk.Entry(frm, textvariable=v_ca_s, width=48).grid(row=row, column=1, sticky="w", pady=3)
    row += 1

    # Buttons
    next_clicked = {"ok": False}
    def go_next():
        sel["r1_keep"]   = r1_picker.get_selected()
        sel["date_enabled"] = bool(v_date_en.get())
        sel["date_col"]  = v_date_col.get()
        sel["min_year"]  = v_year.get()
        sel["min_month"] = v_month.get()
        sel["r1r5_enabled"] = bool(v_r1r5_en.get())
        sel["r1_field"]  = v_r1_field.get()
        sel["r5_field"]  = v_r5_field.get()
        sel["r2_left"]   = v_r2_left.get()
        sel["r2_right"]  = v_r2_right.get()
        sel["r2_value"]  = v_r2_value.get()
        sel["r3_left"]   = v_r3_left.get()
        sel["r3_right"]  = v_r3_right.get()
        sel["r3_value"]  = v_r3_value.get()
        sel["r4_left"]   = v_r4_left.get()
        sel["r4_right"]  = v_r4_right.get()
        sel["r4_values"] = r4_picker.get_selected()
        sel["country_col"] = v_country_col.get()
        sel["fse_us_primary"] = v_us_p.get().strip()
        sel["fse_ca_primary"] = v_ca_p.get().strip()
        sel["fse_us_secondary"] = v_us_s.get().strip()
        sel["fse_ca_secondary"] = v_ca_s.get().strip()

        if not sel["r1_keep"]:
            messagebox.showerror("Missing selection", "- Pick at least one column to keep from Avnet Report.\n"
            "- Or make sure that Avnet Report is not empty.", parent=win1)
            return
        if not sel["r4_values"]:
            messagebox.showerror("Missing selection", "Pick at least one MBP column to bring.", parent=win1)
            return

        next_clicked["ok"] = True
        win1.destroy()

    btns = Frame(frm)
    btns.grid(row=row, column=0, columnspan=2, sticky="e", pady=12)
    ttk.Button(btns, text="Next ▶", command=go_next).pack(side=RIGHT, padx=6)
    ttk.Button(btns, text="Cancel", command=win1.destroy).pack(side=RIGHT, padx=6)

    win1.grab_set()
    root.wait_window(win1)
    if not next_clicked["ok"]:
        messagebox.showinfo("Cancelled", "Operation cancelled.")
        return

    # ---------------- Step 2: Rename only what was chosen ----------------
    rename_data = {
        "r2": {"src": sel["r2_value"], "dest": r2d.get("dest_name", sel["r2_value"])},
        "r3": {"src": sel["r3_value"], "dest": r3d.get("dest_name", sel["r3_value"])},
        "r4": {src: (r4d.get("rename", {}).get(src, src)) for src in sel["r4_values"]},
    }

    win2 = Toplevel(root)
    win2.title("Step 2 — Rename your selected columns")
    win2.geometry("1000x300")
    win2.attributes("-topmost", True)

    sf2 = ScrollFrame(win2)
    sf2.pack(fill="both", expand=True, padx=12, pady=12)
    frm2 = sf2.body
    r = 0
    Label(frm2, text="Rename your selected columns", font=("Arial", 11, "bold")).grid(row=r, column=0, sticky="w")
    r += 1

    # R2 rename
    Label(frm2, text=f"HP column to bring: {rename_data['r2']['src']}  → Output name:").grid(row=r, column=0, sticky="e", padx=6, pady=3)
    v_r2_dest = StringVar(value=rename_data["r2"]["dest"])
    ttk.Entry(frm2, textvariable=v_r2_dest, width=40).grid(row=r, column=1, sticky="w")
    r += 1
    # R3 rename
    Label(frm2, text=f"SAP MP1 column to bring: {rename_data['r3']['src']}  → Output name:").grid(row=r, column=0, sticky="e", padx=6, pady=3)
    v_r3_dest = StringVar(value=rename_data["r3"]["dest"])
    ttk.Entry(frm2, textvariable=v_r3_dest, width=40).grid(row=r, column=1, sticky="w")
    r += 1

    Label(frm2, text="MBP multi-column renames", font=("Arial", 11, "bold")).grid(row=r, column=0, sticky="w", pady=(12,4))
    r += 1

    r4_entries = {}
    for src in sel["r4_values"]:
        Label(frm2, text=f"{src} →").grid(row=r, column=0, sticky="e", padx=6, pady=2)
        var = StringVar(value=rename_data["r4"].get(src, src))
        ent = ttk.Entry(frm2, textvariable=var, width=40)
        ent.grid(row=r, column=1, sticky="w", pady=2)
        r4_entries[src] = var
        r += 1

    applied = {"ok": False}
    def apply_renames():
        rename_map = {src: var.get().strip() or src for src, var in r4_entries.items()}
        # Build final cfg from selections + renames
        new_cfg = {
            "report1_keep": sel["r1_keep"],
            "report1_date_filters": {
                "enabled": bool(sel["date_enabled"]),
                "date_col": sel["date_col"],
                "min_year": int(sel["min_year"]),
                "min_month": int(sel["min_month"]),
            },
            "filter_r1_r5": {
                "enabled": bool(sel["r1r5_enabled"]),
                "r1_field": sel["r1_field"],
                "r5_field": sel["r5_field"],
            },
            "r2": {
                "left_key":  sel["r2_left"],
                "right_key": sel["r2_right"],
                "value_col": sel["r2_value"],
                "dest_name": v_r2_dest.get().strip() or sel["r2_value"],
            },
            "r3": {
                "left_key":  sel["r3_left"],
                "right_key": sel["r3_right"],
                "value_col": sel["r3_value"],
                "dest_name": v_r3_dest.get().strip() or sel["r3_value"],
            },
            "r4": {
                "left_key":  sel["r4_left"],
                "right_key": sel["r4_right"],
                "value_cols": sel["r4_values"],
                "rename": rename_map,
            },
            "FSE_columns": {
                "country_col": sel["country_col"],
                "first":  {"name": "Primary FSE",   "values": {"US": sel["fse_us_primary"],   "CA": sel["fse_ca_primary"]}},
                "second": {"name": "Secondary FSE", "values": {"US": sel["fse_us_secondary"], "CA": sel["fse_ca_secondary"]}},
            },
        }
        # quick sanity
        if not new_cfg["report1_keep"]:
            messagebox.showerror("Invalid", "Pick at least one column to keep from Avnet Report.", parent=win2)
            return
        if not new_cfg["r4"]["value_cols"]:
            messagebox.showerror("Invalid", "Pick at least one MBP column.", parent=win2)
            return
        if new_cfg["report1_date_filters"]["min_month"] not in range(1,13):
            messagebox.showerror("Invalid", "Month must be 1..12.", parent=win2)
            return

        # publish
        global cfg
        cfg = new_cfg
        applied["ok"] = True
        win2.destroy()

    btns2 = Frame(frm2)
    btns2.grid(row=r, column=0, columnspan=2, sticky="e", pady=12)
    ttk.Button(btns2, text="Apply", command=apply_renames).pack(side=RIGHT, padx=6)
    ttk.Button(btns2, text="Cancel", command=win2.destroy).pack(side=RIGHT, padx=6)

    win2.grab_set()
    root.wait_window(win2)
    if not applied["ok"]:
        messagebox.showinfo("Cancelled", "Operation cancelled.")
        return

        
    # --- Progress window ---
    prog = Toplevel(root)
    prog.title("Processing…")
    prog.geometry("560x200")
    prog.attributes("-topmost", True)
    prog.resizable(False, False)
    lbl = Label(prog, text="⏳ Starting…", font=("Arial", 12), justify="center")
    lbl.pack(expand=True, padx=20, pady=20)
    prog.update()

    def set_status(msg):
        lbl.config(text=f"{msg}\n\n⚠️ Do not close this window until done.")
        prog.update()
        logging.info(msg)

    # --- Guardrails: file lock checks (cross-platform, stdlib only) ---
    def file_in_use(path):
        """
        Returns True if the file appears to be locked/open by another process.
        Uses advisory locks where available; falls back to PermissionError.
        """
        if not os.path.isfile(path):
            return True
        try:
            # Open read+binary to probe lock status
            with open(path, "rb+") as f:
                if os.name == "nt":
                    import msvcrt
                    try:
                        msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
                        msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
                    except OSError:
                        return True
            return False
        except PermissionError:
            return True
        except Exception:
            # If anything odd happens, be conservative
            return True

    def ensure_not_locked(paths: list[str], label: str):
        locked = [p for p in paths if file_in_use(p)]
        if locked:
            raise PermissionError(
                f"The following {label} file(s) look open/locked:\n- " + "\n- ".join(locked) +
                "\n\nClose them and try again."
            )

    
    # --- Ensure input files are not locked ---
    try:
        set_status("Checking input files are closed...")
        ensure_not_locked([r1_path, r2_path, r3_path, r4_path, r5_path], "input")
    except Exception as e:
        messagebox.showerror("File In Use", str(e))
        return
    
   

    # --- Load files ---
    try:
        set_status("Reading inputs…")
        df1 = load_any(r1_path)
        df1 = df1.dropna(how="all").drop_duplicates()
        if df1.empty:
            raise ValueError("Avnet Report is empty or contains only NaN rows.")
        df2 = load_any(r2_path)
        if df2.empty:
            raise ValueError("HP Report is empty or contains only NaN rows.")
        df3 = load_any(r3_path)
        if df3.empty:
            raise ValueError("MP1 Report is empty or contains only NaN rows.")
        df4 = load_any(r4_path)
        if df4.empty:
            raise ValueError("MBP Report is empty or contains only NaN rows.")
        df5 = load_any(r5_path)
        if df5.empty:
            raise ValueError("Target IB Products List is empty or contains only NaN rows.")
        
        # After each df is loaded successfully:
        metrics["rows_raw"]["Avnet Report"] = len(df1)
        metrics["rows_raw"]["HP Report"] = len(df2)
        metrics["rows_raw"]["MP1 Report"] = len(df3)
        metrics["rows_raw"]["MBP Report"] = len(df4)
        metrics["rows_raw"]["Target IB Products"] = len(df5)

    except Exception as e:
        prog.destroy()
        messagebox.showerror("Read Error", str(e))
        return
    
    # Keep IDs as strings everywhere (prevents scientific notation / dropped zeros)
    df1 = ensure_string(df1, ["12NC (Avnet)", "OA Number", "SerialNo"])
    df2 = ensure_string(df2, ["SerialNumber"])
    df3 = ensure_string(df3, ["SD Document"])
    df4 = ensure_string(df4, ["SSD Sales Order"])
    df5 = ensure_string(df5, ["12NC"])

    # Parse dates once, consistently
    df1 = coerce_dates(df1, ["ShipDate"])


    # --- Normalize key columns (IDs, OA, serials) ---
    try:
        set_status("Cleaning key columns…")

        # Avnet (base)
        df1 = clean_12nc_column(df1, "12NC (Avnet)",src_name="Avnet Report")
        df1 = clean_oa_number(df1, "OA Number",src_name="Avnet Report")
        df1 = clean_serial_no(df1, "SerialNo",src_name="Avnet Report")

        # HP
        df2 = clean_serial_no(df2, "SerialNumber",src_name="HP Report")

        # SAP MP1
        df3 = clean_oa_number(df3, "SD Document",src_name="SAP MP1 Report")

        # MBP
        df4 = clean_oa_number(df4, "SSD Sales Order",src_name="MBP Report")

        # Target IB Products
        df5 = clean_12nc_column(df5, "12NC",src_name="Target IB Products Report")

    except KeyError as e:
        # A required column wasn't found by one of the cleaners
        try:
            prog.destroy()
        except Exception:
            pass
        logging.exception("Missing column while cleaning")
        messagebox.showerror(
            "Column Error",
            f"{e}\n\nHow to fix:\n"
            "• Open the indicated file and check the exact header on the FIRST worksheet.\n"
            "• Make sure the spelling and spaces match exactly (e.g., 'OA Number').\n"
            "• If the header changed, select the correct column in Step 1."
        )
        return

    except Exception as e:
        # Any other unexpected issue while cleaning
        try:
            prog.destroy()
        except Exception:
            pass
        logging.exception("Unexpected error while cleaning")
        messagebox.showerror(
            "Cleaning Error",
            f"Something went wrong while preparing the data:\n{e}\n\n"
            "Tip: check the log file in the results folder for details."
        )
        return


    # --- Filters FIRST ---
    try:
        # Avnet Reportdate filter
        if cfg.get("report1_date_filters", {}).get("enabled", False):
            set_status("Filtering Avnet Report by date…")
            dspec = cfg["report1_date_filters"]
            dc = dspec["date_col"]
            if dc not in df1.columns:
                raise KeyError(f"Avnet Report missing date column: {dc}")
            s = pd.to_datetime(df1[dc], errors="coerce")
            cutoff = datetime(int(dspec["min_year"]), int(dspec["min_month"]), 1)
            mask = s.notna() & (s >= pd.Timestamp(cutoff))
            df1 = df1.loc[mask].copy()
    
        # Avnet Report<- Target IB Products Report keep-only filter
        if cfg.get("filter_r1_r5", {}).get("enabled", False):
            set_status("Filtering Avnet Report by values from Target IB Products Report…")
            fr = cfg["filter_r1_r5"]
            r1_field = fr["r1_field"]
            r5_field = fr["r5_field"]
            if r1_field not in df1.columns:
                    raise KeyError(f"Avnet Report missing field: {r1_field}")
            if r5_field not in df5.columns:
                    raise KeyError(f"Target IB Products Report missing field: {  r5_field}")
            allowed = set(df5[r5_field].dropna().astype(str))
            df1 = df1[df1[r1_field].astype(str).isin(allowed)].copy()

        if df1.empty:
            raise ValueError("Avnet Report is empty after filtering.")
        # ✅ record count after filters
        metrics["rows_after_filter"] = len(df1)
    
    except Exception as e:
        prog.destroy()
        messagebox.showerror("Filter Error", str(e))
        return

    # --- Build base from Avnet Report---
    try:
        set_status("Building base from Avnet Report…")
        keep = cfg["report1_keep"]
        for c in keep:
            if c not in df1.columns:
                raise KeyError(f"Avnet Report missing required column: {c}")
        base = df1[keep].copy()
        base.drop_duplicates(inplace=True)
    except Exception as e:
        prog.destroy()
        messagebox.showerror("Base Error", str(e))
        return

    # --- Enrichment: gather ALL matches but keep one base row (block expansion) ---
    try:
        set_status("Enriching from HP / SAP MP1 / MBP (all matches, block expansion)…")

        # --- config handles / names ---
        j_hp  = cfg["r2"]  # HP: single value column
        j_mp1 = cfg["r3"]  # MP1: single value column
        j_mbp = cfg["r4"]  # MBP: multi-column values

        hp_left   = j_hp["left_key"]     # in base
        hp_right  = j_hp["right_key"]    # in df2
        hp_value  = j_hp["value_col"]
        hp_dest   = (j_hp.get("dest_name") or hp_value).strip() or hp_value

        mp1_left  = j_mp1["left_key"]
        mp1_right = j_mp1["right_key"]
        mp1_value = j_mp1["value_col"]
        mp1_dest  = (j_mp1.get("dest_name") or mp1_value).strip() or mp1_value

        mbp_left  = j_mbp["left_key"]
        mbp_right = j_mbp["right_key"]

        # flatten value_cols to a clean list
        vcols = []
        for v in j_mbp["value_cols"]:
            if isinstance(v, str) and "," in v:
                vcols.extend([x.strip() for x in v.split(",") if x.strip()])
            else:
                vcols.append(v)

        # guard: required columns exist
        # HP
        for c in (hp_right, hp_value):
            if c not in df2.columns:
                raise KeyError(f"HP Report missing column: {c}")
        if hp_left not in base.columns:
            raise KeyError(f"Base missing left key for HP Report: {hp_left}")

        # MP1
        for c in (mp1_right, mp1_value):
            if c not in df3.columns:
                raise KeyError(f"SAP MP1 missing column: {c}")
        if mp1_left not in base.columns:
            raise KeyError(f"Base missing left key for SAP MP1: {mp1_left}")

        # MBP
        need_mbp = [mbp_right] + vcols
        for c in need_mbp:
            if c not in df4.columns:
                raise KeyError(f"MBP Report missing column: {c}")
        if mbp_left not in base.columns:
            raise KeyError(f"Base missing left key for MBP Report: {mbp_left}")

        # --- helpers ---
        def uniq_preserve(seq):
            """Unique items in order, skip NaNs/empties."""
            out = []
            seen = set()
            for x in seq:
                if pd.isna(x) or (isinstance(x, str) and x.strip() == ""):
                    continue
                if x not in seen:
                    seen.add(x)
                    out.append(x)
            return out

        # --- precompute match dictionaries ---

        # HP: map right_key -> list of unique values
        hp_map = (
            df2[[hp_right, hp_value]]
            .dropna(subset=[hp_right])
            .drop_duplicates(subset=[hp_right, hp_value], keep="first")
            .groupby(hp_right)[hp_value]
            .apply(lambda s: uniq_preserve(s.astype("string")))
            .to_dict()
        )

        # MP1: map right_key -> list of unique values
        mp1_map = (
            df3[[mp1_right, mp1_value]]
            .dropna(subset=[mp1_right])
            .drop_duplicates(subset=[mp1_right, mp1_value], keep="first")
            .groupby(mp1_right)[mp1_value]
            .apply(lambda s: uniq_preserve(s.astype("string")))
            .to_dict()
        )

        # MBP: map right_key -> DataFrame of unique rows (vcols)
        # NOTE: we'll apply renames after merging, to keep alignment per match-row
        mbp_groups = (
            df4[need_mbp]
            .dropna(subset=[mbp_right])
            .drop_duplicates(subset=need_mbp, keep="first")
            .groupby(mbp_right)
        )
        # Build dict: key -> DataFrame (vcols only), index 0..n-1
        mbp_rows_by_key = {k: g[vcols].reset_index(drop=True) for k, g in mbp_groups}

        # Resolve name collisions for dest columns before we build rows
        # (stay consistent with your previous rule)
        if hp_dest in base.columns:
            hp_dest = f"{hp_dest}_HP"
        if mp1_dest in base.columns:
            mp1_dest = f"{mp1_dest}_MP1"

        # MBP rename map (only for columns we will bring)
        rn = j_mbp.get("rename") or {}
        mbp_out_cols = [rn.get(src, src) for src in vcols]

        # --- construct expanded output rows ---
        base_cols = list(base.columns)  # keep your chosen keep/order
        out_cols = base_cols + [hp_dest, mp1_dest] + mbp_out_cols
        out_rows = []

        # --- ensure unique output column names before proceeding ---
        name_counts = Counter(out_cols)
        dups = [name for name, cnt in name_counts.items() if cnt > 1]
        if dups:
            raise ValueError(
                "Duplicate output column names after renaming/selection:\n"
                f" - " + "\n - ".join(dups) + "\n\n"
                "Fix by adjusting the output names in Step 2 (Rename) or the MBP rename map."
            )


        # Ensure string typing for keys to avoid mismatches
        base = base.copy()
        for c in (hp_left, mp1_left, mbp_left):
            if c in base.columns:
                base[c] = base[c].astype("string")

        # Iterate base and build a block of rows per base record
        for _, brow in base.iterrows():
            key_hp   = brow[hp_left]
            key_mp1  = brow[mp1_left]
            key_mbp  = brow[mbp_left]

            hp_vals  = hp_map.get(key_hp, []) if key_hp is not  pd.isna(key_hp)  else []
            mp1_vals = mp1_map.get(key_mp1, []) if key_mp1 is not pd.isna(key_mp1) else []
            mbp_tbl  = mbp_rows_by_key.get(key_mbp) if not pd.isna(key_mbp) else None

            h = max(1, len(hp_vals), len(mp1_vals), (len(mbp_tbl) if mbp_tbl is not None else 0))

            for i in range(h):
                row_out = {}

                # base columns: fill only on first row of the block
                for c in base_cols:
                    row_out[c] = brow[c] if i == 0 else ""

                # HP value
                row_out[hp_dest] = hp_vals[i] if i < len(hp_vals) else pd.NA

                # MP1 value
                row_out[mp1_dest] = mp1_vals[i] if i < len(mp1_vals) else pd.NA

                # MBP multi-columns (aligned per MBP match row i)
                for src, outc in zip(vcols, mbp_out_cols):
                    if mbp_tbl is not None and i < len(mbp_tbl):
                        row_out[outc] = mbp_tbl.iloc[i][src]
                    else:
                        row_out[outc] = pd.NA

                out_rows.append(row_out)

        # Materialize expanded base
        base = pd.DataFrame(out_rows, columns=out_cols)

        # Standardize Country after rename (now MBP columns may have been renamed to 'Country')
        if "Country" in base.columns:
            base["Country"] = base["Country"].astype("string").str.strip().str.upper()

        # Update metrics (counts of non-null values in brought fields)
        metrics["join_matches"][f"HP->{hp_dest}"]   = int(base[hp_dest].notna().sum())
        metrics["join_matches"][f"MP1->{mp1_dest}"] = int(base[mp1_dest].notna().sum())
        for outc in mbp_out_cols:
            if outc in base.columns:
                metrics["join_matches"][f"MBP->{outc}"] = int(base[outc].notna().sum())

    except Exception as e:
        prog.destroy()
        messagebox.showerror("Enrichment Error", str(e))
        return


    # --- Post: FSE columns from Country ---
    try:
        fse = cfg.get("FSE_columns", {})
        first = fse.get("first") or {}
        second = fse.get("second") or {}
        set_status("Adding FSE columns (by Country)…")
        country_col = fse["country_col"]
        if country_col not in base.columns:
            raise KeyError(f"Base missing country column: {country_col}")
        # FIRST
        c1 = first.get("name", "Primary FSE")
        c2 = second.get("name", "Secondary FSE")

        # Standardize Country column
        base[country_col] = base[country_col].astype("string").str.strip().str.upper()

        # Normalize mapping keys too
        first_vals  = {str(k).strip().upper(): v for k, v in (first.get("values") or {}).items()}
        second_vals = {str(k).strip().upper(): v for k, v in (second.get("values") or {}).items()}

        # Map safely
        s1 = base[country_col].map(first_vals)
        s2 = base[country_col].map(second_vals)
        
        base[c1] = s1.fillna("")
        base[c2] = s2.fillna("")

        

    except Exception as e:
        prog.destroy()
        messagebox.showerror("FSE Error", str(e))
        return

    # --- Final tidy & save ---
    try:
        set_status("Finalizing & saving…")

        out_prefix = "Final_Report"
        stem = f"{out_prefix}_{ts}"
        out_path = os.path.join(results_dir, f"{stem}.xlsx")

        # Build Summary sheet (key metrics)
        summary_rows = []

        # Files
        summary_rows.append(["Timestamp", metrics["timestamp"]])
        for k, v in metrics["files"].items():
            summary_rows.append([f"File – {k}", v])

        # Row counts
        if metrics["rows_raw"]:
            summary_rows.append(["", ""])  # spacer
            summary_rows.append(["Row Counts (Raw)", ""])
            for k, v in metrics["rows_raw"].items():
                summary_rows.append([k, v])
        if metrics["rows_after_filter"] is not None:
            summary_rows.append(["Avnet rows after filters", metrics["rows_after_filter"]])

        # Joins
        if metrics["join_matches"]:
            summary_rows.append(["", ""])  # spacer
            summary_rows.append(["Join Matches (non-null in brought fields)", ""])
            for k, v in metrics["join_matches"].items():
                summary_rows.append([k, v])


        # Quick narrative
        summary_rows.append(["", ""])
        summary_rows.append(["Notes",
                            "Rows are counted after reading inputs and after applying filters. "
                            "Join counts show how many final rows received a non-null value for each brought field."])

        summary_df = pd.DataFrame(summary_rows, columns=["Metric", "Value"])

        # Build Configuration sheet (flatten cfg and selections)
        def _stringify(v):
            if isinstance(v, (list, tuple)):
                return ", ".join(map(str, v))
            if isinstance(v, dict):
                # shallow stringify – good enough for this UI
                return "; ".join(f"{kk}={vv}" for kk, vv in v.items())
            return str(v)

        config_rows = [
            ["Report1 keep (order)", _stringify(cfg["report1_keep"])],
            ["Date filter enabled", cfg["report1_date_filters"]["enabled"]],
            ["Date column", cfg["report1_date_filters"]["date_col"]],
            ["Min year", cfg["report1_date_filters"]["min_year"]],
            ["Min month", cfg["report1_date_filters"]["min_month"]],
            ["R1←R5 filter enabled", cfg["filter_r1_r5"]["enabled"]],
            ["R1 field", cfg["filter_r1_r5"]["r1_field"]],
            ["R5 field", cfg["filter_r1_r5"]["r5_field"]],
            ["HP left key", cfg["r2"]["left_key"]],
            ["HP right key", cfg["r2"]["right_key"]],
            ["HP value column", cfg["r2"]["value_col"]],
            ["HP output name", cfg["r2"]["dest_name"]],
            ["MP1 left key", cfg["r3"]["left_key"]],
            ["MP1 right key", cfg["r3"]["right_key"]],
            ["MP1 value column", cfg["r3"]["value_col"]],
            ["MP1 output name", cfg["r3"]["dest_name"]],
            ["MBP left key", cfg["r4"]["left_key"]],
            ["MBP right key", cfg["r4"]["right_key"]],
            ["MBP columns to bring", _stringify(cfg["r4"]["value_cols"])],
            ["MBP renames", _stringify(cfg["r4"].get("rename", {}))],
            ["FSE country column", cfg["FSE_columns"]["country_col"]],
            ["FSE first name", cfg["FSE_columns"]["first"]["name"]],
            ["FSE first values", _stringify(cfg["FSE_columns"]["first"]["values"])],
            ["FSE second name", cfg["FSE_columns"]["second"]["name"]],
            ["FSE second values", _stringify(cfg["FSE_columns"]["second"]["values"])],
        ]
        config_df = pd.DataFrame(config_rows, columns=["Setting", "Value"])

        # Helper: autosize columns for nice display
        def _autosize(writer, df, sheet_name, pad=2):
            ws = writer.sheets[sheet_name]
            for i, col in enumerate(df.columns):
                max_len = max(
                    [len(str(col))] +
                    [len(str(x)) for x in df[col].astype(str).tolist()]
                )
                ws.set_column(i, i, max_len + pad)

        # Save to Excel with extra sheets
        try:
            with pd.ExcelWriter(
                out_path,
                engine="xlsxwriter",
                datetime_format="m/d/yyyy h:mm:ss AM/PM",
                date_format="m/d/yyyy",
            ) as w:
                base.to_excel(w, index=False, sheet_name="Final Report")
                summary_df.to_excel(w, index=False, sheet_name="Summary")
                config_df.to_excel(w, index=False, sheet_name="Configuration")
                # autosize
                _autosize(w, base.head(100), "Final Report")  # sample to avoid giant width on massive sheets
                _autosize(w, summary_df, "Summary")
                _autosize(w, config_df, "Configuration")
        except Exception as e:
            logging.warning("Excel save failed (%s); falling back to CSV.", e)
            # Fallback CSVs
            base.to_csv(out_path.replace(".xlsx", ".csv"), index=False)
            summary_df.to_csv(out_path.replace(".xlsx", "_SUMMARY.csv"), index=False)
            config_df.to_csv(out_path.replace(".xlsx", "_CONFIG.csv"), index=False)

        prog.destroy()
        messagebox.showinfo("Done", f"Saved:\n{out_path}")
        logging.info("Saved: %s", out_path)

        try:
            os.startfile(results_dir)
        except Exception as e:
            logging.warning("Could not open folder: %s", e)

    except Exception as e:
        prog.destroy()
        messagebox.showerror("Save Error", str(e))
        return


    try:
        root.destroy()
    except:
        pass

if __name__ == "__main__":
    main()
