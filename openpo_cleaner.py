"""
Open PO Report Cleaner
----------------------
Turns the daily "OpenPO_Report_<date>.xlsx" download into a cleaned workbook:

  Summary          - what was done, and every Property value (kept / removed)
  Clean Data       - columns H to R only, unwanted Property rows removed
  Brand x Product  - product names down the side, brands across the top,
                     total Order Qty in the cells
  Age over 15      - rows with Age Days greater than 15
  Age 15 or less   - rows with Age Days 15 or less (exactly 15 lands here)
  Stock vs Open PO - only when the smart stock file is picked too: each brand's
                     stock and open PO, with + to see its item codes

How to run: double-click (a file picker opens) or drag the report onto the
program. The result is saved next to the original as
"<original name> - Cleaned.xlsx" and opened automatically.

Values to remove are read from exclude_list.txt in the same folder as the
program, so they can be changed without touching this code.
"""

import os
import sys
import traceback
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- settings --
# Columns H to R of the download. Picked by name, so the tool still works if
# the column order changes; it stops with a clear message if one goes missing.
KEEP_COLUMNS = [
    "Po Date", "Po Type", "WhsCode", "Brand", "Property", "Sales Zone",
    "ItemCode", "Description", "Age Days", "OrderQty", "Order Value",
]
PROPERTY_COL = "Property"
BRAND_COL = "Brand"
PRODUCT_COL = "Description"
AGE_COL = "Age Days"
QTY_COL = "OrderQty"
AGE_LIMIT = 15  # "over" means > 15; 15 itself goes in the "15 or less" tab
EXCLUDE_FILE = "exclude_list.txt"

# Smart stock file (optional second file)
STOCK_SHEET = "Branch x Item"
STOCK_ITEM_COL = "Item"
STOCK_BRAND_COL = "Brand"
STOCK_CATEGORY_COL = "Category"   # exclude list is applied to this column
STOCK_QTY_COL = "Sellable"
PO_ITEM_COL = "ItemCode"
PO_OPEN_COL = "OpenQty"

DEFAULT_EXCLUDE_TEXT = """# Property values to remove, one per line. Lines starting with # are ignored.
Case
Crockery
Temper
Extended Warranty
"""

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FONT = Font(bold=True)
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")


# ----------------------------------------------------------------- helpers --
def app_folder() -> Path:
    """Folder holding the program (works for both .py and the built .exe)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def load_exclusions(folder: Path) -> list[str]:
    path = folder / EXCLUDE_FILE
    if not path.exists():
        path.write_text(DEFAULT_EXCLUDE_TEXT, encoding="utf-8")
    values = []
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if line and not line.startswith("#"):
            values.append(line)
    return values


def norm(value) -> str:
    return " ".join(str(value).split()).casefold()


def clean(src: Path, exclusions: list[str]) -> dict:
    raw = pd.read_excel(src, sheet_name=0)
    raw.columns = [str(c).strip() for c in raw.columns]

    missing = [c for c in KEEP_COLUMNS if c not in raw.columns]
    if missing:
        raise ValueError(
            "This file is missing these columns:\n  " + "\n  ".join(missing)
            + "\n\nMake sure you picked the Open PO report."
        )

    df = raw[KEEP_COLUMNS].copy()
    df = df.dropna(how="all")
    df["Po Date"] = pd.to_datetime(df["Po Date"], format="%d.%m.%Y", errors="coerce").fillna(
        pd.to_datetime(df["Po Date"], dayfirst=True, errors="coerce")
    )
    for col in (AGE_COL, QTY_COL, "Order Value"):
        df[col] = pd.to_numeric(df[col], errors="coerce")
    for col in (BRAND_COL, PROPERTY_COL, PRODUCT_COL):
        df[col] = df[col].fillna("(blank)").astype(str).str.strip()

    excl = {norm(v) for v in exclusions}
    removed_mask = df[PROPERTY_COL].map(norm).isin(excl)

    prop_counts = (
        df.groupby(PROPERTY_COL).agg(Rows=(QTY_COL, "size"), Qty=(QTY_COL, "sum")).reset_index()
        .assign(Status=lambda t: t[PROPERTY_COL].map(lambda v: "Removed" if norm(v) in excl else "Kept"))
        .sort_values(["Status", "Rows"], ascending=[False, False])
    )

    prop_brand = (
        df.groupby([PROPERTY_COL, BRAND_COL]).agg(Rows=(QTY_COL, "size"), Qty=(QTY_COL, "sum"))
        .reset_index().sort_values([PROPERTY_COL, "Rows", BRAND_COL], ascending=[True, False, True])
    )

    kept = df[~removed_mask].sort_values([BRAND_COL, PRODUCT_COL]).reset_index(drop=True)

    pivot = pd.pivot_table(
        kept, index=PRODUCT_COL, columns=BRAND_COL, values=QTY_COL,
        aggfunc="sum", margins=True, margins_name="Grand Total",
    )
    pivot.index.name = "Product Name"
    pivot.columns.name = None

    # Age tabs: brand A to Z, then product, then oldest first within a product
    age_order = dict(by=[BRAND_COL, PRODUCT_COL, AGE_COL], ascending=[True, True, False])
    over = kept[kept[AGE_COL] > AGE_LIMIT].sort_values(**age_order)
    upto = kept[kept[AGE_COL] <= AGE_LIMIT].sort_values(**age_order)
    no_age = kept[kept[AGE_COL].isna()]

    raw_kept = raw.loc[df.index[~removed_mask]]
    return dict(raw_rows=len(raw), df=df, raw_kept=raw_kept, kept=kept, removed=int(removed_mask.sum()),
                prop_counts=prop_counts, prop_brand=prop_brand, pivot=pivot, over=over, upto=upto,
                no_age=len(no_age), exclusions=exclusions)


def style_table(ws, number_formats=None, total_row=False, total_col=False):
    for cell in ws[1]:
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "B2" if total_col else "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    for idx, col in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 300)), 1):
        longest = max((len(str(c.value)) for c in col if c.value is not None), default=8)
        ws.column_dimensions[get_column_letter(idx)].width = min(max(longest + 2, 9), 55)
    if number_formats:
        headers = [c.value for c in ws[1]]
        for name, fmt in number_formats.items():
            if name in headers:
                letter = get_column_letter(headers.index(name) + 1)
                for cell in ws[letter][1:]:
                    cell.number_format = fmt
    if total_row:
        for cell in ws[ws.max_row]:
            cell.font, cell.fill = TOTAL_FONT, TOTAL_FILL
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row - 1}"
    if total_col:
        for row in ws.iter_rows(min_row=1, min_col=ws.max_column, max_col=ws.max_column):
            row[0].font = TOTAL_FONT
            if row[0].row > 1:
                row[0].fill = TOTAL_FILL


def is_stock_file(path: Path) -> bool:
    try:
        return STOCK_SHEET in pd.ExcelFile(path).sheet_names
    except Exception:
        return False


def stock_vs_openpo(stock_path: Path, res: dict, exclusions: list[str]) -> pd.DataFrame:
    """Rows for the Stock vs Open PO tab: one 'brand' row then its 'product' rows."""
    stock = pd.read_excel(stock_path, sheet_name=STOCK_SHEET)
    stock.columns = [str(c).strip() for c in stock.columns]
    need = [STOCK_ITEM_COL, STOCK_BRAND_COL, STOCK_CATEGORY_COL, STOCK_QTY_COL]
    missing = [c for c in need if c not in stock.columns]
    if missing:
        raise ValueError("The smart stock file is missing these columns:\n  " + "\n  ".join(missing))
    stock = stock.dropna(subset=[STOCK_BRAND_COL])
    stock = stock[stock[STOCK_BRAND_COL].astype(str).str.strip().str.upper() != "TOTAL"]
    excl = {norm(v) for v in exclusions}
    stock = stock[~stock[STOCK_CATEGORY_COL].fillna("").map(norm).isin(excl)].copy()
    stock[STOCK_BRAND_COL] = stock[STOCK_BRAND_COL].astype(str).str.strip()
    stock[STOCK_ITEM_COL] = stock[STOCK_ITEM_COL].astype(str).str.strip()
    stock[STOCK_QTY_COL] = pd.to_numeric(stock[STOCK_QTY_COL], errors="coerce").fillna(0)

    po = res["raw_kept"]
    if PO_OPEN_COL not in po.columns:
        raise ValueError(f"The Open PO report has no '{PO_OPEN_COL}' column.")
    po = po[[BRAND_COL, PO_ITEM_COL, PRODUCT_COL, PO_OPEN_COL]].copy()
    for col in (BRAND_COL, PO_ITEM_COL, PRODUCT_COL):
        po[col] = po[col].fillna("(blank)").astype(str).str.strip()
    po[PO_OPEN_COL] = pd.to_numeric(po[PO_OPEN_COL], errors="coerce").fillna(0)

    # One row per item code from either file; matched on Item (stock) = ItemCode (PO)
    st = (stock.groupby(STOCK_ITEM_COL)
          .agg(StockBrand=(STOCK_BRAND_COL, "first"), Stock=(STOCK_QTY_COL, "sum")))
    op = (po.groupby(PO_ITEM_COL)
          .agg(POBrand=(BRAND_COL, "first"), OpenPO=(PO_OPEN_COL, "sum")))
    items = st.join(op, how="outer")
    items.index.name = "Item"
    items = items.reset_index()
    items["Brand"] = items["StockBrand"].fillna(items["POBrand"])
    items[["Stock", "OpenPO"]] = items[["Stock", "OpenPO"]].fillna(0)

    rows = []
    for brand in sorted(items["Brand"].unique(), key=str.casefold):
        sub = items[items["Brand"] == brand].sort_values("Item", key=lambda c: c.str.casefold())
        rows.append(("brand", brand, sub["Stock"].sum(), sub["OpenPO"].sum()))
        for t in sub.itertuples(index=False):
            rows.append(("product", t.Item, t.Stock, t.OpenPO))
    return pd.DataFrame(rows, columns=["level", "Brand", "Stock", "Open PO"])


def write_stock_tab(wb, table: pd.DataFrame):
    ws = wb.create_sheet("Stock vs Open PO")
    ws.sheet_properties.outlinePr.summaryBelow = False
    for col, name in enumerate(["Brand / Item Code", "Stock", "Open PO"], 1):
        cell = ws.cell(row=1, column=col, value=name)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
    brands = table[table.level == "brand"]
    r = 2
    for col, val in enumerate(["Grand Total", brands["Stock"].sum(), brands["Open PO"].sum()], 1):
        cell = ws.cell(row=r, column=col, value=val)
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        if col > 1:
            cell.number_format = "#,##0"
    r += 1
    last_brand_row = None
    for t in table.itertuples(index=False):
        ws.cell(row=r, column=1, value=t.Brand)
        ws.cell(row=r, column=2, value=t.Stock).number_format = "#,##0"
        ws.cell(row=r, column=3, value=t[3]).number_format = "#,##0"
        if t.level == "brand":
            for c in range(1, 4):
                ws.cell(row=r, column=c).font = TOTAL_FONT
                ws.cell(row=r, column=c).fill = TOTAL_FILL
            last_brand_row = r
        else:
            ws.cell(row=r, column=1).alignment = Alignment(indent=2)
            ws.row_dimensions[r].outlineLevel = 1
            ws.row_dimensions[r].hidden = True
            ws.row_dimensions[last_brand_row].collapsed = True
        r += 1
    ws.freeze_panes = "A3"
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 12


def write_property_breakdown(ws, start, res):
    """Property list on the Summary tab. Each Property row has a + button in
    the left margin; clicking it shows that Property's brands and counts."""
    ws.cell(row=start, column=1, value="All Property values in this report").font = TOTAL_FONT
    ws.cell(row=start, column=2,
            value="Click the + on the left of a row to see its brands").font = Font(italic=True, color="595959")
    for col, name in enumerate(["Property / Brand", "Rows", "Order Qty", "Status"], 1):
        ws.cell(row=start + 1, column=col, value=name)
    ws.sheet_properties.outlinePr.summaryBelow = False  # + button sits on the Property row
    brands = res["prop_brand"]
    r = start + 2
    for _, p in res["prop_counts"].iterrows():
        prop = p[PROPERTY_COL]
        for col, val in enumerate([prop, int(p["Rows"]), p["Qty"], p["Status"]], 1):
            cell = ws.cell(row=r, column=col, value=val)
            cell.font = TOTAL_FONT
            cell.fill = TOTAL_FILL
        ws.cell(row=r, column=3).number_format = "#,##0"
        ws.row_dimensions[r].collapsed = True  # so Excel shows + (closed), not -
        r += 1
        for _, b in brands[brands[PROPERTY_COL] == prop].iterrows():
            ws.cell(row=r, column=1, value=b[BRAND_COL]).alignment = Alignment(indent=2)
            ws.cell(row=r, column=2, value=int(b["Rows"]))
            ws.cell(row=r, column=3, value=b["Qty"]).number_format = "#,##0"
            ws.row_dimensions[r].outlineLevel = 1
            ws.row_dimensions[r].hidden = True
            r += 1


def write_output(src: Path, res: dict, stock_table=None) -> Path:
    out = src.with_name(f"{src.stem} - Cleaned.xlsx")
    try:
        if out.exists():
            out.unlink()  # fails if it is open in Excel
    except PermissionError:
        out = src.with_name(f"{src.stem} - Cleaned {datetime.now():%H%M%S}.xlsx")

    fmts = {"Po Date": "DD-MM-YYYY", "Order Value": "#,##0.00", QTY_COL: "#,##0", AGE_COL: "0"}

    summary = [
        ("Source file", src.name),
        ("Created", datetime.now().strftime("%d-%m-%Y %H:%M")),
        ("Rows in download", res["raw_rows"]),
        ("Rows removed (Property in exclude list)", res["removed"]),
        ("Rows kept (Clean Data tab)", len(res["kept"])),
        (f"Rows with Age over {AGE_LIMIT}", len(res["over"])),
        (f"Rows with Age {AGE_LIMIT} or less", len(res["upto"])),
        ("Values being removed", ", ".join(res["exclusions"]) or "(none)"),
    ]
    if res["no_age"]:
        summary.append(("Rows with no Age Days (not in either age tab)", res["no_age"]))

    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        pd.DataFrame(summary, columns=["Item", "Value"]).to_excel(xw, sheet_name="Summary", index=False)
        start = len(summary) + 3
        res["kept"].to_excel(xw, sheet_name="Clean Data", index=False)
        res["pivot"].reset_index().to_excel(xw, sheet_name="Brand x Product", index=False)
        res["over"].to_excel(xw, sheet_name=f"Age over {AGE_LIMIT}", index=False)
        res["upto"].to_excel(xw, sheet_name=f"Age {AGE_LIMIT} or less", index=False)

        wb = xw.book
        ws = wb["Summary"]
        write_property_breakdown(ws, start, res)
        for cell in ws[1] + ws[start + 1]:
            cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        ws.column_dimensions["A"].width = 46
        ws.column_dimensions["B"].width = 60
        ws.column_dimensions["C"].width = 12
        ws.column_dimensions["D"].width = 12

        for name in ("Clean Data", f"Age over {AGE_LIMIT}", f"Age {AGE_LIMIT} or less"):
            style_table(wb[name], fmts)
        if stock_table is not None:
            write_stock_tab(wb, stock_table)
        pv = wb["Brand x Product"]
        style_table(pv, total_row=True, total_col=True)
        pv.row_dimensions[1].height = 32
        for col in range(2, pv.max_column + 1):
            pv.column_dimensions[get_column_letter(col)].width = 11
    return out


# -------------------------------------------------------------------- main --
def pick_files():
    if len(sys.argv) > 1:
        return [Path(a) for a in sys.argv[1:]]
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk()
    root.withdraw()
    names = filedialog.askopenfilenames(
        title="Choose the Open PO report (Ctrl+click to add the smart stock file too)",
        filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
    )
    root.destroy()
    return [Path(n) for n in names]


def message(title, text, error=False):
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        (messagebox.showerror if error else messagebox.showinfo)(title, text)
        root.destroy()
    except Exception:
        print(f"{title}\n{text}")


def main():
    try:
        files = pick_files()
        if not files:
            return
        stock_files = [f for f in files if is_stock_file(f)]
        po_files = [f for f in files if f not in stock_files]
        if len(po_files) != 1 or len(stock_files) > 1:
            message("Open PO Cleaner",
                    "Please pick one Open PO report, and optionally one smart stock file.",
                    error=True)
            return
        src = po_files[0]
        exclusions = load_exclusions(app_folder())
        res = clean(src, exclusions)
        stock_table = stock_vs_openpo(stock_files[0], res, exclusions) if stock_files else None
        out = write_output(src, res, stock_table)
        if os.name == "nt":
            os.startfile(out)  # opens the result in Excel
        else:
            print(f"Saved: {out}")
    except PermissionError:
        message("Open PO Cleaner", "The file is open in another program.\n"
                "Close it in Excel and try again.", error=True)
    except Exception as exc:
        log = app_folder() / "error_log.txt"
        log.write_text(traceback.format_exc(), encoding="utf-8")
        message("Open PO Cleaner", f"Something went wrong:\n\n{exc}\n\n"
                f"Details were saved to {log.name}.", error=True)


if __name__ == "__main__":
    main()
