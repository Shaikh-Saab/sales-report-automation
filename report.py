"""Sales report automation.

Reads every Excel/CSV export in a folder (one per branch, each with its own
column names, date formats and quirks), cleans and merges them, and writes a
single formatted Excel report with KPIs, charts, summaries and a data-issues log.

Usage:
    python report.py                              # sample_data/ -> reports/
    python report.py --input exports/ --output reports/November.xlsx
"""
from __future__ import annotations

import argparse
import logging
import math
import re
import sys
from datetime import date, datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

log = logging.getLogger("report")

# Standard column -> every header spelling we accept for it.
ALIASES: dict[str, set[str]] = {
    "date": {"date", "order date", "sale date", "invoice date", "transaction date"},
    "product": {"product", "item", "product name", "item name", "sku name"},
    "qty": {"qty", "quantity", "units", "units sold"},
    "unit_price": {"unit price", "price", "price (pkr)", "rate", "unit price (pkr)"},
    "customer_type": {"customer type", "segment", "channel", "customer segment"},
}
ALIAS_LOOKUP = {alias: std for std, aliases in ALIASES.items() for alias in aliases}
STD_COLS = list(ALIASES)
SUPPORTED = {".csv", ".xlsx", ".xls"}

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")


# --------------------------------------------------------------------------- #
# Reading
# --------------------------------------------------------------------------- #
def _norm(value: object) -> str:
    return re.sub(r"\s+", " ", str(value)).strip().lower()


def read_export(path: Path) -> pd.DataFrame:
    """Read one export, auto-detecting the header row and mapping column names."""
    if path.suffix.lower() == ".csv":
        raw = pd.read_csv(path, header=None, dtype=str, keep_default_na=False,
                          skip_blank_lines=False, encoding="utf-8-sig")
    else:
        # keep_default_na=False so values like "N/A" reach the issues log as written
        raw = pd.read_excel(path, header=None, dtype=object, keep_default_na=False)

    header_row = next(
        (i for i in range(min(len(raw), 25))
         if len({ALIAS_LOOKUP.get(_norm(v)) for v in raw.iloc[i] if pd.notna(v)} - {None}) >= 3),
        None,
    )
    if header_row is None:
        raise ValueError("could not find a header row with recognisable column names")

    columns, seen = [], set()
    for j, value in enumerate(raw.iloc[header_row]):
        std = ALIAS_LOOKUP.get(_norm(value)) if pd.notna(value) else None
        columns.append(std if std and std not in seen else f"_ignored_{j}")
        seen.add(std)
    missing = set(STD_COLS) - seen
    if missing:
        raise ValueError(f"missing required columns: {', '.join(sorted(missing))}")

    df = raw.iloc[header_row + 1:].copy()
    df.columns = columns
    df = df[STD_COLS]
    df.insert(0, "source_row", df.index + 1)  # 1-based row number as seen in Excel
    df.insert(0, "source_file", path.name)
    df.insert(0, "branch", path.stem.replace("_", " ").strip().title())
    return df


# --------------------------------------------------------------------------- #
# Cleaning
# --------------------------------------------------------------------------- #
def _is_blank(value: object) -> bool:
    return value is None or (isinstance(value, float) and math.isnan(value)) or str(value).strip() == ""


def parse_date(value: object) -> pd.Timestamp:
    if _is_blank(value):
        return pd.NaT
    if isinstance(value, (datetime, date)):
        return pd.Timestamp(value).normalize()
    text = str(value).strip()
    if re.match(r"^\d{4}-\d{1,2}-\d{1,2}", text):  # ISO: year first
        return pd.to_datetime(text[:10], format="%Y-%m-%d", errors="coerce")
    return pd.to_datetime(text, dayfirst=True, errors="coerce")  # local dd/mm/yyyy


def to_number(value: object) -> float:
    if _is_blank(value):
        return np.nan
    if isinstance(value, (int, float)):
        return float(value)
    text = re.sub(r"(?i)\b(rs\.?|pkr)|[,\s]", "", str(value))
    try:
        return float(text)
    except ValueError:
        return np.nan


def _clean_text(value: object) -> str | None:
    return None if _is_blank(value) else re.sub(r"\s+", " ", str(value)).strip()


def clean(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, int]:
    """Return (clean rows, issues log, number of blank rows dropped)."""
    blank = df[STD_COLS].map(_is_blank).all(axis=1)
    df = df[~blank].copy()
    raw = df[STD_COLS].copy()

    # Unify spelling: map each product (case-insensitive) to its most common form.
    df["product"] = df["product"].map(_clean_text)
    key = df["product"].str.lower()
    canonical = df["product"].groupby(key).agg(lambda s: s.value_counts().idxmax())
    df["product"] = key.map(canonical)

    df["customer_type"] = df["customer_type"].map(_clean_text).str.title()
    df["date"] = df["date"].map(parse_date)
    df["qty"] = df["qty"].map(to_number)
    df["unit_price"] = df["unit_price"].map(to_number)

    reason = pd.Series(np.select(
        [
            df["date"].isna(),
            df["product"].isna(),
            df["qty"].isna(),
            df["qty"] <= 0,
            df["unit_price"].isna() | (df["unit_price"] <= 0),
        ],
        [
            "Invalid or missing date",
            "Missing product",
            "Missing quantity",
            "Zero/negative quantity (return?)",
            "Missing or invalid price",
        ],
        default="",
    ), index=df.index)

    keys = ["branch", "date", "product", "qty", "unit_price", "customer_type"]
    valid = reason == ""
    duplicate = valid & df.duplicated(subset=keys, keep="first") & df[keys].notna().all(axis=1)
    reason[duplicate] = "Exact duplicate (removed)"

    flagged = reason != ""
    details = raw[flagged].apply(
        lambda r: "; ".join(f"{c}={'' if _is_blank(r[c]) else r[c]}" for c in STD_COLS), axis=1
    )
    issues = pd.DataFrame({
        "Source File": df.loc[flagged, "source_file"],
        "Source Row": df.loc[flagged, "source_row"],
        "Issue": reason[flagged],
        "Original Values": details,
    }).sort_values(["Source File", "Source Row"]).reset_index(drop=True)

    good = df[~flagged].copy()
    good["qty"] = good["qty"].astype(int)
    good["revenue"] = good["qty"] * good["unit_price"]
    good = good.sort_values(["date", "branch"]).reset_index(drop=True)
    return good, issues, int(blank.sum())


# --------------------------------------------------------------------------- #
# Report
# --------------------------------------------------------------------------- #
NUMBER_FORMATS = {
    "Revenue (PKR)": "#,##0",
    "Unit Price (PKR)": "#,##0",
    "Avg Unit Price (PKR)": "#,##0",
    "Share": "0.0%",
    "Date": "dd-mmm-yyyy",
    "Orders": "#,##0",
    "Units": "#,##0",
}


def _style_table(ws, header_row: int = 1, money_cols_from: int | None = None) -> None:
    for cell in ws[header_row]:
        if cell.value is None:
            continue
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        fmt = NUMBER_FORMATS.get(str(cell.value))
        if fmt is None and money_cols_from and cell.column >= money_cols_from:
            fmt = "#,##0"
        if fmt:
            for row in ws.iter_rows(min_row=header_row + 1, min_col=cell.column, max_col=cell.column):
                row[0].number_format = fmt
    for col_cells in ws.iter_cols(min_row=header_row):
        longest = max((len(str(c.value)) for c in col_cells[:300] if c.value is not None), default=0)
        letter = get_column_letter(col_cells[0].column)
        ws.column_dimensions[letter].width = min(max(longest + 3, 11), 70)


def build_tables(data: pd.DataFrame) -> dict[str, pd.DataFrame]:
    total = data["revenue"].sum()

    branches = (data.groupby("branch")
                .agg(Orders=("branch", "size"), Units=("qty", "sum"), Revenue=("revenue", "sum"))
                .sort_values("Revenue", ascending=False))
    branches["Share"] = branches["Revenue"] / total
    branches = branches.rename(columns={"Revenue": "Revenue (PKR)"}).rename_axis("Branch").reset_index()

    monthly = data.pivot_table(index=data["date"].dt.to_period("M"), columns="branch",
                               values="revenue", aggfunc="sum", fill_value=0)
    monthly["Total"] = monthly.sum(axis=1)
    monthly.index = monthly.index.strftime("%b %Y")
    monthly = monthly.rename_axis("Month").rename_axis(None, axis=1).reset_index()

    products = (data.groupby("product")
                .agg(Units=("qty", "sum"), Orders=("product", "size"), Revenue=("revenue", "sum"))
                .sort_values("Revenue", ascending=False))
    products["Avg Unit Price (PKR)"] = products["Revenue"] / products["Units"]
    products["Share"] = products["Revenue"] / total
    products = products.rename(columns={"Revenue": "Revenue (PKR)"}).rename_axis("Product").reset_index()

    segments = (data.groupby("customer_type")
                .agg(Orders=("customer_type", "size"), Revenue=("revenue", "sum"))
                .sort_values("Revenue", ascending=False))
    segments["Share"] = segments["Revenue"] / total
    segments = segments.rename(columns={"Revenue": "Revenue (PKR)"}).rename_axis("Customer Type").reset_index()

    clean_data = data.rename(columns={
        "date": "Date", "branch": "Branch", "product": "Product", "customer_type": "Customer Type",
        "qty": "Qty", "unit_price": "Unit Price (PKR)", "revenue": "Revenue (PKR)",
        "source_file": "Source File", "source_row": "Source Row",
    })[["Date", "Branch", "Product", "Customer Type", "Qty", "Unit Price (PKR)",
        "Revenue (PKR)", "Source File", "Source Row"]]

    return {"branches": branches, "monthly": monthly, "products": products,
            "segments": segments, "clean": clean_data}


def write_report(data: pd.DataFrame, issues: pd.DataFrame, stats: dict, out_path: Path) -> None:
    t = build_tables(data)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    kpi_rows = 9  # rows used by the title + KPI block on the Summary sheet
    branch_start = kpi_rows + 2  # header row (1-based) of the branch table
    segment_start = branch_start + len(t["branches"]) + 3

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        t["branches"].to_excel(writer, sheet_name="Summary", index=False, startrow=branch_start - 1)
        t["segments"].to_excel(writer, sheet_name="Summary", index=False, startrow=segment_start - 1)
        t["monthly"].to_excel(writer, sheet_name="Monthly", index=False)
        t["products"].to_excel(writer, sheet_name="Products", index=False)
        t["clean"].to_excel(writer, sheet_name="Clean Data", index=False)
        issues.to_excel(writer, sheet_name="Data Issues", index=False)
        wb = writer.book

        # ---- Summary: title + KPIs ---------------------------------------- #
        ws = wb["Summary"]
        ws["A1"] = "Sales Performance Report"
        ws["A1"].font = Font(bold=True, size=18, color="1F4E78")
        ws["A2"] = (f"Period: {data['date'].min():%d %b %Y} to {data['date'].max():%d %b %Y}"
                    f"   |   Generated: {datetime.now():%d %b %Y %H:%M}")
        ws["A2"].font = Font(italic=True, color="595959")
        kpis = [
            ("Total revenue (PKR)", data["revenue"].sum(), "#,##0"),
            ("Orders", len(data), "#,##0"),
            ("Units sold", int(data["qty"].sum()), "#,##0"),
            ("Average order value (PKR)", data["revenue"].mean(), "#,##0"),
            ("Files merged", stats["files"], "0"),
            ("Rows removed or flagged", stats["flagged"] + stats["blank"], "0"),
        ]
        for i, (label, value, fmt) in enumerate(kpis, start=4):
            ws.cell(i, 1, label).font = Font(bold=True)
            cell = ws.cell(i, 2, value)
            cell.number_format, cell.font = fmt, Font(bold=True, size=12, color="1F4E78")
        ws.cell(branch_start - 1, 1, "Revenue by branch").font = Font(bold=True, size=12)
        ws.cell(segment_start - 1, 1, "Revenue by customer type").font = Font(bold=True, size=12)
        _style_table(ws, header_row=branch_start)
        _style_table(ws, header_row=segment_start)
        ws.column_dimensions["A"].width = 28

        # ---- Other sheets --------------------------------------------------- #
        _style_table(wb["Monthly"], money_cols_from=2)
        _style_table(wb["Products"])
        _style_table(wb["Clean Data"])
        _style_table(wb["Data Issues"])
        for name in ("Monthly", "Products", "Clean Data", "Data Issues"):
            sheet = wb[name]
            sheet.freeze_panes = "A2"
            if sheet.max_row > 1:
                sheet.auto_filter.ref = sheet.dimensions

        # ---- Charts --------------------------------------------------------- #
        n_branches = len(t["branches"])
        bar = BarChart()
        bar.title, bar.y_axis.title, bar.legend = "Revenue by branch (PKR)", "PKR", None
        bar.add_data(Reference(ws, min_col=4, min_row=branch_start, max_row=branch_start + n_branches),
                     titles_from_data=True)
        bar.set_categories(Reference(ws, min_col=1, min_row=branch_start + 1, max_row=branch_start + n_branches))
        bar.width, bar.height = 16, 7.5
        ws.add_chart(bar, "H3")

        mws, n_months = wb["Monthly"], len(t["monthly"])
        line = LineChart()
        line.title, line.y_axis.title = "Monthly revenue by branch (PKR)", "PKR"
        line.add_data(Reference(mws, min_col=2, max_col=1 + n_branches, min_row=1, max_row=1 + n_months),
                      titles_from_data=True)
        line.set_categories(Reference(mws, min_col=1, min_row=2, max_row=1 + n_months))
        line.width, line.height = 16, 7.5
        ws.add_chart(line, "H19")

        pws = wb["Products"]
        pbar = BarChart()
        pbar.type, pbar.title, pbar.legend = "bar", "Revenue by product (PKR)", None
        pbar.add_data(Reference(pws, min_col=4, min_row=1, max_row=1 + len(t["products"])), titles_from_data=True)
        pbar.set_categories(Reference(pws, min_col=1, min_row=2, max_row=1 + len(t["products"])))
        pbar.width, pbar.height = 16, 8
        pws.add_chart(pbar, "H2")

        wb.active = 0


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    here = Path(__file__).parent
    p = argparse.ArgumentParser(description="Merge branch sales exports into one Excel report.")
    p.add_argument("--input", type=Path, default=here / "sample_data", help="Folder of .xlsx/.csv exports.")
    p.add_argument("--output", type=Path,
                   default=here / "reports" / f"Sales_Report_{date.today():%Y-%m-%d}.xlsx",
                   help="Output .xlsx path.")
    return p.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(levelname)-7s %(message)s")

    files = sorted(f for f in args.input.glob("*") if f.suffix.lower() in SUPPORTED and not f.name.startswith("~$"))
    if not files:
        log.error("No .xlsx/.csv files found in %s", args.input)
        return 1

    frames = []
    for f in files:
        try:
            frame = read_export(f)
            frames.append(frame)
            log.info("Read %-16s %5d rows", f.name, len(frame))
        except Exception as exc:  # noqa: BLE001 - one bad file should not stop the report
            log.warning("Skipped %s: %s", f.name, exc)
    if not frames:
        log.error("No readable files.")
        return 1

    combined = pd.concat(frames, ignore_index=True)
    data, issues, blank = clean(combined)
    stats = {"files": len(frames), "flagged": len(issues), "blank": blank}
    write_report(data, issues, stats, args.output)

    print(f"\nRows read: {len(combined)}  |  clean: {len(data)}  |  flagged: {len(issues)}  |  blank: {blank}")
    if len(issues):
        print("Issues:", issues["Issue"].value_counts().to_dict())
    print(f"Total revenue: PKR {data['revenue'].sum():,.0f}")
    print(f"Report saved: {args.output.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
