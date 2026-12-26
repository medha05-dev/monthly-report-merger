#!/usr/bin/env python3
"""
Monthly files -> One Annual Excel Report

Usage:
    python merge_reports.py sample_data/monthly
    python merge_reports.py sample_data/monthly output/Annual_Report.xlsx

What it does:
  1. Merges every .csv / .xlsx file in a folder into one clean dataset.
  2. Writes Annual_Report.xlsx with: All Data, Monthly Summary, Insights, Rejected.
  3. Flags months where revenue dropped (or spiked) by more than 25% vs the
     previous month, and charts revenue by month.
"""

import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import PatternFill


DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y", "%m/%d/%Y"]
REQUIRED_COLUMNS = ["order_id", "date", "customer", "product", "quantity", "unit_price", "region"]
DROP_THRESHOLD = 0.25  # flag month-over-month moves bigger than 25%


def parse_date(value) -> pd.Timestamp | None:
    text = str(value).strip()
    if not text or text.lower() == "nan":
        return None
    for fmt in DATE_FORMATS:
        try:
            return pd.to_datetime(text, format=fmt)
        except (ValueError, TypeError):
            continue
    return None


def clean_money(value) -> float | None:
    if pd.isna(value):
        return None
    text = re.sub(r"(rs\.?|inr|₹|\$|€|£)", "", str(value).strip(), flags=re.IGNORECASE)
    text = text.replace(",", "").strip().rstrip(".")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def clean_quantity(value) -> float:
    if pd.isna(value) or str(value).strip() == "":
        return 0.0
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return 0.0


def read_one_file(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".xlsx":
        df = pd.read_excel(path, dtype=str)
        df = df.fillna("")
    else:
        df = pd.read_csv(path, dtype=str, keep_default_na=False)
    df.columns = [str(c).strip().lower() for c in df.columns]
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"{path.name}: missing column(s) {', '.join(missing)}")
    for col in df.columns:
        df[col] = df[col].astype(str).str.strip()
    df = df.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA, "NaT": pd.NA})
    df["_source_file"] = path.name
    return df


def load_folder(folder: Path) -> pd.DataFrame:
    files = sorted(folder.glob("*.csv")) + sorted(folder.glob("*.xlsx"))
    if not files:
        raise FileNotFoundError(f"No .csv or .xlsx files found in {folder}")
    frames = [read_one_file(f) for f in files]
    merged = pd.concat(frames, ignore_index=True)
    print(f"  Merged {len(files)} file(s): {', '.join(f.name for f in files)}")
    return merged


def clean(df: pd.DataFrame):
    rows_in = len(df)

    before = len(df)
    df = df.drop_duplicates(subset=[c for c in REQUIRED_COLUMNS if c in df.columns]).reset_index(drop=True)
    duplicates_removed = before - len(df)

    df["product"] = df["product"].fillna("Unknown").str.title()
    df["customer"] = df["customer"].fillna("Unknown")
    df["region"] = df["region"].fillna("Unknown")
    df["unit_price"] = df["unit_price"].apply(clean_money).fillna(0.0)
    df["quantity"] = df["quantity"].apply(clean_quantity).astype(int)

    parsed = df["date"].apply(parse_date)
    bad = parsed.isna()
    rejected = df.loc[bad].copy()
    rejected["rejection_reason"] = "Unparseable date: '" + df.loc[bad, "date"].fillna("").astype(str) + "'"

    clean_df = df.loc[~bad].copy()
    clean_df["date"] = parsed[~bad].dt.strftime("%Y-%m-%d")
    clean_df["month"] = parsed[~bad].dt.strftime("%Y-%m")
    clean_df["revenue"] = clean_df["quantity"] * clean_df["unit_price"]
    clean_df["order_id"] = pd.to_numeric(clean_df["order_id"], errors="coerce").astype("Int64")
    clean_df = clean_df.sort_values(["date", "order_id"]).reset_index(drop=True)

    stats = {"rows_in": rows_in, "duplicates_removed": duplicates_removed,
             "clean_rows": len(clean_df), "rejected_rows": len(rejected)}
    return clean_df, rejected, stats


def build_insights(monthly: pd.DataFrame) -> pd.DataFrame:
    rows = []
    prev_revenue = None
    for _, r in monthly.iterrows():
        revenue = float(r["revenue"])
        if prev_revenue is None or prev_revenue == 0:
            change, flag = "", "— (first month)"
        else:
            change = round((revenue - prev_revenue) / prev_revenue, 4)
            if change <= -DROP_THRESHOLD:
                flag = f"⚠ Revenue dropped {abs(change):.0%} vs previous month — worth investigating"
            elif change >= DROP_THRESHOLD:
                flag = f"▲ Revenue jumped {change:.0%} vs previous month"
            else:
                flag = "Within normal range (±25%)"
        rows.append({
            "month": r["month"],
            "revenue": revenue,
            "previous_month_revenue": prev_revenue if prev_revenue is not None else "",
            "change_vs_prev_month": change,
            "flag": flag,
        })
        prev_revenue = revenue
    return pd.DataFrame(rows)


def write_report(clean_df, rejected, monthly, insights, stats, out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        clean_df.to_excel(writer, sheet_name="All Data", index=False)

        monthly_out = monthly.copy()
        monthly_out["month"] = monthly_out["month"].astype(str)
        monthly_out.to_excel(writer, sheet_name="Monthly Summary", index=False)

        insights.to_excel(writer, sheet_name="Insights", index=False)
        rejected.to_excel(writer, sheet_name="Rejected", index=False)

        wb = writer.book

        ws = writer.sheets["Monthly Summary"]
        ws.column_dimensions["A"].width = 16
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 14
        ws.column_dimensions["D"].width = 18
        if len(monthly_out) > 1:
            chart = BarChart()
            chart.type = "col"
            chart.title = "Revenue by Month"
            chart.y_axis.title = "Revenue"
            chart.x_axis.title = "Month"
            chart.legend = None
            data = Reference(ws, min_col=4, min_row=1, max_row=1 + len(monthly_out))
            cats = Reference(ws, min_col=1, min_row=2, max_row=1 + len(monthly_out))
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)
            chart.shape = 4
            chart.height = 7.5
            chart.width = 14
            ws.add_chart(chart, "F2")

        # Highlight flagged months on the Insights sheet (col E = flag)
        ws_i = writer.sheets["Insights"]
        ws_i.column_dimensions["E"].width = 62
        ws_i.column_dimensions["D"].width = 22
        red_fill = PatternFill(start_color="FCE4E4", end_color="FCE4E4", fill_type="solid")
        for idx, row in enumerate(insights.itertuples(), start=2):
            if isinstance(row.flag, str) and row.flag.startswith("⚠"):
                ws_i.cell(row=idx, column=5).fill = red_fill
                ws_i.cell(row=idx, column=4).fill = red_fill


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print("Usage: python merge_reports.py <folder> [output.xlsx]")
        return 2

    folder = Path(argv[1])
    out_path = Path(argv[2]) if len(argv) > 2 else Path("output") / "Annual_Report.xlsx"

    if not folder.is_dir():
        print(f"Error: folder not found: {folder}")
        return 1

    try:
        df = load_folder(folder)
    except Exception as exc:  # noqa: BLE001 - friendly CLI message
        print(f"Error reading {folder}: {exc}")
        return 1

    if len(df) == 0:
        print(f"Error: no data rows found in {folder}")
        return 1

    clean_df, rejected, stats = clean(df)

    monthly = (
        clean_df.groupby("month", as_index=False)
        .agg(orders=("order_id", "count"), units_sold=("quantity", "sum"), revenue=("revenue", "sum"))
        .sort_values("month")
        .reset_index(drop=True)
    ) if len(clean_df) else pd.DataFrame(columns=["month", "orders", "units_sold", "revenue"])

    insights = build_insights(monthly)
    write_report(clean_df, rejected, monthly, insights, stats, out_path)

    flagged = insights[insights["flag"].astype(str).str.startswith("⚠")] if len(insights) else insights
    print("=" * 52)
    print("Monthly Report Merger — done")
    print(f"  Rows read (all files): {stats['rows_in']}")
    print(f"  Duplicates removed:    {stats['duplicates_removed']}")
    print(f"  Clean rows:            {stats['clean_rows']}")
    print(f"  Rejected rows:         {stats['rejected_rows']}")
    print(f"  Months covered:        {', '.join(monthly['month'].astype(str)) if len(monthly) else 'none'}")
    print(f"  Total revenue:         {clean_df['revenue'].sum():,.2f}" if len(clean_df) else "  Total revenue:         0.00")
    print(f"  Anomalies flagged:     {len(flagged)}")
    for _, r in flagged.iterrows():
        print(f"    [!] {r['month']}: revenue {r['revenue']:,.2f} ({r['change_vs_prev_month']:.0%} vs prev month)")
    print(f"  Output:                {out_path.resolve()}")
    print("=" * 52)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
