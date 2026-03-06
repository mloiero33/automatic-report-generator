from __future__ import annotations

import os
from pathlib import Path

import pandas as pd
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas


INPUT_FILE = "data/sample_sales.xlsx"
OUTPUT_DIR = "output"

COL_CUSTOMER = "Customer"
COL_AMOUNT = "Amount"
COL_DATE = "Date"


def ensure_output_folder() -> None:
    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)


def load_data(file_path: str) -> pd.DataFrame:
    if not Path(file_path).exists():
        raise FileNotFoundError(f"Input file not found: {file_path}")
    return pd.read_excel(file_path, engine="openpyxl")


def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    df = df.dropna(how="all")
    df = df.drop_duplicates()

    required_columns = [COL_CUSTOMER, COL_AMOUNT, COL_DATE]
    missing = [col for col in required_columns if col not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    df[COL_CUSTOMER] = df[COL_CUSTOMER].astype(str).str.strip()
    df[COL_AMOUNT] = pd.to_numeric(df[COL_AMOUNT], errors="coerce")
    df[COL_DATE] = pd.to_datetime(df[COL_DATE], errors="coerce")

    df = df.dropna(subset=[COL_CUSTOMER, COL_AMOUNT, COL_DATE])
    df["Month"] = df[COL_DATE].dt.to_period("M").astype(str)

    return df


def create_summaries(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    summary_customer = (
        df.groupby(COL_CUSTOMER, as_index=False)[COL_AMOUNT]
        .sum()
        .sort_values(COL_AMOUNT, ascending=False)
    )

    summary_month = (
        df.groupby("Month", as_index=False)[COL_AMOUNT]
        .sum()
        .sort_values("Month", ascending=True)
    )

    return summary_customer, summary_month


def export_excel(
    clean_df: pd.DataFrame,
    summary_customer: pd.DataFrame,
    summary_month: pd.DataFrame,
) -> str:
    output_file = os.path.join(OUTPUT_DIR, "report.xlsx")

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        clean_df.to_excel(writer, sheet_name="Clean Data", index=False)
        summary_customer.to_excel(writer, sheet_name="By Customer", index=False)
        summary_month.to_excel(writer, sheet_name="By Month", index=False)

    return output_file


def export_pdf(
    clean_df: pd.DataFrame,
    summary_customer: pd.DataFrame,
    summary_month: pd.DataFrame,
) -> str:
    output_file = os.path.join(OUTPUT_DIR, "report.pdf")

    total_rows = len(clean_df)
    total_amount = float(clean_df[COL_AMOUNT].sum())

    c = canvas.Canvas(output_file, pagesize=A4)
    width, height = A4
    y = height - 50

    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, y, "Automatic Sales Report")
    y -= 30

    c.setFont("Helvetica", 10)
    c.drawString(50, y, f"Total records: {total_rows}")
    y -= 15
    c.drawString(50, y, f"Total amount: {total_amount:,.2f}")
    y -= 25

    c.setFont("Helvetica-Bold", 12)
    c.drawString(50, y, "Summary by Customer")
    y -= 20

    c.setFont("Helvetica", 10)
    for _, row in summary_customer.iterrows():
        line = f"{row[COL_CUSTOMER]}: {row[COL_AMOUNT]:,.2f}"
        c.drawString(60, y, line)
        y -= 14
        if y < 60:
            c.showPage()
            y = height - 50
            c.setFont("Helvetica", 10)

    y -= 10
    if y < 100:
        c.showPage()
        y = height - 50

    c.setFont("Helvetica-Bold", 12)
    c.drawString(50, y, "Summary by Month")
    y -= 20
    c.setFont("Helvetica", 10)

    for _, row in summary_month.iterrows():
        line = f"{row['Month']}: {row[COL_AMOUNT]:,.2f}"
        c.drawString(60, y, line)
        y -= 14
        if y < 60:
            c.showPage()
            y = height - 50
            c.setFont("Helvetica", 10)

    c.save()
    return output_file


def main() -> None:
    ensure_output_folder()

    print("Reading Excel file...")
    df = load_data(INPUT_FILE)

    print("Cleaning data...")
    df = clean_data(df)

    print("Creating summaries...")
    summary_customer, summary_month = create_summaries(df)

    print("Exporting Excel report...")
    excel_file = export_excel(df, summary_customer, summary_month)

    print("Exporting PDF report...")
    pdf_file = export_pdf(df, summary_customer, summary_month)

    print("Done.")
    print(f"Excel report: {excel_file}")
    print(f"PDF report: {pdf_file}")


if __name__ == "__main__":
    main()