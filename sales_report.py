"""Sales Report Automator.

Reads a messy sales file, cleans the data, and generates
an Excel report with product-wise and date-wise summaries.
"""

from pathlib import Path

import pandas as pd

DATA_FILE = Path(__file__).parent / "data" / "sample_sales.csv"


def main() -> None:
    df = pd.read_csv(DATA_FILE)

    print("=== Sales data loaded ===")
    print(f"Total rows: {len(df)}")
    print(f"Columns: {list(df.columns)}")
    print()
    print("First 5 rows:")
    print(df.head())
    print()
    print("Missing values per column:")
    print(df.isna().sum())

   
    print(df[["product", "amount"]])
    print("Total amount:", df["amount"].sum())
    print("Duplicate rows:", df.duplicated().sum())
    # Day 2: Data cleaning
    df["product"] = df["product"].str.strip().str.title()
    df["date"] = df["date"].apply(lambda d: pd.to_datetime(d, dayfirst=d[4] != "-"))
    df = df.drop_duplicates()
    df = df.dropna(subset=["product", "quantity", "amount"])

    print()
    print("=== After cleaning ===")
    print(f"Clean rows: {len(df)}")
    print(f"Clean total amount: {df['amount'].sum()}")
    print(df)
    # Day 3: Product-wise and date-wise summary
    product_sales = df.groupby("product")["amount"].sum().sort_values(ascending=False)
    date_sales = df.groupby("date")["amount"].sum()

    print()
    print("=== Product-wise sales ===")
    print(product_sales)
    print()
    print("=== Date-wise sales ===")
    print(date_sales)
    print()
    print(f"Top product: {product_sales.index[0]} (Rs {product_sales.iloc[0]})")
    # Day 4: Generate Excel report
    with pd.ExcelWriter("sales_report.xlsx", engine="openpyxl") as writer:
        product_sales.to_excel(writer, sheet_name="Product-wise")
        date_sales.to_excel(writer, sheet_name="Date-wise")
        df.to_excel(writer, sheet_name="Clean Data", index=False)
        # Day 5: Formatting aur chart
        from openpyxl.styles import Font
        from openpyxl.chart import BarChart, Reference

        ws = writer.sheets["Product-wise"]
        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 14
        ws["A1"].font = Font(bold=True)
        ws["B1"].font = Font(bold=True)

        chart = BarChart()
        chart.title = "Product-wise Sales"
        data = Reference(ws, min_col=2, min_row=1, max_row=6)
        cats = Reference(ws, min_col=1, min_row=2, max_row=6)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.legend = None
        ws.add_chart(chart, "D1")

    print()
    print("Report generated: sales_report.xlsx")

if __name__ == "__main__":
    main()
