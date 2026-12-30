from pathlib import Path
import pandas as pd

rows = [
    # Company A (3 years)
    ("Company A", 2023, 500, 120, 300, 180, 120, 400, 900),
    ("Company A", 2024, 560, 140, 330, 190, 130, 430, 960),
    ("Company A", 2025, 620, 165, 350, 200, 140, 470, 1040),
    # Company B (3 years)
    ("Company B", 2023, 480, 95, 260, 210, 110, 460, 880),
    ("Company B", 2024, 510, 105, 280, 220, 115, 490, 920),
    ("Company B", 2025, 540, 112, 300, 240, 120, 530, 970),
]

cols = [
    "Company", "Year", "Revenue", "Net_Income", "Current_Assets",
    "Inventory", "Current_Liabilities", "Total_Debt", "Total_Equity",
]
df = pd.DataFrame(rows, columns=cols)

out_path = Path(__file__).resolve().parent / "company_ratio_comparison.xlsx"
with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Inputs", index=False)
    ws = writer.book.create_sheet("Ratios")
    headers = [
        "Company", "Year", "Net Profit Margin", "Current Ratio",
        "Quick Ratio", "Debt-to-Equity",
    ]
    ws.append(headers)

    for r in range(2, len(df) + 2):
        ws.append([
            f"=Inputs!A{r}",
            f"=Inputs!B{r}",
            f"=Inputs!D{r}/Inputs!C{r}",
            f"=Inputs!E{r}/Inputs!G{r}",
            f"=(Inputs!E{r}-Inputs!F{r})/Inputs!G{r}",
            f"=Inputs!H{r}/Inputs!I{r}",
        ])

print(f"Created {out_path}")
