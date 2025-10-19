import pandas as pd
from pathlib import Path
from openpyxl import load_workbook

for f in Path('.').glob('*'):
    print(f)
merged_df = pd.concat(pd.read_csv(file) for file in Path('./sample_csv_data').glob("*.csv"))

merged_df.dropna(inplace = True)
merged_df.drop_duplicates(inplace = True)

merged_df['Total'] = merged_df.iloc[:, 1:].sum(axis = 1)
merged_df['Average'] = merged_df.iloc[:, 1:].mean(axis = 1)

summary = merged_df[['Name', 'Total', 'Average']]

report = 'report.xlsx'

summary.to_excel(report, index = False, engine = 'openpyxl')

wb = load_workbook(report)
ws = wb.active

for col in ws.columns:
    length = max(len(str(cell.value)) if cell.value else 0 for cell in col)
    ws.column_dimensions[col[0].column_letter].width = length + 2

wb.save(report)

print("Report saved as report.xlsx")
