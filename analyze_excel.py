import pandas as pd
import json

file_path = r"d:\code\codebuddy\bjtool\【某某某建筑】【指导价】项目分类清单.xlsx"

try:
    # Read all sheets
    xls = pd.ExcelFile(file_path)
    sheet_names = xls.sheet_names
    print(f"Sheets: {sheet_names}")

    results = {}
    for sheet in sheet_names:
        df = pd.read_excel(file_path, sheet_name=sheet)
        results[sheet] = {
            "columns": df.columns.tolist(),
            "sample_data": df.head(5).to_dict(orient='records')
        }
    
    with open('excel_analysis.json', 'w', encoding='utf-8') as f:
        json.dump(results, f, ensure_ascii=False, indent=2)
    print("Analysis saved to excel_analysis.json")

except Exception as e:
    print(f"Error: {str(e)}")
