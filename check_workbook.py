from pathlib import Path
from openpyxl import load_workbook

path = Path(__file__).with_name("Data Cleaning & Essential.xlsx")
cached = load_workbook(path, read_only=True, data_only=True)
workbook = load_workbook(path)
try:
    rules = [rule for rule in workbook["Q5"].data_validations.dataValidation
             if rule.type == "whole" and str(rule.sqref) == "I30:I38"]
    assert len(rules) == 1
    assert (rules[0].formula1, rules[0].formula2) == ("1", "10")
    print("Q5: I30:I38 accepts whole numbers from 1 to 10.")
    results = []
    for row in workbook["Q6"].iter_rows():
        for cell in row:
            if cell.data_type == "f":
                results.append(cached["Q6"][cell.coordinate].value)
    assert {"Excel", "xlsx", "Tips"}.issubset(set(results)), results
    print("Q6 cached outputs:", results)
    assert any(cell.value == "=TODAY()" for row in workbook["Q8"].iter_rows() for cell in row)
    print("Q8 contains a live TODAY formula.")
finally:
    workbook.close()
    cached.close()
