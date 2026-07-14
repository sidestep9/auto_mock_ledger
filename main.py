from pathlib import Path
import requests, openpyxl

res_receipt = requests.get("https://6a54b395e49d9eb2cc5506dd.mockapi.io/receipts")
res_receipt.raise_for_status()
res_expense = requests.get("https://6a54b395e49d9eb2cc5506dd.mockapi.io/expenses")
res_expense.raise_for_status()

receipts = res_receipt.json()
expenses = res_expense.json()

wb = openpyxl.load_workbook(Path(r"D:\Ghani\Project\receipt_fetcher\mock_ledger.xlsx"))
print(wb)