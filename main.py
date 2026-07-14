from pathlib import Path
from datetime import datetime
import requests, openpyxl

res_receipt = requests.get("https://6a54b395e49d9eb2cc5506dd.mockapi.io/receipts")
res_receipt.raise_for_status()
res_expense = requests.get("https://6a54b395e49d9eb2cc5506dd.mockapi.io/expenses")
res_expense.raise_for_status()

receipts = res_receipt.json()
expenses = res_expense.json()

wb = openpyxl.load_workbook(Path(r"D:\Ghani\Project\auto_mock_ledger\mock_ledger.xlsx"))
master_sheet = wb["master_sheet"]
receipt_sheet = wb["receipt_sheet"]
expenses_sheet = wb["expenses_sheet"]

# Clear rows for testing purpose
master_sheet.delete_rows(2, master_sheet.max_row)
receipt_sheet.delete_rows(2, receipt_sheet.max_row)
expenses_sheet.delete_rows(2, expenses_sheet.max_row)

def add_receipt(rcpt, r_sheet):
    for receipt in rcpt:
        id = "TXN-" + str(receipt['id'])
        date_obj = datetime.fromisoformat(receipt['date'])
        date_key = date_obj.date()
        time_key = date_obj.time()
        total = round(int(receipt['qty']) * float(receipt['price']), 2)

        new_row = [id, date_key, time_key, receipt['item'], int(receipt['qty']), float(receipt['price']), total]
        r_sheet.append(new_row)

def add_expenses(expn, e_sheet):
    for expense in expn:
        id = "EXP-" + str(expense['id'])
        date_obj = datetime.fromisoformat(expense['date'])
        date_key = date_obj.date()
        time_key = date_obj.time()
        total = round(int(expense['qty']) * float(expense['price']), 2)

        new_row = [id, date_key, time_key, expense['item'], int(expense['qty']), float(expense['price']), total]
        e_sheet.append(new_row)

def add_master(rec_sheet, exp_sheet, mas_sheet):
    new_data = {}
    balance = 0

    for row_of_cells in rec_sheet.iter_rows(min_row=2):
        id = row_of_cells[0].value
        date = row_of_cells[1].value
        item = row_of_cells[3].value
        debit = row_of_cells[6].value
        kredit = 0
        balance += debit

        new_data.setdefault(id, {'date': None, 'item': '', 'debit': 0, 'kredit': 0, 'balance': 0})

        new_data[id]['date'] = date
        new_data[id]['item'] = item
        new_data[id]['debit'] = debit
        new_data[id]['balance'] = round(balance, 2)
    
    for row_of_cells in exp_sheet.iter_rows(min_row=2):
        id = row_of_cells[0].value
        date = row_of_cells[1].value
        item = row_of_cells[3].value
        debit = 0
        kredit = row_of_cells[6].value
        balance -= kredit

        new_data.setdefault(id, {'date': None, 'item': '', 'debit': 0, 'kredit': 0, 'balance': 0})

        new_data[id]['date'] = date
        new_data[id]['item'] = item
        new_data[id]['kredit'] = kredit
        new_data[id]['balance'] = round(balance, 2)
    
    for id, data in new_data.items():
        new_row = [id, data['date'], data['item'], data['debit'], data['kredit'], data['balance']]
        mas_sheet.append(new_row)

add_receipt(receipts, receipt_sheet)
add_expenses(expenses, expenses_sheet)
add_master(receipt_sheet, expenses_sheet, master_sheet)

wb.save(Path(__file__).parent / "mock_ledger.xlsx")