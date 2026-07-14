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
    all_transactions = []
    balance = 0

    for row_of_cells in rec_sheet.iter_rows(min_row=2):
        id = row_of_cells[0].value
        datetime_key = datetime.combine(row_of_cells[1].value, row_of_cells[2].value)
        item = row_of_cells[3].value
        debit = row_of_cells[6].value

        new_transaction = [id, datetime_key, item, debit, 0]
        all_transactions.append(new_transaction)
    
    for row_of_cells in exp_sheet.iter_rows(min_row=2):
        id = row_of_cells[0].value
        datetime_key = datetime.combine(row_of_cells[1].value, row_of_cells[2].value)
        item = row_of_cells[3].value
        kredit = row_of_cells[6].value

        new_transaction = [id, datetime_key, item, 0, kredit]
        all_transactions.append(new_transaction)
    
    all_transactions.sort(key=lambda transaction: transaction[1])
    
    for transaction in all_transactions:
        balance += transaction[3]
        balance -= transaction[4]
        transaction.append(round(balance, 2))
    
    for transaction in all_transactions:
        id_val, dt_obj, item, debit, kredit, balance = transaction
        date_only = dt_obj.date()
        debit_cell = debit if debit != 0 else None
        kredit_cell = kredit if kredit != 0 else None

        new_row = [id_val, date_only, item, debit_cell, kredit_cell, balance]
        mas_sheet.append(new_row)

add_receipt(receipts, receipt_sheet)
add_expenses(expenses, expenses_sheet)
add_master(receipt_sheet, expenses_sheet, master_sheet)

wb.save(Path(__file__).parent / "mock_ledger.xlsx")