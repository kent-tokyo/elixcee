"""Builds accounting_journal.xlsx, the workbook the accounting workflow
cases run against: a small journal (仕訳), a budget (予算) and an empty
summary sheet (集計). Run with openpyxl 3.1.x; the output is committed."""

import datetime
import sys

import openpyxl

JOURNAL = [
    # date, voucher, account, department, debit, credit, memo
    (datetime.date(2026, 1, 5), 1001, "売上高", "営業部", None, 500000, "1月売上"),
    (datetime.date(2026, 1, 10), 1002, "旅費交通費", "営業部", 12000, None, "出張"),
    (datetime.date(2026, 1, 15), 1003, "通信費", "管理部", 8000, None, "回線"),
    (datetime.date(2026, 1, 25), 1004, "給与手当", "管理部", 300000, None, "1月給与"),
    (datetime.date(2026, 1, 25), 1005, "給与手当", "営業部", 280000, None, "1月給与"),
    (datetime.date(2026, 1, 31), 1006, "消耗品費", "開発部", 15000, None, "備品"),
    (datetime.date(2026, 2, 3), 1007, "売上高", "営業部", None, 650000, "2月売上"),
    (datetime.date(2026, 2, 12), 1008, "旅費交通費", "開発部", 9000, None, "出張"),
    (datetime.date(2026, 2, 20), 1009, "通信費", "管理部", 8000, None, "回線"),
    (datetime.date(2026, 2, 25), 1010, "給与手当", "管理部", 300000, None, "2月給与"),
    (datetime.date(2026, 2, 25), 1011, "給与手当", "営業部", 280000, None, "2月給与"),
    (datetime.date(2026, 2, 27), 1012, "消耗品費", "", 3000, None, "部門未設定"),
]

BUDGET = [
    ("営業部", "旅費交通費", 10000),
    ("営業部", "給与手当", 280000),
    ("管理部", "通信費", 10000),
    ("管理部", "給与手当", 300000),
    ("開発部", "消耗品費", 20000),
]


def main(path: str) -> None:
    wb = openpyxl.Workbook()
    journal = wb.active
    journal.title = "仕訳"
    journal.append(["日付", "伝票番号", "勘定科目", "部門", "借方金額", "貸方金額", "摘要"])
    for row in JOURNAL:
        journal.append(list(row))
    budget = wb.create_sheet("予算")
    budget.append(["部門", "勘定科目", "1月予算"])
    for row in BUDGET:
        budget.append(list(row))
    wb.create_sheet("集計")
    stamp = datetime.datetime(2026, 12, 16)
    wb.properties.created = stamp
    wb.properties.modified = stamp
    wb.save(path)


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "accounting_journal.xlsx")
