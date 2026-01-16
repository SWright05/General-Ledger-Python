import csv
import openpyxl

class GeneralLedger:
    def __init__(self):
        self.accounts = {}

    def import_from_csv(self, filename):
        with open(filename, newline='') as file:
            reader = csv.DictReader(file)

            for row in reader:
                account = row["account"]
                acct_type = row["type"]

                debit = float(row["debit"]) if row["debit"] else 0
                credit = float(row["credit"]) if row["credit"] else 0

                if account not in self.accounts:
                    self.accounts[account] = {
                        "type": acct_type,
                        "debit": 0,
                        "credit": 0
                    }

                self.accounts[account]["debit"] += debit
                self.accounts[account]["credit"] += credit

    def get_balance(self, acc):
        data = self.accounts[acc]
        if data["type"] in ["Asset", "Expense"]:
            return data["debit"] - data["credit"]
        else:
            return data["credit"] - data["debit"]

    # -------------------------
    # TRIAL BALANCE
    # -------------------------
    def print_trial_balance(self):
        total_debit = 0
        total_credit = 0

        print("\nTRIAL BALANCE")
        print(f"{'Account':20}{'Debit':>12}{'Credit':>12}")

        for acc, data in self.accounts.items():
            print(f"{acc:20}{data['debit']:12.2f}{data['credit']:12.2f}")
            total_debit += data["debit"]
            total_credit += data["credit"]

        print("-" * 44)
        print(f"{'TOTAL':20}{total_debit:12.2f}{total_credit:12.2f}")

    # -------------------------
    # INCOME STATEMENT
    # -------------------------
    def print_income_statement(self):
        revenue = 0
        expenses = 0

        print("\nINCOME STATEMENT")
        print("Revenue")

        for acc, data in self.accounts.items():
            if data["type"] == "Revenue":
                bal = self.get_balance(acc)
                revenue += bal
                print(f"  {acc:20}{bal:10.2f}")

        print("\nExpenses")
        for acc, data in self.accounts.items():
            if data["type"] == "Expense":
                bal = self.get_balance(acc)
                expenses += bal
                print(f"  {acc:20}{bal:10.2f}")

        net_income = revenue - expenses
        print("\nNet Income:", f"{net_income:.2f}")

        return net_income

    # -------------------------
    # BALANCE SHEET
    # -------------------------
    def print_balance_sheet(self, net_income):
        assets = 0
        liabilities = 0
        equity = 0

        print("\nBALANCE SHEET")
        print("\nAssets")
        for acc, data in self.accounts.items():
            if data["type"] == "Asset":
                bal = self.get_balance(acc)
                assets += bal
                print(f"  {acc:20}{bal:10.2f}")

        print("\nLiabilities")
        for acc, data in self.accounts.items():
            if data["type"] == "Liability":
                bal = self.get_balance(acc)
                liabilities += bal
                print(f"  {acc:20}{bal:10.2f}")

        print("\nEquity")
        for acc, data in self.accounts.items():
            if data["type"] == "Equity":
                bal = self.get_balance(acc)
                equity += bal
                print(f"  {acc:20}{bal:10.2f}")

        equity += net_income

        print("\nNet Income", f"{net_income:10.2f}")
        print("\nTotal Assets:", assets)
        print("Total Liabilities + Equity:", liabilities + equity)

    # -------------------------
    # EXCEL EXPORT
    # -------------------------
    def export_to_excel(self, filename, net_income):
        wb = openpyxl.Workbook()

        # -------------------------
        # TRIAL BALANCE
        # -------------------------
        tb = wb.active
        tb.title = "Trial Balance"
        tb.append(["Account", "Debit", "Credit"])

        for acc, data in self.accounts.items():
            tb.append([acc, data["debit"], data["credit"]])

        # -------------------------
        # INCOME STATEMENT
        # -------------------------
        isheet = wb.create_sheet("Income Statement")
        isheet.append(["Account", "Amount"])

        revenue = 0
        expenses = 0

        for acc, data in self.accounts.items():
            if data["type"] == "Revenue":
                amt = self.get_balance(acc)
                revenue += amt
                isheet.append([acc, amt])

        for acc, data in self.accounts.items():
            if data["type"] == "Expense":
                amt = self.get_balance(acc)
                expenses += amt
                isheet.append([acc, amt])

        net_income = revenue - expenses
        isheet.append(["Net Income", net_income])

        # -------------------------
        # BALANCE SHEET (FORMATTED)
        # -------------------------
        bs = wb.create_sheet("Balance Sheet")

        assets = 0
        liabilities = 0
        equity = 0

        # ASSETS
        bs.append(["Assets", ""])
        for acc, data in self.accounts.items():
            if data["type"] == "Asset":
                bal = self.get_balance(acc)
                assets += bal
                bs.append([acc, bal])

        bs.append(["Total Assets", assets])
        bs.append(["", ""])

        # LIABILITIES
        bs.append(["Liabilities", ""])
        for acc, data in self.accounts.items():
            if data["type"] == "Liability":
                bal = self.get_balance(acc)
                liabilities += bal
                bs.append([acc, bal])

        bs.append(["Total Liabilities", liabilities])
        bs.append(["", ""])

        # EQUITY
        bs.append(["Equity", ""])
        for acc, data in self.accounts.items():
            if data["type"] == "Equity":
                bal = self.get_balance(acc)
                equity += bal
                bs.append([acc, bal])

        bs.append(["Net Income", net_income])
        equity += net_income

        bs.append(["Total Equity", equity])
        bs.append(["", ""])
        bs.append(["Total Liabilities and Equity", liabilities + equity])

        wb.save(filename)
        print(f"\nExcel file created: {filename}")


# ---------------------------
# RUN EVERYTHING
# ---------------------------

ledger = GeneralLedger()
ledger.import_from_csv("input_ledger.csv")
ledger.print_trial_balance()

net_income = ledger.print_income_statement()
ledger.print_balance_sheet(net_income)

ledger.export_to_excel("financial_statements.xlsx", net_income)
