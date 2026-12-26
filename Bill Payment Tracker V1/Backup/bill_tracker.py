"""Bahay Bills Tracker. Run: python bill_tracker.py"""
import csv
import json
import os
import tkinter as tk
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

DATA_FILE = Path(__file__).resolve().with_name("bills.json")
BILLERS = ["Meralco", "Maynilad", "Manila Water", "PLDT", "Globe", "Converge", "Rent", "Association Dues"]
FIELDS = [("biller", "Biller"), ("amount", "Amount (PHP)"), ("due", "Due date (YYYY-MM-DD)"),
          ("paid", "Date paid (blank if unpaid)"), ("note", "Notes")]


def load_bills(path=DATA_FILE):
    if not path.exists():
        return []
    return json.loads(path.read_text(encoding="utf-8"))


def save_bills(bills, path=DATA_FILE):
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(bills, indent=2), encoding="utf-8")
    os.replace(temp, path)  # the old file stays intact if writing fails


def clean_bill(raw):
    bill = {key: raw[key].strip() for key, _ in FIELDS}
    if not bill["biller"]:
        raise ValueError("Enter the biller.")
    try:
        amount = Decimal(bill["amount"].replace(",", ""))
        if not amount.is_finite() or amount <= 0:
            raise ValueError("Amount must be more than zero.")
        bill["amount"] = f"{amount:.2f}"
    except InvalidOperation:
        raise ValueError("Amount must be a number, like 2500.50.")
    for key in ("due", "paid"):
        if key == "paid" and not bill[key]:
            continue
        try:
            bill[key] = date.fromisoformat(bill[key]).isoformat()
        except ValueError:
            raise ValueError("Dates must look like 2026-12-15.")
    return bill


def status(bill, today=None):
    today = today or date.today()
    if bill["paid"]:
        return "Paid"
    days = (date.fromisoformat(bill["due"]) - today).days
    if days < 0:
        return f"OVERDUE ({-days}d)"
    if days == 0:
        return "DUE TODAY"
    return f"Due in {days}d"


def total(bills):
    return sum((Decimal(b["amount"]) for b in bills), Decimal(0))


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Bahay Bills Tracker")
        self.geometry("850x550")
        self.bills = load_bills()
        self.editing = None

        form = ttk.Frame(self, padding=10)
        form.pack(fill="x")
        self.inputs = {}
        for row, (key, label) in enumerate(FIELDS):
            ttk.Label(form, text=label).grid(row=row, column=0, sticky="w", pady=2)
            box = ttk.Combobox(form, values=BILLERS) if key == "biller" else ttk.Entry(form)
            box.grid(row=row, column=1, sticky="ew", padx=8, pady=2)
            self.inputs[key] = box
        form.columnconfigure(1, weight=1)

        buttons = ttk.Frame(self, padding=(10, 0))
        buttons.pack(fill="x")
        for text, command in [("Save bill", self.save), ("Clear", self.clear), ("Edit", self.edit),
                              ("Paid / Unpaid", self.toggle), ("Delete", self.delete),
                              ("Export CSV", self.export)]:
            ttk.Button(buttons, text=text, command=command).pack(side="left", padx=(0, 5))

        self.summary = ttk.Label(self, padding=10, font=("", 11, "bold"))
        self.summary.pack(fill="x")

        columns = ("biller", "amount", "due", "status", "paid", "note")
        self.table = ttk.Treeview(self, columns=columns, show="headings", selectmode="browse")
        for name in columns:
            self.table.heading(name, text=name.title())
            self.table.column(name, width=120)
        self.table.tag_configure("overdue", foreground="#b3261e")
        self.table.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.clear()
        self.refresh()

    def refresh(self):
        self.table.delete(*self.table.get_children())
        # unpaid first, then by due date
        order = sorted(range(len(self.bills)), key=lambda i: (bool(self.bills[i]["paid"]), self.bills[i]["due"]))
        for i in order:
            b = self.bills[i]
            s = status(b)
            self.table.insert("", "end", iid=str(i), tags=("overdue",) if s.startswith("OVERDUE") else (),
                              values=(b["biller"], b["amount"], b["due"], s, b["paid"], b["note"]))
        unpaid = [b for b in self.bills if not b["paid"]]
        overdue = [b for b in unpaid if status(b).startswith("OVERDUE")]
        month = date.today().isoformat()[:7]
        paid = [b for b in self.bills if b["paid"].startswith(month)]
        self.summary["text"] = (f"To pay: PHP {total(unpaid):,.2f}    Overdue: PHP {total(overdue):,.2f}"
                                f"    Paid this month: PHP {total(paid):,.2f}")

    def commit(self, bills):
        try:
            save_bills(bills)
        except OSError as error:
            messagebox.showerror("Not saved", str(error))
            return False
        self.bills = bills
        self.clear()
        self.refresh()
        return True

    def selected(self):
        picked = self.table.selection()
        if not picked:
            messagebox.showinfo("No bill selected", "Click a bill in the table first.")
            return None
        return int(picked[0])

    def clear(self):
        self.editing = None
        for box in self.inputs.values():
            box.delete(0, "end")
        self.inputs["due"].insert(0, date.today().isoformat())

    def save(self):
        try:
            bill = clean_bill({k: box.get() for k, box in self.inputs.items()})
        except ValueError as error:
            messagebox.showerror("Check your entry", str(error))
            return
        bills = list(self.bills)
        if self.editing is None:
            bills.append(bill)
        else:
            bills[self.editing] = bill
        self.commit(bills)

    def edit(self):
        i = self.selected()
        if i is None:
            return
        self.clear()
        self.editing = i
        for key, box in self.inputs.items():
            box.delete(0, "end")
            box.insert(0, self.bills[i][key])

    def toggle(self):
        i = self.selected()
        if i is None:
            return
        bills = list(self.bills)
        bills[i] = {**bills[i], "paid": "" if bills[i]["paid"] else date.today().isoformat()}
        self.commit(bills)

    def delete(self):
        i = self.selected()
        if i is not None and messagebox.askyesno("Delete", f"Delete this {self.bills[i]['biller']} bill?"):
            self.commit(self.bills[:i] + self.bills[i + 1:])

    def export(self):
        name = filedialog.asksaveasfilename(defaultextension=".csv", initialfile="house-bills.csv")
        if not name:
            return
        try:
            with open(name, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=[k for k, _ in FIELDS])
                writer.writeheader()
                writer.writerows(self.bills)
        except OSError as error:
            messagebox.showerror("Export failed", str(error))


if __name__ == "__main__":
    App().mainloop()
