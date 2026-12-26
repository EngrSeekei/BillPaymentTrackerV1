"""Bahay Bills Tracker. Run: python bill_tracker.py"""
import json
import os
import re
import shutil
import subprocess
import sys
import tkinter as tk
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

DATA_FILE = Path(__file__).resolve().with_name("bills.json")
RECEIPT_DIR = DATA_FILE.with_name("receipts")
RECEIPT_TYPES = {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".heic", ".pdf"}
BILLERS = ["Meralco", "Maynilad", "Manila Water", "PLDT", "Globe", "Converge", "Rent", "Association Dues"]
FIELDS = [("biller", "Biller"), ("amount", "Amount (PHP)"),
          ("balance", "Overdue balance (PHP, optional)"), ("due", "Due date (MM-DD-YYYY)"),
          ("paid", "Date paid (MM-DD-YYYY, blank if unpaid)"), ("note", "Notes")]


def load_bills(path=DATA_FILE):
    if not path.exists():
        return []
    return json.loads(path.read_text(encoding="utf-8"))


def save_bills(bills, path=DATA_FILE):
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(bills, indent=2), encoding="utf-8")
    os.replace(temp, path)  # the old file stays intact if writing fails


def show_date(saved):
    """Saved YYYY-MM-DD (keeps sorting correct) -> shown MM-DD-YYYY."""
    return date.fromisoformat(saved).strftime("%m-%d-%Y") if saved else ""


def read_date(typed):
    return datetime.strptime(typed, "%m-%d-%Y").date().isoformat()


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
    try:
        balance = Decimal(bill["balance"].replace(",", "") or "0")
        if not balance.is_finite() or balance < 0:
            raise ValueError("Overdue balance cannot be negative.")
        bill["balance"] = f"{balance:.2f}"
    except InvalidOperation:
        raise ValueError("Overdue balance must be a number, like 500.00, or left blank.")
    for key in ("due", "paid"):
        if key == "paid" and not bill[key]:
            continue
        try:
            bill[key] = read_date(bill[key])
        except ValueError:
            raise ValueError("Dates must look like 12-15-2026 (MM-DD-YYYY).")
    return bill


def store_receipt(source, bill):
    """Copy a photo/PDF into the receipts folder with a clear name; return the new file name."""
    source = Path(source)
    ext = source.suffix.lower()
    if ext not in RECEIPT_TYPES:
        raise ValueError(f"{source.name}: use a photo (JPG, PNG, HEIC...) or a PDF.")
    RECEIPT_DIR.mkdir(exist_ok=True)
    biller = re.sub(r"[^A-Za-z0-9]+", "-", bill["biller"]).strip("-") or "bill"
    number = 1
    while (RECEIPT_DIR / f"{bill['due']}_{biller}_{number}{ext}").exists():
        number += 1
    target = RECEIPT_DIR / f"{bill['due']}_{biller}_{number}{ext}"
    shutil.copy2(source, target)  # your original file is left untouched
    return target.name


def open_file(path):
    if sys.platform.startswith("win"):
        os.startfile(path)
    elif sys.platform == "darwin":
        subprocess.run(["open", str(path)], check=False)
    else:
        subprocess.run(["xdg-open", str(path)], check=False)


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


def owed(bill):
    """This bill plus any overdue balance carried over from before."""
    return Decimal(bill["amount"]) + Decimal(bill.get("balance", "0"))


def total(bills):
    return sum((owed(b) for b in bills), Decimal(0))


BG, CARD, INK, MUTED, LINE = "#eef3f6", "#ffffff", "#12303d", "#5b727d", "#d3dfe5"
BLUE, DARK, RED, GREEN, AMBER = "#0b6e8a", "#084f63", "#b3261e", "#1d7344", "#8a5a00"
FONT = "Segoe UI"  # Tk picks a fallback on Mac and Linux


def write_excel(bills, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    def header(sheet):
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="0B6E8A")
            cell.alignment = Alignment(horizontal="center")
        sheet.freeze_panes = "A2"

    def link(cell, name):
        cell.hyperlink = (RECEIPT_DIR / name).as_uri()
        cell.font = Font(color="0563C1", underline="single")

    book = Workbook()
    sheet = book.active
    sheet.title = "House Bills"
    sheet.append(["Biller", "Amount (PHP)", "Overdue balance", "Total due", "Due date", "Status",
                  "Date paid", "Receipts", "Notes"])
    ordered = sorted(bills, key=lambda b: b["due"])
    for b in ordered:
        files = b.get("receipts", [])
        row = sheet.max_row + 1
        sheet.append([b["biller"], float(b["amount"]), float(b.get("balance", "0")), f"=B{row}+C{row}",
                      date.fromisoformat(b["due"]), status(b),
                      date.fromisoformat(b["paid"]) if b["paid"] else None,
                      f"{len(files)} file(s)" if files else "None", b["note"]])
        for col in (1, 9):  # typed text must never run as a formula
            sheet.cell(row, col).data_type = "s"
        for col in (2, 3, 4):
            sheet.cell(row, col).number_format = "#,##0.00"
        for col in (5, 7):
            sheet.cell(row, col).number_format = "mm-dd-yyyy"
        if files:
            link(sheet.cell(row, 8), files[0])
    last = sheet.max_row
    header(sheet)
    for letter, width in zip("ABCDEFGHI", (22, 15, 16, 15, 14, 18, 14, 14, 40)):
        sheet.column_dimensions[letter].width = width
    sheet.auto_filter.ref = f"A1:I{last}"
    if bills:
        sheet.cell(last + 2, 1, "TOTAL (shown rows)").font = Font(bold=True)
        for col, letter in ((2, "B"), (3, "C"), (4, "D")):
            cell = sheet.cell(last + 2, col, f"=SUBTOTAL(9,{letter}2:{letter}{last})")
            cell.font = Font(bold=True)
            cell.number_format = "#,##0.00"

    sheet = book.create_sheet("Receipt Files")
    sheet.append(["Biller", "Amount (PHP)", "Due date", "Receipt (click to open)"])
    for b in ordered:
        for name in b.get("receipts", []):
            sheet.append([b["biller"], float(b["amount"]), date.fromisoformat(b["due"]), name])
            row = sheet.max_row
            sheet.cell(row, 1).data_type = "s"
            sheet.cell(row, 2).number_format = "#,##0.00"
            sheet.cell(row, 3).number_format = "mm-dd-yyyy"
            link(sheet.cell(row, 4), name)
    header(sheet)
    for letter, width in zip("ABCD", (22, 16, 14, 50)):
        sheet.column_dimensions[letter].width = width
    sheet.auto_filter.ref = f"A1:D{max(sheet.max_row, 2)}"
    book.save(path)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Bahay Bills Tracker")
        self.geometry("980x760")
        self.minsize(820, 680)
        self.configure(bg=BG)
        self.set_style()
        self.bills = load_bills()
        self.editing = None

        header = tk.Frame(self, bg=DARK, padx=20, pady=14)
        header.pack(fill="x")
        tk.Label(header, text="Bahay Bills Tracker", bg=DARK, fg="white",
                 font=(FONT, 20, "bold")).pack(anchor="w")
        tk.Label(header, text="Meralco, Maynilad and other house bills", bg=DARK, fg="#cfe6ee",
                 font=(FONT, 10)).pack(anchor="w")

        cards = tk.Frame(self, bg=BG)
        cards.pack(fill="x", padx=14, pady=(14, 6))
        self.totals = []
        for col, (title, color) in enumerate([("TO PAY", BLUE), ("OVERDUE", RED), ("PAID THIS MONTH", GREEN)]):
            card = tk.Frame(cards, bg=CARD, padx=14, pady=10, highlightbackground=LINE, highlightthickness=1)
            card.grid(row=0, column=col, sticky="nsew", padx=6)
            cards.columnconfigure(col, weight=1, uniform="card")
            tk.Label(card, text=title, bg=CARD, fg=MUTED, font=(FONT, 9, "bold")).pack(anchor="w")
            value = tk.Label(card, bg=CARD, fg=color, font=(FONT, 18, "bold"))
            value.pack(anchor="w")
            self.totals.append(value)

        form = ttk.Frame(self, style="Card.TFrame", padding=12)
        form.pack(fill="x", padx=20, pady=6)
        self.inputs = {}
        for row, (key, label) in enumerate(FIELDS):
            ttk.Label(form, text=label, style="Card.TLabel").grid(row=row, column=0, sticky="w", pady=3)
            box = ttk.Combobox(form, values=BILLERS) if key == "biller" else ttk.Entry(form)
            box.grid(row=row, column=1, sticky="ew", padx=8, pady=2)
            self.inputs[key] = box
        form.columnconfigure(1, weight=1)

        buttons = ttk.Frame(self)
        buttons.pack(fill="x", padx=20, pady=6)
        for text, command in [("Save bill", self.save), ("Clear", self.clear), ("Edit", self.edit),
                              ("Paid / Unpaid", self.toggle), ("Receipts", self.receipts_dialog),
                              ("Delete", self.delete),
                              ("Export to Excel", self.export)]:
            style = {"Save bill": "Primary.TButton", "Delete": "Danger.TButton"}.get(text, "TButton")
            ttk.Button(buttons, text=text, command=command, style=style).pack(side="left", padx=(0, 8))

        columns = ("biller", "amount", "balance", "due", "status", "paid", "receipts", "note")
        self.table = ttk.Treeview(self, columns=columns, show="headings", selectmode="browse")
        for name in columns:
            self.table.heading(name, text=name.title())
            self.table.column(name, width=120)
        self.table.column("amount", anchor="e")
        self.table.column("receipts", width=90, anchor="center")
        self.table.column("balance", anchor="e")
        self.table.column("note", width=160)
        self.table.bind("<Double-1>", lambda event: self.receipts_dialog())
        for tag, color in [("overdue", RED), ("soon", AMBER), ("paid", GREEN), ("later", INK)]:
            self.table.tag_configure(tag, foreground=color)
        self.table.tag_configure("stripe", background="#f4f8fa")
        self.table.pack(fill="both", expand=True, padx=20, pady=(6, 18))
        self.clear()
        self.refresh()

    def set_style(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(".", background=BG, foreground=INK, font=(FONT, 10))
        style.configure("Card.TFrame", background=CARD)
        style.configure("Card.TLabel", background=CARD, foreground=MUTED)
        for name in ("TEntry", "TCombobox"):
            style.configure(name, fieldbackground="white", bordercolor=LINE, padding=5)
        for name, bg, fg, hover in [("TButton", CARD, INK, "#dcebf1"),
                                    ("Primary.TButton", BLUE, "white", DARK),
                                    ("Danger.TButton", CARD, RED, "#fbe3e1")]:
            style.configure(name, background=bg, foreground=fg, bordercolor=LINE,
                            padding=(14, 7), font=(FONT, 10, "bold"))
            style.map(name, background=[("active", hover)])
        style.configure("Treeview", background=CARD, fieldbackground=CARD, rowheight=30, bordercolor=LINE)
        style.configure("Treeview.Heading", background=BLUE, foreground="white", padding=7,
                        font=(FONT, 10, "bold"))
        style.map("Treeview.Heading", background=[("active", DARK)])
        style.map("Treeview", background=[("selected", "#bfe0eb")], foreground=[("selected", INK)])

    def refresh(self):
        self.table.delete(*self.table.get_children())
        # unpaid first, then by due date
        order = sorted(range(len(self.bills)), key=lambda i: (bool(self.bills[i]["paid"]), self.bills[i]["due"]))
        for row, i in enumerate(order):
            b = self.bills[i]
            s = status(b)
            if b["paid"]:
                tag = "paid"
            elif s.startswith("OVERDUE"):
                tag = "overdue"
            else:
                soon = (date.fromisoformat(b["due"]) - date.today()).days <= 7
                tag = "soon" if soon else "later"
            self.table.insert("", "end", iid=str(i), tags=(tag, "stripe") if row % 2 else (tag,),
                              values=(b["biller"], b["amount"], b.get("balance", "0.00"), show_date(b["due"]), s, show_date(b["paid"]),
                                      len(b.get("receipts", [])) or "-", b["note"]))
        unpaid = [b for b in self.bills if not b["paid"]]
        overdue = [b for b in unpaid if status(b).startswith("OVERDUE")]
        month = date.today().isoformat()[:7]
        paid = [b for b in self.bills if b["paid"].startswith(month)]
        carried = sum((Decimal(b.get("balance", "0")) for b in unpaid if b not in overdue), Decimal(0))
        for label, value in zip(self.totals, (total(unpaid), total(overdue) + carried, total(paid))):
            label["text"] = f"\u20b1{value:,.2f}"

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
        self.inputs["due"].insert(0, show_date(date.today().isoformat()))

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
            bill["receipts"] = self.bills[self.editing].get("receipts", [])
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
            value = self.bills[i].get(key, "")
            box.insert(0, show_date(value) if key in ("due", "paid") else value)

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

    def receipts_dialog(self):
        i = self.selected()
        if i is None:
            return
        win = tk.Toplevel(self)
        win.title(f"Receipts: {self.bills[i]['biller']} due {show_date(self.bills[i]['due'])}")
        win.configure(bg=BG)
        win.geometry("520x340")
        win.transient(self)
        tk.Label(win, bg=BG, fg=MUTED, font=(FONT, 9), anchor="w",
                 text="Photos and PDFs are copied into the 'receipts' folder next to this program."
                 ).pack(fill="x", padx=14, pady=(12, 0))
        box = tk.Listbox(win, font=(FONT, 10), activestyle="none", relief="flat", highlightthickness=1,
                         highlightbackground=LINE, selectbackground="#bfe0eb", selectforeground=INK)
        box.pack(fill="both", expand=True, padx=14, pady=8)

        def paint():
            box.delete(0, "end")
            for name in self.bills[i].get("receipts", []):
                box.insert("end", name)

        def names():
            return self.bills[i].get("receipts", [])

        def add():
            picked = filedialog.askopenfilenames(
                parent=win, title="Choose receipt photos or PDFs",
                filetypes=[("Photos and PDFs", "*.jpg *.jpeg *.png *.gif *.bmp *.webp *.heic *.pdf"),
                           ("All files", "*.*")])
            if not picked:
                return
            try:
                saved = [store_receipt(path, self.bills[i]) for path in picked]
            except (OSError, ValueError) as error:
                messagebox.showerror("Receipt not added", str(error), parent=win)
                return
            bills = list(self.bills)
            bills[i] = {**bills[i], "receipts": names() + saved}
            if self.commit(bills):
                paint()

        def view():
            if not box.curselection():
                messagebox.showinfo("Choose a receipt", "Click a receipt in the list first.", parent=win)
                return
            path = RECEIPT_DIR / names()[box.curselection()[0]]
            if not path.exists():
                messagebox.showerror("File missing", f"{path.name} is no longer in the receipts folder.", parent=win)
                return
            open_file(path)

        def remove():
            if not box.curselection():
                messagebox.showinfo("Choose a receipt", "Click a receipt in the list first.", parent=win)
                return
            name = names()[box.curselection()[0]]
            if not messagebox.askyesno("Remove receipt", f"Remove {name}?\nThe copy in the receipts folder is deleted. Your original photo is not.", parent=win):
                return
            bills = list(self.bills)
            bills[i] = {**bills[i], "receipts": [n for n in names() if n != name]}
            if self.commit(bills):
                (RECEIPT_DIR / name).unlink(missing_ok=True)
                paint()

        row = ttk.Frame(win)
        row.pack(fill="x", padx=14, pady=(0, 14))
        ttk.Button(row, text="Add photos / PDFs", style="Primary.TButton", command=add).pack(side="left", padx=(0, 8))
        ttk.Button(row, text="Open", command=view).pack(side="left", padx=(0, 8))
        ttk.Button(row, text="Open folder", command=lambda: (RECEIPT_DIR.mkdir(exist_ok=True), open_file(RECEIPT_DIR))).pack(side="left", padx=(0, 8))
        ttk.Button(row, text="Remove", style="Danger.TButton", command=remove).pack(side="left")
        box.bind("<Double-1>", lambda event: view())
        paint()

    def export(self):
        name = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="house-bills.xlsx",
                                            filetypes=[("Excel workbook", "*.xlsx")])
        if not name:
            return
        try:
            write_excel(self.bills, name)
        except ImportError:
            messagebox.showerror("One-time setup needed",
                                 "Close the app, run:  python -m pip install openpyxl\nThen open it again.")
        except (OSError, ValueError) as error:
            messagebox.showerror("Export failed", f"{error}\nIf the file is open in Excel, close it first.")
        else:
            messagebox.showinfo("Exported", f"Saved to {name}")


if __name__ == "__main__":
    App().mainloop()