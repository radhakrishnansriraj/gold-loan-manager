import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime, timedelta
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

try:
    from PIL import Image, ImageTk
except Exception:
    Image = None
    ImageTk = None

EXCEL_PATH = os.path.join(os.path.expanduser("~"), "OneDrive", "gold_loans.xlsx")
os.makedirs(os.path.dirname(EXCEL_PATH), exist_ok=True)

LOAN_HEADERS = [
    "Loan ID",
    "Loan Date",
    "Due Date",
    "Tenure (months)",
    "Status",
    "Overdue",
    "Customer Name",
    "Phone",
    "Email",
    "Address",
    "PAN / ID",
    "Nominee",
    "Customer Photo",
    "Gold Type",
    "Gold Purity (K)",
    "Gold Weight (g)",
    "Ornament Type",
    "Item Count",
    "Gold Photo",
    "Loan Amount",
    "Interest Rate (%)",
    "Per Gram Rate",
    "Total Gold Value",
    "LTV (%)",
    "Lender Name",
    "Lender Phone",
    "Lender Address",
    "Branch",
    "Agent Name",
    "Notes",
] # indices for fields
PAYMENT_HEADERS = ["Payment ID", "Loan ID", "Payment Date", "Payment Amount", "Payment Method", "Notes", "Balance After"]

def ensure_excel():
    if not os.path.exists(EXCEL_PATH):
        wb = Workbook()
        ws = wb.active
        ws.title = "Loans"
        ws.append(LOAN_HEADERS)
        wp = wb.create_sheet("Payments")
        wp.append(PAYMENT_HEADERS)
        wb.save(EXCEL_PATH)

def style_sheet(ws):
    for cell in ws[1]:
        cell.fill = PatternFill(start_color="FFD700", end_color="FFD700", fill_type="solid")
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))

def _process_images(path, size_mode):
    if not path:
        return ""
    try:
        img = Image.open(path)
    except Exception:
        return path
    box = 1024 if size_mode else 512
    img.thumbnail((box, box), Image.Resampling.LANCZOS)
    out_path = path
    ext = os.path.splitext(path)[1].lower()
    fmt = (ext[1:] if ext else "png").upper()
    if fmt not in {"PNG", "JPEG", "JPG", "WEBP"}:
        out_path = path + "_goldloan.png"
        fmt = "PNG"
    img.save(out_path, fmt)
    try:
        Image.open(out_path)
    except Exception:
        return path
    if out_path != path:
        try:
            os.remove(path)
        except OSError:
            pass
    return out_path

def _resize(path, size_mode):
    if not path:
        return ""
    try:
        img = Image.open(path)
    except Exception:
        return path
    img.thumbnail(((1024, 1024) if size_mode else (512, 512)), Image.Resampling.LANCZOS)
    fmt = (os.path.splitext(path)[1] or ".png").lower()
    out_path = path.rsplit(".", 1)[0] + "_small.jpg"
    try:
        img.save(out_path, "JPEG", quality=85)
        return out_path
    except Exception:
        return path

def add_loan():
    fields = {
        "customer_name": entry_name.get().strip(),
        "phone": entry_phone.get().strip(),
        "email": entry_email.get().strip(),
        "address": entry_address.get().strip(),
        "pan": entry_pan.get().strip(),
        "nominee": entry_nominee.get().strip(),
        "customer_photo": var_customer_photo.get().strip(),
        "gold_type": combo_gold_type.get().strip(),
        "purity": combo_purity.get().strip(),
        "gold_weight": entry_gold_weight.get().strip(),
        "ornament": combo_ornament.get().strip(),
        "item_count": entry_item_count.get().strip(),
        "gold_photo": var_gold_photo.get().strip(),
        "loan_amount": entry_loan_amount.get().strip(),
        "interest_rate": entry_interest_rate.get().strip(),
        "per_gram_rate": entry_per_gram_rate.get().strip(),
        "total_gold_value": entry_total_gold_value.get().strip(),
        "ltv": entry_ltv.get().strip(),
        "lender_name": entry_lender_name.get().strip(),
        "lender_phone": entry_lender_phone.get().strip(),
        "lender_address": entry_lender_address.get().strip(),
        "branch": entry_branch.get().strip(),
        "agent_name": entry_agent.get().strip(),
        "loan_date": entry_loan_date.get().strip(),
        "due_date": entry_due_date.get().strip(),
        "tenure": entry_tenure.get().strip(),
        "status": combo_status.get().strip(),
        "overdue": combo_overdue.get().strip(),
        "notes": entry_notes.get().strip(),
    }

    if not fields["customer_name"] or not fields["loan_amount"] or not fields["interest_rate"] or not fields["loan_date"]:
        messagebox.showwarning("Missing fields", "Customer Name, Loan Amount, Interest Rate, and Loan Date are required.")
        return

    try:
        loan_amount_val = float(fields["loan_amount"])
        interest_rate_val = float(fields["interest_rate"])
        gold_weight_val = float(fields["gold_weight"]) if fields["gold_weight"] else 0
        purity_val = int(fields["purity"]) if fields["purity"] else 0
        item_count_val = int(fields["item_count"]) if fields["item_count"] else 0
        tenure_val = int(fields["tenure"]) if fields["tenure"] else 0
        per_gram_val = float(fields["per_gram_rate"]) if fields["per_gram_rate"] else 0
        total_gold_val = float(fields["total_gold_value"]) if fields["total_gold_value"] else 0
        ltv_val = float(fields["ltv"]) if fields["ltv"] else 0
    except ValueError:
        messagebox.showerror("Invalid input", "Please enter valid numeric values for amounts, rates, weight, tenure.")
        return

    try:
        datetime.strptime(fields["loan_date"], "%Y-%m-%d")
    except ValueError:
        messagebox.showerror("Invalid date", "Loan Date must be in YYYY-MM-DD format.")
        return

    if fields["due_date"]:
        try:
            datetime.strptime(fields["due_date"], "%Y-%m-%d")
        except ValueError:
            messagebox.showerror("Invalid date", "Due Date must be in YYYY-MM-DD format.")
            return

    wb = load_workbook(EXCEL_PATH)
    ws = wb["Loans"]
    loan_id = ws.max_row
    ws.append([
        loan_id,
        fields["loan_date"],
        fields["due_date"],
        tenure_val,
        fields["status"],
        fields["overdue"],
        fields["customer_name"],
        fields["phone"],
        fields["email"],
        fields["address"],
        fields["pan"],
        fields["nominee"],
        fields["customer_photo"],
        fields["gold_type"],
        purity_val,
        gold_weight_val,
        fields["ornament"],
        item_count_val,
        fields["gold_photo"],
        loan_amount_val,
        interest_rate_val,
        per_gram_val,
        total_gold_val,
        ltv_val,
        fields["lender_name"],
        fields["lender_phone"],
        fields["lender_address"],
        fields["branch"],
        fields["agent_name"],
        fields["notes"],
    ])
    wb.save(EXCEL_PATH)
    messagebox.showinfo("Success", f"Loan added with ID {loan_id}.")
    clear_inputs()
    refresh_table()

def refresh_table(filter_text=""):
    for row in tree.get_children():
        tree.delete(row)
    wb = load_workbook(EXCEL_PATH)
    ws = wb["Loans"]
    include_closed = var_show_closed.get()
    query = filter_text.lower() if filter_text else ""
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        status = row[4] if len(row) > 4 else ""
        if status == "Closed" and not include_closed:
            continue
        if query:
            combined = " ".join(str(v) for v in row if v is not None).lower()
            if query not in combined:
                continue
        tree.insert("", "end", values=row)

def search_loans():
    query = entry_search.get().strip()
    refresh_table(filter_text=query)

def mark_selected_closed():
    selected = tree.selection()
    if not selected:
        messagebox.showinfo("Select loan", "Please select a loan from the table.")
        return
    values = tree.item(selected[0])["values"]
    loan_id = values[0]
    if not messagebox.askyesno("Confirm", f"Mark Loan ID {loan_id} as Closed?"):
        return
    wb = load_workbook(EXCEL_PATH)
    ws = wb["Loans"]
    for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
        cell = row[0]
        if cell.value == loan_id:
            ws.cell(row=cell.row, column=5, value="Closed")
            break
    wb.save(EXCEL_PATH)
    refresh_table()

def delete_selected():
    selected = tree.selection()
    if not selected:
        messagebox.showinfo("Select loan", "Please select a loan to delete.")
        return
    values = tree.item(selected[0])["values"]
    loan_id = values[0]
    if not messagebox.askyesno("Confirm Delete", f"Delete Loan ID {loan_id}?\nIt will be permanently removed."):
        return
    wb = load_workbook(EXCEL_PATH)
    ws = wb["Loans"]
    for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
        cell = row[0]
        if cell.value == loan_id:
            ws.delete_rows(cell.row)
            break
    wb.save(EXCEL_PATH)
    refresh_table()

def load_to_inputs():
    selected = tree.selection()
    if not selected:
        messagebox.showinfo("Select loan", "Please select a loan to edit.")
        return
    values = tree.item(selected[0])["values"]
    map_entries(values)
    btn_add.config(state="disabled")

def map_entries(values):
    entry_name.delete(0, tk.END); entry_name.insert(0, values[6] or "")
    entry_phone.delete(0, tk.END); entry_phone.insert(0, values[7] or "")
    entry_email.delete(0, tk.END); entry_email.insert(0, values[8] or "")
    entry_address.delete(0, tk.END); entry_address.insert(0, values[9] or "")
    entry_pan.delete(0, tk.END); entry_pan.insert(0, values[10] or "")
    entry_nominee.delete(0, tk.END); entry_nominee.insert(0, values[11] or "")
    var_customer_photo.set(values[12] or "")
    combo_gold_type.set(values[13] or "")
    combo_purity.set(values[14] or "")
    entry_gold_weight.delete(0, tk.END); entry_gold_weight.insert(0, values[15] or "")
    combo_ornament.set(values[16] or "")
    entry_item_count.delete(0, tk.END); entry_item_count.insert(0, values[17] or "")
    var_gold_photo.set(values[18] or "")
    entry_loan_amount.delete(0, tk.END); entry_loan_amount.insert(0, values[19] or "")
    entry_interest_rate.delete(0, tk.END); entry_interest_rate.insert(0, values[20] or "")
    entry_per_gram_rate.delete(0, tk.END); entry_per_gram_rate.insert(0, values[21] or "")
    entry_total_gold_value.delete(0, tk.END); entry_total_gold_value.insert(0, values[22] or "")
    entry_ltv.delete(0, tk.END); entry_ltv.insert(0, values[23] or "")
    entry_lender_name.delete(0, tk.END); entry_lender_name.insert(0, values[24] or "")
    entry_lender_phone.delete(0, tk.END); entry_lender_phone.insert(0, values[25] or "")
    entry_lender_address.delete(0, tk.END); entry_lender_address.insert(0, values[26] or "")
    entry_branch.delete(0, tk.END); entry_branch.insert(0, values[27] or "")
    entry_agent.delete(0, tk.END); entry_agent.insert(0, values[28] or "")
    entry_loan_date.delete(0, tk.END); entry_loan_date.insert(0, values[1] or "")
    entry_due_date.delete(0, tk.END); entry_due_date.insert(0, values[2] or "")
    entry_tenure.delete(0, tk.END); entry_tenure.insert(0, values[3] or "")
    combo_status.set(values[4] or "Active")
    combo_overdue.set(values[5] or "No")
    entry_notes.delete(0, tk.END); entry_notes.insert(0, values[29] or "")
    update_customer_photo_preview()
    update_gold_photo_preview()

def update_selected():
    selected = tree.selection()
    if not selected:
        messagebox.showinfo("Select loan", "Please select a loan to update.")
        return
    values = tree.item(selected[0])["values"]
    loan_id = values[0]
    # rebuild row dict
    row = {
        "loan_date": entry_loan_date.get().strip(),
        "due_date": entry_due_date.get().strip(),
        "tenure": entry_tenure.get().strip(),
        "status": combo_status.get().strip(),
        "overdue": combo_overdue.get().strip(),
        "customer_name": entry_name.get().strip(),
        "phone": entry_phone.get().strip(),
        "email": entry_email.get().strip(),
        "address": entry_address.get().strip(),
        "pan": entry_pan.get().strip(),
        "nominee": entry_nominee.get().strip(),
        "customer_photo": var_customer_photo.get().strip(),
        "gold_type": combo_gold_type.get().strip(),
        "purity": combo_purity.get().strip(),
        "gold_weight": entry_gold_weight.get().strip(),
        "ornament": combo_ornament.get().strip(),
        "item_count": entry_item_count.get().strip(),
        "gold_photo": var_gold_photo.get().strip(),
        "loan_amount": entry_loan_amount.get().strip(),
        "interest_rate": entry_interest_rate.get().strip(),
        "per_gram_rate": entry_per_gram_rate.get().strip(),
        "total_gold_value": entry_total_gold_value.get().strip(),
        "ltv": entry_ltv.get().strip(),
        "lender_name": entry_lender_name.get().strip(),
        "lender_phone": entry_lender_phone.get().strip(),
        "lender_address": entry_lender_address.get().strip(),
        "branch": entry_branch.get().strip(),
        "agent_name": entry_agent.get().strip(),
        "notes": entry_notes.get().strip(),
    }
    try:
        tenure_val = int(row["tenure"]) if row["tenure"] else 0
        purity_val = int(row["purity"]) if row["purity"] else 0
        item_count_val = int(row["item_count"]) if row["item_count"] else 0
        loan_amount_val = float(row["loan_amount"])
        interest_rate_val = float(row["interest_rate"])
        per_gram_val = float(row["per_gram_rate"]) if row["per_gram_rate"] else 0
        total_gold_val = float(row["total_gold_value"]) if row["total_gold_value"] else 0
        ltv_val = float(row["ltv"]) if row["ltv"] else 0
        gold_weight_val = float(row["gold_weight"]) if row["gold_weight"] else 0
    except ValueError:
        messagebox.showerror("Invalid input", "Numeric fields contain invalid values.")
        return

    wb = load_workbook(EXCEL_PATH)
    ws = wb["Loans"]
    for r in ws.iter_rows(min_row=2, min_col=1, max_col=1):
        cell = r[0]
        if cell.value == loan_id:
            ws.cell(row=cell.row, column=2, value=row["loan_date"])
            ws.cell(row=cell.row, column=3, value=row["due_date"])
            ws.cell(row=cell.row, column=4, value=tenure_val)
            ws.cell(row=cell.row, column=5, value=row["status"])
            ws.cell(row=cell.row, column=6, value=row["overdue"])
            ws.cell(row=cell.row, column=7, value=row["customer_name"])
            ws.cell(row=cell.row, column=8, value=row["phone"])
            ws.cell(row=cell.row, column=9, value=row["email"])
            ws.cell(row=cell.row, column=10, value=row["address"])
            ws.cell(row=cell.row, column=11, value=row["pan"])
            ws.cell(row=cell.row, column=12, value=row["nominee"])
            ws.cell(row=cell.row, column=13, value=row["customer_photo"])
            ws.cell(row=cell.row, column=14, value=row["gold_type"])
            ws.cell(row=cell.row, column=15, value=purity_val)
            ws.cell(row=cell.row, column=16, value=gold_weight_val)
            ws.cell(row=cell.row, column=17, value=row["ornament"])
            ws.cell(row=cell.row, column=18, value=item_count_val)
            ws.cell(row=cell.row, column=19, value=row["gold_photo"])
            ws.cell(row=cell.row, column=20, value=loan_amount_val)
            ws.cell(row=cell.row, column=21, value=interest_rate_val)
            ws.cell(row=cell.row, column=22, value=per_gram_val)
            ws.cell(row=cell.row, column=23, value=total_gold_val)
            ws.cell(row=cell.row, column=24, value=ltv_val)
            ws.cell(row=cell.row, column=25, value=row["lender_name"])
            ws.cell(row=cell.row, column=26, value=row["lender_phone"])
            ws.cell(row=cell.row, column=27, value=row["lender_address"])
            ws.cell(row=cell.row, column=28, value=row["branch"])
            ws.cell(row=cell.row, column=29, value=row["agent_name"])
            ws.cell(row=cell.row, column=30, value=row["notes"])
            break
    wb.save(EXCEL_PATH)
    messagebox.showinfo("Success", f"Loan ID {loan_id} updated.")
    clear_inputs()
    refresh_table()
    btn_add.config(state="normal")

def _preview(path, label, max_size):
    basename = os.path.basename(path)
    if not path:
        label.config(image="", text="Preview")
        return
    if Image is None:
        label.config(image="", text=basename)
        return
    try:
        img = Image.open(path)
        img.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
        tk_img = ImageTk.PhotoImage(img)
        label.config(image=tk_img, text="")
        label.image = tk_img
    except Exception:
        label.config(image="", text="Preview unavailable")

def update_customer_photo_preview(path=""):
    path = path or var_customer_photo.get().strip()
    _preview(path, lbl_cust_preview, 140)

def update_gold_photo_preview(path=""):
    path = path or var_gold_photo.get().strip()
    _preview(path, lbl_gold_preview, 140)

def on_customer_photo_change(path):
    var_customer_photo.set(path)
    update_customer_photo_preview(path)

def on_gold_photo_change(path):
    var_gold_photo.set(path)
    update_gold_photo_preview(path)

def open_customer_photo():
    path = filedialog.askopenfilename(filetypes=[("Images", "*.png;*.jpg;*.jpeg;*.webp")])
    if path:
        var_customer_photo.set(path)
        update_customer_photo_preview(path)

def open_gold_photo():
    path = filedialog.askopenfilename(filetypes=[("Images", "*.png;*.jpg;*.jpeg;*.webp")])
    if path:
        var_gold_photo.set(path)
        update_gold_photo_preview(path)

def clear_inputs():
    entry_name.delete(0, tk.END)
    entry_phone.delete(0, tk.END)
    entry_email.delete(0, tk.END)
    entry_address.delete(0, tk.END)
    entry_pan.delete(0, tk.END)
    entry_nominee.delete(0, tk.END)
    var_customer_photo.set("")
    combo_gold_type.set("")
    combo_purity.set("")
    entry_gold_weight.delete(0, tk.END)
    combo_ornament.set("")
    entry_item_count.delete(0, tk.END)
    var_gold_photo.set("")
    entry_loan_amount.delete(0, tk.END)
    entry_interest_rate.delete(0, tk.END)
    entry_per_gram_rate.delete(0, tk.END)
    entry_total_gold_value.delete(0, tk.END)
    entry_ltv.delete(0, tk.END)
    entry_lender_name.delete(0, tk.END)
    entry_lender_phone.delete(0, tk.END)
    entry_lender_address.delete(0, tk.END)
    entry_branch.delete(0, tk.END)
    entry_agent.delete(0, tk.END)
    entry_loan_date.delete(0, tk.END)
    entry_loan_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
    entry_due_date.delete(0, tk.END)
    entry_tenure.delete(0, tk.END)
    combo_status.set("Active")
    combo_overdue.set("No")
    entry_notes.delete(0, tk.END)
    lbl_cust_preview.config(image="", text="Customer Photo Preview")
    lbl_gold_preview.config(image="", text="Gold Photo Preview")
    btn_add.config(state="normal")

def open_payments():
    selected = tree.selection()
    if not selected:
        messagebox.showinfo("Select loan", "Please select a loan to view payments.")
        return
    loan_id = tree.item(selected[0])["values"][0]
    PaymentWindow(root, loan_id)

class PaymentWindow(tk.Toplevel):
    def __init__(self, parent, loan_id):
        super().__init__(parent)
        self.loan_id = loan_id
        self.title(f"Payments - Loan ID {loan_id}")
        self.geometry("1000x420")

        frm = ttk.LabelFrame(self, text="Add Payment")
        frm.pack(fill="x", padx=10, pady=8)
        ttk.Label(frm, text="Payment Date (YYYY-MM-DD)").grid(row=0, column=0, padx=4, pady=6, sticky="e")
        self.entry_date = ttk.Entry(frm, width=16)
        self.entry_date.grid(row=0, column=1, padx=4, pady=6)
        self.entry_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
        ttk.Label(frm, text="Amount").grid(row=0, column=2, padx=4, pady=6, sticky="e")
        self.entry_amount = ttk.Entry(frm, width=14)
        self.entry_amount.grid(row=0, column=3, padx=4, pady=6)
        ttk.Label(frm, text="Method").grid(row=0, column=4, padx=4, pady=6, sticky="e")
        self.combo_method = ttk.Combobox(frm, values=["Cash", "UPI", "Bank Transfer", "Cheque", "Other"], width=12, state="readonly")
        self.combo_method.set("Cash")
        self.combo_method.grid(row=0, column=5, padx=4, pady=6)
        ttk.Label(frm, text="Notes").grid(row=0, column=6, padx=4, pady=6, sticky="e")
        self.entry_pay_notes = ttk.Entry(frm, width=30)
        self.entry_pay_notes.grid(row=0, column=7, padx=4, pady=6)
        ttk.Button(frm, text="Add Payment", command=self.add_payment).grid(row=0, column=8, padx=8, pady=6)

        self.tree = ttk.Treeview(self, columns=PAYMENT_HEADERS, show="headings", height=12)
        for col in PAYMENT_HEADERS:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=140, anchor="w")
        self.tree.pack(fill="both", expand=True, padx=10, pady=5)
        self.refresh()

    def refresh(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        wb = load_workbook(EXCEL_PATH)
        ws = wb["Payments"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row and row[1] == self.loan_id:
                self.tree.insert("", "end", values=row)

    def add_payment(self):
        pay_date = self.entry_date.get().strip()
        amount = self.entry_amount.get().strip()
        method = self.combo_method.get().strip()
        notes = self.entry_pay_notes.get().strip()
        if not pay_date or not amount or not method:
            messagebox.showwarning("Missing", "Payment Date, Amount, and Method are required.")
            return
        try:
            amount_val = float(amount)
            datetime.strptime(pay_date, "%Y-%m-%d")
        except ValueError:
            messagebox.showerror("Invalid", "Date must be YYYY-MM-DD and Amount must be a number.")
            return

        wb = load_workbook(EXCEL_PATH)
        ws_loans = wb["Loans"]
        principal = rate = loan_date_str = 0
        for row in ws_loans.iter_rows(min_row=2, values_only=True):
            if row and row[0] == self.loan_id:
                principal = float(row[19]) if row[19] else 0
                rate = float(row[20]) if row[20] else 0
                loan_date_str = row[1]
                break
        days = (datetime.strptime(pay_date, "%Y-%m-%d") - datetime.strptime(loan_date_str, "%Y-%m-%d")).days if loan_date_str else 0
        interest = max(0, principal * rate * days / (100 * 365))
        balance = max(0, principal + interest - amount_val)

        wp = wb["Payments"]
        pay_id = wp.max_row
        wp.append([pay_id, self.loan_id, pay_date, amount_val, method, notes, round(balance, 2)])
        wb.save(EXCEL_PATH)
        messagebox.showinfo("Success", f"Payment recorded. Remaining balance: {balance:.2f}")
        self.entry_amount.delete(0, tk.END)
        self.entry_pay_notes.delete(0, tk.END)
        self.refresh()

# ---------- MAIN GUI ----------
ensure_excel()

root = tk.Tk()
root.title("Gold Loan Manager")
root.geometry("1580x1050")

style = ttk.Style()
style.theme_use("clam")
style.configure("Treeview", rowheight=28, font=("Segoe UI", 10))
style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))

# Lender & company
frame_lender = ttk.LabelFrame(root, text="Lender / Company")
frame_lender.pack(fill="x", padx=10, pady=5)
ttk.Label(frame_lender, text="Lender Name").grid(row=0, column=0, padx=4, pady=6, sticky="e")
entry_lender_name = ttk.Entry(frame_lender, width=28)
entry_lender_name.grid(row=0, column=1, padx=4, pady=6)
ttk.Label(frame_lender, text="Phone").grid(row=0, column=2, padx=4, pady=6, sticky="e")
entry_lender_phone = ttk.Entry(frame_lender, width=18)
entry_lender_phone.grid(row=0, column=3, padx=4, pady=6)
ttk.Label(frame_lender, text="Address").grid(row=0, column=4, padx=4, pady=6, sticky="e")
entry_lender_address = ttk.Entry(frame_lender, width=60)
entry_lender_address.grid(row=0, column=5, padx=4, pady=6)
ttk.Label(frame_lender, text="Branch").grid(row=0, column=6, padx=4, pady=6, sticky="e")
entry_branch = ttk.Entry(frame_lender, width=22)
entry_branch.grid(row=0, column=7, padx=4, pady=6)
ttk.Label(frame_lender, text="Agent Name").grid(row=0, column=8, padx=4, pady=6, sticky="e")
entry_agent = ttk.Entry(frame_lender, width=22)
entry_agent.grid(row=0, column=9, padx=4, pady=6)

# Entry frame
frame_input = ttk.LabelFrame(root, text="New Loan Entry")
frame_input.pack(fill="x", padx=10, pady=5)

# Row 0 - basic customer
ttk.Label(frame_input, text="Customer Name").grid(row=0, column=0, padx=4, pady=6, sticky="e")
entry_name = ttk.Entry(frame_input, width=22)
entry_name.grid(row=0, column=1, padx=4, pady=6)
ttk.Label(frame_input, text="Phone").grid(row=0, column=2, padx=4, pady=6, sticky="e")
entry_phone = ttk.Entry(frame_input, width=16)
entry_phone.grid(row=0, column=3, padx=4, pady=6)
ttk.Label(frame_input, text="Email").grid(row=0, column=4, padx=4, pady=6, sticky="e")
entry_email = ttk.Entry(frame_input, width=22)
entry_email.grid(row=0, column=5, padx=4, pady=6)
ttk.Label(frame_input, text="Address").grid(row=0, column=6, padx=4, pady=6, sticky="e")
entry_address = ttk.Entry(frame_input, width=40)
entry_address.grid(row=0, column=7, padx=4, pady=6)
ttk.Label(frame_input, text="PAN/ID").grid(row=0, column=8, padx=4, pady=6, sticky="e")
entry_pan = ttk.Entry(frame_input, width=18)
entry_pan.grid(row=0, column=9, padx=4, pady=6)

# Row 1 - customer docs & nominee
ttk.Label(frame_input, text="Nominee").grid(row=1, column=0, padx=4, pady=6, sticky="e")
entry_nominee = ttk.Entry(frame_input, width=20)
entry_nominee.grid(row=1, column=1, padx=4, pady=6)
ttk.Label(frame_input, text="Customer Photo").grid(row=1, column=2, padx=4, pady=6, sticky="e")
var_customer_photo = tk.StringVar()
entry_customer_photo = ttk.Entry(frame_input, textvariable=var_customer_photo, width=36)
entry_customer_photo.grid(row=1, column=3, padx=4, pady=6)
ttk.Button(frame_input, text="Browse", command=open_customer_photo).grid(row=1, column=4, padx=4, pady=6)

# Row 2 - gold details
ttk.Label(frame_input, text="Gold Type").grid(row=2, column=0, padx=4, pady=6, sticky="e")
combo_gold_type = ttk.Combobox(frame_input, values=["Gold", "Silver", "Platinum", "Other"], width=12, state="readonly")
combo_gold_type.grid(row=2, column=1, padx=4, pady=6)
ttk.Label(frame_input, text="Purity (K)").grid(row=2, column=2, padx=4, pady=6, sticky="e")
combo_purity = ttk.Combobox(frame_input, values=["24K", "22K", "18K", "14K", "Other"], width=12, state="readonly")
combo_purity.grid(row=2, column=3, padx=4, pady=6)
ttk.Label(frame_input, text="Gold Weight (g)").grid(row=2, column=4, padx=4, pady=6, sticky="e")
entry_gold_weight = ttk.Entry(frame_input, width=14)
entry_gold_weight.grid(row=2, column=5, padx=4, pady=6)
ttk.Label(frame_input, text="Ornament Type").grid(row=2, column=6, padx=4, pady=6, sticky="e")
combo_ornament = ttk.Combobox(frame_input, values=["Chain", "Ring", "Bangle", "Earrings", "Coin", "Bar", "Other"], width=12, state="readonly")
combo_ornament.grid(row=2, column=7, padx=4, pady=6)
ttk.Label(frame_input, text="Item Count").grid(row=2, column=8, padx=4, pady=6, sticky="e")
entry_item_count = ttk.Entry(frame_input, width=10)
entry_item_count.grid(row=2, column=9, padx=4, pady=6)

# Row 3 - gold photo & valuation
ttk.Label(frame_input, text="Gold Photo").grid(row=3, column=0, padx=4, pady=6, sticky="e")
var_gold_photo = tk.StringVar()
entry_gold_photo = ttk.Entry(frame_input, textvariable=var_gold_photo, width=36)
entry_gold_photo.grid(row=3, column=1, padx=4, pady=6)
ttk.Button(frame_input, text="Browse", command=open_gold_photo).grid(row=3, column=2, padx=4, pady=6)

# Row 4 - LTV, dates, tenure, status
ttk.Label(frame_input, text="LTV (%)").grid(row=4, column=0, padx=4, pady=6, sticky="e")
entry_ltv = ttk.Entry(frame_input, width=12)
entry_ltv.grid(row=4, column=1, padx=4, pady=6)
ttk.Label(frame_input, text="Loan Date (YYYY-MM-DD)").grid(row=4, column=2, padx=4, pady=6, sticky="e")
entry_loan_date = ttk.Entry(frame_input, width=16)
entry_loan_date.grid(row=4, column=3, padx=4, pady=6)
entry_loan_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
ttk.Label(frame_input, text="Due Date").grid(row=4, column=4, padx=4, pady=6, sticky="e")
entry_due_date = ttk.Entry(frame_input, width=16)
entry_due_date.grid(row=4, column=5, padx=4, pady=6)
ttk.Label(frame_input, text="Tenure (months)").grid(row=4, column=6, padx=4, pady=6, sticky="e")
entry_tenure = ttk.Entry(frame_input, width=12)
entry_tenure.grid(row=4, column=7, padx=4, pady=6)
ttk.Label(frame_input, text="Status").grid(row=4, column=8, padx=4, pady=6, sticky="e")
combo_status = ttk.Combobox(frame_input, values=["Active", "Closed", "Pre-closed", "Overdue", "NPA"], width=12, state="readonly")
combo_status.set("Active")
combo_status.grid(row=4, column=9, padx=4, pady=6)
ttk.Label(frame_input, text="Overdue").grid(row=4, column=10, padx=4, pady=6, sticky="e")
combo_overdue = ttk.Combobox(frame_input, values=["Yes", "No"], width=12, state="readonly")
combo_overdue.set("No")
combo_overdue.grid(row=4, column=11, padx=4, pady=6)

# Row 5 - notes & buttons
ttk.Label(frame_input, text="Notes").grid(row=5, column=0, padx=4, pady=6, sticky="e")
entry_notes = ttk.Entry(frame_input, width=120)
entry_notes.grid(row=5, column=1, columnspan=6, padx=4, pady=6, sticky="w")
btn_add = ttk.Button(frame_input, text="Add Loan", command=add_loan)
btn_add.grid(row=5, column=7, padx=8, pady=6)
ttk.Button(frame_input, text="Update Selected", command=update_selected).grid(row=5, column=8, padx=8, pady=6)
ttk.Button(frame_input, text="Load to Edit", command=load_to_inputs).grid(row=5, column=9, padx=8, pady=6)
ttk.Button(frame_input, text="New Loan", command=lambda: (clear_inputs(), refresh_table())).grid(row=5, column=10, padx=8, pady=6)

# Preview blocks - right side, big and separate, aligned by row
Frame(width=10, height=220, bg="SystemButtonFace").place(x=1190, y=40)
lbl_cust_preview = ttk.Label(frame_input, text="Customer Photo Preview", relief="solid", anchor="center")
lbl_cust_preview.place(x=1210, y=42, width=240, height=180)

lbl_gold_preview = ttk.Label(frame_input, text="Gold Photo Preview", relief="solid", anchor="center")
lbl_gold_preview.place(x=1210, y=230, width=240, height=180)

# Size controls side stack
photo_size = tk.StringVar(value="Original")
frame_sizes = ttk.Frame(frame_input)
frame_sizes.place(x=1210, y=218)
ttk.Label(frame_sizes, text="Preview size:", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 6))
for option in ["Original", "1024", "512"]:
    ttk.Radiobutton(frame_sizes, text=option, variable=photo_size, value=option, command=lambda opt=option: (
        preview_customer_size(opt), preview_gold_size(opt)
    )).pack(side="left", padx=6)

# Actions frame
frame_actions = ttk.Frame(root)
frame_actions.pack(fill="x", padx=10, pady=5)
entry_search = ttk.Entry(frame_actions, width=50)
entry_search.pack(side="left", padx=5)
ttk.Button(frame_actions, text="Search", command=search_loans).pack(side="left", padx=5)
ttk.Button(frame_actions, text="Refresh", command=refresh_table).pack(side="left", padx=5)
var_show_closed = tk.BooleanVar(value=False)
chk_closed = ttk.Checkbutton(frame_actions, text="Show Closed", variable=var_show_closed, command=refresh_table)
chk_closed.pack(side="left", padx=5)
ttk.Button(frame_actions, text="Mark Selected as Closed", command=mark_selected_closed).pack(side="left", padx=5)
ttk.Button(frame_actions, text="Delete Selected", command=delete_selected).pack(side="left", padx=5)
ttk.Button(frame_actions, text="Payments", command=open_payments).pack(side="left", padx=5)

# Table
frame_table = ttk.Frame(root)
frame_table.pack(fill="both", expand=True, padx=10, pady=5)
tree = ttk.Treeview(frame_table, columns=LOAN_HEADERS, show="headings", height=18)
for col in LOAN_HEADERS:
    tree.heading(col, text=col)
    tree.column(col, width=130, anchor="w")
scroll_y = ttk.Scrollbar(frame_table, orient="vertical", command=tree.yview)
scroll_x = ttk.Scrollbar(frame_table, orient="horizontal", command=tree.xview)
tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
tree.grid(row=0, column=0, sticky="nsew")
scroll_y.grid(row=0, column=1, sticky="ns")
scroll_x.grid(row=1, column=0, sticky="ew")
frame_table.rowconfigure(0, weight=1)
frame_table.columnconfigure(0, weight=1)

refresh_table()
root.mainloop()
