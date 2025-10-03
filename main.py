import tkinter as tk
from tkinter import ttk, messagebox
import sqlite3, os, datetime
from openpyxl import Workbook

DB_PATH = "database/inventory.db"
REPORTS_DIR = "reports"

# ------------------ DATABASE INIT ------------------
def init_db():
    os.makedirs("database", exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    c.execute("""CREATE TABLE IF NOT EXISTS stock (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT,
        category TEXT,
        qty INTEGER,
        price REAL,
        min_qty INTEGER
    )""")

    c.execute("""CREATE TABLE IF NOT EXISTS suppliers (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT,
        phone TEXT,
        email TEXT,
        address TEXT
    )""")

    c.execute("""CREATE TABLE IF NOT EXISTS purchases (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        supplier_id INTEGER,
        item_id INTEGER,
        qty INTEGER,
        cost REAL,
        date TEXT,
        FOREIGN KEY (supplier_id) REFERENCES suppliers(id),
        FOREIGN KEY (item_id) REFERENCES stock(id)
    )""")

    conn.commit()
    conn.close()

# ------------------ STOCK FUNCTIONS ------------------
def add_stock(name, category, qty, price, min_qty):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("INSERT INTO stock (name, category, qty, price, min_qty) VALUES (?, ?, ?, ?, ?)",
              (name, category, qty, price, min_qty))
    conn.commit()
    conn.close()

def fetch_stock():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT * FROM stock")
    rows = c.fetchall()
    conn.close()
    return rows

def update_stock_qty(item_id, qty):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("UPDATE stock SET qty = qty + ? WHERE id=?", (qty, item_id))
    conn.commit()
    conn.close()

def check_low_stock():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT name, qty, min_qty FROM stock WHERE qty <= min_qty")
    alerts = c.fetchall()
    conn.close()
    return alerts

# ------------------ SUPPLIER FUNCTIONS ------------------
def add_supplier(name, phone, email, address):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("INSERT INTO suppliers (name, phone, email, address) VALUES (?, ?, ?, ?)",
              (name, phone, email, address))
    conn.commit()
    conn.close()

def fetch_suppliers():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT * FROM suppliers")
    rows = c.fetchall()
    conn.close()
    return rows

# ------------------ PURCHASE FUNCTIONS ------------------
def add_purchase(supplier_id, item_id, qty, cost):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    date = datetime.date.today().strftime("%Y-%m-%d")
    c.execute("INSERT INTO purchases (supplier_id, item_id, qty, cost, date) VALUES (?, ?, ?, ?, ?)",
              (supplier_id, item_id, qty, cost, date))
    conn.commit()
    conn.close()
    update_stock_qty(item_id, qty)

def fetch_purchases():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("""SELECT p.id, s.name, st.name, p.qty, p.cost, p.date
                 FROM purchases p
                 JOIN suppliers s ON p.supplier_id = s.id
                 JOIN stock st ON p.item_id = st.id""")
    rows = c.fetchall()
    conn.close()
    return rows

# ------------------ REPORTS ------------------
def export_stock_report():
    rows = fetch_stock()
    wb = Workbook()
    ws = wb.active
    ws.append(["ID", "Item", "Category", "Quantity", "Price", "Min Qty"])

    for r in rows:
        ws.append(r)

    os.makedirs(REPORTS_DIR, exist_ok=True)
    filename = f"{REPORTS_DIR}/stock_report_{datetime.date.today()}.xlsx"
    wb.save(filename)
    messagebox.showinfo("Report", f"Stock report exported to {filename}")

# ------------------ GUI ------------------
class InventoryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("📦 Inventory Management System")
        self.root.geometry("1000x600")

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True)

        self.stock_frame = ttk.Frame(self.notebook)
        self.suppliers_frame = ttk.Frame(self.notebook)
        self.purchases_frame = ttk.Frame(self.notebook)
        self.reports_frame = ttk.Frame(self.notebook)

        self.notebook.add(self.stock_frame, text="Stock")
        self.notebook.add(self.suppliers_frame, text="Suppliers")
        self.notebook.add(self.purchases_frame, text="Purchases")
        self.notebook.add(self.reports_frame, text="Reports")

        self.setup_stock_tab()
        self.setup_suppliers_tab()
        self.setup_purchases_tab()
        self.setup_reports_tab()

    # ---------------- STOCK TAB ----------------
    def setup_stock_tab(self):
        frame = self.stock_frame

        tk.Label(frame, text="Item Name").grid(row=0, column=0)
        self.stock_name = tk.Entry(frame); self.stock_name.grid(row=0, column=1)

        tk.Label(frame, text="Category").grid(row=1, column=0)
        self.stock_category = tk.Entry(frame); self.stock_category.grid(row=1, column=1)

        tk.Label(frame, text="Quantity").grid(row=2, column=0)
        self.stock_qty = tk.Entry(frame); self.stock_qty.grid(row=2, column=1)

        tk.Label(frame, text="Price").grid(row=3, column=0)
        self.stock_price = tk.Entry(frame); self.stock_price.grid(row=3, column=1)

        tk.Label(frame, text="Min Qty").grid(row=4, column=0)
        self.stock_min = tk.Entry(frame); self.stock_min.grid(row=4, column=1)

        tk.Button(frame, text="Add Stock", command=self.add_stock_action).grid(row=5, column=0, columnspan=2, pady=5)

        self.stock_table = ttk.Treeview(frame, columns=("id","name","category","qty","price","min_qty"), show="headings")
        for col in ("id","name","category","qty","price","min_qty"):
            self.stock_table.heading(col, text=col)
        self.stock_table.grid(row=6, column=0, columnspan=2)

        self.load_stock()

    def add_stock_action(self):
        try:
            add_stock(self.stock_name.get(), self.stock_category.get(),
                      int(self.stock_qty.get()), float(self.stock_price.get()),
                      int(self.stock_min.get()))
            messagebox.showinfo("Success", "Stock added successfully")
            self.load_stock()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def load_stock(self):
        for row in self.stock_table.get_children():
            self.stock_table.delete(row)
        for row in fetch_stock():
            self.stock_table.insert("", "end", values=row)

    # ---------------- SUPPLIERS TAB ----------------
    def setup_suppliers_tab(self):
        frame = self.suppliers_frame

        tk.Label(frame, text="Supplier Name").grid(row=0, column=0)
        self.sup_name = tk.Entry(frame); self.sup_name.grid(row=0, column=1)

        tk.Label(frame, text="Phone").grid(row=1, column=0)
        self.sup_phone = tk.Entry(frame); self.sup_phone.grid(row=1, column=1)

        tk.Label(frame, text="Email").grid(row=2, column=0)
        self.sup_email = tk.Entry(frame); self.sup_email.grid(row=2, column=1)

        tk.Label(frame, text="Address").grid(row=3, column=0)
        self.sup_address = tk.Entry(frame); self.sup_address.grid(row=3, column=1)

        tk.Button(frame, text="Add Supplier", command=self.add_supplier_action).grid(row=4, column=0, columnspan=2, pady=5)

        self.sup_table = ttk.Treeview(frame, columns=("id","name","phone","email","address"), show="headings")
        for col in ("id","name","phone","email","address"):
            self.sup_table.heading(col, text=col)
        self.sup_table.grid(row=5, column=0, columnspan=2)

        self.load_suppliers()

    def add_supplier_action(self):
        try:
            add_supplier(self.sup_name.get(), self.sup_phone.get(),
                         self.sup_email.get(), self.sup_address.get())
            messagebox.showinfo("Success", "Supplier added successfully")
            self.load_suppliers()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def load_suppliers(self):
        for row in self.sup_table.get_children():
            self.sup_table.delete(row)
        for row in fetch_suppliers():
            self.sup_table.insert("", "end", values=row)

    # ---------------- PURCHASES TAB ----------------
    def setup_purchases_tab(self):
        frame = self.purchases_frame

        tk.Label(frame, text="Supplier ID").grid(row=0, column=0)
        self.purchase_supplier = tk.Entry(frame); self.purchase_supplier.grid(row=0, column=1)

        tk.Label(frame, text="Item ID").grid(row=1, column=0)
        self.purchase_item = tk.Entry(frame); self.purchase_item.grid(row=1, column=1)

        tk.Label(frame, text="Quantity").grid(row=2, column=0)
        self.purchase_qty = tk.Entry(frame); self.purchase_qty.grid(row=2, column=1)

        tk.Label(frame, text="Cost").grid(row=3, column=0)
        self.purchase_cost = tk.Entry(frame); self.purchase_cost.grid(row=3, column=1)

        tk.Button(frame, text="Add Purchase", command=self.add_purchase_action).grid(row=4, column=0, columnspan=2, pady=5)

        self.purchase_table = ttk.Treeview(frame, columns=("id","supplier","item","qty","cost","date"), show="headings")
        for col in ("id","supplier","item","qty","cost","date"):
            self.purchase_table.heading(col, text=col)
        self.purchase_table.grid(row=5, column=0, columnspan=2)

        self.load_purchases()

    def add_purchase_action(self):
        try:
            add_purchase(int(self.purchase_supplier.get()), int(self.purchase_item.get()),
                         int(self.purchase_qty.get()), float(self.purchase_cost.get()))
            messagebox.showinfo("Success", "Purchase added successfully")
            self.load_purchases()
            self.load_stock()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def load_purchases(self):
        for row in self.purchase_table.get_children():
            self.purchase_table.delete(row)
        for row in fetch_purchases():
            self.purchase_table.insert("", "end", values=row)

    # ---------------- REPORTS TAB ----------------
    def setup_reports_tab(self):
        frame = self.reports_frame
        tk.Button(frame, text="📊 Export Stock Report", command=export_stock_report,
                  bg="blue", fg="white", font=("Arial", 12)).pack(pady=20)

        tk.Button(frame, text="⚠️ Check Low Stock", command=self.show_low_stock,
                  bg="red", fg="white", font=("Arial", 12)).pack(pady=20)

    def show_low_stock(self):
        alerts = check_low_stock()
        if not alerts:
            messagebox.showinfo("Low Stock", "No low stock items!")
        else:
            msg = "\n".join([f"{a[0]} - Qty: {a[1]} (Min: {a[2]})" for a in alerts])
            messagebox.showwarning("Low Stock Alerts", msg)

# ------------------ MAIN ------------------
if __name__ == "__main__":
    init_db()
    root = tk.Tk()
    app = InventoryApp(root)
    root.mainloop()
