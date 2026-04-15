# watch_sales_dashboard_full_threaded.py
"""
Watch Sales Dashboard — Full Update
- Watch ID Reset
- Automatic Excel export with Total Profit
- WhatsApp image report including Monthly Profit (Threaded & Reliable)
- CRUD, filters, and GUI
- Improved UI with colors and styled buttons
- Show Current Month / All Sales toggle buttons
"""

import sqlite3
from datetime import datetime
from collections import Counter
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd 
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pywhatkit as kit
import threading
import time

import sys
from pathlib import Path

# ---------------- CONFIG & FILE PATHS ----------------
import sys
from pathlib import Path

def get_app_dir():
    """
    Returns the folder where the app is running:
    - If EXE, the folder containing the EXE
    - If Python script, the folder containing the .py file
    """
    if getattr(sys, "frozen", False):
        # Running as EXE
        return Path(sys.executable).parent
    return Path(__file__).parent

APP_DIR = get_app_dir()

# Paths to your database and Excel
DB_FILE = APP_DIR / "sales.db"
EXCEL_FILE = APP_DIR / "sales.xlsx"
EXPORT_FOLDER = APP_DIR / "Watch"

# Make sure export folder exists
EXPORT_FOLDER.mkdir(parents=True, exist_ok=True)

# WhatsApp number and date format
MY_WHATSAPP_NUMBER = "+918850753726"
DATE_FORMAT = "%Y-%m-%d"

# ---------------- INITIALIZE DATABASE ----------------
import sqlite3

def get_connection():
    """Connects to SQLite database and returns connection."""
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    """Creates sales table if it does not exist."""
    with get_connection() as conn:
        cur = conn.cursor()
        cur.execute("""
        CREATE TABLE IF NOT EXISTS sales (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT,
            time TEXT,
            watch TEXT,
            cost REAL,
            price REAL,
            profit REAL,
            buyer_name TEXT,
            buyer_place TEXT,
            buyer_phone TEXT
        )
        """)
        conn.commit()

# Initialize DB (creates table if missing)
init_db()


def fetch_all_rows():
    with get_connection() as conn:
        cur = conn.cursor()
        cur.execute("SELECT * FROM sales ORDER BY id")
        return cur.fetchall()

def parse_date(s):
    if not s:
        return None
    try:
        return datetime.strptime(s, DATE_FORMAT)
    except:
        return None

# ---------------- AUTOMATIC EXCEL UPDATE ----------------
def update_excel_file(rows=None):
    if rows is None:
        rows = fetch_all_rows()
    if not rows:
        return

    df = pd.DataFrame([dict(r) for r in rows])
    df = df.sort_values(["date", "time"]).reset_index(drop=True)
    df.index += 1
    df.insert(0, "ID", df.index)
    df = df[["ID","date","time","watch","price","profit","buyer_name","buyer_place","buyer_phone"]]
    df.columns = ["ID","Date","Time","Watch","Price","Profit","Buyer Name","Buyer Place","Buyer Phone"]
    total_profit = df["Profit"].sum()
    total_row = pd.DataFrame([["","","","","Total Profit", f"{total_profit:.2f}","","",""]], columns=df.columns)
    df = pd.concat([df, total_row], ignore_index=True)
    try:
        df.to_excel(EXCEL_FILE, index=False)
    except Exception as e:
        print(f"Excel auto-save error: {e}")

# ---------------- IMAGE EXPORT ----------------
def export_report_image(rows, filename_prefix="watch_sales_report"):
    if not rows:
        return None

    EXPORT_FOLDER.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = EXPORT_FOLDER / f"{filename_prefix}_{ts}.png"

    df = pd.DataFrame([dict(r) for r in rows])
    select_cols = ["date","time","watch","price","profit","buyer_name","buyer_place","buyer_phone"]
    for c in select_cols:
        if c not in df.columns:
            df[c] = ""
    df = df[select_cols]
    df.columns = ["Date","Time","Watch","Price","Profit","Buyer Name","Place","Phone"]

    total_profit = df["Profit"].sum()
    total_row = pd.DataFrame([["", "", "", "Total Profit", f"{total_profit:.2f}", "", "", ""]], columns=df.columns)
    df = pd.concat([df, total_row], ignore_index=True)

    rows_count = max(len(df),1)
    fig_w, fig_h = 12, min(max(1.5 + rows_count * 0.35,3), 40)
    fig, ax = plt.subplots(figsize=(fig_w, fig_h))
    ax.axis('off')

    table = ax.table(cellText=df.values, colLabels=df.columns, cellLoc='center', loc='center')
    table.auto_set_font_size(False)
    base_font = 12 if rows_count <= 10 else max(8,int(12-(rows_count-10)*0.12))
    table.set_fontsize(base_font)
    table.scale(1, 1.1 + (rows_count/40))
    for (row,col),cell in table.get_celld().items():
        if row==0:
            cell.set_text_props(weight='bold')
            cell.set_facecolor("#f2f2f2")

    plt.tight_layout()
    plt.savefig(filename, bbox_inches='tight', dpi=120)
    plt.close(fig)
    return filename.resolve()

# ---------------- THREAD-SAFE WHATSAPP SENDING ----------------
def send_whatsapp_image_thread(rows=None, receiver=None):
    threading.Thread(target=_send_whatsapp_image_safe, args=(rows, receiver), daemon=True).start()

def _send_whatsapp_image_safe(rows=None, receiver=None):
    try:
        if rows is None:
            rows = fetch_all_rows()
        if not rows:
            root.after(0, lambda: messagebox.showinfo("Info", "No sales to send."))
            return

        img_file = export_report_image(rows)
        if not img_file:
            root.after(0, lambda: messagebox.showerror("Error", "Failed to create report image."))
            return

        if not receiver:
            receiver = MY_WHATSAPP_NUMBER
        receiver = receiver.strip().replace(" ", "")
        if not receiver.startswith("+"):
            receiver = "+" + receiver

        root.after(0, lambda: messagebox.showinfo("Info", "WhatsApp Web will open. Please wait..."))

        num_rows = len(rows)
        wait_time = max(15, min(30, int(num_rows * 0.3)))

        for attempt in range(3):
            try:
                kit.sendwhats_image(
                    receiver=receiver,
                    img_path=str(img_file),
                    caption="📊 Watch Sales Report",
                    wait_time=wait_time,
                    tab_close=True,
                    close_time=3
                )
                root.after(0, lambda: messagebox.showinfo("Success", f"Report sent to {receiver}"))
                break
            except Exception as e:
                if attempt < 2:
                    time.sleep(5)
                else:
                    root.after(0, lambda: messagebox.showerror("WhatsApp Error", f"Failed after 3 attempts:\n{e}"))

    except Exception as e:
        root.after(0, lambda: messagebox.showerror("WhatsApp Error", str(e)))

# ---------------- CRUD ----------------
def clear_entries():
    for e in [entry_watch,entry_cost,entry_price,entry_buyer_name,entry_buyer_place,entry_buyer_phone]:
        e.delete(0, tk.END)

def save_sale():
    item = entry_watch.get().strip()
    cost_txt = entry_cost.get().strip()
    price_txt = entry_price.get().strip()
    buyer_name = entry_buyer_name.get().strip()
    buyer_place = entry_buyer_place.get().strip()
    buyer_phone = entry_buyer_phone.get().strip()

    if not item or not cost_txt or not price_txt:
        messagebox.showerror("Error","Watch, Cost, and Price required")
        return
    try:
        cost = float(cost_txt)
        price = float(price_txt)
    except:
        messagebox.showerror("Error","Cost & Price must be numbers")
        return

    profit = price-cost
    now = datetime.now()
    try:
        with get_connection() as conn:
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO sales (date,time,watch,cost,price,profit,buyer_name,buyer_place,buyer_phone)
                VALUES (?,?,?,?,?,?,?,?,?)
            """,(now.strftime(DATE_FORMAT),now.strftime("%H:%M:%S"),
                 item,cost,price,profit,buyer_name,buyer_place,buyer_phone))
            conn.commit()
        messagebox.showinfo("Saved",f"Sale saved. Profit={profit:.2f}")
        clear_entries()
        show_current_month_treeview()
        update_excel_file()
    except Exception as e:
        messagebox.showerror("Error",f"{e}")

def delete_selected():
    sel = tree.selection()
    if not sel:
        messagebox.showerror("Error","Select a record.")
        return
    item_id = tree.item(sel[0])["values"][0]
    if not messagebox.askyesno("Confirm",f"Delete record {item_id}?"):
        return
    try:
        with get_connection() as conn:
            cur = conn.cursor()
            cur.execute("DELETE FROM sales WHERE id=?",(item_id,))
            conn.commit()
        show_current_month_treeview()
        update_excel_file()
    except Exception as e:
        messagebox.showerror("Error",f"{e}")

def delete_all():
    if not messagebox.askyesno("Confirm","Delete ALL records?"):
        return
    try:
        with get_connection() as conn:
            cur = conn.cursor()
            cur.execute("DELETE FROM sales")
            cur.execute("DELETE FROM sqlite_sequence WHERE name='sales'")
            conn.commit()
        show_current_month_treeview()
        update_excel_file()
    except Exception as e:
        messagebox.showerror("Error",f"{e}")

# ---------------- RESET ID ----------------
def reset_all_ids(silent=False):
    try:
        with get_connection() as conn:
            cur = conn.cursor()
            cur.execute("""
                CREATE TABLE temp_sales AS
                SELECT NULL AS id, date,time,watch,cost,price,profit,buyer_name,buyer_place,buyer_phone
                FROM sales ORDER BY id
            """)
            cur.execute("DROP TABLE sales")
            cur.execute("""
                CREATE TABLE sales (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    date TEXT,
                    time TEXT,
                    watch TEXT,
                    cost REAL,
                    price REAL,
                    profit REAL,
                    buyer_name TEXT,
                    buyer_place TEXT,
                    buyer_phone TEXT
                )
            """)
            cur.execute("""
                INSERT INTO sales (date,time,watch,cost,price,profit,buyer_name,buyer_place,buyer_phone)
                SELECT date,time,watch,cost,price,profit,buyer_name,buyer_place,buyer_phone
                FROM temp_sales
            """)
            cur.execute("DROP TABLE temp_sales")
            cur.execute("DELETE FROM sqlite_sequence WHERE name='sales'")
            conn.commit()
        show_current_month_treeview()
        if not silent:
            messagebox.showinfo("Success","Watch IDs have been reset (1…N).")
    except Exception as e:
        messagebox.showerror("Error",f"ID reset failed: {e}")

# ---------------- FILTERS ----------------
def apply_filters():
    name = fil_name.get().strip().lower()
    from_date = parse_date(fil_from.get().strip()) if fil_from.get().strip() else None
    to_date = parse_date(fil_to.get().strip()) if fil_to.get().strip() else None
    min_profit = float(fil_min.get()) if fil_min.get().strip() else None
    max_profit = float(fil_max.get()) if fil_max.get().strip() else None
    rows = fetch_all_rows()
    filtered = []
    for r in rows:
        date_obj = parse_date(r["date"])
        if name and name not in (r["watch"] or "").lower(): continue
        if from_date and (not date_obj or date_obj < from_date): continue
        if to_date and (not date_obj or date_obj > to_date): continue
        if min_profit is not None and (r["profit"] or 0) < min_profit: continue
        if max_profit is not None and (r["profit"] or 0) > max_profit: continue
        filtered.append(r)
    refresh_treeview(filtered)
    update_status_labels(rows=filtered, current_month_only=False)

def clear_filters():
    fil_name.delete(0,tk.END)
    fil_from.delete(0,tk.END)
    fil_to.delete(0,tk.END)
    fil_min.delete(0,tk.END)
    fil_max.delete(0,tk.END)
    show_current_month_treeview()

# ---------------- TREEVIEW ----------------
def refresh_treeview(rows=None):
    for i in tree.get_children(): 
        tree.delete(i)
    if rows is None:
        rows = fetch_all_rows()
    for r in rows:
        tree.insert("",tk.END,values=(
            r["id"],r["date"],r["time"],r["watch"],
            r["cost"],r["price"],r["profit"],
            r["buyer_name"],r["buyer_place"],r["buyer_phone"]
        ))

# ---------------- STATUS LABELS ----------------
def update_status_labels(rows=None, current_month_only=True):
    if rows is None:
        rows = fetch_all_rows()
    now = datetime.now()
    if current_month_only:
        rows = [r for r in rows if parse_date(r["date"]) and parse_date(r["date"]).month==now.month and parse_date(r["date"]).year==now.year]
        month_name = now.strftime("%B %Y")
    else:
        month_name = "All Time"

    monthly_profit = sum(r["profit"] or 0 for r in rows)
    watch_counter = Counter(r["watch"] for r in rows)
    total_price = sum(r["price"] or 0 for r in rows)

    lbl_monthly_profit.config(text=f"{month_name} Profit: {monthly_profit:.2f}")
    lbl_watch_count.config(text=f"{month_name} Watches Sold: {sum(watch_counter.values())}")
    lbl_total_price.config(text=f"{month_name} Total Price: {total_price:.2f}")

# ---------------- VIEW FUNCTIONS ----------------
def show_current_month_treeview():
    now = datetime.now()
    rows = [r for r in fetch_all_rows() if parse_date(r["date"]) and parse_date(r["date"]).month==now.month and parse_date(r["date"]).year==now.year]
    refresh_treeview(rows=rows)
    update_status_labels(rows=rows, current_month_only=True)

def show_all_sales_treeview():
    rows = fetch_all_rows()
    refresh_treeview(rows=rows)
    update_status_labels(rows=rows, current_month_only=False)

# ---------------- GUI ----------------
root = tk.Tk()
root.title("Watch Sales Dashboard — WhatsApp + Excel + ID Reset")
root.geometry("1150x850")
root.configure(bg="#f0f4f7")

main_frame = ttk.Frame(root, padding=10)
main_frame.pack(fill="both", expand=True)
main_frame.columnconfigure(0, weight=1)
main_frame.columnconfigure(1, weight=2)
main_frame.rowconfigure(0, weight=1)

# Left panel
left = ttk.Frame(main_frame)
left.grid(row=0, column=0, sticky="nsew", padx=(0,12))
ttk.Label(left, text="Shaikh Aryaan Sale", font=("Segoe UI",12,"bold")).grid(row=0,column=0,columnspan=2)
ttk.Label(left, text="Add Sale", font=("Segoe UI",12,"bold")).grid(row=1,column=0,columnspan=2,pady=(0,10))

labels = ["Watch","Cost Price","Selling Price","Buyer Name","Buyer Place","Buyer Phone"]
entries = []
for i,label in enumerate(labels):
    ttk.Label(left,text=label).grid(row=i+2,column=0,sticky="w")
    e = ttk.Entry(left, width=30 if i>2 else 20)
    e.grid(row=i+2, column=1, pady=2)
    entries.append(e)
(entry_watch,entry_cost,entry_price,entry_buyer_name,entry_buyer_place,entry_buyer_phone) = entries

def styled_btn(parent, text, cmd, row, col=0, colspan=1, pady=2):
    b = tk.Button(parent, text=text, command=cmd, width=25, bg="#4CAF50", fg="white",
                  font=("Segoe UI",10,"bold"), relief="raised")
    b.grid(row=row, column=col, columnspan=colspan, pady=pady)
    return b

# Save & CRUD Buttons
styled_btn(left, "Save Sale", save_sale, row=8, colspan=2, pady=5)
styled_btn(left,"Delete Selected",delete_selected,row=9,colspan=1,pady=4)
styled_btn(left,"Delete All",delete_all,row=9,col=1,pady=4)
styled_btn(left,"Reset All IDs",reset_all_ids,row=10,colspan=2,pady=6)

# Filters
ttk.Label(left,text="Filters", font=("Segoe UI",11,"bold")).grid(row=11,column=0,columnspan=2,pady=(10,4))
filter_labels = ["Watch contains","Date from","Date to","Min Profit","Max Profit"]
filter_entries=[]
for i,label in enumerate(filter_labels):
    ttk.Label(left,text=label).grid(row=i+12,column=0,sticky="w")
    e = ttk.Entry(left,width=20)
    e.grid(row=i+12,column=1,pady=2)
    filter_entries.append(e)
fil_name,fil_from,fil_to,fil_min,fil_max = filter_entries
styled_btn(left,"Apply Filters",apply_filters,row=17,colspan=1,pady=4)
styled_btn(left,"Clear Filters",clear_filters,row=17,col=1,pady=4)

# WhatsApp
ttk.Label(left,text="Customer WhatsApp Number").grid(row=18,column=0,sticky="w")
entry_customer_number=ttk.Entry(left,width=30)
entry_customer_number.grid(row=18,column=1,pady=2)
entry_customer_number.insert(0,MY_WHATSAPP_NUMBER)
styled_btn(left,"Send WhatsApp Report (Image)",lambda: send_whatsapp_image_thread(None, entry_customer_number.get()),row=19,colspan=2,pady=6)

# Current Month / All Sales
styled_btn(left,"Show Current Month",show_current_month_treeview,row=20,colspan=2,pady=4)
styled_btn(left,"Show All Sales",show_all_sales_treeview,row=21,colspan=2,pady=4)

# Right panel
right = ttk.Frame(main_frame)
right.grid(row=0, column=1, sticky="nsew")
status_frame = ttk.Frame(right)
status_frame.pack(fill="x", pady=(0,5))
lbl_monthly_profit = ttk.Label(status_frame,text="Monthly Profit: 0.00", font=("Segoe UI",11,"bold"))
lbl_monthly_profit.pack(side="left", padx=12)
lbl_watch_count = ttk.Label(status_frame,text="Total Watches Sold: 0", font=("Segoe UI",11,"bold"))
lbl_watch_count.pack(side="left", padx=12)
lbl_total_price = tk.Label(status_frame, text="Total Price: 0.00", font=("Segoe UI",12,"bold"), fg="#1E90FF")
lbl_total_price.pack(side="left", padx=12)

tree_frame = ttk.Frame(right)
tree_frame.pack(fill="both", expand=True)
cols = ("ID","Date","Time","Watch","Cost","Price","Profit","Buyer Name","Buyer Place","Buyer Phone")
tree = ttk.Treeview(tree_frame, columns=cols, show="headings")
col_widths = {
    "ID": 50,"Date": 120,"Time": 100,"Watch": 120,"Cost": 100,"Price": 100,
    "Profit": 100,"Buyer Name": 140,"Buyer Place": 120,"Buyer Phone": 150
}
for c in cols:
    anchor = "e" if c in ["ID","Cost","Price","Profit"] else "center"
    tree.heading(c, text=c)
    tree.column(c, anchor=anchor, width=col_widths.get(c, 100), stretch=True)
tree.pack(side="left", fill="both", expand=True)
scroll = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
scroll.pack(side="right", fill="y")
tree.configure(yscrollcommand=scroll.set)

# ---------------- INITIALIZE ----------------
show_current_month_treeview()
update_excel_file()

root.mainloop()
