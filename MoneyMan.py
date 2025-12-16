import sqlite3
import csv
import os
from datetime import datetime
from collections import defaultdict, OrderedDict

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from ttkbootstrap import Style
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime
from tkinter import filedialog, messagebox
import ttkbootstrap

DB_FILE = 'money_man.db'

# ---------- Database ----------
def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    # expenses
    c.execute('''
        CREATE TABLE IF NOT EXISTS expenses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT NOT NULL,
            category TEXT NOT NULL,
            amount REAL NOT NULL,
            note TEXT
        )
    ''')

    # income (DITAMBAHKAN)
    c.execute('''
        CREATE TABLE IF NOT EXISTS income (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT NOT NULL,
            category TEXT NOT NULL,
            amount REAL NOT NULL,
            note TEXT
        )
    ''')

    conn.commit()
    conn.close()


def query_db(query, params=(), fetch=False):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute(query, params)
    data = None
    if fetch:
        data = c.fetchall()
    conn.commit()
    conn.close()
    return data

# ---------- Application ----------
class MoneyManApp:
    def __init__(self, root, style: Style):
        self.root = root
        self.style = style if isinstance(style, Style) else Style(theme="litera")
        self.root.title("MoneyMan")
        self.root.geometry("1150x740")
        self.root.minsize(900, 620)

        # optional icon
        try:
            if os.path.exists("icon.ico"):
                self.root.iconbitmap("icon.ico")
        except Exception:
            pass

        # current view: 'dashboard' | 'expenses' | 'income'
        self.view = 'dashboard'

        # build UI
        self.setup_layout()
        # initial load
        self.show_dashboard()
        self.update_stats()


    def format_rp(self, value):
        try:
            value = float(value)
            formatted = f"{value:,.2f}"          # 750,000.00
            formatted = formatted.replace(",", "X").replace(".", ",").replace("X", ".")
            return f"Rp {formatted}"
        except:
            return value


    # ---- layout ----
    def setup_layout(self):
        container = ttk.Frame(self.root, padding=12)
        container.pack(fill=tk.BOTH, expand=True)
        container.columnconfigure(1, weight=1)
        container.rowconfigure(1, weight=1)

        # header
        header = ttk.Frame(container)
        header.grid(row=0, column=0, columnspan=2, sticky="nsew", pady=(0, 8))
        header.columnconfigure(0, weight=1)

        lbl_title = ttk.Label(header, text="MoneyMan", font=("Segoe UI", 16, "bold"))
        lbl_title.grid(row=0, column=0, sticky="w")

        # theme toggle
        self.theme_btn = ttk.Button(header, text="Mode Gelap", bootstyle="secondary outline", command=self.toggle_theme)
        # self.theme_btn.grid(row=0, column=1, sticky="e", padx=6)
        # export (exports current view)
        self.export_btn = ttk.Button(header, text="Ekspor CSV", command=self.export_current_view)
        self.export_btn.grid(row=0, column=2, sticky="e", padx=6)

        # sidebar
        sidebar = ttk.Frame(container, width=240, padding=8)
        sidebar.grid(row=1, column=0, sticky="nsw", padx=(0, 10))
        sidebar.grid_propagate(False)

        ttk.Label(sidebar, text="Navigasi", font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(4, 8))

        ttk.Button(sidebar, text="Dashboard", command=self.show_dashboard, bootstyle="info").pack(fill="x", pady=4)
        ttk.Button(sidebar, text="Pengeluaran", command=self.show_expenses_view, bootstyle="primary").pack(fill="x", pady=4)
        ttk.Button(sidebar, text="Pemasukan", command=self.show_income_view, bootstyle="success").pack(fill="x", pady=4)
        ttk.Separator(sidebar).pack(fill="x", pady=8)

        ttk.Label(sidebar, text="Statistik Cepat", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(4, 6))
        self.lbl_total_income = ttk.Label(sidebar, text="Total Pemasukan: Rp.0")
        self.lbl_total_income.pack(anchor="w")
        self.lbl_total_expense = ttk.Label(sidebar, text="Total Pengeluaran: 0")
        self.lbl_total_expense.pack(anchor="w")
        self.lbl_balance = ttk.Label(sidebar, text="Saldo: 0")
        self.lbl_balance.pack(anchor="w")

        ttk.Separator(sidebar).pack(fill="x", pady=8)
        ttk.Label(sidebar, text="Petunjuk", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(4, 6))
        ttk.Label(sidebar, text="- Gunakan menu di atas untuk berpindah\n- Pilih baris untuk update/hapus\n- Export = Data yang tampil").pack(anchor="w")

        # main area
        self.main = ttk.Frame(container)
        self.main.grid(row=1, column=1, sticky="nsew")
        self.main.columnconfigure(0, weight=1)
        self.main.rowconfigure(3, weight=1)

        # Views containers (we will pack/grid as needed)
        self._build_dashboard()
        self._build_expense_view()
        self._build_income_view()

    # ---- dashboard content ----
    def _build_dashboard(self):
        self.dashboard_frame = ttk.Frame(self.main, padding=6)

        top_frame = ttk.Frame(self.dashboard_frame)
        top_frame.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        top_frame.columnconfigure(0, weight=1)
        ttk.Label(top_frame, text="Ringkasan", font=("Segoe UI", 14, "bold")).grid(row=0, column=0, sticky="w")

        # summary boxes
        sums_frame = ttk.Frame(self.dashboard_frame)
        sums_frame.grid(row=1, column=0, sticky="ew", pady=(6, 10))
        sums_frame.columnconfigure((0, 1, 2), weight=1)

        self.box_income = ttk.LabelFrame(sums_frame, text="Total Pemasukan")
        self.box_income.grid(row=0, column=0, padx=6, sticky="nsew")
        self.box_income_val = ttk.Label(self.box_income, text="0", font=("Segoe UI", 12, "bold"))
        self.box_income_val.pack(padx=8, pady=10)

        self.box_expense = ttk.LabelFrame(sums_frame, text="Total Pengeluaran")
        self.box_expense.grid(row=0, column=1, padx=6, sticky="nsew")
        self.box_expense_val = ttk.Label(self.box_expense, text="0", font=("Segoe UI", 12, "bold"))
        self.box_expense_val.pack(padx=8, pady=10)

        self.box_balance = ttk.LabelFrame(sums_frame, text="Saldo")
        self.box_balance.grid(row=0, column=2, padx=6, sticky="nsew")
        self.box_balance_val = ttk.Label(self.box_balance, text="0", font=("Segoe UI", 12, "bold"))
        self.box_balance_val.pack(padx=8, pady=10)

        # chart area
        chart_frame = ttk.Frame(self.dashboard_frame)
        chart_frame.grid(row=2, column=0, sticky="nsew")
        chart_frame.rowconfigure(0, weight=1)
        chart_frame.columnconfigure(0, weight=1)

        self.fig = Figure(figsize=(7, 4), dpi=100)
        self.ax = self.fig.add_subplot(111)
        self.ax.set_title("Pemasukan vs Pengeluaran")
        self.chart_canvas = FigureCanvasTkAgg(self.fig, master=chart_frame)
        self.chart_canvas.get_tk_widget().pack(fill="both", expand=True)

    # ---- expense view ----
    def _build_expense_view(self):
        self.expense_frame = ttk.Frame(self.main, padding=6)
        
        # ---- Form input ----
        form = ttk.Frame(self.expense_frame)
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(6, weight=1)

        ttk.Label(form, text="Tanggal (YYYY-MM-DD)").grid(row=0, column=0, sticky="w")
        self.exp_date = ttk.Entry(form, width=14)
        self.exp_date.grid(row=1, column=0, padx=6, pady=6)

        ttk.Label(form, text="Kategori").grid(row=0, column=1, sticky="w")
        self.exp_cat = ttk.Entry(form, width=18)
        self.exp_cat.grid(row=1, column=1, padx=6, pady=6)

        ttk.Label(form, text="Uang Keluar").grid(row=0, column=2, sticky="w")
        self.exp_amt = ttk.Entry(form, width=12)
        self.exp_amt.grid(row=1, column=2, padx=6, pady=6)

        ttk.Label(form, text="Catatan").grid(row=0, column=3, sticky="w")
        self.exp_note = ttk.Entry(form, width=30)
        self.exp_note.grid(row=1, column=3, padx=6, pady=6)

        ttk.Button(form, text="Tambah", bootstyle="outline-success", command=self.add_expense).grid(row=1, column=4, padx=8, pady=6)
        ttk.Button(form, text="Perbarui", command=self.update_expense).grid(row=1, column=5, padx=8, pady=6)
        ttk.Button(form, text="Hapus", bootstyle="danger", command=self.delete_expense).grid(row=1, column=6, padx=8, pady=6, sticky="e")

        # ---- Filter ----
        filter_frame = ttk.LabelFrame(self.expense_frame, text="Filter Tanggal")
        filter_frame.grid(row=1, column=0, sticky="ew", pady=10)
        ttk.Label(filter_frame, text="Dari").grid(row=0, column=0)
        self.exp_f_from = ttk.Entry(filter_frame, width=14)
        self.exp_f_from.grid(row=1, column=0, padx=6, pady=6)
        ttk.Label(filter_frame, text="Sampai").grid(row=0, column=1)
        self.exp_f_to = ttk.Entry(filter_frame, width=14)
        self.exp_f_to.grid(row=1, column=1, padx=6, pady=6)
        ttk.Button(filter_frame, text="Terapkan", command=self.apply_expense_filter).grid(row=1, column=2, padx=8, pady=6)
        ttk.Button(filter_frame, text="Reset", command=self.reset_expense_filter).grid(row=1, column=3, padx=8, pady=6)

        # ---- Table ----
        table_frame = ttk.Frame(self.expense_frame)
        table_frame.grid(row=2, column=0, sticky="nsew", padx=6, pady=6)
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        cols = ("id", "Tanggal", "Kategori", "Uang Keluar", "Catatan")
        self.exp_tree = ttk.Treeview(table_frame, columns=cols, show="headings", height=18)

        for c in cols:
            if c == "id":
            # SEMBUNYIKAN ID
                self.exp_tree.heading("id", text="")
                self.exp_tree.column("id", width=0, stretch=False)
            elif c == "Tanggal":
                self.exp_tree.heading(c, text="Tanggal")
                self.exp_tree.column(c, anchor="center", width=100)
            elif c == "Kategori":
                self.exp_tree.heading(c, text="Kategori")
                self.exp_tree.column(c, anchor="center", width=150)
            elif c == "Uang Keluar":
                self.exp_tree.heading(c, text="Uang Keluar")
                self.exp_tree.column(c, anchor="center", width=120)
            elif c == "Catatan":
                self.exp_tree.heading(c, text="Catatan")
                self.exp_tree.column(c, anchor="center", width=260)

        self.exp_tree.grid(row=0, column=0, sticky="nsew")


        self.exp_tree.grid(row=0, column=0, sticky="nsew")

        # Scrollbar vertikal
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.exp_tree.yview)
        self.exp_tree.configure(yscroll=vsb.set)
        vsb.grid(row=0, column=1, sticky="ns")

        # Zebra-striping
        self.exp_tree.tag_configure('oddrow', background="#f9f9f9")
        self.exp_tree.tag_configure('evenrow', background="#e6f2ff")

        self.exp_tree.bind("<<TreeviewSelect>>", self.on_select_expense)


    # ---- income view ----
    def _build_income_view(self):
        self.income_frame = ttk.Frame(self.main, padding=6)

        # ---- Form input ----
        form = ttk.Frame(self.income_frame)
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(6, weight=1)

        ttk.Label(form, text="Tanggal (YYYY-MM-DD)").grid(row=0, column=0, sticky="w")
        self.inc_date = ttk.Entry(form, width=14)
        self.inc_date.grid(row=1, column=0, padx=6, pady=6)

        ttk.Label(form, text="Kategori").grid(row=0, column=1, sticky="w")
        self.inc_cat = ttk.Entry(form, width=18)
        self.inc_cat.grid(row=1, column=1, padx=6, pady=6)

        ttk.Label(form, text="Uang Masuk").grid(row=0, column=2, sticky="w")
        self.inc_amt = ttk.Entry(form, width=12)
        self.inc_amt.grid(row=1, column=2, padx=6, pady=6)

        ttk.Label(form, text="Catatan").grid(row=0, column=3, sticky="w")
        self.inc_note = ttk.Entry(form, width=30)
        self.inc_note.grid(row=1, column=3, padx=6, pady=6)

        ttk.Button(form, text="Tambah", bootstyle="outline-success", command=self.add_income).grid(row=1, column=4, padx=8, pady=6)
        ttk.Button(form, text="Perbarui", command=self.update_income).grid(row=1, column=5, padx=8, pady=6)
        ttk.Button(form, text="Hapus", bootstyle="danger", command=self.delete_income).grid(row=1, column=6, padx=8, pady=6, sticky="e")

        # ---- Filter ----
        filter_frame = ttk.LabelFrame(self.income_frame, text="Filter Tanggal")
        filter_frame.grid(row=1, column=0, sticky="ew", pady=10)
        ttk.Label(filter_frame, text="Dari").grid(row=0, column=0)
        self.inc_f_from = ttk.Entry(filter_frame, width=14)
        self.inc_f_from.grid(row=1, column=0, padx=6, pady=6)
        ttk.Label(filter_frame, text="Sampai").grid(row=0, column=1)
        self.inc_f_to = ttk.Entry(filter_frame, width=14)
        self.inc_f_to.grid(row=1, column=1, padx=6, pady=6)
        ttk.Button(filter_frame, text="Terapkan", command=self.apply_income_filter).grid(row=1, column=2, padx=8, pady=6)
        ttk.Button(filter_frame, text="Reset", command=self.reset_income_filter).grid(row=1, column=3, padx=8, pady=6)

        # ---- Table ----
        table_frame = ttk.Frame(self.income_frame)
        table_frame.grid(row=2, column=0, sticky="nsew", padx=6, pady=6)
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        cols = ("id", "Tanggal", "Kategori", "Uang Masuk", "Catatan")
        self.inc_tree = ttk.Treeview(table_frame, columns=cols, show="headings", height=18)


        for c in cols:
                if c == "id":
                # SEMBUNYIKAN ID
                    self.inc_tree.heading("id", text="")
                    self.inc_tree.column("id", width=0, stretch=False)
                elif c == "Tanggal":
                    self.inc_tree.heading(c, text="Tanggal")
                    self.inc_tree.column(c, anchor="center", width=100)
                elif c == "Kategori":
                    self.inc_tree.heading(c, text="Kategori")
                    self.inc_tree.column(c, anchor="center", width=150)
                elif c == "Uang Masuk":
                    self.inc_tree.heading(c, text="Uang Masuk")
                    self.inc_tree.column(c, anchor="center", width=120)
                elif c == "Catatan":
                    self.inc_tree.heading(c, text="Catatan")
                    self.inc_tree.column(c, anchor="center", width=260)

        self.inc_tree.grid(row=0, column=0, sticky="nsew")

        # Scrollbar vertikal
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.inc_tree.yview)
        self.inc_tree.configure(yscroll=vsb.set)
        vsb.grid(row=0, column=1, sticky="ns")

        # Zebra-striping
        self.inc_tree.tag_configure('oddrow', background="#f9f9f9")
        self.inc_tree.tag_configure('evenrow', background="#e6f2ff")

        self.inc_tree.bind("<<TreeviewSelect>>", self.on_select_income)

    # ---- view switchers ----
    def clear_main(self):
        # hide all
        for w in (self.dashboard_frame, self.expense_frame, self.income_frame):
            w.grid_forget()

    def show_dashboard(self):
        self.view = 'dashboard'
        self.clear_main()
        self.dashboard_frame.grid(row=0, column=0, sticky="nsew")
        self.refresh_all_tables()
        self.update_stats()
        self.update_dashboard_chart()

    def show_expenses_view(self):
        self.view = 'expenses'
        self.clear_main()
        self.expense_frame.grid(row=0, column=0, sticky="nsew")
        self.load_expenses()
        self.update_stats()

    def show_income_view(self):
        self.view = 'income'
        self.clear_main()
        self.income_frame.grid(row=0, column=0, sticky="nsew")
        self.load_income()
        self.update_stats()

    # ---- CRUD expenses ----
    def add_expense(self):
        date = self.exp_date.get().strip()
        cat = self.exp_cat.get().strip()
        amt = self.exp_amt.get().strip()
        note = self.exp_note.get().strip()
        if not (date and cat and amt):
            messagebox.showwarning("Data kurang", "Tanggal, kategori, dan jumlah wajib diisi.")
            return
        if not self._valid_date(date):
            messagebox.showerror("Tanggal salah", "Gunakan format YYYY-MM-DD.")
            return
        try:
            amt_f = float(amt)
        except ValueError:
            messagebox.showerror("Jumlah salah", "Jumlah harus berupa angka.")
            return
        query_db("INSERT INTO expenses (date, category, amount, note) VALUES (?, ?, ?, ?)",
                 (date, cat, amt_f, note))
        self.reset_expense_form()
        self.load_expenses()
        self.update_stats()

    def load_expenses(self, rows=None):
        for r in self.exp_tree.get_children():
            self.exp_tree.delete(r)

        if rows is None:
            rows = query_db("SELECT id, date, category, amount, note FROM expenses ORDER BY date ASC",
                            fetch=True)

        for row in rows:
            rid, date, cat, amount, note = row
            amount_fmt = self.format_rp(amount)

            # PERBAIKAN DI SINI:
            self.exp_tree.insert("", tk.END, values=(rid, date, cat, amount_fmt, note))


    def on_select_expense(self, event):
        sel = self.exp_tree.selection()
        if not sel:
            return
        it = self.exp_tree.item(sel)
        v = it["values"]

        self.exp_date.delete(0, tk.END)
        self.exp_date.insert(0, v[1])

        self.exp_cat.delete(0, tk.END)
        self.exp_cat.insert(0, v[2])

        # NORMALISASI JUMLAH
        amt_plain = str(v[3]).replace("Rp", "").replace(" ", "").replace(".", "").replace(",", ".").strip()
        self.exp_amt.delete(0, tk.END)
        self.exp_amt.insert(0, amt_plain)

        self.exp_note.delete(0, tk.END)
        self.exp_note.insert(0, v[4] if v[4] else "")

    def update_expense(self):
        sel = self.exp_tree.selection()
        if not sel:
            messagebox.showinfo("Tidak ada pilihan", "Pilih baris untuk diperbarui.")
            return
        it = self.exp_tree.item(sel)
        item_id = it["values"][0]
        date = self.exp_date.get().strip()
        cat = self.exp_cat.get().strip()
        amt = self.exp_amt.get().strip()
        note = self.exp_note.get().strip()
        if not (date and cat and amt):
            messagebox.showwarning("Data kurang", "Semua field wajib diisi.")
            return
        if not self._valid_date(date):
            messagebox.showerror("Tanggal salah", "Gunakan format YYYY-MM-DD.")
            return
        try:
            amt_f = float(amt)
        except ValueError:
            messagebox.showerror("Jumlah salah", "Jumlah harus angka.")
            return
        query_db("UPDATE expenses SET date=?, category=?, amount=?, note=? WHERE id=?",
                 (date, cat, amt_f, note, item_id))
        self.reset_expense_form()
        self.load_expenses()
        self.update_stats()

    def delete_expense(self):
        sel = self.exp_tree.selection()
        if not sel:
            messagebox.showinfo("Tidak ada pilihan", "Pilih baris untuk dihapus.")
            return
        it = self.exp_tree.item(sel)
        item_id = it["values"][0]
        if messagebox.askyesno("Konfirmasi", "Yakin ingin menghapus data ini?"):
            query_db("DELETE FROM expenses WHERE id=?", (item_id,))
            self.reset_expense_form()
            self.load_expenses()
            self.update_stats()

    def apply_expense_filter(self):
        frm = self.exp_f_from.get().strip(); to = self.exp_f_to.get().strip()
        if not (frm and to):
            messagebox.showwarning("Lengkapi", "Isi kedua tanggal untuk filter.")
            return
        if not (self._valid_date(frm) and self._valid_date(to)):
            messagebox.showerror("Tanggal salah", "Gunakan format YYYY-MM-DD.")
            return
        rows = query_db("SELECT id, date, category, amount, note FROM expenses WHERE date BETWEEN ? AND ? ORDER BY date ASC",
                        (frm, to), fetch=True)
        self.load_expenses(rows)

    def reset_expense_filter(self):
        self.exp_f_from.delete(0, tk.END); self.exp_f_to.delete(0, tk.END)
        self.load_expenses()

    def reset_expense_form(self):
        self.exp_date.delete(0, tk.END)
        self.exp_cat.delete(0, tk.END)
        self.exp_amt.delete(0, tk.END)
        self.exp_note.delete(0, tk.END)

    # ---- CRUD income ----
    def add_income(self):
        date = self.inc_date.get().strip()
        cat = self.inc_cat.get().strip()
        amt = self.inc_amt.get().strip()
        note = self.inc_note.get().strip()
        if not (date and cat and amt):
            messagebox.showwarning("Data kurang", "Tanggal, kategori, dan jumlah wajib diisi.")
            return
        if not self._valid_date(date):
            messagebox.showerror("Tanggal salah", "Gunakan format YYYY-MM-DD.")
            return
        try:
            amt_f = float(amt)
        except ValueError:
            messagebox.showerror("Jumlah salah", "Jumlah harus berupa angka.")
            return
        query_db("INSERT INTO income (date, category, amount, note) VALUES (?, ?, ?, ?)",
                 (date, cat, amt_f, note))
        self.reset_income_form()
        self.load_income()
        self.update_stats()

    def load_income(self, rows=None):
        for r in self.inc_tree.get_children():
            self.inc_tree.delete(r)
        if rows is None:
            rows = query_db("SELECT id, date, category, amount, note FROM income ORDER BY date ASC", fetch=True)
        for row in rows:
            rid, date, cat, amount, note = row
            amount_fmt = self.format_rp(amount)
            self.inc_tree.insert("", tk.END, values=(rid, date, cat, amount_fmt, note))


    def on_select_income(self, event):
        sel = self.inc_tree.selection()
        if not sel:
            return
        it = self.inc_tree.item(sel)
        v = it["values"]

        self.inc_date.delete(0, tk.END)
        self.inc_date.insert(0, v[1])

        self.inc_cat.delete(0, tk.END)
        self.inc_cat.insert(0, v[2])

        # NORMALISASI JUMLAH
        amt_plain = str(v[3]).replace("Rp", "").replace(" ", "").replace(".", "").replace(",", ".").strip()
        self.inc_amt.delete(0, tk.END)
        self.inc_amt.insert(0, amt_plain)

        self.inc_note.delete(0, tk.END)
        self.inc_note.insert(0, v[4] if v[4] else "")

    def update_income(self):
        sel = self.inc_tree.selection()
        if not sel:
            messagebox.showinfo("Tidak ada pilihan", "Pilih baris untuk diperbarui.")
            return
        it = self.inc_tree.item(sel)
        item_id = it["values"][0]
        date = self.inc_date.get().strip()
        cat = self.inc_cat.get().strip()
        amt = self.inc_amt.get().strip()
        note = self.inc_note.get().strip()
        if not (date and cat and amt):
            messagebox.showwarning("Data kurang", "Semua field wajib diisi.")
            return
        if not self._valid_date(date):
            messagebox.showerror("Tanggal salah", "Gunakan format YYYY-MM-DD.")
            return
        try:
            amt_f = float(amt)
        except ValueError:
            messagebox.showerror("Jumlah salah", "Jumlah harus angka.")
            return
        query_db("UPDATE income SET date=?, category=?, amount=?, note=? WHERE id=?",
                 (date, cat, amt_f, note, item_id))
        self.reset_income_form()
        self.load_income()
        self.update_stats()

    def delete_income(self):
        sel = self.inc_tree.selection()
        if not sel:
            messagebox.showinfo("Tidak ada pilihan", "Pilih baris untuk dihapus.")
            return
        it = self.inc_tree.item(sel)
        item_id = it["values"][0]
        if messagebox.askyesno("Konfirmasi", "Yakin ingin menghapus data ini?"):
            query_db("DELETE FROM income WHERE id=?", (item_id,))
            self.reset_income_form()
            self.load_income()
            self.update_stats()

    def apply_income_filter(self):
        frm = self.inc_f_from.get().strip(); to = self.inc_f_to.get().strip()
        if not (frm and to):
            messagebox.showwarning("Lengkapi", "Isi kedua tanggal untuk filter.")
            return
        if not (self._valid_date(frm) and self._valid_date(to)):
            messagebox.showerror("Tanggal salah", "Gunakan format YYYY-MM-DD.")
            return
        rows = query_db("SELECT id, date, category, amount, note FROM income WHERE date BETWEEN ? AND ? ORDER BY date ASC",
                        (frm, to), fetch=True)
        self.load_income(rows)

    def reset_income_filter(self):
        self.inc_f_from.delete(0, tk.END); self.inc_f_to.delete(0, tk.END)
        self.load_income()

    def reset_income_form(self):
        self.inc_date.delete(0, tk.END)
        self.inc_cat.delete(0, tk.END)
        self.inc_amt.delete(0, tk.END)
        self.inc_note.delete(0, tk.END)

    # ---- helpers ----
    def refresh_all_tables(self):
        self.load_expenses()
        self.load_income()

    def update_stats(self):
        # totals
        inc_rows = query_db("SELECT SUM(amount) FROM income", fetch=True)
        exp_rows = query_db("SELECT SUM(amount) FROM expenses", fetch=True)
        total_inc = inc_rows[0][0] if inc_rows and inc_rows[0][0] is not None else 0.0
        total_exp = exp_rows[0][0] if exp_rows and exp_rows[0][0] is not None else 0.0
        balance = total_inc - total_exp

        # update sidebar & boxes
        self.lbl_total_income.config(text=f"Total Pemasukan: {self.format_rp(total_inc)}")
        self.lbl_total_expense.config(text=f"Total Pengeluaran: {self.format_rp(total_exp)}")
        self.lbl_balance.config(text=f"Saldo: {self.format_rp(balance)}")

        self.box_income_val.config(text=self.format_rp(total_inc))
        self.box_expense_val.config(text=self.format_rp(total_exp))
        self.box_balance_val.config(text=self.format_rp(balance))

    def update_dashboard_chart(self):
        # build monthly totals for last 6 months for both income & expense
        inc = query_db("SELECT date, amount FROM income", fetch=True) or []
        exp = query_db("SELECT date, amount FROM expenses", fetch=True) or []
        monthly_inc = defaultdict(float)
        monthly_exp = defaultdict(float)
        for r in inc:
            try:
                dt = datetime.strptime(r[0], "%Y-%m-%d")
                key = dt.strftime("%Y-%m")
                monthly_inc[key] += float(r[1])
            except Exception:
                continue
        for r in exp:
            try:
                dt = datetime.strptime(r[0], "%Y-%m-%d")
                key = dt.strftime("%Y-%m")
                monthly_exp[key] += float(r[1])
            except Exception:
                continue

        # union of keys sorted
        keys = sorted(set(list(monthly_inc.keys()) + list(monthly_exp.keys())))
        keys = keys[-6:]
        labels = []
        inc_vals = []
        exp_vals = []
        for k in keys:
            labels.append(datetime.strptime(k + "-01", "%Y-%m-%d").strftime("%b %Y"))
            inc_vals.append(monthly_inc.get(k, 0.0))
            exp_vals.append(monthly_exp.get(k, 0.0))

        self.ax.clear()
        if labels:
            x = range(len(labels))
            width = 0.35
            self.ax.bar([i - width/2 for i in x], inc_vals, width=width, label="Pemasukan")
            self.ax.bar([i + width/2 for i in x], exp_vals, width=width, label="Pengeluaran")
            self.ax.set_xticks(x)
            self.ax.set_xticklabels(labels, rotation=30, ha="right")
            self.ax.legend()
        else:
            self.ax.text(0.5, 0.5, "Belum ada data", ha="center", va="center")
        self.ax.set_title("Pemasukan vs Pengeluaran")
        self.fig.tight_layout()
        self.chart_canvas.draw()

    def _valid_date(self, s):
        try:
            datetime.strptime(s, "%Y-%m-%d")
            return True
        except Exception:
            return False

    def toggle_theme(self):
        try:
            current = self.style.theme.name
        except Exception:
            current = None
        light = "litera"
        dark = "cyborg"
        try:
            if current == dark:
                self.style.theme_use(light)
                self.theme_btn.config(text="Mode Gelap", bootstyle="secondary outline")
            else:
                self.style.theme_use(dark)
                self.theme_btn.config(text="Mode Terang", bootstyle="secondary outline")
        except Exception:
            try:
                new_theme = dark if current != dark else light
                self.style = Style(theme=new_theme)
                self.theme_btn.config(text="Mode Terang" if new_theme == dark else "Mode Gelap", bootstyle="secondary outline")
            except Exception:
                pass

    def focus_add_expense(self):
        self.show_expenses_view()
        self.reset_expense_form()
        try:
            self.exp_date.focus_set()
        except Exception:
            pass

    def focus_add_income(self):
        self.show_income_view()
        self.reset_income_form()
        try:
            self.inc_date.focus_set()
        except Exception:
            pass

    # export current view
    def export_current_view(self):
        # Pilih lokasi export XLSX
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")],
            initialfile=f"{self.view}_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )
        if not file_path:
            return

        # Tentukan Tabel aktif
        if self.view == "expenses":
            tree = self.exp_tree
            sheet_name = "Expenses"
        elif self.view == "income":
            tree = self.inc_tree
            sheet_name = "Income"
        else:
            messagebox.showinfo("Tidak tersedia", "Dashboard tidak dapat diekspor.")
            return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = sheet_name

            columns = tree["columns"]

            # ============== HEADER STYLE ==================
            header_fill = PatternFill(start_color="B7E1FA", end_color="B7E1FA", fill_type="solid")
            header_font = Font(bold=True)

            # Tulis header
            for col_num, col_name in enumerate(columns, start=1):
                cell = ws.cell(row=1, column=col_num, value=col_name)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center")

            # ============== WRITE DATA ==================
            for row_num, row_id in enumerate(tree.get_children(), start=2):
                values = tree.item(row_id)["values"]

                formatted_row = []
                for idx, v in enumerate(values):
                    # Kolom amount = kolom ke-4
                    if idx == 3:
                        try:
                            raw = str(v).replace("Rp", "").replace(".", "").replace(",", "").strip()
                            raw = float(raw)
                            # Format Indonesia: Rp 75.000.000,00
                            formatted = f"Rp {raw:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                            formatted_row.append(formatted)
                        except:
                            formatted_row.append(v)
                    else:
                        formatted_row.append(v)

                # Tulis ke Excel
                for col_num, val in enumerate(formatted_row, start=1):
                    cell = ws.cell(row=row_num, column=col_num, value=val)

                    # Rata kanan untuk kolom amount
                    if col_num == 4:
                        cell.alignment = Alignment(horizontal="right")

                    # Rata kanan untuk kolom amount
                    if col_num == 4:
                        cell.alignment = Alignment(horizontal="right")

            # ============== AUTO WIDTH ==================
            for col in ws.columns:
                max_length = 0
                column_letter = get_column_letter(col[0].column)

                for cell in col:
                    try:
                        length = len(str(cell.value))
                        if length > max_length:
                            max_length = length
                    except:
                        pass

                ws.column_dimensions[column_letter].width = max_length + 2

            # Simpan file
            wb.save(file_path)

            messagebox.showinfo("Berhasil", "Data berhasil diekspor ke Excel (XLSX)!")

        except Exception as e:
            messagebox.showerror("Error", f"Gagal mengekspor ke Excel:\n{e}")

# ---- run ----
if __name__ == "__main__":
    import sys, os

    init_db()
    style = Style("litera")
    root = style.master

    if getattr(sys, 'frozen', False):
        base_path = sys._MEIPASS
    else:
        base_path = os.path.dirname(__file__)

    icon_path = os.path.join(base_path, "daspro.ico")
    if os.path.exists(icon_path):
        root.iconbitmap(icon_path)
    
    app = MoneyManApp(root, style)
    root.mainloop()