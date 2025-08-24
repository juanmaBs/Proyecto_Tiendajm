# app.py
"""
Tienda Fácil — versión corregida (dashboard, reportes, gráficas, exportar, backup).
Incluye funciones refresh_* que solucionan NameError.
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import sqlite3
from datetime import datetime, timedelta, date
import csv
import os
import shutil

# Librerías opcionales
try:
    import ttkbootstrap as tb
    STYLE_OK = True
except Exception:
    STYLE_OK = False

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    OPENPYXL_OK = True
except Exception:
    OPENPYXL_OK = False

try:
    import matplotlib
    matplotlib.use("TkAgg")
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    MATPLOTLIB_OK = True
except Exception:
    MATPLOTLIB_OK = False

DB_FILE = "tienda.db"

# -------------------------
# Base de datos / migración
# -------------------------
def conectar_db():
    con = sqlite3.connect(DB_FILE)
    cur = con.cursor()

    cur.execute("""
    CREATE TABLE IF NOT EXISTS proveedores (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT NOT NULL,
        telefono TEXT,
        correo TEXT,
        direccion TEXT
    )""")

    cur.execute("""
    CREATE TABLE IF NOT EXISTS clientes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT NOT NULL,
        telefono TEXT,
        correo TEXT
    )""")

    cur.execute("""
    CREATE TABLE IF NOT EXISTS productos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT NOT NULL,
        precio REAL NOT NULL DEFAULT 0,
        stock INTEGER NOT NULL DEFAULT 0,
        proveedor_id INTEGER
    )""")

    cur.execute("""
    CREATE TABLE IF NOT EXISTS ventas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        fecha TEXT,
        total REAL DEFAULT 0,
        cliente_id INTEGER
    )""")

    cur.execute("""
    CREATE TABLE IF NOT EXISTS detalle_ventas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        venta_id INTEGER,
        producto_id INTEGER,
        cantidad INTEGER DEFAULT 0,
        subtotal REAL DEFAULT 0
    )""")

    # ensure columns exist
    def ensure_col(table, col, ddl):
        cur.execute(f"PRAGMA table_info({table})")
        cols = [r[1] for r in cur.fetchall()]
        if col not in cols:
            cur.execute(f"ALTER TABLE {table} ADD COLUMN {ddl}")

    ensure_col("productos", "proveedor_id", "proveedor_id INTEGER")
    ensure_col("ventas", "fecha", "fecha TEXT")
    ensure_col("ventas", "total", "total REAL DEFAULT 0")
    ensure_col("ventas", "cliente_id", "cliente_id INTEGER")
    ensure_col("detalle_ventas", "cantidad", "cantidad INTEGER DEFAULT 0")
    ensure_col("detalle_ventas", "subtotal", "subtotal REAL DEFAULT 0")

    con.commit()
    con.close()

# -------------------------
# DB helpers
# -------------------------
def fetchall(query, params=()):
    con = sqlite3.connect(DB_FILE)
    cur = con.cursor()
    cur.execute(query, params)
    rows = cur.fetchall()
    con.close()
    return rows

def execute(query, params=()):
    con = sqlite3.connect(DB_FILE)
    cur = con.cursor()
    cur.execute(query, params)
    con.commit()
    last = cur.lastrowid
    con.close()
    return last

# -------------------------
# Refresh helpers (CORREGIDAS)
# -------------------------
def refresh_proveedores_tree(tree):
    for i in tree.get_children():
        tree.delete(i)
    rows = fetchall("SELECT id, nombre, telefono, correo, direccion FROM proveedores ORDER BY id DESC")
    for r in rows:
        tree.insert("", tk.END, values=r)

def refresh_clientes_tree(tree):
    for i in tree.get_children():
        tree.delete(i)
    rows = fetchall("SELECT id, nombre, telefono, correo FROM clientes ORDER BY id DESC")
    for r in rows:
        tree.insert("", tk.END, values=r)

def refresh_productos_tree(tree):
    for i in tree.get_children():
        tree.delete(i)
    rows = fetchall("""
        SELECT p.id, p.nombre, p.precio, p.stock, COALESCE(pr.nombre, '')
        FROM productos p LEFT JOIN proveedores pr ON pr.id = p.proveedor_id
        ORDER BY p.id DESC
    """)
    for r in rows:
        tree.insert("", tk.END, values=r)

def refresh_ventas_tree(tree):
    for i in tree.get_children():
        tree.delete(i)
    rows = fetchall("""
        SELECT v.id, v.fecha, COALESCE(c.nombre,'Sin cliente') AS cliente, v.total
        FROM ventas v LEFT JOIN clientes c ON c.id = v.cliente_id
        ORDER BY v.id DESC
    """)
    for r in rows:
        tree.insert("", tk.END, values=r)

def load_product_list():
    return fetchall("SELECT id, nombre, stock, precio FROM productos ORDER BY nombre")

def populate_proveedores_combo(combo):
    rows = fetchall("SELECT id, nombre FROM proveedores ORDER BY nombre")
    combo['values'] = [f"{r[0]} - {r[1]}" for r in rows]

def populate_clientes_combo(combo):
    rows = fetchall("SELECT id, nombre FROM clientes ORDER BY nombre")
    combo['values'] = ["0 - Sin cliente"] + [f"{r[0]} - {r[1]}" for r in rows]
    combo.set("0 - Sin cliente")

# -------------------------
# Report / stats queries
# -------------------------
def ventas_por_rango(fecha_desde, fecha_hasta):
    rows = fetchall("""
        SELECT v.id, v.fecha, COALESCE(c.nombre,'Sin cliente') as cliente,
               p.nombre as producto, dv.cantidad, dv.subtotal, v.total
        FROM ventas v
        JOIN detalle_ventas dv ON dv.venta_id = v.id
        JOIN productos p ON p.id = dv.producto_id
        LEFT JOIN clientes c ON c.id = v.cliente_id
        WHERE date(v.fecha) BETWEEN date(?) AND date(?)
        ORDER BY v.fecha ASC, v.id, dv.id
    """, (fecha_desde, fecha_hasta))
    return rows

def producto_mas_vendido(fecha_desde=None, fecha_hasta=None, limit=10):
    if fecha_desde and fecha_hasta:
        rows = fetchall("""
            SELECT p.id, p.nombre, SUM(dv.cantidad) as qty, SUM(dv.subtotal) as ingreso
            FROM detalle_ventas dv
            JOIN productos p ON p.id = dv.producto_id
            JOIN ventas v ON v.id = dv.venta_id
            WHERE date(v.fecha) BETWEEN date(?) AND date(?)
            GROUP BY p.id, p.nombre
            ORDER BY qty DESC
            LIMIT ?
        """, (fecha_desde, fecha_hasta, limit))
    else:
        rows = fetchall("""
            SELECT p.id, p.nombre, SUM(dv.cantidad) as qty, SUM(dv.subtotal) as ingreso
            FROM detalle_ventas dv
            JOIN productos p ON p.id = dv.producto_id
            GROUP BY p.id, p.nombre
            ORDER BY qty DESC
            LIMIT ?
        """, (limit,))
    return rows

def clientes_frecuentes(fecha_desde=None, fecha_hasta=None, limit=10):
    if fecha_desde and fecha_hasta:
        rows = fetchall("""
            SELECT c.id, c.nombre, COUNT(v.id) as compras, SUM(v.total) as gasto
            FROM ventas v JOIN clientes c ON c.id = v.cliente_id
            WHERE date(v.fecha) BETWEEN date(?) AND date(?)
            GROUP BY c.id, c.nombre
            ORDER BY compras DESC
            LIMIT ?
        """, (fecha_desde, fecha_hasta, limit))
    else:
        rows = fetchall("""
            SELECT c.id, c.nombre, COUNT(v.id) as compras, SUM(v.total) as gasto
            FROM ventas v JOIN customers c ON c.id = v.cliente_id
            GROUP BY c.id, c.nombre
            ORDER BY compras DESC
            LIMIT ?
        """, (limit,)) if False else fetchall("""
            SELECT c.id, c.nombre, COUNT(v.id) as compras, SUM(v.total) as gasto
            FROM ventas v JOIN clientes c ON c.id = v.cliente_id
            GROUP BY c.id, c.nombre
            ORDER BY compras DESC
            LIMIT ?
        """, (limit,))
    return rows

def kpis_por_rango(fecha_desde, fecha_hasta):
    rows_total = fetchall("""
        SELECT SUM(v.total) FROM ventas v
        WHERE date(v.fecha) BETWEEN date(?) AND date(?)
    """, (fecha_desde, fecha_hasta))
    total = rows_total[0][0] or 0.0
    ventas_count = fetchall("""
        SELECT COUNT(DISTINCT v.id) FROM ventas v
        WHERE date(v.fecha) BETWEEN date(?) AND date(?)
    """, (fecha_desde, fecha_hasta))[0][0] or 0
    ticket_prom = total / ventas_count if ventas_count else 0.0
    clientes_count = fetchall("""
        SELECT COUNT(DISTINCT cliente_id) FROM ventas v
        WHERE date(v.fecha) BETWEEN date(?) AND date(?)
    """, (fecha_desde, fecha_hasta))[0][0] or 0
    return {"total": total, "ventas_count": ventas_count, "ticket_prom": ticket_prom, "clientes_count": clientes_count}

# -------------------------
# Export functions
# -------------------------
def exportar_rows_excel(rows, filename=None):
    if not filename:
        filename = f"Reporte_Ventas_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    if OPENPYXL_OK:
        wb = Workbook()
        ws = wb.active
        ws.title = "Ventas"
        headers = ["ID Venta", "Fecha", "Cliente", "Producto", "Cantidad", "Subtotal (línea)", "Total Venta"]
        thin = Side(style="thin", color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        for col_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        for r_idx, row in enumerate(rows, start=2):
            for c_idx, val in enumerate(row, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.border = border
                if c_idx in (6,7):
                    cell.number_format = '"$"#,##0.00'

        from openpyxl.utils import get_column_letter
        widths = [12, 20, 28, 28, 10, 16, 16]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

        wb.save(filename)
    else:
        # fallback CSV
        if not filename.lower().endswith(".csv"):
            filename = filename.replace(".xlsx", ".csv")
        with open(filename, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["ID Venta", "Fecha", "Cliente", "Producto", "Cantidad", "Subtotal (línea)", "Total Venta"])
            w.writerows(rows)
    return filename

# -------------------------
# UI principal
# -------------------------
def iniciar_app():
    conectar_db()
    if STYLE_OK:
        root = tb.Window(themename="flatly")
    else:
        root = tk.Tk()
    root.title("Tienda Fácil — Dashboard y Reportes")
    root.geometry("1100x700")

    nb = ttk.Notebook(root)
    nb.pack(fill="both", expand=True, padx=8, pady=8)

    # ---- DASHBOARD ----
    tab_dashboard = ttk.Frame(nb)
    nb.add(tab_dashboard, text="Dashboard")

    frame_kpis = ttk.Frame(tab_dashboard)
    frame_kpis.pack(fill="x", padx=8, pady=6)

    kpi_total_var = tk.StringVar(value="$0.00")
    kpi_count_var = tk.StringVar(value="0")
    kpi_ticket_var = tk.StringVar(value="$0.00")
    kpi_clients_var = tk.StringVar(value="0")

    def make_kpi(frame, title, var):
        f = ttk.Frame(frame, relief="ridge", padding=8)
        f.pack(side="left", padx=6, pady=6, expand=True, fill="x")
        ttk.Label(f, text=title, font=("Arial", 10, "bold")).pack(anchor="w")
        ttk.Label(f, textvariable=var, font=("Arial", 18)).pack(anchor="w")
        return f

    make_kpi(frame_kpis, "Ventas (rango)", kpi_total_var)
    make_kpi(frame_kpis, "Número ventas", kpi_count_var)
    make_kpi(frame_kpis, "Ticket promedio", kpi_ticket_var)
    make_kpi(frame_kpis, "Clientes distintos", kpi_clients_var)

    charts_frame = ttk.Frame(tab_dashboard)
    charts_frame.pack(fill="both", expand=True, padx=8, pady=6)
    left_charts = ttk.Frame(charts_frame); left_charts.pack(side="left", fill="both", expand=True)
    right_charts = ttk.Frame(charts_frame); right_charts.pack(side="left", fill="both", expand=True)

    fig_bar = None; canvas_bar = None; fig_pie = None; canvas_pie = None

    def actualizar_dashboard(fecha_desde, fecha_hasta):
        kpis = kpis_por_rango(fecha_desde, fecha_hasta)
        kpi_total_var.set(f"${kpis['total']:.2f}")
        kpi_count_var.set(str(kpis['ventas_count']))
        kpi_ticket_var.set(f"${kpis['ticket_prom']:.2f}")
        kpi_clients_var.set(str(kpis['clientes_count']))

        top = producto_mas_vendido(fecha_desde, fecha_hasta, limit=8)
        prods = [r[1] for r in top]
        qtys = [r[2] for r in top]
        ingresos = [r[3] for r in top]

        for widget in left_charts.winfo_children(): widget.destroy()
        for widget in right_charts.winfo_children(): widget.destroy()

        if MATPLOTLIB_OK:
            fig_bar = Figure(figsize=(6,4), dpi=80); ax = fig_bar.add_subplot(111)
            ax.bar(prods, qtys); ax.set_title("Productos más vendidos"); ax.set_ylabel("Cantidad"); ax.tick_params(axis='x', rotation=30)
            canvas_bar = FigureCanvasTkAgg(fig_bar, master=left_charts); canvas_bar.draw(); canvas_bar.get_tk_widget().pack(fill="both", expand=True)

            fig_pie = Figure(figsize=(4,4), dpi=80); ax2 = fig_pie.add_subplot(111)
            if ingresos and sum(ingresos) > 0:
                ax2.pie(ingresos, labels=prods, autopct='%1.1f%%', startangle=140)
            else:
                ax2.text(0.5,0.5,"Sin datos",ha='center')
            ax2.set_title("Participación por ingresos")
            canvas_pie = FigureCanvasTkAgg(fig_pie, master=right_charts); canvas_pie.draw(); canvas_pie.get_tk_widget().pack(fill="both", expand=True)
        else:
            ttk.Label(left_charts, text="matplotlib no está instalado: instala 'matplotlib' para ver gráficas").pack(padx=10, pady=10)
            ttk.Label(left_charts, text="Top productos (cantidad):", font=("Arial",10,"bold")).pack(anchor="w", padx=10, pady=4)
            for p,q in zip(prods, qtys):
                ttk.Label(left_charts, text=f"{p}: {q}").pack(anchor="w", padx=12)

    # filtros rango dashboard
    frame_filters = ttk.Frame(tab_dashboard); frame_filters.pack(fill="x", padx=8, pady=6)
    ttk.Label(frame_filters, text="Rango:").pack(side="left", padx=6)
    cb_range = ttk.Combobox(frame_filters, values=["Hoy","Esta semana","Este mes","Este año","Rango personalizado"], state="readonly", width=20); cb_range.set("Este mes"); cb_range.pack(side="left", padx=6)
    e_from = ttk.Entry(frame_filters, width=12); e_to = ttk.Entry(frame_filters, width=12); e_from.pack(side="left", padx=4); e_to.pack(side="left", padx=4)
    ttk.Label(frame_filters, text="(YYYY-MM-DD)").pack(side="left", padx=6)

    def compute_dates_from_choice(choice):
        hoy = date.today()
        if choice == "Hoy":
            return hoy.isoformat(), hoy.isoformat()
        if choice == "Esta semana":
            start = hoy - timedelta(days=hoy.weekday())
            return start.isoformat(), hoy.isoformat()
        if choice == "Este mes":
            start = date(hoy.year, hoy.month, 1)
            return start.isoformat(), hoy.isoformat()
        if choice == "Este año":
            start = date(hoy.year, 1, 1)
            return start.isoformat(), hoy.isoformat()
        return None, None

    def aplicar_filtro_dashboard():
        choice = cb_range.get()
        desde, hasta = compute_dates_from_choice(choice)
        if choice == "Rango personalizado":
            desde = e_from.get().strip(); hasta = e_to.get().strip()
            try:
                datetime.strptime(desde, "%Y-%m-%d"); datetime.strptime(hasta, "%Y-%m-%d")
            except Exception:
                messagebox.showwarning("Formato", "Usa formato YYYY-MM-DD para rango personalizado."); return
        if not desde or not hasta:
            messagebox.showwarning("Selecciona rango", "Selecciona un rango válido."); return
        actualizar_dashboard(desde, hasta)

    ttk.Button(frame_filters, text="Aplicar", command=aplicar_filtro_dashboard).pack(side="left", padx=6)
    aplicar_filtro_dashboard()

    # ----- TAB Productos -----
    tab_prod = ttk.Frame(nb); nb.add(tab_prod, text="Productos")
    left_prod = ttk.Frame(tab_prod); left_prod.pack(side="left", fill="y", padx=8, pady=8)
    ttk.Label(left_prod, text="Nombre:").grid(row=0, column=0, sticky="e")
    e_prod_nombre = ttk.Entry(left_prod, width=30); e_prod_nombre.grid(row=0, column=1, pady=4)
    ttk.Label(left_prod, text="Precio:").grid(row=1, column=0, sticky="e")
    e_prod_precio = ttk.Entry(left_prod, width=30); e_prod_precio.grid(row=1, column=1, pady=4)
    ttk.Label(left_prod, text="Stock:").grid(row=2, column=0, sticky="e")
    e_prod_stock = ttk.Entry(left_prod, width=30); e_prod_stock.grid(row=2, column=1, pady=4)
    ttk.Label(left_prod, text="Proveedor:").grid(row=3, column=0, sticky="e")
    cb_prod_prov = ttk.Combobox(left_prod, width=27, state="readonly"); cb_prod_prov.grid(row=3, column=1, pady=4)

    def limpiar_productos_form():
        e_prod_nombre.delete(0, tk.END); e_prod_precio.delete(0, tk.END); e_prod_stock.delete(0, tk.END); cb_prod_prov.set("")

    def guardar_producto():
        nombre = e_prod_nombre.get().strip()
        if not nombre:
            messagebox.showwarning("Atención","Nombre obligatorio"); return
        try:
            precio = float(e_prod_precio.get().strip()); stock = int(e_prod_stock.get().strip())
        except Exception:
            messagebox.showwarning("Atención", "Precio debe ser número y stock entero."); return
        prov_sel = cb_prod_prov.get().strip(); prov_id = None
        if prov_sel:
            prov_id = int(prov_sel.split(" - ")[0])
        execute("INSERT INTO productos (nombre, precio, stock, proveedor_id) VALUES (?, ?, ?, ?)", (nombre, precio, stock, prov_id))
        messagebox.showinfo("Éxito","Producto guardado"); limpiar_productos_form(); refresh_productos_tree(tree_prod); refresh_combos()

    ttk.Button(left_prod, text="Guardar Producto", command=guardar_producto).grid(row=4, column=0, columnspan=2, pady=6)
    ttk.Button(left_prod, text="Limpiar", command=limpiar_productos_form).grid(row=5, column=0, columnspan=2, pady=2)

    tree_prod = ttk.Treeview(tab_prod, columns=("ID","Nombre","Precio","Stock","Proveedor"), show="headings", height=20)
    for c,w in (("ID",60),("Nombre",300),("Precio",100),("Stock",80),("Proveedor",220)):
        tree_prod.heading(c, text=c); tree_prod.column(c, width=w)
    tree_prod.pack(side="left", fill="both", expand=True, padx=6, pady=6)

    # ----- TAB Proveedores -----
    tab_prov = ttk.Frame(nb); nb.add(tab_prov, text="Proveedores")
    left_prov = ttk.Frame(tab_prov); left_prov.pack(side="left", fill="y", padx=8, pady=8)
    ttk.Label(left_prov, text="Nombre:").grid(row=0, column=0, sticky="e")
    e_prov_nombre = ttk.Entry(left_prov, width=32); e_prov_nombre.grid(row=0, column=1, pady=4)
    ttk.Label(left_prov, text="Teléfono:").grid(row=1, column=0, sticky="e")
    e_prov_tel = ttk.Entry(left_prov, width=32); e_prov_tel.grid(row=1, column=1, pady=4)
    ttk.Label(left_prov, text="Correo:").grid(row=2, column=0, sticky="e")
    e_prov_correo = ttk.Entry(left_prov, width=32); e_prov_correo.grid(row=2, column=1, pady=4)
    ttk.Label(left_prov, text="Dirección:").grid(row=3, column=0, sticky="e")
    e_prov_dir = ttk.Entry(left_prov, width=32); e_prov_dir.grid(row=3, column=1, pady=4)

    def limpiar_proveedores_form():
        e_prov_nombre.delete(0, tk.END); e_prov_tel.delete(0, tk.END); e_prov_correo.delete(0, tk.END); e_prov_dir.delete(0, tk.END)

    def guardar_proveedor():
        nombre = e_prov_nombre.get().strip()
        if not nombre:
            messagebox.showwarning("Atención","Nombre obligatorio"); return
        tel = e_prov_tel.get().strip(); correo = e_prov_correo.get().strip(); dirc = e_prov_dir.get().strip()
        execute("INSERT INTO proveedores (nombre, telefono, correo, direccion) VALUES (?, ?, ?, ?)", (nombre, tel, correo, dirc))
        messagebox.showinfo("Éxito","Proveedor guardado"); limpiar_proveedores_form(); refresh_proveedores_tree(tree_prov); refresh_combos()

    ttk.Button(left_prov, text="Guardar Proveedor", command=guardar_proveedor).grid(row=4, column=0, columnspan=2, pady=6)
    ttk.Button(left_prov, text="Limpiar", command=limpiar_proveedores_form).grid(row=5, column=0, columnspan=2, pady=2)

    tree_prov = ttk.Treeview(tab_prov, columns=("ID","Nombre","Teléfono","Correo","Dirección"), show="headings", height=20)
    for c,w in (("ID",60),("Nombre",240),("Teléfono",120),("Correo",200),("Dirección",220)):
        tree_prov.heading(c, text=c); tree_prov.column(c, width=w)
    tree_prov.pack(side="left", fill="both", expand=True, padx=6, pady=6)

    # ----- TAB Clientes -----
    tab_cli = ttk.Frame(nb); nb.add(tab_cli, text="Clientes")
    left_cli = ttk.Frame(tab_cli); left_cli.pack(side="left", fill="y", padx=8, pady=8)
    ttk.Label(left_cli, text="Nombre:").grid(row=0, column=0, sticky="e")
    e_cli_nombre = ttk.Entry(left_cli, width=32); e_cli_nombre.grid(row=0, column=1, pady=4)
    ttk.Label(left_cli, text="Teléfono:").grid(row=1, column=0, sticky="e")
    e_cli_tel = ttk.Entry(left_cli, width=32); e_cli_tel.grid(row=1, column=1, pady=4)
    ttk.Label(left_cli, text="Correo:").grid(row=2, column=0, sticky="e")
    e_cli_correo = ttk.Entry(left_cli, width=32); e_cli_correo.grid(row=2, column=1, pady=4)

    def limpiar_clientes_form():
        e_cli_nombre.delete(0, tk.END); e_cli_tel.delete(0, tk.END); e_cli_correo.delete(0, tk.END)

    def guardar_cliente():
        nombre = e_cli_nombre.get().strip()
        if not nombre:
            messagebox.showwarning("Atención","Nombre obligatorio"); return
        tel = e_cli_tel.get().strip(); correo = e_cli_correo.get().strip()
        execute("INSERT INTO clientes (nombre, telefono, correo) VALUES (?, ?, ?)", (nombre, tel, correo))
        messagebox.showinfo("Éxito","Cliente guardado"); limpiar_clientes_form(); refresh_clientes_tree(tree_cli); refresh_combos()

    ttk.Button(left_cli, text="Guardar Cliente", command=guardar_cliente).grid(row=3, column=0, columnspan=2, pady=6)
    ttk.Button(left_cli, text="Limpiar", command=limpiar_clientes_form).grid(row=4, column=0, columnspan=2, pady=2)

    tree_cli = ttk.Treeview(tab_cli, columns=("ID","Nombre","Teléfono","Correo"), show="headings", height=20)
    for c,w in (("ID",60),("Nombre",260),("Teléfono",130),("Correo",220)):
        tree_cli.heading(c, text=c); tree_cli.column(c, width=w)
    tree_cli.pack(side="left", fill="both", expand=True, padx=6, pady=6)

    # ----- TAB Ventas -----
    tab_vts = ttk.Frame(nb); nb.add(tab_vts, text="Ventas")
    top_v = ttk.Frame(tab_vts); top_v.pack(fill="x", padx=8, pady=6)
    ttk.Label(top_v, text="Cliente:").grid(row=0, column=0, sticky="e")
    cb_v_cliente = ttk.Combobox(top_v, width=45, state="readonly"); cb_v_cliente.grid(row=0, column=1, padx=6, pady=4)
    populate_clientes_combo(cb_v_cliente)

    ttk.Label(top_v, text="Buscar producto:").grid(row=1, column=0, sticky="e")
    e_buscar_producto = ttk.Entry(top_v, width=45); e_buscar_producto.grid(row=1, column=1, padx=6, pady=4)
    lista_resultados = tk.Listbox(top_v, height=5); lista_resultados.grid(row=2, column=1, sticky="we", padx=6)

    def buscar_productos_event(event=None):
        term = e_buscar_producto.get().strip()
        lista_resultados.delete(0, tk.END)
        if not term:
            return
        rows = fetchall("SELECT id, nombre, stock, precio FROM productos WHERE nombre LIKE ? LIMIT 50", (f"%{term}%",))
        for r in rows:
            lista_resultados.insert(tk.END, f"{r[0]} - {r[1]} (stock {r[2]}, ${r[3]})")

    e_buscar_producto.bind("<KeyRelease>", buscar_productos_event)

    rows_container = ttk.Frame(tab_vts); rows_container.pack(fill="x", padx=8, pady=6)
    filas = []

    def load_product_list_values():
        return [f"{p[0]} - {p[1]} (stk {p[2]}, ${p[3]})" for p in load_product_list()]

    def add_row_with_product(prod_id=None):
        row_frame = ttk.Frame(rows_container); row_frame.pack(fill="x", pady=3)
        combo = ttk.Combobox(row_frame, width=60, state="readonly")
        combo["values"] = load_product_list_values()
        combo.grid(row=0, column=0, padx=4)
        if prod_id:
            for v in combo["values"]:
                if v.startswith(f"{prod_id} -"):
                    combo.set(v); break
        qty = ttk.Entry(row_frame, width=8); qty.grid(row=0, column=1, padx=4); qty.insert(0,"1")
        def remove_row():
            try:
                filas.remove(entry)
            except ValueError:
                pass
            row_frame.destroy()
        btn = ttk.Button(row_frame, text="X", width=3, command=remove_row); btn.grid(row=0, column=2, padx=4)
        entry = {"frame": row_frame, "combo": combo, "qty": qty}
        filas.append(entry)

    def add_selected_from_search(event=None):
        try:
            sel = lista_resultados.get(lista_resultados.curselection())
        except Exception:
            return
        if not sel: return
        prod_id = int(sel.split(" - ")[0])
        add_row_with_product(prod_id=prod_id)
        e_buscar_producto.delete(0, tk.END)
        lista_resultados.delete(0, tk.END)

    lista_resultados.bind("<<ListboxSelect>>", add_selected_from_search)

    btns_v = ttk.Frame(tab_vts); btns_v.pack(fill="x", padx=8, pady=6)
    ttk.Button(btns_v, text="➕ Agregar fila", command=lambda: add_row_with_product()).pack(side="left", padx=6)
    def clear_rows():
        for f in list(filas):
            try:
                f["frame"].destroy(); filas.remove(f)
            except Exception:
                pass
    ttk.Button(btns_v, text="Limpiar filas", command=clear_rows).pack(side="left", padx=6)

    tree_vtas = ttk.Treeview(tab_vts, columns=("ID","Fecha","Cliente","Total"), show="headings", height=10)
    for c,w in (("ID",80),("Fecha",180),("Cliente",360),("Total",120)):
        tree_vtas.heading(c, text=c); tree_vtas.column(c, width=w)
    tree_vtas.pack(fill="both", expand=True, padx=8, pady=6)

    def registrar_venta_action():
        cliente_sel = cb_v_cliente.get().strip()
        cliente_id = None
        try:
            cliente_id = int(cliente_sel.split(" - ")[0])
            if cliente_id == 0: cliente_id = None
        except:
            cliente_id = None

        items = []
        for f in filas:
            val = f["combo"].get().strip()
            if not val: continue
            try:
                prod_id = int(val.split(" - ")[0])
            except:
                continue
            try:
                cantidad = int(f["qty"].get().strip())
            except:
                messagebox.showwarning("Atención","Cantidad inválida (usa enteros)"); return
            items.append((prod_id, cantidad))
        if not items:
            messagebox.showwarning("Atención","Agrega al menos un producto"); return

        subtotales = []
        for prod_id, cantidad in items:
            row = fetchall("SELECT stock, precio, nombre FROM productos WHERE id=?", (prod_id,))
            if not row:
                messagebox.showerror("Error", f"Producto {prod_id} no encontrado"); return
            stock, precio, nombre = row[0]
            if cantidad > stock:
                messagebox.showerror("Stock insuficiente", f"{nombre}: stock {stock}, solicitado {cantidad}"); return
            subtotales.append((prod_id, cantidad, precio, precio*cantidad))

        fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        venta_id = execute("INSERT INTO ventas (fecha, total, cliente_id) VALUES (?, ?, ?)", (fecha, 0, cliente_id))
        total = 0.0
        for prod_id, cantidad, precio, sub in subtotales:
            execute("INSERT INTO detalle_ventas (venta_id, producto_id, cantidad, subtotal) VALUES (?, ?, ?, ?)", (venta_id, prod_id, cantidad, sub))
            execute("UPDATE productos SET stock = stock - ? WHERE id = ?", (cantidad, prod_id))
            total += sub
        execute("UPDATE ventas SET total=? WHERE id=?", (total, venta_id))
        messagebox.showinfo("Venta registrada", f"Venta #{venta_id} registrada. Total: ${total:.2f}")
        clear_rows(); refresh_productos_tree(tree_prod); refresh_ventas_tree(tree_vtas); refresh_combos()

    def ver_detalle_action():
        sel = tree_vtas.selection()
        if not sel:
            messagebox.showwarning("Atención","Selecciona una venta"); return
        venta_id = tree_vtas.item(sel[0], "values")[0]
        rows = fetchall("""
            SELECT p.nombre, dv.cantidad, p.precio, dv.subtotal
            FROM detalle_ventas dv JOIN productos p ON p.id = dv.producto_id
            WHERE dv.venta_id = ?
        """, (venta_id,))
        top = tk.Toplevel(root); top.title(f"Detalle venta #{venta_id}"); top.geometry("560x360")
        tv = ttk.Treeview(top, columns=("Producto","Cantidad","Precio","Subtotal"), show="headings", height=10)
        for c in ("Producto","Cantidad","Precio","Subtotal"): tv.heading(c, text=c)
        tv.pack(fill="both", expand=True, padx=8, pady=8)
        for r in rows: tv.insert("", tk.END, values=r)

    botones_final = ttk.Frame(tab_vts); botones_final.pack(fill="x", padx=8, pady=6)
    ttk.Button(botones_final, text="Registrar venta", command=registrar_venta_action).pack(side="left", padx=6)
    ttk.Button(botones_final, text="Ver detalle", command=ver_detalle_action).pack(side="left", padx=6)

    def exportar_reporte_abierto():
        rango = simpledialog.askstring("Rango", "Ingrese rango en formato YYYY-MM-DD,YYYY-MM-DD (vacío = todo):")
        if rango is None:
            return
        if rango.strip() == "":
            rows = fetchall("""
                SELECT v.id, v.fecha, COALESCE(c.nombre,'Sin cliente') as cliente, p.nombre, dv.cantidad, dv.subtotal, v.total
                FROM ventas v JOIN detalle_ventas dv ON dv.venta_id = v.id
                JOIN productos p ON p.id = dv.producto_id
                LEFT JOIN clientes c ON c.id = v.cliente_id
                ORDER BY v.id
            """)
        else:
            try:
                a,b = [x.strip() for x in rango.split(",")]
                rows = ventas_por_rango(a,b)
            except Exception:
                messagebox.showwarning("Formato", "Formato inválido. Use: YYYY-MM-DD,YYYY-MM-DD"); return
        fn = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel","*.xlsx"),("CSV","*.csv")])
        if not fn:
            return
        filename = exportar_rows_excel(rows, filename=fn)
        messagebox.showinfo("Exportado", f"Exportado: {filename}")

    ttk.Button(botones_final, text="Exportar ventas (rango abierto)", command=exportar_reporte_abierto).pack(side="left", padx=6)

    refresh_ventas_tree(tree_vtas)
    add_row_with_product()

    # ----- TAB Reportes -----
    tab_reports = ttk.Frame(nb); nb.add(tab_reports, text="Reportes")
    frame_r = ttk.Frame(tab_reports); frame_r.pack(fill="x", padx=8, pady=6)
    ttk.Label(frame_r, text="Rango:").grid(row=0, column=0, sticky="e")
    cb_rango = ttk.Combobox(frame_r, values=["Hoy","Esta semana","Este mes","Este año","Rango personalizado"], state="readonly", width=22); cb_rango.set("Este mes"); cb_rango.grid(row=0, column=1, padx=4)
    ttk.Label(frame_r, text="Desde:").grid(row=0, column=2, sticky="e")
    e_rdesde = ttk.Entry(frame_r, width=12); e_rdesde.grid(row=0, column=3, padx=4)
    ttk.Label(frame_r, text="Hasta:").grid(row=0, column=4, sticky="e")
    e_rhasta = ttk.Entry(frame_r, width=12); e_rhasta.grid(row=0, column=5, padx=4)

    def aplicar_rango_reports():
        choice = cb_rango.get(); hoy = date.today()
        if choice == "Hoy":
            desde = hasta = hoy.isoformat()
        elif choice == "Esta semana":
            start = hoy - timedelta(days=hoy.weekday()); desde, hasta = start.isoformat(), hoy.isoformat()
        elif choice == "Este mes":
            start = date(hoy.year, hoy.month, 1); desde, hasta = start.isoformat(), hoy.isoformat()
        elif choice == "Este año":
            start = date(hoy.year, 1, 1); desde, hasta = start.isoformat(), hoy.isoformat()
        else:
            desde = e_rdesde.get().strip(); hasta = e_rhasta.get().strip()
        try:
            datetime.strptime(desde, "%Y-%m-%d"); datetime.strptime(hasta, "%Y-%m-%d")
        except Exception:
            messagebox.showwarning("Formato", "Formato fecha: YYYY-MM-DD"); return
        rows = ventas_por_rango(desde, hasta)
        for i in tree_report.get_children(): tree_report.delete(i)
        for r in rows: tree_report.insert("", tk.END, values=r)
        k = kpis_por_rango(desde, hasta)
        lbl_rep_total.config(text=f"${k['total']:.2f}"); lbl_rep_count.config(text=str(k['ventas_count']))
        top_p = producto_mas_vendido(desde, hasta, limit=5)
        for i in tree_topprod.get_children(): tree_topprod.delete(i)
        for r in top_p: tree_topprod.insert("", tk.END, values=r)
        top_c = clientes_frecuentes(desde, hasta, limit=5)
        for i in tree_topcli.get_children(): tree_topcli.delete(i)
        for r in top_c: tree_topcli.insert("", tk.END, values=r)
        # small chart
        if MATPLOTLIB_OK:
            prods = [r[1] for r in top_p]; qtys = [r[2] for r in top_p]
            for w in frame_small_charts.winfo_children(): w.destroy()
            fig = Figure(figsize=(5,2.5), dpi=80); ax = fig.add_subplot(111)
            ax.bar(prods, qtys); ax.set_title("Top productos"); ax.tick_params(axis='x', rotation=30)
            canvas = FigureCanvasTkAgg(fig, master=frame_small_charts); canvas.draw(); canvas.get_tk_widget().pack(fill="both", expand=True)
        else:
            for w in frame_small_charts.winfo_children(): w.destroy()
            ttk.Label(frame_small_charts, text="Instala matplotlib para ver gráficos").pack()

    ttk.Button(frame_r, text="Aplicar filtro", command=aplicar_rango_reports).grid(row=0, column=6, padx=8)
    tree_report = ttk.Treeview(tab_reports, columns=("ID","Fecha","Cliente","Producto","Cantidad","Subtotal","Total"), show="headings", height=12)
    for c,w in (("ID",60),("Fecha",160),("Cliente",180),("Producto",180),("Cantidad",80),("Subtotal",100),("Total",100)):
        tree_report.heading(c, text=c); tree_report.column(c,width=w)
    tree_report.pack(fill="both", padx=8, pady=6)
    frame_rep_k = ttk.Frame(tab_reports); frame_rep_k.pack(fill="x", padx=8, pady=6)
    ttk.Label(frame_rep_k, text="Total ventas: ").pack(side="left"); lbl_rep_total = ttk.Label(frame_rep_k, text="$0.00"); lbl_rep_total.pack(side="left", padx=6)
    ttk.Label(frame_rep_k, text="Ventas (count): ").pack(side="left", padx=12); lbl_rep_count = ttk.Label(frame_rep_k, text="0"); lbl_rep_count.pack(side="left", padx=6)
    frame_tops = ttk.Frame(tab_reports); frame_tops.pack(fill="both", padx=8, pady=6)
    tree_topprod = ttk.Treeview(frame_tops, columns=("ID","Producto","Cant","Ingreso"), show="headings", height=5)
    for c in ("ID","Producto","Cant","Ingreso"): tree_topprod.heading(c, text=c); tree_topprod.column(c, width=120)
    tree_topprod.pack(side="left", fill="both", expand=True, padx=6)
    tree_topcli = ttk.Treeview(frame_tops, columns=("ID","Cliente","Compras","Gasto"), show="headings", height=5)
    for c in ("ID","Cliente","Compras","Gasto"): tree_topcli.heading(c, text=c); tree_topcli.column(c, width=120)
    tree_topcli.pack(side="left", fill="both", expand=True, padx=6)
    frame_small_charts = ttk.Frame(tab_reports); frame_small_charts.pack(fill="both", padx=8, pady=6)

    def exportar_reportes_desde_tab():
        rows = [tree_report.item(i)["values"] for i in tree_report.get_children()]
        if not rows: messagebox.showinfo("Exportar", "No hay datos cargados en la tabla (aplica un filtro primero)."); return
        fn = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel","*.xlsx"),("CSV","*.csv")])
        if not fn: return
        filename = exportar_rows_excel(rows, filename=fn)
        messagebox.showinfo("Exportado", f"Exportado: {filename}")

    ttk.Button(tab_reports, text="Exportar vista actual", command=exportar_reportes_desde_tab).pack(pady=6)

    # Footer utilities
    frame_footer = ttk.Frame(root); frame_footer.pack(fill="x", padx=8, pady=6)
    def backup_db():
        folder = filedialog.askdirectory(title="Seleccionar carpeta para backup")
        if not folder: return
        basename = f"tienda_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db"
        dest = os.path.join(folder, basename)
        try:
            shutil.copyfile(DB_FILE, dest); messagebox.showinfo("Backup", f"Backup creado: {dest}")
        except Exception as e:
            messagebox.showerror("Error backup", str(e))

    ttk.Button(frame_footer, text="Hacer backup de la BD", command=backup_db).pack(side="left", padx=6)
    ttk.Label(frame_footer, text="Tienda Fácil - Dashboard y Reportes").pack(side="right", padx=6)

    # refresh combos function (usa widgets ya creadas)
    def refresh_combos():
        provs = fetchall("SELECT id, nombre FROM proveedores ORDER BY nombre")
        cb_prod_prov['values'] = [f"{p[0]} - {p[1]}" for p in provs]
        clients = fetchall("SELECT id, nombre FROM clientes ORDER BY nombre")
        cb_v_cliente['values'] = ["0 - Sin cliente"] + [f"{c[0]} - {c[1]}" for c in clients]
        cb_v_cliente.set("0 - Sin cliente")

    # inicializar árboles y combos
    refresh_productos_tree(tree_prod); refresh_proveedores_tree(tree_prov); refresh_clientes_tree(tree_cli); refresh_ventas_tree(tree_vtas)
    refresh_combos()

    root.mainloop()

if __name__ == "__main__":
    iniciar_app()
