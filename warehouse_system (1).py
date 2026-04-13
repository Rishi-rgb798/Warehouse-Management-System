"""
Warehouse Management System — Black Gold White Edition
=======================================================
Theme: Pure black (#0A0A0A), warm gold (#C9A84C), crisp white (#FFFFFF)
       Sharp geometric lines, high contrast, editorial luxury aesthetic.
       Higher resolution: 1400x860 window, larger fonts, crisper widgets.
"""

import sqlite3, hashlib, os, json
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
from cryptography.fernet import Fernet
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import math


# ── DPI / scaling awareness ───────────────────────────────────────
import ctypes, platform
if platform.system() == "Windows":
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try: ctypes.windll.user32.SetProcessDPIAware()
        except: pass

DB_NAME    = "warehouse.db"
EXCEL_FILE = "warehouse_data.xlsx"
KEY_FILE   = "warehouse_key.key"

# ── Encryption ────────────────────────────────────────────────────
def _load_key():
    if os.path.exists(KEY_FILE): return open(KEY_FILE,"rb").read()
    key = Fernet.generate_key(); open(KEY_FILE,"wb").write(key); return key
_fernet = Fernet(_load_key())
def encrypt(t): return _fernet.encrypt(t.encode()).decode() if t else ""
def decrypt(t):
    try: return _fernet.decrypt(t.encode()).decode() if t else ""
    except: return t

# ── Password ──────────────────────────────────────────────────────
def hash_password(pw, salt=None):
    salt = salt or os.urandom(16)
    dk   = hashlib.scrypt(pw.encode(), salt=salt, n=16384, r=8, p=1)
    return salt.hex()+":"+dk.hex()
def verify_password(pw, stored):
    try:
        sh,dh = stored.split(":")
        dk = hashlib.scrypt(pw.encode(), salt=bytes.fromhex(sh), n=16384, r=8, p=1)
        return dk.hex()==dh
    except: return False

# ── DB ────────────────────────────────────────────────────────────
def get_conn():
    c = sqlite3.connect(DB_NAME)
    c.execute("PRAGMA foreign_keys = ON")
    c.row_factory = sqlite3.Row
    return c

def init_db():
    conn = get_conn()
    conn.executescript("""
    CREATE TABLE IF NOT EXISTS Roles(
        role_id INTEGER PRIMARY KEY, role_name TEXT NOT NULL UNIQUE,
        can_insert INTEGER NOT NULL DEFAULT 0 CHECK(can_insert IN(0,1)),
        can_update INTEGER NOT NULL DEFAULT 0 CHECK(can_update IN(0,1)),
        can_delete INTEGER NOT NULL DEFAULT 0 CHECK(can_delete IN(0,1)),
        can_view   INTEGER NOT NULL DEFAULT 1 CHECK(can_view   IN(0,1)),
        can_view_audit INTEGER NOT NULL DEFAULT 0 CHECK(can_view_audit IN(0,1)),
        can_manage INTEGER NOT NULL DEFAULT 0 CHECK(can_manage IN(0,1)));
    CREATE TABLE IF NOT EXISTS Users(
        user_id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT NOT NULL UNIQUE, password_hash TEXT NOT NULL,
        role_id INTEGER NOT NULL REFERENCES Roles(role_id) ON UPDATE CASCADE ON DELETE RESTRICT,
        created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
        is_active INTEGER NOT NULL DEFAULT 1 CHECK(is_active IN(0,1)));
    CREATE TABLE IF NOT EXISTS Suppliers(
        supplier_id INTEGER PRIMARY KEY AUTOINCREMENT,
        supplier_name TEXT NOT NULL, contact_person TEXT,
        email TEXT, ph_no TEXT, address TEXT,
        supplier_rating REAL CHECK(supplier_rating IS NULL OR supplier_rating BETWEEN 0 AND 5),
        status TEXT NOT NULL DEFAULT 'Active' CHECK(status IN('Active','Inactive','Suspended')));
    CREATE TABLE IF NOT EXISTS Products(
        product_id INTEGER PRIMARY KEY AUTOINCREMENT,
        supplier_id INTEGER NOT NULL REFERENCES Suppliers(supplier_id) ON UPDATE CASCADE ON DELETE RESTRICT,
        product_name TEXT NOT NULL, category TEXT, brand TEXT,
        unit_price REAL NOT NULL CHECK(unit_price>=0),
        reorder_level INTEGER NOT NULL DEFAULT 10 CHECK(reorder_level>=0),
        expiry_date DATE, product_status TEXT NOT NULL DEFAULT 'Active'
        CHECK(product_status IN('Active','Discontinued')));
    CREATE TABLE IF NOT EXISTS Inventory(
        inventory_id INTEGER PRIMARY KEY AUTOINCREMENT,
        product_id INTEGER NOT NULL UNIQUE REFERENCES Products(product_id) ON UPDATE CASCADE ON DELETE CASCADE,
        qty_available INTEGER NOT NULL DEFAULT 0 CHECK(qty_available>=0),
        stock_status TEXT GENERATED ALWAYS AS(
            CASE WHEN qty_available=0 THEN 'Out-of-Stock'
                 WHEN qty_available<10 THEN 'Critical'
                 WHEN qty_available<50 THEN 'Low-Stock'
                 ELSE 'In-Stock' END) VIRTUAL,
        last_updated DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP);
    CREATE TABLE IF NOT EXISTS Access_Log(
        log_id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER NOT NULL REFERENCES Users(user_id) ON UPDATE CASCADE ON DELETE CASCADE,
        action TEXT NOT NULL, ip_address TEXT,
        access_time DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP);
    CREATE TABLE IF NOT EXISTS Audit_Log(
        audit_id INTEGER PRIMARY KEY AUTOINCREMENT,
        table_name TEXT NOT NULL,
        operation TEXT NOT NULL CHECK(operation IN('INSERT','UPDATE','DELETE')),
        old_value TEXT, new_value TEXT,
        user_id INTEGER NOT NULL REFERENCES Users(user_id) ON UPDATE CASCADE ON DELETE RESTRICT,
        modified_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP);
    """)
    conn.executemany(
        "INSERT OR IGNORE INTO Roles(role_id,role_name,can_insert,can_update,can_delete,can_view,can_view_audit,can_manage) VALUES(?,?,?,?,?,?,?,?)",
        [(1,"Director",1,1,1,1,1,1),(2,"Manager",1,1,0,1,1,0),(3,"Employee",0,1,0,1,0,0)])
    conn.commit(); conn.close()

# ── Excel sync ────────────────────────────────────────────────────
SHEET_ORDER = ["Roles","Users","Suppliers","Products","Inventory","Access_Log","Audit_Log"]
_thin   = Side(style="thin", color="C9A84C")
_border = Border(left=_thin,right=_thin,top=_thin,bottom=_thin)

def _hdr(cell):
    cell.font=Font(name="Arial",bold=True,color="C9A84C",size=10)
    cell.fill=PatternFill("solid",start_color="0A0A0A")
    cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    cell.border=_border

def _dat(cell,bg="111111",fg="FFFFFF",align="left"):
    cell.font=Font(name="Arial",size=9,color=fg)
    cell.fill=PatternFill("solid",start_color=bg)
    cell.alignment=Alignment(horizontal=align,vertical="center")
    cell.border=_border

_SC={"Out-of-Stock":("2A0000","FF4444"),"Critical":("2A1400","FF8844"),
     "Low-Stock":("2A2200","CCAA00"),"In-Stock":("002A0A","44CC77"),
     "Active":("002A0A","44CC77"),"Inactive":("2A0000","FF4444"),
     "Suspended":("2A1400","FF8844"),"Discontinued":("2A0000","FF4444"),
     "INSERT":("002A0A","44CC77"),"UPDATE":("2A2200","CCAA00"),"DELETE":("2A0000","FF4444")}

def sync_table_to_excel(conn, tbl):
    if not os.path.exists(EXCEL_FILE): _rebuild_excel(conn); return
    if tbl=="Suppliers":
        rows=conn.execute("SELECT * FROM Suppliers ORDER BY supplier_id").fetchall()
        cols=["supplier_id","supplier_name","contact_person","email","ph_no","address","supplier_rating","status"]
        data=[]
        for r in rows:
            r=dict(r); r["email"]=decrypt(r["email"]) if r.get("email") else ""; r["ph_no"]=decrypt(r["ph_no"]) if r.get("ph_no") else ""
            data.append([r.get(c,"") for c in cols])
    elif tbl=="Inventory":
        rows=conn.execute("SELECT inventory_id,product_id,qty_available,stock_status,last_updated FROM Inventory ORDER BY inventory_id").fetchall()
        cols=["inventory_id","product_id","qty_available","stock_status","last_updated"]
        data=[[r[c] for c in cols] for r in rows]
    elif tbl=="Users":
        rows=conn.execute("SELECT * FROM Users ORDER BY user_id").fetchall()
        cols=["user_id","username","password_hash","role_id","created_at","is_active"]
        data=[[dict(r).get(c,"") for c in cols] for r in rows]
    else:
        df=pd.read_sql_query(f"SELECT * FROM {tbl}",conn)
        cols=list(df.columns); data=df.values.tolist()
    try: wb=load_workbook(EXCEL_FILE)
    except: _rebuild_excel(conn); return
    if tbl in wb.sheetnames: del wb[tbl]
    pos=SHEET_ORDER.index(tbl) if tbl in SHEET_ORDER else len(wb.sheetnames)
    ws=wb.create_sheet(tbl,pos); ws.freeze_panes="A2"; ws.row_dimensions[1].height=28
    ws.sheet_properties.tabColor="C9A84C"
    for c,h in enumerate(cols,1): _hdr(ws.cell(1,c,h))
    cc={"role_id","supplier_id","product_id","inventory_id","user_id","log_id","audit_id",
        "qty_available","unit_price","reorder_level","supplier_rating","is_active",
        "can_insert","can_update","can_delete","can_view","can_view_audit","can_manage","operation","stock_status","status"}
    for ri,row in enumerate(data,2):
        bg="0A0A0A" if ri%2==0 else "141414"
        for ci,col in enumerate(cols,1):
            v=row[ci-1]
            if v is None or (isinstance(v,float) and str(v)=="nan"): v=""
            cell=ws.cell(ri,ci,v)
            _dat(cell,bg=bg,align="center" if col in cc else "left")
            sc=None
            if col in("stock_status","status","product_status","operation"): sc=_SC.get(str(v))
            elif col=="is_active": sc=_SC.get("Active" if v==1 else "Inactive")
            if sc: cell.fill=PatternFill("solid",start_color=sc[0]); cell.font=Font(name="Arial",size=9,color=sc[1],bold=True)
    for col_cells in ws.columns:
        ml=max((len(str(c.value or "")) for c in col_cells),default=8)
        ws.column_dimensions[col_cells[0].column_letter].width=min(ml+4,50)
    wb.save(EXCEL_FILE)

def _rebuild_excel(conn):
    from openpyxl import Workbook as WB
    wb=WB(); wb.remove(wb.active)
    for t in SHEET_ORDER: wb.create_sheet(t)
    wb.save(EXCEL_FILE)
    for t in SHEET_ORDER: sync_table_to_excel(conn,t)

def sync_all_to_excel(conn):
    for t in SHEET_ORDER: sync_table_to_excel(conn,t)

def load_excel_to_db():
    if not os.path.exists(EXCEL_FILE): return
    conn=get_conn()
    if conn.execute("SELECT COUNT(*) FROM Users").fetchone()[0]>0: conn.close(); return
    xls=pd.ExcelFile(EXCEL_FILE)
    if "Roles" in xls.sheet_names:
        df=pd.read_excel(xls,"Roles").fillna(0)
        for _,r in df.iterrows():
            conn.execute("INSERT OR REPLACE INTO Roles(role_id,role_name,can_insert,can_update,can_delete,can_view,can_view_audit,can_manage) VALUES(?,?,?,?,?,?,?,?)",
                (int(r.get("role_id",0)),str(r.get("role_name","")),int(r.get("can_insert",0)),int(r.get("can_update",0)),int(r.get("can_delete",0)),int(r.get("can_view",1)),int(r.get("can_view_audit",0)),int(r.get("can_manage",0))))
    if "Users" in xls.sheet_names:
        df=pd.read_excel(xls,"Users").fillna("")
        for _,r in df.iterrows():
            rh=str(r.get("password_hash",""))
            if ":"not in rh or len(rh)<60: rh=hash_password("Admin@1234")
            conn.execute("INSERT OR IGNORE INTO Users(user_id,username,password_hash,role_id,created_at,is_active) VALUES(?,?,?,?,?,?)",
                (int(r.get("user_id",0)),str(r.get("username","")),rh,int(r.get("role_id",3)),str(r.get("created_at","")) or str(datetime.now()),int(r.get("is_active",1))))
    conn.execute("DELETE FROM Users WHERE username='director'")
    conn.execute("INSERT INTO Users(username,password_hash,role_id) VALUES('director',?,1)",(hash_password("Admin@1234"),))
    if "Suppliers" in xls.sheet_names:
        df=pd.read_excel(xls,"Suppliers").fillna("")
        for _,r in df.iterrows():
            em=str(r.get("email","")); ph=str(r.get("ph_no",""))
            if em and not em.startswith("gAA"): em=encrypt(em)
            if ph and not ph.startswith("gAA"): ph=encrypt(ph)
            rt=r.get("supplier_rating",""); rt=float(rt) if str(rt).strip() not in("","nan") else None
            conn.execute("INSERT OR IGNORE INTO Suppliers(supplier_id,supplier_name,contact_person,email,ph_no,address,supplier_rating,status) VALUES(?,?,?,?,?,?,?,?)",
                (int(r.get("supplier_id",0)),str(r.get("supplier_name","")),str(r.get("contact_person","")) or None,em or None,ph or None,str(r.get("address","")) or None,rt,str(r.get("status","Active"))))
    if "Products" in xls.sheet_names:
        df=pd.read_excel(xls,"Products").fillna("")
        for _,r in df.iterrows():
            ex=str(r.get("expiry_date","")).strip(); ex=ex if ex and ex!="nan" else None
            conn.execute("INSERT OR IGNORE INTO Products(product_id,supplier_id,product_name,category,brand,unit_price,reorder_level,expiry_date,product_status) VALUES(?,?,?,?,?,?,?,?,?)",
                (int(r.get("product_id",0)),int(r.get("supplier_id",0)),str(r.get("product_name","")),str(r.get("category","")) or None,str(r.get("brand","")) or None,float(r.get("unit_price",0)),int(r.get("reorder_level",10)),ex,str(r.get("product_status","Active"))))
    if "Inventory" in xls.sheet_names:
        df=pd.read_excel(xls,"Inventory").fillna(0)
        for _,r in df.iterrows():
            pid=int(r.get("product_id",0)); qty=int(r.get("qty_available",0))
            if conn.execute("SELECT 1 FROM Products WHERE product_id=?",(pid,)).fetchone():
                conn.execute("INSERT OR IGNORE INTO Inventory(inventory_id,product_id,qty_available,last_updated) VALUES(?,?,?,?)",
                    (int(r.get("inventory_id",0)),pid,qty,str(r.get("last_updated","")) or str(datetime.now())))
    conn.commit()
    for p in conn.execute("SELECT product_id FROM Products").fetchall():
        if not conn.execute("SELECT 1 FROM Inventory WHERE product_id=?",(p[0],)).fetchone():
            conn.execute("INSERT INTO Inventory(product_id,qty_available) VALUES(?,0)",(p[0],))
    conn.commit(); conn.close()

def log_access(conn,uid,action):
    conn.execute("INSERT INTO Access_Log(user_id,action) VALUES(?,?)",(uid,action))
    conn.commit(); sync_table_to_excel(conn,"Access_Log")

def _fmt_audit(data):
    """Show only the meaningful changed values — no keys, no IDs."""
    if data is None: return "—"
    if isinstance(data, dict):
        skip = {"password_hash","inventory_id","product_id","supplier_id",
                "user_id","role_id","audit_id","log_id"}
        parts = [str(v) for k,v in data.items()
                 if k not in skip and v is not None and str(v).strip() != ""]
        return "  |  ".join(parts) if parts else "—"
    import re
    raw = str(data).strip()
    if raw.startswith("{"):
        vals = re.findall(r'[:"]\s*([^,}"\[\]]+?)\s*(?:[,}])', raw)
        vals = [v.strip() for v in vals if v.strip() not in ("null","")]
        return "  |  ".join(vals) if vals else raw
    return raw if raw else "—"

def log_audit(conn,table,op,old,new,uid):
    conn.execute("INSERT INTO Audit_Log(table_name,operation,old_value,new_value,user_id) VALUES(?,?,?,?,?)",
        (table,op,_fmt_audit(old),_fmt_audit(new),uid))
    conn.commit(); sync_table_to_excel(conn,"Audit_Log")

def perm(u,a):
    m={"insert":"can_insert","update":"can_update","delete":"can_delete",
       "view":"can_view","audit":"can_view_audit","manage":"can_manage"}
    return bool(u.get(m.get(a,""),0))

# ═══════════════════════════════════════════════════════════════════
#  DESIGN TOKENS  —  Black · Gold · White
# ═══════════════════════════════════════════════════════════════════
BK  = "#0A0A0A"   # pure black
BK2 = "#111111"   # sidebar black
BK3 = "#1A1A1A"   # card black
BK4 = "#222222"   # alt row / hover
GD  = "#C9A84C"   # warm gold
GD2 = "#E8C96A"   # light gold (hover)
GD3 = "#7A6020"   # dark gold (dim)
WH  = "#FFFFFF"   # pure white
WH2 = "#CCCCCC"   # off-white / muted
WH3 = "#888888"   # grey text
GN  = "#3DBE6E"   # green status
RD  = "#E84040"   # red status
OR  = "#E88020"   # orange status
BL  = "#4A90D9"   # blue accent
EN  = "#0A0A0A"   # entry bg

# Fonts — larger for higher resolution feel
F_DISP  = ("Georgia",      24, "bold")   # display / page title
F_HEAD  = ("Georgia",      14, "bold")   # card title
F_SUBH  = ("Segoe UI",     11, "bold")   # subheading
F_BODY  = ("Segoe UI",     10)           # body
F_SMALL = ("Segoe UI",      9)           # small
F_MONO  = ("Courier New",   9)           # mono
F_LABEL = ("Segoe UI",      8, "bold")   # uppercase field label

# ── Chart helpers using matplotlib embedded in tkinter ───────────
import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

_CHART_BG = "#1A1A1A"
_CHART_FG = "#FFFFFF"
_CHART_GD = "#C9A84C"

def _base_fig(w_in, h_in):
    fig = plt.Figure(figsize=(w_in, h_in), dpi=68)
    fig.patch.set_facecolor(_CHART_BG)
    return fig

def _embed(fig, parent):
    fc = FigureCanvasTkAgg(fig, master=parent)
    fc.draw()
    fc.get_tk_widget().pack(fill="both", expand=True)
    return fc

def _style_ax(ax):
    ax.set_facecolor(_CHART_BG)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    for sp in ["left","bottom"]: ax.spines[sp].set_edgecolor("#333333")
    ax.tick_params(colors="#888888", labelsize=7)

def DonutChart(parent, segments, title="", size=150):
    w = size / 72
    fig = _base_fig(w, w)
    ax  = fig.add_subplot(111)
    ax.set_facecolor(_CHART_BG)
    vals   = [s[0] for s in segments]
    colors = [s[1] for s in segments]
    ax.pie(vals, colors=colors, startangle=90,
           wedgeprops={"width": 0.42, "edgecolor": _CHART_BG, "linewidth": 1.5})
    total = sum(vals)
    ax.text(0, 0.07, str(total), ha="center", va="center",
            fontsize=12, fontweight="bold", color=_CHART_GD)
    ax.text(0, -0.2, title, ha="center", va="center", fontsize=7, color="#888888")
    fig.tight_layout(pad=0.05)
    fig.subplots_adjust(left=0.02,right=0.98,top=0.98,bottom=0.02)
    _embed(fig, parent)

def BarChart(parent, data, w=320, h=210):
    fig = _base_fig(w/72, h/72)
    ax  = fig.add_subplot(111)
    _style_ax(ax)
    labels = [d[0] for d in data]
    vals   = [d[1] for d in data]
    colors = [d[2] for d in data]
    n = len(labels)
    bars = ax.bar(range(n), vals, color=colors, edgecolor=_CHART_BG,
                  linewidth=0.5, width=0.55)
    ax.set_xticks(range(n))
    ax.set_xticklabels(labels, color=_CHART_FG, fontsize=8,
                       rotation=25, ha="right")
    ax.tick_params(axis="y", colors="#666666", labelsize=8)
    mv = max(vals) if vals else 1
    for bar, val in zip(bars, vals):
        ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+mv*0.015,
                str(val), ha="center", va="bottom", fontsize=8,
                color=_CHART_FG, fontweight="bold")
    ax.set_ylim(0, mv * 1.20)
    fig.subplots_adjust(bottom=0.26, left=0.07, right=0.97, top=0.97)
    _embed(fig, parent)

def HBarChart(parent, data, w=380, h=230):
    n = len(data)
    # Compute left margin from actual longest label length
    max_chars = max((len(d[0]) for d in data), default=6)
    left_m = min(0.10 + max_chars * 0.012, 0.52)
    fig = _base_fig(w/72, h/72)
    ax  = fig.add_subplot(111)
    _style_ax(ax)
    labels = [d[0] for d in data]
    vals   = [d[1] for d in data]
    colors = [d[2] for d in data]
    y_pos  = list(range(n))
    bars   = ax.barh(y_pos, vals, color=colors,
                     edgecolor=_CHART_BG, linewidth=0.5, height=0.55)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, color=_CHART_FG, fontsize=8.5)
    ax.tick_params(axis="x", colors="#666666", labelsize=8)
    mx = max(vals) if vals else 1
    for bar, val in zip(bars, vals):
        ax.text(val + mx*0.012, bar.get_y()+bar.get_height()/2,
                f"{val:,}", va="center", fontsize=8, color=_CHART_FG)
    ax.set_xlim(0, mx * 1.18)
    ax.invert_yaxis()
    fig.subplots_adjust(left=left_m, right=0.90, top=0.98, bottom=0.05)
    _embed(fig, parent)

def UrgencyChart(parent, data, w=380, h=230):
    n = len(data)
    max_chars = max((len(d[0]) for d in data), default=6)
    left_m = min(0.10 + max_chars * 0.012, 0.52)
    fig = _base_fig(w/72, h/72)
    ax  = fig.add_subplot(111)
    _style_ax(ax)
    labels   = [d[0] for d in data]
    qtys     = [d[1] for d in data]
    reorders = [d[2] for d in data]
    y_pos = list(range(n))
    ax.barh(y_pos, reorders, color="#303030", label="Reorder Level", height=0.5)
    bar_colors = []
    for q, r in zip(qtys, reorders):
        ratio = q/r if r > 0 else 1
        bar_colors.append("#3DBE6E" if ratio>=1 else
                          ("#C9A84C" if ratio>=0.5 else
                           ("#E88020" if ratio>=0.2 else "#E84040")))
    ax.barh(y_pos, qtys, color=bar_colors, label="Current Qty", height=0.5)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, color=_CHART_FG, fontsize=8.5)
    ax.tick_params(axis="x", colors="#666666", labelsize=8)
    ax.invert_yaxis()
    ax.legend(fontsize=8, facecolor="#252525", labelcolor=_CHART_FG,
              loc="lower right", framealpha=0.8, edgecolor="#444")
    mx = max(reorders) if reorders else 1
    ax.set_xlim(0, mx * 1.22)
    fig.subplots_adjust(left=left_m, right=0.94, top=0.98, bottom=0.05)
    _embed(fig, parent)

# ── Rounded card wrapper ──────────────────────────────────────────
def RoundedCard(parent, w=None, h=None, r=14, bg="#1A1A1A", pad=12):
    """
    Rounded card. The canvas resizes to fit its inner frame contents.
    inner frame shrink-wraps; canvas tracks it via <Configure>.
    """
    cv = tk.Canvas(parent, bg=BK, highlightthickness=0)

    def _draw_bg(W, H):
        cv.delete("bg_shape")
        if W < r*2+2 or H < r*2+2: return
        kw = dict(fill=bg, outline=bg, tags="bg_shape")
        cv.create_arc(0,       0,       r*2, r*2, start=90,  extent=90,  **kw)
        cv.create_arc(W-r*2,   0,       W,   r*2, start=0,   extent=90,  **kw)
        cv.create_arc(0,       H-r*2,   r*2, H,   start=180, extent=90,  **kw)
        cv.create_arc(W-r*2,   H-r*2,   W,   H,   start=270, extent=90,  **kw)
        cv.create_rectangle(r, 0,   W-r, H,   **kw)
        cv.create_rectangle(0, r,   W,   H-r, **kw)
        cv.tag_lower("bg_shape")

    inner = tk.Frame(cv, bg=bg)
    win = cv.create_window(pad, pad, window=inner, anchor="nw")

    def _on_inner_resize(e):
        # canvas fits inner + padding on all sides
        W = inner.winfo_reqwidth()  + pad * 2
        H = inner.winfo_reqheight() + pad * 2
        cv.config(width=W, height=H)
        cv.coords(win, pad, pad)
        _draw_bg(W, H)

    def _on_cv_resize(e):
        W, H = e.width, e.height
        # stretch inner to fill canvas minus padding
        inner.config(width=max(W - pad*2, 1))
        _draw_bg(W, H)

    inner.bind("<Configure>", _on_inner_resize)
    cv.bind("<Configure>",    _on_cv_resize)

    return cv, inner

# ── Capsule button ────────────────────────────────────────────────
def RoundedButton(parent, text, command=None, w=160, h=38,
                  bg=None, fg=None, hover_bg=None, font=None,
                  pack_args=None, **kw):
    """
    Capsule button. If text contains a leading symbol (e.g. '+ ADD', '✕ DELETE'),
    the symbol is drawn slightly left of centre and the word part is centred.
    """
    _bg   = bg       or BK3
    _fg   = fg       or WH
    _hbg  = hover_bg or GD3
    _font = font     or ("Segoe UI", 10, "bold")

    try: pbg = parent.cget("bg")
    except: pbg = BK

    # Split into icon + label if text starts with a symbol token
    parts  = text.split(None, 1)          # e.g. ['+', 'ADD PRODUCT'] or ['SIGN  IN']
    has_icon = len(parts) == 2 and len(parts[0]) <= 3
    icon   = parts[0] if has_icon else ""
    label  = parts[1] if has_icon else text

    # Measure full text to size the button
    _tmp = tk.Canvas(parent)
    tid  = _tmp.create_text(0, 0, text=text, font=_font)
    x1,y1,x2,y2 = _tmp.bbox(tid)
    _tmp.destroy()
    text_w = x2 - x1
    w = max(w, text_w + 80)

    cv = tk.Canvas(parent, width=w, height=h, bg=pbg,
                   highlightthickness=0, cursor="hand2")

    def _draw(fill):
        cv.delete("all")
        # capsule shape
        cv.create_arc(0,   0, h, h, start=90,  extent=180, fill=fill, outline=fill)
        cv.create_arc(w-h, 0, w, h, start=270, extent=180, fill=fill, outline=fill)
        cv.create_rectangle(h//2, 0, w-h//2, h, fill=fill, outline=fill)
        cy = h // 2
        if has_icon:
            # icon sits at 28% from left, label centred in remaining 72%
            icon_x  = int(w * 0.22)
            label_x = int(w * 0.22) + int(w * 0.78) // 2
            cv.create_text(icon_x,  cy, text=icon,  fill=_fg, font=_font, anchor="center")
            cv.create_text(label_x, cy, text=label, fill=_fg, font=_font, anchor="center")
        else:
            cv.create_text(w//2, cy, text=text, fill=_fg, font=_font, anchor="center")

    _draw(_bg)
    cv.bind("<Enter>",    lambda e: _draw(_hbg))
    cv.bind("<Leave>",    lambda e: _draw(_bg))
    cv.bind("<Button-1>", lambda e: command() if command else None)

    if pack_args is not None:
        cv.pack(**pack_args)
    return cv


# ═══════════════════════════════════════════════════════════════════
#  APPLICATION
# ═══════════════════════════════════════════════════════════════════
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Warehouse Management System")
        # Higher resolution window
        self.configure(bg=BK)
        self.resizable(True,True)
        self.attributes("-fullscreen", True)
        # Escape key exits fullscreen
        self.bind("<Escape>", lambda e: self.attributes("-fullscreen", False))
        self.bind("<F11>",    lambda e: self.attributes("-fullscreen", not self.attributes("-fullscreen")))
        self.current_user=None; self.conn=get_conn()
        self._styles(); self._login()

    def _styles(self):
        s=ttk.Style(); s.theme_use("default")
        # Treeview — white text on black, gold headers
        s.configure("W.Treeview",background=BK3,foreground=WH,
                    fieldbackground=BK3,rowheight=36,
                    font=("Segoe UI",11),borderwidth=0)
        s.configure("W.Treeview.Heading",background=BK2,foreground=GD,
                    font=("Segoe UI",11,"bold"),relief="flat",borderwidth=0)
        s.map("W.Treeview",
              background=[("selected",GD3)],
              foreground=[("selected",WH)])
        for _sn in ("W.Vertical.TScrollbar","M.Vertical.TScrollbar"):
            s.configure(_sn,background=BK4,troughcolor=BK2,
                        borderwidth=0,arrowcolor=GD,relief="flat")
            s.map(_sn,background=[("active",GD3),("!active",BK4)])
        # Combobox — black field, gold outline
        s.configure("TCombobox",fieldbackground=BK4,background=BK4,
                    foreground=WH,selectbackground=GD3,selectforeground=WH,
                    arrowcolor=GD,bordercolor=GD3,lightcolor=GD3,darkcolor=GD3,
                    borderwidth=1,relief="flat",padding=(6,4))
        s.map("TCombobox",
              fieldbackground=[("readonly",BK4),("disabled",BK2)],
              foreground=[("readonly",WH),("disabled",WH3)],
              background=[("readonly",BK4),("active",BK4)],
              bordercolor=[("focus",GD),("hover",GD),("!focus",GD3)],
              arrowcolor=[("hover",GD2),("!hover",GD)])
        self.option_add("*TCombobox*Listbox.background",BK4)
        self.option_add("*TCombobox*Listbox.foreground",WH)
        self.option_add("*TCombobox*Listbox.selectBackground",GD3)
        self.option_add("*TCombobox*Listbox.selectForeground",WH)
        self.option_add("*TCombobox*Listbox.font",("Segoe UI",10))
        self.option_add("*TCombobox*Listbox.relief","flat")

    # ── LOGIN ──────────────────────────────────────────────────────
    def _login(self):
        self._clear()
        # Full black canvas with gold geometric lines (like the reference)
        cv=tk.Canvas(self,bg=BK,highlightthickness=0)
        cv.place(relwidth=1,relheight=1)
        # Decorative gold rectangle outlines (reference image aesthetic)
        cv.bind("<Configure>", lambda e: self._draw_login_bg(cv,e.width,e.height))
        self._draw_login_bg(cv,1440,880)

        # Login card — no border-radius, sharp edges like reference
        card=tk.Frame(self,bg=BK3); card.place(relx=0.5,rely=0.5,anchor="center",width=480,height=590)

        # Top gold bar (thick, like the horizontal gold lines in reference)
        tk.Frame(card,bg=GD,height=5).pack(fill="x")

        body=tk.Frame(card,bg=BK3,padx=52,pady=44); body.pack(fill="both",expand=True)

        # Logo block
        logo=tk.Frame(body,bg=BK3); logo.pack(anchor="w",pady=28)
        # Gold square bracket logo (like the P| in reference)
        tk.Label(logo,text="W|",font=("Georgia",32,"bold"),bg=BK3,fg=GD).pack(side="left")
        sub=tk.Frame(logo,bg=BK3); sub.pack(side="left",padx=8,pady=4)
        tk.Label(sub,text="WAREHOUSE",font=("Georgia",15,"bold"),bg=BK3,fg=WH).pack(anchor="w")
        tk.Label(sub,text="MANAGEMENT SYSTEM",font=("Segoe UI",7),bg=BK3,fg=WH3).pack(anchor="w")

        # Gold divider
        tk.Frame(body,bg=GD,height=1).pack(fill="x",pady=24)

        for lbl,attr,kw in [("USERNAME","e_user",{}),("PASSWORD","e_pass",{"show":"●"})]:
            tk.Label(body,text=lbl,font=F_LABEL,bg=BK3,fg=GD,anchor="w").pack(anchor="w",pady=3)
            ef=tk.Frame(body,bg=GD,pady=1); ef.pack(fill="x",pady=16)
            inner=tk.Frame(ef,bg=BK4); inner.pack(fill="x",padx=1,pady=1)
            e=tk.Entry(inner,font=("Segoe UI",13),bg=BK4,fg=WH,
                       insertbackground=GD,relief="flat",**kw)
            e.pack(fill="x",padx=12,ipady=10); setattr(self,attr,e)

        self.e_user.focus(); self.e_pass.bind("<Return>",lambda _:self._do_login())

        RoundedButton(body,text="SIGN  IN",command=self._do_login,
                      w=350,h=46,bg=GD,fg=BK,hover_bg=GD2,radius=8,
                      font=("Segoe UI",12,"bold"),pack_args={"pady":4})

        self.lbl_err=tk.Label(body,text="",font=("Segoe UI",10,"bold"),bg=BK3,fg="#FF4444")
        self.lbl_err.pack(pady=(4,0))
        tk.Label(body,text="Default: director / Admin@1234",
                 font=("Segoe UI",8),bg=BK3,fg=WH3).pack(pady=10)

    def _draw_login_bg(self,cv,w,h):
        cv.delete("all")
        cv.configure(bg=BK)
        # Subtle grid
        for x in range(0,w,80): cv.create_line(x,0,x,h,fill="#141414",width=1)
        for y in range(0,h,80): cv.create_line(0,y,w,y,fill="#141414",width=1)
        # Gold geometric rectangles (reference image motif)
        cv.create_rectangle(w*0.55,h*0.08,w*0.95,h*0.92,outline=GD,width=2)
        cv.create_rectangle(w*0.58,h*0.14,w*0.92,h*0.86,outline=GD3,width=1)
        # White horizontal accent lines
        for y_off in [0.38,0.42]:
            cv.create_line(w*0.02,h*y_off,w*0.42,h*y_off,fill=WH,width=3)

    def _do_login(self):
        u,p=self.e_user.get().strip(),self.e_pass.get()
        if not u or not p: self.lbl_err.config(text="Enter username and password."); return
        row=self.conn.execute("""SELECT u.*,r.role_name,r.can_insert,r.can_update,r.can_delete,
                   r.can_view,r.can_view_audit,r.can_manage
            FROM Users u JOIN Roles r ON u.role_id=r.role_id WHERE u.username=?""",(u,)).fetchone()
        if not row or not verify_password(p,row["password_hash"]):
            self.lbl_err.config(text="⚠  Incorrect username or password."); return
        if not row["is_active"]: self.lbl_err.config(text="Account is deactivated."); return
        self.current_user=dict(row)
        log_access(self.conn,row["user_id"],"LOGIN"); self._dashboard()

    # ── DASHBOARD SHELL ────────────────────────────────────────────
    def _dashboard(self):
        self._clear(); u=self.current_user

        # Sidebar — pure black, gold accents
        self.sb=tk.Frame(self,bg=BK2,width=250); self.sb.pack(side="left",fill="y"); self.sb.pack_propagate(False)

        # Logo area
        la=tk.Frame(self.sb,bg=BK2,pady=0); la.pack(fill="x")
        tk.Frame(la,bg=GD,height=5).pack(fill="x")   # gold top stripe
        lf=tk.Frame(la,bg=BK2,padx=16,pady=16); lf.pack(fill="x")
        tk.Label(lf,text="W|",font=("Georgia",18,"bold"),bg=BK2,fg=GD).pack(side="left")
        sf=tk.Frame(lf,bg=BK2); sf.pack(side="left",padx=6)
        tk.Label(sf,text="AREHOUSE",font=("Georgia",10,"bold"),bg=BK2,fg=WH).pack(anchor="w")
        tk.Label(sf,text="MGMT SYSTEM",font=("Segoe UI",6),bg=BK2,fg=WH3).pack(anchor="w")

        # Gold divider
        tk.Frame(self.sb,bg=GD,height=1).pack(fill="x")

        # User badge
        ub=tk.Frame(self.sb,bg=BK3,padx=20,pady=14); ub.pack(fill="x",padx=16,pady=16)
        rc={1:GD,2:GN,3:BL}.get(u["role_id"],WH)
        tk.Label(ub,text=u["username"].upper(),font=("Segoe UI",11,"bold"),bg=BK3,fg=WH).pack(anchor="w")
        rf=tk.Frame(ub,bg=BK3); rf.pack(anchor="w",pady=3)
        tk.Frame(rf,bg=rc,width=8,height=8).pack(side="left",pady=2)
        tk.Label(rf,text=f"  {u['role_name']}",font=("Segoe UI",9),bg=BK3,fg=WH3).pack(side="left")

        tk.Frame(self.sb,bg=GD3,height=1).pack(fill="x",padx=16,pady=8)

        # Content area
        self.content=tk.Frame(self,bg=BK); self.content.pack(side="right",fill="both",expand=True)

        self._active_nav=None; self._navbtns={}
        nav=[("home","⊞","DASHBOARD",self._pg_home),
             ("products","⬡","PRODUCTS",self._pg_products),
             ("suppliers","◈","SUPPLIERS",self._pg_suppliers),
             ("inventory","▣","INVENTORY",self._pg_inventory),
             ("search","⌕","SQL SEARCH",self._pg_search)]
        if perm(u,"audit"):
            nav+=[("audit","◎","AUDIT LOG",self._pg_audit),
                  ("access","⊙","ACCESS LOG",self._pg_access)]
        if perm(u,"manage"):
            nav.append(("users","◉","USERS",self._pg_users))

        for key,icon,label,cmd in nav:
            self._navbtns[key]=self._mknavbtn(key,icon,label,cmd)

        tk.Frame(self.sb,bg=GD3,height=1).pack(fill="x",padx=16,pady=8)
        lof=tk.Frame(self.sb,bg=BK2,padx=14,pady=10); lof.pack(fill="x")
        RoundedButton(lof,text="  ⟵  LOGOUT",command=self._logout,
                      w=200,h=34,bg=BK3,fg=WH3,hover_bg="#2A0A0A",radius=8,
                      font=("Segoe UI",9,"bold"),pack_args={"anchor":"w"})

        self._pg_home()

    def _mknavbtn(self,key,icon,label,cmd):
        def click(): self._set_nav(key); cmd()
        f=tk.Frame(self.sb,bg=BK2,cursor="hand2"); f.pack(fill="x")
        bar=tk.Frame(f,bg=BK2,width=4); bar.pack(side="left",fill="y")
        inn=tk.Frame(f,bg=BK2,pady=13,padx=20); inn.pack(side="left",fill="x",expand=True)
        lbl=tk.Label(inn,text=f"{icon}   {label}",font=("Segoe UI",11,"bold"),
                     bg=BK2,fg=WH3,anchor="w"); lbl.pack(anchor="w")
        def enter(e):
            if self._active_nav!=key:
                for w in [f,inn,bar]: w.config(bg=BK3)
                lbl.config(bg=BK3,fg=WH2)
        def leave(e):
            if self._active_nav!=key:
                for w in [f,inn,bar]: w.config(bg=BK2)
                lbl.config(bg=BK2,fg=WH3)
        for w in [f,inn,lbl,bar]:
            w.bind("<Button-1>",lambda e:click())
            w.bind("<Enter>",enter); w.bind("<Leave>",leave)
        f._bar=bar; f._inn=inn; f._lbl=lbl; return f

    def _set_nav(self,key):
        if self._active_nav and self._active_nav in self._navbtns:
            ob=self._navbtns[self._active_nav]
            for w in [ob,ob._inn,ob._bar]: w.config(bg=BK2)
            ob._lbl.config(bg=BK2,fg=WH3)
        self._active_nav=key
        if key in self._navbtns:
            nb=self._navbtns[key]
            for w in [nb,nb._inn]: w.config(bg=BK3)
            nb._bar.config(bg=GD)
            nb._lbl.config(bg=BK3,fg=GD)

    def _logout(self):
        log_access(self.conn,self.current_user["user_id"],"LOGOUT")
        self.current_user=None; self._login()

    def _clear(self):
        for w in self.winfo_children(): w.destroy()

    def _clear_content(self):
        for w in self.content.winfo_children(): w.destroy()

    # ── Shared page chrome ─────────────────────────────────────────
    def _title(self,title,sub=""):
        hdr=tk.Frame(self.content,bg=BK); hdr.pack(fill="x",padx=36,pady=30)
        row=tk.Frame(hdr,bg=BK); row.pack(fill="x")
        # Gold vertical accent line before title
        tk.Frame(row,bg=GD,width=4,height=34).pack(side="left",pady=2)
        tx=tk.Frame(row,bg=BK); tx.pack(side="left",padx=14)
        tk.Label(tx,text=title,font=F_DISP,bg=BK,fg=WH).pack(anchor="w")
        if sub: tk.Label(tx,text=sub,font=F_SMALL,bg=BK,fg=WH3).pack(anchor="w")
        # Full gold underline
        tk.Frame(self.content,bg=GD,height=2).pack(fill="x",padx=36,pady=10)

    def _actionbar(self,buttons):
        bar=tk.Frame(self.content,bg=BK); bar.pack(fill="x",padx=36,pady=14)
        styles={
            "gold":  (GD,   BK,  GD2),
            "ghost": (BK3,  GD,  BK4),
            "danger":(RD,   WH,  "#C03030"),
            "white": (WH,   BK,  WH2),
        }
        for label,style,cmd in buttons:
            bg,fg,hbg=styles.get(style,(BK3,WH,BK4))
            w=max(len(label)*9+36,130)
            RoundedButton(bar,text=label,command=cmd,w=w,h=36,
                              bg=bg,fg=fg,hover_bg=hbg,radius=8,
                              font=("Segoe UI",10,"bold"),
                              pack_args={"side":"left","padx":10})

    def _filterbar(self,spec,on_apply,on_reset):
        outer=tk.Frame(self.content,bg=BK2); outer.pack(fill="x",padx=36,pady=(0,4))
        hdr=tk.Frame(outer,bg=BK2); hdr.pack(fill="x")
        panel=tk.Frame(outer,bg=BK3)
        visible=[False]
        tog=tk.Label(hdr,text="▼  FILTER / SORT",font=("Segoe UI",9,"bold"),
                     bg=BK2,fg=GD,cursor="hand2",padx=10,pady=5)
        tog.pack(side="left")
        tk.Frame(hdr,bg=GD3,height=1).pack(fill="x",side="bottom")
        def _toggle(e=None):
            visible[0]=not visible[0]
            if visible[0]: panel.pack(fill="x",pady=(1,0)); tog.config(text="▲  HIDE FILTERS")
            else: panel.pack_forget(); tog.config(text="▼  FILTER / SORT")
        tog.bind("<Button-1>",_toggle)
        wrow=tk.Frame(panel,bg=BK3); wrow.pack(fill="x",padx=12,pady=10)
        vars_={}; sort_keys=[]
        for col_idx,(label,ftype,extra) in enumerate(spec):
            tk.Label(wrow,text=label,font=("Segoe UI",8,"bold"),bg=BK3,fg=GD
                     ).grid(row=0,column=col_idx,padx=(10,2),sticky="w")
            if ftype=="text":
                v=tk.StringVar()
                tk.Entry(wrow,textvariable=v,font=("Segoe UI",10),bg=BK4,fg=WH,
                         insertbackground=GD,relief="flat",width=14,
                         highlightthickness=1,highlightbackground=GD3,highlightcolor=GD
                         ).grid(row=1,column=col_idx,padx=(10,2),ipady=5,sticky="ew")
                vars_[label]=(v,"text"); sort_keys.append((label,extra))
            elif ftype=="combo":
                v=tk.StringVar(value="All")
                cb=ttk.Combobox(wrow,textvariable=v,state="readonly",font=("Segoe UI",10),width=13)
                cb["values"]=extra; cb.set("All")
                cb.grid(row=1,column=col_idx,padx=(10,2),ipady=3,sticky="ew")
                vars_[label]=(v,"combo")
        sort_var=tk.StringVar(value=sort_keys[0][1] if sort_keys else "")
        dir_var=tk.StringVar(value="ASC"); sc_idx=len(spec)
        tk.Label(wrow,text="SORT BY",font=("Segoe UI",8,"bold"),bg=BK3,fg=GD
                 ).grid(row=0,column=sc_idx,padx=(20,2),sticky="w")
        sort_cb=ttk.Combobox(wrow,textvariable=sort_var,state="readonly",font=("Segoe UI",10),width=18)
        sort_cb["values"]=[k[1] for k in sort_keys]
        sort_cb.grid(row=1,column=sc_idx,padx=(20,2),ipady=3,sticky="ew")
        tk.Label(wrow,text="ORDER",font=("Segoe UI",8,"bold"),bg=BK3,fg=GD
                 ).grid(row=0,column=sc_idx+1,padx=(10,2),sticky="w")
        ttk.Combobox(wrow,textvariable=dir_var,state="readonly",font=("Segoe UI",10),
                     width=7,values=["ASC","DESC"]
                     ).grid(row=1,column=sc_idx+1,padx=(10,2),ipady=3,sticky="ew")
        brow=tk.Frame(panel,bg=BK3); brow.pack(fill="x",padx=12,pady=(0,10))
        RoundedButton(brow,text="APPLY",command=lambda:on_apply(vars_,sort_var.get(),dir_var.get()),
                      w=100,h=30,bg=GD,fg=BK,hover_bg=GD2,font=("Segoe UI",9,"bold"),
                      pack_args={"side":"left","padx":(8,4)})
        RoundedButton(brow,text="CLEAR",command=on_reset,w=100,h=30,bg=BK4,fg=WH,hover_bg=BK3,
                      font=("Segoe UI",9,"bold"),pack_args={"side":"left","padx":4})
        return vars_,sort_var,dir_var

    def _mktree(self,cols):
        wrap=tk.Frame(self.content,bg=BK); wrap.pack(fill="both",expand=True,padx=36,pady=12)
        # Column header bar
        hbar=tk.Frame(wrap,bg=BK2,height=2); hbar.pack(fill="x")
        vsb=ttk.Scrollbar(wrap,orient="vertical",style="W.Vertical.TScrollbar")
        tree=ttk.Treeview(wrap,columns=cols,show="headings",
                          style="W.Treeview",selectmode="browse",
                          yscrollcommand=vsb.set)
        vsb.configure(command=tree.yview); vsb.pack(side="right",fill="y")
        tree.pack(fill="both",expand=True)
        wide_cols = {"Old_Value","New_Value","Name","Product","Address","Email"}
        for col in cols:
            tree.heading(col,text=col,anchor="center")
            w = 200 if col in wide_cols else 130
            tree.column(col,width=w,anchor="center",minwidth=60)
        tree.tag_configure("odd",  background=BK3, foreground=WH)
        tree.tag_configure("even", background=BK4, foreground=WH)
        tree.tag_configure("crit", background="#1E0000", foreground=RD)
        tree.tag_configure("warn", background="#1E1000", foreground=OR)
        tree.tag_configure("gold", background="#1A1200", foreground=GD)
        return tree

    def _ins(self,tree,vals,i):
        tag="odd" if i%2==0 else "even"
        for v in vals:
            sv=str(v)
            if sv in("Out-of-Stock","Discontinued"): tag="crit"; break
            if sv in("Critical","Suspended","Inactive"): tag="warn"; break
            if sv=="Low-Stock": tag="gold"; break
        tree.insert("","end",values=vals,tags=(tag,))

    def _sel(self,tree,col=0):
        s=tree.focus()
        if not s: messagebox.showwarning("Select","Please select a row first."); return None
        return tree.item(s)["values"][col]

    # ══════════════ HOME DASHBOARD ══════════════════════════════════
    def _pg_home(self):
        self._clear_content(); self._set_nav("home"); u=self.current_user

        # ── Scrollable canvas wrapper (no visible scrollbar) ─────────
        outer=tk.Frame(self.content,bg=BK); outer.pack(fill="both",expand=True)
        cv=tk.Canvas(outer,bg=BK,highlightthickness=0)
        cv.pack(fill="both",expand=True)
        inner=tk.Frame(cv,bg=BK)
        win_id=cv.create_window((0,0),window=inner,anchor="nw")
        def _on_resize(e): cv.itemconfig(win_id,width=e.width)
        cv.bind("<Configure>",_on_resize)
        inner.bind("<Configure>",lambda e: cv.configure(scrollregion=cv.bbox("all")))
        def _scroll(e): cv.yview_scroll(int(-1*(e.delta/120)),"units")
        cv.bind("<Enter>", lambda e: cv.bind_all("<MouseWheel>", _scroll))
        cv.bind("<Leave>", lambda e: cv.unbind_all("<MouseWheel>"))

        # ── Welcome strip ──────────────────────────────────────────────
        wf=tk.Frame(inner,bg=BK); wf.pack(fill="x",padx=36,pady=30)
        tk.Frame(wf,bg=GD,width=4,height=40).pack(side="left")
        wt=tk.Frame(wf,bg=BK); wt.pack(side="left",padx=14)
        tk.Label(wt,text=f"Welcome back, {u['username'].upper()}",
                 font=("Georgia",20,"bold"),bg=BK,fg=WH).pack(anchor="w")
        tk.Label(wt,text=datetime.now().strftime("%A, %d %B %Y  ·  Warehouse Management System"),
                 font=("Segoe UI",9),bg=BK,fg=WH3).pack(anchor="w",pady=2)
        tk.Frame(inner,bg=GD,height=2).pack(fill="x",padx=36,pady=10)

        # ── KPI strip ─────────────────────────────────────────────────
        try:
            np_=self.conn.execute("SELECT COUNT(*) FROM Products").fetchone()[0]
            ns_=self.conn.execute("SELECT COUNT(*) FROM Suppliers WHERE status='Active'").fetchone()[0]
            nl_=self.conn.execute("SELECT COUNT(*) FROM Inventory WHERE qty_available<10").fetchone()[0]
            no_=self.conn.execute("SELECT COUNT(*) FROM Inventory WHERE qty_available=0").fetchone()[0]
            tv_=self.conn.execute("SELECT COALESCE(SUM(i.qty_available*p.unit_price),0) FROM Inventory i JOIN Products p ON i.product_id=p.product_id").fetchone()[0]
            ni_=self.conn.execute("SELECT COUNT(*) FROM Inventory").fetchone()[0]
        except: np_=ns_=nl_=no_=ni_=0; tv_=0

        # ══ DASHBOARD ════════════════════════════════════════════
        G = 10  # gap px

        # ── fetch all data ─────────────────────────────────────
        try:
            i1=self.conn.execute("SELECT COUNT(*) FROM Inventory WHERE qty_available>=50").fetchone()[0]
            i2=self.conn.execute("SELECT COUNT(*) FROM Inventory WHERE qty_available>=10 AND qty_available<50").fetchone()[0]
            i3=self.conn.execute("SELECT COUNT(*) FROM Inventory WHERE qty_available>0 AND qty_available<10").fetchone()[0]
            i4=self.conn.execute("SELECT COUNT(*) FROM Inventory WHERE qty_available=0").fetchone()[0]
        except: i1=i2=i3=i4=0
        try:
            cats=self.conn.execute("""SELECT p.category,SUM(i.qty_available) FROM Inventory i
                JOIN Products p ON i.product_id=p.product_id WHERE p.category IS NOT NULL
                GROUP BY p.category ORDER BY 2 DESC LIMIT 7""").fetchall()
        except: cats=[]
        try:
            alerts=self.conn.execute("""SELECT p.product_name,i.qty_available,i.stock_status,p.reorder_level
                FROM Inventory i JOIN Products p ON i.product_id=p.product_id
                WHERE i.qty_available<p.reorder_level ORDER BY i.qty_available ASC LIMIT 8""").fetchall()
        except: alerts=[]
        try:
            top_p=self.conn.execute("""SELECT p.product_name,CAST(i.qty_available*p.unit_price AS INTEGER)
                FROM Inventory i JOIN Products p ON i.product_id=p.product_id
                WHERE i.qty_available>0 ORDER BY 2 DESC LIMIT 7""").fetchall()
        except: top_p=[]
        try:
            urgdata=self.conn.execute("""SELECT p.product_name,i.qty_available,p.reorder_level
                FROM Inventory i JOIN Products p ON i.product_id=p.product_id WHERE p.reorder_level>0
                ORDER BY CAST(i.qty_available AS FLOAT)/p.reorder_level ASC LIMIT 7""").fetchall()
        except: urgdata=[]
        try:
            s_act=self.conn.execute("SELECT COUNT(*) FROM Suppliers WHERE status='Active'").fetchone()[0]
            s_ina=self.conn.execute("SELECT COUNT(*) FROM Suppliers WHERE status='Inactive'").fetchone()[0]
            s_sus=self.conn.execute("SELECT COUNT(*) FROM Suppliers WHERE status='Suspended'").fetchone()[0]
        except: s_act=s_ina=s_sus=0

        CC       = [GD,GN,BL,OR,RD,"#A78BFA","#34D399"]
        segs     = [(v,c,l) for v,c,l in [(i1,GN,"In-Stock"),(i2,GD,"Low"),(i3,OR,"Critical"),(i4,RD,"Out")] if v>0] or [(1,WH3,"No Data")]
        bd       = [(r[0] or "?",int(r[1] or 0),CC[i%7]) for i,r in enumerate(cats)] or [("—",0,WH3)]
        pd_      = [(r[0],int(r[1]),CC[i%7]) for i,r in enumerate(top_p)] or [("—",0,WH3)]
        sup_segs = [(v,c,l) for v,c,l in [(s_act,GN,"Active"),(s_ina,RD,"Inactive"),(s_sus,OR,"Suspended")] if v>0] or [(1,WH3,"No Data")]
        sc_      = {"Out-of-Stock":RD,"Critical":OR,"Low-Stock":GD}

        # ── card helper: plain Frame, no Canvas, no sizing issues ──
        def card(parent, col, row, cspan=1, rspan=1):
            f = tk.Frame(parent, bg=BK3)
            f.grid(row=row, column=col, columnspan=cspan, rowspan=rspan,
                   padx=G//2, pady=G//2, sticky="nsew")
            inn = tk.Frame(f, bg=BK3)
            inn.pack(fill="both", expand=True, padx=10, pady=8)
            return inn

        def sec(f, t):
            tk.Label(f,text=t,font=("Segoe UI",8,"bold"),bg=BK3,fg=GD).pack(anchor="w")
            tk.Frame(f,bg=GD,height=1).pack(fill="x",pady=(2,6))

        def leg(parent, items):
            for v,c,l in items:
                r=tk.Frame(parent,bg=BK3); r.pack(anchor="w",pady=1)
                tk.Frame(r,bg=c,width=9,height=9).pack(side="left")
                tk.Label(r,text=f"  {l}:  {v}",font=("Segoe UI",8),bg=BK3,fg=WH2).pack(side="left")

        # ── grid container ─────────────────────────────────────
        g = tk.Frame(inner, bg=BK)
        g.pack(fill="x", padx=G, pady=(G, G*2))

        for ci,wt in enumerate([1,2,2,2,1]):
            g.columnconfigure(ci, weight=wt, uniform="col")
        g.rowconfigure(0, minsize=90)
        g.rowconfigure(1, minsize=300)
        g.rowconfigure(2, minsize=280)

        # ══ ROW 0: KPI pills ═════════════════════════════════════
        kpis=[("PRODUCTS",    str(np_),        GD, "catalog items"),
              ("SUPPLIERS",   str(ns_),        GN, "active vendors"),
              ("LOW STOCK",   str(nl_),        OR, "need restock"),
              ("OUT OF STOCK",str(no_),        RD, "urgent"),
              ("STOCK VALUE", f"₹{tv_:,.0f}", BL, "estimated")]
        for ci,(title,val,color,sub) in enumerate(kpis):
            kc = card(g, ci, 0)
            tk.Frame(kc,bg=color,height=3).pack(fill="x",pady=(0,6))
            tk.Label(kc,text=val,  font=("Georgia",18,"bold"),bg=BK3,fg=WH).pack(anchor="w")
            tk.Label(kc,text=title,font=("Segoe UI",7,"bold"),bg=BK3,fg=GD).pack(anchor="w")
            tk.Label(kc,text=sub,  font=("Segoe UI",6),       bg=BK3,fg=WH3).pack(anchor="w")

        # ══ ROW 1 ════════════════════════════════════════════════
        d1 = card(g, 0, 1)
        sec(d1,"STOCK STATUS")
        DonutChart(d1, segs, "items", size=155)
        leg(d1, segs)

        d2 = card(g, 1, 1, cspan=2)
        sec(d2,"STOCK QTY BY CATEGORY")
        BarChart(d2, bd, w=400, h=238)

        d3 = card(g, 3, 1, cspan=2)
        sec(d3,"LOW STOCK ALERTS")
        if not alerts:
            tk.Label(d3,text="✓  All items OK",font=("Segoe UI",9),bg=BK3,fg=GN).pack(pady=20)
        for r_ in alerts:
            af=tk.Frame(d3,bg=BK4,padx=6,pady=4); af.pack(fill="x",pady=2)
            tk.Frame(af,bg=sc_.get(r_[2],WH3),width=3).pack(side="left",fill="y",padx=(0,5))
            at=tk.Frame(af,bg=BK4); at.pack(side="left")
            tk.Label(at,text=r_[0],font=("Segoe UI",8,"bold"),bg=BK4,fg=WH).pack(anchor="w")
            tk.Label(at,text=f"Qty {r_[1]}  ·  Reorder {r_[3]}",font=("Segoe UI",7),bg=BK4,fg=WH3).pack(anchor="w")

        # ══ ROW 2 ════════════════════════════════════════════════
        e1 = card(g, 0, 2, cspan=3)
        sec(e1,"TOP PRODUCTS BY VALUE  (₹)")
        HBarChart(e1, pd_, w=480, h=218)

        e2 = card(g, 3, 2)
        sec(e2,"REORDER URGENCY")
        UrgencyChart(e2, urgdata, w=260, h=218)

        e3 = card(g, 4, 2)
        sec(e3,"SUPPLIER HEALTH")
        DonutChart(e3, sup_segs, "suppliers", size=128)
        leg(e3, sup_segs)


    # ══════════════ PRODUCTS ════════════════════════════════════════
    def _pg_products(self):
        self._clear_content(); self._set_nav("products"); u=self.current_user
        self._title("PRODUCTS","/ catalog")
        btns=[]
        if perm(u,"insert"): btns.append(("+ ADD PRODUCT","gold",self._add_product))
        if perm(u,"update"): btns.append(("✏  EDIT","ghost",self._edit_product))
        if perm(u,"delete"): btns.append(("✕  DELETE","danger",self._del_product))
        btns.append(("↻  REFRESH","ghost",self._pg_products))
        self._actionbar(btns)
        cats=["All"]+[r[0] for r in self.conn.execute(
            "SELECT DISTINCT category FROM Products WHERE category IS NOT NULL ORDER BY category") if r[0]]
        self._pf,_,_=self._filterbar(
            [("NAME","text","p.product_name"),("BRAND","text","p.brand"),
             ("PRICE","text","p.unit_price"),("CATEGORY","combo",cats),
             ("STATUS","combo",["All","Active","Discontinued"])],
            self._apply_prod_filter,self._pg_products)
        self.tp=self._mktree(("ID","Name","Category","Brand","Price","Status","Supplier","Reorder","Expiry"))
        self._load_products()

    def _apply_prod_filter(self,fvars,sc,sd):
        wheres=[]; params=[]
        allowed={"p.product_name","p.brand","p.unit_price","p.product_id","p.category","p.product_status"}
        for label,(v,ftype) in fvars.items():
            val=v.get().strip()
            if not val or val=="All": continue
            if   label=="NAME":     wheres.append("LOWER(p.product_name) LIKE LOWER(?)"); params.append(f"%{val}%")
            elif label=="BRAND":    wheres.append("LOWER(p.brand) LIKE LOWER(?)"); params.append(f"%{val}%")
            elif label=="PRICE":
                try:
                    parts=val.replace(" ","").split("-")
                    if len(parts)==2: wheres.append("p.unit_price BETWEEN ? AND ?"); params+=[float(parts[0]),float(parts[1])]
                    else:             wheres.append("p.unit_price<=?"); params.append(float(val))
                except ValueError: pass
            elif label=="CATEGORY": wheres.append("p.category=?"); params.append(val)
            elif label=="STATUS":   wheres.append("p.product_status=?"); params.append(val)
        sc=sc if sc in allowed else "p.product_id"; sd="DESC" if sd=="DESC" else "ASC"
        w="WHERE "+" AND ".join(wheres) if wheres else ""
        self.tp.delete(*self.tp.get_children())
        for i,r in enumerate(self.conn.execute(f"""
            SELECT p.product_id,p.product_name,p.category,p.brand,
                   '₹'||printf('%.2f',p.unit_price),p.product_status,
                   s.supplier_name,p.reorder_level,COALESCE(p.expiry_date,'—')
            FROM Products p JOIN Suppliers s ON p.supplier_id=s.supplier_id
            {w} ORDER BY {sc} {sd}""",params)):
            self._ins(self.tp,tuple(r),i)

    def _load_products(self):
        self.tp.delete(*self.tp.get_children())
        for i,r in enumerate(self.conn.execute("""
            SELECT p.product_id,p.product_name,p.category,p.brand,
                   '₹'||printf('%.2f',p.unit_price),p.product_status,
                   s.supplier_name,p.reorder_level,COALESCE(p.expiry_date,'—')
            FROM Products p JOIN Suppliers s ON p.supplier_id=s.supplier_id
            ORDER BY p.product_id""")):
            self._ins(self.tp,tuple(r),i)

    def _add_product(self):    ProductDlg(self,None,self._save_product)
    def _edit_product(self):
        pid=self._sel(self.tp);
        if pid is None: return
        row=dict(self.conn.execute("SELECT * FROM Products WHERE product_id=?",(pid,)).fetchone())
        ProductDlg(self,row,self._save_product)

    def _save_product(self,data,old=None):
        try:
            if old:
                self.conn.execute("""UPDATE Products SET supplier_id=?,product_name=?,category=?,
                    brand=?,unit_price=?,reorder_level=?,expiry_date=?,product_status=? WHERE product_id=?""",
                    (data["supplier_id"],data["product_name"],data["category"],data["brand"],
                     data["unit_price"],data["reorder_level"],data["expiry_date"],data["product_status"],old["product_id"]))
                log_audit(self.conn,"Products","UPDATE",old,data,self.current_user["user_id"])
            else:
                cur=self.conn.execute("""INSERT INTO Products(supplier_id,product_name,category,brand,
                    unit_price,reorder_level,expiry_date,product_status) VALUES(?,?,?,?,?,?,?,?)""",
                    (data["supplier_id"],data["product_name"],data["category"],data["brand"],
                     data["unit_price"],data["reorder_level"],data["expiry_date"],data["product_status"]))
                self.conn.execute("INSERT INTO Inventory(product_id,qty_available) VALUES(?,0)",(cur.lastrowid,))
                log_audit(self.conn,"Products","INSERT",None,data,self.current_user["user_id"])
            self.conn.commit()
            sync_table_to_excel(self.conn,"Products"); sync_table_to_excel(self.conn,"Inventory")
            self._load_products()
        except sqlite3.Error as e: messagebox.showerror("Error",str(e))

    def _del_product(self):
        pid=self._sel(self.tp)
        if pid is None: return
        if not messagebox.askyesno("Confirm",f"Delete product {pid}?"): return
        old=dict(self.conn.execute("SELECT * FROM Products WHERE product_id=?",(pid,)).fetchone())
        self.conn.execute("DELETE FROM Products WHERE product_id=?",(pid,)); self.conn.commit()
        log_audit(self.conn,"Products","DELETE",old,None,self.current_user["user_id"])
        sync_table_to_excel(self.conn,"Products"); sync_table_to_excel(self.conn,"Inventory")
        self._load_products()

    # ══════════════ SUPPLIERS ═══════════════════════════════════════
    def _pg_suppliers(self):
        self._clear_content(); self._set_nav("suppliers"); u=self.current_user
        self._title("SUPPLIERS","/ vendor directory")
        btns=[]
        if perm(u,"insert"): btns.append(("+ ADD SUPPLIER","gold",self._add_supplier))
        if perm(u,"update"): btns.append(("✏  EDIT","ghost",self._edit_supplier))
        if perm(u,"delete"): btns.append(("✕  DELETE","danger",self._del_supplier))
        btns.append(("↻  REFRESH","ghost",self._pg_suppliers))
        self._actionbar(btns)
        self._sf,_,_=self._filterbar(
            [("NAME","text","supplier_name"),("CONTACT","text","contact_person"),
             ("RATING","text","supplier_rating"),
             ("STATUS","combo",["All","Active","Inactive","Suspended"])],
            self._apply_sup_filter,self._pg_suppliers)
        self.ts=self._mktree(("ID","Name","Contact","Email","Phone","Address","Rating","Status"))
        self._load_suppliers()

    def _apply_sup_filter(self,fvars,sc,sd):
        wheres=[]; params=[]
        allowed={"supplier_name","contact_person","supplier_id","supplier_rating","status"}
        for label,(v,_) in fvars.items():
            val=v.get().strip()
            if not val or val=="All": continue
            if   label=="NAME":    wheres.append("LOWER(supplier_name) LIKE LOWER(?)"); params.append(f"%{val}%")
            elif label=="CONTACT": wheres.append("LOWER(contact_person) LIKE LOWER(?)"); params.append(f"%{val}%")
            elif label=="RATING":
                try: wheres.append("supplier_rating>=?"); params.append(float(val))
                except ValueError: pass
            elif label=="STATUS":  wheres.append("status=?"); params.append(val)
        sc=sc if sc in allowed else "supplier_id"; sd="DESC" if sd=="DESC" else "ASC"
        w="WHERE "+" AND ".join(wheres) if wheres else ""
        self.ts.delete(*self.ts.get_children())
        for i,r in enumerate(self.conn.execute(f"SELECT * FROM Suppliers {w} ORDER BY {sc} {sd}",params)):
            r=dict(r)
            self._ins(self.ts,(r["supplier_id"],r["supplier_name"],r["contact_person"] or "",
                decrypt(r["email"]) if r["email"] else "",decrypt(r["ph_no"]) if r["ph_no"] else "",
                r["address"] or "",r["supplier_rating"] or "",r["status"]),i)

    def _load_suppliers(self):
        self.ts.delete(*self.ts.get_children())
        for i,r in enumerate(self.conn.execute("SELECT * FROM Suppliers ORDER BY supplier_id")):
            r=dict(r)
            self._ins(self.ts,(r["supplier_id"],r["supplier_name"],r["contact_person"] or "",
                decrypt(r["email"]) if r["email"] else "",decrypt(r["ph_no"]) if r["ph_no"] else "",
                r["address"] or "",r["supplier_rating"] or "",r["status"]),i)

    def _add_supplier(self):   SupplierDlg(self,None,self._save_supplier)
    def _edit_supplier(self):
        sid=self._sel(self.ts)
        if sid is None: return
        row=dict(self.conn.execute("SELECT * FROM Suppliers WHERE supplier_id=?",(sid,)).fetchone())
        row["email"]=decrypt(row["email"]) if row["email"] else ""
        row["ph_no"]=decrypt(row["ph_no"]) if row["ph_no"] else ""
        SupplierDlg(self,row,self._save_supplier)

    def _save_supplier(self,data,old=None):
        data["email"]=encrypt(data["email"]) if data["email"] else ""
        data["ph_no"]=encrypt(data["ph_no"]) if data["ph_no"] else ""
        try:
            if old:
                self.conn.execute("""UPDATE Suppliers SET supplier_name=?,contact_person=?,email=?,
                    ph_no=?,address=?,supplier_rating=?,status=? WHERE supplier_id=?""",
                    (data["supplier_name"],data["contact_person"],data["email"],data["ph_no"],
                     data["address"],data["rating"],data["status"],old["supplier_id"]))
                log_audit(self.conn,"Suppliers","UPDATE",old,data,self.current_user["user_id"])
            else:
                self.conn.execute("""INSERT INTO Suppliers(supplier_name,contact_person,email,
                    ph_no,address,supplier_rating,status) VALUES(?,?,?,?,?,?,?)""",
                    (data["supplier_name"],data["contact_person"],data["email"],data["ph_no"],
                     data["address"],data["rating"],data["status"]))
                log_audit(self.conn,"Suppliers","INSERT",None,data,self.current_user["user_id"])
            self.conn.commit(); sync_table_to_excel(self.conn,"Suppliers"); self._load_suppliers()
        except sqlite3.Error as e: messagebox.showerror("Error",str(e))

    def _del_supplier(self):
        sid=self._sel(self.ts)
        if sid is None: return
        if not messagebox.askyesno("Confirm",f"Delete supplier {sid}?"): return
        try:
            old=dict(self.conn.execute("SELECT * FROM Suppliers WHERE supplier_id=?",(sid,)).fetchone())
            self.conn.execute("DELETE FROM Suppliers WHERE supplier_id=?",(sid,)); self.conn.commit()
            log_audit(self.conn,"Suppliers","DELETE",old,None,self.current_user["user_id"])
            sync_table_to_excel(self.conn,"Suppliers"); self._load_suppliers()
        except sqlite3.IntegrityError: messagebox.showerror("Error","Supplier has products. Remove products first.")

    # ══════════════ INVENTORY ═══════════════════════════════════════
    def _pg_inventory(self):
        self._clear_content(); self._set_nav("inventory"); u=self.current_user
        self._title("INVENTORY","/ stock levels — status auto-calculated")
        btns=[]
        if perm(u,"update"): btns.append(("✏  UPDATE QTY","gold",self._update_inv))
        btns.append(("↻  REFRESH","ghost",self._pg_inventory))
        self._actionbar(btns)
        self._ivf,_,_=self._filterbar(
            [("PRODUCT","text","p.product_name"),("CATEGORY","text","p.category"),
             ("QTY","text","i.qty_available"),
             ("STOCK_STATUS","combo",["All","In-Stock","Low-Stock","Critical","Out-of-Stock"]),
             ("SUPPLIER","text","s.supplier_name")],
            self._apply_inv_filter,self._pg_inventory)
        self.ti=self._mktree(("Inv_ID","Product","Category","Qty","Stock_Status","Last_Updated","Supplier"))
        self._load_inventory()

    def _apply_inv_filter(self,fvars,sc,sd):
        wheres=[]; params=[]
        allowed={"p.product_name","p.category","i.qty_available","i.stock_status","i.inventory_id","s.supplier_name"}
        for label,(v,_) in fvars.items():
            val=v.get().strip()
            if not val or val=="All": continue
            if   label=="PRODUCT":      wheres.append("LOWER(p.product_name) LIKE LOWER(?)"); params.append(f"%{val}%")
            elif label=="CATEGORY":     wheres.append("LOWER(p.category) LIKE LOWER(?)"); params.append(f"%{val}%")
            elif label=="QTY":
                try: wheres.append("i.qty_available<=?"); params.append(int(val))
                except ValueError: pass
            elif label=="STOCK_STATUS": wheres.append("i.stock_status=?"); params.append(val)
            elif label=="SUPPLIER":     wheres.append("LOWER(s.supplier_name) LIKE LOWER(?)"); params.append(f"%{val}%")
        sc=sc if sc in allowed else "i.inventory_id"; sd="DESC" if sd=="DESC" else "ASC"
        w="WHERE "+" AND ".join(wheres) if wheres else ""
        self.ti.delete(*self.ti.get_children())
        for i,r in enumerate(self.conn.execute(f"""
            SELECT i.inventory_id,p.product_name,p.category,i.qty_available,
                   i.stock_status,i.last_updated,s.supplier_name
            FROM Inventory i JOIN Products p ON i.product_id=p.product_id
            JOIN Suppliers s ON p.supplier_id=s.supplier_id {w} ORDER BY {sc} {sd}""",params)):
            self._ins(self.ti,tuple(r),i)

    def _load_inventory(self):
        self.ti.delete(*self.ti.get_children())
        for i,r in enumerate(self.conn.execute("""
            SELECT i.inventory_id,p.product_name,p.category,i.qty_available,
                   i.stock_status,i.last_updated,s.supplier_name
            FROM Inventory i JOIN Products p ON i.product_id=p.product_id
            JOIN Suppliers s ON p.supplier_id=s.supplier_id ORDER BY i.inventory_id""")):
            self._ins(self.ti,tuple(r),i)

    def _update_inv(self):
        iid=self._sel(self.ti)
        if iid is None: return
        vals=self.ti.item(self.ti.focus())["values"]; prod,old_qty=vals[1],vals[3]
        dlg=SimpleInput(self,f"Update Qty — {prod}","New Quantity:",str(old_qty),int)
        if dlg.result is None: return
        if dlg.result<0: return messagebox.showerror("Invalid","Quantity cannot be negative.")
        self.conn.execute("UPDATE Inventory SET qty_available=?,last_updated=CURRENT_TIMESTAMP WHERE inventory_id=?",(dlg.result,iid))
        self.conn.commit()
        log_audit(self.conn,"Inventory","UPDATE",
                  {"product": prod, "qty_before": old_qty},
                  {"product": prod, "qty_after": dlg.result},
                  self.current_user["user_id"])
        sync_table_to_excel(self.conn,"Inventory"); self._load_inventory()

    # ══════════════ SQL SEARCH ══════════════════════════════════════
    def _pg_search(self):
        self._clear_content(); self._set_nav("search")
        self._title("SQL SEARCH","/ query the database directly")
        if not hasattr(self,"_sql_saved"): self._sql_saved=""
        ref=tk.Frame(self.content,bg=BK3); ref.pack(fill="x",padx=36,pady=(0,6))
        tk.Label(ref,
                 text=("TABLES:  Users(user_id, username, role_id, is_active)  ·  "
                       "Roles(role_id, role_name)  ·  "
                       "Products(product_id, supplier_id, product_name, category, brand, unit_price, reorder_level, product_status)  ·  "
                       "Suppliers(supplier_id, supplier_name, contact_person, email, ph_no, supplier_rating, status)  ·  "
                       "Inventory(inventory_id, product_id, qty_available, stock_status, last_updated)  ·  "
                       "Audit_Log(audit_id, table_name, operation, user_id, modified_at)  ·  "
                       "Access_Log(log_id, user_id, action, ip_address, access_time)"),
                 font=("Consolas",8),bg=BK3,fg=WH3,padx=12,pady=8,wraplength=1100,justify="left"
                 ).pack(anchor="w")
        ql=tk.Frame(self.content,bg=BK); ql.pack(fill="x",padx=36,pady=(4,0))
        tk.Label(ql,text="SQL QUERY",font=("Segoe UI",8,"bold"),bg=BK,fg=GD).pack(side="left")
        tk.Label(ql,text="Ctrl+Enter to run",font=("Segoe UI",8),bg=BK,fg=WH3).pack(side="left",padx=12)
        border=tk.Frame(self.content,bg=GD3,padx=1,pady=1); border.pack(fill="x",padx=36,pady=(2,6))
        inner=tk.Frame(border,bg=BK4); inner.pack(fill="x")
        self._sqle=tk.Text(inner,font=("Consolas",11),bg=BK4,fg=WH,insertbackground=GD,
                            selectbackground=GD3,relief="flat",height=6,wrap="none",
                            padx=12,pady=8,undo=True)
        xsb=ttk.Scrollbar(inner,orient="horizontal",command=self._sqle.xview)
        self._sqle.configure(xscrollcommand=xsb.set)
        self._sqle.pack(fill="x"); xsb.pack(fill="x")
        if self._sql_saved: self._sqle.insert("1.0",self._sql_saved)
        self._sqle.bind("<Control-Return>",lambda e:self._run_sql())
        self._sqle.bind("<<Modified>>",self._sql_save_query)
        brow=tk.Frame(self.content,bg=BK); brow.pack(fill="x",padx=36,pady=(2,8))
        RoundedButton(brow,text="▶  RUN",command=self._run_sql,
                      w=110,h=34,bg=GD,fg=BK,hover_bg=GD2,font=("Segoe UI",10,"bold"),
                      pack_args={"side":"left","padx":(0,6)})
        RoundedButton(brow,text="✕  CLEAR",command=self._sql_clear,
                      w=110,h=34,bg=BK3,fg=WH,hover_bg=BK4,font=("Segoe UI",10,"bold"),
                      pack_args={"side":"left","padx":4})
        self._sql_status=tk.Label(brow,text="",font=("Segoe UI",9),bg=BK,fg=WH3)
        self._sql_status.pack(side="left",padx=14)
        self._sql_rowlbl=tk.Label(brow,text="",font=("Segoe UI",9,"bold"),bg=BK,fg=GD)
        self._sql_rowlbl.pack(side="left")
        rl=tk.Frame(self.content,bg=BK); rl.pack(fill="x",padx=36,pady=(0,2))
        tk.Label(rl,text="RESULTS",font=("Segoe UI",8,"bold"),bg=BK,fg=GD).pack(side="left")
        self._sql_res=tk.Frame(self.content,bg=BK)
        self._sql_res.pack(fill="both",expand=True,padx=36,pady=(0,16))

    def _sql_save_query(self,event=None):
        try: self._sql_saved=self._sqle.get("1.0","end-1c"); self._sqle.edit_modified(False)
        except Exception: pass

    def _sql_clear(self):
        self._sqle.delete("1.0","end"); self._sql_saved=""
        self._sql_status.config(text="Cleared.",fg=WH3); self._sql_rowlbl.config(text="")
        for w in self._sql_res.winfo_children(): w.destroy()

    def _run_sql(self):
        query=self._sqle.get("1.0","end").strip()
        if not query: return
        for w in self._sql_res.winfo_children(): w.destroy()
        try:
            cur=self.conn.execute(query)
            if cur.description is None:
                self.conn.commit()
                self._sql_status.config(text=f"Executed. Rows affected: {cur.rowcount}",fg=GN)
                self._sql_rowlbl.config(text=""); return
            rows=cur.fetchall(); cols=[d[0] for d in cur.description]; n=len(rows)
            self._sql_status.config(text="Query successful",fg=GN)
            self._sql_rowlbl.config(text=f"  {n} row{'s' if n!=1 else ''} returned")
            wrap=tk.Frame(self._sql_res,bg=BK); wrap.pack(fill="both",expand=True)
            vsb=ttk.Scrollbar(wrap,orient="vertical",style="W.Vertical.TScrollbar")
            hsb=ttk.Scrollbar(wrap,orient="horizontal")
            tree=ttk.Treeview(wrap,columns=cols,show="headings",style="W.Treeview",
                              selectmode="browse",yscrollcommand=vsb.set,xscrollcommand=hsb.set)
            vsb.configure(command=tree.yview); hsb.configure(command=tree.xview)
            vsb.pack(side="right",fill="y"); hsb.pack(side="bottom",fill="x")
            tree.pack(fill="both",expand=True)
            for c in cols: tree.heading(c,text=c,anchor="center"); tree.column(c,width=140,anchor="center",minwidth=60)
            tree.tag_configure("odd",background=BK3,foreground=WH)
            tree.tag_configure("even",background=BK4,foreground=WH)
            for i,row in enumerate(rows):
                tree.insert("","end",values=tuple("NULL" if v is None else str(v) for v in row),
                            tags=("odd" if i%2==0 else "even",))
        except sqlite3.Error as e:
            self._sql_status.config(text=f"Error: {e}",fg=RD)
            self._sql_rowlbl.config(text="")

    # ══════════════ LOGS ════════════════════════════════════════════
    def _pg_audit(self):
        if not perm(self.current_user,"audit"): return messagebox.showerror("Denied","No permission")
        self._clear_content(); self._set_nav("audit")
        self._title("AUDIT LOG","/ full change history")
        t=self._mktree(("ID","Table","Op","Old_Value","New_Value","User","Modified_At"))
        for i,r in enumerate(self.conn.execute("""
            SELECT a.audit_id,a.table_name,a.operation,a.old_value,a.new_value,
                   u.username,a.modified_at FROM Audit_Log a
            JOIN Users u ON a.user_id=u.user_id ORDER BY a.audit_id DESC LIMIT 500""")):
            self._ins(t,tuple(r),i)

    def _pg_access(self):
        if not perm(self.current_user,"audit"): return messagebox.showerror("Denied","No permission")
        self._clear_content(); self._set_nav("access")
        self._title("ACCESS LOG","/ login and action history")
        t=self._mktree(("ID","Username","Action","IP","Time"))
        for i,r in enumerate(self.conn.execute("""
            SELECT l.log_id,u.username,l.action,COALESCE(l.ip_address,'—'),l.access_time
            FROM Access_Log l JOIN Users u ON l.user_id=u.user_id
            ORDER BY l.log_id DESC LIMIT 500""")):
            self._ins(t,tuple(r),i)

    # ══════════════ USERS ═══════════════════════════════════════════
    def _pg_users(self):
        if not perm(self.current_user,"manage"): return messagebox.showerror("Denied","No permission")
        self._clear_content(); self._set_nav("users")
        self._title("USERS","/ access management · Director only")
        self._actionbar([("+ ADD USER","gold",self._add_user),
                         ("✏  EDIT","ghost",self._edit_user),
                         ("✕  DELETE","danger",self._del_user),
                         ("↻  REFRESH","ghost",self._pg_users)])
        self._uf,_,_=self._filterbar(
            [("USERNAME","text","u.username"),
             ("ROLE","combo",["All","Director","Manager","Employee"]),
             ("STATUS","combo",["All","Active","Inactive"])],
            self._apply_usr_filter,self._pg_users)
        self.tu=self._mktree(("ID","Username","Role","Active","Created"))
        self._load_users()

    def _apply_usr_filter(self,fvars,sc,sd):
        wheres=[]; params=[]
        allowed={"u.username","r.role_name","u.user_id","u.created_at","u.is_active"}
        for label,(v,_) in fvars.items():
            val=v.get().strip()
            if not val or val=="All": continue
            if   label=="USERNAME": wheres.append("LOWER(u.username) LIKE LOWER(?)"); params.append(f"%{val}%")
            elif label=="ROLE":     wheres.append("r.role_name=?"); params.append(val)
            elif label=="STATUS":   wheres.append("u.is_active=?"); params.append(1 if val=="Active" else 0)
        sc=sc if sc in allowed else "u.user_id"; sd="DESC" if sd=="DESC" else "ASC"
        w="WHERE "+" AND ".join(wheres) if wheres else ""
        self.tu.delete(*self.tu.get_children())
        for i,r in enumerate(self.conn.execute(f"""
            SELECT u.user_id,u.username,r.role_name,
                   CASE u.is_active WHEN 1 THEN 'Active' ELSE 'Inactive' END,u.created_at
            FROM Users u JOIN Roles r ON u.role_id=r.role_id {w} ORDER BY {sc} {sd}""",params)):
            self._ins(self.tu,tuple(r),i)

    def _load_users(self):
        self.tu.delete(*self.tu.get_children())
        for i,r in enumerate(self.conn.execute("""
            SELECT u.user_id,u.username,r.role_name,
                   CASE u.is_active WHEN 1 THEN 'Active' ELSE 'Inactive' END,u.created_at
            FROM Users u JOIN Roles r ON u.role_id=r.role_id ORDER BY u.user_id""")):
            self._ins(self.tu,tuple(r),i)

    def _add_user(self):   UserDlg(self,None,self._save_user)
    def _edit_user(self):
        uid=self._sel(self.tu)
        if uid is None: return
        row=dict(self.conn.execute(
            "SELECT u.*,r.role_name FROM Users u JOIN Roles r ON u.role_id=r.role_id WHERE u.user_id=?",(uid,)).fetchone())
        UserDlg(self,row,self._save_user)

    def _save_user(self,data,old=None):
        try:
            if old:
                if data.get("password"):
                    self.conn.execute("UPDATE Users SET username=?,password_hash=?,role_id=?,is_active=? WHERE user_id=?",
                        (data["username"],hash_password(data["password"]),data["role_id"],data["is_active"],old["user_id"]))
                else:
                    self.conn.execute("UPDATE Users SET username=?,role_id=?,is_active=? WHERE user_id=?",
                        (data["username"],data["role_id"],data["is_active"],old["user_id"]))
                log_audit(self.conn,"Users","UPDATE",
                          {"user_id":old["user_id"],"username":old["username"]},
                          {"username":data["username"],"role_id":data["role_id"]},
                          self.current_user["user_id"])
            else:
                new_uid=self.conn.execute("SELECT COALESCE(MAX(user_id),0)+1 FROM Users").fetchone()[0]
                self.conn.execute("INSERT INTO Users(user_id,username,password_hash,role_id,is_active) VALUES(?,?,?,?,?)",
                    (new_uid,data["username"],hash_password(data["password"]),int(data["role_id"]),data.get("is_active",1)))
                log_audit(self.conn,"Users","INSERT",None,
                          {"username":data["username"],"role_id":data["role_id"]},
                          self.current_user["user_id"])
            self.conn.commit(); sync_table_to_excel(self.conn,"Users"); self._load_users()
        except sqlite3.IntegrityError: messagebox.showerror("Error","Username already exists.")

    def _del_user(self):
        uid=self._sel(self.tu)
        if uid is None: return
        if uid==self.current_user["user_id"]:
            return messagebox.showerror("Error","Cannot delete your own account.")
        if not messagebox.askyesno("Confirm",f"Delete user {uid}?"): return
        old=dict(self.conn.execute("SELECT * FROM Users WHERE user_id=?",(uid,)).fetchone())
        self.conn.execute("DELETE FROM Users WHERE user_id=?",(uid,)); self.conn.commit()
        log_audit(self.conn,"Users","DELETE",old,None,self.current_user["user_id"])
        sync_table_to_excel(self.conn,"Users"); self._load_users()


# ═══════════════════════════════════════════════════════════════════
#  DIALOGS
# ═══════════════════════════════════════════════════════════════════
class _ModalDialog:
    """Safe modal — .body for widgets, .close() to dismiss. No monkey-patching."""
    def __init__(self,parent,title,w=460,h=560):
        self._top=tk.Toplevel(parent)
        self._top.title(title); self._top.configure(bg=BK)
        self._top.resizable(True,True)
        sw=self._top.winfo_screenwidth(); sh=self._top.winfo_screenheight()
        self._top.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        self._top.attributes("-topmost",True)
        self._top.lift(); self._top.focus_force()
        self._top.protocol("WM_DELETE_WINDOW",self.close)
        tk.Frame(self._top,bg=GD,height=5).pack(fill="x",side="top")
        outer=tk.Frame(self._top,bg=BK); outer.pack(fill="both",expand=True)
        canvas=tk.Canvas(outer,bg=BK,highlightthickness=0)
        vsb=ttk.Scrollbar(outer,orient="vertical",style="M.Vertical.TScrollbar",command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right",fill="y"); canvas.pack(side="left",fill="both",expand=True)
        self.body=tk.Frame(canvas,bg=BK); self.body.columnconfigure(0,weight=1)
        win=canvas.create_window((0,0),window=self.body,anchor="nw")
        def _on_body(e): canvas.configure(scrollregion=canvas.bbox("all")); canvas.itemconfig(win,width=canvas.winfo_width())
        def _on_canvas(e): canvas.itemconfig(win,width=e.width)
        self.body.bind("<Configure>",_on_body); canvas.bind("<Configure>",_on_canvas)
        def _scroll(e): canvas.yview_scroll(int(-1*(e.delta/120)),"units")
        canvas.bind("<Enter>",lambda e: canvas.bind_all("<MouseWheel>",_scroll))
        canvas.bind("<Leave>",lambda e: canvas.unbind_all("<MouseWheel>"))
    def close(self):
        try: self._top.destroy()
        except Exception: pass

def _modal(parent,title,w=460,h=560):
    return _ModalDialog(parent,title,w,h)

def _field(parent,label,row_n,show=None,combo_vals=None):
    tk.Label(parent,text=label,font=("Segoe UI",8,"bold"),
             bg=BK,fg=GD,anchor="w").grid(row=row_n*2,column=0,sticky="ew",padx=24,pady=12)
    if combo_vals is not None:
        w=ttk.Combobox(parent,values=combo_vals,state="readonly",
                       font=("Segoe UI",12))
        w.grid(row=row_n*2+1,column=0,sticky="ew",padx=24,ipady=5)
    else:
        outer=tk.Frame(parent,bg=GD3,pady=1)
        outer.grid(row=row_n*2+1,column=0,sticky="ew",padx=24)
        inner=tk.Frame(outer,bg=BK4); inner.pack(fill="x",padx=1,pady=1)
        w=tk.Entry(inner,font=("Segoe UI",12),bg=BK4,fg=WH,
                   insertbackground=GD,relief="flat",show=show or "")
        w.pack(fill="x",padx=10,ipady=8)
    return w

def _savebtn(parent,cmd,row_n):
    f=tk.Frame(parent,bg=BK); f.grid(row=row_n,column=0,sticky="ew",padx=24,pady=18)
    RoundedButton(f,text="SAVE  CHANGES",command=cmd,
                  w=380,h=44,bg=GD,fg=BK,hover_bg=GD2,radius=8,
                  font=("Segoe UI",10,"bold"),pack_args={"fill":"x"})

class ProductDlg:
    def __init__(self,parent,row_data,cb):
        self.cb=cb; self.old=row_data
        title="ADD PRODUCT" if not row_data else "EDIT PRODUCT"
        self.d=_modal(parent,title,460,570)
        b=self.d.body
        sups=parent.conn.execute("SELECT supplier_id,supplier_name FROM Suppliers WHERE status='Active'").fetchall()
        self.sm={s["supplier_name"]:s["supplier_id"] for s in sups}
        tk.Label(b,text=title,font=("Georgia",16,"bold"),bg=BK,fg=WH).grid(row=0,column=0,padx=24,pady=16,sticky="w")
        self._sup  =_field(b,"SUPPLIER *",1,combo_vals=list(self.sm.keys()))
        self._name =_field(b,"PRODUCT NAME *",2)
        self._cat  =_field(b,"CATEGORY",3)
        self._brand=_field(b,"BRAND",4)
        self._price=_field(b,"UNIT PRICE *",5)
        self._reord=_field(b,"REORDER LEVEL",6)
        self._stat =_field(b,"STATUS",7,combo_vals=["Active","Discontinued"])
        self._stat.set("Active")
        if row_data:
            sup=parent.conn.execute("SELECT supplier_name FROM Suppliers WHERE supplier_id=?",(row_data["supplier_id"],)).fetchone()
            if sup: self._sup.set(sup["supplier_name"])
            self._name.insert(0,row_data["product_name"] or "")
            self._cat.insert(0,row_data["category"] or "")
            self._brand.insert(0,row_data["brand"] or "")
            self._price.insert(0,str(row_data["unit_price"]))
            self._reord.insert(0,str(row_data["reorder_level"]))
            self._stat.set(row_data["product_status"] or "Active")
        _savebtn(b,self._save,16)

    def _save(self):
        if self._sup.get() not in self.sm: return messagebox.showerror("Invalid","Select a supplier.")
        if not self._name.get().strip(): return messagebox.showerror("Invalid","Product name required.")
        try: price=float(self._price.get())
        except: return messagebox.showerror("Invalid","Price must be a number.")
        self.cb({"supplier_id":self.sm[self._sup.get()],"product_name":self._name.get().strip(),
                 "category":self._cat.get().strip() or None,"brand":self._brand.get().strip() or None,
                 "unit_price":price,"reorder_level":int(self._reord.get() or 10),
                 "expiry_date":None,"product_status":self._stat.get()},self.old)
        self.d.close()

class SupplierDlg:
    def __init__(self,parent,row_data,cb):
        self.cb=cb; self.old=row_data
        title="ADD SUPPLIER" if not row_data else "EDIT SUPPLIER"
        self.d=_modal(parent,title,460,560)
        b=self.d.body
        tk.Label(b,text=title,font=("Georgia",16,"bold"),bg=BK,fg=WH).grid(row=0,column=0,padx=24,pady=16,sticky="w")
        self._nm     =_field(b,"SUPPLIER NAME *",1)
        self._contact=_field(b,"CONTACT PERSON",2)
        self._email  =_field(b,"EMAIL",3)
        self._phone  =_field(b,"PHONE",4)
        self._rating =_field(b,"RATING (0–5)",5)
        self._stat   =_field(b,"STATUS",6,combo_vals=["Active","Inactive","Suspended"])
        self._stat.set("Active")
        if row_data:
            self._nm.insert(0,row_data.get("supplier_name","") or "")
            self._contact.insert(0,row_data.get("contact_person","") or "")
            self._email.insert(0,row_data.get("email","") or "")
            self._phone.insert(0,row_data.get("ph_no","") or "")
            self._rating.insert(0,str(row_data.get("supplier_rating","") or ""))
            self._stat.set(row_data.get("status","Active"))
        _savebtn(b,self._save,14)

    def _save(self):
        if not self._nm.get().strip(): return messagebox.showerror("Invalid","Supplier name required.")
        rt=None
        if self._rating.get().strip():
            try:
                rt=float(self._rating.get())
                if not (0<=rt<=5): return messagebox.showerror("Invalid","Rating must be 0–5.")
            except: return messagebox.showerror("Invalid","Rating must be a number.")
        self.cb({"supplier_name":self._nm.get().strip(),"contact_person":self._contact.get().strip() or None,
                 "email":self._email.get().strip(),"ph_no":self._phone.get().strip(),
                 "address":None,"rating":rt,"status":self._stat.get()},self.old)
        self.d.close()

class UserDlg:
    def __init__(self,parent,row_data,cb):
        self.cb=cb; self.old=row_data
        title="ADD USER" if not row_data else "EDIT USER"
        self.d=_modal(parent,title,460,450)
        b=self.d.body
        is_dir=(parent.current_user and parent.current_user.get("role_name")=="Director")
        roles=parent.conn.execute("SELECT role_id,role_name FROM Roles ORDER BY role_id").fetchall()
        self.rm={r["role_name"]:r["role_id"] for r in roles}
        tk.Label(b,text=title,font=("Georgia",16,"bold"),bg=BK,fg=WH).grid(row=0,column=0,padx=24,pady=16,sticky="w")
        self._user=_field(b,"USERNAME *",1)
        self._pass=_field(b,"PASSWORD (BLANK = KEEP)" if row_data else "PASSWORD *",2,show="" if is_dir else "●")
        self._role=_field(b,"ROLE *",3,combo_vals=list(self.rm.keys()))
        self._act =_field(b,"STATUS",4,combo_vals=["Active","Inactive"])
        self._act.set("Active")
        if row_data:
            self._user.insert(0,row_data["username"])
            self._role.set(row_data.get("role_name",""))
            self._act.set("Active" if row_data.get("is_active",1) else "Inactive")
        _savebtn(b,self._save,10)

    def _save(self):
        u=self._user.get().strip(); p=self._pass.get(); r=self._role.get()
        if not u: return messagebox.showerror("Invalid","Username required.")
        if not self.old and not p: return messagebox.showerror("Invalid","Password required.")
        if r not in self.rm: return messagebox.showerror("Invalid","Select a role.")
        self.cb({"username":u,"password":p.strip(),"role_id":int(self.rm[r]),
                 "is_active":1 if self._act.get()=="Active" else 0},self.old)
        self.d.close()

class SimpleInput(tk.Toplevel):
    def __init__(self,parent,title,label,initial="",cast=str):
        super().__init__(parent); self.title(title); self.configure(bg=BK)
        self.resizable(False,False)
        self.update_idletasks()
        sw=self.winfo_screenwidth(); sh=self.winfo_screenheight()
        w2,h2=self.winfo_reqwidth() or 400,self.winfo_reqheight() or 250
        self.geometry(f"+{(sw-w2)//2}+{(sh-h2)//2}")
        self.attributes("-topmost",True)
        self.transient(parent); self.lift(); self.focus_force()
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.grab_set()
        self.result=None; self._cast=cast
        tk.Frame(self,bg=GD,height=5).pack(fill="x")
        tk.Label(self,text=title,font=("Georgia",14,"bold"),bg=BK,fg=WH,pady=14).pack(padx=28)
        tk.Label(self,text=label,font=("Segoe UI",8,"bold"),bg=BK,fg=GD).pack(padx=28,anchor="w")
        of=tk.Frame(self,bg=GD3,pady=1); of.pack(padx=28,fill="x",pady=16)
        inf=tk.Frame(of,bg=BK4); inf.pack(fill="x",padx=1,pady=1)
        self.e=tk.Entry(inf,font=("Segoe UI",14),bg=BK4,fg=WH,insertbackground=GD,relief="flat")
        self.e.pack(fill="x",padx=10,ipady=10)
        self.e.insert(0,initial); self.e.select_range(0,"end"); self.e.focus()
        self.e.bind("<Return>",lambda _:self._ok())
        cf2=tk.Frame(self,bg=BK); cf2.pack(padx=28,fill="x",pady=20)
        RoundedButton(cf2,text="CONFIRM",command=self._ok,
                      w=360,h=44,bg=GD,fg=BK,hover_bg=GD2,radius=8,
                      font=("Segoe UI",10,"bold"),pack_args={"fill":"x"})
        self.wait_window(self)

    def _ok(self):
        try: self.result=self._cast(self.e.get()); self.destroy()
        except: messagebox.showerror("Invalid",f"Enter a valid {self._cast.__name__}.")

# ── Entry point ───────────────────────────────────────────────────

def _renumber_users():
    """Renumber user_ids to start from 1 with no gaps."""
    conn=get_conn()
    rows=conn.execute("SELECT user_id FROM Users ORDER BY user_id").fetchall()
    if not rows or rows[0][0]==1:
        conn.close(); return
    mapping=[(r[0],i+1) for i,r in enumerate(rows)]
    for old_id,_ in mapping:
        conn.execute("UPDATE Users SET user_id=? WHERE user_id=?",(old_id+100000,old_id))
    for old_id,new_id in mapping:
        conn.execute("UPDATE Users SET user_id=? WHERE user_id=?",(new_id,old_id+100000))
    conn.commit(); conn.close()

if __name__=="__main__":
    init_db(); load_excel_to_db(); _renumber_users()
    conn=get_conn()
    if os.path.exists(EXCEL_FILE): sync_all_to_excel(conn)
    conn.close()
    App().mainloop()
