"""V-CORE - offline-first Windows desktop application."""
from __future__ import annotations
import os, sys, sqlite3, shutil, hashlib, hmac, secrets, calendar, csv, json, subprocess, platform, base64, io
from pathlib import Path
from datetime import date, datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

APP_NAME = "V-CORE"
BASE = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "HiringLedgerPro"
FILES = BASE / "files"
RESUMES = FILES / "resumes"
PHOTOS = FILES / "photos"
DB = BASE / "hiring_ledger.db"
BASE.mkdir(parents=True, exist_ok=True); RESUMES.mkdir(parents=True, exist_ok=True); PHOTOS.mkdir(parents=True, exist_ok=True)

STANDARD = [
 ("NO","number"),("BADGE","text"),("NAME","text"),("PASSPORT","text"),
 ("NAT","text"),("AGENT","text"),("COMPANY","text"),("E-VISA STATUS","text"),
 ("STATUS","text"),("PAYMENT","number"),("COMP","number"),("WORK STATUS","text"),
 ("JOINING DATE","date")
]
def connect():
    c=sqlite3.connect(DB); c.row_factory=sqlite3.Row
    c.execute("PRAGMA foreign_keys=ON")
    c.executescript("""
    CREATE TABLE IF NOT EXISTS workers(id INTEGER PRIMARY KEY, archived INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS fields(id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL, kind TEXT NOT NULL, visible INTEGER NOT NULL DEFAULT 1, position INTEGER NOT NULL, standard INTEGER NOT NULL DEFAULT 0, choices TEXT DEFAULT '', archived INTEGER NOT NULL DEFAULT 0);
    CREATE TABLE IF NOT EXISTS values_store(worker_id INTEGER NOT NULL REFERENCES workers(id) ON DELETE CASCADE, field_id INTEGER NOT NULL REFERENCES fields(id), value TEXT, PRIMARY KEY(worker_id,field_id));
    CREATE TABLE IF NOT EXISTS agents(name TEXT PRIMARY KEY, active INTEGER NOT NULL DEFAULT 1, nationality TEXT NOT NULL DEFAULT '', contact_numbers TEXT NOT NULL DEFAULT '[]');
    CREATE TABLE IF NOT EXISTS resumes(id INTEGER PRIMARY KEY, worker_id INTEGER REFERENCES workers(id), filename TEXT NOT NULL, stored_path TEXT NOT NULL, passport TEXT, name TEXT, badge TEXT, nationality TEXT, uploaded_at TEXT NOT NULL, archived INTEGER NOT NULL DEFAULT 0);
    CREATE TABLE IF NOT EXISTS photos(worker_id INTEGER PRIMARY KEY REFERENCES workers(id) ON DELETE CASCADE, path TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS worker_travel(worker_id INTEGER PRIMARY KEY REFERENCES workers(id) ON DELETE CASCADE, arrival_date TEXT NOT NULL DEFAULT '', ticket_datetime TEXT NOT NULL DEFAULT '', airport_name TEXT NOT NULL DEFAULT '', ticket_path TEXT NOT NULL DEFAULT '', ticket_filename TEXT NOT NULL DEFAULT '');
    CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY,value TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY, at TEXT NOT NULL, action TEXT NOT NULL, detail TEXT NOT NULL);
    """)
    agent_columns={row["name"] for row in c.execute("PRAGMA table_info(agents)").fetchall()}
    if "agency_name" not in agent_columns: c.execute("ALTER TABLE agents ADD COLUMN agency_name TEXT NOT NULL DEFAULT ''")
    if "nationality" not in agent_columns: c.execute("ALTER TABLE agents ADD COLUMN nationality TEXT NOT NULL DEFAULT ''")
    if "contact_numbers" not in agent_columns: c.execute("ALTER TABLE agents ADD COLUMN contact_numbers TEXT NOT NULL DEFAULT '[]'")
    if not c.execute("SELECT 1 FROM fields LIMIT 1").fetchone():
        for i,(n,k) in enumerate(STANDARD): c.execute("INSERT INTO fields(name,kind,position,standard) VALUES(?,?,?,1)",(n,k,i))
    # Startup migrations must never delete existing worker or related data.
    c.commit(); return c
def field_rows(c, visible=False):
    q="SELECT * FROM fields WHERE archived=0"+(" AND visible=1" if visible else "")+" ORDER BY position,id"
    return c.execute(q).fetchall()
def getv(c,wid,fid):
    r=c.execute("SELECT value FROM values_store WHERE worker_id=? AND field_id=?",(wid,fid)).fetchone()
    return r["value"] if r else ""
def setv(c,wid,fid,val):
    c.execute("INSERT INTO values_store(worker_id,field_id,value) VALUES(?,?,?) ON CONFLICT(worker_id,field_id) DO UPDATE SET value=excluded.value",(wid,fid,str(val)))
def add_audit(c,action,detail):
    c.execute("INSERT INTO audit(at,action,detail) VALUES(?,?,?)",(datetime.now().isoformat(timespec="seconds"),action,detail))
def plus_months(d,months=6):
    m=d.month-1+months; y=d.year+m//12; m=m%12+1
    return date(y,m,min(d.day,calendar.monthrange(y,m)[1]))
def counters(join):
    try:
        d=date.fromisoformat(join.strip()); target=plus_months(d); today=date.today()
        return target.isoformat(),str(max(0,(target-today).days)),str((today-d).days)
    except Exception: return "","",""
def password_hash(pw,salt=None):
    salt=salt or secrets.token_bytes(16)
    return salt.hex()+":"+hashlib.pbkdf2_hmac("sha256",pw.encode(),salt,310000).hex()
def verify_password(pw,stored):
    try:
        s,h=stored.split(":"); return hmac.compare_digest(hashlib.pbkdf2_hmac("sha256",pw.encode(),bytes.fromhex(s),310000).hex(),h)
    except Exception: return False

class PageStack(ttk.Frame):
    """A page container with no tab bar; pages are selected by the app navigation."""
    def __init__(self, master, **kwargs):
        super().__init__(master, **kwargs)
        self._pages=[]
        self._current=None

    def add(self, page, text=None):
        if page not in self._pages:
            self._pages.append(page)
        page.pack_forget()

    def select(self, page=None):
        if page is None:
            return str(self._current) if self._current is not None else ""
        if isinstance(page, str):
            page=self.nametowidget(page)
        if page not in self._pages:
            return ""
        for item in self._pages:
            item.pack_forget()
        self._current=page
        page.pack(fill="both", expand=True)
        self.event_generate("<<NotebookTabChanged>>", when="tail")
        return str(page)

    def nametowidget(self, name):
        for page in self._pages:
            if str(page)==str(name):
                return page
        return super().nametowidget(name)


class App(tk.Tk):
    def __init__(self):
        super().__init__(); self.title(APP_NAME); self.geometry("1450x850"); self.minsize(1050,650)
        self.configure(bg="#000000"); self.c=connect(); self.admin=False; self.current_view="ALL"; self.selected_id=None; self.undo_stack=[]; self.entry_undo_history={}
        self.colors={"navy":"#000000","navy2":"#000000","teal":"#242424","bg":"#000000","panel":"#000000","ink":"#FFFFFF","muted":"#FFFFFF","line":"#333333","soft":"#202020"}
        self.style=ttk.Style(self); self.style.theme_use("clam")
        self.style.configure(".",font=("Segoe UI",10),background=self.colors["bg"],foreground=self.colors["ink"])
        self.style.configure("TFrame",background=self.colors["bg"])
        self.style.configure("TLabel",background=self.colors["bg"],foreground=self.colors["ink"],font=("Segoe UI",10))
        self.style.configure("TButton",font=("Segoe UI Semibold",9),padding=(12,8),background="#242424",foreground="#FFFFFF",borderwidth=0)
        self.style.map("TButton",background=[("active","#3A3A3A"),("pressed","#505050")],foreground=[("active","#FFFFFF"),("pressed","#FFFFFF")])
        self.style.configure("Accent.TButton",background="#242424",foreground="#FFFFFF")
        self.style.map("Accent.TButton",background=[("active","#3A3A3A"),("pressed","#505050")],foreground=[("active","#FFFFFF"),("pressed","#FFFFFF")])
        self.style.configure("Treeview",background="#080808",foreground="#FFFFFF",fieldbackground="#080808",rowheight=40,font=("Arial",10),borderwidth=1,relief="solid")
        self.style.configure("Treeview.Heading",background="#292929",foreground="#FFFFFF",font=("Arial",11,"bold"),padding=(10,13),relief="raised",borderwidth=1)
        self.style.map("Treeview",background=[("selected","#444444")],foreground=[("selected","#FFFFFF")])
        # Remove the Notebook tab strip completely. All navigation is handled
        # by the single custom navigation row above the page content.
        self.style.layout("TNotebook",[("Notebook.client",{"sticky":"nswe"})])
        self.style.configure("TNotebook",background=self.colors["bg"],borderwidth=0,tabmargins=0)
        self.protocol("WM_DELETE_WINDOW",self.destroy)
        self.bind_all("<Control-z>", self.handle_undo)
        self.bind_all("<Control-Z>", self.handle_undo)
        self.bind_all("<Control-c>", self.handle_copy)
        self.bind_all("<Control-C>", self.handle_copy)
        self.bind_all("<KeyPress>", self.track_entry_before, add="+")
        self.bind_all("<KeyRelease>", self.track_entry_state, add="+")
        self.header=tk.Frame(self,bg="#000000",height=116); self.header.pack(fill="x",padx=26); self.header.pack_propagate(False)
        self.logo_image=None
        try:
            from PIL import Image, ImageTk
            from vcore_logo import VCORE_LOGO_B64
            logo=Image.open(io.BytesIO(base64.b64decode(VCORE_LOGO_B64))).convert("RGB")
            logo.thumbnail((250,110),Image.Resampling.LANCZOS)
            self.logo_image=ImageTk.PhotoImage(logo)
            tk.Label(self.header,image=self.logo_image,bg="#000000",bd=0).pack(side="left",anchor="w")
        except Exception:
            tk.Label(self.header,text="V-CORE",bg="#000000",fg="#FFFFFF",font=("Segoe UI",25,"bold")).pack(side="left",anchor="w")
        right=tk.Frame(self.header,bg="#000000"); right.pack(side="right",fill="y")
        searchrow=tk.Frame(right,bg="#000000"); searchrow.pack(anchor="e",pady=(29,0))
        self.global_search_var=tk.StringVar()
        search=tk.Entry(searchrow,textvariable=self.global_search_var,bg="#FFFFFF",fg="#000000",insertbackground="#000000",relief="solid",bd=1,font=("Segoe UI",11),width=32)
        search.pack(side="left",ipady=8,padx=(0,9))
        search.insert(0,"Search name / badge / passport...")
        search.bind("<FocusIn>",lambda e: search.delete(0,"end") if search.get()=="Search name / badge / passport..." else None)
        search.bind("<Return>",lambda e:self.run_global_search())
        tk.Button(searchrow,text="SEARCH",command=self.run_global_search,bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",activeforeground="#FFFFFF",relief="flat",font=("Segoe UI Semibold",9),padx=11,pady=8,cursor="hand2").pack(side="left",padx=(0,9))
        tk.Button(searchrow,text="ADMIN",command=self.admin_login,bg="#202020",fg="#FFFFFF",activebackground="#3A3A3A",activeforeground="#FFFFFF",relief="flat",font=("Segoe UI Semibold",9),padx=13,pady=8,cursor="hand2").pack(side="left")
        tk.Frame(self,bg="#444444",height=1).pack(fill="x",padx=26)
        self.nav=tk.Frame(self,bg="#000000"); self.nav.pack(fill="x",padx=26,pady=(14,10))
        # Shared section heading occupies the former blank options row.
        # It updates whenever any section is opened.
        self.section_title_bar=tk.Frame(self,bg="#000000",height=82)
        self.section_title_bar.pack(fill="x",padx=26)
        self.section_title_bar.pack_propagate(False)
        self.section_title_label=tk.Label(self.section_title_bar,text="DASHBOARD",bg="#000000",fg="#FFFFFF",font=("Segoe UI",17,"bold"),anchor="w")
        self.section_title_label.pack(fill="both",expand=True,padx=4,pady=8)
        # Use a plain page stack instead of ttk.Notebook so no secondary
        # agent/options tab strip can appear under the main navigation.
        self.nb=PageStack(self); self.nb.pack(fill="both",expand=True,padx=26,pady=(0,18))
        self.pages={}
        self.sync_agent_directory()
        self.build_dashboard_page()
        self.build_ledger_page("CORE")
        self.build_ledger_page("ALL")
        for a in self.c.execute("SELECT name FROM agents WHERE active=1 ORDER BY name").fetchall(): self.build_ledger_page(a["name"])
        self.build_resume_page(); self.build_countdown_page(); self.build_admin_page(); self.build_payment_page()
        self.nb.bind("<<NotebookTabChanged>>",self.tab_changed)
        self.build_navigation()
        self.refresh_all()
        self.show_page("DASHBOARD")
    def build_navigation(self):
        for child in self.nav.winfo_children(): child.destroy()
        def nav_button(label,target):
            command=self.edit_worker if target=="__EDIT_SELECTED_WORKER__" else lambda n=target:self.show_page(n)
            tk.Button(self.nav,text=label,command=command,bg="#000000",fg="#FFFFFF",activebackground="#292929",activeforeground="#FFFFFF",relief="solid",bd=1,font=("Segoe UI Semibold",9),padx=14,pady=9,cursor="hand2").pack(side="left",padx=(0,7))
        nav_button("DASHBOARD","DASHBOARD")
        nav_button("CORE","CORE")
        agents=tk.Menubutton(self.nav,text="AGENTS  ▾",bg="#000000",fg="#FFFFFF",activebackground="#292929",activeforeground="#FFFFFF",relief="solid",bd=1,font=("Segoe UI Semibold",9),padx=14,pady=9,cursor="hand2")
        menu=tk.Menu(agents,tearoff=0,bg="#171717",fg="#FFFFFF",activebackground="#3A3A3A",activeforeground="#FFFFFF")
        menu.add_command(label="ADD",command=self.add_agent)
        menu.add_separator()
        for row in self.c.execute("SELECT name FROM agents WHERE active=1 ORDER BY name").fetchall():
            name=row["name"]; menu.add_command(label=name,command=lambda n=name:self.show_page(n))
        agents.configure(menu=menu); agents.pack(side="left",padx=(0,7))
        tk.Button(self.nav,text="+ ADD",command=self.add_worker,bg="#000000",fg="#FFFFFF",activebackground="#292929",activeforeground="#FFFFFF",relief="solid",bd=1,font=("Segoe UI Semibold",9),padx=14,pady=9,cursor="hand2").pack(side="left",padx=(0,7))
        nav_button("EDIT","__EDIT_SELECTED_WORKER__")
        more=tk.Menubutton(self.nav,text="MORE  ▾",bg="#000000",fg="#FFFFFF",activebackground="#292929",activeforeground="#FFFFFF",relief="solid",bd=1,font=("Segoe UI Semibold",9),padx=14,pady=9,cursor="hand2")
        more_menu=tk.Menu(more,tearoff=0,bg="#171717",fg="#FFFFFF",activebackground="#3A3A3A",activeforeground="#FFFFFF")
        more_menu.add_command(label="IMPORT",command=self.import_excel)
        more_menu.add_command(label="EXPORT",command=self.export_csv)
        more_menu.add_command(label="ARCHIVE",command=self.archive_worker)
        more.configure(menu=more_menu); more.pack(side="left",padx=(0,7))

    def show_page(self,name):
        page=self.pages.get(name)
        if page is None:return
        self.nb.select(page)
        self.current_view=name
        titles={
            "DASHBOARD":"DASHBOARD",
            "CORE":"CORE",
            "ALL":"ALL WORKERS",
            "RESUME LIBRARY":"RESUMES",
            "SIX-MONTH COUNTDOWN":"COUNTDOWN",
            "ADMIN SETTINGS":"ADMIN",
            "PAYMENT DETAILS":"PAYMENT DETAILS"
        }
        title=titles.get(name, f"{name} / WORKERS")
        self.section_title_label.configure(text=title)

    def build_dashboard_page(self):
        f=ttk.Frame(self.nb); self.nb.add(f,text="DASHBOARD"); self.pages["DASHBOARD"]=f
        top=ttk.Frame(f); top.pack(fill="x",padx=8,pady=(0,8))
        ttk.Label(top,text="UPCOMING WORKER ARRIVALS",font=("Segoe UI",12,"bold")).pack(side="left")
        ttk.Button(top,text="OPEN SELECTED TICKET",command=self.open_dashboard_ticket).pack(side="right")
        self.arrival_tree=ttk.Treeview(f,columns=("name","badge","arrival","flight","airport","ticket"),show="headings")
        for key,label,width in (("name","WORKER NAME",220),("badge","BADGE",110),("arrival","ARRIVAL DATE",130),("flight","FLIGHT DATE & TIME",170),("airport","AIRPORT",190),("ticket","TICKET",220)):
            self.arrival_tree.heading(key,text=label); self.arrival_tree.column(key,width=width,anchor="w")
        self.arrival_tree.pack(fill="both",expand=True,padx=8,pady=8)
        self.arrival_tree.bind("<Double-1>",lambda e:self.open_dashboard_ticket())
        self.refresh_dashboard()

    def refresh_dashboard(self):
        if not hasattr(self,"arrival_tree"): return
        self.arrival_tree.delete(*self.arrival_tree.get_children())
        fields={f["name"]:f["id"] for f in field_rows(self.c)}
        rows=self.c.execute("SELECT w.id FROM workers w JOIN worker_travel t ON t.worker_id=w.id WHERE w.archived=0 ORDER BY CASE WHEN t.arrival_date='' THEN 1 ELSE 0 END,t.arrival_date,w.id").fetchall()
        for row in rows:
            wid=row["id"]; t=self.c.execute("SELECT * FROM worker_travel WHERE worker_id=?",(wid,)).fetchone()
            self.arrival_tree.insert("","end",iid=str(wid),values=(getv(self.c,wid,fields.get("NAME",-1)),getv(self.c,wid,fields.get("BADGE",-1)),t["arrival_date"],t["ticket_datetime"],t["airport_name"],t["ticket_filename"] or ("Attached" if t["ticket_path"] else "Not attached")))
    def open_dashboard_ticket(self):
        selected=self.arrival_tree.selection() if hasattr(self,"arrival_tree") else ()
        if not selected:
            messagebox.showinfo("Select worker","Select an arrival row first.",parent=self); return
        row=self.c.execute("SELECT ticket_path FROM worker_travel WHERE worker_id=?",(int(selected[0]),)).fetchone()
        path=Path(row["ticket_path"]) if row and row["ticket_path"] else None
        if not path or not path.exists():
            messagebox.showwarning("Ticket unavailable","No ticket file is attached to this worker.",parent=self); return
        try:
            if sys.platform=="win32": os.startfile(str(path))
            elif sys.platform=="darwin": subprocess.Popen(["open",str(path)])
            else: subprocess.Popen(["xdg-open",str(path)])
        except Exception as exc: messagebox.showerror("Cannot open ticket",str(exc),parent=self)

    def run_global_search(self):
        query=self.global_search_var.get().strip()
        if query=="Search name / badge / passport...": query=""
        self.show_page("ALL")
        var=self.pages.get("ALL_search")
        if var is not None:
            var.set(query)
            self.refresh_page("ALL")

    def build_payment_page(self):
        f=ttk.Frame(self.nb); self.nb.add(f,text="PAYMENT DETAILS"); self.pages["PAYMENT DETAILS"]=f
        header=tk.Frame(f,bg=self.colors["bg"]); header.pack(fill="x",pady=(0,8))
        ttk.Button(header,text="BACK TO DASHBOARD",command=lambda:self.show_page("DASHBOARD")).pack(side="right")
        self.payment_tree=ttk.Treeview(f,columns=("name","badge","company","payment","comp"),show="headings")
        for key,label,width in (("name","WORKER NAME",240),("badge","BADGE",140),("company","COMPANY",180),("payment","PAYMENT ($)",160),("comp","COMPENSATION ($)",180)):
            self.payment_tree.heading(key,text=label); self.payment_tree.column(key,width=width,anchor="w")
        self.payment_tree.pack(fill="both",expand=True,padx=4,pady=8)
        self.refresh_payment_details()

    def refresh_payment_details(self):
        if not hasattr(self,"payment_tree"): return
        tree=self.payment_tree; tree.delete(*tree.get_children())
        fields=field_rows(self.c); by={f["name"]:f["id"] for f in fields}
        for row in self.c.execute("SELECT id FROM workers WHERE archived=0 ORDER BY id"):
            wid=row["id"]
            name=getv(self.c,wid,by.get("NAME",-1)); badge=getv(self.c,wid,by.get("BADGE",-1))
            company=getv(self.c,wid,by.get("COMPANY",-1))
            payment=getv(self.c,wid,by.get("PAYMENT",-1)).strip(); comp=getv(self.c,wid,by.get("COMP",-1)).strip()
            def dollars(value):
                if not value:return "—"
                return value if value.startswith("$") else "$"+value
            tree.insert("","end",iid=str(wid),values=(name,badge,company,dollars(payment),dollars(comp)))

    def open_payment_details(self):
        row=self.c.execute("SELECT value FROM settings WHERE key='admin_hash'").fetchone()
        if not row:
            messagebox.showwarning("Password required","Set an administrator password in ADMIN before opening Payment Details.",parent=self)
            self.admin_login(); return
        pw=simpledialog.askstring("Payment Details","Enter administrator password to view payment details:",show="*",parent=self)
        if pw is None:return
        if not verify_password(pw,row["value"]):
            messagebox.showerror("Access denied","Incorrect password. Payment details remain locked.",parent=self); return
        self.refresh_payment_details(); self.show_page("PAYMENT DETAILS")

    def build_ledger_page(self,name):
        f=ttk.Frame(self.nb); self.nb.add(f,text=name); self.pages[name]=f
        # Section heading is displayed in the shared heading bar above.
        cards=tk.Frame(f,bg=self.colors["bg"]); cards.pack(fill="x",pady=(0,16))
        self.pages[name+"_cards"]=cards
        tk.Frame(f,bg="#444444",height=1).pack(fill="x",pady=(0,18))
        var=tk.StringVar()
        tablewrap=tk.Frame(f,bg=self.colors["panel"],highlightbackground="#666666",highlightthickness=1,bd=0); tablewrap.pack(fill="both",expand=True,padx=0,pady=0)
        tree=ttk.Treeview(tablewrap,show="headings",selectmode="extended")
        y=ttk.Scrollbar(tablewrap,orient="vertical",command=tree.yview); x=ttk.Scrollbar(tablewrap,orient="horizontal",command=tree.xview)
        tree.configure(yscrollcommand=y.set,xscrollcommand=x.set)
        tree.pack(fill="both",expand=True,padx=0,pady=0,side="left")
        y.pack(side="right",fill="y",padx=0,pady=0)
        x.pack(side="bottom",fill="x",padx=0,pady=0)
        tree.bind("<<TreeviewSelect>>",lambda e,n=name:self.select_worker(n))
        tree.bind("<Double-1>", self.copy_tree_cell)
        toolbar=tk.Frame(f,bg=self.colors["bg"]); toolbar.pack(fill="x",pady=(0,8))
        tk.Button(toolbar,text="DELETE SELECTED",command=lambda n=name:self.delete_selected_workers(n),bg="#6A2020",fg="#FFFFFF",activebackground="#8B3030",relief="solid",bd=1,font=("Segoe UI Semibold",9),padx=12,pady=7).pack(side="left",padx=(0,7))
        tk.Button(toolbar,text="COPY SELECTED ROWS",command=lambda n=name:self.copy_selected_rows(n),bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",relief="solid",bd=1,font=("Segoe UI Semibold",9),padx=12,pady=7).pack(side="left")
        self.pages[name+"_tree"]=tree; self.pages[name+"_search"]=var
        self.refresh_summary_cards(name)
    def refresh_summary_cards(self,name):
        cards=self.pages.get(name+"_cards")
        if not cards:return
        for w in cards.winfo_children():w.destroy()
        fs=field_rows(self.c); by={f["name"]:f["id"] for f in fs}
        total=0; active=0; approaching=0
        for r in self.c.execute("SELECT id FROM workers WHERE archived=0"):
            wid=r["id"]; agent=getv(self.c,wid,by.get("AGENT",-1))
            if name!="ALL" and agent.casefold()!=name.casefold():continue
            total+=1
            left=counters(getv(self.c,wid,by.get("JOINING DATE",-1)))[1]
            if left!="":
                if int(left)>0:active+=1
                if 0<int(left)<=30:approaching+=1
        metrics=[("TOTAL WORKERS",str(total)),("IN SERVICE",str(active)),("6-MONTH MILESTONE",str(approaching).zfill(2))]
        for i,(label,value) in enumerate(metrics):
            card=tk.Frame(cards,bg=self.colors["panel"],highlightbackground="#444444",highlightthickness=1,height=78)
            card.pack(side="left",fill="both",expand=True,padx=(0,10 if i<2 else 0)); card.pack_propagate(False)
            tk.Label(card,text=label,bg="#000000",fg="#FFFFFF",font=("Segoe UI",8)).pack(anchor="w",padx=11,pady=(9,2))
            tk.Label(card,text=value,bg="#000000",fg="#FFFFFF",font=("Segoe UI",18,"bold")).pack(anchor="w",padx=11)
    def tab_changed(self,_=None):
        page=self.nb.nametowidget(self.nb.select())
        for n,p in self.pages.items():
            if p==page and isinstance(n,str) and not n.endswith(("_tree","_search")): self.current_view=n; break
    def refresh_page(self,name):
        tree=self.pages[name+"_tree"]
        fields=field_rows(self.c)
        by_name={f["name"]:f for f in fields}
        # Compact worker table: PPT NO is the passport number.
        columns=[
            ("sl","SL",None,65),
            ("badge","BADGE","BADGE",120),
            ("name","NAME","NAME",240),
            ("ppt_no","PPT NO","PASSPORT",180),
            ("nat","NAT","NAT",130),
            ("cat","CAT","CATEGORY",130),
            ("agent","AGENT","AGENT",190),
        ]
        tree["columns"]=[item[0] for item in columns]
        tree.tag_configure("row_even",background="#111111",foreground="#FFFFFF")
        tree.tag_configure("row_odd",background="#202020",foreground="#FFFFFF")
        tree.tag_configure("duplicate",background="#8B3030",foreground="#FFFFFF")
        for key,label,field_name,width in columns:
            tree.heading(key,text=label,anchor="center")
            tree.column(key,width=width,minwidth=65 if key=="sl" else 110,anchor="center",stretch=True)
        tree.delete(*tree.get_children())
        term=self.pages[name+"_search"].get().strip().casefold()
        all_ids=[row["id"] for row in self.c.execute(
            "SELECT id FROM workers WHERE archived=0 ORDER BY id"
        ).fetchall()]
        key_counts={"PASSPORT":{},"BADGE":{}}
        key_ids={}
        for candidate in all_ids:
            for key_name in ("PASSPORT","BADGE"):
                field=by_name.get(key_name)
                value=getv(self.c,candidate,field["id"]).strip().casefold() if field else ""
                if value:
                    key_counts[key_name][value]=key_counts[key_name].get(value,0)+1
                    key_ids.setdefault(candidate,set()).add((key_name,value))
        serial=0
        for wid in all_ids:
            values_by_name={field["name"]:getv(self.c,wid,field["id"]) for field in fields}
            agent=values_by_name.get("AGENT","")
            if name not in ("ALL","CORE") and agent.casefold()!=name.casefold():
                continue
            if term and term not in " ".join(values_by_name.values()).casefold():
                continue
            serial+=1
            # Explicit string serial avoids a blank first SL cell in some Tk builds.
            values=[str(serial)]
            for key,label,field_name,width in columns[1:]:
                values.append(str(values_by_name.get(field_name,"") or "") if field_name else "")
            is_duplicate=any(key_counts[k].get(v,0)>1 for k,v in key_ids.get(wid,set()))
            row_tag="row_even" if serial%2==0 else "row_odd"
            tree.insert("","end",iid=str(wid),values=values,
                        tags=("duplicate",) if is_duplicate else (row_tag,))
        self.refresh_summary_cards(name)
    def refresh_all(self):
        # self.pages also stores auxiliary widgets such as *_cards, *_tree and
        # *_search. Refresh only actual ledger pages with their paired widgets.
        ledger_pages = [
            n for n, page in self.pages.items()
            if not n.endswith(("_cards", "_tree", "_search"))
            and n + "_tree" in self.pages
            and n + "_search" in self.pages
        ]
        for name in ledger_pages:
            self.refresh_page(name)
        if hasattr(self,"resume_tree"): self.search_resumes()
        if hasattr(self,"count_tree"): self.refresh_countdown()
        if hasattr(self,"payment_tree"): self.refresh_payment_details()
        if hasattr(self,"arrival_tree"): self.refresh_dashboard()
    def ensure_agent_name(self, raw_name):
        """Register an agent typed in Worker Details without overwriting its profile."""
        name = (raw_name or "").strip()
        if not name:
            return ""
        existing = self.c.execute(
            "SELECT name FROM agents WHERE name=? COLLATE NOCASE LIMIT 1", (name,)
        ).fetchone()
        if existing:
            canonical = existing["name"]
            self.c.execute("UPDATE agents SET active=1 WHERE name=?", (canonical,))
            return canonical
        canonical = name.upper()
        self.c.execute("INSERT OR IGNORE INTO agents(name,active) VALUES(?,1)", (canonical,))
        return canonical

    def sync_agent_directory(self):
        """Backfill the AGENTS directory from every saved worker AGENT value."""
        fields = {f["name"]: f["id"] for f in field_rows(self.c)}
        agent_id = fields.get("AGENT")
        if agent_id is None:
            return
        for row in self.c.execute("SELECT id FROM workers WHERE archived=0").fetchall():
            name = getv(self.c, row["id"], agent_id)
            if name:
                self.ensure_agent_name(name)
        self.c.commit()

    def select_worker(self,name):
        t=self.pages[name+"_tree"]; s=t.selection(); self.selected_id=int(s[0]) if s else None

    def copy_tree_cell(self, event):
        tree = event.widget
        row_id = tree.identify_row(event.y)
        column_id = tree.identify_column(event.x)
        if not row_id or not column_id: return
        try:
            index = int(column_id.lstrip("#")) - 1
            value = tree.item(row_id, "values")[index]
            self.clipboard_clear(); self.clipboard_append(str(value)); self.update()
        except (ValueError, IndexError, tk.TclError):
            return

    def copy_selected_rows(self, name=None):
        name = name or self.current_view
        tree = self.pages.get(name + "_tree")
        if tree is None: return
        selected = tree.selection()
        if not selected:
            messagebox.showinfo("Copy", "Select one or more rows first.", parent=self); return
        lines = ["\t".join(str(v) for v in tree.item(iid, "values")) for iid in selected]
        self.clipboard_clear(); self.clipboard_append("\n".join(lines)); self.update()
        messagebox.showinfo("Copied", f"Copied {len(lines)} selected row(s).", parent=self)

    def handle_copy(self, event=None):
        widget = self.focus_get()
        for key, tree in self.pages.items():
            if key.endswith("_tree") and widget is tree:
                self.copy_selected_rows(key[:-5])
                return "break"
        return None

    def track_entry_before(self, event=None):
        widget = getattr(event, "widget", None)
        if isinstance(widget, (tk.Entry, ttk.Entry)):
            try:
                self.entry_undo_history.setdefault(widget, [widget.get()])
            except tk.TclError:
                pass

    def track_entry_state(self, event=None):
        widget = getattr(event, "widget", None)
        if isinstance(widget, (tk.Entry, ttk.Entry)):
            try:
                value = widget.get()
                history = self.entry_undo_history.setdefault(widget, [value])
                if not history or history[-1] != value:
                    history.append(value)
                    if len(history) > 100: del history[1]
            except tk.TclError:
                pass

    def handle_undo(self, event=None):
        widget = self.focus_get()
        if isinstance(widget, (tk.Entry, ttk.Entry)):
            history = self.entry_undo_history.get(widget, [])
            if len(history) > 1:
                history.pop()
                previous = history[-1]
                try:
                    widget.delete(0, "end"); widget.insert(0, previous)
                    return "break"
                except tk.TclError:
                    pass
        if isinstance(widget, tk.Text):
            try: widget.edit_undo(); return "break"
            except tk.TclError: return "break"
        if not self.undo_stack:
            return "break"
        action = self.undo_stack.pop()
        try:
            if action["type"] == "edit":
                for fid, value in action["before"].items():
                    setv(self.c, action["worker_id"], fid, value)
                self.c.commit(); self.refresh_all()
                messagebox.showinfo("Undo", "The last saved worker edit was undone.", parent=self)
            elif action["type"] == "delete":
                for worker in action["workers"]:
                    self.c.execute("INSERT INTO workers(id,archived,created_at) VALUES(?,?,?)",
                                   (worker["id"], worker["archived"], worker["created_at"]))
                    for fid, value in worker["values"].items(): setv(self.c, worker["id"], fid, value)
                    for resume in worker["resumes"]:
                        cols = ("id","worker_id","filename","stored_path","passport","name","badge","nationality","uploaded_at","archived")
                        self.c.execute("INSERT INTO resumes("+",".join(cols)+") VALUES("+",".join("?" for _ in cols)+")",
                                       tuple(resume[k] for k in cols))
                    if worker["photo"]:
                        self.c.execute("INSERT OR REPLACE INTO photos(worker_id,path) VALUES(?,?)",
                                       (worker["id"], worker["photo"]["path"]))
                self.c.commit(); self.refresh_all()
                messagebox.showinfo("Undo", "The deleted worker record(s) were restored.", parent=self)
        except Exception as exc:
            self.undo_stack.append(action)
            messagebox.showerror("Undo failed", str(exc), parent=self)
        return "break"

    def delete_selected_workers(self, name):
        tree = self.pages.get(name + "_tree")
        if tree is None: return
        selected = tree.selection()
        if not selected:
            messagebox.showinfo("Delete", "Select one or more worker rows first.", parent=self); return
        ids = [int(iid) for iid in selected]
        if not messagebox.askyesno("Confirm delete",
                f"Delete {len(ids)} selected worker record(s)?\n\nLinked resume records will also be removed from the list. Press Ctrl+Z to undo this deletion before closing the app.",
                parent=self):
            return
        snapshots = []
        try:
            for wid in ids:
                worker = self.c.execute("SELECT * FROM workers WHERE id=?", (wid,)).fetchone()
                if not worker: continue
                values = {row["field_id"]: row["value"] for row in self.c.execute(
                    "SELECT field_id,value FROM values_store WHERE worker_id=?", (wid,)).fetchall()}
                resumes = [dict(row) for row in self.c.execute("SELECT * FROM resumes WHERE worker_id=?", (wid,)).fetchall()]
                photo_row = self.c.execute("SELECT path FROM photos WHERE worker_id=?", (wid,)).fetchone()
                snapshots.append({"id":wid,"archived":worker["archived"],"created_at":worker["created_at"],
                                  "values":values,"resumes":resumes,"photo":dict(photo_row) if photo_row else None})
                self.c.execute("DELETE FROM resumes WHERE worker_id=?", (wid,))
                self.c.execute("DELETE FROM workers WHERE id=?", (wid,))
            self.c.commit()
            if snapshots: self.undo_stack.append({"type":"delete","workers":snapshots})
            self.selected_id = None; self.refresh_all()
            messagebox.showinfo("Deleted", f"Deleted {len(snapshots)} worker record(s). Use Ctrl+Z to undo.", parent=self)
        except Exception as exc:
            self.c.rollback()
            messagebox.showerror("Delete failed", str(exc), parent=self)
    def active_fields(self): return field_rows(self.c,False)
    def worker_form(self,wid=None):
        # Worker entry form: fixed field list, shown in two columns.
        # PASSPORT maps to the existing database field so previously saved values remain intact.
        requested = [
            ("NAME", "NAME"),
            ("PASSPORT NUMBER", "PASSPORT"),
            ("NATIONALITY", "NAT"),
            ("CATEGORY", "CATEGORY"),
            ("STATUS", "STATUS"),
            ("AGENT", "AGENT"),
            ("MB NUMBER", "MB NUMBER"),
            ("E-VISA STATUS", "E-VISA STATUS"),
            ("BADGE", "BADGE"),
            ("COMPANY", "COMPANY"),
            ("WORK STATUS", "WORK STATUS"),
            ("JOINING DATE", "JOINING DATE"),
        ]
        existing = {f["name"]: f for f in field_rows(self.c)}
        for label, db_name in requested:
            if db_name not in existing:
                pos = len(field_rows(self.c))
                cur = self.c.execute(
                    "INSERT INTO fields(name,kind,position,standard,visible) VALUES(?,?,?,1,1)",
                    (db_name, "text", pos)
                )
                existing[db_name] = self.c.execute(
                    "SELECT * FROM fields WHERE id=?", (cur.lastrowid,)
                ).fetchone()
        self.c.commit()
        fields = [(label, existing[db_name]) for label, db_name in requested]
        travel = self.c.execute("SELECT * FROM worker_travel WHERE worker_id=?",(wid,)).fetchone() if wid is not None else None

        win = tk.Toplevel(self)
        win.title("Worker Details")
        win.configure(bg="#000000")
        win.transient(self)
        win.grab_set()
        win.resizable(True, True)

        outer = tk.Frame(win, bg="#000000", padx=8, pady=8)
        outer.pack(fill="both", expand=True)
        tk.Label(
            outer, text="WORKER DETAILS", bg="#000000", fg="#FFFFFF",
            font=("Segoe UI", 17, "bold")
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 14))

        vars = {}
        for index, (label, field) in enumerate(fields):
            row, col = divmod(index, 2)
            cell = tk.Frame(outer, bg="#101010", highlightbackground="#777777", highlightthickness=1, bd=0, padx=10, pady=9)
            cell.grid(row=row + 1, column=col, sticky="nsew", padx=4, pady=4)
            tk.Label(
                cell, text=label, bg="#000000", fg="#FFFFFF",
                font=("Segoe UI", 11, "bold")
            ).pack(anchor="w", pady=(0, 6))
            value = tk.StringVar(value=getv(self.c, wid, field["id"]) if wid else "")
            entry = tk.Entry(
                cell, textvariable=value, bg="#FFFFFF", fg="#000000",
                insertbackground="#000000", relief="solid", bd=1,
                highlightthickness=1, highlightbackground="#BDBDBD",
                font=("Segoe UI", 10), width=27
            )
            entry.pack(fill="x", ipady=7)
            vars[field["id"]] = value

        outer.grid_columnconfigure(0, weight=1, uniform="worker_fields", minsize=360)
        outer.grid_columnconfigure(1, weight=1, uniform="worker_fields", minsize=360)
        for grid_row in range((len(fields) + 1) // 2): outer.grid_rowconfigure(grid_row + 1, weight=1)

        travel_row=(len(fields)+1)//2+1
        travel_frame=tk.LabelFrame(outer,text="ARRIVAL DATE & TICKET DETAILS",bg="#000000",fg="#FFFFFF",font=("Segoe UI",11,"bold"),bd=1,relief="solid")
        travel_frame.grid(row=travel_row,column=0,columnspan=2,sticky="nsew",padx=4,pady=(12,4))
        arrival_var=tk.StringVar(value=travel["arrival_date"] if travel else "")
        flight_var=tk.StringVar(value=travel["ticket_datetime"] if travel else "")
        airport_var=tk.StringVar(value=travel["airport_name"] if travel else "")
        ticket_path_var=tk.StringVar(value=travel["ticket_path"] if travel else "")
        ticket_name_var=tk.StringVar(value=travel["ticket_filename"] if travel else "")
        travel_fields=tk.Frame(travel_frame,bg="#000000"); travel_fields.pack(fill="x",padx=8,pady=8)
        travel_fields.grid_columnconfigure(0,weight=1); travel_fields.grid_columnconfigure(1,weight=1)
        def add_travel_entry(label,var,col):
            cell=tk.Frame(travel_fields,bg="#000000"); cell.grid(row=0,column=col,sticky="ew",padx=5,pady=4)
            tk.Label(cell,text=label,bg="#000000",fg="#FFFFFF",font=("Segoe UI",10,"bold")).pack(anchor="w",pady=(0,4))
            tk.Entry(cell,textvariable=var,bg="#FFFFFF",fg="#000000",insertbackground="#000000",font=("Segoe UI",10),relief="solid",bd=1).pack(fill="x",ipady=6)
        add_travel_entry("ARRIVAL DATE (YYYY-MM-DD)",arrival_var,0)
        add_travel_entry("FLIGHT DATE & TIME (e.g. 2026-12-25 14:30)",flight_var,1)
        airport_cell=tk.Frame(travel_frame,bg="#000000"); airport_cell.pack(fill="x",padx=13,pady=(0,7))
        tk.Label(airport_cell,text="AIRPORT NAME",bg="#000000",fg="#FFFFFF",font=("Segoe UI",10,"bold")).pack(anchor="w",pady=(0,4))
        tk.Entry(airport_cell,textvariable=airport_var,bg="#FFFFFF",fg="#000000",insertbackground="#000000",font=("Segoe UI",10),relief="solid",bd=1).pack(fill="x",ipady=6)
        ticket_row=tk.Frame(travel_frame,bg="#000000"); ticket_row.pack(fill="x",padx=13,pady=(2,8))
        tk.Label(ticket_row,textvariable=ticket_name_var,bg="#000000",fg="#DDDDDD",font=("Segoe UI",9)).pack(side="right",padx=8)
        def choose_ticket():
            selected=filedialog.askopenfilename(parent=win,filetypes=[("Ticket files","*.pdf *.png *.jpg *.jpeg"),("All files","*.*")])
            if not selected:return
            try:
                source=Path(selected); ticket_dir=FILES/"tickets"; ticket_dir.mkdir(parents=True,exist_ok=True)
                target=ticket_dir/f"worker_{wid or 'new'}_{datetime.now():%Y%m%d_%H%M%S}_{secrets.token_hex(3)}{source.suffix.lower()}"
                shutil.copy2(source,target); ticket_path_var.set(str(target)); ticket_name_var.set(source.name)
            except Exception as exc: messagebox.showerror("Ticket upload failed",str(exc),parent=win)
        tk.Button(ticket_row,text="UPLOAD / REPLACE TICKET",command=choose_ticket,bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",relief="flat",font=("Segoe UI Semibold",9),padx=12,pady=7).pack(side="left")

        def save():
            vals = {fid: variable.get().strip() for fid, variable in vars.items()}
            arrival_date=arrival_var.get().strip()
            if arrival_date:
                try: date.fromisoformat(arrival_date)
                except ValueError:
                    messagebox.showerror("Invalid arrival date","ARRIVAL DATE must use YYYY-MM-DD.",parent=win); return
            before_values = {fid: getv(self.c, wid, fid) for fid in vars} if wid is not None else {}
            agent_field = next((field for label, field in fields if field["name"] == "AGENT"), None)
            if agent_field:
                vals[agent_field["id"]] = self.ensure_agent_name(vals.get(agent_field["id"], ""))
            if wid is None:
                cur = self.c.execute(
                    "INSERT INTO workers(created_at) VALUES(?)",
                    (datetime.now().isoformat(),)
                )
                worker = cur.lastrowid
            else:
                worker = wid
            for label, field in fields:
                if label == "JOINING DATE" and vals[field["id"]]:
                    try:
                        date.fromisoformat(vals[field["id"]])
                    except ValueError:
                        messagebox.showerror("Invalid date", "JOINING DATE must use YYYY-MM-DD.", parent=win)
                        return
            for fid, val in vals.items():
                setv(self.c, worker, fid, val)
            flight_datetime=flight_var.get().strip()
            airport_name=airport_var.get().strip()
            if any((arrival_date,flight_datetime,airport_name,ticket_path_var.get().strip())):
                self.c.execute("INSERT INTO worker_travel(worker_id,arrival_date,ticket_datetime,airport_name,ticket_path,ticket_filename) VALUES(?,?,?,?,?,?) ON CONFLICT(worker_id) DO UPDATE SET arrival_date=excluded.arrival_date,ticket_datetime=excluded.ticket_datetime,airport_name=excluded.airport_name,ticket_path=excluded.ticket_path,ticket_filename=excluded.ticket_filename",
                    (worker,arrival_date,flight_datetime,airport_name,ticket_path_var.get().strip(),ticket_name_var.get().strip()))
            else:
                self.c.execute("DELETE FROM worker_travel WHERE worker_id=?",(worker,))
            # Keep resume-library search metadata synchronized with the worker record.
            by_name = {field["name"]: field for field in field_rows(self.c)}
            self.c.execute(
                "UPDATE resumes SET passport=?,name=?,badge=?,nationality=? WHERE worker_id=?",
                (getv(self.c, worker, by_name["PASSPORT"]["id"]) if "PASSPORT" in by_name else "",
                 getv(self.c, worker, by_name["NAME"]["id"]) if "NAME" in by_name else "",
                 getv(self.c, worker, by_name["BADGE"]["id"]) if "BADGE" in by_name else "",
                 getv(self.c, worker, by_name["NAT"]["id"]) if "NAT" in by_name else "", worker)
            )
            self.c.commit()
            if wid is not None and before_values != vals:
                self.undo_stack.append({"type":"edit","worker_id":worker,"before":before_values,"after":dict(vals)})
            # A newly typed agent immediately gets an AGENTS page and menu entry.
            if agent_field:
                agent_name = vals.get(agent_field["id"], "")
                if agent_name and agent_name not in self.pages:
                    self.build_ledger_page(agent_name)
                self.build_navigation()
            win.destroy()
            self.refresh_all()

        tk.Button(
            outer, text="SAVE WORKER", command=save,
            bg="#222222", fg="#FFFFFF", activebackground="#444444",
            activeforeground="#FFFFFF", relief="flat",
            font=("Segoe UI Semibold", 10), padx=22, pady=10,
            cursor="hand2"
        ).grid(row=travel_row+1, column=0,
               columnspan=2, pady=(18, 2))

        win.update_idletasks()
        width, height = win.winfo_reqwidth(), win.winfo_reqheight()
        screen_w, screen_h = win.winfo_screenwidth(), win.winfo_screenheight()
        x, y = max(0, (screen_w - width) // 2), max(0, (screen_h - height) // 2)
        win.geometry(f"{width}x{height}+{x}+{y}")
        win.lift()
        win.focus_force()
    def add_worker(self): self.worker_form()
    def edit_worker(self):
        if not self.selected_id: messagebox.showinfo("Select worker","Select a worker row first."); return
        self.worker_form(self.selected_id)
    def archive_worker(self):
        if not self.selected_id: messagebox.showinfo("Select worker","Select a worker row first."); return
        if messagebox.askyesno("Archive","Archive selected worker?"):
            self.c.execute("UPDATE workers SET archived=1 WHERE id=?",(self.selected_id,)); self.c.commit(); self.selected_id=None; self.refresh_all()
    def copy_details(self,excel):
        if not self.selected_id: messagebox.showinfo("Select worker","Select a worker row first."); return
        fs=field_rows(self.c,True); pairs=[(f["name"],getv(self.c,self.selected_id,f["id"])) for f in fs]
        joining=next((v for k,v in pairs if k=="JOINING DATE"),""); six,left,total=counters(joining)
        pairs += [("SIX-MONTH DATE",six),("DAYS LEFT",left),("TOTAL DAYS",total)]
        text=("\t".join(v for _,v in pairs) if excel else "\n".join(f"{k}: {v}" for k,v in pairs))
        self.clipboard_clear(); self.clipboard_append(text); self.update(); messagebox.showinfo("Copied","Worker details copied.")
    def attach_photo(self):
        if not self.selected_id: messagebox.showinfo("Select worker","Select a worker first."); return
        p=filedialog.askopenfilename(filetypes=[("Images","*.png *.jpg *.jpeg *.bmp")])
        if not p:return
        ext=Path(p).suffix.lower(); dest=PHOTOS/f"worker_{self.selected_id}{ext}"
        shutil.copy2(p,dest); self.c.execute("INSERT INTO photos(worker_id,path) VALUES(?,?) ON CONFLICT(worker_id) DO UPDATE SET path=excluded.path",(self.selected_id,str(dest))); self.c.commit()
        messagebox.showinfo("Photo saved","Worker photo stored locally.")

    def copy_photo(self):
        if not self.selected_id: messagebox.showinfo("Select worker","Select a worker first."); return
        r=self.c.execute("SELECT path FROM photos WHERE worker_id=?",(self.selected_id,)).fetchone()
        if not r or not Path(r["path"]).exists(): messagebox.showwarning("No photo","No photo attached to this worker."); return
        if platform.system()!="Windows": messagebox.showerror("Unavailable","Image clipboard is currently supported on Windows only."); return
        try:
            from PIL import Image
            import win32clipboard
            im=Image.open(r["path"]).convert("RGB")
            import io
            b=io.BytesIO(); im.save(b,"BMP"); data=b.getvalue()[14:]
            win32clipboard.OpenClipboard(); win32clipboard.EmptyClipboard(); win32clipboard.SetClipboardData(win32clipboard.CF_DIB,data); win32clipboard.CloseClipboard()
            messagebox.showinfo("Copied","Worker image copied to Windows clipboard.")
        except Exception as e: messagebox.showerror("Clipboard error",str(e))
    def import_excel(self):
        p=filedialog.askopenfilename(filetypes=[("Excel workbook","*.xlsx")])
        if not p:return
        try:
            from openpyxl import load_workbook
            wb=load_workbook(p,read_only=True,data_only=True); ws=wb.active
            headers=[str(x.value or "").strip().upper() for x in next(ws.iter_rows(min_row=1,max_row=1))]
            fields={f["name"]:f["id"] for f in field_rows(self.c)}
            count=0
            for row in ws.iter_rows(min_row=2,values_only=True):
                if not any(v is not None for v in row): continue
                cur=self.c.execute("INSERT INTO workers(created_at) VALUES(?)",(datetime.now().isoformat(),)); wid=cur.lastrowid
                for h,v in zip(headers,row):
                    if h in fields and v is not None: setv(self.c,wid,fields[h],v.isoformat() if hasattr(v,"isoformat") else v)
                count+=1
            self.c.commit(); self.refresh_all(); messagebox.showinfo("Import complete",f"Imported {count} rows. Original workbook was not changed.")
        except Exception as e: messagebox.showerror("Import failed",str(e))
    def export_csv(self):
        p=filedialog.asksaveasfilename(defaultextension=".csv",filetypes=[("CSV","*.csv")])
        if not p:return
        fs=field_rows(self.c,True)
        with open(p,"w",newline="",encoding="utf-8-sig") as out:
            w=csv.writer(out); w.writerow([f["name"] for f in fs]+["SIX-MONTH DATE","DAYS LEFT","TOTAL DAYS"])
            for r in self.c.execute("SELECT id FROM workers WHERE archived=0"):
                vals=[getv(self.c,r["id"],f["id"]) for f in fs]; six,left,total=counters(next((v for f,v in zip(fs,vals) if f["name"]=="JOINING DATE"),""))
                w.writerow(vals+[six,left,total])
        messagebox.showinfo("Export complete","CSV exported.")
    def build_resume_page(self):
        f=ttk.Frame(self.nb); self.nb.add(f,text="RESUME LIBRARY"); self.pages["RESUME LIBRARY"]=f
        top=ttk.Frame(f); top.pack(fill="x",padx=8,pady=8)
        self.resume_q=tk.StringVar(); ttk.Label(top,text="Search passport / name / badge / nationality:").pack(side="left")
        e=ttk.Entry(top,textvariable=self.resume_q,width=45); e.pack(side="left",padx=8); e.bind("<KeyRelease>",lambda e:self.search_resumes())
        ttk.Button(top,text="ADD PDF",command=self.add_resume).pack(side="left",padx=4)
        ttk.Button(top,text="OPEN",command=self.open_resume).pack(side="left",padx=4)
        ttk.Button(top,text="EXPORT COPY",command=self.export_resume).pack(side="left",padx=4)
        ttk.Button(top,text="REPLACE",command=self.replace_resume).pack(side="left",padx=4)
        ttk.Button(top,text="REMOVE",command=self.remove_resume).pack(side="left",padx=4)
        self.resume_tree=ttk.Treeview(f,columns=("id","name","badge","passport","nat","file","date"),show="headings")
        for k,v in [("id","ID"),("name","NAME"),("badge","BADGE"),("passport","PASSPORT"),("nat","NATIONALITY"),("file","PDF FILE"),("date","UPLOADED")]:
            self.resume_tree.heading(k,text=v); self.resume_tree.column(k,width=145)
        self.resume_tree.pack(fill="both",expand=True,padx=8,pady=8); self.search_resumes()
    def search_resumes(self):
        if not hasattr(self,"resume_tree"):return
        q=self.resume_q.get().strip().casefold(); t=self.resume_tree; t.delete(*t.get_children())
        for r in self.c.execute("SELECT * FROM resumes WHERE archived=0 ORDER BY uploaded_at DESC"):
            hay=" ".join(str(r[k] or "") for k in ("passport","name","badge","nationality","filename")).casefold()
            if q and q not in hay:continue
            t.insert("","end",iid=str(r["id"]),values=(r["id"],r["name"],r["badge"],r["passport"],r["nationality"],r["filename"],r["uploaded_at"][:10]))
    def resume_selected(self):
        s=self.resume_tree.selection()
        if not s: messagebox.showinfo("Select resume","Select a resume first."); return None
        return self.c.execute("SELECT * FROM resumes WHERE id=?",(int(s[0]),)).fetchone()
    def resume_meta(self,path):
        wid=self.selected_id
        vals={}
        if wid:
            for f in field_rows(self.c): vals[f["name"]]=getv(self.c,wid,f["id"])
        else:
            for key in ("NAME","BADGE","PASSPORT","NAT"):
                vals[key]=simpledialog.askstring("Resume details",f"{key} (leave blank if unknown):",parent=self) or ""
        return vals,wid
    def add_resume(self):
        p=filedialog.askopenfilename(filetypes=[("PDF documents","*.pdf")])
        if not p:return
        if Path(p).suffix.lower()!=".pdf":
            messagebox.showerror("Invalid file","Only PDF files are accepted."); return
        try:
            with open(p,"rb") as f:
                if f.read(5)!=b"%PDF-": raise ValueError("This file does not contain a valid PDF header.")
            vals,wid=self.resume_meta(p); stamp=datetime.now().strftime("%Y%m%d_%H%M%S"); dest=RESUMES/f"{stamp}_{secrets.token_hex(3)}.pdf"; shutil.copy2(p,dest)
            self.c.execute("INSERT INTO resumes(worker_id,filename,stored_path,passport,name,badge,nationality,uploaded_at) VALUES(?,?,?,?,?,?,?,?)",(wid,Path(p).name,str(dest),vals.get("PASSPORT",""),vals.get("NAME",""),vals.get("BADGE",""),vals.get("NAT",""),datetime.now().isoformat(timespec="seconds")))
            self.c.commit(); self.search_resumes()
        except Exception as e: messagebox.showerror("Resume upload failed",str(e))
    def open_resume(self):
        r=self.resume_selected()
        if not r:return
        try:
            p=Path(r["stored_path"])
            if not p.exists(): raise FileNotFoundError(p)
            if sys.platform=="win32": os.startfile(str(p))
            elif sys.platform=="darwin": subprocess.Popen(["open",str(p)])
            else: subprocess.Popen(["xdg-open",str(p)])
        except Exception as e: messagebox.showerror("Cannot open PDF",str(e))
    def export_resume(self):
        r=self.resume_selected()
        if not r:return
        dest=filedialog.asksaveasfilename(initialfile=r["filename"],defaultextension=".pdf",filetypes=[("PDF","*.pdf")])
        if dest: shutil.copy2(r["stored_path"],dest)
    def replace_resume(self):
        r=self.resume_selected()
        if not r:return
        p=filedialog.askopenfilename(filetypes=[("PDF documents","*.pdf")])
        if not p:return
        try:
            with open(p,"rb") as f:
                if Path(p).suffix.lower()!=".pdf" or f.read(5)!=b"%PDF-": raise ValueError("Please select a valid PDF.")
            dest=RESUMES/f"{datetime.now():%Y%m%d_%H%M%S}_{secrets.token_hex(3)}.pdf"; shutil.copy2(p,dest)
            self.c.execute("UPDATE resumes SET stored_path=?,filename=?,uploaded_at=? WHERE id=?",(str(dest),Path(p).name,datetime.now().isoformat(timespec="seconds"),r["id"])); self.c.commit(); self.search_resumes()
        except Exception as e: messagebox.showerror("Replace failed",str(e))
    def remove_resume(self):
        r=self.resume_selected()
        if r and messagebox.askyesno("Archive resume","Archive this resume? Its local PDF will be retained."):
            self.c.execute("UPDATE resumes SET archived=1 WHERE id=?",(r["id"],)); self.c.commit(); self.search_resumes()
    def build_countdown_page(self):
        f=ttk.Frame(self.nb); self.nb.add(f,text="SIX-MONTH COUNTDOWN"); self.pages["SIX-MONTH COUNTDOWN"]=f
        ttk.Label(f,text="Workers approaching or completing six months from their company joining date.",font=("Segoe UI",12)).pack(anchor="w",padx=12,pady=10)
        self.count_tree=ttk.Treeview(f,columns=("name","badge","company","join","target","left","total"),show="headings")
        for k,v in [("name","NAME"),("badge","BADGE"),("company","COMPANY"),("join","JOINING DATE"),("target","SIX-MONTH DATE"),("left","DAYS LEFT"),("total","TOTAL DAYS")]:
            self.count_tree.heading(k,text=v); self.count_tree.column(k,width=150)
        self.count_tree.pack(fill="both",expand=True,padx=10,pady=10); self.refresh_countdown()
    def refresh_countdown(self):
        if not hasattr(self,"count_tree"):return
        t=self.count_tree;t.delete(*t.get_children())
        fs=field_rows(self.c); byname={f["name"]:f["id"] for f in fs}
        for r in self.c.execute("SELECT id FROM workers WHERE archived=0"):
            wid=r["id"]; join=getv(self.c,wid,byname.get("JOINING DATE",-1)); six,left,total=counters(join)
            if not six:continue
            vals=[getv(self.c,wid,byname.get(n,-1)) for n in ("NAME","BADGE","COMPANY")]
            t.insert("","end",values=vals+[join,six,left,total])
    def build_admin_page(self):
        f=ttk.Frame(self.nb); self.nb.add(f,text="ADMIN SETTINGS"); self.pages["ADMIN SETTINGS"]=f
        self.admin_frame=f
        ttk.Label(f,text="Administrator sign-in is required to customize the ledger.",font=("Segoe UI",12)).pack(anchor="w",padx=12,pady=12)
        self.admin_status=ttk.Label(f,text="Locked"); self.admin_status.pack(anchor="w",padx=12)
        self.admin_controls=ttk.Frame(f); self.admin_controls.pack(fill="both",expand=True,padx=12,pady=12)
    def admin_login(self):
        row=self.c.execute("SELECT value FROM settings WHERE key='admin_hash'").fetchone()
        if not row:
            messagebox.showinfo("First-time setup","Create the administrator password now.")
            pw=simpledialog.askstring("Create admin password","New administrator password (minimum 12 characters):",show="*",parent=self)
            if not pw:return
            if len(pw)<12: messagebox.showerror("Weak password","Use at least 12 characters."); return
            self.c.execute("INSERT INTO settings(key,value) VALUES('admin_hash',?)",(password_hash(pw),)); self.c.commit()
            self.admin=True
        else:
            pw=simpledialog.askstring("Admin sign in","Administrator password:",show="*",parent=self)
            if pw is None:return
            if not verify_password(pw,row["value"]): messagebox.showerror("Sign in failed","Incorrect password."); return
            self.admin=True
        self.admin_status.configure(text="Administrator signed in")
        self.show_admin_controls()
        self.show_page("ADMIN SETTINGS")
    def show_admin_controls(self):
        for w in self.admin_controls.winfo_children():w.destroy()
        top=ttk.Frame(self.admin_controls);top.pack(fill="x",pady=6)
        ttk.Button(top,text="ADD COLUMN / FIELD",command=self.add_field).pack(side="left",padx=3)
        ttk.Button(top,text="RENAME SELECTED",command=lambda:self.change_field("rename")).pack(side="left",padx=3)
        ttk.Button(top,text="HIDE / SHOW",command=self.toggle_field).pack(side="left",padx=3)
        ttk.Button(top,text="MOVE UP",command=lambda:self.move_field(-1)).pack(side="left",padx=3)
        ttk.Button(top,text="MOVE DOWN",command=lambda:self.move_field(1)).pack(side="left",padx=3)
        ttk.Button(top,text="ARCHIVE FIELD",command=self.archive_field).pack(side="left",padx=3)
        ttk.Button(top,text="ADD AGENT TAB",command=self.add_agent).pack(side="left",padx=3)
        ttk.Button(top,text="CHANGE ADMIN PASSWORD",command=self.change_password).pack(side="left",padx=3)
        ttk.Button(top,text="OPEN PAYMENT DETAILS",command=self.open_payment_details).pack(side="left",padx=3)
        self.field_tree=ttk.Treeview(self.admin_controls,columns=("id","name","kind","visible","standard","choices"),show="headings")
        for k,v in [("id","ID"),("name","FIELD NAME"),("kind","TYPE"),("visible","VISIBLE"),("standard","STANDARD"),("choices","DROPDOWN CHOICES (| separated)")]:
            self.field_tree.heading(k,text=v); self.field_tree.column(k,width=170)
        self.field_tree.pack(fill="both",expand=True,pady=8); self.refresh_field_tree()
    def refresh_field_tree(self):
        if not hasattr(self,"field_tree"):return
        self.field_tree.delete(*self.field_tree.get_children())
        for f in field_rows(self.c): self.field_tree.insert("","end",iid=str(f["id"]),values=(f["id"],f["name"],f["kind"],"YES" if f["visible"] else "NO","YES" if f["standard"] else "NO",f["choices"]))
    def field_selected(self):
        s=self.field_tree.selection()
        if not s: messagebox.showinfo("Select field","Select a field first."); return None
        return self.c.execute("SELECT * FROM fields WHERE id=?",(int(s[0]),)).fetchone()
    def add_field(self):
        if not self.admin:return
        name=simpledialog.askstring("New field","Heading / column name:",parent=self)
        if not name:return
        kind=simpledialog.askstring("Field type","Type: text, number, date, dropdown, checkbox, multiline",initialvalue="text",parent=self) or "text"
        kind=kind.lower().strip()
        if kind not in ("text","number","date","dropdown","checkbox","multiline"): messagebox.showerror("Invalid type","Unsupported field type."); return
        choices=simpledialog.askstring("Dropdown choices","Enter choices separated by | (only for dropdown):",parent=self) or ""
        try:
            pos=len(field_rows(self.c)); self.c.execute("INSERT INTO fields(name,kind,position,standard,choices) VALUES(?,?,?,0,?)",(name.strip().upper(),kind,pos,choices)); add_audit(self.c,"ADD FIELD",name); self.c.commit(); self.refresh_field_tree(); self.refresh_all()
        except sqlite3.IntegrityError: messagebox.showerror("Duplicate field","That field name already exists.")
    def change_field(self,mode):
        f=self.field_selected()
        if not f:return
        name=simpledialog.askstring("Rename field","New heading:",initialvalue=f["name"],parent=self)
        if name:
            try:
                self.c.execute("UPDATE fields SET name=? WHERE id=?",(name.strip().upper(),f["id"])); add_audit(self.c,"RENAME FIELD",f"{f['name']} -> {name}"); self.c.commit(); self.refresh_field_tree(); self.refresh_all()
            except sqlite3.IntegrityError: messagebox.showerror("Duplicate","A field with that name already exists.")
    def toggle_field(self):
        f=self.field_selected()
        if f:self.c.execute("UPDATE fields SET visible=? WHERE id=?",(0 if f["visible"] else 1,f["id"])); add_audit(self.c,"TOGGLE FIELD",f["name"]); self.c.commit(); self.refresh_field_tree(); self.refresh_all()
    def move_field(self,step):
        f=self.field_selected()
        if not f:return
        rows=field_rows(self.c); idx=next(i for i,x in enumerate(rows) if x["id"]==f["id"]); other=idx+step
        if 0<=other<len(rows):
            self.c.execute("UPDATE fields SET position=? WHERE id=?",(rows[other]["position"],f["id"])); self.c.execute("UPDATE fields SET position=? WHERE id=?",(f["position"],rows[other]["id"])); self.c.commit(); self.refresh_field_tree(); self.refresh_all()
    def archive_field(self):
        f=self.field_selected()
        if not f:return
        if f["standard"]: messagebox.showwarning("Protected field","Standard fields cannot be archived. Hide them instead."); return
        if messagebox.askyesno("Archive field","Archive this field? Existing values are retained in the database."):
            self.c.execute("UPDATE fields SET archived=1,visible=0 WHERE id=?",(f["id"],)); add_audit(self.c,"ARCHIVE FIELD",f["name"]); self.c.commit(); self.refresh_field_tree(); self.refresh_all()
    def add_agent(self):
        win=tk.Toplevel(self); win.title("ADD AGENT"); win.configure(bg="#000000"); win.transient(self)
        win.resizable(False,False)
        body=tk.Frame(win,bg="#000000"); body.pack(fill="both",expand=True,padx=24,pady=22)
        tk.Label(body,text="ADD NEW AGENT",bg="#000000",fg="#FFFFFF",font=("Segoe UI",17,"bold")).pack(anchor="w",pady=(0,18))
        def field(label):
            tk.Label(body,text=label,bg="#000000",fg="#FFFFFF",font=("Segoe UI Semibold",10)).pack(anchor="w",pady=(8,4))
            entry=tk.Entry(body,bg="#FFFFFF",fg="#000000",insertbackground="#000000",font=("Segoe UI",11),relief="solid",bd=1)
            entry.pack(fill="x",ipady=7)
            return entry
        name_entry=field("NAME")
        agency_entry=field("AGENCY NAME")
        nationality_entry=field("NATIONALITY")
        tk.Label(body,text="CONTACT NUMBERS",bg="#000000",fg="#FFFFFF",font=("Segoe UI Semibold",10)).pack(anchor="w",pady=(14,5))
        contacts_frame=tk.Frame(body,bg="#000000"); contacts_frame.pack(fill="x")
        contact_entries=[]
        def add_contact():
            row=tk.Frame(contacts_frame,bg="#000000"); row.pack(fill="x",pady=3)
            entry=tk.Entry(row,bg="#FFFFFF",fg="#000000",insertbackground="#000000",font=("Segoe UI",11),relief="solid",bd=1)
            entry.pack(side="left",fill="x",expand=True,ipady=6)
            contact_entries.append(entry)
            if len(contact_entries)>1:
                tk.Button(row,text="−",command=lambda:(row.destroy(),contact_entries.remove(entry)),bg="#242424",fg="#FFFFFF",font=("Segoe UI",11,"bold"),width=3,relief="flat").pack(side="left",padx=(6,0))
        add_contact()
        tk.Button(body,text="+  ADD ANOTHER CONTACT",command=add_contact,bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",activeforeground="#FFFFFF",relief="flat",font=("Segoe UI Semibold",9),padx=12,pady=8).pack(anchor="w",pady=(8,18))
        def save_agent():
            name=name_entry.get().strip().upper()
            nationality=nationality_entry.get().strip()
            contacts=[entry.get().strip() for entry in contact_entries if entry.winfo_exists() and entry.get().strip()]
            if not name:
                messagebox.showwarning("Name required","Enter the agent name.",parent=win); name_entry.focus_set(); return
            try:
                self.c.execute("INSERT INTO agents(name,agency_name,nationality,contact_numbers) VALUES(?,?,?,?)",(name,agency_entry.get().strip(),nationality,json.dumps(contacts)))
                add_audit(self.c,"ADD AGENT",name); self.c.commit()
                self.build_ledger_page(name); self.build_navigation(); self.refresh_all(); win.destroy()
                messagebox.showinfo("Agent added",f"{name} was added successfully.",parent=self)
            except sqlite3.IntegrityError:
                messagebox.showerror("Already exists","An agent with this name already exists.",parent=win)
        tk.Button(body,text="SAVE AGENT",command=save_agent,bg="#303030",fg="#FFFFFF",activebackground="#484848",activeforeground="#FFFFFF",relief="flat",font=("Segoe UI Semibold",10),padx=18,pady=10).pack(anchor="e",pady=10)
        win.update_idletasks()
        width=max(520,win.winfo_reqwidth()); height=max(620,win.winfo_reqheight())
        screen_w=win.winfo_screenwidth(); screen_h=win.winfo_screenheight()
        x=max(0,(screen_w-width)//2); y=max(0,(screen_h-height)//2)
        win.geometry(f"{width}x{height}+{x}+{y}")
        win.lift(); win.focus_force()
        name_entry.focus_set()
    def change_password(self):
        old=simpledialog.askstring("Current password","Current password:",show="*",parent=self)
        row=self.c.execute("SELECT value FROM settings WHERE key='admin_hash'").fetchone()
        if not row or not verify_password(old or "",row["value"]): messagebox.showerror("Error","Current password is incorrect."); return
        new=simpledialog.askstring("New password","New password (minimum 12 characters):",show="*",parent=self)
        if not new:return
        if len(new)<12:messagebox.showerror("Weak password","Use at least 12 characters.");return
        self.c.execute("UPDATE settings SET value=? WHERE key='admin_hash'",(password_hash(new),)); add_audit(self.c,"CHANGE ADMIN PASSWORD","Password changed"); self.c.commit()
    def backup(self):
        dest=filedialog.askdirectory(title="Choose backup folder")
        if not dest:return
        target=Path(dest)/f"HiringLedgerBackup_{datetime.now():%Y%m%d_%H%M%S}"
        try: shutil.copytree(BASE,target); messagebox.showinfo("Backup complete",f"Backup saved to {target}")
        except Exception as e:messagebox.showerror("Backup failed",str(e))

if __name__=="__main__":
    App().mainloop()