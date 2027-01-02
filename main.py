"""V-CORE - offline-first Windows desktop application."""
from __future__ import annotations
import os, sys, sqlite3, shutil, hashlib, hmac, secrets, calendar, csv, json, subprocess, platform, base64, io, webbrowser
from pathlib import Path
from datetime import date, datetime
import tkinter as tk
import tkinter.font as tkfont
import ctypes
from tkinter import ttk, filedialog, messagebox, simpledialog
from tkcalendar import Calendar as TkCalendar

APP_NAME = "V-CORE"
APP_FONT = "JetBrains Mono"


def _resource_path(relative_path):
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / relative_path


def register_bundled_fonts():
    """Load bundled fonts privately for this process; never install system-wide."""
    if sys.platform != "win32":
        return []
    font_dir = _resource_path("assets/fonts")
    if not font_dir.is_dir():
        return []
    loaded = []
    try:
        gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)
        add_font = gdi32.AddFontResourceExW
        add_font.argtypes = [ctypes.c_wchar_p, ctypes.c_uint, ctypes.c_void_p]
        add_font.restype = ctypes.c_int
        for font_file in sorted(font_dir.glob("*.ttf")):
            if add_font(str(font_file), 0x10, None):  # FR_PRIVATE
                loaded.append(str(font_file))
    except Exception:
        return loaded
    return loaded


def apply_default_tk_fonts(root, family=APP_FONT):
    """Apply the application font to Tk's shared named fonts and menus."""
    for name in ("TkDefaultFont", "TkTextFont", "TkFixedFont", "TkMenuFont",
                 "TkHeadingFont", "TkCaptionFont", "TkSmallCaptionFont",
                 "TkIconFont", "TkTooltipFont"):
        try:
            tkfont.nametofont(name, root=root).configure(family=family)
        except tk.TclError:
            pass
BASE = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "HiringLedgerPro"
FILES = BASE / "files"
RESUMES = FILES / "resumes"
PHOTOS = FILES / "photos"
TICKETS = FILES / "tickets"
DB = BASE / "hiring_ledger.db"
BASE.mkdir(parents=True, exist_ok=True); RESUMES.mkdir(parents=True, exist_ok=True); PHOTOS.mkdir(parents=True, exist_ok=True); TICKETS.mkdir(parents=True, exist_ok=True)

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
    CREATE TABLE IF NOT EXISTS import_batches(
        id INTEGER PRIMARY KEY,
        filename TEXT NOT NULL,
        source_path TEXT NOT NULL DEFAULT '',
        imported_at TEXT NOT NULL,
        worker_count INTEGER NOT NULL DEFAULT 0
    );
    CREATE TABLE IF NOT EXISTS workers(id INTEGER PRIMARY KEY, archived INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL, imported_batch_id INTEGER REFERENCES import_batches(id));
    CREATE TABLE IF NOT EXISTS worker_status_tracking(
        worker_id INTEGER PRIMARY KEY REFERENCES workers(id) ON DELETE CASCADE,
        runaway_since TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS fields(id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL, kind TEXT NOT NULL, visible INTEGER NOT NULL DEFAULT 1, position INTEGER NOT NULL, standard INTEGER NOT NULL DEFAULT 0, choices TEXT DEFAULT '', archived INTEGER NOT NULL DEFAULT 0);
    CREATE TABLE IF NOT EXISTS values_store(worker_id INTEGER NOT NULL REFERENCES workers(id) ON DELETE CASCADE, field_id INTEGER NOT NULL REFERENCES fields(id), value TEXT, PRIMARY KEY(worker_id,field_id));
    CREATE TABLE IF NOT EXISTS agents(name TEXT PRIMARY KEY, active INTEGER NOT NULL DEFAULT 1, nationality TEXT NOT NULL DEFAULT '', contact_numbers TEXT NOT NULL DEFAULT '[]');
    CREATE TABLE IF NOT EXISTS deleted_agents(name TEXT PRIMARY KEY, deleted_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP);
    CREATE TABLE IF NOT EXISTS resumes(id INTEGER PRIMARY KEY, worker_id INTEGER REFERENCES workers(id), filename TEXT NOT NULL, stored_path TEXT NOT NULL, passport TEXT, name TEXT, badge TEXT, nationality TEXT, uploaded_at TEXT NOT NULL, archived INTEGER NOT NULL DEFAULT 0);
    CREATE TABLE IF NOT EXISTS worker_tickets(worker_id INTEGER PRIMARY KEY REFERENCES workers(id) ON DELETE CASCADE, filename TEXT NOT NULL, stored_path TEXT NOT NULL, uploaded_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS photos(worker_id INTEGER PRIMARY KEY REFERENCES workers(id) ON DELETE CASCADE, path TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY,value TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY, at TEXT NOT NULL, action TEXT NOT NULL, detail TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS row_styles(
        worker_id INTEGER PRIMARY KEY REFERENCES workers(id) ON DELETE CASCADE,
        style_json TEXT NOT NULL DEFAULT '{}'
    );
    CREATE TABLE IF NOT EXISTS column_styles(
        view_name TEXT NOT NULL, column_key TEXT NOT NULL, anchor TEXT NOT NULL DEFAULT 'center',
        style_json TEXT NOT NULL DEFAULT '{}',
        PRIMARY KEY(view_name,column_key)
    );
    CREATE TABLE IF NOT EXISTS cell_styles(
        view_name TEXT NOT NULL, worker_id INTEGER NOT NULL REFERENCES workers(id) ON DELETE CASCADE, column_key TEXT NOT NULL,
        style_json TEXT NOT NULL DEFAULT '{}',
        PRIMARY KEY(view_name,worker_id,column_key)
    );
    CREATE TABLE IF NOT EXISTS view_styles(
        view_name TEXT PRIMARY KEY, style_json TEXT NOT NULL DEFAULT '{}'
    );
    """)
    # Safe additive migration for databases created by earlier V-CORE versions.
    worker_columns = {r[1] for r in c.execute("PRAGMA table_info(workers)")}
    if "imported_batch_id" not in worker_columns:
        c.execute("ALTER TABLE workers ADD COLUMN imported_batch_id INTEGER REFERENCES import_batches(id)")
    column_style_columns = {r[1] for r in c.execute("PRAGMA table_info(column_styles)")}
    if "style_json" not in column_style_columns:
        c.execute("ALTER TABLE column_styles ADD COLUMN style_json TEXT NOT NULL DEFAULT '{}'")

    agent_columns={row["name"] for row in c.execute("PRAGMA table_info(agents)").fetchall()}
    if "agency_name" not in agent_columns: c.execute("ALTER TABLE agents ADD COLUMN agency_name TEXT NOT NULL DEFAULT ''")
    if "nationality" not in agent_columns: c.execute("ALTER TABLE agents ADD COLUMN nationality TEXT NOT NULL DEFAULT ''")
    if "contact_numbers" not in agent_columns: c.execute("ALTER TABLE agents ADD COLUMN contact_numbers TEXT NOT NULL DEFAULT '[]'")
    if not c.execute("SELECT 1 FROM fields LIMIT 1").fetchone():
        for i,(n,k) in enumerate(STANDARD): c.execute("INSERT INTO fields(name,kind,position,standard) VALUES(?,?,?,1)",(n,k,i))
    # Add payment fields to older databases without changing existing worker data.
    existing_fields={str(row["name"]).strip().upper() for row in c.execute("SELECT name FROM fields").fetchall()}
    next_position=int(c.execute("SELECT COALESCE(MAX(position),-1)+1 FROM fields").fetchone()[0])
    for field_name,field_kind in (("PAID BY","text"),("PAYMENT","number"),("COMP","number")):
        if field_name not in existing_fields:
            c.execute("INSERT INTO fields(name,kind,position,standard,visible) VALUES(?,?,?,1,?)",
                      (field_name,field_kind,next_position,0 if field_name=="PAID BY" else 1))
            next_position+=1
    # IMPORTANT: Startup must never reset or delete user data. Database upgrades
    # are additive and preserve workers, values, resumes, photos, agents, audit
    # history, custom fields, and settings. Destructive maintenance belongs in
    # an explicit, confirmed administrator workflow with a verified backup.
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
def is_countable_value(value):
    """Treat the standalone XXX marker as an empty placeholder in every count."""
    cleaned=str(value or "").strip()
    return bool(cleaned) and cleaned.casefold()!="xxx"


def normalized_count_value(value):
    """Normalized value for dashboard status and distinct-value counting."""
    return str(value or "").strip().casefold() if is_countable_value(value) else ""


def purge_empty_worker_records(c):
    """Permanently remove worker rows with no populated fields or linked documents."""
    empty_ids=[row["id"] for row in c.execute(
        "SELECT w.id FROM workers w "
        "WHERE NOT EXISTS (SELECT 1 FROM values_store v WHERE v.worker_id=w.id "
        "AND TRIM(COALESCE(v.value,''))<>'') "
        "AND NOT EXISTS (SELECT 1 FROM resumes r WHERE r.worker_id=w.id) "
        "AND NOT EXISTS (SELECT 1 FROM worker_tickets t WHERE t.worker_id=w.id) "
        "AND NOT EXISTS (SELECT 1 FROM photos p WHERE p.worker_id=w.id)"
    ).fetchall()]
    if empty_ids:
        c.executemany("DELETE FROM workers WHERE id=?",[(wid,) for wid in empty_ids])
        c.commit()
    # Blank value rows are not meaningful saved data; remove them as well.
    c.execute("DELETE FROM values_store WHERE TRIM(COALESCE(value,''))=''")
    c.commit()
    return len(empty_ids)


def plus_months(d,months=6):
    m=d.month-1+months; y=d.year+m//12; m=m%12+1
    return date(y,m,min(d.day,calendar.monthrange(y,m)[1]))
def parse_flexible_date(raw):
    value=str(raw or "").strip()
    if not value:return None
    # Excel imports may serialize a date-only cell as an ISO datetime,
    # for example 2026-06-17T00:00:00. Ignore the time component.
    try:return datetime.fromisoformat(value.replace("Z","+00:00")).date()
    except ValueError:pass
    try:return date.fromisoformat(value)
    except ValueError:pass
    for fmt in ("%d-%m-%Y","%d-%m-%y","%d-%b-%Y","%d-%b-%y","%d-%B-%Y","%d-%B-%y","%d/%m/%Y","%d/%m/%y","%d/%b/%Y","%d/%b/%y","%d/%B/%Y","%d/%B/%y"):
        try:return datetime.strptime(value.upper(),fmt).date()
        except ValueError:pass
    return None

def parse_day_first_date(raw):
    """Parse user-entered dates only in DD-MM-YYYY / DD-MM-YY order."""
    value=str(raw or "").strip()
    if not value:return None
    for fmt in ("%d-%m-%Y","%d-%m-%y","%d-%b-%Y","%d-%b-%y","%d-%B-%Y","%d-%B-%y","%d/%m/%Y","%d/%m/%y","%d/%b/%Y","%d/%b/%y","%d/%B/%Y","%d/%B/%y"):
        try:return datetime.strptime(value.upper(),fmt).date()
        except ValueError:pass
    return None

def date_preferences(c):
    values={r["key"]:r["value"] for r in c.execute("SELECT key,value FROM settings WHERE key IN ('date_year_format','date_month_format','time_format')").fetchall()}
    return {"year":values.get("date_year_format","YYYY"),"month":values.get("date_month_format","NUMERIC"),"time":values.get("time_format","24H")}

def format_date_value(c,raw):
    parsed=parse_flexible_date(raw)
    if parsed is None:return str(raw or "")
    p=date_preferences(c)
    return parsed.strftime("%d-"+("%b" if p["month"]=="LETTERS" else "%m")+"-"+("%y" if p["year"]=="YY" else "%Y")).upper()

def parse_time_value(raw):
    value=str(raw or "").strip().upper()
    if not value:return ""
    for fmt in ("%H:%M","%H.%M","%I:%M %p","%I:%M%p","%I %p"):
        try:return datetime.strptime(value,fmt).strftime("%H:%M")
        except ValueError:pass
    return None

def format_time_value(c,raw):
    parsed=parse_time_value(raw)
    if parsed is None:return str(raw or "")
    if not parsed:return ""
    return datetime.strptime(parsed,"%H:%M").strftime("%I:%M %p" if date_preferences(c)["time"]=="12H" else "%H:%M")

def counters(join):
    try:
        d=parse_flexible_date(join)
        if d is None:return "","",""
        target=plus_months(d);today=date.today()
        return target.isoformat(),str(max(0,(target-today).days)),str(max(0,(today-d).days))
    except Exception:return "","",""
def worker_status_display(status, joining, worker_id, connection):
    """Show inclusive elapsed calendar days inside the existing worker status value."""
    status_text = str(status or "").strip()
    if not status_text or status_text == "—":
        return status_text or "—"
    normalized = status_text.upper()
    start = parse_flexible_date(joining)
    if normalized == "RUNAWAY":
        stopped = connection.execute(
            "SELECT runaway_since FROM worker_status_tracking WHERE worker_id=?",
            (worker_id,)
        ).fetchone() if worker_id is not None else None
        end = parse_flexible_date(stopped["runaway_since"]) if stopped else None
        if start and end:
            return f"{status_text}  |  {max(0, (end - start).days + 1)} DAYS"
        return status_text
    if normalized == "ACTIVE" and start:
        return f"{status_text}  |  {max(0, (date.today() - start).days + 1)} DAYS"
    return status_text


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

    def forget(self, page):
        if isinstance(page, str):
            page = self.nametowidget(page)
        if page not in self._pages:
            return
        page.pack_forget()
        self._pages.remove(page)
        if self._current is page:
            self._current = None

    def nametowidget(self, name):
        for page in self._pages:
            if str(page)==str(name):
                return page
        return super().nametowidget(name)


class App(tk.Tk):
    def __init__(self):
        super().__init__(); self.title(APP_NAME); self.geometry("1450x850"); self.minsize(1050,650)
        # Start maximized (not borderless fullscreen): this fills the screen
        # while preserving the Windows title bar and its minimize, maximize,
        # and close buttons. Restore to maximized after minimizing.
        try:
            self.state("zoomed")
        except tk.TclError:
            try:
                self.attributes("-zoomed", True)
            except tk.TclError:
                pass
        self.bind("<Map>", self._keep_main_window_maximized, add="+")
        self.configure(bg="#000000"); self._bundled_font_files=register_bundled_fonts(); apply_default_tk_fonts(self); self.c=connect()
        # One-time owner-requested ADMIN password reset. Preserve PMT. REC'D and
        # PAID AMT passwords and all worker/payment data; only clear admin_hash.
        admin_reset_marker="admin_password_reset_completed_v1"
        reset_done=self.c.execute("SELECT 1 FROM settings WHERE key=?",(admin_reset_marker,)).fetchone()
        if not reset_done:
            self.c.execute("DELETE FROM settings WHERE key='admin_hash'")
            self.c.execute("INSERT OR REPLACE INTO settings(key,value) VALUES(?,?)",(admin_reset_marker,"1"))
            add_audit(self.c,"ADMIN PASSWORD RESET","ADMIN password cleared at owner's request; payment passwords and business data preserved")
            self.c.commit()
        purge_empty_worker_records(self.c); self.admin=False; self.current_view="ALL"; self.selected_id=None; self.undo_stack=[]; self.entry_undo_history={}
        self.colors={"navy":"#000000","navy2":"#000000","teal":"#242424","bg":"#000000","panel":"#000000","ink":"#FFFFFF","muted":"#FFFFFF","line":"#333333","soft":"#202020"}
        self.style=ttk.Style(self); self.style.theme_use("clam")
        self.style.configure(".",font=(APP_FONT,10),background=self.colors["bg"],foreground=self.colors["ink"])
        self.style.configure("TFrame",background=self.colors["bg"])
        self.style.configure("TLabel",background=self.colors["bg"],foreground=self.colors["ink"],font=(APP_FONT,10))
        self.style.configure("TButton",font=(APP_FONT,9),padding=(12,8),background="#242424",foreground="#FFFFFF",borderwidth=0)
        self.style.map("TButton",background=[("active","#3A3A3A"),("pressed","#505050")],foreground=[("active","#FFFFFF"),("pressed","#FFFFFF")])
        self.style.configure("Accent.TButton",background="#242424",foreground="#FFFFFF")
        self.style.map("Accent.TButton",background=[("active","#3A3A3A"),("pressed","#505050")],foreground=[("active","#FFFFFF"),("pressed","#FFFFFF")])
        self.style.configure("Treeview",background="#080808",foreground="#FFFFFF",fieldbackground="#080808",rowheight=40,font=(APP_FONT,10),borderwidth=1,relief="solid")
        self.style.configure("Treeview.Heading",background="#292929",foreground="#FFFFFF",font=(APP_FONT,11,"bold"),padding=(10,13),relief="raised",borderwidth=1)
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
            tk.Label(self.header,text="V-CORE",bg="#000000",fg="#FFFFFF",font=(APP_FONT,25,"bold")).pack(side="left",anchor="w")
        right=tk.Frame(self.header,bg="#000000"); right.pack(side="right",fill="y")
        # ADMIN and navigation share the same fixed-size button style.
        admin_slot=tk.Frame(right,bg="#000000",width=112,height=42)
        admin_slot.pack(side="right",anchor="e",pady=(25,0),padx=(0,2))
        admin_slot.pack_propagate(False)
        self.admin_button=tk.Button(admin_slot,text="ADMIN",command=self.admin_login,
                                    bg="#292929",fg="#FFFFFF",activebackground="#505050",
                                    activeforeground="#FFFFFF",relief="raised",bd=2,
                                    highlightbackground="#858585",highlightthickness=1,
                                    font=(APP_FONT,9,"bold"),cursor="hand2")
        self.admin_button.pack(fill="both",expand=True)
        self.nav=tk.Frame(self.header,bg="#000000")
        self.nav.pack(side="right",fill="y",padx=(0,12))
        refresh_slot=tk.Frame(right,bg="#000000",width=46,height=42)
        refresh_slot.pack(side="right",anchor="e",pady=(25,0),padx=(0,8))
        refresh_slot.pack_propagate(False)
        self.global_refresh_button=tk.Button(
            refresh_slot,text="↻",command=self.refresh_everything,
            bg="#292929",fg="#FFFFFF",activebackground="#505050",
            activeforeground="#FFFFFF",relief="raised",bd=2,
            highlightbackground="#858585",highlightthickness=1,
            font=("Segoe UI Symbol",17,"bold"),cursor="hand2",takefocus=True
        )
        self.global_refresh_button.pack(fill="both",expand=True)
        self.nav_buttons={}
        tk.Frame(self,bg="#444444",height=1).pack(fill="x",padx=26)
        # Keep only a compact action strip here; reclaim the unused vertical space
        # for the worker information cards and the ledger grid.
        self.reserved_header_space=tk.Frame(self,bg="#000000",height=42)
        self.reserved_header_space.pack(fill="x",padx=26)
        self.reserved_header_space.pack_propagate(False)
        # Keep selected-worker resume actions in the reserved upper-right area.
        self.worker_resume_actions=tk.Frame(self.reserved_header_space,bg="#000000")
        resume_button_style=dict(
            bg="#252525",fg="#FFFFFF",activebackground="#454545",
            activeforeground="#FFFFFF",relief="flat",bd=1,
            highlightthickness=1,highlightbackground="#555555",
            font=("Segoe UI",8,"bold"),padx=16,pady=4,
            cursor="arrow",state="disabled"
        )
        self.resume_button=tk.Button(
            self.worker_resume_actions,text="RESUME",
            command=self.open_selected_worker_resume,**resume_button_style
        )
        self.resume_button.pack(side="left",padx=(0,6))
        self.ticket_button=tk.Button(
            self.worker_resume_actions,text="TICKET",
            command=self.show_selected_worker_ticket_details,**resume_button_style
        )
        self.ticket_button.pack(side="left",padx=(0,6))
        self.download_button=tk.Button(
            self.worker_resume_actions,text="DOWNLOAD",
            command=self.download_selected_worker_resume,**resume_button_style
        )
        self.download_button.pack(side="left",padx=(0,6))
        self.delete_worker_button=tk.Button(
            self.worker_resume_actions,text="DELETE",
            command=lambda:self.delete_selected_workers(self.current_view),
            **resume_button_style
        )
        self.delete_worker_button.pack(side="left",padx=(0,2))
        # Use a plain page stack instead of ttk.Notebook so no secondary
        # agent/options tab strip can appear under the main navigation.
        self.nb=PageStack(self); self.nb.pack(fill="both",expand=True,padx=26,pady=(0,18))
        self.pages={}
        # Track every tksheet so a click elsewhere in the application clears
        # stale blue cell/column selection outlines consistently.
        self._selection_sheets=[]
        self.bind_all("<Button-1>",self._dismiss_other_sheet_selections,add="+")
        self.global_search_var=tk.StringVar()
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

    def _register_selection_sheet(self, sheet):
        """Register a table for application-wide stale-selection dismissal."""
        if sheet not in self._selection_sheets:
            self._selection_sheets.append(sheet)

    def _dismiss_other_sheet_selections(self, event=None):
        """Clear table selection when the user clicks outside that table."""
        widget=getattr(event,"widget",None)
        clicked_sheet=None
        try:
            current=widget
            while current is not None:
                for candidate in tuple(self._selection_sheets):
                    try:
                        if current is candidate:
                            clicked_sheet=candidate
                            break
                    except Exception:
                        continue
                if clicked_sheet is not None:
                    break
                current=getattr(current,"master",None)
        except Exception:
            clicked_sheet=None
        for sheet in tuple(self._selection_sheets):
            if sheet is clicked_sheet:
                continue
            try:
                sheet.deselect("all")
            except (tk.TclError,AttributeError,TypeError):
                try:
                    sheet.deselect()
                except Exception:
                    pass
        return None

    def show_popup_menu(self, items, x, y):
        """Show a shared Windows 11-inspired popup menu for every application dropdown."""
        popup = tk.Toplevel(self)
        popup.withdraw()
        popup.overrideredirect(True)
        popup.configure(bg="#454545")
        try:
            popup.attributes("-topmost", True)
            popup.attributes("-alpha", 0.98)
        except tk.TclError:
            pass
        outer = tk.Frame(popup, bg="#454545", padx=1, pady=1)
        outer.pack(fill="both", expand=True)
        panel = tk.Frame(outer, bg="#202020", padx=4, pady=5)
        panel.pack(fill="both", expand=True)
        font = ("Segoe UI", 10)
        for item in items:
            if item is None:
                tk.Frame(panel, bg="#454545", height=1).pack(fill="x", padx=8, pady=5)
                continue
            label, command = item[0], item[1]
            detail = item[2] if len(item) > 2 else ""
            row = tk.Frame(panel, bg="#202020", cursor="hand2")
            row.pack(fill="x")
            name_label = tk.Label(row, text=label, anchor="w", justify="left",
                                  bg="#202020", fg="#F4F4F4", padx=12, pady=7,
                                  font=font, cursor="hand2", bd=0)
            name_label.pack(side="left", fill="x", expand=True)
            if detail:
                tk.Label(row, text=detail, anchor="e", bg="#202020", fg="#A9DCCB",
                         padx=12, pady=7, font=("Segoe UI", 9, "bold"),
                         cursor="hand2", bd=0).pack(side="right")
            def hover(color, target=row):
                target.configure(bg=color)
                for child in target.winfo_children():
                    child.configure(bg=color)
            row.bind("<Enter>", lambda e, w=row: hover("#343434", w))
            row.bind("<Leave>", lambda e, w=row: hover("#202020", w))
            for child in row.winfo_children():
                child.bind("<Enter>", lambda e, w=row: hover("#343434", w))
                child.bind("<Leave>", lambda e, w=row: hover("#202020", w))
            def invoke(callback=command):
                try:
                    popup.grab_release()
                except tk.TclError:
                    pass
                try:
                    popup.destroy()
                except tk.TclError:
                    pass
                callback()
            row.bind("<ButtonRelease-1>", lambda e, fn=invoke: fn())
            for child in row.winfo_children():
                child.bind("<ButtonRelease-1>", lambda e, fn=invoke: fn())
        popup.bind("<Escape>", lambda e: popup.destroy())
        popup.bind("<Button-1>", lambda e: popup.destroy()
                   if e.widget is popup or e.widget is outer or e.widget is panel else None, add="+")
        popup.update_idletasks()
        width = max(180, popup.winfo_reqwidth())
        height = popup.winfo_reqheight()
        screen_w, screen_h = popup.winfo_screenwidth(), popup.winfo_screenheight()
        x = max(4, min(int(x), screen_w - width - 4))
        y = max(4, min(int(y), screen_h - height - 4))
        popup.geometry(f"+{x}+{y}")
        popup.deiconify()
        try:
            popup.grab_set()
            popup.focus_force()
        except tk.TclError:
            pass
        if sys.platform == "win32":
            def apply_windows_menu_chrome():
                try:
                    hwnd = ctypes.windll.user32.GetParent(popup.winfo_id())
                    if not hwnd:
                        hwnd = popup.winfo_id()
                    dwm = ctypes.windll.dwmapi
                    preference = ctypes.c_int(2)
                    dwm.DwmSetWindowAttribute(hwnd, 33, ctypes.byref(preference), ctypes.sizeof(preference))
                    dark = ctypes.c_int(1)
                    dwm.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(dark), ctypes.sizeof(dark))
                    backdrop = ctypes.c_int(3)
                    dwm.DwmSetWindowAttribute(hwnd, 38, ctypes.byref(backdrop), ctypes.sizeof(backdrop))
                except Exception:
                    pass
            popup.after(30, apply_windows_menu_chrome)
        return popup

    def _show_agents_popup(self, anchor):
        items = [("AGENT LIST", self.open_agent_list), None]
        items.extend((row["name"], lambda n=row["name"]: self.show_page(n))
                     for row in self.c.execute("SELECT name FROM agents WHERE active=1 ORDER BY name").fetchall())
        self.show_popup_menu(items, anchor.winfo_rootx(), anchor.winfo_rooty() + anchor.winfo_height() + 3)

    def _show_more_popup(self, anchor):
        items = [("IMPORT", self.import_excel), ("EXPORT", self.export_csv), ("DELETE WORKER", self.archive_worker), None, ("DELETE", self.open_imported_files_delete_window)]
        self.show_popup_menu(items, anchor.winfo_rootx(), anchor.winfo_rooty() + anchor.winfo_height() + 3)

    def build_navigation(self):
        for child in self.nav.winfo_children(): child.destroy()
        self.nav_buttons={}

        # All navigation controls use matching fixed-size slots.
        slot_width=112
        slot_height=42
        def make_slot():
            holder=tk.Frame(self.nav,bg="#000000",width=slot_width,height=slot_height)
            holder.pack(side="left",padx=(0,6),pady=(25,0))
            holder.pack_propagate(False)
            return holder

        def button_style():
            return dict(bg="#292929",fg="#FFFFFF",activebackground="#505050",
                        activeforeground="#FFFFFF",relief="raised",bd=2,
                        highlightbackground="#858585",highlightthickness=1,
                        font=(APP_FONT,9,"bold"),cursor="hand2")

        def nav_button(label,target,key=None):
            command=self.edit_worker if target=="__EDIT_SELECTED_WORKER__" else lambda n=target:self.show_page(n)
            holder=make_slot()
            widget=tk.Button(holder,text=label,command=command,**button_style())
            widget.pack(fill="both",expand=True)
            self.nav_buttons[key or target]=widget

        nav_button("DASHBOARD","DASHBOARD")
        nav_button("CORE","CORE")

        agents_holder=make_slot()
        agents=tk.Button(agents_holder,text="AGENTS  ▾",
                         command=lambda:self._show_agents_popup(agents),**button_style())
        agents.pack(fill="both",expand=True)
        self.nav_buttons["AGENTS"]=agents

        add_holder=make_slot()
        add_widget=tk.Button(add_holder,text="+ ADD",command=self.add_worker,**button_style())
        add_widget.pack(fill="both",expand=True)
        self.nav_buttons["+ ADD"]=add_widget

        nav_button("EDIT","__EDIT_SELECTED_WORKER__",key="EDIT")

        more_holder=make_slot()
        more=tk.Button(more_holder,text="MORE  ▾",
                       command=lambda:self._show_more_popup(more),**button_style())
        more.pack(fill="both",expand=True)
        self.nav_buttons["MORE"]=more

    def _highlight_active_navigation(self,name):
        active_key={
            "DASHBOARD":"DASHBOARD","CORE":"CORE","ALL":"CORE",
            "RESUME LIBRARY":"MORE","SIX-MONTH COUNTDOWN":"MORE",
            "ADMIN SETTINGS":"ADMIN","PAYMENT DETAILS":"MORE",
        }.get(name)
        if active_key is None:
            active_key="AGENTS"
        inactive={"bg":"#292929","fg":"#FFFFFF","activebackground":"#505050",
                  "highlightbackground":"#858585"}
        active={"bg":"#555555","fg":"#FFFFFF","activebackground":"#666666",
                "highlightbackground":"#FFFFFF"}
        for key,widget in self.nav_buttons.items():
            style=active if key==active_key else inactive
            widget.configure(bg=style["bg"],fg=style["fg"],
                             activebackground=style["activebackground"],
                             highlightbackground=style["highlightbackground"])
        if hasattr(self,"admin_button"):
            style=active if active_key=="ADMIN" else inactive
            self.admin_button.configure(bg=style["bg"],fg=style["fg"],
                                         activebackground=style["activebackground"],
                                         highlightbackground=style["highlightbackground"])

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
        # Show resume actions only while a worker ledger is active.
        if hasattr(self,"worker_resume_actions"):
            if name+"_cards" in self.pages:
                self.worker_resume_actions.place(relx=1.0,rely=1.0,anchor="se",y=-3)
            else:
                self.worker_resume_actions.place_forget()
        # Identify the current page by highlighting its navigation button.
        self._highlight_active_navigation(name)


    def _keep_main_window_maximized(self, event=None):
        if event is not None and event.widget is not self:
            return
        try:
            self.after_idle(lambda: self.state("zoomed")
                            if self.winfo_exists() else None)
        except (tk.TclError, RuntimeError):
            pass

    def build_dashboard_page(self):
        f=ttk.Frame(self.nb); self.nb.add(f,text="DASHBOARD"); self.pages["DASHBOARD"]=f
        f.configure(padding=(6,6))

        # Four compact KPI cards per row, with the Payment Ledger panel
        # kept as a distinct vertical shortcut on the right.
        content=tk.Frame(f,bg="#000000")
        content.pack(fill="both",expand=True)
        content.grid_columnconfigure(0,weight=1)
        content.grid_columnconfigure(1,weight=0,minsize=184)
        # Keep a deliberate blank band at the top and let the existing
        # three rows of statistics occupy the lower dashboard area.
        content.grid_rowconfigure(0,weight=1)
        content.grid_rowconfigure(1,weight=4)

        cards_area=tk.Frame(content,bg="#000000")
        cards_area.grid(row=1,column=0,sticky="nsew",padx=(0,10))
        for column in range(4):
            cards_area.grid_columnconfigure(column,weight=1,uniform="dashboard_count_cards")
        for row in range(3):
            cards_area.grid_rowconfigure(row,weight=1,uniform="dashboard_count_rows")
        self._dashboard_count_labels={}
        self._dashboard_status_summary_labels={}
        self._dashboard_card_specs=(
            ("TOTAL","TOTAL","Σ"),("ACTIVE","ACTIVE","✓"),
            ("RUNAWAY","RUNAWAY","!"),
            ("REPLACED / CANCELLED / REJECTED / REFUSE","REPLACED / CANCELLED / REJECTED / REFUSE","R"),
            ("TICKET NOTIFICATION","TICKET NOTIFICATION","✉"),("CATEGORY","CATEGORY","▦"),
            ("NATIONALITY","NATIONALITY","◎"),("COMPANY DETAILS","COMPANY DETAILS","▤"),
            ("WAITING FOR LC","WAITING FOR LC","M"),("WAITING FOR E-VISA","WAITING FOR E-VISA","V"),
            ("IMMIGRATION PENDING","IMMIGRATION PENDING","I"),("6 MONTH PERIOD","6 MONTH PERIOD","6"),
        )
        card_bg="#000000"; icon_bg="#151515"
        for index,(key,label,glyph) in enumerate(self._dashboard_card_specs):
            row_index,column=index//4,index%4
            card=tk.Frame(cards_area,bg=card_bg,highlightbackground="#777777",
                          highlightthickness=1,height=96,bd=0)
            card.grid(row=row_index,column=column,sticky="nsew",padx=4,pady=4)
            card.grid_propagate(False)
            top=tk.Frame(card,bg=card_bg,bd=0)
            top.pack(fill="x",padx=10,pady=(6,0))
            icon_tile=tk.Frame(top,bg=icon_bg,width=30,height=30,bd=0)
            icon_tile.pack(side="left"); icon_tile.pack_propagate(False)
            tk.Label(icon_tile,text=glyph,bg=icon_bg,fg="#FFFFFF",
                     font=(APP_FONT,12,"bold")).pack(expand=True)
            ring=tk.Frame(top,bg=card_bg,width=27,height=27,
                          highlightbackground="#BDBDBD",highlightthickness=1,bd=0)
            ring.pack(side="right",pady=1); ring.pack_propagate(False)
            ring_action=tk.Label(ring,text="➜",bg=card_bg,fg="#FFFFFF",
                                 font=(APP_FONT,10,"bold"),cursor="hand2")
            ring_action.pack(expand=True)
            ring.bind("<Button-1>",lambda event,k=key:self.open_dashboard_card(k))
            ring_action.bind("<Button-1>",lambda event,k=key:self.open_dashboard_card(k))
            tk.Label(card,text=label,bg=card_bg,fg="#FFFFFF",
                     font=(APP_FONT,8,"bold"),anchor="w").pack(fill="x",padx=10,pady=(4,0))
            count_color={
                "TOTAL":"#20BCEB","ACTIVE":"#35D06A",
                "RUNAWAY":"#FFD43B","REPLACED / CANCELLED / REJECTED / REFUSE":"#FF4545",
            }.get(key,"#F0F2F4")
            number=tk.Label(card,text="0",bg=card_bg,fg=count_color,
                            font=(APP_FONT,18,"bold"),anchor="w")
            number.pack(fill="x",padx=10,pady=(0,1))
            if key=="REPLACED / CANCELLED / REJECTED / REFUSE":
                summary=tk.Label(card,text="REPLACED 0  •  CANCELLED 0  •  REJECTED 0  •  REFUSE 0",
                                 bg=card_bg,fg="#C8C8C8",font=(APP_FONT,6,"bold"),anchor="w")
                summary.pack(fill="x",padx=10,pady=(0,1))
                self._dashboard_status_summary_labels[key]=summary
            tk.Frame(card,bg="#3A3A3A",height=1,bd=0).pack(
                fill="x",side="bottom",padx=9,pady=(0,3))
            tk.Label(card,text="LIVE WORKER COUNT",bg=card_bg,fg="#66717D",
                     font=(APP_FONT,6),anchor="w").pack(
                fill="x",side="bottom",padx=10,pady=(0,1))
            self._dashboard_count_labels[key]=number

        # Three image-only shortcuts: transparent Mail, Payment and Guest artwork.
        # Keep the existing narrow right-side panel; no captions or decorative text.
        payment=tk.Frame(content,bg="#000000",highlightbackground="#777777",
                         highlightthickness=1,bd=0)
        payment.grid(row=1,column=1,sticky="nsew",padx=(0,1),pady=1)
        payment.grid_columnconfigure(0,weight=1)
        for r in range(3):
            payment.grid_rowconfigure(r,weight=1,uniform="dashboard_shortcuts")

        try:
            from PIL import Image, ImageTk
            # Matching icon artwork is generated locally; only these three shortcuts use it.
            from dashboard_icon_art import (
                PAYMENT_LEDGER_ICON_B64, MAIL_ICON_B64, GUEST_ICON_B64
            )

            shortcut_specs = (
                ("MAIL", MAIL_ICON_B64, self.open_mail_compose),
                ("PAYMENT", PAYMENT_LEDGER_ICON_B64, self.open_payment_details),
                ("GUEST", GUEST_ICON_B64, self.open_guest_records_placeholder),
            )
            self.dashboard_shortcut_images = []
            self.dashboard_shortcut_tiles = []
            for row, (name, encoded, command) in enumerate(shortcut_specs):
                # Transparent, borderless artwork is enlarged and centered on dashboard black.
                # outline, border or surrounding square.
                icon=Image.open(io.BytesIO(base64.b64decode(encoded))).convert("RGBA")
                icon.thumbnail((126,126),Image.Resampling.LANCZOS)
                photo=ImageTk.PhotoImage(icon)
                self.dashboard_shortcut_images.append(photo)
                image_label=tk.Label(payment,image=photo,bg="#000000",bd=0,
                                     highlightthickness=0,cursor="hand2")
                image_label.grid(row=row,column=0,padx=8,pady=10,sticky="nsew")
                image_label.bind("<Button-1>",lambda event,action=command:action())
                self.dashboard_shortcut_tiles.append(image_label)
        except Exception as exc:
            # Keep the dashboard usable if an optional bundled image cannot load.
            fallback_specs = (
                ("✉", self.open_mail_compose),
                ("$", self.open_payment_details),
                ("●", self.open_guest_records_placeholder),
            )
            for row,(glyph,command) in enumerate(fallback_specs):
                label=tk.Label(payment,text=glyph,bg="#000000",fg="#FFFFFF",
                               font=(APP_FONT,48,"bold"),bd=0,highlightthickness=0,cursor="hand2")
                label.grid(row=row,column=0,padx=8,pady=10,sticky="nsew")
                label.bind("<Button-1>",lambda event,action=command:action())
        self.refresh_dashboard()


    def _dashboard_worker_data(self):
        fields=field_rows(self.c)
        workers=self.c.execute("SELECT id FROM workers WHERE archived=0 ORDER BY id").fetchall()
        result=[]
        for row in workers:
            wid=row["id"]
            all_values={str(field["name"]):str(getv(self.c,wid,field["id"]) or "").strip() for field in fields}
            by_upper={key.strip().upper():value for key,value in all_values.items()}
            def first(*names):
                for name in names:
                    value=by_upper.get(name.upper(),"")
                    if value:return value
                return ""
            values={
                "BADGE":first("BADGE"),"NAME":first("NAME"),
                "PASSPORT NUMBER":first("PASSPORT","PASSPORT NUMBER","PPT NO","PPT NO."),
                "PASSPORT EXPIRY DATE":first("PASSPORT EXPIRY DATE","PPT EXPIRY","PPT EXP"),
                "NATIONALITY":first("NAT","NATIONALITY"),"CATEGORY":first("CATEGORY","CAT"),
                "AGENT":first("AGENT"),"RESUME SUBMISSION DATE":first("RESUME SUBMISSION DATE"),
                "COMPANY NAME":first("COMPANY","COMPANY NAME"),"MOL SIGNED DATE":first("MOL SIGNED DATE"),
                "E-VISA STATUS":first("E-VISA STATUS","EVISA STATUS"),
                "E-VISA EXPIRE DATE":first("E-VISA EXPIRE DATE","EVISA EXPIRY DATE","E VISA EXPIRY DATE"),
                "IMMIGRATION STATUS":first("IMMIGRATION STATUS"),"ARRIVED DATE":first("ARRIVED DATE"),
                "JOINING DATE":first("JOINING DATE"),
                "WORKER STATUS":first("STATUS","WORKER STATUS","WORK STATUS"),
            }
            ticket=self.c.execute("SELECT 1 FROM worker_tickets WHERE worker_id=?",(wid,)).fetchone()
            values["TICKET DETAILS"]="AVAILABLE" if ticket else ""
            joining=values["JOINING DATE"]; milestone=""
            if joining:
                try:
                    target,remaining,_elapsed=counters(joining)
                    if target:milestone="REACHED" if date.fromisoformat(target)<=date.today() else "UPCOMING"
                except (TypeError,ValueError):pass
            values["6 MONTH MILE STONE"]=milestone
            result.append({"id":wid,"values":values,"all_values":all_values})
        return result

    def _dashboard_ticket_arrival(self,item):
        values={str(k).strip().upper():str(v or '').strip() for k,v in item.get('all_values',{}).items()}
        raw_date=values.get('TICKET DATE') or values.get('ARRIVAL DATE') or values.get('FLIGHT DATE')
        raw_time=values.get('TICKET TIME') or values.get('ARRIVAL TIME') or values.get('FLIGHT TIME') or ''
        if not raw_date:return None
        parsed=None
        for fmt in ('%Y-%m-%d','%d/%m/%Y','%d-%m-%Y','%d.%m.%Y','%d %b %Y','%d-%b-%Y','%d %B %Y'):
            try:parsed=datetime.strptime(raw_date,fmt).date();break
            except ValueError:pass
        if parsed is None:
            try:parsed=datetime.fromisoformat(raw_date).date()
            except (ValueError,TypeError):return None
        clock=None
        for fmt in ('%H:%M','%H:%M:%S','%I:%M %p','%I:%M%p','%I %p'):
            try:clock=datetime.strptime(raw_time,fmt).time();break
            except ValueError:pass
        return datetime.combine(parsed,clock or datetime.min.time())

    def _dashboard_exception_status(self,item):
        # The worker status is the reason/category shown in the combined
        # exception card. Accept common spelling variants.
        raw=str(item.get('values',{}).get('WORKER STATUS','') or '').strip()
        normalized=' '.join(raw.casefold().replace('_',' ').replace('-',' ').split())
        for status in ('replaced','cancelled','canceled','rejected','refuse','refused'):
            if normalized==status or normalized.startswith(status+' '):
                return 'CANCELLED' if status=='canceled' else ('REFUSE' if status=='refused' else status.upper())
        # Preserve legacy XXX-marked records and show their saved reason if
        # one is present; otherwise classify them as REPLACED.
        all_values=item.get('all_values',{})
        if any(str(value or '').strip().casefold()=='xxx' for value in all_values.values()):
            for field,value in all_values.items():
                if str(field).strip().casefold() in ('reason','status reason','replacement reason','remarks') and str(value or '').strip():
                    return str(value).strip().upper()
            return 'REPLACED'
        return ''

    def _dashboard_is_replaced_refuse(self,item):
        return bool(self._dashboard_exception_status(item))

    def _dashboard_waiting_for_lc(self,item):
        # Read LC-specific fields from the worker's actual saved custom fields.
        # The dashboard label was changed from MOL to LC, so never use the
        # unrelated MOL SIGNED DATE field for this card.
        values={str(k).strip().casefold():str(v or '').strip().casefold()
                for k,v in item.get('all_values',{}).items()}
        waiting_terms=('wait','pending','process')
        for field,value in values.items():
            compact=' '.join(field.replace('_',' ').replace('-',' ').split())
            is_lc_field=(
                compact in ('lc','lc status','labour card','labour card status',
                            'labor card','labor card status','lc application status')
                or 'labour card' in compact or 'labor card' in compact
            )
            if is_lc_field and any(term in value for term in waiting_terms):
                return True
        worker_status=str(item.get('values',{}).get('WORKER STATUS','')).strip().casefold()
        return ('lc' in worker_status or 'labour card' in worker_status or 'labor card' in worker_status) and any(
            term in worker_status for term in waiting_terms
        )

    def _dashboard_card_rows(self,key,rows):
        norm=lambda v:str(v or '').strip().casefold()
        status=lambda x:norm(x['values'].get('WORKER STATUS'))
        if key=='TOTAL':return list(rows)
        if key=='REPLACED / CANCELLED / REJECTED / REFUSE':return [x for x in rows if self._dashboard_is_replaced_refuse(x)]
        rows=[x for x in rows if not self._dashboard_is_replaced_refuse(x)]
        if key=='ACTIVE':return [x for x in rows if status(x)=='active']
        if key=='RUNAWAY':return [x for x in rows if 'runaway' in status(x)]
        if key=='TICKET NOTIFICATION':return [x for x in rows if self._dashboard_ticket_arrival(x)]
        if key=='WAITING FOR LC':return [x for x in rows if self._dashboard_waiting_for_lc(x)]
        if key=='WAITING FOR E-VISA':return [x for x in rows if any(t in norm(x['values'].get('E-VISA STATUS')) for t in ('wait','pending','process')) or ('wait' in status(x) and 'visa' in status(x))]
        if key=='IMMIGRATION PENDING':return [x for x in rows if any(t in norm(x['values'].get('IMMIGRATION STATUS')) for t in ('pending','wait','process'))]
        if key=='6 MONTH PERIOD':return [x for x in rows if x['values'].get('6 MONTH MILE STONE')]
        return list(rows)

    def open_dashboard_card(self,key):
        from tksheet import Sheet
        # Keep workers with any assigned information, even when badge,
        # name or passport is missing. Exclude genuinely empty placeholder
        # database rows so the displayed count matches visible worker records.
        all_rows=self._dashboard_card_rows(key,self._dashboard_worker_data())
        def has_assigned_data(item):
            values=item.get('all_values',{})
            return (any(is_countable_value(value) for value in values.values())
                    or is_countable_value(item.get('values',{}).get('TICKET DETAILS','')))
        rows=[item for item in all_rows if has_assigned_data(item)]
        incomplete=len(all_rows)-len(rows)
        win=tk.Toplevel(self);win.title(key+' | WORKER DETAILS');win.geometry('1180x720');win.minsize(850,520);win.configure(bg='#000000');win.transient(self)
        style=ttk.Style(win)
        try:style.theme_use('clam')
        except tk.TclError:pass
        style.configure('Dash.TCombobox',fieldbackground='#101010',background='#171717',foreground='#F5F7FA',arrowcolor='#D8E0E7',bordercolor='#3B4248',lightcolor='#3B4248',darkcolor='#3B4248',padding=6)
        style.map('Dash.TCombobox',fieldbackground=[('readonly','#101010'),('!disabled','#101010')],foreground=[('readonly','#F5F7FA'),('!disabled','#F5F7FA')],selectbackground=[('readonly','#24594C')],selectforeground=[('readonly','#FFFFFF')],background=[('active','#202020')])
        style.configure('Dash.TEntry',fieldbackground='#101010',foreground='#FFFFFF',insertcolor='#FFFFFF',bordercolor='#3B4248',padding=7)
        outer=tk.Frame(win,bg='#000000');outer.pack(fill='both',expand=True,padx=18,pady=16)
        top=tk.Frame(outer,bg='#080808',highlightbackground='#303030',highlightthickness=1);top.pack(fill='x')
        titlebox=tk.Frame(top,bg='#080808');titlebox.pack(side='left',fill='x',expand=True,padx=18,pady=13)
        tk.Label(titlebox,text=key,bg='#080808',fg='#FFFFFF',font=(APP_FONT,15,'bold')).pack(anchor='w')
        tk.Label(titlebox,text='WORKER RECORDS  /  LIVE DATABASE VIEW',bg='#080808',fg='#A6A6A6',font=(APP_FONT,8,'bold')).pack(anchor='w',pady=(4,0))
        active_filter_box=tk.Frame(top,bg='#080808')
        active_filter_box.pack(side='left',fill='y',expand=True,padx=(20,8),pady=9)
        active_filter_name=tk.Label(active_filter_box,text='',bg='#080808',fg='#FFFFFF',
                                    font=(APP_FONT,10,'bold'))
        active_filter_name.pack(anchor='center')
        active_filter_count=tk.Label(active_filter_box,text='',bg='#080808',fg='#70D9B4',
                                     font=(APP_FONT,9,'bold'))
        active_filter_count.pack(anchor='center',pady=(4,0))
        metric=tk.Frame(top,bg='#080808');metric.pack(side='right',padx=18,pady=11)
        metric_units={'CATEGORY':'CATEGORIES','NATIONALITY':'NATIONALITIES','COMPANY DETAILS':'COMPANIES'}
        if key in metric_units:
            initial_values={str(item['values'].get(field_name,'') or '').strip().casefold()
                            for item in rows
                            for field_name in [{'CATEGORY':'CATEGORY','NATIONALITY':'NATIONALITY','COMPANY DETAILS':'COMPANY NAME'}[key]]
                            if is_countable_value(item['values'].get(field_name,''))}
            initial_metric=f'{len(initial_values):,} {metric_units[key]}'
        else:
            initial_metric=f'{len(rows):,} RECORDS'
        count=tk.Label(metric,text=initial_metric,bg='#101010',fg='#70D9B4',font=(APP_FONT,10,'bold'),padx=12,pady=7,highlightbackground='#343434',highlightthickness=1);count.pack(anchor='e')
        if incomplete:tk.Label(metric,text=f'{incomplete} incomplete record(s) not shown',bg='#080808',fg='#E2B96F',font=(APP_FONT,8)).pack(anchor='e',pady=(5,0))
        toolsbar=tk.Frame(outer,bg='#080808',highlightbackground='#303030',highlightthickness=1);toolsbar.pack(fill='x',pady=(12,10))
        searchvar=tk.StringVar()
        tk.Label(toolsbar,text='SEARCH',bg='#080808',fg='#E4E8EC',font=(APP_FONT,8,'bold')).pack(side='left',padx=(14,8),pady=10)
        search=ttk.Entry(toolsbar,textvariable=searchvar,width=34,style='Dash.TEntry');search.pack(side='left',pady=8)
        tk.Label(toolsbar,text='Name  •  Badge  •  Passport  •  Nationality',bg='#080808',fg='#A9B1B8',font=(APP_FONT,8)).pack(side='left',padx=12)
        category_var=tk.StringVar(value='ALL')
        if key in ('CATEGORY','NATIONALITY','COMPANY DETAILS'):
            field={'CATEGORY':'CATEGORY','NATIONALITY':'NATIONALITY','COMPANY DETAILS':'COMPANY NAME'}[key]
            counts_by={}
            for item in rows:
                value=str(item['values'].get(field,'') or '').strip().upper()
                if is_countable_value(value):counts_by[value]=counts_by.get(value,0)+1
            options=['ALL CATEGORIES' if key=='CATEGORY' else ('ALL NATIONALITIES' if key=='NATIONALITY' else 'ALL COMPANIES')]
            options += [f'{value}  |  {number} WORKERS' for value,number in sorted(counts_by.items(),key=lambda pair:pair[0].casefold())]
            category_var.set(options[0])
            def open_category_options():
                menu_items=[]
                for option in options:
                    if option==options[0]:
                        menu_items.append((option,lambda value=option:select_category(value),""))
                    else:
                        name,number=option.rsplit('  |  ',1)
                        menu_items.append((name,lambda value=option:select_category(value),number))
                self.show_popup_menu(menu_items,filter_button.winfo_rootx(),filter_button.winfo_rooty()+filter_button.winfo_height()+3)
            def select_category(value):
                category_var.set(value)
                populate()
            filter_label='FILTER BY CATEGORY' if key=='CATEGORY' else ('FILTER BY NATIONALITY' if key=='NATIONALITY' else 'FILTER BY COMPANY')
            filter_button=tk.Button(
                toolsbar,text='⚲  '+filter_label,command=open_category_options,
                bg='#242424',fg='#FFFFFF',activebackground='#3A3A3A',
                activeforeground='#FFFFFF',relief='raised',bd=2,
                highlightthickness=1,highlightbackground='#858585',
                font=(APP_FONT,9,'bold'),padx=12,pady=6,cursor='hand2'
            )
            filter_button.pack(side='right',padx=(8,8),pady=6)
        else:field=None;counts_by={};chooser=None
        content=tk.Frame(outer,bg='#000000',highlightbackground='#3A3A3A',highlightthickness=1);content.pack(fill='both',expand=True)
        columns=('sl','badge','name','nationality');titles=('SL','BADGE','NAME','NATIONALITY')
        if key=='REPLACED / CANCELLED / REJECTED / REFUSE':
            columns=('sl','badge','name','nationality','status')
            titles=('SL','BADGE','NAME','NATIONALITY','STATUS')
        if key=='CATEGORY':columns=('sl','badge','name','nationality','category');titles=('SL','BADGE','NAME','NATIONALITY','CATEGORY')
        elif key=='NATIONALITY':columns=('sl','badge','name','nationality');titles=('SL','BADGE','NAME','NATIONALITY')
        elif key in ('WAITING FOR LC','WAITING FOR E-VISA'):columns=('sl','name','passport','nationality');titles=('SL','NAME','PASSPORT NUMBER','NATIONALITY')
        elif key=='TICKET NOTIFICATION':columns=('sl','name','arrival_date','arrival_time','airport','terminal');titles=('SL','NAME','ARRIVAL DATE','ARRIVAL TIME','AIRPORT','TERMINAL')
        elif key=='COMPANY DETAILS':columns=('sl','badge','name','nationality');titles=('SL','BADGE','NAME','NATIONALITY')
        elif key=='6 MONTH PERIOD':columns=('sl','badge','name','nationality','milestone');titles=('SL','BADGE','NAME','NATIONALITY','6 MONTH STATUS')
        sheet=Sheet(content,headers=list(titles),show_row_index=False,theme='dark',font=(APP_FONT,10,'normal'),header_font=(APP_FONT,9,'bold'),default_column_width=160,show_vertical_grid=True,show_horizontal_grid=True,table_bg='#000000',table_fg='#F2F2F2',table_grid_fg='#383838',header_bg='#171717',header_fg='#FFFFFF',header_grid_fg='#555555',header_align='center',table_align='center',default_row_height=34,default_header_height=42,frame_bg='#000000')
        sheet.pack(fill='both',expand=True,padx=1,pady=1)
        self._register_selection_sheet(sheet)
        sheet.enable_bindings('single_select','drag_select','row_select','column_select','ctrl_select','copy')
        # Use the full available table width instead of leaving unused space on the right.
        # Column proportions keep identifiers compact and give worker names the most room.
        column_weights={
            'sl':0.08,'badge':0.20,'name':0.38,'nationality':0.30,
            'passport':0.30,'arrival_date':0.16,'arrival_time':0.15,
            'airport':0.22,'terminal':0.13,'milestone':0.20,'category':0.22,'status':0.28,
        }
        def resize_worker_table(_event=None):
            try:
                available=max(520,content.winfo_width()-28)
                weights=[column_weights.get(col,0.18) for col in columns]
                total=sum(weights) or 1
                widths=[max(58,int(available*weight/total)) for weight in weights]
                # Correct rounding/minimum-width overflow while keeping the right edge filled.
                if sum(widths)>available:
                    widths[-1]=max(58,widths[-1]-(sum(widths)-available))
                else:
                    widths[-1]+=available-sum(widths)
                sheet.set_column_widths(widths)
            except (tk.TclError,ValueError,AttributeError):
                pass
        content.bind('<Configure>',resize_worker_table)
        win.after_idle(resize_worker_table)
        # Default alignment: all headings centered; worker data centered except names, which stay left aligned.
        try:
            sheet.align_header(columns=list(range(len(columns))),align='center',redraw=False)
            sheet.align_columns(columns=[c for c,col in enumerate(columns) if col!='name'],align='center',redraw=False)
            if 'name' in columns:sheet.align_columns(columns=[columns.index('name')],align='w',redraw=False)
        except Exception:pass
        alignbar=tk.Frame(outer,bg='#080808',highlightbackground='#303030',highlightthickness=1);alignbar.pack(fill='x',pady=(0,10))
        hgroup=tk.Frame(alignbar,bg='#080808');hgroup.pack(side='left',padx=(10,5),pady=5)
        tk.Label(hgroup,text='HORIZONTAL:',bg='#080808',fg='#D0D0D0',font=(APP_FONT,8,'bold')).pack(side='left',padx=(0,6))
        vgroup=tk.Frame(alignbar,bg='#080808');vgroup.pack(side='left',padx=8,pady=5)
        tk.Label(vgroup,text='VERTICAL:',bg='#080808',fg='#D0D0D0',font=(APP_FONT,8,'bold')).pack(side='left',padx=(0,6))
        alignment_status=tk.Label(alignbar,text='Select a heading or worker cells',bg='#080808',fg='#A5A5A5',font=(APP_FONT,8))
        alignment_status.pack(side='right',padx=12)
        vertical_modes={}
        header_vertical_modes={c:'middle' for c in range(len(columns))}
        current_data=[]
        def selected_columns():
            try:return {int(c) for c in sheet.get_selected_columns()}
            except Exception:return set()
        def selected_targets():
            targets=set()
            try:targets.update((int(r),int(c)) for r,c in sheet.get_selected_cells())
            except Exception:pass
            try:
                for r in sheet.get_selected_rows():
                    targets.update((int(r),c) for c in range(len(columns)))
            except Exception:pass
            try:
                for c in selected_columns():
                    targets.update((r,int(c)) for r in range(len(current_data)))
            except Exception:pass
            if not targets:
                try:
                    current=sheet.get_currently_selected()
                    if current is not None and getattr(current,'row',None) is not None and getattr(current,'column',None) is not None:
                        targets.add((int(current.row),int(current.column)))
                except Exception:pass
            return {(r,c) for r,c in targets if 0<=r<len(current_data) and 0<=c<len(columns)}
        def apply_horizontal(anchor):
            targets=selected_targets();cols=selected_columns()
            if not targets and not cols:
                alignment_status.configure(text='Select a heading, cell, row or column first',fg='#E3B66D');return
            try:
                if cols:sheet.align_columns(columns=sorted(cols),align=anchor,align_header=True,redraw=False)
                if targets:sheet.align_cells(cells=sorted(targets),align=anchor,redraw=False)
                sheet.refresh()
                alignment_status.configure(text='Horizontal alignment applied to selection',fg='#70D9B4')
            except Exception as exc:
                alignment_status.configure(text='Alignment failed: '+str(exc)[:70],fg='#FF8585')
        def apply_vertical(mode):
            targets=selected_targets();cols=selected_columns()
            if not targets and not cols:
                alignment_status.configure(text='Select a heading, cell, row or column first',fg='#E3B66D');return
            for cell in targets:vertical_modes[cell]=mode
            for col in cols:header_vertical_modes[col]=mode
            try:
                sheet.refresh()
                alignment_status.configure(text='Vertical alignment applied to selection',fg='#70D9B4')
            except Exception as exc:
                alignment_status.configure(text='Alignment failed: '+str(exc)[:70],fg='#FF8585')
        for label,anchor in (('LEFT','w'),('CENTER','center'),('RIGHT','e')):
            tk.Button(hgroup,text=label,command=lambda a=anchor:apply_horizontal(a),bg='#292929',fg='#FFFFFF',activebackground='#444444',activeforeground='#FFFFFF',relief='solid',bd=1,font=(APP_FONT,9,'bold'),padx=11,pady=5).pack(side='left',padx=3)
        for label,mode in (('TOP ALIGN','top'),('MIDDLE ALIGN','middle'),('BOTTOM ALIGN','bottom')):
            tk.Button(vgroup,text=label,command=lambda m=mode:apply_vertical(m),bg='#292929',fg='#FFFFFF',activebackground='#444444',activeforeground='#FFFFFF',relief='solid',bd=1,font=(APP_FONT,9,'bold'),padx=10,pady=5).pack(side='left',padx=3)
        def move_text_items(canvas,items,mode_for_item,top_for_item,bottom_for_item):
            for iid in list(items):
                try:
                    box=canvas.bbox(iid)
                    if not box:continue
                    mode=mode_for_item(iid,box)
                    if not mode:continue
                    top,bottom=top_for_item(iid,box),bottom_for_item(iid,box)
                    text_height=box[3]-box[1];cell_height=bottom-top
                    target=top+3 if mode=='top' else (bottom-3-text_height if mode=='bottom' else top+(cell_height-text_height)/2)
                    delta=target-box[1]
                    if abs(delta)>0.5:
                        coords=canvas.coords(iid)
                        if len(coords)>=2:canvas.coords(iid,coords[0],coords[1]+delta)
                except Exception:pass
        def draw_vertical_alignment(*args,**kwargs):
            result=original_redraw(*args,**kwargs)
            try:
                def body_mode(iid,box):
                    x=(box[0]+box[2])/2;y=(box[1]+box[3])/2
                    r=next((n for n in range(len(sheet.MT.row_positions)-1) if sheet.MT.row_positions[n]<=y<sheet.MT.row_positions[n+1]),None)
                    c=next((n for n in range(len(sheet.MT.col_positions)-1) if sheet.MT.col_positions[n]<=x<sheet.MT.col_positions[n+1]),None)
                    return vertical_modes.get((r,c)) if r is not None and c is not None else None
                move_text_items(sheet.MT,sheet.MT.disp_text,body_mode,
                    lambda iid,box:sheet.MT.row_positions[next(n for n in range(len(sheet.MT.row_positions)-1) if sheet.MT.row_positions[n]<=(box[1]+box[3])/2<sheet.MT.row_positions[n+1])],
                    lambda iid,box:sheet.MT.row_positions[next(n+1 for n in range(len(sheet.MT.row_positions)-1) if sheet.MT.row_positions[n]<=(box[1]+box[3])/2<sheet.MT.row_positions[n+1])])
                def header_mode(iid,box):
                    x=(box[0]+box[2])/2
                    c=next((n for n in range(len(sheet.MT.col_positions)-1) if sheet.MT.col_positions[n]<=x<sheet.MT.col_positions[n+1]),None)
                    return header_vertical_modes.get(c) if c is not None else None
                move_text_items(sheet.CH,sheet.CH.disp_text,header_mode,
                    lambda iid,box:0,
                    lambda iid,box:sheet.CH.current_height)
            except Exception:pass
            return result
        original_redraw=sheet.MT.main_table_redraw_grid_and_text
        sheet.MT.main_table_redraw_grid_and_text=draw_vertical_alignment
        def raw(item,*keys):
            d={str(k).strip().upper():str(v or '').strip() for k,v in item.get('all_values',{}).items()}
            for k in keys:
                if d.get(k.upper()):return d[k.upper()]
            return ''
        def visible_rows():
            query=searchvar.get().strip().casefold();selected=rows
            if field and category_var.get()!=options[0]:
                wanted=category_var.get().rsplit('  |  ',1)[0]
                selected=[item for item in selected if is_countable_value(item['values'].get(field,'')) and str(item['values'].get(field,'') or '').strip()==wanted]
            if query:selected=[item for item in selected if query in ' '.join([str(v or '') for v in item['values'].values()]+list(item.get('all_values',{}).values())).casefold()]
            return selected
        def populate(*_):
            nonlocal current_data
            selected=visible_rows();data=[]
            for index,item in enumerate(selected,1):
                v=item['values']
                if key=='TICKET NOTIFICATION':
                    arrival=self._dashboard_ticket_arrival(item)
                    if arrival is None:continue
                    data.append([index,v.get('NAME',''),arrival.strftime('%d-%m-%Y'),raw(item,'TICKET TIME','ARRIVAL TIME'),raw(item,'AIRPORT'),raw(item,'TERMINAL')])
                elif key in ('WAITING FOR LC','WAITING FOR E-VISA'):data.append([index,v.get('NAME',''),v.get('PASSPORT NUMBER',''),v.get('NATIONALITY','')])
                elif key=='6 MONTH PERIOD':data.append([index,v.get('BADGE',''),v.get('NAME',''),v.get('NATIONALITY',''),v.get('6 MONTH MILE STONE','')])
                elif key=='CATEGORY':data.append([index,v.get('BADGE',''),v.get('NAME',''),v.get('NATIONALITY',''),v.get('CATEGORY','')])
                elif key=='NATIONALITY':data.append([index,v.get('BADGE',''),v.get('NAME',''),v.get('NATIONALITY','')])
                elif key=='REPLACED / CANCELLED / REJECTED / REFUSE':
                    data.append([index,v.get('BADGE',''),v.get('NAME',''),v.get('NATIONALITY',''),self._dashboard_exception_status(item)])
                elif key=='COMPANY DETAILS':data.append([index,v.get('BADGE',''),v.get('NAME',''),v.get('NATIONALITY','')])
                else:data.append([index,v.get('BADGE',''),v.get('NAME',''),v.get('NATIONALITY','')])
            current_data=data
            xxx_row_indices=[r for r,item in enumerate(selected) if self._dashboard_is_replaced_refuse(item)]
            vertical_modes.clear()
            vertical_modes.update({(r,c):'middle' for r in range(len(data)) for c in range(len(columns))})
            header_vertical_modes.clear();header_vertical_modes.update({c:'middle' for c in range(len(columns))})
            # Filtering must preserve the full-width column geometry; only row positions/data change.
            sheet.set_sheet_data(data,redraw=True,reset_row_positions=True,reset_col_positions=False)
            if xxx_row_indices:sheet.highlight_rows(xxx_row_indices,bg="#000000",fg="#FFD84D",redraw=False)
            resize_worker_table()
            try:
                sheet.align_columns(columns=[c for c,col in enumerate(columns) if col!='name'],align='center',redraw=False)
                if 'name' in columns:sheet.align_columns(columns=[columns.index('name')],align='w',redraw=False)
                sheet.align_header(columns=list(range(len(columns))),align='center',redraw=False)
            except Exception:pass
            if field:
                unique_values={str(item['values'].get(field,'') or '').strip().casefold()
                               for item in rows
                               if is_countable_value(item['values'].get(field,''))}
                unit={'CATEGORY':'CATEGORIES','NATIONALITY':'NATIONALITIES','COMPANY DETAILS':'COMPANIES'}[key]
                count.configure(text=f'{len(unique_values):,} {unit}')
            else:
                count.configure(text=f'{len(data):,} RECORDS')
            if field:
                chosen=category_var.get()
                if chosen==options[0]:
                    active_filter_name.configure(text=chosen)
                    active_filter_count.configure(text=f'{len(data):,} WORKERS')
                else:
                    chosen_name=chosen.rsplit('  |  ',1)[0]
                    active_filter_name.configure(text=chosen_name)
                    active_filter_count.configure(text=f'{len(data):,} WORKERS')
            else:
                active_filter_name.configure(text='')
                active_filter_count.configure(text='')
        def refresh_dashboard_popup():
            nonlocal rows, options, counts_by
            self.refresh_everything()
            fresh=self._dashboard_card_rows(key,self._dashboard_worker_data())
            rows[:]=[item for item in fresh if has_assigned_data(item)]
            if field:
                counts_by={}
                for item in rows:
                    value=str(item['values'].get(field,'') or '').strip().upper()
                    if is_countable_value(value):counts_by[value]=counts_by.get(value,0)+1
                options[:]=[
                    'ALL CATEGORIES' if key=='CATEGORY' else
                    ('ALL NATIONALITIES' if key=='NATIONALITY' else 'ALL COMPANIES')
                ]
                options.extend(
                    f'{value}  |  {number} WORKERS'
                    for value,number in sorted(counts_by.items(),key=lambda pair:pair[0].casefold())
                )
                current=category_var.get()
                if current not in options:category_var.set(options[0])
            populate()
        refresh_button=tk.Button(
            toolsbar,text='↻',command=refresh_dashboard_popup,
            bg='#292929',fg='#FFFFFF',activebackground='#505050',
            activeforeground='#FFFFFF',relief='raised',bd=2,
            highlightthickness=1,highlightbackground='#858585',
            font=('Segoe UI Symbol',15,'bold'),width=3,pady=2,cursor='hand2'
        )
        refresh_button.pack(side='right',padx=(4,10),pady=5)
        searchvar.trace_add('write',populate)
        # The category selector is now the FILTER button; do not bind the removed chooser.
        # Populate after the Toplevel and tksheet complete their first
        # geometry pass. A delayed second redraw prevents a blank body on open.
        win.after_idle(populate)
        win.after(120,populate)
        footer=tk.Frame(outer,bg='#000000');footer.pack(fill='x',pady=(10,0))
        tk.Label(footer,text='BLACK WORKSPACE  •  CLEAR ROW AND COLUMN GRID LINES',bg='#000000',fg='#858585',font=(APP_FONT,8)).pack(side='left')
        ttk.Button(footer,text='CLOSE',command=win.destroy).pack(side='right')
        search.focus_set()

    def refresh_dashboard(self):
        if not hasattr(self,"_dashboard_count_labels"):return
        rows=self._dashboard_worker_data()
        replaced_rows=[item for item in rows if self._dashboard_is_replaced_refuse(item)]
        active_rows=[item for item in rows if not self._dashboard_is_replaced_refuse(item)]
        def norm(value):return normalized_count_value(value)
        def has_status(item,*terms):
            value=norm(item["values"].get("WORKER STATUS",""))
            return any(term in value for term in terms)
        def present(item,key):return is_countable_value(item["values"].get(key,""))
        counts={
            "TOTAL":len(rows),
            "REPLACED / CANCELLED / REJECTED / REFUSE":len(replaced_rows),
            "ACTIVE":sum(1 for item in active_rows if norm(item["values"].get("WORKER STATUS"))=="active"),
            "RUNAWAY":sum(1 for item in active_rows if has_status(item,"runaway")),

            "TICKET NOTIFICATION":sum(1 for item in active_rows if self._dashboard_ticket_arrival(item) is not None),
            "CATEGORY":len({norm(item["values"].get("CATEGORY")) for item in active_rows if present(item,"CATEGORY")}),
            "NATIONALITY":len({norm(item["values"].get("NATIONALITY")) for item in active_rows if present(item,"NATIONALITY")}),
            "COMPANY DETAILS":len({norm(item["values"].get("COMPANY NAME")) for item in active_rows if present(item,"COMPANY NAME")}),
            "WAITING FOR LC":sum(1 for item in active_rows if self._dashboard_waiting_for_lc(item)),
            "WAITING FOR E-VISA":sum(1 for item in active_rows if (
                any(term in norm(item["values"].get("E-VISA STATUS")) for term in ("wait","pending","process")) or
                ("wait" in norm(item["values"].get("WORKER STATUS")) and "visa" in norm(item["values"].get("WORKER STATUS")))
            )),
            "IMMIGRATION PENDING":sum(1 for item in active_rows if (
                any(term in norm(item["values"].get("IMMIGRATION STATUS")) for term in ("pending","wait","process"))
            )),
            "6 MONTH PERIOD":sum(1 for item in active_rows if bool(item["values"].get("6 MONTH MILE STONE"))),
        }
        for key,label in self._dashboard_count_labels.items():
            label.configure(text=f"{counts.get(key,0):,}")
        summary=self._dashboard_status_summary_labels.get("REPLACED / CANCELLED / REJECTED / REFUSE")
        if summary is not None:
            buckets={name:sum(1 for item in replaced_rows
                              if self._dashboard_exception_status(item)==name)
                     for name in ("REPLACED","CANCELLED","REJECTED","REFUSE")}
            summary.configure(text="  •  ".join(f"{name} {buckets[name]}" for name in buckets))

    def run_global_search(self):
        # The toolbar entry is intentionally blank until the user types.
        # Read its exact query once, then filter the ALL WORKERS grid.
        query=self.global_search_var.get().strip()
        self.show_page("ALL")
        var=self.pages.get("ALL_search")
        if var is not None:
            var.set(query)
            self.refresh_page("ALL")
            sheet=self.pages.get("ALL_tree")
            if sheet is not None:
                sheet.refresh()

    def clear_global_search(self):
        # Clear both search controls and return directly to the CORE section.
        self.global_search_var.set("")
        var=self.pages.get("ALL_search")
        if var is not None:
            var.set("")
            self.refresh_page("ALL")
            sheet=self.pages.get("ALL_tree")
            if sheet is not None:
                sheet.refresh()
        self.show_page("CORE")

    def open_mail_compose(self):
        """Open the user's default mail application with a blank message."""
        try:
            webbrowser.open("mailto:")
        except Exception as exc:
            messagebox.showerror("Mail", f"Unable to open the default mail application.\\n{exc}", parent=self)

    def open_guest_records_placeholder(self):
        """Guest records are intentionally left unconfigured until the user supplies fields."""
        window=tk.Toplevel(self)
        window.title("GUEST RECORDS")
        window.configure(bg="#000000")
        window.geometry("520x240")
        window.transient(self)
        window.grab_set()
        tk.Label(window,text="GUEST RECORDS",bg="#000000",fg="#FFFFFF",
                 font=(APP_FONT,16,"bold")).pack(pady=(38,12))
        tk.Label(window,text="Guest record fields will be configured when provided.",
                 bg="#000000",fg="#BDBDBD",font=(APP_FONT,9)).pack(pady=8)
        ttk.Button(window,text="CLOSE",command=window.destroy).pack(pady=18)

    def build_payment_page(self):
        from tksheet import Sheet
        f=ttk.Frame(self.nb); self.nb.add(f,text="PAYMENT LEDGER"); self.pages["PAYMENT DETAILS"]=f

        # Use the same native V-CORE sheet presentation and toolbar as the
        # Agents tables. No separate grouped-header or Treeview styling.
        outer=tk.Frame(f,bg="#080808")
        outer.pack(fill="both",expand=True,padx=4,pady=4)
        toolbar=tk.Frame(outer,bg="#080808",highlightbackground="#303030",highlightthickness=1)
        toolbar.pack(fill="x",pady=(0,8))
        self.payment_search_var=tk.StringVar()
        tk.Label(toolbar,text="SEARCH",bg="#080808",fg="#E4E8EC",
                 font=(APP_FONT,8,"bold")).pack(side="left",padx=(12,8),pady=9)
        search=ttk.Entry(toolbar,textvariable=self.payment_search_var,width=34,style="Dash.TEntry")
        search.pack(side="left",pady=7)
        self.payment_search_var.trace_add("write",lambda *_:self.refresh_payment_details())
        tk.Button(toolbar,text="⟳",command=self.refresh_payment_details,bg="#292929",fg="#FFFFFF",
                  activebackground="#444444",activeforeground="#FFFFFF",relief="solid",bd=1,
                  font=(APP_FONT,12,"bold"),padx=12,pady=4).pack(side="right",padx=8,pady=5)

        alignbar=tk.Frame(outer,bg="#080808",highlightbackground="#303030",highlightthickness=1)
        alignbar.pack(fill="x",pady=(0,8))
        hgroup=tk.Frame(alignbar,bg="#080808");hgroup.pack(side="left",padx=(10,5),pady=5)
        tk.Label(hgroup,text="HORIZONTAL:",bg="#080808",fg="#D0D0D0",
                 font=(APP_FONT,8,"bold")).pack(side="left",padx=(0,6))
        vgroup=tk.Frame(alignbar,bg="#080808");vgroup.pack(side="left",padx=8,pady=5)
        tk.Label(vgroup,text="VERTICAL:",bg="#080808",fg="#D0D0D0",
                 font=(APP_FONT,8,"bold")).pack(side="left",padx=(0,6))
        # Payment summary values cover all non-archived workers, regardless of search filter.
        # Two persistent currency summaries, matching the highlighted grouped
        # header treatment requested for Payment Received and Paid Amount.
        self.payment_received_total_var=tk.StringVar(value="$0.00")
        self.payment_paid_total_var=tk.StringVar(value="$0.00")
        # Keep alignment feedback out of the visible toolbar.
        self.payment_alignment_status=tk.Label(alignbar,text="",
                 bg="#080808",fg="#A5A5A5",font=(APP_FONT,7),anchor="w")

        columns=("SL","BADGE","NAME","COMPANY","PAID BY","RECEIVED AMOUNT","AGENT NAME","PAID AMOUNT")
        self._payment_columns=columns
        content=tk.Frame(outer,bg="#000000",highlightbackground="#3A3A3A",highlightthickness=1)
        content.pack(fill="both",expand=True)
        self.payment_sheet=Sheet(
            content,headers=list(columns),show_row_index=False,theme="dark",
            font=(APP_FONT,10,"normal"),header_font=(APP_FONT,9,"bold"),
            default_column_width=150,show_vertical_grid=True,show_horizontal_grid=True,
            table_bg="#000000",table_fg="#F2F2F2",table_grid_fg="#626A73",
            header_bg="#171717",header_fg="#FFFFFF",header_grid_fg="#626A73",
            header_align="center",table_align="center",default_row_height=34,
            default_header_height=42,frame_bg="#000000"
        )
        self.payment_sheet.pack(fill="both",expand=True,padx=1,pady=1)
        self._register_selection_sheet(self.payment_sheet)

        # Amount-only panels share the exact column boundaries of their
        # corresponding payment groups. Borders use one consistent stroke.
        summary_canvas=tk.Canvas(outer,bg="#080808",height=42,bd=0,
                                 highlightthickness=0,relief="flat")
        summary_canvas.pack(fill="x",before=content,pady=(0,2))
        def draw_payment_summary(event=None):
            try:
                positions=list(self.payment_sheet.MT.col_positions)
                if len(positions)<9:return
                summary_canvas.delete("payment_summary")
                summary_canvas.configure(scrollregion=(0,0,max(positions[-1],summary_canvas.winfo_width()),42))
                groups=[
                    (positions[4],positions[6],"#102B43","#31516D",self.payment_received_total_var),
                    (positions[6],positions[8],"#34383E","#62666C",self.payment_paid_total_var)
                ]
                for left,right,panel_fill,border,var in groups:
                    if right<=left:continue
                    summary_canvas.create_rectangle(left,1,right-1,40,
                        fill=panel_fill,outline=border,width=1,tags="payment_summary")
                    summary_canvas.create_text((left+right)/2,21,text=var.get(),
                        anchor="center",fill="#FFFFFF",font=(APP_FONT,12,"bold"),
                        tags="payment_summary")
            except (tk.TclError,AttributeError,IndexError,TypeError):pass
        self._draw_payment_summary=draw_payment_summary
        self.payment_received_total_var.trace_add("write",lambda *_:draw_payment_summary())
        self.payment_paid_total_var.trace_add("write",lambda *_:draw_payment_summary())
        self.payment_sheet.MT.bind("<Configure>",draw_payment_summary,add="+")
        self.payment_sheet.bind("<Configure>",draw_payment_summary,add="+")
        self.after_idle(draw_payment_summary)

        # Dedicated grouped header restores the PMT. REC'D / PAID AMT labels
        # above the native two-column headers, using the same column geometry.
        group_header=tk.Canvas(outer,bg="#080808",height=30,bd=0,
                               highlightthickness=0,relief="flat")
        group_header.pack(fill="x",before=content,pady=(0,0))
        def draw_payment_group_header(event=None):
            try:
                positions=list(self.payment_sheet.MT.col_positions)
                if len(positions)<9:return
                group_header.delete("payment_group_header")
                group_header.configure(scrollregion=(0,0,max(positions[-1],group_header.winfo_width()),30))
                groups=[
                    (positions[4],positions[6],"PMT. REC'D","#102B43","#31516D"),
                    (positions[6],positions[8],"PAID AMT","#34383E","#62666C")
                ]
                for left,right,label,fill,border in groups:
                    if right<=left:continue
                    group_header.create_rectangle(left,0,right-1,29,fill=fill,
                        outline=border,width=1,tags="payment_group_header")
                    group_header.create_text((left+right)/2,15,text=label,
                        anchor="center",fill="#FFFFFF",font=(APP_FONT,10,"bold"),
                        tags="payment_group_header")
                # Keep the PAID AMT group title uninterrupted; the native
                # table header below retains the AGENT NAME / PAID AMOUNT divider.
            except (tk.TclError,AttributeError,IndexError,TypeError):pass
        self._draw_payment_group_header=draw_payment_group_header
        self.payment_sheet.MT.bind("<Configure>",draw_payment_group_header,add="+")
        self.payment_sheet.bind("<Configure>",draw_payment_group_header,add="+")
        self.after_idle(draw_payment_group_header)
        def open_payment_group_from_panel(event):
            try:
                positions=list(self.payment_sheet.MT.col_positions)
                x=group_header.canvasx(event.x)
                if len(positions)>=9:
                    if positions[4] <= x < positions[6]:
                        self.open_protected_payment_window("received")
                    elif positions[6] <= x < positions[8]:
                        self.open_protected_payment_window("paid")
            except (tk.TclError,AttributeError,IndexError,TypeError):
                pass
        group_header.bind("<Button-1>",open_payment_group_from_panel,add="+")
        summary_canvas.bind("<Button-1>",open_payment_group_from_panel,add="+")

        self.payment_sheet.enable_bindings("single_select","drag_select","row_select",
                                           "column_select","ctrl_select","copy")
        self._payment_vertical_modes={}
        self._payment_header_vertical={i:"middle" for i in range(len(columns))}
        self._payment_data=[]

        def selected_columns():
            try:return {int(c) for c in self.payment_sheet.get_selected_columns()}
            except Exception:return set()
        def selected_targets():
            targets=set()
            try:targets.update((int(r),int(c)) for r,c in self.payment_sheet.get_selected_cells())
            except Exception:pass
            try:
                for r in self.payment_sheet.get_selected_rows():
                    targets.update((int(r),c) for c in range(len(columns)))
            except Exception:pass
            try:
                for c in selected_columns():
                    targets.update((r,int(c)) for r in range(len(self._payment_data)))
            except Exception:pass
            if not targets:
                try:
                    cur=self.payment_sheet.get_currently_selected()
                    if cur is not None and getattr(cur,"row",None) is not None and getattr(cur,"column",None) is not None:
                        targets.add((int(cur.row),int(cur.column)))
                except Exception:pass
            return {(r,c) for r,c in targets if 0<=r<len(self._payment_data) and 0<=c<len(columns)}

        def clear_payment_column_highlight(event=None):
            # A body click should dismiss the previous full-column blue
            # selection. Header clicks remain available for selecting columns.
            if selected_columns():
                try:self.after_idle(lambda:self.payment_sheet.deselect(redraw=True))
                except (tk.TclError,AttributeError):pass
        self.payment_sheet.MT.bind("<Button-1>",clear_payment_column_highlight,add="+")
        def apply_horizontal(anchor):
            targets=selected_targets(); cols=selected_columns()
            if not targets and not cols:
                self.payment_alignment_status.configure(text="Select a heading, cell, row or column",fg="#E3B66D");return
            try:
                if cols:self.payment_sheet.align_columns(columns=sorted(cols),align=anchor,align_header=True,redraw=False)
                if targets:self.payment_sheet.align_cells(cells=sorted(targets),align=anchor,redraw=False)
                self.payment_sheet.refresh()
                self.payment_alignment_status.configure(text="Horizontal alignment applied",fg="#70D9B4")
            except Exception as exc:
                self.payment_alignment_status.configure(text="Alignment failed: "+str(exc)[:55],fg="#FF8585")

        def apply_vertical(mode):
            targets=selected_targets(); cols=selected_columns()
            if not targets and not cols:
                self.payment_alignment_status.configure(text="Select a heading, cell, row or column",fg="#E3B66D");return
            for cell in targets:self._payment_vertical_modes[cell]=mode
            for col in cols:self._payment_header_vertical[col]=mode
            self.payment_sheet.refresh()
            self.payment_alignment_status.configure(text="Vertical alignment applied",fg="#70D9B4")

        def move_payment_text(canvas,items,mode_for_item,top_for_item,bottom_for_item):
            for iid in list(items):
                try:
                    box=canvas.bbox(iid)
                    if not box:continue
                    mode=mode_for_item(iid,box)
                    if not mode:continue
                    top,bottom=top_for_item(iid,box),bottom_for_item(iid,box)
                    text_height=box[3]-box[1];cell_height=bottom-top
                    target=top+3 if mode=="top" else (bottom-3-text_height if mode=="bottom" else top+(cell_height-text_height)/2)
                    coords=canvas.coords(iid)
                    if len(coords)>=2 and abs(target-box[1])>0.5:canvas.coords(iid,coords[0],coords[1]+target-box[1])
                except Exception:pass
        original_payment_redraw=self.payment_sheet.MT.main_table_redraw_grid_and_text
        def draw_payment_vertical(*args,**kwargs):
            result=original_payment_redraw(*args,**kwargs)
            try:
                def body_mode(iid,box):
                    x=(box[0]+box[2])/2;y=(box[1]+box[3])/2
                    rr=next((n for n in range(len(self.payment_sheet.MT.row_positions)-1) if self.payment_sheet.MT.row_positions[n]<=y<self.payment_sheet.MT.row_positions[n+1]),None)
                    cc=next((n for n in range(len(self.payment_sheet.MT.col_positions)-1) if self.payment_sheet.MT.col_positions[n]<=x<self.payment_sheet.MT.col_positions[n+1]),None)
                    return self._payment_vertical_modes.get((rr,cc)) if rr is not None and cc is not None else None
                move_payment_text(self.payment_sheet.MT,self.payment_sheet.MT.disp_text,body_mode,
                    lambda iid,box:self.payment_sheet.MT.row_positions[next(n for n in range(len(self.payment_sheet.MT.row_positions)-1) if self.payment_sheet.MT.row_positions[n]<=(box[1]+box[3])/2<self.payment_sheet.MT.row_positions[n+1])],
                    lambda iid,box:self.payment_sheet.MT.row_positions[next(n+1 for n in range(len(self.payment_sheet.MT.row_positions)-1) if self.payment_sheet.MT.row_positions[n]<=(box[1]+box[3])/2<self.payment_sheet.MT.row_positions[n+1])])
                def header_mode(iid,box):
                    x=(box[0]+box[2])/2
                    cc=next((n for n in range(len(self.payment_sheet.MT.col_positions)-1) if self.payment_sheet.MT.col_positions[n]<=x<self.payment_sheet.MT.col_positions[n+1]),None)
                    return self._payment_header_vertical.get(cc) if cc is not None else None
                move_payment_text(self.payment_sheet.CH,self.payment_sheet.CH.disp_text,header_mode,
                    lambda iid,box:0,lambda iid,box:self.payment_sheet.CH.current_height)
            except Exception:pass
            return result
        self.payment_sheet.MT.main_table_redraw_grid_and_text=draw_payment_vertical

        for label,anchor in (("LEFT","w"),("CENTER","center"),("RIGHT","e")):
            tk.Button(hgroup,text=label,command=lambda a=anchor:apply_horizontal(a),
                      bg="#292929",fg="#FFFFFF",activebackground="#444444",
                      activeforeground="#FFFFFF",relief="solid",bd=1,
                      font=(APP_FONT,9,"bold"),padx=11,pady=5).pack(side="left",padx=3)
        for label,mode in (("TOP ALIGN","top"),("MIDDLE ALIGN","middle"),("BOTTOM ALIGN","bottom")):
            tk.Button(vgroup,text=label,command=lambda m=mode:apply_vertical(m),
                      bg="#292929",fg="#FFFFFF",activebackground="#444444",
                      activeforeground="#FFFFFF",relief="solid",bd=1,
                      font=(APP_FONT,9,"bold"),padx=10,pady=5).pack(side="left",padx=3)

        def resize_payment_table(_event=None):
            try:
                available=max(600,content.winfo_width()-28)
                weights=(0.07,0.13,0.25,0.19,0.10,0.10,0.10,0.06)
                total=sum(weights)
                widths=[max(70,int(available*w/total)) for w in weights]
                widths[-1]+=available-sum(widths)
                self.payment_sheet.set_column_widths(widths)
            except (tk.TclError,ValueError,AttributeError):pass
        content.bind("<Configure>",resize_payment_table)
        f.after_idle(resize_payment_table)
        self.refresh_payment_details()

    def refresh_payment_details(self):
        if not hasattr(self,"payment_sheet"):return
        fields=field_rows(self.c); by={str(x["name"]).strip().upper():x["id"] for x in fields}
        search=str(self.payment_search_var.get() or "").strip().casefold()
        def amount_number(value):
            raw=str(value or "").strip()
            if not raw:return 0.0
            # Accept imported values such as "AED 1,250.00", "$1250", or
            # plain numeric strings without changing the stored worker value.
            cleaned="".join(ch for ch in raw.replace(",", "") if ch.isdigit() or ch in ".-")
            try:return float(cleaned) if cleaned and cleaned not in ("-",".","-.") else 0.0
            except (TypeError,ValueError):return 0.0
        def currency(value):
            raw=str(value or "").strip()
            return "—" if not raw else "AED "+format(amount_number(raw),",.2f")
        data=[]; self._payment_worker_ids=[]
        received_total=0.0; paid_total=0.0
        rows=self.c.execute("SELECT id FROM workers WHERE archived=0 ORDER BY id").fetchall()
        for serial,row in enumerate(rows,1):
            wid=row["id"]
            badge=getv(self.c,wid,by.get("BADGE",-1))
            name=getv(self.c,wid,by.get("NAME",-1))
            # Older/imported databases may store the same visible field under
            # either COMPANY or COMPANY NAME. Prefer the populated value so
            # Payment Ledger always reflects the worker detail card.
            company_ids=[by[k] for k in ("COMPANY","COMPANY NAME") if k in by]
            company=next((getv(self.c,wid,fid).strip() for fid in company_ids
                          if getv(self.c,wid,fid).strip()),"")
            paid_by=getv(self.c,wid,by.get("PAID BY",-1))
            received=getv(self.c,wid,by.get("PAYMENT",-1))
            agent=getv(self.c,wid,by.get("AGENT",-1))
            paid=getv(self.c,wid,by.get("COMP",-1))
            received_total+=amount_number(received)
            paid_total+=amount_number(paid)
            values=[str(serial),badge or "—",name or "—",company or "—",paid_by or "—",
                    currency(received),agent or "—",currency(paid)]
            if search and search not in " ".join(values).casefold():continue
            data.append(values);self._payment_worker_ids.append(wid)
        self.payment_received_total_var.set("$"+format(received_total,",.2f"))
        self.payment_paid_total_var.set("$"+format(paid_total,",.2f"))
        self._payment_data=data
        self.payment_sheet.set_sheet_data(data,reset_col_positions=False,reset_row_positions=True)
        try:
            # Visually connect each pair of payment-detail columns to its
            # matching summary panel above the table.
            self.payment_sheet.highlight_columns([4,5],bg="#102B43",fg="#FFFFFF",redraw=False)
            self.payment_sheet.highlight_columns([6,7],bg="#34383E",fg="#FFFFFF",redraw=False)
            self.payment_sheet.align_header(columns=list(range(len(self._payment_columns))),align="center",redraw=False)
            self.payment_sheet.align_columns(columns=list(range(len(self._payment_columns))),align="center",redraw=False)
            # NAME is the only left-aligned body column; all payment columns
            # remain horizontally centered. Every cell is vertically middle-aligned.
            self.payment_sheet.align_columns(columns=[2],align="w",redraw=False)
            self._payment_vertical_modes={(r,c):"middle"
                for r in range(len(self._payment_data)) for c in range(len(self._payment_columns))}
            self.payment_sheet.refresh()
        except Exception:pass
    def user_login_password_dialog(self, prompt="Enter password:", title="USER LOGIN"):
        """Shared compact USER LOGIN dialog matching the approved reference."""
        result={"value":None}
        win=tk.Toplevel(self)
        win.withdraw()
        win.overrideredirect(True)
        win.configure(bg="#30333F")
        win.resizable(False,False)
        win.transient(self)

        # Fixed-size custom dark title bar: no native white Windows title area.
        shell=tk.Frame(win,bg="#30333F",highlightthickness=1,
                       highlightbackground="#555B66")
        shell.pack(fill="both",expand=True)
        header=tk.Frame(shell,bg="#242731",height=44)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header,text="♙",bg="#242731",fg="#E5E7EB",
                 font=(APP_FONT,11),width=3).pack(side="left",padx=(7,0))
        tk.Label(header,text="USER LOGIN",bg="#242731",fg="#FFFFFF",
                 font=(APP_FONT,10,"bold")).pack(side="left")
        def cancel():
            result["value"]=None
            try:
                win.grab_release()
            except tk.TclError:
                pass
            win.destroy()
        close=tk.Button(header,text="×",command=cancel,bg="#242731",fg="#FFFFFF",
                        activebackground="#3A3E49",activeforeground="#FFFFFF",
                        relief="flat",bd=0,font=(APP_FONT,17),width=3,
                        cursor="hand2",highlightthickness=0)
        close.pack(side="right",padx=8,pady=5)
        tk.Frame(shell,bg="#555B66",height=1).pack(fill="x")

        body=tk.Frame(shell,bg="#30333F")
        body.pack(fill="both",expand=True,padx=12,pady=(12,8))
        tk.Label(body,text="USER LOGIN",bg="#30333F",fg="#FFFFFF",
                 font=(APP_FONT,10,"bold")).pack(pady=(0,9))
        tk.Label(body,text=prompt,bg="#30333F",fg="#D8DCE3",
                 font=(APP_FONT,8),anchor="w").pack(fill="x",pady=(0,5))
        entry_frame=tk.Frame(body,bg="#242731",highlightthickness=1,
                             highlightbackground="#454A57")
        entry_frame.pack(fill="x",pady=(0,7),ipady=3)
        entry=tk.Entry(entry_frame,show="*",bg="#242731",fg="#E1E3E8",
                       insertbackground="#FFFFFF",relief="flat",
                       font=(APP_FONT,9),bd=0)
        entry.pack(fill="x",padx=9,pady=2)

        options=tk.Frame(body,bg="#30333F")
        options.pack(fill="x",pady=(0,10))
        show_var=tk.BooleanVar(value=False)
        def toggle_password():
            entry.configure(show="" if show_var.get() else "*")
        show_check=tk.Checkbutton(options,text="Show password",
            variable=show_var,command=toggle_password,bg="#30333F",fg="#D8DCE3",
            activebackground="#30333F",activeforeground="#FFFFFF",
            selectcolor="#242731",font=(APP_FONT,7),bd=0,
            highlightthickness=0,padx=0)
        show_check.pack(side="left")
        def forgot_password():
            messagebox.showinfo("Password recovery",
                "Password recovery has not been configured for this software. "
                "For security, an existing password cannot be displayed or bypassed. "
                "Use the authorised administrator password-change process.",
                parent=win)
        forgot=tk.Button(options,text="Forgot password?",command=forgot_password,
            bg="#30333F",fg="#AEB7C5",activebackground="#30333F",
            activeforeground="#FFFFFF",relief="flat",bd=0,
            font=(APP_FONT,7,"underline"),padx=0,pady=0,cursor="hand2")
        forgot.pack(side="right")

        buttons=tk.Frame(body,bg="#30333F")
        buttons.pack(fill="x")
        def submit(event=None):
            result["value"]=entry.get()
            try:
                win.grab_release()
            except tk.TclError:
                pass
            win.destroy()
        login=tk.Button(buttons,text="LOGIN",command=submit,bg="#555B66",
                        fg="#FFFFFF",activebackground="#69717D",
                        activeforeground="#FFFFFF",relief="flat",
                        font=(APP_FONT,8,"bold"),padx=14,pady=3,
                        highlightthickness=0,bd=0,cursor="hand2")
        login.pack()
        win.bind("<Return>",submit)
        win.bind("<Escape>",lambda _event:cancel())

        # Allow dragging from the custom title bar.
        def drag_start(event):
            win._drag_x=event.x_root-win.winfo_x()
            win._drag_y=event.y_root-win.winfo_y()
        def drag_move(event):
            win.geometry(f"+{event.x_root-win._drag_x}+{event.y_root-win._drag_y}")
        for widget in (header,):
            widget.bind("<Button-1>",drag_start)
            widget.bind("<B1-Motion>",drag_move)
        for widget in header.winfo_children():
            if widget is not close:
                widget.bind("<Button-1>",drag_start)
                widget.bind("<B1-Motion>",drag_move)

        win.update_idletasks()
        width=466
        height=250
        x=max(0,(win.winfo_screenwidth()-width)//2)
        y=max(0,(win.winfo_screenheight()-height)//2)
        win.geometry(f"{width}x{height}+{x}+{y}")
        win.deiconify()
        win.lift()
        win.grab_set()

        # Re-assert keyboard focus after the custom undecorated window is mapped.
        # This prevents the password entry from reopening without a text cursor.
        def focus_password_entry():
            try:
                if win.winfo_exists():
                    win.lift()
                    win.focus_force()
                    entry.focus_force()
                    entry.icursor("end")
                else:
                    return
            except tk.TclError:
                pass
        win.after(120,focus_password_entry)
        entry_frame.bind("<Button-1>",lambda _event:entry.focus_force(),add="+")
        entry.bind("<Button-1>",lambda _event:win.after_idle(entry.focus_force),add="+")
        self.wait_window(win)
        return result["value"]

    def section_password_key(self, section):
        return {"admin":"admin_hash","received":"payment_received_hash",
                "paid":"payment_paid_hash"}[section]

    def save_section_password(self, section, password):
        key=self.section_password_key(section)
        self.c.execute("INSERT OR REPLACE INTO settings(key,value) VALUES(?,?)",
                       (key,password_hash(password)))
        add_audit(self.c,"SECTION PASSWORD UPDATED",section.upper()+" password was saved")
        self.c.commit()

    def set_section_password_from_admin(self, section, label):
        if not self.admin:return
        password=self.user_login_password_dialog("Create a password for "+label+":")
        if password is None:return
        confirm=self.user_login_password_dialog("Confirm password for "+label+":")
        if confirm is None:return
        if password!=confirm:
            messagebox.showerror("Password mismatch","The passwords do not match.",parent=self)
            return
        self.save_section_password(section,password)
        messagebox.showinfo("Password saved",label+" password has been saved.",parent=self)
        self.show_admin_controls()

    def set_same_password_all_sections(self):
        if not self.admin:return
        password=self.user_login_password_dialog("Create one password for all protected sections:")
        if password is None:return
        confirm=self.user_login_password_dialog("Confirm the password for all sections:")
        if confirm is None:return
        if password!=confirm:
            messagebox.showerror("Password mismatch","The passwords do not match.",parent=self)
            return
        for section in ("admin","received","paid"):
            self.c.execute("INSERT OR REPLACE INTO settings(key,value) VALUES(?,?)",
                           (self.section_password_key(section),password_hash(password)))
        add_audit(self.c,"ALL SECTION PASSWORDS UPDATED","One password was assigned to ADMIN, PMT. REC'D and PAID AMT")
        self.c.commit()
        messagebox.showinfo("Passwords saved","The same password is now saved for ADMIN, PMT. REC'D and PAID AMT.",parent=self)
        self.show_admin_controls()

    def reset_section_password_from_admin(self, section, label):
        """Administrator-authorized reset; the owner chooses any password text."""
        if not self.admin:return
        password=self.user_login_password_dialog("Enter the new password for "+label+":")
        if password is None:return
        confirm=self.user_login_password_dialog("Confirm the new password for "+label+":")
        if confirm is None:return
        if password!=confirm:
            messagebox.showerror("Password mismatch","The passwords do not match.",parent=self)
            return
        self.save_section_password(section,password)
        messagebox.showinfo("Password reset",label+" password has been reset.",parent=self)
        self.show_admin_controls()

    def open_admin_password_manager(self):
        if not self.admin:return
        win=tk.Toplevel(self)
        win.title("ADMIN PASSWORD")
        win.configure(bg="#000000")
        win.geometry("620x330")
        win.minsize(520,280)
        shell=tk.Frame(win,bg="#000000",highlightbackground="#777777",highlightthickness=1)
        shell.pack(fill="both",expand=True,padx=12,pady=12)
        tk.Label(shell,text="ADMIN PASSWORD",bg="#292929",fg="#FFFFFF",
                 font=(APP_FONT,12,"bold"),pady=12).pack(fill="x",padx=1,pady=1)
        tk.Label(shell,text="Change or reset the administrator password.",
                 bg="#000000",fg="#FFFFFF",font=(APP_FONT,10)).pack(anchor="w",padx=18,pady=(18,12))
        actions=tk.Frame(shell,bg="#000000")
        actions.pack(fill="x",padx=18,pady=5)
        tk.Button(actions,text="CHANGE ADMIN PASSWORD",
                  command=lambda:self.set_section_password_from_admin("admin","ADMIN"),
                  bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",
                  activeforeground="#FFFFFF",relief="flat",font=(APP_FONT,9,"bold"),
                  padx=12,pady=10).pack(fill="x",pady=4)
        tk.Button(actions,text="RESET ADMIN PASSWORD",
                  command=lambda:self.reset_section_password_from_admin("admin","ADMIN"),
                  bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",
                  activeforeground="#FFFFFF",relief="flat",font=(APP_FONT,9,"bold"),
                  padx=12,pady=10).pack(fill="x",pady=4)
        tk.Button(actions,text="USE THE SAME PASSWORD IN ALL SECTIONS",
                  command=self.set_same_password_all_sections,
                  bg="#303030",fg="#FFFFFF",activebackground="#444444",
                  activeforeground="#FFFFFF",relief="flat",font=(APP_FONT,9),
                  padx=12,pady=9).pack(fill="x",pady=4)
        tk.Label(shell,text="No character-type or minimum-length rules are applied.",
                 bg="#000000",fg="#BFC5CC",font=(APP_FONT,8)).pack(anchor="w",padx=18,pady=(8,12))

    def open_password_list(self):
        if not self.admin:return
        win=tk.Toplevel(self)
        win.title("PASSWORD LIST")
        win.configure(bg="#000000")
        win.geometry("1050x560")
        win.minsize(760,420)

        shell=tk.Frame(win,bg="#000000",highlightbackground="#777777",highlightthickness=1)
        shell.pack(fill="both",expand=True,padx=12,pady=12)
        tk.Label(shell,text="PASSWORD LIST",bg="#292929",fg="#FFFFFF",
                 font=(APP_FONT,12,"bold"),pady=12).pack(fill="x",padx=1,pady=1)
        tk.Label(shell,text="PASSWORDS ASSIGNED TO SOFTWARE SECTIONS",
                 bg="#000000",fg="#FFFFFF",font=(APP_FONT,9,"bold")).pack(anchor="w",padx=14,pady=(14,8))

        table_wrap=tk.Frame(shell,bg="#000000",highlightbackground="#777777",highlightthickness=1)
        table_wrap.pack(fill="both",expand=True,padx=10,pady=(0,8))
        columns=("sl","section","status","action")
        tree=ttk.Treeview(table_wrap,columns=columns,show="headings",selectmode="browse")
        headings=(("sl","SL",75),("section","SECTION",420),
                  ("status","PASSWORD STATUS",260),("action","PASSWORD ACTION",240))
        for key,label,width in headings:
            tree.heading(key,text=label)
            tree.column(key,width=width,anchor="center",stretch=True)
        tree.pack(side="left",fill="both",expand=True,padx=2,pady=2)
        scroll=ttk.Scrollbar(table_wrap,orient="vertical",command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right",fill="y")

        sections=(("admin","ADMIN PASSWORD"),("received","PMT. REC'D"),
                  ("paid","PAID AMT"))
        def refresh():
            tree.delete(*tree.get_children())
            for index,(section,label) in enumerate(sections,1):
                key=self.section_password_key(section)
                saved=self.c.execute("SELECT 1 FROM settings WHERE key=?",(key,)).fetchone()
                tree.insert("","end",iid=section,values=(
                    index,label,"PASSWORD SET" if saved else "NOT SET","RESET PASSWORD"))
        def reset_selected(_event=None):
            selected=tree.selection()
            if not selected:return
            section=selected[0]
            label=dict(sections)[section]
            self.reset_section_password_from_admin(section,label)
            if win.winfo_exists():refresh()
        tree.bind("<Double-1>",lambda event:reset_selected()
                  if tree.identify_column(event.x)=="#4" else None)

        bottom=tk.Frame(shell,bg="#000000")
        bottom.pack(fill="x",padx=10,pady=(0,10))
        tk.Button(bottom,text="RESET SELECTED PASSWORD",command=reset_selected,
                  bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",
                  activeforeground="#FFFFFF",relief="flat",font=(APP_FONT,9,"bold"),
                  padx=14,pady=9).pack(side="left")
        tk.Button(bottom,text="CLOSE",command=win.destroy,
                  bg="#303030",fg="#FFFFFF",activebackground="#444444",
                  activeforeground="#FFFFFF",relief="flat",font=(APP_FONT,9),
                  padx=20,pady=9).pack(side="right")
        refresh()

    def build_password_management(self, parent):
        # A distinct display-card style panel, kept above the existing field controls.
        card=tk.Frame(parent,bg="#171717",highlightbackground="#A0A0A0",
                      highlightthickness=1,bd=0)
        card.pack(fill="x",pady=(0,14),padx=2)
        tk.Label(card,text="PASSWORD MANAGEMENT",bg="#292929",fg="#FFFFFF",
                 font=(APP_FONT,10,"bold"),anchor="w",padx=14,pady=9).pack(fill="x",padx=1,pady=1)
        body=tk.Frame(card,bg="#171717")
        body.pack(fill="x",padx=14,pady=12)
        tk.Label(body,
                 text="Manage the administrator password and view or reset passwords assigned to protected sections.",
                 bg="#171717",fg="#FFFFFF",font=(APP_FONT,9),anchor="w",
                 justify="left").pack(anchor="w",fill="x",pady=(0,10))
        actions=tk.Frame(body,bg="#171717")
        actions.pack(anchor="w",fill="x")
        tk.Button(actions,text="ADMIN PASSWORD",command=self.open_admin_password_manager,
                  bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",
                  activeforeground="#FFFFFF",relief="flat",font=(APP_FONT,9,"bold"),
                  padx=16,pady=9).pack(side="left",padx=(0,8))
        tk.Button(actions,text="PASSWORD LIST",command=self.open_password_list,
                  bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",
                  activeforeground="#FFFFFF",relief="flat",font=(APP_FONT,9,"bold"),
                  padx=16,pady=9).pack(side="left")

    def open_protected_payment_window(self, section):
        """Password-gated editor with an independent password for each payment section."""
        normalized="received" if section=="received" else "paid"
        label="PMT. REC'D" if normalized=="received" else "PAID AMT"
        key=self.section_password_key(normalized)
        setting=self.c.execute("SELECT value FROM settings WHERE key=?",(key,)).fetchone()
        # One-time, non-destructive migration: preserve the old shared payment password
        # as the initial password for both payment sections.
        if not setting:
            legacy=self.c.execute("SELECT value FROM settings WHERE key='payment_access_hash'").fetchone()
            if legacy:
                self.c.execute("INSERT OR IGNORE INTO settings(key,value) VALUES(?,?)",
                               (key,legacy["value"]))
                self.c.commit()
                setting=self.c.execute("SELECT value FROM settings WHERE key=?",(key,)).fetchone()
        if not setting:
            password=self.user_login_password_dialog("Create a password for "+label+":")
            if password is None:return
            confirm=self.user_login_password_dialog("Confirm password for "+label+":")
            if confirm is None:return
            if password!=confirm:
                messagebox.showerror("Password mismatch","The passwords do not match.",parent=self)
                return
            self.save_section_password(normalized,password)
        else:
            password=self.user_login_password_dialog("Enter password for "+label+":")
            if password is None:return
            if not verify_password(password,setting["value"]):
                messagebox.showerror("Access denied","Incorrect "+label+" password.",parent=self)
                return

        from tksheet import Sheet
        received=section=="received"
        title="PAYMENT RECEIVED DETAILS" if received else "PAYMENT PAID DETAILS"
        win=tk.Toplevel(self)
        win.title(title)
        win.configure(bg="#080808")
        win.geometry("1120x650")
        win.minsize(760,420)
        header="#102B43" if received else "#34383E"
        border="#31516D" if received else "#62666C"
        tk.Label(win,text=title,bg=header,fg="#FFFFFF",
                 font=(APP_FONT,13,"bold"),pady=12).pack(fill="x",padx=8,pady=(8,4))
        fields=field_rows(self.c)
        by={str(item["name"]).strip().upper():int(item["id"]) for item in fields}
        if received:
            keys=("PAID BY","PAYMENT")
            labels=("PAID BY","RECEIVED AMOUNT")
        else:
            keys=("AGENT","COMP")
            labels=("AGENT NAME","PAID AMOUNT")
        missing=[key for key in keys if key not in by]
        if missing:
            messagebox.showerror("Payment fields missing",
                "Required payment fields are missing: "+", ".join(missing),parent=win)
            win.destroy()
            return
        cols=("SL","BADGE","NAME")+labels
        sheet=Sheet(win,headers=cols,show_x_scrollbar=True,show_y_scrollbar=True,
                    theme="dark")
        sheet.pack(fill="both",expand=True,padx=8,pady=8)
        sheet.enable_bindings("single_select","drag_select","row_select","column_select","copy")
        worker_ids=[]
        def amount_text(value):
            raw=str(value or "").strip()
            if not raw:return "—"
            cleaned="".join(ch for ch in raw.replace(",","") if ch.isdigit() or ch in ".-")
            try:return "AED "+format(float(cleaned),",.2f")
            except (TypeError,ValueError):return raw
        def load_rows():
            data=[]
            worker_ids.clear()
            rows=self.c.execute("SELECT id FROM workers WHERE archived=0 ORDER BY id").fetchall()
            for serial,row in enumerate(rows,1):
                wid=int(row["id"])
                badge=getv(self.c,wid,by.get("BADGE",-1)) or "—"
                name=getv(self.c,wid,by.get("NAME",-1)) or "—"
                values=[str(serial),badge,name]
                for key in keys:
                    value=getv(self.c,wid,by[key])
                    values.append(amount_text(value) if key in ("PAYMENT","COMP") else (value or "—"))
                data.append(values);worker_ids.append(wid)
            sheet.set_sheet_data(data,reset_col_positions=True,reset_row_positions=True)
            sheet.set_all_column_widths()
            try:
                sheet.set_options(table_bg="#000000",table_fg="#F2F2F2",
                    table_grid_fg="#626A73",header_bg=header,header_fg="#FFFFFF",
                    header_grid_fg=border)
                sheet.align_columns(columns=list(range(len(cols))),align="center")
                sheet.align_header(columns=list(range(len(cols))),align="center")
                sheet.refresh()
            except Exception:pass
        def edit_payment_detail(event=None):
            try:
                selected=sheet.get_currently_selected()
                if selected is None:return
                row=getattr(selected,"row",None); col=getattr(selected,"column",None)
                if row is None or col not in (3,4):return
                row=int(row); col=int(col)
                if not 0<=row<len(worker_ids):return
                wid=worker_ids[row]
                key=keys[col-3]
                old=getv(self.c,wid,by[key])
                prompt=("Person or company who made the payment:" if key=="PAID BY"
                        else "Enter received amount:" if key=="PAYMENT"
                        else "Enter agent name:" if key=="AGENT" else "Enter paid amount:")
                value=simpledialog.askstring("EDIT "+labels[col-3],prompt,
                    initialvalue=str(old or ""),parent=win)
                if value is None:return
                value=value.strip()
                if key in ("PAYMENT","COMP") and value:
                    cleaned=value.upper().replace("AED","").replace("USD","").replace("$","").replace(",","").strip()
                    try: numeric=float(cleaned)
                    except (TypeError,ValueError):
                        messagebox.showwarning("Invalid amount",
                            "Enter a valid amount, for example 1250 or 1250.50.",parent=win)
                        return
                    if numeric<0:
                        messagebox.showwarning("Invalid amount","Amount cannot be negative.",parent=win)
                        return
                    value=f"{numeric:.2f}"
                setv(self.c,wid,by[key],value)
                add_audit(self.c,"PAYMENT UPDATED",
                    f"Worker ID {wid}: {key} updated in protected payment window")
                self.c.commit()
                load_rows()
                self.refresh_payment_details()
            except (tk.TclError,sqlite3.Error,AttributeError,TypeError,ValueError) as exc:
                messagebox.showerror("Payment details",f"Unable to save payment entry.\\n{exc}",parent=win)
        sheet.MT.bind("<Double-Button-1>",edit_payment_detail,add="+")
        load_rows()
        bottom=tk.Frame(win,bg="#080808")
        bottom.pack(fill="x",padx=8,pady=(0,8))
        tk.Button(bottom,text="CLOSE",command=win.destroy,bg="#292929",fg="#FFFFFF",
                  activebackground="#3A3A3A",activeforeground="#FFFFFF",
                  relief="flat",padx=20,pady=7).pack(side="right")
        tk.Label(bottom,text="Double-click a payment cell to edit. Changes save automatically.",
                 bg="#080808",fg="#BFC5CC",font=(APP_FONT,9)).pack(side="left")

    def open_payment_details(self):
        self.refresh_payment_details()
        self.show_page("PAYMENT DETAILS")

    def build_ledger_page(self,name):
        from tksheet import Sheet
        from tkinter import colorchooser
        self.c.execute("CREATE TABLE IF NOT EXISTS agent_directory_settings (setting_key TEXT PRIMARY KEY, setting_value TEXT NOT NULL)")
        self.c.commit()
        setting_row = self.c.execute("SELECT setting_value FROM agent_directory_settings WHERE setting_key='agent_list_formatting'").fetchone()
        try:
            saved_formatting = json.loads(setting_row["setting_value"]) if setting_row else {}
        except (TypeError, ValueError, KeyError):
            saved_formatting = {}
        def save_agent_directory_settings():
            self.c.execute("INSERT OR REPLACE INTO agent_directory_settings(setting_key,setting_value) VALUES('agent_list_formatting',?)", (json.dumps(saved_formatting),))
            self.c.commit()
        f=ttk.Frame(self.nb); self.nb.add(f,text=name); self.pages[name]=f
        cards=tk.Frame(f,bg=self.colors["bg"]); cards.pack(fill="x",pady=(0,10))
        self.pages[name+"_cards"]=cards
        tk.Frame(f,bg="#444444",height=1).pack(fill="x",pady=(0,5))
        toolbar=tk.Frame(f,bg="#080808",highlightbackground="#555555",highlightthickness=1,bd=0)
        self.pages[name+"_format_toolbar"]=toolbar
        self._build_format_toolbar(name,toolbar)
        toolbar.pack(fill="x",padx=0,pady=(0,7))
        tablewrap=tk.Frame(f,bg="#000000",highlightbackground="#666666",highlightthickness=1,bd=0)
        tablewrap.pack(fill="both",expand=True,padx=0,pady=0)

        letter_band=tk.Frame(tablewrap,bg="#303030",height=20)
        letter_band.pack(fill="x",side="top")
        letter_band.pack_propagate(False)
        letter_spacer=tk.Frame(letter_band,bg="#252525",width=48)
        letter_spacer.pack(side="left",fill="y")
        letter_right_spacer=tk.Frame(letter_band,bg="#303030",width=0)
        letter_right_spacer.pack(side="right",fill="y")
        letter_canvas=tk.Canvas(letter_band,bg="#303030",height=20,highlightthickness=0,bd=0)
        letter_canvas.pack(side="left",fill="both",expand=True)
        header_band=tk.Frame(tablewrap,bg="#252525")
        header_band.pack(fill="x",side="top")
        header_spacer=tk.Frame(header_band,bg="#252525",width=48,cursor="hand2")
        header_spacer.pack(side="left",fill="y")
        header_right_spacer=tk.Frame(header_band,bg="#252525",width=0)
        header_right_spacer.pack(side="right",fill="y")
        select_all_corner=tk.Label(header_spacer,text="◢",bg="#303030",fg="#D7D7D7",
                                   font=("Segoe UI Symbol",10),cursor="hand2",relief="flat")
        select_all_corner.pack(fill="both",expand=True)
        # The select-all corner is shared by the custom heading and A-H
        # letter bands. Bind the actual label and both gutter frames so the
        # command remains reachable after the bands are repositioned.
        select_all_command=lambda event,n=name:self._select_entire_worker_workspace(n)
        select_all_corner.bind("<Button-1>",select_all_command)
        header_spacer.bind("<Button-1>",select_all_command)
        # The visible top-left select-all square is the spacer in the A-H
        # letter band (above the row-number gutter), not just the heading gutter.
        # Bind both gutters because they form one visual corner in the workspace.
        letter_spacer.configure(cursor="hand2")
        letter_spacer.bind("<Button-1>",select_all_command)
        self.pages[name+"_select_all_corner"]=select_all_corner
        self.pages[name+"_letter_select_all_corner"]=letter_spacer
        header_canvas=tk.Canvas(header_band,bg="#4A1E18",height=58,highlightthickness=0,bd=0,takefocus=1)
        header_canvas.pack(side="left",fill="both",expand=True)
        saved_header_height=self.c.execute("SELECT value FROM settings WHERE key=?",
                                           ("header_height:"+str(name),)).fetchone()
        if saved_header_height:
            try:header_canvas.configure(height=max(28,int(saved_header_height["value"])))
            except (TypeError,ValueError):pass
        sheet=Sheet(tablewrap,headers=["SL","BADGE","NAME","PPT NO","NAT","CATEGORY","AGENT","STATUS"],show_header=False,
                    show_row_index=True,row_index_width=48,row_index_align="center",
                    row_index_bg="#252525",row_index_fg="#FFFFFF",
                    theme="dark",font=(APP_FONT,10,"normal"),
                    header_font=(APP_FONT,10,"bold"),default_column_width=150,
                    show_vertical_grid=True,show_horizontal_grid=True,
                    table_bg="#111111",table_fg="#FFFFFF",table_grid_fg="#666666",
                    header_bg="#252525",header_fg="#FFFFFF",header_grid_fg="#888888",
                    header_align="center",table_align="center",default_header_height=58,
                    default_row_height=34,auto_resize_columns=None,
                    frame_bg="#000000")
        self.pages[name+"_header_canvas"]=header_canvas
        self.pages[name+"_header_spacer"]=header_spacer
        self.pages[name+"_header_right_spacer"]=header_right_spacer
        self.pages[name+"_letter_spacer"]=letter_spacer
        self.pages[name+"_letter_right_spacer"]=letter_right_spacer
        self.pages[name+"_tablewrap"]=tablewrap
        self._register_selection_sheet(sheet)
        self._bind_custom_header_canvas(header_canvas,sheet,name)
        self._install_column_letter_band(sheet,letter_canvas,letter_spacer,name,header_canvas)
        sheet.enable_bindings("single_select","drag_select","row_select",
                              "ctrl_select","copy","row_height_resize",
                              "double_click_row_resize","arrowkeys","select_all")
        # Column resizing is deliberately available ONLY from the A-H letter band.
        # Disable native header/body separator resizing to avoid competing geometry.
        sheet.disable_bindings("column_width_resize","double_click_column_resize")
        self._bind_excel_row_height_resize(sheet)
        sheet.extra_bindings("all_select_events",lambda event,n=name:self.select_worker(n))
        sheet.extra_bindings("cell_select",lambda event,n=name:self._mark_sheet_selection(n,"cell"))
        sheet.extra_bindings("row_select",lambda event,n=name:self._mark_sheet_selection(n,"row"))
        sheet.MT.bind("<Button-3>",lambda event,n=name:self._sheet_context_menu(n,event),add="+")
        sheet.RI.bind("<Button-3>",lambda event,n=name:self._sheet_context_menu(n,event),add="+")
        sheet.pack(fill="both",expand=True)
        self.pages[name+"_tree"]=sheet
        # Refit the columns when the containing workspace changes size.
        tablewrap.bind("<Configure>",lambda event,n=name,s=sheet:self._schedule_sheet_fit(n,s),add="+")
        sheet.bind("<Configure>",lambda event,n=name,s=sheet:self._schedule_sheet_fit(n,s),add="+")
        sheet.after_idle(lambda n=name,s=sheet:self._schedule_sheet_fit(n,s))
        self._sync_header_horizontal_scroll(sheet,header_canvas,letter_canvas)
        tablewrap.bind("<Configure>",lambda e,n=name:self._sync_worker_band_geometry(n),add="+")
        sheet.MT.bind("<Configure>",lambda e,n=name:self._sync_worker_band_geometry(n),add="+")
        sheet.RI.bind("<Configure>",lambda e,n=name:self._sync_worker_band_geometry(n),add="+")
        sheet.after_idle(lambda n=name:self._sync_worker_band_geometry(n))
        # The first header draw can happen before Tk has assigned the canvas
        # its final height. Redraw on real geometry changes so heading text
        # is always vertically centred inside the visible header band.
        header_canvas.bind("<Configure>",lambda event,n=name:self._draw_header_workspace(n),add="+")
        letter_canvas.bind("<Configure>",lambda event,n=name:self._draw_column_letters(n),add="+")
        header_canvas.bind("<Button-3>",lambda event,n=name:self._header_context_menu(n,event),add="+")
        header_canvas.bind("<Control-c>",lambda event,n=name:self.ribbon_copy(n),add="+")
        header_canvas.bind("<Control-C>",lambda event,n=name:self.ribbon_copy(n),add="+")
        self._draw_header_workspace(name)
        header_canvas.after_idle(lambda n=name:self._draw_header_workspace(n))
        letter_canvas.after_idle(lambda n=name:self._draw_column_letters(n))
        # Removed the redundant bottom action buttons; use the main toolbar/context menu.
        self.pages[name+"_tree"]=sheet; self.pages[name+"_search"]=tk.StringVar()
        self.ledger_row_ids=getattr(self,"ledger_row_ids",{})
        self.ledger_row_ids[name]=[]
        self.cell_columns=getattr(self,"cell_columns",{})
        self.cell_rows=getattr(self,"cell_rows",{})
        self.refresh_summary_cards(name)

    def _icon_button(self,parent,glyph,tooltip,command):
        b=tk.Button(parent,text=glyph,command=command,width=3,height=1,
                    bg="#252525",fg="#FFFFFF",activebackground="#454545",
                    activeforeground="#FFFFFF",relief="flat",bd=0,
                    font=("Segoe UI Symbol",13),cursor="hand2")
        b.pack(side="left",padx=3,pady=3)
        b.bind("<Enter>",lambda e:self.set_toolbar_hint(tooltip))
        b.bind("<Leave>",lambda e:self.set_toolbar_hint(""))
        return b

    def set_toolbar_hint(self,text):
        self.title(APP_NAME + ("  |  "+text if text else ""))

    def _ribbon_group(self,bar,title,column):
        group=tk.Frame(bar,bg="#111111",highlightbackground="#777777",
                       highlightthickness=1,padx=6,pady=4,bd=1,relief="ridge")
        group.grid(row=0,column=column,sticky="nsew",padx=3,pady=3)
        tk.Label(group,text=title,bg="#111111",fg="#E8E8E8",
                 font=(APP_FONT,8,"bold")).pack(side="bottom",pady=(4,0))
        return group

    def _ribbon_btn(self,parent,text,command):
        tk.Button(parent,text=text,command=command,bg="#292929",fg="#FFFFFF",
                  activebackground="#505050",activeforeground="#FFFFFF",
                  relief="raised",bd=2,highlightbackground="#858585",
                  highlightthickness=1,font=(APP_FONT,9,"bold"),
                  padx=8,pady=8,cursor="hand2").pack(
                      side="left",fill="both",expand=True,padx=2,pady=2)

    def _build_format_toolbar(self,name,bar):
        # The toolbar is intentionally limited to the two requested groups.
        # Equal grid weights make both groups share the full available width.
        bar.grid_columnconfigure(0,weight=5,uniform="toolbar_groups")
        bar.grid_columnconfigure(1,weight=5,uniform="toolbar_groups")
        bar.grid_columnconfigure(2,weight=4,uniform="toolbar_groups")
        bar.grid_rowconfigure(0,weight=1)
        font_group=self._ribbon_group(bar,"FONT",0)
        self._ribbon_btn(font_group,"Font",lambda:self._format_menu(name,"font"))
        self._ribbon_btn(font_group,"Size",lambda:self._format_menu(name,"size"))
        self._ribbon_btn(font_group,"A−",lambda:self.ribbon_change_font_size(name,-1))
        self._ribbon_btn(font_group,"A+",lambda:self.ribbon_change_font_size(name,1))
        self._ribbon_btn(font_group,"B",lambda:self._toggle_row_flag(name,"bold"))
        self._ribbon_btn(font_group,"I",lambda:self._toggle_row_flag(name,"italic"))
        self._ribbon_btn(font_group,"U",lambda:self._toggle_row_flag(name,"underline"))
        self._ribbon_btn(font_group,"Fill",lambda:self._format_menu(name,"fill"))
        self._ribbon_btn(font_group,"Font colour",lambda:self._format_menu(name,"foreground"))
        alignment_group=self._ribbon_group(bar,"ALIGNMENT",1)
        self._ribbon_btn(alignment_group,"Left",lambda:self._set_column_alignment(name,"w"))
        self._ribbon_btn(alignment_group,"Centre",lambda:self._set_column_alignment(name,"center"))
        self._ribbon_btn(alignment_group,"Right",lambda:self._set_column_alignment(name,"e"))
        self._ribbon_btn(alignment_group,"Top Align",lambda:self._set_vertical_alignment(name,"top"))
        self._ribbon_btn(alignment_group,"Middle Align",lambda:self._set_vertical_alignment(name,"middle"))
        self._ribbon_btn(alignment_group,"Bottom Align",lambda:self._set_vertical_alignment(name,"bottom"))
        search_group=self._ribbon_group(bar,"SEARCH",2)
        search_row=tk.Frame(search_group,bg="#111111")
        search_row.pack(fill="both",expand=True,padx=7,pady=(5,2))
        search_entry=tk.Entry(search_row,textvariable=self.global_search_var,
                              bg="#FFFFFF",fg="#000000",insertbackground="#000000",
                              relief="solid",bd=1,font=(APP_FONT,10))
        search_entry.pack(side="left",fill="x",expand=True,ipady=7,padx=(0,6))
        search_entry.bind("<Return>",lambda e:self.run_global_search())
        search_actions=tk.Frame(search_row,bg="#111111")
        search_actions.pack(side="left",fill="y")
        tk.Button(search_actions,text="SEARCH",command=self.run_global_search,
                  bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",
                  activeforeground="#FFFFFF",relief="solid",bd=1,
                  font=(APP_FONT,9),padx=10,pady=4,cursor="hand2").pack(fill="x")
        tk.Button(search_actions,text="CLEAR",command=self.clear_global_search,
                  bg="#303030",fg="#FFFFFF",activebackground="#484848",
                  activeforeground="#FFFFFF",relief="flat",bd=0,
                  font=(APP_FONT,7,"bold"),padx=8,pady=2,
                  cursor="hand2").pack(fill="x",pady=(3,0))

    def _ribbon_field_map(self):
        return (None,"BADGE","NAME","PASSPORT","NAT","CATEGORY","AGENT","STATUS")

    def _ribbon_cells(self,name):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return []
        targets=self._selection_targets(name)
        if targets.get("headers"):return []
        row_ids=self.ledger_row_ids.get(name,[])
        cells=set(targets["cells"])
        if targets["rows"]:cells.update((r,c) for r in targets["rows"] for c in range(8))
        if targets["columns"]:cells.update((r,c) for r in range(len(row_ids)) for c in targets["columns"])
        if not cells:
            current=sheet.get_currently_selected()
            if current:cells.add((current.row,current.column))
        return sorted((r,c) for r,c in cells if 0<=r<len(row_ids) and 0<=c<8)
    def _ribbon_write_cells(self,name,updates):
        mapping=self._ribbon_field_map(); row_ids=self.ledger_row_ids.get(name,[]); changed=0
        before={}
        for (r,col),value in updates.items():
            if col==0 or r>=len(row_ids) or col>=len(mapping):continue
            field=self.c.execute("SELECT id FROM fields WHERE name=? AND archived=0",(mapping[col],)).fetchone()
            if not field:continue
            wid=row_ids[r];old=getv(self.c,wid,field["id"])
            if old==str(value):continue
            before.setdefault(wid,{})[field["id"]]=old
            setv(self.c,wid,field["id"],value);changed+=1
        if changed:
            self.c.commit()
            after={}
            for wid,fields in before.items():
                after[wid]={fid:getv(self.c,wid,fid) for fid in fields}
            self.undo_stack.append({"type":"grid_edit","view":name,"before":before,"after":after})
            self.refresh_page(name)
        return changed

    def _schedule_sheet_fit(self,name,sheet):
        """Coalesce layout events and fit after parent/child geometry is settled."""
        try:
            if getattr(sheet,"_workspace_fit_pending",False):return
            sheet._workspace_fit_pending=True
            def apply():
                try:sheet._workspace_fit_pending=False
                except Exception:pass
                self._fit_sheet_columns(name,sheet)
            sheet.after_idle(apply)
        except (tk.TclError,AttributeError):
            pass

    def _fit_sheet_columns(self,name,sheet):
        """Fit all worker columns to the full table workspace, not the inner canvas."""
        try:
            if not sheet.winfo_exists():return
            count=max(0,len(sheet.MT.col_positions)-1)
            if not count:return
            workspace=self.pages.get(name+"_tablewrap")
            if workspace is None:workspace=sheet.master
            # Measure the outer workspace after Tk has completed geometry.
            available=max(count*45,int(workspace.winfo_width())-int(sheet.RI.winfo_width())-12)
            if available<=count*45 and workspace.winfo_width()<100:
                sheet.after(80,lambda n=name,s=sheet:self._fit_sheet_columns(n,s))
                return
            preferred=self._saved_sheet_column_widths(name)[:count]
            if len(preferred)<count:preferred.extend([120]*(count-len(preferred)))
            total=max(1,sum(preferred))
            widths=[max(45,int(available*v/total)) for v in preferred]
            widths[-1]=max(45,available-sum(widths[:-1]))
            current=[int(sheet.MT.col_positions[i+1]-sheet.MT.col_positions[i]) for i in range(count)]
            if any(abs(a-b)>2 for a,b in zip(current,widths)):
                # Use the public bulk setter so tksheet updates its internal
                # column positions and redraws the complete body grid together.
                sheet.set_column_widths(widths)
                sheet.refresh()
        except (tk.TclError,AttributeError,IndexError,TypeError,ValueError):
            pass

    def _saved_sheet_column_widths(self,name):
        """Return this ledger view's saved column widths, or its standard defaults."""
        defaults=[65,120,240,180,130,150,170,130]
        row=self.c.execute("SELECT value FROM settings WHERE key=?",
                           ("column_widths:"+str(name),)).fetchone()
        if not row:
            return defaults
        try:
            saved=json.loads(row["value"])
            if not isinstance(saved,list) or len(saved) not in (7,8):
                return defaults
            widths=[max(45,int(value)) for value in saved]
            if len(widths)==7:
                widths.append(defaults[7])
            return widths
        except (TypeError,ValueError,json.JSONDecodeError):
            return defaults

    def _save_sheet_column_widths(self,name,sheet):
        """Persist the eight displayed widths in the local SQLite settings database."""
        count=max(0,len(sheet.MT.col_positions)-1)
        widths=[max(45,int(sheet.column_width(column=i))) for i in range(count)]
        self.c.execute(
            "INSERT INTO settings(key,value) VALUES(?,?) "
            "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
            ("column_widths:"+str(name),json.dumps(widths)))
        self.c.commit()

    def _set_sheet_column_width(self,sheet,col,width):
        """Set one shared tksheet column width for header and every data row."""
        width=max(45,int(width))
        try:
            # column_width updates tksheet's shared column positions, which
            # drive the header canvas and every visible body row.
            sheet.column_width(column=col,width=width,redraw=True)
        except (AttributeError,TypeError):
            positions=list(sheet.MT.col_positions)
            widths=[max(45,positions[i+1]-positions[i])
                    for i in range(min(8,len(positions)-1))]
            if 0<=col<len(widths):
                widths[col]=width
                sheet.set_column_widths(widths)
        sheet.refresh()

    def _install_column_letter_band(self,sheet,canvas,spacer,name,header_canvas):
        """A-H selects complete worker columns; its dividers resize and save body columns."""
        drag={"column":None,"start_x":0,"start_width":0,"select_start":None}
        self.pages[name+"_letter_canvas"]=canvas

        def redraw(_event=None):
            try:
                spacer.configure(width=max(1,sheet.RI.winfo_width()))
                self._draw_column_letters(name)
                # Keep the letter strip at precisely the same horizontal offset
                # as the worker grid, independent of the heading's own widths.
                first=sheet.MT.xview()[0]
                canvas.xview_moveto(first)
            except (tk.TclError,AttributeError,IndexError,TypeError):pass

        def boundary_at(x):
            try:
                positions=list(sheet.MT.col_positions)
                for boundary in range(1,min(8,len(positions)-1)+1):
                    if abs(x-positions[boundary])<=6:return boundary-1
            except (tk.TclError,AttributeError,IndexError,TypeError):pass
            return None

        def hover(event):
            if drag["column"] is None:
                x=canvas.canvasx(event.x)
                canvas.configure(cursor="sb_h_double_arrow" if boundary_at(x) is not None else "")

        def press(event):
            try:canvas.focus_set()
            except tk.TclError:pass
            x=canvas.canvasx(event.x)
            col=boundary_at(x)
            if col is not None:
                positions=list(sheet.MT.col_positions)
                drag.update(column=col,start_x=x,
                            start_width=int(positions[col+1]-positions[col]))
                canvas.configure(cursor="sb_h_double_arrow")
                return "break"

            positions=list(sheet.MT.col_positions)
            col=next((i for i in range(min(8,len(positions)-1))
                      if positions[i]<=x<positions[i+1]),None)
            if col is not None:
                drag["select_start"]=col
                self._select_sheet_column(name,col)
                return "break"
            return "break"

        def motion(event):
            col=drag["column"]
            if col is None:
                if drag["select_start"] is not None:
                    x=canvas.canvasx(event.x)
                    positions=list(sheet.MT.col_positions)
                    current=next((i for i in range(min(8,len(positions)-1))
                                  if positions[i]<=x<positions[i+1]),None)
                    if current is not None:
                        self._select_sheet_column(name,current,extend=True)
                return "break"
            x=canvas.canvasx(event.x)
            new_width=max(45,int(drag["start_width"]+x-drag["start_x"]))
            try:
                self._set_sheet_column_width(sheet,col,new_width)
                # Redraw both companion strips from the updated worker-grid
                # positions during every pointer movement. This keeps heading
                # cell boundaries live with the resized data columns.
                self._draw_header_workspace(name)
                self._draw_column_letters(name)
                try:
                    header_canvas=self.pages.get(name+"_header_canvas")
                    if header_canvas is not None:
                        header_canvas.xview_moveto(sheet.MT.xview()[0])
                except (tk.TclError,AttributeError,IndexError,TypeError):
                    pass
            except Exception as exc:
                self.set_toolbar_hint("Worker column resize failed: "+str(exc))
            return "break"

        def release(_event):
            if drag["column"] is not None:
                try:
                    self._save_sheet_column_widths(name,sheet)
                    self.set_toolbar_hint("Worker column width saved")
                except Exception as exc:
                    self.set_toolbar_hint("Could not save worker column width: "+str(exc))
                drag["column"]=None
                canvas.configure(cursor="")
                redraw()
                return "break"
            if drag["select_start"] is not None:
                drag["select_start"]=None
                return "break"

        canvas.bind("<Configure>",redraw,add="+")
        sheet.MT.bind("<Configure>",redraw,add="+")
        sheet.RI.bind("<Configure>",redraw,add="+")
        canvas.bind("<Motion>",hover,add="+")
        canvas.bind("<Button-1>",press,add="+")
        canvas.bind("<B1-Motion>",motion,add="+")
        canvas.bind("<ButtonRelease-1>",release,add="+")
        sheet.after_idle(redraw)
    def _column_at_x(self,sheet,x):
        try:
            positions=list(sheet.MT.col_positions)
            for col in range(min(8,len(positions)-1)):
                if positions[col]<=x<positions[col+1]:return col
        except Exception:pass
        return None

    def _saved_header_widths(self,name):
        row=self.c.execute("SELECT value FROM settings WHERE key=?",
                           ("header_widths:"+str(name),)).fetchone()
        if row:
            try:
                values=json.loads(row["value"])
                if isinstance(values,list) and len(values)==7:return [max(45,int(v)) for v in values]
            except (TypeError,ValueError,json.JSONDecodeError):pass
        return [65,120,240,180,130,130,190]

    def _save_header_widths(self,name,widths):
        self.c.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                       ("header_widths:"+str(name),json.dumps([max(45,int(v)) for v in widths[:7]])))
        self.c.commit()

    def _sync_worker_band_geometry(self,name):
        """Schedule exact overlay alignment after Tk has completed its geometry pass."""
        try:
            sheet=self.pages.get(name+"_tree")
            if sheet is None:return
            pending=getattr(self,"_worker_band_sync_pending",set())
            if name in pending:return
            pending=set(pending);pending.add(name);self._worker_band_sync_pending=pending
            def apply():
                try:
                    pending=getattr(self,"_worker_band_sync_pending",set())
                    pending=set(pending);pending.discard(name);self._worker_band_sync_pending=pending
                    self._apply_worker_band_geometry(name)
                except (tk.TclError,AttributeError,TypeError,ValueError):
                    pass
            sheet.after_idle(apply)
        except (tk.TclError,AttributeError,TypeError,ValueError):
            pass

    def _apply_worker_band_geometry(self,name):
        """Place heading/letter canvases over the exact worker-cell viewport."""
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        grid_width=max(1,int(sheet.MT.winfo_width()))
        for band_key,spacer_key,right_key in (
            ("_header_canvas","_header_spacer","_header_right_spacer"),
            ("_letter_canvas","_letter_spacer","_letter_right_spacer"),
        ):
            canvas=self.pages.get(name+band_key)
            left=self.pages.get(name+spacer_key)
            right=self.pages.get(name+right_key)
            if canvas is None or left is None or right is None:continue
            band=canvas.master
            # Convert the worker grid's real screen origin into this band's
            # local coordinates. Explicit place geometry avoids pack expansion
            # and rounding differences between the two independently drawn bands.
            grid_x=max(0,int(sheet.MT.winfo_rootx()-band.winfo_rootx()))
            band_width=max(1,int(band.winfo_width()))
            left.pack_forget();canvas.pack_forget();right.pack_forget()
            left.place(x=0,y=0,width=grid_x,relheight=1)
            canvas.place(x=grid_x,y=0,width=grid_width,relheight=1)
            right.place(x=grid_x+grid_width,y=0,
                        width=max(0,band_width-grid_x-grid_width),relheight=1)
            canvas.configure(width=grid_width)
        self._draw_header_workspace(name)
        self._draw_column_letters(name)

    def _sync_header_horizontal_scroll(self,sheet,header_canvas,letter_canvas):
        try:
            old_command=sheet.MT.cget("xscrollcommand")
            def sync(first,last):
                try:
                    if old_command:sheet.MT.tk.call(old_command,first,last)
                except Exception:pass
                try:
                    header_canvas.xview_moveto(float(first));letter_canvas.xview_moveto(float(first))
                except Exception:pass
            sheet.MT.configure(xscrollcommand=sync)
        except Exception:pass

    def _select_entire_worker_workspace(self,name):
        """Select every custom heading and every worker cell as one workspace."""
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        self._vcore_selection_kind=getattr(self,"_vcore_selection_kind",{})
        self._vcore_selection_kind[name]="all"
        self._vcore_selected_headers=getattr(self,"_vcore_selected_headers",{})
        self._vcore_selected_headers[name]=set(range(8))
        self._vcore_selected_body_columns=getattr(self,"_vcore_selected_body_columns",{})
        self._vcore_selected_body_columns[name]=set(range(8))
        # The visible SL..AGENT headings are drawn on a separate Canvas, not
        # inside tksheet. Build the body selection explicitly so it covers
        # the full 8-column data matrix, then redraw both custom heading bands.
        sheet.deselect("all")
        row_count=len(self.ledger_row_ids.get(name,[]))
        if row_count:
            sheet.create_selection_box(0,0,row_count,7,type_="cells")
        try:sheet.refresh()
        except Exception:pass
        self._draw_header_workspace(name)
        self._draw_column_letters(name)
        self.set_toolbar_hint("Entire workspace selected — SL to AGENT headings and all worker cells");

    def _draw_header_workspace(self,name):
        """Draw heading cells using worker-grid boundaries; heading widths are not independently resizable."""
        canvas=self.pages.get(name+"_header_canvas");sheet=self.pages.get(name+"_tree")
        if canvas is None or sheet is None:return
        labels=list(sheet.headers())
        positions=list(sheet.MT.col_positions)
        selected=set(getattr(self,"_vcore_selected_headers",{}).get(name,set()))
        if getattr(self,"_vcore_selection_kind",{}).get(name)=="all":
            selected=set(range(len(labels)))
        # Keep the established keys for the original columns and assign a
        # stable index-based key to any additional columns added later.
        base_keys=("sl","badge","name","ppt_no","nat","cat","agent","status")
        keys=list(base_keys)+[f"extra_{idx}" for idx in range(len(base_keys),len(labels))]
        canvas.delete("all")
        # Draw every available heading, not just the original seven. New
        # columns automatically inherit the same raised charcoal/silver style.
        for idx in range(min(len(labels),len(positions)-1)):
            row=self.c.execute("SELECT style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,keys[idx])).fetchone()
            style=json.loads(row["style_json"] or "{}") if row else {}
            # Use a consistent metallic raised treatment for every heading.
            # Do not let older locally-saved flat header colours mask the new theme.
            fill="#303030";fg="#FFFFFF"
            if idx in selected:fill="#294F7D";fg="#FFFFFF"
            left,right=positions[idx],positions[idx+1]
            width=max(1,right-left)
            height=max(1,canvas.winfo_height())
            # Dark metallic face with a clearly visible silver bevel:
            # bright top/left edges and darker bottom/right edges create depth.
            canvas.create_rectangle(left,0,right,height,fill=fill,outline="#B0B0B0",width=1)
            if idx not in selected:
                canvas.create_rectangle(left+2,2,right-2,max(3,height-3),
                                        fill="#303030",outline="#555555",width=1)
                canvas.create_rectangle(left+3,3,right-3,min(height-4,10),
                                        fill="#414141",outline="")
                canvas.create_line(left+1,1,right-1,1,fill="#E0E0E0",width=2)
                canvas.create_line(left+1,2,left+1,height-2,fill="#A8A8A8",width=2)
                canvas.create_line(left+2,height-2,right-1,height-2,fill="#101010",width=3)
                canvas.create_line(right-2,2,right-2,height-2,fill="#151515",width=2)
            font=(style.get("header_font",APP_FONT),max(11,int(style.get("header_size",11))),"bold")
            if style.get("header_italic"):font=(font[0],font[1],"bold italic")
            align=style.get("header_align","center");anchor={"w":"w","left":"w","e":"e","right":"e"}.get(align,"center")
            tx=left+8 if anchor=="w" else (right-8 if anchor=="e" else (left+right)/2)
            canvas.create_text(tx,height/2,text=str(labels[idx] or ""),fill=fg,font=font,anchor=anchor,width=max(20,width-14))
        total=positions[-1] if len(positions)>1 else canvas.winfo_width()
        canvas.configure(scrollregion=(0,0,max(total,canvas.winfo_width()),canvas.winfo_height()))
        self._draw_column_letters(name)
    def _draw_column_letters(self,name):
        """Draw A-H using the worker grid's real column positions."""
        canvas=self.pages.get(name+"_letter_canvas")
        sheet=self.pages.get(name+"_tree")
        if canvas is None or sheet is None:return
        canvas.delete("all")
        positions=list(sheet.MT.col_positions)
        selected=set(getattr(self,"_vcore_selected_body_columns",{}).get(name,set()))
        if getattr(self,"_vcore_selection_kind",{}).get(name)=="all":
            selected=set(range(8))
        for idx,letter in enumerate(("A","B","C","D","E","F","G","H")):
            if idx+1>=len(positions):break
            left,right=positions[idx],positions[idx+1]
            fill="#315A86" if idx in selected else "#303030"
            canvas.create_rectangle(left,0,right,20,fill=fill,outline="#666666",
                                    tags=("column_letter",))
            canvas.create_text((left+right)/2,10,text=letter,fill="#D7D7D7",
                               font=(APP_FONT,8,"bold"),tags=("column_letter",))
        canvas.configure(scrollregion=(0,0,max(positions[-1],canvas.winfo_width()),20))
    def _header_column_at_x(self,name,x):
        """Map a heading click to the worker column boundaries, never private header widths."""
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return None
        try:
            positions=list(sheet.MT.col_positions)
            return next((i for i in range(min(8,len(positions)-1))
                         if positions[i]<=x<positions[i+1]),None)
        except (tk.TclError,AttributeError,IndexError,TypeError):
            return None
    def _select_header_columns(self,name,col,extend=False,add=False):
        """Select only the visible heading cells; never include worker data rows."""
        if col is None or not 0<=col<8:return
        selected=getattr(self,"_vcore_selected_headers",{})
        current=set(selected.get(name,set()))
        anchors=getattr(self,"_vcore_header_anchor",{})
        anchor=anchors.get(name,col)
        if extend:
            current=set(range(min(anchor,col),max(anchor,col)+1))
        elif add:
            if col in current:current.remove(col)
            else:current.add(col)
            anchor=col
        else:
            current={col};anchor=col
        if not current:current={col};anchor=col
        self._vcore_selected_headers=selected;selected[name]=current
        self._vcore_header_anchor=anchors;anchors[name]=anchor
        self._vcore_selection_kind=getattr(self,"_vcore_selection_kind",{})
        self._vcore_selection_kind[name]="header"
        body_selected=getattr(self,"_vcore_selected_body_columns",{})
        body_selected[name]=set()
        self._vcore_selected_body_columns=body_selected
        sheet=self.pages.get(name+"_tree")
        if sheet:
            sheet.deselect("all")
        self._draw_header_workspace(name)

    def _bind_custom_header_canvas(self,canvas,sheet,name):
        """Click selects a heading; dragging from a heading into the grid selects a cell range."""
        drag={"kind":None,"y":0,"height":0,"start_col":None,"start_root_x":0}
        def body_position(event):
            mt=sheet.MT
            try:
                x=mt.canvasx(event.x_root-mt.winfo_rootx())
                y=mt.canvasy(event.y_root-mt.winfo_rooty())
                cols=list(mt.col_positions);rows=list(mt.row_positions)
                col=next((i for i in range(min(8,len(cols)-1)) if cols[i]<=x<cols[i+1]),None)
                row=next((i for i in range(len(rows)-1) if rows[i]<=y<rows[i+1]),None)
                return row,col
            except (tk.TclError,AttributeError,IndexError,TypeError):
                return None,None
        def select_header_to_body(event):
            row,col=body_position(event)
            if row is None or col is None:return False
            first=drag["start_col"]
            c1,c2=sorted((first,col))
            sheet.deselect("all")
            sheet.create_selection_box(0,c1,row+1,c2+1,type_="cells")
            self._vcore_selection_kind=getattr(self,"_vcore_selection_kind",{})
            self._vcore_selection_kind[name]="range"
            self._vcore_selected_headers=getattr(self,"_vcore_selected_headers",{})
            self._vcore_selected_headers[name]=set(range(c1,c2+1))
            self._vcore_selected_body_columns=getattr(self,"_vcore_selected_body_columns",{})
            self._vcore_selected_body_columns[name]=set(range(c1,c2+1))
            sheet.refresh()
            self._draw_header_workspace(name)
            self._draw_column_letters(name)
            return True
        def press(event):
            try:canvas.focus_set()
            except Exception:pass
            height=max(28,canvas.winfo_height())
            if abs(event.y-height)<=6:
                drag.update(kind="height",y=event.y,height=height)
                canvas.configure(cursor="sb_v_double_arrow")
                return "break"
            col=self._header_column_at_x(name,canvas.canvasx(event.x))
            if col is not None:
                drag["kind"]="select"
                drag["start_col"]=col
                drag["start_root_x"]=event.x_root
                self._select_header_columns(name,col,add=bool(event.state&0x0004),extend=bool(event.state&0x0001))
            return "break"
        def motion(event):
            if drag["kind"]=="height":
                canvas.configure(height=max(28,int(drag["height"]+event.y-drag["y"])))
                self._draw_header_workspace(name)
                return "break"
            if drag["kind"] in ("select","body_range"):
                if select_header_to_body(event):
                    drag["kind"]="body_range"
                    return "break"
                if drag["kind"]=="body_range":
                    return "break"
                col=self._header_column_at_x(name,canvas.canvasx(event.x))
                if col is not None:
                    self._select_header_columns(name,col,extend=True)
                return "break"
        def release(_event):
            if drag["kind"]=="height":
                height=max(28,canvas.winfo_height())
                self.c.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                               ("header_height:"+str(name),str(height)))
                self.c.commit()
            elif drag["kind"]=="body_range":
                self._vcore_selection_kind=getattr(self,"_vcore_selection_kind",{})
                self._vcore_selection_kind[name]="range"
                self.remember_sheet_target(name)
                self.select_worker(name)
            drag["kind"]=None
            drag["start_col"]=None
            canvas.configure(cursor="")
            return "break"
        def hover(event):
            canvas.configure(cursor="sb_v_double_arrow"
                             if abs(event.y-canvas.winfo_height())<=6 else "")
        canvas.bind("<Button-1>",press)
        canvas.bind("<B1-Motion>",motion)
        canvas.bind("<ButtonRelease-1>",release)
        canvas.bind("<Motion>",hover,add="+")
    def _header_context_menu(self,name,event):
        canvas=self.pages[name+"_header_canvas"];col=self._header_column_at_x(name,canvas.canvasx(event.x))
        if col is not None:
            self._select_header_columns(name,col)
            self.show_popup_menu([
                ("Rename heading",lambda:self.rename_sheet_heading(name,col)),
                ("Copy heading",lambda:self.ribbon_copy(name))
            ],event.x_root,event.y_root)
        return "break"

    def _bind_heading_column_selection(self,sheet,name):
        # Native header is hidden. The separate header canvas owns all heading selection.
        return
    def _bind_excel_row_height_resize(self,sheet):
        """Smooth Excel-like uniform row-height resize with live guide and size label."""
        gutter=sheet.RI
        body=sheet.MT
        drag={"row":None,"start_y":0,"start_height":0,"preview_height":None,
              "line_id":None,"gutter_line":None,"label_id":None}

        def row_heights():
            positions=list(body.row_positions)
            return [max(18,int(positions[i+1]-positions[i]))
                    for i in range(max(0,len(positions)-1))]

        def boundary_at(event):
            try:
                y=gutter.canvasy(event.y)
                positions=list(body.row_positions)
                for boundary in range(1,len(positions)-1):
                    if abs(y-positions[boundary])<=6:
                        return boundary-1
            except Exception:
                pass
            return None

        def clear_preview():
            for widget,key in ((body,"line_id"),(gutter,"gutter_line"),(gutter,"label_id")):
                item=drag.get(key)
                if item is not None:
                    try:widget.delete(item)
                    except Exception:pass
                drag[key]=None

        def draw_preview(height):
            clear_preview()
            try:
                row=drag["row"]
                positions=list(body.row_positions)
                # Show the proposed bottom edge of the selected reference row
                # as a full-width guide without changing any real row geometry.
                y=positions[row]+height
                visible_y=y-body.canvasy(0)
                drag["line_id"]=body.create_line(
                    0,visible_y,max(body.winfo_width(),800),visible_y,
                    fill="#39A7FF",width=2,dash=(5,3),tags=("row_resize_preview",))
                drag["gutter_line"]=gutter.create_line(
                    0,visible_y,gutter.winfo_width(),visible_y,
                    fill="#39A7FF",width=2,tags=("row_resize_preview",))
                drag["label_id"]=gutter.create_text(
                    max(4,gutter.winfo_width()-4),max(10,visible_y-10),
                    text=f"{height} px",anchor="e",fill="#FFFFFF",
                    font=(APP_FONT,9,"bold"),tags=("row_resize_preview",))
                body.tag_raise("row_resize_preview")
                gutter.tag_raise("row_resize_preview")
            except Exception:
                pass

        def hover(event):
            gutter.configure(cursor="sb_v_double_arrow"
                             if boundary_at(event) is not None else "")

        def press(event):
            row=boundary_at(event)
            if row is None:
                drag["row"]=None
                return
            heights=row_heights()
            if row>=len(heights):return
            drag["row"]=row
            drag["start_y"]=gutter.canvasy(event.y)
            drag["start_height"]=heights[row]
            drag["preview_height"]=heights[row]
            gutter.configure(cursor="sb_v_double_arrow")
            draw_preview(heights[row])
            return "break"

        def apply_uniform_height(new_height):
            new_height=max(18,int(new_height))
            count=max(0,len(body.row_positions)-1)
            # Redraw each real data row as its height changes. The prior
            # redraw=False + sheet.refresh() path could leave the canvases
            # visually stale until the next cell interaction.
            for row in range(count):
                sheet.row_height(row=row,height=new_height,redraw=True)
            try:
                sheet.set_header_height(height=new_height,redraw=True)
            except TypeError:
                sheet.set_header_height(new_height)
            # The visible heading band is a separate canvas because the
            # native tksheet header is hidden; keep its geometry live too.
            view_name=next((key[:-5] for key,value in self.pages.items()
                            if key.endswith("_tree") and value is sheet),None)
            header_canvas=self.pages.get(view_name+"_header_canvas") if view_name else None
            if header_canvas is not None:
                header_canvas.configure(height=new_height)
                self._draw_header_workspace(view_name)
            try:
                body.update_idletasks()
                gutter.update_idletasks()
            except tk.TclError:
                pass

        def motion(event):
            if drag["row"] is None:return
            dy=gutter.canvasy(event.y)-drag["start_y"]
            height=max(18,int(drag["start_height"]+dy))
            drag["preview_height"]=height
            try:
                # Apply the same height to every worker row and the heading
                # band on every pointer movement, not only on mouse release.
                # This keeps the entire grid visually synchronized live.
                apply_uniform_height(height)
                draw_preview(height)
            except Exception as exc:
                self.set_toolbar_hint("Live row resize failed: "+str(exc))
            return "break"

        def release(_event):
            if drag["row"] is None:return
            height=drag["preview_height"]
            clear_preview()
            try:
                if height is not None:
                    # Ensure the final pointer position is committed exactly.
                    apply_uniform_height(height)
                    view_name=next((key[:-5] for key,value in self.pages.items()
                                    if key.endswith("_tree") and value is sheet),None)
                    if view_name:
                        self.c.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                                       ("header_height:"+str(view_name),str(height)))
                        self.c.commit()
                    self.set_toolbar_hint(f"All rows and headings resized to {height} px")
            except Exception as exc:
                self.set_toolbar_hint("Uniform row height resize failed: "+str(exc))
            drag["row"]=None
            drag["preview_height"]=None
            gutter.configure(cursor="")
            return "break"

        # Preview follows the pointer smoothly; actual table geometry changes
        # only once on release, preventing lag and sudden post-drag jumps.
        gutter.bind("<Motion>",hover,add="+")
        gutter.bind("<Button-1>",press)
        gutter.bind("<B1-Motion>",motion)
        gutter.bind("<ButtonRelease-1>",release)

    def _select_sheet_all(self,name):
        sheet=self.pages.get(name+"_tree")
        if sheet:sheet.select_all()

    def _select_sheet_column(self,name,col,add=False,extend=False):
        if col is None or not 0<=col<8:return
        selected=getattr(self,"_vcore_selected_headers",{})
        current=set(selected.get(name,set()))
        anchor=getattr(self,"_vcore_header_anchor",{}).get(name,col)
        if extend:current=set(range(min(anchor,col),max(anchor,col)+1))
        elif add:
            if col in current:current.remove(col)
            else:current.add(col)
            anchor=col
        else:current={col};anchor=col
        if not current:current={col};anchor=col
        self._vcore_selected_headers=selected;selected[name]=current
        self._vcore_header_anchor=getattr(self,"_vcore_header_anchor",{})
        self._vcore_header_anchor[name]=anchor
        self._vcore_selection_kind=getattr(self,"_vcore_selection_kind",{})
        self._vcore_selection_kind[name]="column"
        # Keep the A-H letter strip state distinct from heading-only selection.
        self._vcore_selected_body_columns=getattr(self,"_vcore_selected_body_columns",{})
        self._vcore_selected_body_columns[name]=set(current)
        sheet=self.pages.get(name+"_tree")
        if sheet:
            # The letter/header strip represents the whole spreadsheet column,
            # not just its title. Select every body cell in each chosen column
            # so the selection is visible and all toolbar actions target it.
            sheet.deselect("all")
            for selected_col in sorted(current):
                try:
                    sheet.select_column(selected_col,redraw=False)
                except TypeError:
                    sheet.select_column(selected_col)
            try:sheet.refresh()
            except Exception:pass
        self._draw_header_workspace(name)
    def _sheet_context_menu(self,name,event):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return "break"
        region=sheet.identify_region(event)
        header_col=None
        if region=="header":
            col=sheet.identify_column(event,allow_end=False)
            if col is not None:
                header_col=col
                self._select_sheet_column(name,col)
        elif region=="index":
            row=sheet.identify_row(event,allow_end=False)
            if row is not None:
                sheet.deselect("all")
                sheet.select_row(row)
                self._mark_sheet_selection(name,"row")
                sheet.refresh()
        elif region=="table":
            row=sheet.identify_row(event,exclude_index=True,allow_end=False)
            col=sheet.identify_column(event,exclude_header=True,allow_end=False)
            if row is not None and col is not None:
                sheet.deselect("all")
                sheet.select_cell(row,col)
                self._mark_sheet_selection(name,"cell")
                sheet.refresh()
        items=[]
        if header_col is not None:
            items.append(("Rename heading",lambda c=header_col:self.rename_sheet_heading(name,c)))
            items.append(None)
        items.extend([
            ("Copy",lambda:self.ribbon_copy(name)),
            ("Paste",lambda:self.ribbon_paste(name)),
            ("Cut",lambda:self.ribbon_cut(name)),
            None,
            ("Clear",lambda:self.ribbon_clear(name)),
            ("Undo",self.handle_undo)
        ])
        self.show_popup_menu(items,event.x_root,event.y_root)
        return "break"

    def rename_sheet_heading(self,name,col):
        sheet=self.pages.get(name+"_tree")
        if sheet is None or not 0<=col<8:return
        labels=list(sheet.headers())
        old=str(labels[col] or "")
        value=simpledialog.askstring("Rename column heading","Enter a new heading:",initialvalue=old,parent=self)
        if value is None:return
        value=value.strip()
        if not value:
            messagebox.showwarning("Heading required","A column heading cannot be empty.",parent=self);return
        labels[col]=value
        self.c.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                       ("column_headers:"+str(name),json.dumps(labels)))
        self.c.commit()
        sheet.headers(labels)
        self._draw_header_workspace(name)
        sheet.refresh()

    def _publish_grid_clipboard(self, text_payload, image, html_payload=None):
        """Publish rich HTML, image fallback, and Unicode text together on Windows."""
        if sys.platform != "win32":
            self.clipboard_clear()
            self.clipboard_append(text_payload)
            self.update()
            return False
        import ctypes
        from ctypes import wintypes
        bmp = io.BytesIO()
        if image is not None:
            image.convert("RGB").save(bmp, format="BMP")
            dib = bmp.getvalue()[14:]  # CF_DIB excludes the BMP file header.
        else:
            dib = None
        unicode_text = (text_payload + "\0").encode("utf-16-le")
        html_bytes = self._cf_html_bytes(html_payload) if html_payload else None
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        user32.OpenClipboard.argtypes = [wintypes.HWND]
        user32.OpenClipboard.restype = wintypes.BOOL
        user32.EmptyClipboard.argtypes = []
        user32.EmptyClipboard.restype = wintypes.BOOL
        user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
        user32.SetClipboardData.restype = wintypes.HANDLE
        user32.CloseClipboard.argtypes = []
        user32.CloseClipboard.restype = wintypes.BOOL
        user32.RegisterClipboardFormatW.argtypes = [wintypes.LPCWSTR]
        user32.RegisterClipboardFormatW.restype = wintypes.UINT
        kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
        kernel32.GlobalAlloc.restype = wintypes.HANDLE
        kernel32.GlobalLock.argtypes = [wintypes.HANDLE]
        kernel32.GlobalLock.restype = ctypes.c_void_p
        kernel32.GlobalUnlock.argtypes = [wintypes.HANDLE]
        kernel32.GlobalUnlock.restype = wintypes.BOOL
        kernel32.GlobalFree.argtypes = [wintypes.HANDLE]
        kernel32.GlobalFree.restype = wintypes.HANDLE
        GMEM_MOVEABLE = 0x0002
        CF_DIB = 8
        CF_UNICODETEXT = 13
        formats = []
        if html_bytes:
            html_format = user32.RegisterClipboardFormatW("HTML Format")
            if html_format:
                formats.append((html_format, html_bytes))
        if dib:
            formats.append((CF_DIB, dib))
        formats.append((CF_UNICODETEXT, unicode_text))
        allocated = []
        opened = False
        try:
            if not user32.OpenClipboard(self.winfo_id()):
                raise OSError("Windows clipboard is busy")
            opened = True
            if not user32.EmptyClipboard():
                raise OSError("Could not clear Windows clipboard")
            for fmt, payload in formats:
                handle = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(payload))
                if not handle:
                    raise MemoryError("Could not allocate clipboard memory")
                pointer = kernel32.GlobalLock(handle)
                if not pointer:
                    kernel32.GlobalFree(handle)
                    raise MemoryError("Could not lock clipboard memory")
                ctypes.memmove(pointer, payload, len(payload))
                kernel32.GlobalUnlock(handle)
                if not user32.SetClipboardData(fmt, handle):
                    kernel32.GlobalFree(handle)
                    raise OSError("Could not publish clipboard format")
                allocated.append(handle)  # Windows owns the handle after publication.
            return bool(html_bytes and allocated)
        except Exception as exc:
            try:
                messagebox.showwarning("Clipboard copy", f"Rich clipboard copy could not be completed: {exc}", parent=self)
            except Exception:
                pass
            return bool(allocated)
        finally:
            if opened:
                user32.CloseClipboard()

    @staticmethod
    def _cf_html_bytes(fragment):
        """Build the Windows CF_HTML payload with byte-accurate fragment offsets."""
        import html
        fragment = fragment or "<table></table>"
        document = (
            "<html><body><!--StartFragment-->"
            + fragment
            + "<!--EndFragment--></body></html>"
        )
        prefix = (
            "Version:0.9\r\n"
            "StartHTML:0000000000\r\n"
            "EndHTML:0000000000\r\n"
            "StartFragment:0000000000\r\n"
            "EndFragment:0000000000\r\n"
        )
        prefix_bytes = prefix.encode("utf-8")
        doc_bytes = document.encode("utf-8")
        start_html = len(prefix_bytes)
        start_marker = "<!--StartFragment-->".encode("utf-8")
        end_marker = "<!--EndFragment-->".encode("utf-8")
        start_fragment = start_html + doc_bytes.index(start_marker) + len(start_marker)
        end_fragment = start_html + doc_bytes.index(end_marker)
        end_html = start_html + len(doc_bytes)
        header = (
            f"Version:0.9\r\n"
            f"StartHTML:{start_html:010d}\r\n"
            f"EndHTML:{end_html:010d}\r\n"
            f"StartFragment:{start_fragment:010d}\r\n"
            f"EndFragment:{end_fragment:010d}\r\n"
        )
        return (header + document).encode("utf-8")

    def _build_selection_clipboard_html(self, name, targets, cells=None):
        """Build an HTML table preserving the selected grid dimensions and formatting."""
        import html
        sheet = self.pages.get(name + "_tree")
        if sheet is None:
            return None
        labels = [str(v or "") for v in sheet.headers()]
        keys = ("sl", "badge", "name", "ppt_no", "nat", "cat", "agent", "status")
        row_ids = list(self.ledger_row_ids.get(name, []))
        selected_headers = targets.get("headers", [])
        if selected_headers:
            cols = list(selected_headers)
            rows = []
            selected_cells = set()
            include_headers = True
        else:
            selected_cells = set(cells if cells is not None else self._ribbon_cells(name))
            if not selected_cells and targets.get("rows"):
                selected_cells = {(r, c) for r in targets["rows"] for c in range(8)}
            if not selected_cells and targets.get("columns"):
                selected_cells = {(r, c) for r in range(len(row_ids)) for c in targets["columns"]}
            if not selected_cells:
                return None
            rows = sorted({r for r, _ in selected_cells if 0 <= r < len(row_ids)})
            cols = sorted({c for _, c in selected_cells if 0 <= c < 7})
            include_headers = bool(targets.get("rows") or targets.get("columns")
                                   or targets.get("include_headers")
                                   or getattr(self, "_vcore_selection_kind", {}).get(name) == "all")
        if not cols:
            return None
        positions = list(sheet.MT.col_positions)
        row_positions = list(sheet.MT.row_positions)
        widths = {c: max(24, int(positions[c + 1] - positions[c]))
                  for c in cols if c + 1 < len(positions)}
        heights = {r: max(18, int(row_positions[r + 1] - row_positions[r]))
                   for r in rows if r + 1 < len(row_positions)}
        if len(widths) != len(cols):
            return None
        header_height_row = self.c.execute(
            "SELECT value FROM settings WHERE key=?", ("header_height:" + str(name),)
        ).fetchone()
        header_height = max(28, int(header_height_row["value"])) if header_height_row else 36
        view_row = self.c.execute("SELECT style_json FROM view_styles WHERE view_name=?", (name,)).fetchone()
        view_style = json.loads(view_row["style_json"] or "{}") if view_row else {}
        column_styles = {}
        for cidx in cols:
            saved = self.c.execute(
                "SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",
                (name, keys[cidx])
            ).fetchone()
            column_styles[cidx] = (
                saved["anchor"] if saved else "center",
                json.loads(saved["style_json"] or "{}") if saved else {}
            )
        row_styles = {}
        cell_styles = {}
        for ridx in rows:
            wid = row_ids[ridx]
            saved = self.c.execute("SELECT style_json FROM row_styles WHERE worker_id=?", (wid,)).fetchone()
            row_styles[ridx] = json.loads(saved["style_json"] or "{}") if saved else {}
            for cidx in cols:
                saved_cell = self.c.execute(
                    "SELECT style_json FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",
                    (name, wid, keys[cidx])
                ).fetchone()
                cell_styles[(ridx, cidx)] = json.loads(saved_cell["style_json"] or "{}") if saved_cell else {}

        def css_color(value, fallback):
            value = str(value or fallback)
            return value if value.startswith("#") or value.startswith("rgb(") else fallback

        table_rows = []
        if include_headers:
            ths = []
            for cidx in cols:
                _, style = column_styles[cidx]
                align = style.get("header_align", "center")
                align = {"w": "left", "e": "right"}.get(align, align)
                css = (
                    f"width:{widths[cidx]}px;min-width:{widths[cidx]}px;"
                    f"height:{header_height}px;background-color:{css_color(style.get('header_fill'), '#4A1E18')};"
                    f"color:{css_color(style.get('header_foreground'), '#FFFFFF')};"
                    f"font-family:{html.escape(str(style.get('header_font', APP_FONT)))};"
                    f"font-size:{int(style.get('header_size', 10))}pt;"
                    f"font-weight:{'bold' if style.get('header_weight', 'bold') == 'bold' else 'normal'};"
                    f"font-style:{'italic' if style.get('header_italic') else 'normal'};"
                    f"text-align:{align};vertical-align:middle;border:1px solid #888;padding:4px 8px;"
                )
                ths.append(f'<th width="{widths[cidx]}" height="{header_height}" style="{css}">{html.escape(labels[cidx])}</th>')
            table_rows.append(f'<tr height="{header_height}">' + "".join(ths) + "</tr>")

        for ridx in rows:
            tds = []
            row_style = row_styles.get(ridx, {})
            for cidx in cols:
                cell_style = cell_styles.get((ridx, cidx), {})
                col_anchor, col_style = column_styles[cidx]
                align = cell_style.get("align", row_style.get("align", col_anchor))
                align = {"w": "left", "e": "right"}.get(align, align)
                valign = cell_style.get("vertical_align",
                         row_style.get("vertical_align",
                         col_style.get("vertical_align",
                         view_style.get("vertical_align", "middle"))))
                fill = cell_style.get("fill", row_style.get("fill", col_style.get("fill", "#080808")))
                fg = cell_style.get("foreground", row_style.get("foreground", col_style.get("foreground", "#FFFFFF")))
                bold = bool(view_style.get("bold", False) or row_style.get("bold")
                            or cell_style.get("bold") or col_style.get("bold"))
                italic = bool(view_style.get("italic", False) or row_style.get("italic")
                              or cell_style.get("italic") or col_style.get("italic"))
                font_name = view_style.get("font", APP_FONT)
                font_size = int(view_style.get("size", 10))
                value = sheet.get_cell_data(ridx, cidx)
                if cidx == 0 and not value:
                    value = str(ridx + 1)
                css = (
                    f"width:{widths[cidx]}px;min-width:{widths[cidx]}px;"
                    f"height:{heights.get(ridx, 40)}px;background-color:{css_color(fill, '#080808')};"
                    f"color:{css_color(fg, '#FFFFFF')};font-family:{html.escape(str(font_name))};"
                    f"font-size:{font_size}pt;font-weight:{'bold' if bold else 'normal'};"
                    f"font-style:{'italic' if italic else 'normal'};text-align:{align};"
                    f"vertical-align:{valign};white-space:pre-wrap;overflow-wrap:anywhere;"
                    "border:1px solid #666;padding:4px 8px;"
                )
                tds.append(f'<td width="{widths[cidx]}" height="{heights.get(ridx, 40)}" style="{css}">{html.escape(str(value or ""))}</td>')
            table_rows.append(f'<tr height="{heights.get(ridx, 40)}">' + "".join(tds) + "</tr>")
        table_style = "border-collapse:collapse;table-layout:fixed;font-family:'JetBrains Mono',monospace;"
        colgroup = "".join('<col style="width:{}px">'.format(widths[c]) for c in cols)
        table_width = sum(widths.values())
        return '<table width="{}" style="{}width:{}px;"><colgroup>{}</colgroup>{}</table>'.format(table_width, table_style, table_width, colgroup, "".join(table_rows))

    def _build_selection_clipboard_image(self, name, targets, cells=None):
        """Render the selected worker-grid cells with saved dimensions and formatting."""
        try:
            from PIL import Image, ImageDraw, ImageFont
            sheet = self.pages.get(name + "_tree")
            if sheet is None:
                return None
            labels = [str(v or "") for v in sheet.headers()]
            keys = ("sl", "badge", "name", "ppt_no", "nat", "cat", "agent", "status")
            row_ids = list(self.ledger_row_ids.get(name, []))
            selected_headers = targets.get("headers", [])
            if selected_headers:
                cols = list(selected_headers)
                rows = []
                selected_cells = set()
                include_headers = True
            else:
                selected_cells = set(cells if cells is not None else self._ribbon_cells(name))
                if not selected_cells and targets.get("rows"):
                    selected_cells = {(r, c) for r in targets["rows"] for c in range(8)}
                if not selected_cells and targets.get("columns"):
                    selected_cells = {(r, c) for r in range(len(row_ids)) for c in targets["columns"]}
                if not selected_cells:
                    return None
                rows = sorted({r for r, _ in selected_cells if 0 <= r < len(row_ids)})
                cols = sorted({c for _, c in selected_cells if 0 <= c < 7})
                include_headers = bool(targets.get("rows") or targets.get("columns")
                                       or targets.get("include_headers")
                                       or getattr(self, "_vcore_selection_kind", {}).get(name) == "all")
            if not cols:
                return None

            positions = list(sheet.MT.col_positions)
            row_positions = list(sheet.MT.row_positions)
            widths = {c: max(24, int(positions[c + 1] - positions[c]))
                      for c in cols if c + 1 < len(positions)}
            heights = {r: max(18, int(row_positions[r + 1] - row_positions[r]))
                       for r in rows if r + 1 < len(row_positions)}
            if len(widths) != len(cols):
                return None
            scale = 2
            header_height_row = self.c.execute(
                "SELECT value FROM settings WHERE key=?", ("header_height:" + str(name),)
            ).fetchone()
            header_height = max(28, int(header_height_row["value"])) if header_height_row else 36
            total_w = sum(widths.values())
            total_h = (header_height if include_headers else 0) + sum(heights.values())
            if total_w <= 0 or total_h <= 0 or total_w * scale > 30000 or total_h * scale > 30000:
                return None

            image = Image.new("RGB", (total_w * scale, total_h * scale), "#080808")
            draw = ImageDraw.Draw(image)
            def load_font(family=APP_FONT, size=10, weight="normal", italic=False):
                size = max(6, int(size)) * scale
                candidates = []
                if sys.platform == "win32":
                    base = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
                    stem = {"Segoe UI": "segoeui", "Arial": "arial", "Calibri": "calibri", "JetBrains Mono": "JetBrainsMono",
                            "Times New Roman": "times", "Courier New": "cour"}.get(family, "arial")
                    suffix = "bi" if weight == "bold" and italic else "b" if weight == "bold" else "i" if italic else ""
                    candidates.append(os.path.join(base, stem + suffix + ".ttf"))
                    if family == APP_FONT:
                        bundled_name = "JetBrainsMono-BoldItalic.ttf" if weight == "bold" and italic else "JetBrainsMono-Bold.ttf" if weight == "bold" else "JetBrainsMono-Italic.ttf" if italic else "JetBrainsMono-Regular.ttf"
                        candidates.insert(0, str(_resource_path(Path("assets") / "fonts" / bundled_name)))
                    candidates.append(os.path.join(base, stem + ".ttf"))
                candidates.extend([family, "DejaVuSans.ttf"])
                for candidate in candidates:
                    try:
                        return ImageFont.truetype(candidate, size=size)
                    except Exception:
                        continue
                return ImageFont.load_default()

            view_row = self.c.execute("SELECT style_json FROM view_styles WHERE view_name=?", (name,)).fetchone()
            view_style = json.loads(view_row["style_json"] or "{}") if view_row else {}
            body_font_name = view_style.get("font", APP_FONT)
            body_font_size = int(view_style.get("size", 10))
            body_bold = bool(view_style.get("bold", False))
            body_italic = bool(view_style.get("italic", False))
            column_styles = {}
            for cidx in cols:
                saved = self.c.execute(
                    "SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",
                    (name, keys[cidx])
                ).fetchone()
                column_styles[cidx] = (
                    saved["anchor"] if saved else "center",
                    json.loads(saved["style_json"] or "{}") if saved else {}
                )
            row_styles = {}
            cell_styles = {}
            for ridx in rows:
                wid = row_ids[ridx]
                saved = self.c.execute("SELECT style_json FROM row_styles WHERE worker_id=?", (wid,)).fetchone()
                row_styles[ridx] = json.loads(saved["style_json"] or "{}") if saved else {}
                for cidx in cols:
                    saved_cell = self.c.execute(
                        "SELECT style_json FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",
                        (name, wid, keys[cidx])
                    ).fetchone()
                    cell_styles[(ridx, cidx)] = json.loads(saved_cell["style_json"] or "{}") if saved_cell else {}

            def draw_text(text, x0, y0, cell_w, cell_h, font, color, anchor="center", valign="middle"):
                text = str(text or "")
                pad = 8 * scale
                max_width = max(8, cell_w - 2 * pad)
                lines = []
                for raw_line in text.splitlines() or [""]:
                    words = raw_line.split()
                    if not words:
                        lines.append("")
                        continue
                    current = ""
                    for word in words:
                        trial = (current + " " + word).strip()
                        if current and draw.textbbox((0, 0), trial, font=font)[2] > max_width:
                            lines.append(current)
                            current = word
                        else:
                            current = trial
                    lines.append(current)
                line_heights = [max(1, draw.textbbox((0, 0), line or " ", font=font)[3]
                                    - draw.textbbox((0, 0), line or " ", font=font)[1]) for line in lines]
                line_gap = 2 * scale
                text_h = sum(line_heights) + max(0, len(lines) - 1) * line_gap
                if valign == "top":
                    y = y0 + 4 * scale
                elif valign == "bottom":
                    y = y0 + cell_h - text_h - 4 * scale
                else:
                    y = y0 + (cell_h - text_h) // 2
                for line, line_h in zip(lines, line_heights):
                    bbox = draw.textbbox((0, 0), line or " ", font=font)
                    line_w = bbox[2] - bbox[0]
                    if anchor in ("w", "left"):
                        x = x0 + pad
                    elif anchor in ("e", "right"):
                        x = x0 + cell_w - pad - line_w
                    else:
                        x = x0 + (cell_w - line_w) // 2
                    if y + line_h <= y0 + cell_h:
                        draw.text((x, y - bbox[1]), line, font=font, fill=color)
                    y += line_h + line_gap

            y = 0
            if include_headers:
                x = 0
                for cidx in cols:
                    _, style = column_styles[cidx]
                    fill = style.get("header_fill", "#4A1E18")
                    fg = style.get("header_foreground", "#FFFFFF")
                    font = load_font(style.get("header_font", APP_FONT),
                                     style.get("header_size", 10),
                                     style.get("header_weight", "bold"),
                                     style.get("header_italic", False))
                    anchor = {"w": "w", "left": "w", "e": "e", "right": "e"}.get(
                        style.get("header_align", "center"), "center")
                    w = widths[cidx] * scale
                    h = header_height * scale
                    draw.rectangle((x, y, x + w - 1, y + h - 1), fill=fill, outline="#888888", width=scale)
                    draw_text(labels[cidx], x, y, w, h, font, fg, anchor)
                    x += w
                y += header_height * scale

            for ridx in rows:
                x = 0
                h = heights[ridx] * scale
                row_style = row_styles.get(ridx, {})
                for cidx in cols:
                    w = widths[cidx] * scale
                    cell_style = cell_styles.get((ridx, cidx), {})
                    col_anchor, col_style = column_styles[cidx]
                    fill = cell_style.get("fill", row_style.get("fill", col_style.get("fill", "#080808")))
                    fg = cell_style.get("foreground", row_style.get("foreground", col_style.get("foreground", "#FFFFFF")))
                    is_bold = body_bold or bool(row_style.get("bold")) or bool(cell_style.get("bold")) or bool(col_style.get("bold"))
                    is_italic = body_italic or bool(row_style.get("italic")) or bool(cell_style.get("italic")) or bool(col_style.get("italic"))
                    font = load_font(body_font_name, body_font_size,
                                     "bold" if is_bold else "normal", is_italic)
                    value = sheet.get_cell_data(ridx, cidx)
                    if cidx == 0 and not value:
                        value = str(ridx + 1)
                    valign = cell_style.get("vertical_align",
                             row_style.get("vertical_align",
                             col_style.get("vertical_align",
                             view_style.get("vertical_align", "middle"))))
                    draw.rectangle((x, y, x + w - 1, y + h - 1), fill=fill, outline="#666666", width=scale)
                    draw_text(value, x, y, w, h, font, fg, col_anchor, valign)
                    x += w
                y += h
            return image
        except Exception:
            return None

    def ribbon_copy(self,name):
        targets=self._selection_targets(name)
        if targets.get("headers"):
            labels=list(self.pages[name+"_tree"].headers())
            payload="\t".join(str(labels[c] or "") for c in targets["headers"])
            image = self._build_selection_clipboard_image(name, targets)
            html_payload = self._build_selection_clipboard_html(name, targets)
            self._publish_grid_clipboard(payload, image, html_payload)
            self.set_toolbar_hint("Copied selected heading(s) as formatted image and plain text")
            return "break"
        cells=self._ribbon_cells(name)
        if not cells:
            messagebox.showinfo("Copy","Select cells, rows or columns first.",parent=self);return
        rows=sorted({r for r,c in cells});cols=sorted({c for r,c in cells})
        sheet=self.pages[name+"_tree"];selected=set(cells)
        # A whole-column copy includes its heading as the first clipboard row.
        # A whole-row copy also includes the column labels so pasted data stays identifiable.
        include_headers=bool(targets["columns"] or targets["rows"] or targets.get("include_headers"))
        lines=[]
        if include_headers:
            labels=list(sheet.headers())
            lines.append("\t".join(str(labels[c] or "") for c in cols))
        lines.extend("\t".join(str(sheet.get_cell_data(r,c) or "") if (r,c) in selected else "" for c in cols) for r in rows)
        payload="\n".join(lines)
        image = self._build_selection_clipboard_image(name, targets, cells)
        html_payload = self._build_selection_clipboard_html(name, targets, cells)
        self._publish_grid_clipboard(payload, image, html_payload)
        return "break"

    def ribbon_cut(self,name):
        if self._selection_targets(name).get("headers"):return self.ribbon_copy(name)
        self.ribbon_copy(name);self.ribbon_clear(name);return "break"

    def ribbon_paste(self,name):
        targets=self._selection_targets(name)
        if targets.get("headers"):
            try:raw=self.clipboard_get()
            except tk.TclError:messagebox.showinfo("Paste","Clipboard is empty.",parent=self);return
            sheet=self.pages.get(name+"_tree");labels=list(sheet.headers())
            values=raw.rstrip("\r\n").split("\t")
            for idx,value in zip(targets["headers"],values):labels[idx]=value
            sheet.headers(labels)
            self.c.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                           ("column_headers:"+str(name),json.dumps(labels)))
            self.c.commit();self._draw_header_workspace(name);return
        try:raw=self.clipboard_get()
        except tk.TclError:messagebox.showinfo("Paste","Clipboard is empty.",parent=self);return
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        targets=self._selection_targets(name)
        cur=sheet.get_currently_selected()
        if targets["cells"]:
            start_row=min(r for r,c in targets["cells"]);start_col=min(c for r,c in targets["cells"])
        elif targets["rows"]:
            start_row=min(targets["rows"]);start_col=0
        elif targets["columns"]:
            start_row=0;start_col=min(targets["columns"])
        elif cur:
            start_row=cur.row;start_col=cur.column
        else:
            messagebox.showinfo("Paste","Select a destination cell, row or column first.",parent=self);return
        matrix=[line.split("\t") for line in raw.rstrip("\r\n").splitlines()];updates={}
        max_rows=len(self.ledger_row_ids.get(name,[]))
        for dr,line in enumerate(matrix):
            for dc,value in enumerate(line):
                r=start_row+dr;c=start_col+dc
                if r<max_rows and c<8:updates[(r,c)]=value
        count=self._ribbon_write_cells(name,updates)
        messagebox.showinfo("Paste",f"Pasted {count} cell value(s).",parent=self)

    def ribbon_clear_menu(self,name):
        self.show_popup_menu([
            ("Clear selected cells",lambda:self.ribbon_clear_scope(name,"cells")),
            ("Clear current row",lambda:self.ribbon_clear_scope(name,"current_row")),
            ("Clear selected rows",lambda:self.ribbon_clear_scope(name,"rows")),
            None,
            ("Clear current column",lambda:self.ribbon_clear_scope(name,"current_column")),
            ("Clear selected columns",lambda:self.ribbon_clear_scope(name,"columns"))
        ],self.winfo_pointerx(),self.winfo_pointery())

    def ribbon_clear_scope(self,name,scope):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        targets=self._selection_targets(name)
        if targets.get("headers"):
            messagebox.showinfo("Clear","Use Rename heading to change heading text. Worker data was not touched.",parent=self);return
        row_ids=self.ledger_row_ids.get(name,[])
        current=sheet.get_currently_selected()
        rows=set();cols=set();cells=set()
        if scope=="cells":
            cells=set(targets["cells"])
            if not cells and current:cells.add((current.row,current.column))
        elif scope=="current_row":
            if current:rows={current.row}
            else:rows=set(targets["rows"])
        elif scope=="rows":
            rows=set(targets["rows"])
            if not rows and current:rows={current.row}
        elif scope=="current_column":
            if targets["columns"]:cols=set(targets["columns"])
            elif current:cols={current.column}
        elif scope=="columns":
            cols=set(targets["columns"])
            if not cols and current:cols={current.column}
        if rows:cells.update((r,c) for r in rows for c in range(1,7))
        if cols:cells.update((r,c) for r in range(len(row_ids)) for c in cols if c>0)
        cells={(r,c) for r,c in cells if 0<=r<len(row_ids) and 0<c<8}
        if not cells:
            messagebox.showinfo("Clear","Select a row, column or cell first.",parent=self);return
        count=self._ribbon_write_cells(name,{cell:"" for cell in cells})
        messagebox.showinfo("Clear",f"Cleared {count} cell value(s).",parent=self)

    def ribbon_clear(self,name):
        self.ribbon_clear_scope(name,"cells")

    def edit_selected_worker(self,name):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        if self._selection_targets(name).get("headers"):
            messagebox.showinfo("Worker action","A heading is selected, not a worker row. Worker records were not changed.",parent=self);return
        rows=sorted(sheet.get_selected_rows())
        if not rows:
            current=sheet.get_currently_selected()
            rows=[current.row] if current else []
        row_ids=self.ledger_row_ids.get(name,[])
        ids=[row_ids[r] for r in rows if 0<=r<len(row_ids)]
        if len(ids)!=1:
            messagebox.showinfo("Edit worker","Select exactly one worker row using the selection column, then click EDIT SELECTED.",parent=self);return
        self.selected_id=ids[0]
        self.worker_form(self.selected_id)

    def ribbon_change_font_size(self,name,step):
        targets=self._selection_targets(name)
        if targets.get("headers"):
            keys=("sl","badge","name","ppt_no","nat","cat","agent","status")
            for idx in targets["headers"]:
                row=self.c.execute("SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,keys[idx])).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                style["header_size"]=max(7,min(36,int(style.get("header_size",10))+step))
                self.c.execute("INSERT INTO column_styles(view_name,column_key,anchor,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,column_key) DO UPDATE SET style_json=excluded.style_json",
                               (name,keys[idx],row["anchor"] if row else "center",json.dumps(style)))
            self.c.commit();self._draw_header_workspace(name);return
        row=self.c.execute("SELECT style_json FROM view_styles WHERE view_name=?",(name,)).fetchone()
        style=json.loads(row["style_json"]) if row else {"font":APP_FONT,"size":10,"weight":"normal"}
        self._set_view_font(name,size=max(7,min(36,int(style.get("size",10))+step)))
    def ribbon_number_format(self,name,kind):
        cells=self._ribbon_cells(name);mapping=self._ribbon_field_map();updates={}
        for r,col in cells:
            if col==0:continue
            field=self.c.execute("SELECT id FROM fields WHERE name=?",(mapping[col],)).fetchone()
            if not field:continue
            value=getv(self.c,self.ledger_row_ids[name][r],field["id"]).strip()
            try:
                number=float(value.replace("$","").replace(",","").replace("%",""))
                if kind=="Currency":formatted=f"${number:,.2f}"
                elif kind=="Percent":formatted=f"{number if '%' in value else number*100:.2f}%"
                else:formatted=f"{number:.2f}"
                updates[(r,col)]=formatted
            except Exception:pass
        count=self._ribbon_write_cells(name,updates)
        messagebox.showinfo("Number format",f"Formatted {count} numeric cell(s).",parent=self)

    def ribbon_conditional(self,name):
        cells=self._ribbon_cells(name)
        if not cells:messagebox.showinfo("Conditional formatting","Select cells or rows first.",parent=self);return
        threshold=simpledialog.askfloat("Conditional formatting","Highlight selected numeric cells greater than:",parent=self)
        if threshold is None:return
        sheet=self.pages[name+"_tree"]
        for r,col in cells:
            try:
                value=float(str(sheet.get_cell_data(r,col)).replace("$","").replace(",",""))
                if value>threshold:sheet.highlight_cells(cells=[(r,col)],bg="#FFF2CC",fg="#000000",redraw=False)
            except Exception:pass
        sheet.refresh()

    def ribbon_format_table(self,name):
        sheet=self.pages.get(name+"_tree")
        if sheet:
            for r in range(len(self.ledger_row_ids.get(name,[]))):
                if r%2:sheet.highlight_rows([r],bg="#242424",fg="#FFFFFF",redraw=False)
            sheet.refresh()

    def ribbon_cell_styles(self,name):
        items=[]
        for label,fill,fg in (("Normal","#111111","#FFFFFF"),("Good","#375623","#FFFFFF"),("Warning","#FFF2CC","#7F6000"),("Bad","#9C0006","#FFFFFF"),("Input","#DDEBF7","#1F1F1F")):
            items.append((label,lambda b=fill,f=fg:(self._apply_selection_style(name,"fill",b),self._apply_selection_style(name,"foreground",f))))
        self.show_popup_menu(items,self.winfo_pointerx(),self.winfo_pointery())

    def ribbon_autofit(self,name):
        sheet=self.pages.get(name+"_tree")
        if sheet:sheet.set_column_widths([65,120,240,180,130,130,190]);sheet.refresh()

    def ribbon_autosum(self,name):
        sheet=self.pages.get(name+"_tree");values=[]
        if sheet:
            for r,c in self._ribbon_cells(name):
                try:values.append(float(str(sheet.get_cell_data(r,c)).replace("$","").replace(",","").replace("%","")))
                except Exception:pass
        if not values:messagebox.showinfo("AutoSum","Select cells containing numeric values.",parent=self);return
        messagebox.showinfo("AutoSum",f"SUM = {sum(values):,.2f}\nCOUNT = {len(values)}",parent=self)

    def ribbon_fill_down(self,name):
        cells=self._ribbon_cells(name)
        if not cells:messagebox.showinfo("Fill down","Select a range with a top cell first.",parent=self);return
        sheet=self.pages[name+"_tree"];rows=sorted({r for r,c in cells});cols=sorted({c for r,c in cells});updates={}
        for col in cols:
            source=next((r for r in rows if (r,col) in cells),None)
            if source is not None:
                for r in rows:
                    if r>source:updates[(r,col)]=sheet.get_cell_data(source,col)
        count=self._ribbon_write_cells(name,updates)
        messagebox.showinfo("Fill down",f"Filled {count} cell(s).",parent=self)

    def ribbon_sort(self,name):
        sheet=self.pages.get(name+"_tree");cur=sheet.get_currently_selected() if sheet else None
        if not cur or cur.column==0:messagebox.showinfo("Sort","Select a cell in the column to sort.",parent=self);return
        col=cur.column;field=self.c.execute("SELECT id FROM fields WHERE name=?",(self._ribbon_field_map()[col],)).fetchone()
        if not field:return
        ids=list(self.ledger_row_ids.get(name,[]));descending=not getattr(self,"ribbon_sort_desc",{}).get((name,col),False)
        ids.sort(key=lambda wid:getv(self.c,wid,field["id"]).casefold(),reverse=descending)
        self.ribbon_sort_desc=getattr(self,"ribbon_sort_desc",{});self.ribbon_sort_desc[(name,col)]=descending
        data=[]
        for i,wid in enumerate(ids):
            vals=[str(i+1)]
            for field_name in self._ribbon_field_map()[1:]:
                f=self.c.execute("SELECT id FROM fields WHERE name=? AND archived=0",(field_name,)).fetchone()
                vals.append(getv(self.c,wid,f["id"]) if f else "")
            data.append(vals)
        self.ledger_row_ids[name]=ids;sheet.set_sheet_data(data,redraw=True,reset_row_positions=True)

    def ribbon_find(self,name):
        query=simpledialog.askstring("Find","Find text in this worker list:",parent=self)
        if query is not None:self.pages[name+"_search"].set(query);self.refresh_page(name)

    def remember_sheet_target(self,name,event=None):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        current=sheet.get_currently_selected()
        if current:
            self.cell_rows[name]=current.row
            self.cell_columns[name]=current.column

    def _format_menu(self,name,kind):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        items=[]
        if kind=="align":
            for label,value in (("Left","w"),("Center","center"),("Right","e")):
                items.append((label,lambda v=value:self._set_column_alignment(name,v)))
        elif kind=="font":
            for value in (APP_FONT,"Arial","Segoe UI","Calibri","Times New Roman","Courier New","Consolas"):
                items.append((value,lambda v=value:self._set_view_font(name,font=v)))
        elif kind=="size":
            for value in (8,9,10,11,12,14,16,18,20,24,28,32):
                items.append((str(value),lambda v=value:self._set_view_font(name,size=v)))
        elif kind in ("fill","foreground"):
            palette=(("White","#FFFFFF"),("Light grey","#BDBDBD"),("Yellow","#FFF200"),
                     ("Orange","#F4B183"),("Red","#C00000"),("Green","#70AD47"),
                     ("Blue","#4472C4"),("Purple","#8064A2"),("Black","#000000"))
            for label,value in palette:
                items.append((label,lambda v=value:self._apply_selection_style(name,kind,v)))
        self.show_popup_menu(items,self.winfo_pointerx(),self.winfo_pointery())

    def _mark_sheet_selection(self,name,kind):
        self._vcore_selection_kind=getattr(self,"_vcore_selection_kind",{})
        self._vcore_selection_kind[name]=kind
        if kind!="header":
            selected=getattr(self,"_vcore_selected_headers",{})
            if selected.pop(name,None) is not None:self._draw_header_workspace(name)
            self.remember_sheet_target(name)
            self.select_worker(name)
    def _selection_targets(self,name):
        sheet=self.pages.get(name+"_tree")
        empty={"rows":[],"columns":[],"cells":[],"headers":[]}
        if sheet is None:return empty
        kind=getattr(self,"_vcore_selection_kind",{}).get(name)
        if kind=="all":
            empty["rows"]=list(range(len(self.ledger_row_ids.get(name,[]))))
            empty["columns"]=list(range(8))
            return empty
        if kind=="header":
            empty["headers"]=sorted(c for c in getattr(self,"_vcore_selected_headers",{}).get(name,set()) if 0<=c<8)
            return empty
        if kind=="range":
            empty["include_headers"]=True
        row_count=len(self.ledger_row_ids.get(name,[]))
        rows=sorted(r for r in sheet.get_selected_rows() if 0<=r<row_count)
        cols=sorted(c for c in sheet.get_selected_columns() if 0<=c<8)
        if kind=="row" and rows:empty["rows"]=rows;return empty
        if cols and not rows:empty["columns"]=cols;return empty
        if rows and not cols:empty["rows"]=rows;return empty
        cells=sorted((r,c) for r,c in sheet.get_selected_cells() if 0<=r<row_count and 0<=c<8)
        if not cells:
            current=sheet.get_currently_selected()
            if current and 0<=current.row<row_count and 0<=current.column<8:
                cells=[(current.row,current.column)]
        empty["cells"]=cells
        return empty
    def _apply_selection_style(self,name,key,value):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        targets=self._selection_targets(name)
        if targets.get("headers"):
            keys=("sl","badge","name","ppt_no","nat","cat","agent","status")
            for idx in targets["headers"]:
                col=keys[idx]
                row=self.c.execute("SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,col)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                style["header_fill" if key=="fill" else "header_foreground"]=value
                self.c.execute("INSERT INTO column_styles(view_name,column_key,anchor,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,column_key) DO UPDATE SET style_json=excluded.style_json",
                               (name,col,row["anchor"] if row else "center",json.dumps(style)))
            self.c.commit();self._draw_header_workspace(name);return
        row_ids=getattr(self,"ledger_row_ids",{}).get(name,[])
        if targets["rows"]:
            for idx in targets["rows"]:
                if idx>=len(row_ids):continue
                wid=row_ids[idx]
                row=self.c.execute("SELECT style_json FROM row_styles WHERE worker_id=?",(wid,)).fetchone()
                style=json.loads(row["style_json"]) if row else {}
                style["fill" if key=="fill" else "foreground"]=value
                self.c.execute("INSERT INTO row_styles(worker_id,style_json) VALUES(?,?) ON CONFLICT(worker_id) DO UPDATE SET style_json=excluded.style_json",(wid,json.dumps(style)))
            self.c.commit()
        elif targets["columns"]:
            for idx in targets["columns"]:
                col=("sl","badge","name","ppt_no","nat","cat","agent","status")[idx]
                row=self.c.execute("SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,col)).fetchone()
                style=json.loads(row["style_json"]) if row else {}
                style["fill" if key=="fill" else "foreground"]=value
                # A selected heading is part of its column: persist matching
                # formatting for the header canvas as well as the body cells.
                style["header_fill" if key=="fill" else "header_foreground"]=value
                anchor=row["anchor"] if row else "center"
                self.c.execute("INSERT INTO column_styles(view_name,column_key,anchor,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,column_key) DO UPDATE SET style_json=excluded.style_json",(name,col,anchor,json.dumps(style)))
            self.c.commit()
        else:
            for r,cidx in targets["cells"]:
                if r>=len(row_ids):continue
                wid=row_ids[r]; col=("sl","badge","name","ppt_no","nat","cat","agent","status")[cidx]
                row=self.c.execute("SELECT style_json FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",(name,wid,col)).fetchone()
                style=json.loads(row["style_json"]) if row else {}
                style["fill" if key=="fill" else "foreground"]=value
                self.c.execute("INSERT INTO cell_styles(view_name,worker_id,column_key,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,worker_id,column_key) DO UPDATE SET style_json=excluded.style_json",(name,wid,col,json.dumps(style)))
            self.c.commit()
        # Colour/font-colour changes are visual-only. Do not rebuild the
        # worker table here: a full refresh can reset transient alignment,
        # selection, row geometry and column sizing while the user is styling.
        # Reapply only the affected highlights in place, preserving alignment.
        if targets["rows"]:
            for idx in targets["rows"]:
                if idx>=len(row_ids):continue
                wid=row_ids[idx]
                saved=self.c.execute("SELECT style_json FROM row_styles WHERE worker_id=?",(wid,)).fetchone()
                style=json.loads(saved["style_json"] or "{}") if saved else {}
                sheet.highlight_rows([idx],bg=style.get("fill"),fg=style.get("foreground"),redraw=False)
        elif targets["columns"]:
            for idx in targets["columns"]:
                col=("sl","badge","name","ppt_no","nat","cat","agent","status")[idx]
                saved=self.c.execute("SELECT style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,col)).fetchone()
                style=json.loads(saved["style_json"] or "{}") if saved else {}
                sheet.highlight_columns([idx],bg=style.get("fill"),fg=style.get("foreground"),redraw=False)
            self._draw_header_workspace(name)
        else:
            for r,cidx in targets["cells"]:
                if r>=len(row_ids):continue
                wid=row_ids[r];col=("sl","badge","name","ppt_no","nat","cat","agent","status")[cidx]
                saved=self.c.execute("SELECT style_json FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",(name,wid,col)).fetchone()
                style=json.loads(saved["style_json"] or "{}") if saved else {}
                sheet.highlight_cells(cells=[(r,cidx)],bg=style.get("fill"),fg=style.get("foreground"),redraw=False)
        sheet.refresh()

    def _set_view_font(self,name,font=None,size=None):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        targets=self._selection_targets(name)
        if targets.get("headers"):
            keys=("sl","badge","name","ppt_no","nat","cat","agent","status")
            for idx in targets["headers"]:
                key=keys[idx]
                row=self.c.execute("SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,key)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                if font is not None:style["header_font"]=font
                if size is not None:style["header_size"]=int(size)
                self.c.execute("INSERT INTO column_styles(view_name,column_key,anchor,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,column_key) DO UPDATE SET style_json=excluded.style_json",
                               (name,key,row["anchor"] if row else "center",json.dumps(style)))
            self.c.commit();self._draw_header_workspace(name);return
        if targets["columns"]:
            # Heading formatting is stored per selected column and survives refresh/restart.
            for idx in targets["columns"]:
                key=("sl","badge","name","ppt_no","nat","cat","agent","status")[idx]
                row=self.c.execute("SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,key)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                if font is not None:style["header_font"]=font
                if size is not None:style["header_size"]=int(size)
                anchor=row["anchor"] if row else "center"
                self.c.execute("INSERT INTO column_styles(view_name,column_key,anchor,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,column_key) DO UPDATE SET style_json=excluded.style_json",(name,key,anchor,json.dumps(style)))
            self.c.commit()
            self._apply_header_fonts(name)
            return
        row=self.c.execute("SELECT style_json FROM view_styles WHERE view_name=?",(name,)).fetchone()
        style=json.loads(row["style_json"]) if row else {"font":APP_FONT,"size":10,"weight":"normal"}
        if font is not None:style["font"]=font
        if size is not None:style["size"]=int(size)
        self.c.execute("INSERT INTO view_styles(view_name,style_json) VALUES(?,?) ON CONFLICT(view_name) DO UPDATE SET style_json=excluded.style_json",(name,json.dumps(style)))
        self.c.commit()
        sheet.font((style["font"],style["size"],style.get("weight","normal")))

    def _apply_header_fonts(self,name):
        self._draw_header_workspace(name)
    def _toggle_row_flag(self,name,flag):
        targets=self._selection_targets(name)
        if targets.get("headers"):
            keys=("sl","badge","name","ppt_no","nat","cat","agent","status")
            for idx in targets["headers"]:
                key=keys[idx]
                row=self.c.execute("SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,key)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                prop="header_"+flag
                style[prop]=not bool(style.get(prop,False))
                if flag=="bold":style["header_weight"]="bold" if style[prop] else "normal"
                self.c.execute("INSERT INTO column_styles(view_name,column_key,anchor,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,column_key) DO UPDATE SET style_json=excluded.style_json",
                               (name,key,row["anchor"] if row else "center",json.dumps(style)))
            self.c.commit();self._draw_header_workspace(name);return
        if targets["columns"]:
            for idx in targets["columns"]:
                key=("sl","badge","name","ppt_no","nat","cat","agent","status")[idx]
                row=self.c.execute("SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,key)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                style[flag]=not bool(style.get(flag,False))
                style["header_weight"]="bold" if style.get("bold") else "normal"
                anchor=row["anchor"] if row else "center"
                self.c.execute("INSERT INTO column_styles(view_name,column_key,anchor,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,column_key) DO UPDATE SET style_json=excluded.style_json",(name,key,anchor,json.dumps(style)))
            self.c.commit()
            self._apply_header_fonts(name)
            return
        row=self.c.execute("SELECT style_json FROM view_styles WHERE view_name=?",(name,)).fetchone()
        style=json.loads(row["style_json"]) if row else {"font":APP_FONT,"size":10,"bold":False,"italic":False,"underline":False}
        style[flag]=not bool(style.get(flag,False))
        # tksheet supports view-level bold/italic font styles; underline is
        # retained as a preference for forward compatibility with a richer grid.
        font_style="bold" if style.get("bold") else ("italic" if style.get("italic") else "normal")
        style["weight"]=font_style
        self.c.execute("INSERT INTO view_styles(view_name,style_json) VALUES(?,?) ON CONFLICT(view_name) DO UPDATE SET style_json=excluded.style_json",(name,json.dumps(style)))
        self.c.commit()
        self.pages[name+"_tree"].font((style.get("font",APP_FONT),int(style.get("size",10)),font_style))

    def _set_vertical_alignment(self,name,vertical):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        targets=self._selection_targets(name)
        row_ids=self.ledger_row_ids.get(name,[])
        keys=("sl","badge","name","ppt_no","nat","cat","agent","status")
        changed=False
        if targets["rows"]:
            # Row selection is the strongest range action: persist on the row
            # and on each cell so existing column/cell styles cannot override it.
            for ridx in targets["rows"]:
                if ridx>=len(row_ids):continue
                wid=row_ids[ridx]
                row=self.c.execute("SELECT style_json FROM row_styles WHERE worker_id=?",(wid,)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                style["vertical_align"]=vertical
                self.c.execute("INSERT INTO row_styles(worker_id,style_json) VALUES(?,?) ON CONFLICT(worker_id) DO UPDATE SET style_json=excluded.style_json",(wid,json.dumps(style)))
                for cidx,col in enumerate(keys):
                    cell=self.c.execute("SELECT style_json FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",(name,wid,col)).fetchone()
                    cstyle=json.loads(cell["style_json"] or "{}") if cell else {}
                    cstyle["vertical_align"]=vertical
                    self.c.execute("INSERT INTO cell_styles(view_name,worker_id,column_key,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,worker_id,column_key) DO UPDATE SET style_json=excluded.style_json",(name,wid,col,json.dumps(cstyle)))
                changed=True
        elif targets["columns"]:
            # A column action supersedes stale cell-specific vertical settings.
            for cidx in targets["columns"]:
                if cidx>=len(keys):continue
                col=keys[cidx]
                row=self.c.execute("SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,col)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                style["vertical_align"]=vertical
                self.c.execute("INSERT INTO column_styles(view_name,column_key,anchor,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,column_key) DO UPDATE SET style_json=excluded.style_json",(name,col,row["anchor"] if row else "center",json.dumps(style)))
                for wid in row_ids:
                    cell=self.c.execute("SELECT style_json FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",(name,wid,col)).fetchone()
                    if not cell:continue
                    cstyle=json.loads(cell["style_json"] or "{}")
                    cstyle.pop("vertical_align",None)
                    if cstyle:
                        self.c.execute("UPDATE cell_styles SET style_json=? WHERE view_name=? AND worker_id=? AND column_key=?",(json.dumps(cstyle),name,wid,col))
                    else:
                        self.c.execute("DELETE FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",(name,wid,col))
                changed=True
        elif targets["cells"]:
            for ridx,cidx in targets["cells"]:
                if ridx>=len(row_ids) or cidx>=len(keys):continue
                wid=row_ids[ridx];col=keys[cidx]
                row=self.c.execute("SELECT style_json FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",(name,wid,col)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                style["vertical_align"]=vertical
                self.c.execute("INSERT INTO cell_styles(view_name,worker_id,column_key,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,worker_id,column_key) DO UPDATE SET style_json=excluded.style_json",(name,wid,col,json.dumps(style)))
                changed=True
        else:
            messagebox.showinfo("Vertical alignment","Select cells, rows or columns first.",parent=self);return
        if changed:
            self.c.commit()
            # The installed redraw hook reapplies vertical positioning once.
            sheet.refresh()

    def _install_vertical_alignment_hook(self,sheet,name):
        mt=getattr(sheet,"MT",None)
        if mt is None or getattr(mt,"_vcore_vertical_hook",False):return
        original=mt.main_table_redraw_grid_and_text
        def redraw_with_vertical_alignment(*args,**kwargs):
            result=original(*args,**kwargs)
            try:self._apply_vertical_alignment(name)
            except Exception:pass
            return result
        mt.main_table_redraw_grid_and_text=redraw_with_vertical_alignment
        mt._vcore_vertical_hook=True

    def _apply_vertical_alignment(self,name):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        mt=getattr(sheet,"MT",None)
        if mt is None:return
        row_ids=self.ledger_row_ids.get(name,[])
        if not row_ids:return
        keys=("sl","badge","name","ppt_no","nat","cat","agent","status")
        styles={}
        for ridx,wid in enumerate(row_ids):
            row=self.c.execute("SELECT style_json FROM row_styles WHERE worker_id=?",(wid,)).fetchone()
            style=json.loads(row["style_json"] or "{}") if row else {}
            if style.get("vertical_align"):
                for c in range(len(keys)):styles[(ridx,c)]=style["vertical_align"]
        key_to_idx={key:i for i,key in enumerate(keys)}
        for col,style_json in self.c.execute("SELECT column_key,style_json FROM column_styles WHERE view_name=?",(name,)).fetchall():
            c=key_to_idx.get(col)
            style=json.loads(style_json or "{}")
            if c is not None and style.get("vertical_align"):
                for r in range(len(row_ids)):styles[(r,c)]=style["vertical_align"]
        for wid,col,style_json in self.c.execute("SELECT worker_id,column_key,style_json FROM cell_styles WHERE view_name=?",(name,)).fetchall():
            r=row_ids.index(wid) if wid in row_ids else None;c=key_to_idx.get(col)
            style=json.loads(style_json or "{}")
            if r is not None and c is not None and style.get("vertical_align"):styles[(r,c)]=style["vertical_align"]
        if not styles:return
        cell_items={}
        for iid in list(getattr(mt,"disp_text",{}).keys()):
            try:
                tags=mt.gettags(iid)
                for tag in tags:
                    if "_" in tag:
                        left,right=tag.split("_",1)
                        if left.isdigit() and right.isdigit():
                            key=(int(left),int(right))
                            if key in styles:cell_items.setdefault(key,[]).append(iid)
                            break
            except Exception:continue
        for (r,c),items in cell_items.items():
            if r+1>=len(mt.row_positions):continue
            top=float(mt.row_positions[r]);bottom=float(mt.row_positions[r+1])
            boxes=[mt.bbox(iid) for iid in items]
            boxes=[b for b in boxes if b]
            if not boxes:continue
            text_top=min(b[1] for b in boxes);text_bottom=max(b[3] for b in boxes)
            text_height=text_bottom-text_top;cell_height=bottom-top
            mode=styles[(r,c)]
            target_top=top+3 if mode=="top" else (bottom-3-text_height if mode=="bottom" else top+(cell_height-text_height)/2)
            delta=target_top-text_top
            if abs(delta)>0.5:
                for iid in items:
                    coords=mt.coords(iid)
                    if len(coords)>=2:mt.coords(iid,coords[0],coords[1]+delta)

    def _set_column_alignment(self,name,anchor):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        targets=self._selection_targets(name)
        row_ids=self.ledger_row_ids.get(name,[])
        keys=("sl","badge","name","ppt_no","nat","cat","agent","status")
        if targets.get("headers"):
            for idx in targets["headers"]:
                col=keys[idx]
                row=self.c.execute("SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,col)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                style["header_align"]=anchor
                self.c.execute("INSERT INTO column_styles(view_name,column_key,anchor,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,column_key) DO UPDATE SET style_json=excluded.style_json",(name,col,row["anchor"] if row else "center",json.dumps(style)))
            self.c.commit()
            self._draw_header_workspace(name)
            return
        if targets["rows"]:
            for ridx in targets["rows"]:
                if ridx>=len(row_ids):continue
                wid=row_ids[ridx]
                row=self.c.execute("SELECT style_json FROM row_styles WHERE worker_id=?",(wid,)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                style["align"]=anchor
                self.c.execute("INSERT INTO row_styles(worker_id,style_json) VALUES(?,?) ON CONFLICT(worker_id) DO UPDATE SET style_json=excluded.style_json",(wid,json.dumps(style)))
                # Cell-level settings otherwise win over row and column styles.
                for col in keys:
                    cell=self.c.execute("SELECT style_json FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",(name,wid,col)).fetchone()
                    cstyle=json.loads(cell["style_json"] or "{}") if cell else {}
                    cstyle["align"]=anchor
                    self.c.execute("INSERT INTO cell_styles(view_name,worker_id,column_key,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,worker_id,column_key) DO UPDATE SET style_json=excluded.style_json",(name,wid,col,json.dumps(cstyle)))
            sheet.align_rows(rows=targets["rows"],align=anchor,redraw=False)
            for ridx in targets["rows"]:
                sheet.align_cells(cells=[(ridx,c) for c in range(len(keys))],align=anchor,redraw=False)
        elif targets["columns"]:
            for cidx in targets["columns"]:
                if cidx>=len(keys):continue
                col=keys[cidx]
                row=self.c.execute("SELECT anchor,style_json FROM column_styles WHERE view_name=? AND column_key=?",(name,col)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                style["align"]=anchor
                self.c.execute("INSERT INTO column_styles(view_name,column_key,anchor,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,column_key) DO UPDATE SET anchor=excluded.anchor,style_json=excluded.style_json",(name,col,anchor,json.dumps(style)))
                # Persist the column command onto every cell in that column.
                # Cell styles are reapplied after column styles during refresh,
                # so updating each cell prevents stale alignment overrides.
                for ridx,wid in enumerate(row_ids):
                    cell=self.c.execute("SELECT style_json FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",(name,wid,col)).fetchone()
                    cstyle=json.loads(cell["style_json"] or "{}") if cell else {}
                    cstyle["align"]=anchor
                    self.c.execute("INSERT INTO cell_styles(view_name,worker_id,column_key,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,worker_id,column_key) DO UPDATE SET style_json=excluded.style_json",(name,wid,col,json.dumps(cstyle)))
                sheet.align_cells(cells=[(ridx,cidx) for ridx in range(len(row_ids))],align=anchor,redraw=False)
        elif targets["cells"]:
            for ridx,cidx in targets["cells"]:
                if ridx>=len(row_ids) or cidx>=len(keys):continue
                wid=row_ids[ridx];col=keys[cidx]
                row=self.c.execute("SELECT style_json FROM cell_styles WHERE view_name=? AND worker_id=? AND column_key=?",(name,wid,col)).fetchone()
                style=json.loads(row["style_json"] or "{}") if row else {}
                style["align"]=anchor
                self.c.execute("INSERT INTO cell_styles(view_name,worker_id,column_key,style_json) VALUES(?,?,?,?) ON CONFLICT(view_name,worker_id,column_key) DO UPDATE SET style_json=excluded.style_json",(name,wid,col,json.dumps(style)))
            sheet.align_cells(cells=targets["cells"],align=anchor,redraw=False)
        else:
            messagebox.showinfo("Alignment","Select a cell, row or column first.",parent=self);return
        self.c.commit()
        sheet.refresh()
    def refresh_summary_cards(self,name):
        """Render the selected worker's details in the upper information panel."""
        cards=self.pages.get(name+"_cards")
        if not cards:return
        # Keep card widgets alive between worker selections. Recreating all
        # cards on every click causes visible flicker/blur while Tk redraws.
        # Use a denser two-row card panel so more worker rows remain visible.
        cards.configure(bg="#000000",height=176)
        cards.pack_propagate(False)
        worker_id=getattr(self,"selected_id",None)
        if worker_id not in self.ledger_row_ids.get(name,[]):
            worker_id=None
        if worker_id is not None:
            exists=self.c.execute("SELECT 1 FROM workers WHERE id=? AND archived=0",(worker_id,)).fetchone()
            if not exists:worker_id=None
        option_color_row=self.c.execute("SELECT value FROM settings WHERE key='worker_details_option_text_colors'").fetchone()
        try:
            dashboard_option_colors=json.loads(option_color_row["value"]) if option_color_row else {}
            if not isinstance(dashboard_option_colors,dict):dashboard_option_colors={}
        except (TypeError,ValueError,json.JSONDecodeError):
            dashboard_option_colors={}
        field_rows_all=field_rows(self.c)
        fields_by_name={str(field["name"]).strip().upper():field["id"] for field in field_rows_all}
        def value_for(*names):
            for field_name in names:
                field_id=fields_by_name.get(field_name.upper())
                if field_id is not None and worker_id is not None:
                    value=getv(self.c,worker_id,field_id)
                    if str(value or "").strip():
                        return str(value).strip()
            return "—"
        arrived=value_for("ARRIVED DATE")
        joining=value_for("JOINING DATE")
        def display_worker_date(raw):
            if raw=="—":return raw
            return format_date_value(self.c,raw) or raw
        joining_display=display_worker_date(joining)
        arrived_display=display_worker_date(arrived)
        milestone="—"
        milestone_reached=False
        if joining!="—":
            target,remaining,_elapsed=counters(joining)
            if target:
                try:
                    milestone_date=date.fromisoformat(target)
                    milestone_reached=milestone_date<=date.today()
                    milestone=f"{milestone_date.strftime('%d %b %Y')}  ({remaining}d left)"
                except (TypeError,ValueError):
                    pass
        ticket_date=value_for("TICKET DATE")
        if ticket_date!="—":ticket_date=format_date_value(self.c,ticket_date) or ticket_date
        ticket_details="\n".join((
            (ticket_date if ticket_date != "—" else "") + (", " if ticket_date != "—" and value_for("TICKET TIME") != "—" else "") + (format_time_value(self.c, value_for("TICKET TIME")) if value_for("TICKET TIME") != "—" else ""),
            (value_for("AIRPORT") if value_for("AIRPORT") != "—" else "") + (", " if value_for("AIRPORT") != "—" and value_for("TERMINAL") != "—" else "") + (value_for("TERMINAL") if value_for("TERMINAL") != "—" else ""),
        )).strip("\n")
        passport_expiry_display=display_worker_date(
            value_for("PASSPORT EXPIRY DATE","PPT EXP","PPT EXPIRY",
                      "PASSPORT EXPIRY","PASSPORT EXP")
        )
        resume_submission=value_for("RESUME SUBMISSION DATE")
        if resume_submission=="—":
            resume_row=self.c.execute(
                "SELECT uploaded_at FROM resumes WHERE worker_id=? AND archived=0 ORDER BY uploaded_at DESC,id DESC LIMIT 1",
                (worker_id,)
            ).fetchone() if worker_id is not None else None
            if resume_row and resume_row["uploaded_at"]:
                resume_submission=str(resume_row["uploaded_at"])[:10]
        resume_submission=display_worker_date(resume_submission)
        mol_signed=display_worker_date(value_for("MOL SIGNED DATE"))
        details=[
            ("BADGE",value_for("BADGE")),
            ("NAME",value_for("NAME")),
            ("PASSPORT NUMBER",value_for("PASSPORT NUMBER","PASSPORT","PPT NO","PPT NO.")),
            ("PASSPORT EXPIRY DATE",passport_expiry_display),
            ("NATIONALITY",value_for("NATIONALITY","NAT")),
            ("CATEGORY",value_for("CATEGORY","CAT")),
            ("AGENT",value_for("AGENT")),
            ("RESUME SUBMISSION DATE",resume_submission),
            ("COMPANY NAME",value_for("COMPANY NAME","COMPANY")),
            ("MOL SIGNED DATE",mol_signed),
            ("E-VISA STATUS",value_for("E-VISA STATUS","EVISA STATUS")),
            ("E-VISA EXPIRE DATE",display_worker_date(value_for("E-VISA EXPIRE DATE","EVISA EXPIRY DATE","E VISA EXPIRY DATE"))),
            ("IMMIGRATION STATUS",value_for("IMMIGRATION STATUS")),
            ("TICKET DETAILS",ticket_details),
            ("ARRIVED DATE",arrived_display),
            ("JOINING DATE",joining_display),
            ("WORKER STATUS",worker_status_display(value_for("STATUS","WORKER STATUS","WORK STATUS"), joining, worker_id, self.c)),
            ("6 MONTH MILE STONE",milestone),
        ]
        # Nine columns keep all 18 dashboard cards visible in two compact rows.
        for column in range(9):
            cards.grid_columnconfigure(column,weight=1,uniform="worker_detail")
        for row in range(2):
            cards.grid_rowconfigure(row,weight=1,uniform="worker_detail")
        card_widgets=getattr(self,"_summary_card_widgets",{})
        if name not in card_widgets:
            card_widgets[name]={}
            dashboard_icons = {
                "BADGE":"▣","NAME":"♙","PASSPORT NUMBER":"▤",
                "PASSPORT EXPIRY DATE":"◷","NATIONALITY":"⚑","CATEGORY":"▦",
                "AGENT":"♟","RESUME SUBMISSION DATE":"▧","COMPANY NAME":"▥",
                "MOL SIGNED DATE":"✓","E-VISA STATUS":"✈","E-VISA EXPIRE DATE":"◷","IMMIGRATION STATUS":"⇄",
                "TICKET DETAILS":"▣","ARRIVED DATE":"⇩","JOINING DATE":"＋",
                "WORKER STATUS":"●","6 MONTH MILE STONE":"★",
            }
            for column in range(9):
                cards.grid_columnconfigure(column,weight=1,uniform="worker_detail")
            for row in range(2):
                cards.grid_rowconfigure(row,weight=1,uniform="worker_detail")
            for index,(label,_value) in enumerate(details):
                row,column=divmod(index,9)
                card=tk.Frame(cards,bg="#080808",highlightbackground="#3B3B3B",
                              highlightthickness=1,bd=0)
                card.grid(row=row,column=column,sticky="nsew",
                          padx=(0 if column==0 else 2,0),pady=(0 if row==0 else 2,0))
                heading=tk.Frame(card,bg="#080808")
                heading.pack(fill="x",padx=6,pady=(3,0))
                tk.Label(heading,text=dashboard_icons.get(label,"•"),bg="#080808",
                         fg="#D0D0D0",font=("Segoe UI Symbol",10,"bold"),
                         anchor="w").pack(side="left",padx=(0,4))
                tk.Label(heading,text=label,bg="#080808",fg="#AFAFAF",
                         font=("Segoe UI",7,"bold"),anchor="w").pack(
                             side="left",fill="x",expand=True)
                value_area=tk.Frame(card,bg="#080808")
                value_area.pack(fill="both",expand=True,padx=6,pady=(0,3))
                value_line=tk.Frame(value_area,bg="#080808")
                value_line.pack(fill="both",expand=True)
                value_label=tk.Label(value_line,text="—",bg="#080808",fg="#FFFFFF",
                                     font=("Segoe UI",8 if label=="TICKET DETAILS" else 9,"bold"),
                                     anchor="nw",justify="left")
                value_label.pack(side="left",fill="both",expand=True)
                code_label=tk.Label(value_line,text="",bg="#080808",fg="#FFFFFF",
                                    font=("Segoe UI",9,"bold"),anchor="ne")
                countdown_label=None
                if label=="E-VISA EXPIRE DATE":
                    countdown_label=tk.Label(value_line,text="",bg="#080808",fg="#35C759",
                                             font=("Segoe UI",8,"bold"),anchor="e",justify="right")
                    countdown_label.pack(side="right",padx=(5,0))
                if label in ("PASSPORT NUMBER","PASSPORT EXPIRY DATE","NATIONALITY"):
                    copy_row=tk.Frame(value_area,bg="#080808")
                    copy_row.pack(fill="x",side="bottom",pady=(2,0))
                    copy_button=tk.Button(copy_row,text="COPY",
                        bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",
                        activeforeground="#FFFFFF",relief="flat",bd=0,
                        font=("Segoe UI",6,"bold"),padx=5,pady=1,cursor="hand2")
                    copy_button.pack(side="right")
                else:
                    copy_button=None
                value_label.bind("<Configure>",
                    lambda event,widget=value_label,code=code_label:
                    widget.configure(wraplength=max(55,event.width-(42 if code.winfo_manager() else 4))))
                card_widgets[name][label]={
                    "value":value_label,"code":code_label,"copy":copy_button,
                    "countdown":countdown_label
                }
            self._summary_card_widgets=card_widgets
        label_aliases={
            "NATIONALITY":"NATIONALITY","NAT":"NATIONALITY",
            "CATEGORY":"CATEGORY","CAT":"CATEGORY",
            "IMMIGRATION STATUS":"IMMIGRATION STATUS",
            "WORKER STATUS":"WORKER STATUS","STATUS":"WORKER STATUS",
            "COMPANY NAME":"COMPANY NAME","COMPANY":"COMPANY NAME",
            "AGENT":"AGENT","AIRPORT":"AIRPORT","TERMINAL":"TERMINAL",
            "TERMINAL NO.":"TERMINAL","TERMINAL NO":"TERMINAL",
        }
        for label,value in details:
            widgets=card_widgets[name][label]
            shown=value if value else "—"
            option_value=str(value).split(" | ")[0].strip()
            target_label=label_aliases.get(str(label).strip().upper(),str(label).strip())
            option_map=next((v for k,v in dashboard_option_colors.items()
                             if label_aliases.get(str(k).strip().upper(),str(k).strip()).casefold()==target_label.casefold()),{})
            custom_color=next((v for k,v in option_map.items()
                               if str(k).strip().casefold()==option_value.casefold()),None) if isinstance(option_map,dict) else None
            value_color=custom_color or "#FFFFFF"
            if (not isinstance(value_color,str) or len(value_color)!=7
                    or not value_color.startswith("#")
                    or any(ch not in "0123456789abcdefABCDEF" for ch in value_color[1:])):
                value_color="#FFFFFF"
            displayed_upper=str(shown).upper()
            if "REJECTED" in displayed_upper or "CANCELLED" in displayed_upper:
                value_color="#FF3B30"
            elif "RUNAWAY" in displayed_upper:
                value_color="#FFD54A"
            elif ("APPROVED" in displayed_upper or "NOT REQUIRED" in displayed_upper
                  or "ACTIVE" in displayed_upper
                  or (label=="E-VISA EXPIRE DATE" and displayed_upper=="USED")):
                value_color="#35C759"
            elif label=="6 MONTH MILE STONE" and milestone_reached:
                value_color="#35C759"
            nationality_code=("205" if label=="NATIONALITY" and str(value or "").strip().upper() in ("INDIA","INDIAN") else "")
            widgets["value"].configure(text=shown,fg=value_color)
            if label=="E-VISA EXPIRE DATE" and widgets.get("countdown") is not None:
                # Countdown colours: green >=30 days, yellow 20-29, red below 20 or expired.
                expiry=parse_flexible_date(value) if value and value!="—" else None
                if expiry:
                    days_left=(expiry-date.today()).days
                    countdown_text=str(days_left)
                    countdown_color="#35C759" if days_left>=30 else ("#FFD54A" if days_left>=20 else "#FF3B30")
                else:
                    countdown_text=""
                    countdown_color="#35C759"
                widgets["countdown"].configure(text=countdown_text,fg=countdown_color)
            if nationality_code:
                widgets["code"].configure(text=nationality_code)
                if not widgets["code"].winfo_manager():
                    widgets["code"].pack(side="right",padx=(5,0))
            else:
                widgets["code"].configure(text="")
                if widgets["code"].winfo_manager():
                    widgets["code"].pack_forget()
            if widgets["copy"] is not None:
                copy_value=(nationality_code if label=="NATIONALITY" else str(value or "").strip())
                widgets["copy"].configure(command=lambda v=copy_value:
                    (self.clipboard_clear(),self.clipboard_append(v)) if v and v!="—" else None)
        has_worker=worker_id is not None
        action_state="normal" if has_worker else "disabled"
        action_cursor="hand2" if has_worker else "arrow"
        self.resume_button.configure(
            state=action_state,cursor=action_cursor,
            fg="#35C759" if has_worker and self._dashboard_has_resume(worker_id) else "#FFFFFF"
        )
        self.ticket_button.configure(
            state=action_state,cursor=action_cursor,
            fg="#35C759" if has_worker and self._dashboard_has_ticket(worker_id) else "#FFFFFF"
        )
        self.download_button.configure(state=action_state,cursor=action_cursor)
        self.delete_worker_button.configure(state=action_state,cursor=action_cursor)
    def _dashboard_has_resume(self,worker_id):
        row=self.c.execute(
            "SELECT stored_path FROM resumes WHERE worker_id=? AND archived=0 ORDER BY uploaded_at DESC,id DESC LIMIT 1",
            (worker_id,)
        ).fetchone()
        return bool(row and row["stored_path"] and Path(row["stored_path"]).is_file())

    def _dashboard_has_ticket(self,worker_id):
        row=self.c.execute(
            "SELECT stored_path FROM worker_tickets WHERE worker_id=? ORDER BY rowid DESC LIMIT 1",
            (worker_id,)
        ).fetchone()
        return bool(row and row["stored_path"] and Path(row["stored_path"]).is_file())

    def _selected_worker_resume(self):
        worker_id=getattr(self,"selected_id",None)
        if worker_id is None:
            messagebox.showinfo("Resume","Select a worker first.",parent=self)
            return None
        row=self.c.execute("SELECT * FROM resumes WHERE worker_id=? AND archived=0 ORDER BY uploaded_at DESC,id DESC LIMIT 1",(worker_id,)).fetchone()
        if row is None:
            messagebox.showinfo("Resume not found","No resume is linked to the selected worker.",parent=self)
            return None
        path=Path(row["stored_path"])
        if not path.is_file():
            messagebox.showerror("Resume unavailable",f"The saved resume file could not be found:\\n{path}",parent=self)
            return None
        return row

    def open_selected_worker_resume(self):
        row=self._selected_worker_resume()
        if row is None:return
        try:
            path=Path(row["stored_path"])
            if sys.platform=="win32":os.startfile(str(path))
            elif sys.platform=="darwin":subprocess.Popen(["open",str(path)])
            else:subprocess.Popen(["xdg-open",str(path)])
        except Exception as exc:
            messagebox.showerror("Cannot open resume",str(exc),parent=self)

    def show_selected_worker_ticket_details(self):
        worker_id=getattr(self,"selected_id",None)
        if worker_id is None:
            messagebox.showinfo("Ticket Details","Select a worker first.",parent=self)
            return

        values={}
        for field_name in ("TICKET DATE","TICKET TIME","AIRPORT","TERMINAL"):
            field=self.c.execute(
                "SELECT id FROM fields WHERE name=? COLLATE NOCASE AND archived=0 LIMIT 1",
                (field_name,)
            ).fetchone()
            values[field_name]=getv(self.c,worker_id,field["id"]) if field else ""

        ticket=self.c.execute(
            "SELECT filename,stored_path FROM worker_tickets WHERE worker_id=?",
            (worker_id,)
        ).fetchone()

        date_value=values["TICKET DATE"] or "—"
        if date_value!="—":date_value=format_date_value(self.c,date_value) or date_value
        time_value=format_time_value(self.c,values["TICKET TIME"]) or (values["TICKET TIME"] or "—")
        message="\\n".join([
            "DATE: "+date_value,
            "TIME: "+time_value,
            "AIRPORT: "+(values["AIRPORT"] or "—"),
            "TERMINAL NO.: "+(values["TERMINAL"] or "—"),
            "ATTACHED FILE: "+(ticket["filename"] if ticket else "No ticket uploaded")
        ])

        if ticket is None:
            messagebox.showinfo("TICKET DETAILS",message,parent=self)
            return

        ticket_file=Path(ticket["stored_path"])
        if not ticket_file.is_file():
            messagebox.showerror(
                "Ticket unavailable",
                "The ticket record exists, but its saved file cannot be found.\\n\\n"
                "Please upload the ticket again in Worker Details.",
                parent=self
            )
            return

        try:
            if sys.platform=="win32":
                os.startfile(str(ticket_file))
            elif sys.platform=="darwin":
                subprocess.Popen(["open",str(ticket_file)])
            else:
                subprocess.Popen(["xdg-open",str(ticket_file)])
        except Exception as exc:
            messagebox.showerror(
                "Cannot open ticket",
                "The ticket is saved, but it could not be opened.\\n\\n"+str(exc),
                parent=self
            )
            return

        messagebox.showinfo("TICKET DETAILS",message,parent=self)

    def download_selected_worker_resume(self):
        row=self._selected_worker_resume()
        if row is None:return
        try:
            destination=filedialog.asksaveasfilename(parent=self,title="Download worker resume",
                initialfile=row["filename"],defaultextension=".pdf",
                filetypes=[("PDF documents","*.pdf")])
            if not destination:return
            shutil.copy2(row["stored_path"],destination)
            messagebox.showinfo("Resume downloaded",f"Resume saved to:\\n{destination}",parent=self)
        except Exception as exc:
            messagebox.showerror("Download failed",str(exc),parent=self)
    def tab_changed(self,_=None):
        page=self.nb.nametowidget(self.nb.select())
        for n,p in self.pages.items():
            if p==page and isinstance(n,str) and not n.endswith(("_tree","_search")): self.current_view=n; break
    def _open_core_custom_status_popup(self,name):
        popup=tk.Toplevel(self)
        popup.title("Custom Status Filter")
        popup.configure(bg="#080808")
        popup.transient(self)
        popup.resizable(False,False)
        popup.grab_set()
        popup.update_idletasks()
        width,height=380,165
        x=self.winfo_rootx()+(self.winfo_width()-width)//2
        y=self.winfo_rooty()+(self.winfo_height()-height)//2
        popup.geometry(f"{width}x{height}+{max(0,x)}+{max(0,y)}")
        tk.Label(popup,text="ENTER CUSTOM STATUS",bg="#080808",fg="#FFFFFF",
                 font=("Segoe UI",10,"bold")).pack(anchor="w",padx=18,pady=(18,8))
        entry=tk.Entry(popup,bg="#FFFFFF",fg="#000000",insertbackground="#000000",
                       relief="solid",bd=1,font=(APP_FONT,11))
        entry.pack(fill="x",padx=18,ipady=7)
        entry.insert(0,self.pages.get(name+"_status_custom_filter",""))
        buttons=tk.Frame(popup,bg="#080808")
        buttons.pack(fill="x",padx=18,pady=14)
        def apply_filter():
            value=entry.get().strip()
            if not value:
                messagebox.showwarning("Custom Status","Enter a status to filter.",parent=popup)
                entry.focus_set()
                return
            self.pages[name+"_status_custom_filter"]=value
            self.pages[name+"_status_filter"].set("CUSTOM")
            popup.destroy()
            self.refresh_page(name)
        def cancel():
            self.pages[name+"_status_filter"].set("ALL")
            self.pages[name+"_status_custom_filter"]=""
            popup.destroy()
            self.refresh_page(name)
        tk.Button(buttons,text="APPLY",command=apply_filter,bg="#292929",fg="#FFFFFF",
                  activebackground="#444444",activeforeground="#FFFFFF",
                  relief="flat",padx=18,pady=6).pack(side="right",padx=(6,0))
        tk.Button(buttons,text="CANCEL",command=cancel,bg="#171717",fg="#D0D0D0",
                  activebackground="#333333",activeforeground="#FFFFFF",
                  relief="flat",padx=18,pady=6).pack(side="right")
        entry.bind("<Return>",lambda event:apply_filter())
        popup.bind("<Escape>",lambda event:cancel())
        entry.focus_set()

    def refresh_page(self,name):
        sheet=self.pages[name+"_tree"]
        self._install_vertical_alignment_hook(sheet,name)
        fields=field_rows(self.c)
        by_name={f["name"]:f for f in fields}
        # CORE worker grid: keep the requested eight-column order, including the saved STATUS field.
        columns=[
            ("sl","SL",None,65),("badge","BADGE","BADGE",120),
            ("name","NAME","NAME",240),("ppt_no","PPT NO","PASSPORT",180),
            ("nat","NAT","NAT",130),("cat","CATEGORY","CATEGORY",150),
            ("agent","AGENT","AGENT",170),("status","STATUS","STATUS",130),
        ]
        headers=[item[1] for item in columns]
        term=self.pages[name+"_search"].get().strip().casefold()
        all_ids=[row["id"] for row in self.c.execute("SELECT id FROM workers WHERE archived=0 ORDER BY id").fetchall()]
        key_counts={"PASSPORT":{},"BADGE":{}}
        key_ids={}
        for candidate in all_ids:
            for key_name in ("PASSPORT","BADGE"):
                field=by_name.get(key_name)
                value=getv(self.c,candidate,field["id"]).strip().casefold() if field else ""
                if value:
                    key_counts[key_name][value]=key_counts[key_name].get(value,0)+1
                    key_ids.setdefault(candidate,set()).add((key_name,value))
        data=[]; row_ids=[]; xxx_row_indices=[]
        for wid in all_ids:
            values_by_name={field["name"]:getv(self.c,wid,field["id"]) for field in fields}
            # Skip rows only when every saved field is empty. Do not remove
            # the underlying worker, values, resumes, photos, or audit data.
            if not any(str(value or "").strip() for value in values_by_name.values()):
                continue
            agent=values_by_name.get("AGENT","")
            if name not in ("ALL","CORE") and agent.casefold()!=name.casefold():continue
            if term and term not in " ".join(str(v or "") for v in values_by_name.values()).casefold():continue
            vals=[str(len(data)+1)]
            for key,label,field_name,width in columns[1:]:
                vals.append(str(values_by_name.get(field_name,"") or "") if field_name else "")
            data.append(vals);row_ids.append(wid)
            if any(str(value or "").strip().casefold()=="xxx" for value in values_by_name.values()):
                xxx_row_indices.append(len(data)-1)
        self.ledger_row_ids[name]=row_ids
        saved_headers=self.c.execute("SELECT value FROM settings WHERE key=?",
                                      ("column_headers:"+str(name),)).fetchone()
        if saved_headers:
            try:
                custom=json.loads(saved_headers["value"])
                if isinstance(custom,list) and len(custom)==len(headers):
                    headers=[str(value) for value in custom]
            except (TypeError,ValueError,json.JSONDecodeError):pass
        sheet.headers(headers)
        # Force a real redraw after replacing the grid data. Preserve the
        # existing cell formatting; row/column/cell styles are reapplied below.
        # Reset displayed row positions on every refresh. Keeping the old
        # row-position map can leave newly loaded records hidden in tksheet,
        # even while the summary card correctly counts them.
        sheet.set_sheet_data(data,reset_col_positions=False,reset_row_positions=True,
                             redraw=True,reset_highlights=False,keep_formatting=True)
        # Explicitly unhide all data rows in case a previous view/format action
        # left a row hidden. Reapply saved row/cell formatting below.
        sheet.display_rows("all",redraw=False)
        # Restore this view's saved widths after every data refresh. The
        # saved values override defaults and remain in SQLite after app restart.
        sheet.set_column_widths(self._saved_sheet_column_widths(name))
        sheet.after_idle(lambda n=name,s=sheet:self._fit_sheet_columns(n,s))
        sheet.table_align("center",redraw=False)
        # Reapply persistent view-level font preferences.
        view=self.c.execute("SELECT style_json FROM view_styles WHERE view_name=?",(name,)).fetchone()
        if view:
            style=json.loads(view["style_json"])
            sheet.font((style.get("font",APP_FONT),int(style.get("size",10)),style.get("weight","normal")))
        # Reapply row, column and individual-cell colours after every refresh.
        for ridx,wid in enumerate(row_ids):
            saved=self.c.execute("SELECT style_json FROM row_styles WHERE worker_id=?",(wid,)).fetchone()
            style=json.loads(saved["style_json"]) if saved else {}
            if style.get("fill") or style.get("foreground"):
                sheet.highlight_rows([ridx],bg=style.get("fill"),fg=style.get("foreground"),redraw=False)
            if style.get("align"):
                sheet.align_rows(rows=[ridx],align=style["align"],redraw=False)
        key_to_idx={"sl":0,"badge":1,"name":2,"ppt_no":3,"nat":4,"cat":5,"agent":6,"status":7}
        for col,anchor,style_json in self.c.execute("SELECT column_key,anchor,style_json FROM column_styles WHERE view_name=?",(name,)).fetchall():
            idx=key_to_idx.get(col)
            if idx is None:continue
            sheet.align_columns(columns=[idx],align=anchor,redraw=False)
            style=json.loads(style_json or "{}")
            if style.get("fill") or style.get("foreground"):
                sheet.highlight_columns([idx],bg=style.get("fill"),fg=style.get("foreground"),redraw=False)
        for wid,col,style_json in self.c.execute("SELECT worker_id,column_key,style_json FROM cell_styles WHERE view_name=?",(name,)).fetchall():
            if wid not in row_ids or col not in key_to_idx:continue
            style=json.loads(style_json or "{}")
            if style.get("fill") or style.get("foreground"):
                sheet.highlight_cells(cells=[(row_ids.index(wid),key_to_idx[col])],
                                      bg=style.get("fill"),fg=style.get("foreground"),redraw=False)
            if style.get("align"):
                sheet.align_cells(cells=[(row_ids.index(wid),key_to_idx[col])],align=style["align"],redraw=False)
        for ridx in xxx_row_indices:
            sheet.highlight_rows([ridx],bg="#000000",fg="#FFD84D",redraw=False)
        self._apply_header_fonts(name)
        self._draw_header_workspace(name)
        sheet.refresh()
        # Data refresh can restore saved widths; refit only after every grid
        # style/data operation is complete and the parent geometry is settled.
        sheet.after_idle(lambda n=name,s=sheet:self._schedule_sheet_fit(n,s))
        self.refresh_summary_cards(name)
    def refresh_all(self):
        # Enforce the no-empty-worker rule before rebuilding any section.
        purge_empty_worker_records(self.c)
        # Refresh every page backed by the local database. Auxiliary widgets
        # are refreshed through their owning page to preserve layout, searches
        # and saved column widths.
        ledger_pages = [
            n for n in self.pages
            if not n.endswith(("_cards", "_tree", "_search", "_format_toolbar",
                               "_header_canvas", "_header_spacer", "_header_right_spacer",
                               "_letter_spacer", "_letter_right_spacer",
                               "_select_all_corner", "_letter_select_all_corner",
                               "_tablewrap"))
            and n + "_tree" in self.pages and n + "_search" in self.pages
        ]
        for name in ledger_pages:
            self.refresh_page(name)
        if hasattr(self,"resume_tree"): self.search_resumes()
        if hasattr(self,"count_tree"): self.refresh_countdown()
        if hasattr(self,"payment_sheet"): self.refresh_payment_details()
        self.refresh_dashboard()
        agent_refresh=getattr(self,"_refresh_agent_directory_view",None)
        if callable(agent_refresh):
            try:agent_refresh()
            except (tk.TclError,sqlite3.Error):pass

    def refresh_everything(self):
        """Refresh all database-backed sections without changing saved data."""
        try:
            self.c.commit()
            self.refresh_all()
            if hasattr(self,"field_tree"):self.refresh_field_tree()
            try:self._highlight_active_navigation(self.current_view)
            except (AttributeError,tk.TclError):pass
            if hasattr(self,"global_refresh_button"):
                self.global_refresh_button.configure(fg="#70D9B4")
                self.after(650,lambda:self.global_refresh_button.configure(fg="#FFFFFF")
                           if self.global_refresh_button.winfo_exists() else None)
        except (sqlite3.Error,tk.TclError,RuntimeError) as exc:
            messagebox.showerror("Refresh failed",str(exc),parent=self)
    def ensure_agent_name(self, raw_name, imported=False):
        """Register an agent name, restoring it when explicitly imported."""
        name = (raw_name or "").strip()
        if not name:
            return ""
        existing = self.c.execute(
            "SELECT name FROM agents WHERE name=? COLLATE NOCASE LIMIT 1", (name,)
        ).fetchone()
        if existing:
            self.c.execute("UPDATE agents SET active=1 WHERE name=? COLLATE NOCASE", (name,))
            if imported:
                self.c.execute("DELETE FROM deleted_agents WHERE name=? COLLATE NOCASE", (name,))
            return existing["name"]
        if not imported and self.c.execute(
            "SELECT 1 FROM deleted_agents WHERE name=? COLLATE NOCASE LIMIT 1", (name,)
        ).fetchone():
            return ""
        canonical = name.upper()
        self.c.execute("INSERT OR IGNORE INTO agents(name,active) VALUES(?,1)", (canonical,))
        if imported:
            self.c.execute("DELETE FROM deleted_agents WHERE name=? COLLATE NOCASE", (canonical,))
        return canonical

    def sync_agent_directory(self, imported_worker_ids=None):
        """Synchronize the Agent Directory from saved worker AGENT values."""
        fields = {f["name"]: f["id"] for f in field_rows(self.c)}
        agent_id = fields.get("AGENT")
        if agent_id is None:
            return
        if imported_worker_ids is None:
            rows = self.c.execute("SELECT id FROM workers WHERE archived=0").fetchall()
        elif imported_worker_ids:
            placeholders = ",".join("?" for _ in imported_worker_ids)
            rows = self.c.execute(
                f"SELECT id FROM workers WHERE archived=0 AND id IN ({placeholders})",
                list(imported_worker_ids)
            ).fetchall()
        else:
            rows = []
        for row in rows:
            name = getv(self.c, row["id"], agent_id)
            if name:
                self.ensure_agent_name(name, imported=imported_worker_ids is not None)
        self.c.commit()

    def select_worker(self,name):
        if getattr(self,"_vcore_selection_kind",{}).get(name)=="header":return
        sheet=self.pages.get(name+"_tree")
        if sheet is None or getattr(self,"_vcore_selection_kind",{}).get(name)=="column":return
        rows=sorted(sheet.get_selected_rows())
        if not rows:
            current=sheet.get_currently_selected()
            rows=[current.row] if current else []
        row_ids=self.ledger_row_ids.get(name,[])
        self.selected_id=row_ids[rows[0]] if rows and rows[0]<len(row_ids) else None
        self.refresh_summary_cards(name)
    def copy_tree_cell(self,event=None):
        name=getattr(self,"current_view","")
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        current=sheet.get_currently_selected()
        if current and current.row<len(self.ledger_row_ids.get(name,[])):
            value=sheet.get_cell_data(current.row,current.column)
            self.clipboard_clear();self.clipboard_append(str(value));self.update()

    def copy_selected_rows(self,name=None):
        name=name or self.current_view
        if self._selection_targets(name).get("headers"):
            messagebox.showinfo("Copy rows","A heading is selected. Use the Copy command to copy only the selected heading.",parent=self);return
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        rows=sorted(sheet.get_selected_rows())
        if not rows:rows=sorted({r for r,c in sheet.get_selected_cells()})
        if not rows:
            current=sheet.get_currently_selected()
            rows=[current.row] if current else []
        if not rows:
            messagebox.showinfo("Copy","Select one or more rows or cells first.",parent=self);return
        lines=["\t".join(str(v or "") for v in sheet.headers())]
        lines.extend("\t".join(str(v or "") for v in sheet.get_row_data(r)) for r in rows)
        payload="\n".join(lines)
        targets={"rows":rows,"columns":[],"cells":[],"headers":[],"include_headers":True}
        image=self._build_selection_clipboard_image(name,targets)
        html_payload=self._build_selection_clipboard_html(name,targets)
        self._publish_grid_clipboard(payload,image,html_payload)
        messagebox.showinfo("Copied",f"Copied {len(rows)} selected row(s) as formatted image and plain text.",parent=self)
    def handle_copy(self,event=None):
        name=getattr(self,"current_view","")
        if name+"_tree" in self.pages:
            targets=self._selection_targets(name)
            if targets.get("headers"):return self.ribbon_copy(name)
            if targets["columns"] or targets["cells"]:return self.ribbon_copy(name)
            self.copy_selected_rows(name)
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
            if action["type"] == "grid_edit":
                for wid, fields in action["before"].items():
                    for fid, value in fields.items():setv(self.c,wid,fid,value)
                self.c.commit();self.refresh_page(action.get("view",self.current_view))
                messagebox.showinfo("Undo","The last grid change was undone.",parent=self)
            elif action["type"] == "edit":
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

    @staticmethod
    def _remove_managed_worker_file(path,managed_dir):
        if not path:return
        try:
            candidate=Path(path).resolve(); root=Path(managed_dir).resolve()
            if candidate!=root and root in candidate.parents and candidate.is_file():
                candidate.unlink()
        except (OSError,RuntimeError,ValueError):
            pass

    def delete_selected_workers(self,name):
        sheet=self.pages.get(name+"_tree")
        if sheet is None:return
        if self._selection_targets(name).get("headers"):
            messagebox.showinfo("Worker action","A heading is selected, not a worker row. Worker records were not changed.",parent=self);return
        rows=sorted(sheet.get_selected_rows())
        if not rows:rows=sorted({r for r,c in sheet.get_selected_cells()})
        if not rows:
            current=sheet.get_currently_selected()
            rows=[current.row] if current else []
        row_ids=self.ledger_row_ids.get(name,[])
        ids=[row_ids[r] for r in rows if r<len(row_ids)]
        if not ids:
            messagebox.showinfo("Delete","Select one or more worker rows first.",parent=self);return
        if not messagebox.askyesno("Confirm permanent delete",
                f"Permanently delete {len(ids)} selected worker record(s), including their saved resumes, photos, tickets and worker details?\n\nThis cannot be undone.",
                icon="warning",parent=self):return
        try:
            managed_files=[]
            for wid in ids:
                managed_files.extend((row["stored_path"],RESUMES) for row in self.c.execute(
                    "SELECT stored_path FROM resumes WHERE worker_id=?",(wid,)).fetchall())
                ticket=self.c.execute("SELECT stored_path FROM worker_tickets WHERE worker_id=?",(wid,)).fetchone()
                if ticket:managed_files.append((ticket["stored_path"],TICKETS))
                photo=self.c.execute("SELECT path FROM photos WHERE worker_id=?",(wid,)).fetchone()
                if photo:managed_files.append((photo["path"],PHOTOS))
                self.c.execute("DELETE FROM resumes WHERE worker_id=?",(wid,))
                self.c.execute("DELETE FROM workers WHERE id=?",(wid,))
            self.c.commit()
            for path,directory in managed_files:
                self._remove_managed_worker_file(path,directory)
            self.selected_id=None
            self.undo_stack=[action for action in self.undo_stack
                             if not (action.get("type")=="delete" and
                                     any(worker.get("id") in ids for worker in action.get("workers",[])))]
            self.refresh_all()
            messagebox.showinfo("Permanently deleted",f"Permanently deleted {len(ids)} worker record(s).",parent=self)
        except Exception as exc:
            self.c.rollback();messagebox.showerror("Delete failed",str(exc),parent=self)
    def active_fields(self): return field_rows(self.c,False)
    def worker_form(self,wid=None):
        # Worker entry form: fixed field list, shown in two columns.
        # PASSPORT maps to the existing database field so previously saved values remain intact.
        requested = [
            ("BADGE", "BADGE"),
            ("NAME", "NAME"),
            ("PASSPORT NUMBER", "PASSPORT"),
            ("PASSPORT EXPIRY DATE", "PASSPORT EXPIRY DATE"),
            ("NATIONALITY", "NAT"),
            ("CATEGORY", "CATEGORY"),
            ("AGENT", "AGENT"),
            ("RESUME SUBMISSION DATE", "RESUME SUBMISSION DATE"),
            ("MOL SIGNED DATE", "MOL SIGNED DATE"),
            ("IMMIGRATION STATUS", "IMMIGRATION STATUS"),
            ("E-VISA STATUS", "E-VISA STATUS"),
            ("E-VISA EXPIRE DATE", "E-VISA EXPIRE DATE"),
            ("COMPANY NAME", "COMPANY"),
            ("WORKER STATUS", "STATUS"),
            ("ARRIVED DATE", "ARRIVED DATE"),
            ("JOINING DATE", "JOINING DATE"),
            ("TICKET DATE", "TICKET DATE"),
            ("TICKET TIME", "TICKET TIME"),
            ("AIRPORT", "AIRPORT"),
            ("TERMINAL", "TERMINAL"),
        ]
        existing = {f["name"]: f for f in field_rows(self.c)}
        for label, db_name in requested:
            if db_name not in existing:
                pos = len(field_rows(self.c))
                cur = self.c.execute(
                    "INSERT INTO fields(name,kind,position,standard,visible) VALUES(?,?,?,1,1)",
                    (db_name, "date" if db_name in ("PASSPORT EXPIRY DATE", "E-VISA EXPIRE DATE", "RESUME SUBMISSION DATE", "MOL SIGNED DATE", "ARRIVED DATE", "JOINING DATE", "TICKET DATE") else "text", pos)
                )
                existing[db_name] = self.c.execute(
                    "SELECT * FROM fields WHERE id=?", (cur.lastrowid,)
                ).fetchone()
        self.c.commit()
        fields = [(label, existing[db_name]) for label, db_name in requested]

        win = tk.Toplevel(self)
        win.title("Worker Details")
        win.configure(bg="#000000")
        win.transient(self)
        win.grab_set()
        win.resizable(True, True)

        outer = tk.Frame(win, bg="#000000", padx=6, pady=5)
        outer.pack(fill="both", expand=True)
        vars = {}
        # Per-option text colours. A swatch selects the colour brush;
        # clicking a popup option applies it only to that option.
        form_text_colors=("#000000","#008000","#E00000","#C49A00",
                          "#0066CC","#7A35A8","#E87500","#FFFFFF")
        option_color_row=self.c.execute(
            "SELECT value FROM settings WHERE key='worker_details_option_text_colors'").fetchone()
        try:
            option_text_colors=json.loads(option_color_row["value"]) if option_color_row else {}
            if not isinstance(option_text_colors,dict):option_text_colors={}
        except (TypeError,ValueError,json.JSONDecodeError):
            option_text_colors={}
        active_option_color=tk.StringVar(value="#000000")
        form_text_color=tk.StringVar(value="#000000")
        def register_form_value_widget(widget):return widget
        def option_color(label,item):
            color=option_text_colors.get(str(label),{}).get(str(item),"#000000")
            return "#000000" if str(color).upper()=="#FFFFFF" else color
        def save_option_color(label,item,color):
            option_text_colors.setdefault(str(label),{})[str(item)]=color
            self.c.execute(
                "INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                ("worker_details_option_text_colors",json.dumps(option_text_colors,ensure_ascii=False)))
            self.c.commit()
        # Colour is assigned in the user's requested order:
        # select an option first, then click its colour swatch.
        selected_option_color_target={"label":None,"item":None,"widget":None}
        def apply_form_text_color(color):
            active_option_color.set(color)
            target=selected_option_color_target
            label,item,widget=target.get("label"),target.get("item"),target.get("widget")
            if label is None or item is None:
                return
            save_option_color(label,item,color)
            if widget is not None:
                try:
                    widget.configure(fg="#000000" if str(color).upper()=="#FFFFFF" else color)
                except tk.TclError:
                    pass
            # Refresh CORE immediately so the chosen option colour is reflected
            # on the selected worker's matching display card.
            try:
                current=getattr(self,"current_view",None)
                if current:self.refresh_summary_cards(current)
            except (tk.TclError,AttributeError):
                pass
            close_active_form_popup()
        # All Worker Details popups share one owner so only one can be open.
        active_form_popup={"window":None}
        def close_active_form_popup():
            popup=active_form_popup.get("window")
            active_form_popup["window"]=None
            if popup is not None:
                try:
                    if popup.winfo_exists():popup.destroy()
                except tk.TclError:pass
        field_by_label = {label: field for label, field in fields}
        ticket_fields = {field["name"]: field for _label, field in fields
                         if field["name"] in ("TICKET DATE","TICKET TIME","AIRPORT","TERMINAL")}

        # Use the reference form's horizontal label/input rows while retaining
        # the original black and charcoal LEDGER palette.
        panel_bg = "#101010"
        line_color = "#555555"
        header_bg = "#202020"

        def saved_display_value(label,field):
            value=getv(self.c,wid,field["id"]) if wid else ""
            if label=="WORKER STATUS" and wid and not value:
                legacy=next((f for f in field_rows(self.c) if f["name"]=="WORK STATUS"),None)
                if legacy:value=getv(self.c,wid,legacy["id"])
            if label=="IMMIGRATION STATUS":
                value={"PASSED":"APPROVED","FAIL":"REJECTED"}.get(str(value).strip().upper(),value)
            if label in ("PASSPORT EXPIRY DATE","E-VISA EXPIRE DATE","ARRIVED DATE","JOINING DATE","TICKET DATE") and value and value.upper() not in ("WAITING FOR TICKET","USED"):value=format_date_value(self.c,value) or value
            elif label=="TICKET TIME" and value:value=format_time_value(self.c,value) or value
            return value

        option_defaults = {
            "NATIONALITY": [], "CATEGORY": ["HELPER","MASON","CARPENTER","STEEL FIXER"],
            "AGENT": [], "COMPANY NAME": ["RISE RECRUITMENT LLC.","PARAGON EMPLOYMENT SERVICES LLC.","POWER RECRUITMENT LLC."],
            "WORKER STATUS": ["OUTSIDE","INSIDE","ACTIVE","RUNAWAY","CANCELLED"],
            "AIRPORT": ["DUBAI","ABU DHABI","SHARJAH","RAS AL KHAIMAH","FUJAIRAH"],
            "TERMINAL": ["T1","T2","T3","TA"],
            "IMMIGRATION STATUS": ["NOT REQUIRED","UNDER PROCESSING","APPROVED","REJECTED"],
        }
        deletable_option_labels={"NATIONALITY","CATEGORY","IMMIGRATION STATUS",
                                 "COMPANY NAME","WORKER STATUS","AIRPORT","TERMINAL"}
        def _option_setting_list(key):
            row=self.c.execute("SELECT value FROM settings WHERE key=?",(key,)).fetchone()
            if not row:return []
            try:
                data=json.loads(row["value"])
                return [str(v).strip() for v in data if str(v).strip()] if isinstance(data,list) else []
            except (TypeError,ValueError,json.JSONDecodeError):return []
        def _save_option_setting_list(key,values):
            clean=[];seen=set()
            for item in values:
                value=str(item or "").strip();folded=value.casefold()
                if value and folded not in seen:seen.add(folded);clean.append(value)
            self.c.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                           (key,json.dumps(clean,ensure_ascii=False)))
        def get_field_options(label):
            values=list(option_defaults.get(label,[]))
            values.extend(_option_setting_list("worker_form_options:"+label))
            if label=="AGENT":
                values.extend(r["name"] for r in self.c.execute("SELECT name FROM agents WHERE active=1 ORDER BY name").fetchall())
                agent_field=next((f for f in field_rows(self.c) if f["name"]=="AGENT"),None)
                if agent_field:
                    values.extend(getv(self.c,r["id"],agent_field["id"]) for r in self.c.execute("SELECT id FROM workers WHERE archived=0").fetchall())
            elif label=="NATIONALITY":
                nat_field=next((f for f in field_rows(self.c) if f["name"] in ("NAT","NATIONALITY")),None)
                if nat_field:
                    values.extend(getv(self.c,r["id"],nat_field["id"]) for r in self.c.execute("SELECT id FROM workers WHERE archived=0").fetchall())
            # Preserve historical values on worker records, but hide deprecated
            # choices and any option explicitly removed from this popup.
            if label=="IMMIGRATION STATUS":
                values=[v for v in values if str(v or "").strip().casefold() not in ("passed","fail","no need immigration check")]
            elif label=="WORKER STATUS":
                values=[v for v in values if str(v or "").strip().casefold()!="waiting for ticket"]
            excluded={v.casefold() for v in _option_setting_list("worker_form_options_deleted:"+label)}
            result=[];seen=set()
            for item in values:
                value=str(item or "").strip();key=value.casefold()
                if value and key not in seen and key not in excluded:
                    seen.add(key);result.append(value)
            return result
        def remember_field_option(label,raw_value):
            value=str(raw_value or "").strip()
            if not value:return
            excluded=_option_setting_list("worker_form_options_deleted:"+label)
            excluded=[v for v in excluded if v.casefold()!=value.casefold()]
            _save_option_setting_list("worker_form_options_deleted:"+label,excluded)
            values=_option_setting_list("worker_form_options:"+label)
            if not any(item.casefold()==value.casefold() for item in values):values.append(value)
            _save_option_setting_list("worker_form_options:"+label,values)
        def delete_field_option(label,raw_value):
            value=str(raw_value or "").strip()
            if not value or label not in deletable_option_labels:return
            # Remove it from user-added choices and add an exclusion so built-in
            # defaults or values sourced from existing records do not reappear.
            saved=_option_setting_list("worker_form_options:"+label)
            saved=[v for v in saved if v.casefold()!=value.casefold()]
            _save_option_setting_list("worker_form_options:"+label,saved)
            excluded=_option_setting_list("worker_form_options_deleted:"+label)
            if not any(v.casefold()==value.casefold() for v in excluded):excluded.append(value)
            _save_option_setting_list("worker_form_options_deleted:"+label,excluded)
            self.c.commit()
        # LEDGER custom dropdown: white list, black JetBrains Mono text,
        # thin grey border and compact arrow control (not the Windows dark menu).
        def make_custom_dropdown(parent,label,variable,values,readonly=False):
            shell=tk.Frame(parent,bg="#FFFFFF",highlightbackground="#AFAFAF",
                           highlightthickness=1,bd=0)
            entry=tk.Entry(shell,textvariable=variable,bg="#FFFFFF",fg="#000000",
                           insertbackground=form_text_color.get(),selectforeground=form_text_color.get(),
                           selectbackground="#DCE8F5",relief="flat",bd=0,
                           font=(APP_FONT,10),state=("readonly" if readonly else "normal"))
            entry.pack(side="left",fill="both",expand=True,ipady=5,padx=(5,0))
            register_form_value_widget(entry)
            arrow=tk.Button(shell,text="▾",bg="#FFFFFF",fg="#000000",
                            activebackground="#E8E8E8",activeforeground="#000000",
                            relief="flat",bd=0,highlightthickness=0,
                            font=(APP_FONT,10),width=2,cursor="hand2")
            arrow.pack(side="right",fill="y")
            popup={"window":None}
            def close_popup():
                win_popup=popup.get("window")
                popup["window"]=None
                if active_form_popup.get("window") is win_popup:
                    active_form_popup["window"]=None
                if win_popup is not None:
                    try:
                        if win_popup.winfo_exists():win_popup.destroy()
                    except tk.TclError:pass
            def show_popup(_event=None):
                close_active_form_popup()
                choices=list(values() if callable(values) else values)
                if not choices:return
                win.update_idletasks()
                top=tk.Toplevel(win)
                popup["window"]=top
                active_form_popup["window"]=top
                top.overrideredirect(True)
                top.configure(bg="#FFFFFF")
                x=shell.winfo_rootx()
                y=shell.winfo_rooty()+shell.winfo_height()
                width=max(shell.winfo_width(),190)
                has_delete=label in deletable_option_labels
                row_height=30
                height=min(max(len(choices),1)*row_height+4,260)
                owner_left=win.winfo_rootx()
                owner_top=win.winfo_rooty()
                owner_right=owner_left+win.winfo_width()
                owner_bottom=owner_top+win.winfo_height()
                width=min(width,max(150,owner_right-owner_left-12))
                if x+width>owner_right-6:x=owner_right-width-6
                x=max(owner_left+6,x)
                if y+height>owner_bottom-6:y=shell.winfo_rooty()-height
                y=max(owner_top+6,y)
                top.geometry(f"{width}x{height}+{x}+{y}")
                top.bind("<Destroy>",lambda _e: (
                    active_form_popup.update(window=None) if active_form_popup["window"] is top else None,
                    popup.update(window=None) if popup["window"] is top else None))
                frame=tk.Frame(top,bg="#FFFFFF",highlightbackground="#AFAFAF",
                               highlightthickness=1,bd=0)
                frame.pack(fill="both",expand=True)
                canvas=tk.Canvas(frame,bg="#FFFFFF",highlightthickness=0,bd=0)
                scrollbar=tk.Scrollbar(frame,orient="vertical",command=canvas.yview)
                rows=tk.Frame(canvas,bg="#FFFFFF")
                rows.bind("<Configure>",lambda _e:canvas.configure(
                    scrollregion=canvas.bbox("all")))
                rows_window=canvas.create_window((0,0),window=rows,anchor="nw")
                canvas.configure(yscrollcommand=scrollbar.set)
                # Stretch the options area to the full popup width so the
                # delete-bin controls form a neat column at the far right.
                canvas.bind("<Configure>",lambda event:
                    canvas.itemconfigure(rows_window,width=event.width))
                canvas.pack(side="left",fill="both",expand=True)
                if len(choices)*row_height+4>260:
                    scrollbar.pack(side="right",fill="y")
                def refresh_rows():
                    for child in rows.winfo_children():child.destroy()
                    current=str(variable.get()).casefold()
                    for choice in list(values() if callable(values) else values):
                        row=tk.Frame(rows,bg="#DCE8F5" if str(choice).casefold()==current else "#FFFFFF")
                        row.pack(fill="x")
                        pick=tk.Label(row,text=str(choice),bg=row["bg"],
                                      fg=option_color(label,choice),
                                      anchor="w",font=(APP_FONT,10),padx=5,pady=5,
                                      cursor="hand2")
                        pick.pack(side="left",fill="x",expand=True)
                        def choose(_event=None,item=choice,option_widget=pick):
                            # First select the option. Its colour is changed
                            # only after the user clicks a palette swatch.
                            variable.set(item)
                            selected_option_color_target.update(
                                {"label":label,"item":item,"widget":option_widget})
                            if label in option_defaults:
                                remember_field_option(label,variable.get())
                            try:
                                entry.configure(fg="#000000")
                            except tk.TclError:pass
                            if not readonly:entry.focus_set()
                        pick.bind("<ButtonRelease-1>",choose)
                        if has_delete:
                            # Draw a true monochrome black trash-bin icon;
                            # avoid emoji fonts that render as coloured symbols.
                            delete_btn=tk.Canvas(row,width=20,height=22,
                                bg=row["bg"],highlightthickness=0,bd=0,
                                cursor="hand2")
                            delete_btn.pack(side="right",fill="y",padx=(0,2))
                            bin_color="#000000"
                            delete_btn.create_rectangle(7,8,13,17,
                                outline=bin_color,fill="",width=1.1)
                            delete_btn.create_line(6,6,14,6,
                                fill=bin_color,width=1.1)
                            delete_btn.create_line(8,4,12,4,
                                fill=bin_color,width=1.1)
                            delete_btn.create_line(9,10,9,15,
                                fill=bin_color,width=0.8)
                            delete_btn.create_line(10,10,10,15,
                                fill=bin_color,width=0.8)
                            delete_btn.create_line(12,10,12,15,
                                fill=bin_color,width=0.8)
                            delete_btn.bind("<ButtonRelease-1>",
                                lambda _event,item=choice:remove_choice(item))
                def remove_choice(item):
                    delete_field_option(label,item)
                    if str(variable.get()).casefold()==str(item).casefold():
                        variable.set("")
                    refresh_rows()
                refresh_rows()
                top.bind("<Escape>",lambda _e:close_popup())
                top.bind("<FocusOut>",lambda _e:top.after(120,close_popup))
                top.focus_set()
            arrow.configure(command=show_popup)
            entry.bind("<Button-1>",lambda _e: show_popup() if readonly else None,add="+")
            entry.bind("<Down>",show_popup,add="+")
            shell.entry_widget=entry
            shell.bind("<Destroy>",lambda _e:close_popup(),add="+")
            return shell
        def make_date_input(parent,label,value,**layout_options):
            """Windows-style calendar displayed inside Worker Details (no native child window)."""
            use_pack=layout_options.pop("pack",False)
            shell=tk.Frame(parent,bg="#FFFFFF",highlightbackground="#BDBDBD",
                           highlightthickness=1,bd=0)
            entry=tk.Entry(shell,textvariable=value,bg="#FFFFFF",fg=form_text_color.get(),
                           insertbackground=form_text_color.get(),selectforeground=form_text_color.get(),
                           selectbackground="#DCE8F5",relief="flat",bd=0,
                           font=(APP_FONT,10))
            entry.pack(side="left",fill="x",expand=True,ipady=6,padx=(5,2))
            register_form_value_widget(entry)
            popup_ref={"window":None}

            def open_calendar():
                close_active_form_popup()
                popup_ref["window"]=None
                today=date.today()
                parsed=parse_day_first_date(value.get())
                initial=parsed or today

                # A Frame placed on the Worker Details Toplevel avoids creating
                # another native Windows window (and its taskbar/titlebar flash).
                pop=tk.Frame(win,bg="#FFFFFF",highlightbackground="#888888",
                             highlightthickness=1,bd=0,padx=8,pady=8)
                popup_ref["window"]=pop
                active_form_popup["window"]=pop

                cal=TkCalendar(pop,selectmode="day",year=initial.year,
                    month=initial.month,day=initial.day,
                    date_pattern="dd-mm-yyyy",locale="en_US",
                    showweeknumbers=False,showothermonthdays=True,
                    showothermonthdaysinweeks=True,firstweekday="monday",
                    background="#FFFFFF",foreground=form_text_color.get(),
                    bordercolor="#D0D0D0",headersbackground="#F0F0F0",
                    headersforeground=form_text_color.get(),normalbackground="#FFFFFF",
                    normalforeground=form_text_color.get(),weekendbackground="#FFFFFF",
                    weekendforeground=form_text_color.get(),othermonthbackground="#FFFFFF",
                    othermonthforeground=form_text_color.get(),selectbackground="#DCE8F5",
                    selectforeground=form_text_color.get(),font=(APP_FONT,9),
                    tooltipforeground=form_text_color.get(),tooltipbackground="#FFFFFF")
                cal.pack(fill="both",expand=True)

                outside_click_binding={"id":None}

                def close_calendar():
                    binding_id=outside_click_binding.get("id")
                    if binding_id:
                        try:win.unbind("<Button-1>",binding_id)
                        except tk.TclError:pass
                        outside_click_binding["id"]=None
                    try:
                        if pop.winfo_exists():pop.destroy()
                    except tk.TclError:pass
                    if active_form_popup.get("window") is pop:
                        active_form_popup["window"]=None
                    if popup_ref.get("window") is pop:
                        popup_ref["window"]=None

                def close_when_clicked_outside(event):
                    # Let every click inside the calendar (including its
                    # month/year controls) work normally. Any other click
                    # anywhere in Worker Details dismisses this calendar.
                    widget=event.widget
                    inside=False
                    while widget is not None:
                        if widget is pop:
                            inside=True
                            break
                        widget=getattr(widget,"master",None)
                    if not inside:
                        close_calendar()

                outside_click_binding["id"]=win.bind(
                    "<Button-1>",close_when_clicked_outside,add="+")

                def choose_date(_event=None):
                    selected=cal.selection_get()
                    if selected is None:return
                    value.set(selected.strftime("%d-%m-%Y"))
                    close_calendar()

                def choose_waiting():
                    value.set("WAITING FOR TICKET")
                    close_calendar()

                def choose_used():
                    value.set("USED")
                    close_calendar()

                cal.bind("<<CalendarSelected>>",choose_date)
                cal.bind("<Escape>",lambda _e:close_calendar(),add="+")
                if label=="TICKET DATE":
                    waiting=tk.Button(pop,text="WAITING FOR TICKET",
                        command=choose_waiting,bg="#FFFFFF",fg=form_text_color.get(),
                        activebackground="#EAEAEA",activeforeground=form_text_color.get(),
                        relief="solid",bd=1,font=(APP_FONT,9,"bold"),
                        cursor="hand2")
                    waiting.pack(fill="x",pady=(7,0))
                elif label=="E-VISA EXPIRE DATE":
                    used=tk.Button(pop,text="USED",
                        command=choose_used,bg="#FFFFFF",fg=form_text_color.get(),
                        activebackground="#EAEAEA",activeforeground=form_text_color.get(),
                        relief="solid",bd=1,font=(APP_FONT,9,"bold"),
                        cursor="hand2")
                    used.pack(fill="x",pady=(7,0))

                pop.update_idletasks()
                pop_w=pop.winfo_reqwidth()
                pop_h=pop.winfo_reqheight()
                # Position relative to Worker Details and clamp to its client area.
                win.update_idletasks()
                owner_w=max(1,win.winfo_width())
                owner_h=max(1,win.winfo_height())
                x=entry.winfo_rootx()-win.winfo_rootx()
                y=entry.winfo_rooty()-win.winfo_rooty()+entry.winfo_height()+3
                x=max(4,min(x,owner_w-pop_w-4))
                if y+pop_h>owner_h-4:
                    y=entry.winfo_rooty()-win.winfo_rooty()-pop_h-3
                y=max(4,min(y,owner_h-pop_h-4))
                pop.place(x=x,y=y,width=pop_w,height=pop_h)
                pop.lift()
                cal.focus_set()

            arrow=tk.Button(shell,text="▾",command=open_calendar,bg="#FFFFFF",
                            fg="#000000",activebackground="#DCE8F5",
                            activeforeground="#000000",relief="flat",bd=0,
                            font=(APP_FONT,10,"bold"),width=3,cursor="hand2")
            arrow.pack(side="right",fill="y")
            if use_pack:shell.pack(**layout_options)
            elif layout_options:shell.grid(**layout_options)
            return shell

        def make_field_input(parent,label,value,**layout_options):
            use_pack=layout_options.pop("pack",False)
            if label in option_defaults:
                widget=make_custom_dropdown(parent,label,value,
                                            lambda:get_field_options(label),readonly=False)
            elif label in ("PASSPORT EXPIRY DATE","E-VISA EXPIRE DATE","ARRIVED DATE","JOINING DATE","TICKET DATE"):
                widget=make_date_input(parent,label,value)
            else:
                widget=register_form_value_widget(tk.Entry(parent,textvariable=value,bg="#FFFFFF",fg=form_text_color.get(),
                                insertbackground=form_text_color.get(),selectforeground=form_text_color.get(),
                                selectbackground="#DCE8F5",relief="solid",bd=1,
                                highlightthickness=1,highlightbackground="#BDBDBD",
                                font=(APP_FONT,10)))
            (widget.pack if use_pack else widget.grid)(**layout_options)
            if label in option_defaults:
                def remember(_event=None,field_label=label,variable=value):
                    remember_field_option(field_label,variable.get())
                widget.bind("<FocusOut>",remember,add="+")
                widget.bind("<Return>",remember,add="+")
            return widget

        def add_horizontal_field(parent, label, field, row, column=0, columns=1):
            cell = tk.Frame(parent, bg=panel_bg, highlightbackground=line_color,
                            highlightthickness=1, bd=0, padx=8, pady=5)
            cell.grid(row=row, column=column, columnspan=columns,
                      sticky="nsew", padx=3, pady=3)
            cell.grid_columnconfigure(1, weight=1, minsize=180)
            tk.Label(cell, text=label, bg=panel_bg, fg="#FFFFFF",
                     font=(APP_FONT, 10, "bold"), anchor="w",
                     width=21).grid(row=0, column=0, sticky="w", padx=(2,10))
            value = tk.StringVar(value=saved_display_value(label, field))
            if label=="NATIONALITY":
                nationality_input=tk.Frame(cell,bg=panel_bg)
                nationality_input.grid(row=0,column=1,sticky="ew")
                nationality_input.grid_columnconfigure(0,weight=1)
                make_field_input(nationality_input,label,value,row=0,column=0,sticky="ew",ipady=5)
                code_label=tk.Label(nationality_input,text="205" if value.get().strip().upper() in ("INDIA","INDIAN") else "",
                                    bg=panel_bg,fg="#FFFFFF",font=(APP_FONT,10,"bold"),width=4)
                code_label.grid(row=0,column=1,sticky="e",padx=(6,2))
                value.trace_add("write",lambda *_args,var=value,w=code_label:
                    w.configure(text="205" if var.get().strip().upper() in ("INDIA","INDIAN") else ""))
            else:
                make_field_input(cell,label,value,row=0,column=1,sticky="ew",ipady=5)
            vars[field["id"]] = value
            return cell

        # Ten main fields are balanced into matching left and right columns.
        main_labels = [
            "BADGE", "NAME", "PASSPORT NUMBER", "PASSPORT EXPIRY DATE",
            "NATIONALITY", "CATEGORY", "AGENT", "IMMIGRATION STATUS",
            "E-VISA STATUS", "E-VISA EXPIRE DATE", "COMPANY NAME"
        ]
        left_labels = main_labels[0::2]
        right_labels = main_labels[1::2]
        main_panel = tk.Frame(outer, bg="#000000")
        main_panel.pack(fill="x")
        main_panel.grid_columnconfigure(0, weight=1, uniform="main_columns")
        main_panel.grid_columnconfigure(1, weight=1, uniform="main_columns")
        for col, labels in enumerate((left_labels, right_labels)):
            side = tk.Frame(main_panel, bg="#000000",
                            highlightbackground=line_color, highlightthickness=1)
            side.grid(row=0, column=col, sticky="nsew", padx=(0 if col == 0 else 5, 0))
            side.grid_columnconfigure(0, weight=1)
            for row, label in enumerate(labels):
                add_horizontal_field(side, label, field_by_label[label], row)

        # WORKER STATUS, ARRIVED DATE, and JOINING DATE share one row.
        # Keep the existing LEDGER black/charcoal palette and white entry styling.
        status_date_panel = tk.Frame(
            outer, bg=panel_bg, highlightbackground=line_color,
            highlightthickness=1, padx=3, pady=3
        )
        status_date_panel.pack(fill="x", pady=(5, 0))
        status_date_panel.grid_columnconfigure(0, weight=5, uniform="status_date")
        status_date_panel.grid_columnconfigure(1, weight=3, uniform="status_date")
        status_date_panel.grid_columnconfigure(2, weight=3, uniform="status_date")

        def add_compact_row_field(parent, label, field, column, label_width):
            cell = tk.Frame(parent, bg=panel_bg, padx=3 if label=="WORKER STATUS" else 5, pady=5)
            cell.grid(row=0, column=column, sticky="nsew")
            cell.grid_columnconfigure(1, weight=1, minsize=50 if label=="WORKER STATUS" else 65)
            tk.Label(
                cell, text=label, bg=panel_bg, fg="#FFFFFF",
                font=(APP_FONT, 9 if label=="WORKER STATUS" else 10, "bold"), anchor="w",
                width=label_width
            ).grid(row=0, column=0, sticky="w", padx=(1, 4 if label=="WORKER STATUS" else 7))
            value = tk.StringVar(value=saved_display_value(label, field))
            make_field_input(cell,label,value,row=0,column=1,sticky="ew",ipady=5)
            vars[field["id"]] = value

        add_compact_row_field(
            status_date_panel, "WORKER STATUS",
            field_by_label["WORKER STATUS"], 0, 13
        )
        add_compact_row_field(
            status_date_panel, "ARRIVED DATE",
            field_by_label["ARRIVED DATE"], 1, 13
        )
        add_compact_row_field(
            status_date_panel, "JOINING DATE",
            field_by_label["JOINING DATE"], 2, 13
        )

        def add_section_header(parent, title):
            bar = tk.Frame(parent, bg=header_bg, highlightbackground=line_color,
                           highlightthickness=1, padx=10, pady=7)
            bar.pack(fill="x", pady=(8,0))
            tk.Label(bar, text=title, bg=header_bg, fg="#FFFFFF",
                     font=(APP_FONT, 12, "bold"), anchor="w").pack(side="left")
            return bar

        ticket_header=add_section_header(outer, "TICKET DETAILS")
        palette=tk.Frame(ticket_header,bg=header_bg)
        palette.pack(side="right",anchor="e")
        for swatch in form_text_colors:
            tk.Button(palette,text="",bg=swatch,activebackground=swatch,
                      relief="solid",bd=1,highlightthickness=1,
                      highlightbackground="#777777",width=2,height=1,
                      cursor="hand2",
                      command=lambda color=swatch:apply_form_text_color(color)
                      ).pack(side="left",padx=3)
        ticket_panel = tk.Frame(outer, bg=panel_bg, highlightbackground=line_color,
                                highlightthickness=1, padx=5, pady=5)
        ticket_panel.pack(fill="x")
        for ticket_col in range(4):
            ticket_panel.grid_columnconfigure(ticket_col, weight=1, uniform="ticket_fields")
        time_mode_var = tk.StringVar(value="12H")
        for col, (field_name, label) in enumerate((
            ("TICKET DATE","DATE"),("TICKET TIME","TIME"),
            ("AIRPORT","AIRPORT"),("TERMINAL","TERMINAL NO.")
        )):
            field = ticket_fields.get(field_name)
            if field is None:
                continue
            cell = tk.Frame(ticket_panel, bg=panel_bg, padx=5, pady=3)
            cell.grid(row=0, column=col, sticky="nsew")
            tk.Label(cell, text=label, bg=panel_bg, fg="#FFFFFF",
                     font=(APP_FONT, 9, "bold"), anchor="w").pack(fill="x", pady=(0,4))
            value = tk.StringVar(value=saved_display_value(field_name, field))
            if field_name == "TICKET TIME":
                time_line = tk.Frame(cell, bg=panel_bg)
                time_line.pack(fill="x")
                time_entry=register_form_value_widget(tk.Entry(time_line, textvariable=value, bg="#FFFFFF", fg=form_text_color.get(),
                         insertbackground=form_text_color.get(), selectforeground=form_text_color.get(), relief="solid", bd=1,
                         highlightthickness=1, highlightbackground="#BDBDBD",
                         font=(APP_FONT, 10)))
                time_entry.pack(side="left", fill="x", expand=True, ipady=6)
                time_style = ttk.Style(win)
                time_style.configure("WorkerTime.TCombobox", foreground=form_text_color.get(),
                                      fieldbackground="#FFFFFF", background="#FFFFFF",
                                      arrowcolor="#000000")
                time_style.map("WorkerTime.TCombobox",
                               foreground=[("readonly", form_text_color.get())],
                               fieldbackground=[("readonly", "#FFFFFF")],
                               selectforeground=[("readonly", form_text_color.get())],
                               selectbackground=[("readonly", "#FFFFFF")])
                mode = register_form_value_widget(ttk.Combobox(time_line, textvariable=time_mode_var,
                                    values=("AM", "PM", "24H"), state="readonly",
                                    width=7, style="WorkerTime.TCombobox"))
                mode.pack(side="left", padx=(4,0), ipady=2)
                mode.set("12H")
                mode.bind("<Button-1>",lambda _e:close_active_form_popup(),add="+")
            elif field_name=="TICKET DATE":
                make_date_input(cell,"TICKET DATE",value,pack=True,fill="x")
            elif field_name=="AIRPORT":
                make_field_input(cell,"AIRPORT",value,pack=True,fill="x",ipady=6)
            else:
                make_field_input(cell,"TERMINAL",value,pack=True,fill="x",ipady=6)
            vars[field["id"]] = value

        ticket_path = tk.StringVar(value="")
        resume_path = tk.StringVar(value="")
        ticket_record = self.c.execute(
            "SELECT filename,stored_path FROM worker_tickets WHERE worker_id=?", (wid,)
        ).fetchone() if wid is not None else None
        resume_record = self.c.execute(
            "SELECT id,filename,stored_path FROM resumes WHERE worker_id=? AND archived=0 "
            "ORDER BY uploaded_at DESC,id DESC LIMIT 1", (wid,)
        ).fetchone() if wid is not None else None
        ticket_record_state = [ticket_record]
        resume_record_state = [resume_record]

        def remove_managed_copy(stored_path, managed_dir):
            if not stored_path:
                return False
            try:
                candidate = Path(stored_path).resolve()
                root = Path(managed_dir).resolve()
                if candidate == root or root not in candidate.parents:
                    return False
                if candidate.is_file():
                    candidate.unlink()
                    return True
            except (OSError, RuntimeError, ValueError):
                return False
            return False

        def choose_worker_ticket():
            selected = filedialog.askopenfilename(
                parent=win, title="Select worker ticket",
                filetypes=[("Ticket files", "*.pdf *.png *.jpg *.jpeg"),
                           ("PDF documents", "*.pdf"), ("Images", "*.png *.jpg *.jpeg")]
            )
            if not selected:
                return
            if Path(selected).suffix.lower() not in (".pdf", ".png", ".jpg", ".jpeg"):
                messagebox.showerror("Invalid file", "Upload a PDF, PNG or JPG ticket.", parent=win)
                return
            if Path(selected).stat().st_size > 20 * 1024 * 1024:
                messagebox.showerror("File too large", "Ticket files must be 20 MB or smaller.", parent=win)
                return
            ticket_path.set(selected)
            ticket_name.configure(text=Path(selected).name, fg="#FFFFFF")

        def remove_worker_ticket():
            pending = ticket_path.get().strip()
            if pending:
                if not messagebox.askyesno(
                    "Remove ticket",
                    "Clear this pending upload from the form? The original file on your computer will NOT be deleted.",
                    parent=win
                ):
                    return
                ticket_path.set("")
                current = ticket_record_state[0]
                ticket_name.configure(
                    text=current["filename"] if current else "No ticket uploaded",
                    fg="#35C759" if current else "#B8B8B8"
                )
                return
            current = ticket_record_state[0]
            if not current:
                messagebox.showinfo("Remove ticket", "No saved ticket is attached to this worker.", parent=win)
                return
            if not messagebox.askyesno(
                "Permanently remove ticket from LEDGER?",
                "This removes the saved ticket attachment from LEDGER and its managed storage. "
                "The original file in its source folder on your computer will NOT be deleted. "
                "This action cannot be undone.",
                icon="warning", parent=win
            ):
                return
            try:
                self.c.execute("DELETE FROM worker_tickets WHERE worker_id=?", (wid,))
                self.c.commit()
            except Exception as exc:
                self.c.rollback()
                messagebox.showerror("Remove failed", str(exc), parent=win)
                return
            remove_managed_copy(current["stored_path"], TICKETS)
            ticket_record_state[0] = None
            ticket_name.configure(text="No ticket uploaded", fg="#B8B8B8")
            ticket_path.set("")

        def choose_worker_resume():
            selected = filedialog.askopenfilename(
                parent=win, title="Select worker resume",
                filetypes=[("PDF documents", "*.pdf")]
            )
            if not selected:
                return
            if Path(selected).suffix.lower() != ".pdf":
                messagebox.showerror("Invalid file", "Only PDF files are accepted.", parent=win)
                return
            try:
                with open(selected, "rb") as handle:
                    if handle.read(5) != b"%PDF-":
                        raise ValueError("This file does not contain a valid PDF.")
            except Exception as exc:
                messagebox.showerror("Invalid resume", str(exc), parent=win)
                return
            resume_path.set(selected)
            resume_name.configure(text=Path(selected).name, fg="#FFFFFF")

        def remove_worker_resume():
            pending = resume_path.get().strip()
            if pending:
                if not messagebox.askyesno(
                    "Remove resume",
                    "Clear this pending upload from the form? The original PDF on your computer will NOT be deleted.",
                    parent=win
                ):
                    return
                resume_path.set("")
                current = resume_record_state[0]
                resume_name.configure(
                    text=current["filename"] if current else "No resume selected",
                    fg="#35C759" if current else "#B8B8B8"
                )
                return
            current = resume_record_state[0]
            if not current:
                messagebox.showinfo("Remove resume", "No saved resume is attached to this worker.", parent=win)
                return
            if not messagebox.askyesno(
                "Permanently remove resume from LEDGER?",
                "This removes the latest saved resume attachment from LEDGER and its managed storage. "
                "The original PDF in its source folder on your computer will NOT be deleted. "
                "Older resume records, if any, are left unchanged. This action cannot be undone.",
                icon="warning", parent=win
            ):
                return
            try:
                self.c.execute("DELETE FROM resumes WHERE id=?", (current["id"],))
                self.c.commit()
            except Exception as exc:
                self.c.rollback()
                messagebox.showerror("Remove failed", str(exc), parent=win)
                return
            remove_managed_copy(current["stored_path"], RESUMES)
            resume_record_state[0] = None
            resume_name.configure(text="No resume selected", fg="#B8B8B8")
            resume_path.set("")
            if hasattr(self, "resume_tree"):
                self.search_resumes()

        # The FILES title bar is intentionally omitted to save vertical space;
        # the upload panels remain directly below Ticket Details.
        files_panel = tk.Frame(outer, bg=panel_bg, highlightbackground=line_color,
                               highlightthickness=1, padx=5, pady=5)
        files_panel.pack(fill="x")
        files_panel.grid_columnconfigure(0, weight=1, uniform="file_columns")
        files_panel.grid_columnconfigure(1, weight=1, uniform="file_columns")

        ticket_box = tk.Frame(files_panel, bg="#1B1B1B",
                              highlightbackground="#626262", highlightthickness=1,
                              padx=7, pady=5)
        ticket_box.grid(row=0, column=0, sticky="nsew", padx=3, pady=2)
        tk.Label(ticket_box, text="UPLOAD TICKET", bg="#1B1B1B", fg="#FFFFFF",
                 font=(APP_FONT, 10, "bold")).pack(anchor="w")
        ticket_content = tk.Frame(ticket_box, bg="#1B1B1B")
        ticket_content.pack(fill="x", pady=(3,0))
        ticket_name = tk.Label(ticket_content,
                               text=ticket_record["filename"] if ticket_record else "No ticket uploaded",
                               bg="#1B1B1B", fg="#35C759" if ticket_record else "#B8B8B8",
                               font=(APP_FONT, 9), anchor="w")
        ticket_name.pack(side="left", fill="x", expand=True, padx=(0,6))
        ticket_actions = tk.Frame(ticket_content, bg="#1B1B1B")
        ticket_actions.pack(side="right")
        tk.Button(ticket_actions, text="REMOVE", command=remove_worker_ticket,
                  bg="#303030", fg="#FFFFFF", activebackground="#505050",
                  activeforeground="#FFFFFF", relief="flat", bd=0,
                  highlightthickness=1, highlightbackground="#626262",
                  font=(APP_FONT, 9, "bold"), padx=9, pady=3,
                  cursor="hand2").pack(side="left", padx=(0,4))
        tk.Button(ticket_actions, text="BROWSE", command=choose_worker_ticket,
                  bg="#303030", fg="#FFFFFF", activebackground="#505050",
                  activeforeground="#FFFFFF", relief="flat", bd=0,
                  highlightthickness=1, highlightbackground="#626262",
                  font=(APP_FONT, 9, "bold"), padx=9, pady=3,
                  cursor="hand2").pack(side="left")

        resume_box = tk.Frame(files_panel, bg="#1B1B1B",
                              highlightbackground="#626262", highlightthickness=1,
                              padx=7, pady=5)
        resume_box.grid(row=0, column=1, sticky="nsew", padx=3, pady=2)
        tk.Label(resume_box, text="UPLOAD RESUME (PDF)", bg="#1B1B1B", fg="#FFFFFF",
                 font=(APP_FONT, 10, "bold")).pack(anchor="w")
        resume_content = tk.Frame(resume_box, bg="#1B1B1B")
        resume_content.pack(fill="x", pady=(3,0))
        resume_name = tk.Label(
            resume_content,
            text=resume_record["filename"] if resume_record else "No resume selected",
            bg="#1B1B1B", fg="#35C759" if resume_record else "#B8B8B8",
            font=(APP_FONT, 9), anchor="w"
        )
        resume_name.pack(side="left", fill="x", expand=True, padx=(0,6))
        resume_actions = tk.Frame(resume_content, bg="#1B1B1B")
        resume_actions.pack(side="right")
        tk.Button(resume_actions, text="REMOVE", command=remove_worker_resume,
                  bg="#303030", fg="#FFFFFF", activebackground="#505050",
                  activeforeground="#FFFFFF", relief="flat", bd=0,
                  highlightthickness=1, highlightbackground="#626262",
                  font=(APP_FONT, 9, "bold"), padx=9, pady=3,
                  cursor="hand2").pack(side="left", padx=(0,4))
        tk.Button(resume_actions, text="BROWSE", command=choose_worker_resume,
                  bg="#303030", fg="#FFFFFF", activebackground="#505050",
                  activeforeground="#FFFFFF", relief="flat", bd=0,
                  highlightthickness=1, highlightbackground="#626262",
                  font=(APP_FONT, 9, "bold"), padx=9, pady=3,
                  cursor="hand2").pack(side="left")

        def save():

            vals = {fid: variable.get().strip() for fid, variable in vars.items()}
            before_values = {fid: getv(self.c, wid, fid) for fid in vars} if wid is not None else {}
            agent_field = next((field for label, field in fields if field["name"] == "AGENT"), None)
            if agent_field:
                vals[agent_field["id"]] = self.ensure_agent_name(vals.get(agent_field["id"], ""))
            for option_label in option_defaults:
                option_field=field_by_label.get(option_label)
                if option_field:
                    remember_field_option(option_label,vals.get(option_field["id"],""))
            if wid is None:
                cur = self.c.execute(
                    "INSERT INTO workers(created_at) VALUES(?)",
                    (datetime.now().isoformat(),)
                )
                worker = cur.lastrowid
            else:
                worker = wid
            # Accept either year length and numeric or alphabetic month names.
            # Store normalized ISO dates so sorting and milestone calculations remain reliable.
            for label,field in fields:
                if label in ("PASSPORT EXPIRY DATE","E-VISA EXPIRE DATE","ARRIVED DATE","JOINING DATE","TICKET DATE"):
                    raw_date=vals[field["id"]].strip()
                    if not raw_date:vals[field["id"]]="";continue
                    if label=="TICKET DATE" and raw_date.upper()=="WAITING FOR TICKET":
                        vals[field["id"]]="WAITING FOR TICKET";continue
                    if label=="E-VISA EXPIRE DATE" and raw_date.upper()=="USED":
                        vals[field["id"]]="USED";continue
                    parsed=parse_day_first_date(raw_date)
                    if parsed is None:
                        messagebox.showerror("Invalid date",label+" must be entered DAY-MONTH-YEAR: DD-MM-YYYY, DD-MM-YY, DD-MMM-YYYY or DD-MMM-YY (example: 25-DEC-2026). Month may use numbers or letters; day must come first and year last.",parent=win);return
                    vals[field["id"]]=parsed.isoformat()
                elif label=="TICKET TIME":
                    raw_time=vals[field["id"]].strip()
                    if time_mode_var.get() in ("AM","PM") and raw_time and not any(mark in raw_time.upper() for mark in ("AM","PM")):
                        raw_time=raw_time+" "+time_mode_var.get()
                    parsed=parse_time_value(raw_time)
                    if parsed is None:
                        messagebox.showerror("Invalid time","Choose AM or PM and enter a time such as 02:30, or choose 24H and enter 14:30.",parent=win);return
                    vals[field["id"]]=parsed
            # Track the exact date a worker changes to RUNAWAY. The saved date
            # remains fixed so the working-day count cannot continue increasing.
            status_field = next(
                (field for _label, field in fields
                 if str(field["name"]).strip().upper() in ("STATUS", "WORKER STATUS", "WORK STATUS")),
                None
            )
            if status_field:
                old_status = ""
                if wid is not None:
                    old_status = getv(self.c, worker, status_field["id"]).strip().upper()
                new_status = str(vals.get(status_field["id"], "")).strip().upper()
                if new_status == "RUNAWAY" and old_status != "RUNAWAY":
                    self.c.execute(
                        "INSERT INTO worker_status_tracking(worker_id,runaway_since) VALUES(?,?) "
                        "ON CONFLICT(worker_id) DO UPDATE SET runaway_since=excluded.runaway_since",
                        (worker, date.today().isoformat())
                    )
                elif new_status != "RUNAWAY":
                    self.c.execute("DELETE FROM worker_status_tracking WHERE worker_id=?", (worker,))
            for fid, val in vals.items():
                setv(self.c, worker, fid, val)
            # Keep resume-library search metadata synchronized with the worker record.
            by_name = {field["name"]: field for field in field_rows(self.c)}
            resume_metadata = (
                getv(self.c, worker, by_name["PASSPORT"]["id"]) if "PASSPORT" in by_name else "",
                getv(self.c, worker, by_name["NAME"]["id"]) if "NAME" in by_name else "",
                getv(self.c, worker, by_name["BADGE"]["id"]) if "BADGE" in by_name else "",
                getv(self.c, worker, by_name["NAT"]["id"]) if "NAT" in by_name else ""
            )
            self.c.execute(
                "UPDATE resumes SET passport=?,name=?,badge=?,nationality=? WHERE worker_id=?",
                (*resume_metadata, worker)
            )
            selected_ticket = ticket_path.get().strip()
            if selected_ticket:
                ticket_source = Path(selected_ticket)
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                stored_ticket = TICKETS / f"worker_{worker}_{stamp}_{secrets.token_hex(3)}{ticket_source.suffix.lower()}"
                shutil.copy2(ticket_source, stored_ticket)
                self.c.execute(
                    "INSERT INTO worker_tickets(worker_id,filename,stored_path,uploaded_at) VALUES(?,?,?,?) "
                    "ON CONFLICT(worker_id) DO UPDATE SET filename=excluded.filename, "
                    "stored_path=excluded.stored_path, uploaded_at=excluded.uploaded_at",
                    (worker, ticket_source.name, str(stored_ticket), datetime.now().isoformat(timespec="seconds"))
                )
            selected_resume = resume_path.get().strip()
            if selected_resume:
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                stored_resume = RESUMES / f"{stamp}_{secrets.token_hex(3)}.pdf"
                shutil.copy2(selected_resume, stored_resume)
                self.c.execute(
                    "INSERT INTO resumes(worker_id,filename,stored_path,passport,name,badge,nationality,uploaded_at) "
                    "VALUES(?,?,?,?,?,?,?,?)",
                    (worker, Path(selected_resume).name, str(stored_resume),
                     *resume_metadata, datetime.now().isoformat(timespec="seconds"))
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
            if selected_resume and hasattr(self, "resume_tree"):
                self.search_resumes()

        save_bar = tk.Frame(outer, bg="#000000")
        save_bar.pack(fill="x", pady=(4, 1))
        tk.Button(
            save_bar, text="SAVE WORKER", command=save,
            bg="#222222", fg="#FFFFFF", activebackground="#444444",
            activeforeground="#FFFFFF", relief="flat",
            font=(APP_FONT, 10, "bold"), width=30, padx=8, pady=4,
            cursor="hand2"
        ).pack(anchor="center")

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
        wid=self.selected_id
        if not messagebox.askyesno("Permanently delete worker",
                "Permanently delete this worker and all linked resumes, photos, tickets and saved details? This cannot be undone.",
                icon="warning",parent=self):return
        try:
            managed_files=[]
            for table,directory,column in (("resumes",RESUMES,"stored_path"),
                                           ("worker_tickets",TICKETS,"stored_path"),
                                           ("photos",PHOTOS,"path")):
                managed_files.extend((row["path"],directory) for row in self.c.execute(
                    f"SELECT {column} AS path FROM {table} WHERE worker_id=?",(wid,)).fetchall())
            self.c.execute("DELETE FROM resumes WHERE worker_id=?",(wid,))
            self.c.execute("DELETE FROM workers WHERE id=?",(wid,))
            self.c.commit()
            for path,directory in managed_files:self._remove_managed_worker_file(path,directory)
            self.selected_id=None;self.refresh_all()
        except Exception as exc:
            self.c.rollback();messagebox.showerror("Delete failed",str(exc),parent=self)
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
        p=filedialog.askopenfilename(title="Select Excel workbook to import",filetypes=[("Excel workbook","*.xlsx")])
        if not p:return
        wb=None
        try:
            from openpyxl import load_workbook
            wb=load_workbook(p,read_only=True,data_only=True)
            ws=wb.active
            header_row=next(ws.iter_rows(min_row=1,max_row=1),None)
            if not header_row: raise ValueError("The selected workbook is empty.")
            # Normalize common workbook labels to canonical database fields.
            header_aliases = {
                "AGENT NAME":"AGENT", "AGENT":"AGENT", "AGENCY":"AGENT",
                "WORKER NAME":"NAME", "EMPLOYEE NAME":"NAME",
                "BADGE NO":"BADGE", "BADGE NUMBER":"BADGE",
                "PPT NO":"PASSPORT", "PASSPORT NUMBER":"PASSPORT",
                "PPT EXP":"PASSPORT EXPIRY", "PPT EXPIRY":"PASSPORT EXPIRY",
                "NATIONALITY":"NAT", "CAT":"CATEGORY",
                "COMPANY NAME":"COMPANY", "E VISA STATUS":"E-VISA STATUS", "E VISA EXPIRE DATE":"E-VISA EXPIRE DATE", "EVISA EXPIRE DATE":"E-VISA EXPIRE DATE",
                "E-VISA":"E-VISA STATUS", "E-VISA EXPIRY DATE":"E-VISA EXPIRE DATE", "EVISA EXPIRY DATE":"E-VISA EXPIRE DATE", "JOINING":"JOINING DATE",
                "ARRIVED":"ARRIVED DATE", "ARRIVAL DATE":"ARRIVED DATE"
            }
            headers=[]
            for cell in header_row:
                raw=" ".join(str(cell.value or "").strip().upper().replace("_"," ").split())
                headers.append(header_aliases.get(raw,raw))
            fields={f["name"].strip().upper():f["id"] for f in field_rows(self.c)}
            imported_at=datetime.now().isoformat(timespec="seconds")
            count=0
            imported_worker_ids=[]
            try:
                self.c.execute("BEGIN")
                cur=self.c.execute(
                    "INSERT INTO import_batches(filename,source_path,imported_at,worker_count) VALUES(?,?,?,0)",
                    (Path(p).name,str(Path(p).resolve()),imported_at)
                )
                batch_id=cur.lastrowid
                for row in ws.iter_rows(min_row=2,values_only=True):
                    if not any(v is not None for v in row): continue
                    cur=self.c.execute(
                        "INSERT INTO workers(created_at,imported_batch_id) VALUES(?,?)",
                        (imported_at,batch_id)
                    )
                    wid=cur.lastrowid
                    imported_worker_ids.append(wid)
                    for h,v in zip(headers,row):
                        if h in fields and v is not None:
                            setv(self.c,wid,fields[h],v.isoformat() if hasattr(v,"isoformat") else v)
                    count+=1
                if count==0:
                    self.c.execute("DELETE FROM import_batches WHERE id=?",(batch_id,))
                else:
                    self.c.execute("UPDATE import_batches SET worker_count=? WHERE id=?",(count,batch_id))
                self.c.commit()
            except Exception:
                self.c.rollback()
                raise
            # Reconcile every imported AGENT value into the master directory,
            # rebuild navigation, and refresh every view backed by worker data.
            self.sync_agent_directory(imported_worker_ids)
            for agent_row in self.c.execute("SELECT name FROM agents WHERE active=1 ORDER BY name").fetchall():
                if agent_row["name"] not in self.pages:
                    self.build_ledger_page(agent_row["name"])
            self.build_navigation()
            self.refresh_all()
            agent_refresh = getattr(self, "_refresh_agent_directory_view", None)
            if callable(agent_refresh):
                try:
                    agent_refresh()
                except (tk.TclError, sqlite3.Error):
                    pass
            if count:
                messagebox.showinfo("Import complete",f"Imported {count} worker row(s) from {Path(p).name}.\nWorker ledgers, agent directory, countdown and other linked sections have been refreshed.")
            else:
                messagebox.showinfo("Import complete","No worker rows were found in the selected workbook.")
        except Exception as e:
            messagebox.showerror("Import failed",str(e))
        finally:
            if wb is not None:
                try: wb.close()
                except Exception: pass

    def open_imported_files_delete_window(self):
        """List tracked Excel imports and permanently remove only their linked data."""
        win=tk.Toplevel(self)
        win.title("DELETE IMPORTED FILES")
        win.configure(bg="#000000")
        win.transient(self)
        win.grab_set()
        win.geometry("1000x560")
        win.minsize(760,420)
        # Center this dialog on the active display.
        win.update_idletasks()
        screen_w, screen_h = win.winfo_screenwidth(), win.winfo_screenheight()
        win_w, win_h = 1000, 560
        win.geometry(f"{win_w}x{win_h}+{max(0,(screen_w-win_w)//2)}+{max(0,(screen_h-win_h)//2)}")
        outer=tk.Frame(win,bg="#000000",padx=18,pady=16)
        outer.pack(fill="both",expand=True)
        tk.Label(outer,text="IMPORTED FILES",bg="#000000",fg="#FFFFFF",font=(APP_FONT,16,"bold")).pack(anchor="w",pady=(0,6))
        tk.Label(outer,text="Select an imported Excel workbook to permanently delete the worker records created by that import.",bg="#000000",fg="#BDBDBD",font=(APP_FONT,9)).pack(anchor="w",pady=(0,12))
        table_frame=tk.Frame(outer,bg="#000000")
        table_frame.pack(fill="both",expand=True)
        columns=("filename","imported","workers","source")
        tree=ttk.Treeview(table_frame,columns=columns,show="headings",selectmode="browse")
        for key,label,width in (("filename","IMPORTED FILE",250),("imported","IMPORT DATE",165),("workers","WORKER RECORDS",125),("source","ORIGINAL LOCATION",390)):
            tree.heading(key,text=label)
            tree.column(key,width=width,minwidth=90,anchor="w")
        scroll=ttk.Scrollbar(table_frame,orient="vertical",command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        tree.pack(side="left",fill="both",expand=True)
        scroll.pack(side="right",fill="y")
        status=tk.StringVar(value="")
        tk.Label(outer,textvariable=status,bg="#000000",fg="#BDBDBD",font=(APP_FONT,8),anchor="w").pack(fill="x",pady=(8,4))

        def refresh_import_list():
            tree.delete(*tree.get_children())
            rows=self.c.execute(
                "SELECT b.id,b.filename,b.source_path,b.imported_at,COUNT(w.id) AS actual_count "
                "FROM import_batches b LEFT JOIN workers w ON w.imported_batch_id=b.id "
                "GROUP BY b.id ORDER BY b.imported_at DESC,b.id DESC"
            ).fetchall()
            for row in rows:
                tree.insert("","end",iid=str(row["id"]),values=(
                    row["filename"],row["imported_at"].replace("T"," "),row["actual_count"],row["source_path"] or "—"
                ))
            status.set(f"{len(rows)} tracked import file(s). Older imports made before tracking was introduced cannot be identified by source workbook.")
            if not rows:
                status.set("No tracked Excel imports found. New Excel imports will appear here.")

        def permanently_delete_import():
            selected=tree.selection()
            if not selected:
                messagebox.showwarning("Select imported file","Select one imported workbook first.",parent=win)
                return
            batch_id=int(selected[0])
            batch=self.c.execute("SELECT * FROM import_batches WHERE id=?",(batch_id,)).fetchone()
            if not batch:
                refresh_import_list()
                return
            worker_rows=self.c.execute("SELECT id FROM workers WHERE imported_batch_id=?",(batch_id,)).fetchall()
            worker_ids=[int(row["id"]) for row in worker_rows]
            if not worker_ids:
                if messagebox.askyesno("Remove import record",f"No worker records remain for {batch['filename']}. Remove this import-history entry?",parent=win):
                    keep_agents = messagebox.askyesno(
                        "Agent List",
                        "Do you want to KEEP the Agent List?\n\nYes = Keep Agent List\nNo = Remove unused Agent List entries",
                        parent=win
                    )
                    try:
                        self.c.execute("DELETE FROM import_batches WHERE id=?",(batch_id,))
                        if not keep_agents:
                            agent_field=self.c.execute(
                                "SELECT id FROM fields WHERE name IN ('AGENT','AGENT NAME') ORDER BY CASE name WHEN 'AGENT' THEN 0 ELSE 1 END LIMIT 1"
                            ).fetchone()
                            if agent_field:
                                self.c.execute(
                                    "DELETE FROM agents WHERE NOT EXISTS ("
                                    "SELECT 1 FROM workers w JOIN values_store v ON v.worker_id=w.id "
                                    "WHERE w.archived=0 AND v.field_id=? AND UPPER(TRIM(v.value))=UPPER(TRIM(agents.name)))",
                                    (agent_field["id"],)
                                )
                        self.c.commit()
                        refresh_import_list()
                    except Exception as exc:
                        self.c.rollback()
                        messagebox.showerror("Delete failed",str(exc),parent=win)
                return
            preview=", ".join(str(wid) for wid in worker_ids[:8])
            if len(worker_ids)>8: preview+=", … (+"+str(len(worker_ids)-8)+" more)"
            confirmed=messagebox.askyesno(
                "PERMANENT DELETE — CONFIRM",
                f"Workbook: {batch['filename']}\nWorker records to delete: {len(worker_ids)}\nRecord IDs: {preview}\n\n"
                "This permanently removes these imported worker records and their saved field values, linked resume records/PDFs, and linked worker photos. "
                "This cannot be undone with Ctrl+Z.\n\nThe original Excel workbook on your computer will NOT be deleted.\n\nContinue?",
                icon="warning",parent=win
            )
            if not confirmed:return
            keep_agents = messagebox.askyesno(
                "Agent List",
                "Do you want to KEEP the Agent List?\n\nYes = Keep Agent List\nNo = Remove unused Agent List entries",
                parent=win
            )
            resume_paths=[]
            photo_paths=[]
            placeholders=",".join("?" for _ in worker_ids)
            try:
                for row in self.c.execute(f"SELECT stored_path FROM resumes WHERE worker_id IN ({placeholders})",worker_ids).fetchall():
                    if row["stored_path"]: resume_paths.append(Path(row["stored_path"]))
                for row in self.c.execute(f"SELECT path FROM photos WHERE worker_id IN ({placeholders})",worker_ids).fetchall():
                    if row["path"]: photo_paths.append(Path(row["path"]))
                self.c.execute("BEGIN")
                add_audit(self.c,"PERMANENTLY DELETE IMPORTED WORKBOOK",f"{batch['filename']}; batch_id={batch_id}; workers={len(worker_ids)}")
                self.c.execute(f"DELETE FROM resumes WHERE worker_id IN ({placeholders})",worker_ids)
                self.c.execute("DELETE FROM workers WHERE imported_batch_id=?",(batch_id,))
                self.c.execute("DELETE FROM import_batches WHERE id=?",(batch_id,))
                if not keep_agents:
                    agent_field=self.c.execute(
                        "SELECT id FROM fields WHERE name IN ('AGENT','AGENT NAME') ORDER BY CASE name WHEN 'AGENT' THEN 0 ELSE 1 END LIMIT 1"
                    ).fetchone()
                    if agent_field:
                        # Remove only agent directory entries no remaining active worker uses.
                        # Agents still referenced by other workers are preserved.
                        self.c.execute(
                            "DELETE FROM agents WHERE NOT EXISTS ("
                            "SELECT 1 FROM workers w JOIN values_store v ON v.worker_id=w.id "
                            "WHERE w.archived=0 AND v.field_id=? AND UPPER(TRIM(v.value))=UPPER(TRIM(agents.name)))",
                            (agent_field["id"],)
                        )
                self.c.commit()
            except Exception as exc:
                self.c.rollback()
                messagebox.showerror("Delete failed",str(exc),parent=win)
                return
            removed_files=0
            for candidate,managed_dir,table,column in (
                [(p,RESUMES,"resumes","stored_path") for p in resume_paths]+
                [(p,PHOTOS,"photos","path") for p in photo_paths]
            ):
                try:
                    # Preserve a file if another worker or resume record still references it.
                    if self.c.execute(
                        f"SELECT 1 FROM {table} WHERE {column}=? LIMIT 1",
                        (str(candidate),)
                    ).fetchone():
                        continue
                    resolved=candidate.resolve()
                    root=managed_dir.resolve()
                    if resolved != root and root in resolved.parents and resolved.is_file():
                        resolved.unlink()
                        removed_files+=1
                except (OSError,RuntimeError,ValueError):
                    pass
            self.selected_id=None
            self.refresh_all()
            refresh_import_list()
            messagebox.showinfo(
                "Permanent deletion complete",
                f"Deleted {len(worker_ids)} worker record(s) from {batch['filename']}.\nRemoved {removed_files} linked local file(s).\nThe original Excel workbook was left untouched.",
                parent=win
            )

        footer=tk.Frame(outer,bg="#000000")
        footer.pack(fill="x",pady=(12,0))
        tk.Label(
            footer,text="SELECT AN IMPORTED FILE, THEN CLICK DELETE",
            bg="#000000",fg="#BDBDBD",font=(APP_FONT,9,"bold")
        ).pack(side="left",anchor="center")
        delete_button=tk.Button(
            footer,text="DELETE",command=permanently_delete_import,
            bg="#292929",fg="#FFFFFF",activebackground="#444444",
            activeforeground="#FFFFFF",relief="solid",bd=1,
            font=(APP_FONT,9,"bold"),padx=12,pady=5,
            cursor="hand2"
        )
        delete_button.pack(side="right",padx=(10,0))
        tree.bind("<Double-1>",lambda _event: permanently_delete_import())
        win.bind("<Delete>",lambda _event: permanently_delete_import())
        refresh_import_list()
        win.update_idletasks()
        screen_w,screen_h=win.winfo_screenwidth(),win.winfo_screenheight()
        win_w=min(1100,max(820,win.winfo_reqwidth()))
        win_h=min(680,max(500,win.winfo_reqheight()))
        win.geometry(f"{win_w}x{win_h}+{max(0,(screen_w-win_w)//2)}+{max(0,(screen_h-win_h)//2)}")
        win.deiconify()
        win.lift()
        win.focus_force()
        try:
            win.attributes("-topmost",True)
            win.after(500,lambda: win.attributes("-topmost",False) if win.winfo_exists() else None)
        except tk.TclError:
            pass

    def export_csv(self):
        p=filedialog.asksaveasfilename(defaultextension=".csv",filetypes=[("CSV","*.csv")])
        if not p:return
        fs=field_rows(self.c,True)
        with open(p,"w",newline="",encoding="utf-8-sig") as out:
            w=csv.writer(out); w.writerow([f["name"] for f in fs]+["SIX-MONTH DATE","DAYS LEFT","TOTAL DAYS"])
            for r in self.c.execute("SELECT id FROM workers WHERE archived=0"):
                vals=[getv(self.c,r["id"],f["id"]) for f in fs]
                vals=[format_date_value(self.c,v) if f["name"].strip().upper() in ("PASSPORT EXPIRY DATE","E-VISA EXPIRE DATE","ARRIVED DATE","JOINING DATE","TICKET DATE") and v else v for f,v in zip(fs,vals)]
                six,left,total=counters(next((v for f,v in zip(fs,vals) if f["name"]=="JOINING DATE"),""))
                w.writerow(vals+[format_date_value(self.c,six) if six else six,left,total])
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
        if not r:return
        if messagebox.askyesno("Permanently delete resume",
                "Permanently remove this resume from the software and its managed storage? This cannot be undone.",
                icon="warning",parent=self):
            try:
                self.c.execute("DELETE FROM resumes WHERE id=?",(r["id"],))
                self.c.commit()
                self._remove_managed_worker_file(r["stored_path"],RESUMES)
                self.search_resumes()
                self.refresh_all()
            except Exception as exc:
                self.c.rollback();messagebox.showerror("Delete failed",str(exc),parent=self)
    def build_countdown_page(self):
        f=ttk.Frame(self.nb); self.nb.add(f,text="SIX-MONTH COUNTDOWN"); self.pages["SIX-MONTH COUNTDOWN"]=f
        ttk.Label(f,text="Workers approaching or completing six months from their company joining date.",font=(APP_FONT,12)).pack(anchor="w",padx=12,pady=10)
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
        ttk.Label(f,text="Administrator settings",font=(APP_FONT,12)).pack(anchor="w",padx=12,pady=12)
        self.admin_status=ttk.Label(f,text="Administrator access is password protected")
        self.admin_status.pack(anchor="w",padx=12)
        self.admin_controls=ttk.Frame(f); self.admin_controls.pack(fill="both",expand=True,padx=12,pady=12)
    def admin_login(self):
        row=self.c.execute("SELECT value FROM settings WHERE key='admin_hash'").fetchone()
        if row:
            password=self.user_login_password_dialog("Enter administrator password:")
            if password is None:return
            if not verify_password(password,row["value"]):
                messagebox.showerror("Access denied","Incorrect administrator password.",parent=self)
                return
        else:
            password=self.user_login_password_dialog("Create an administrator password:")
            if password is None:return
            confirm=self.user_login_password_dialog("Confirm administrator password:")
            if confirm is None:return
            if password!=confirm:
                messagebox.showerror("Password mismatch","The passwords do not match.",parent=self)
                return
            self.c.execute("INSERT OR REPLACE INTO settings(key,value) VALUES('admin_hash',?)",
                           (password_hash(password),))
            add_audit(self.c,"ADMIN PASSWORD CREATED","Administrator access password was created")
            self.c.commit()
        self.admin=True
        self.admin_status.configure(text="Administrator access enabled")
        self.show_admin_controls()
        self.show_page("ADMIN SETTINGS")
    def show_admin_controls(self):
        for w in self.admin_controls.winfo_children():w.destroy()
        self.build_password_management(self.admin_controls)
        top=ttk.Frame(self.admin_controls);top.pack(fill="x",pady=6)
        ttk.Button(top,text="ADD COLUMN / FIELD",command=self.add_field).pack(side="left",padx=3)
        ttk.Button(top,text="RENAME SELECTED",command=lambda:self.change_field("rename")).pack(side="left",padx=3)
        ttk.Button(top,text="HIDE / SHOW",command=self.toggle_field).pack(side="left",padx=3)
        ttk.Button(top,text="MOVE UP",command=lambda:self.move_field(-1)).pack(side="left",padx=3)
        ttk.Button(top,text="MOVE DOWN",command=lambda:self.move_field(1)).pack(side="left",padx=3)
        ttk.Button(top,text="ARCHIVE FIELD",command=self.archive_field).pack(side="left",padx=3)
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
    def open_agent_list(self):
        """Full-page agent spreadsheet with alignment tools and range copy."""
        from tksheet import Sheet
        existing = getattr(self, "agent_list_window", None)
        if existing is not None and existing.winfo_exists():
            existing.deiconify()
            try:
                existing.transient(self)
                existing.attributes("-topmost", True)
                existing.lift()
                existing.focus_force()
                existing.after(350, lambda: existing.attributes("-topmost", False)
                                if existing.winfo_exists() else None)
            except tk.TclError:
                pass
            return

        # Persist Agent List formatting independently of the transient window.
        self.c.execute("CREATE TABLE IF NOT EXISTS agent_directory_settings (setting_key TEXT PRIMARY KEY, setting_value TEXT NOT NULL)")
        self.c.commit()
        setting_row = self.c.execute(
            "SELECT setting_value FROM agent_directory_settings WHERE setting_key='agent_list_formatting'"
        ).fetchone()
        try:
            saved_formatting = json.loads(setting_row["setting_value"]) if setting_row else {}
        except (TypeError, ValueError, KeyError):
            saved_formatting = {}
        saved_formatting.setdefault("cells", {})
        def save_agent_directory_settings():
            self.c.execute(
                "INSERT OR REPLACE INTO agent_directory_settings(setting_key,setting_value) VALUES('agent_list_formatting',?)",
                (json.dumps(saved_formatting),)
            )
            self.c.commit()

        win = tk.Toplevel(self)
        self.agent_list_window = win
        win.title("AGENT LIST — V-CORE")
        win.configure(bg="#000000")
        win.transient(self)
        win.geometry("1500x850")
        try: win.state("zoomed")
        except tk.TclError: pass

        outer = tk.Frame(win, bg="#000000")
        outer.pack(fill="both", expand=True, padx=12, pady=10)
        titlebar = tk.Frame(outer, bg="#000000")
        titlebar.pack(fill="x", pady=(0, 8))
        heading = tk.Frame(titlebar, bg="#000000")
        heading.pack(side="left", fill="y")
        tk.Label(heading, text="AGENT DIRECTORY", bg="#000000", fg="#FFFFFF",
                 font=(APP_FONT, 18, "bold")).pack(side="left")

        # Compact alignment toolbar sits in the top-right header area, matching
        # the requested clean Agent Directory layout.
        toolbar = tk.Frame(titlebar, bg="#000000", highlightthickness=1,
                           highlightbackground="#555555")
        toolbar.pack(side="right", padx=(12, 0), pady=2)
        refresh_agent_button=tk.Button(
            toolbar,text="↻",command=self.refresh_everything,
            bg="#292929",fg="#FFFFFF",activebackground="#505050",
            activeforeground="#FFFFFF",relief="raised",bd=2,
            highlightbackground="#858585",highlightthickness=1,
            font=("Segoe UI Symbol",15,"bold"),width=3,pady=2,cursor="hand2"
        )
        refresh_agent_button.pack(side="left",padx=5,pady=4)
        table_box = tk.LabelFrame(outer, text=" AGENT DETAILS ", bg="#000000", fg="#FFFFFF",
                                  font=(APP_FONT, 10, "bold"), bd=1, relief="solid",
                                  labelanchor="nw")
        table_box.pack(fill="both", expand=True, pady=(0, 8))

        headers = ["SL", "AGENT NAME", "AGENCY NAME", "NATIONALITY", "CONTACT NUMBER", "VISA COUNT"]
        sheet = Sheet(table_box, headers=headers, show_row_index=False,
                      theme="dark", font=(APP_FONT, 10, "normal"),
                      header_font=(APP_FONT, 11, "bold"),
                      default_column_width=180, show_vertical_grid=True,
                      show_horizontal_grid=True, table_bg="#000000",
                      table_fg="#FFFFFF", table_grid_fg="#777777",
                      header_bg="#303030", header_fg="#FFFFFF",
                      header_grid_fg="#B0B0B0", header_align="center",
                      table_align="left", default_row_height=42,
                      default_header_height=60)
        sheet.pack(fill="both", expand=True, padx=2, pady=2)
        self._register_selection_sheet(sheet)

        # Apply the raised metallic-charcoal treatment to Agent Directory
        # headings only. It is redrawn for every visible heading, including
        # columns added in the future.
        def draw_agent_header_bevel(event=None):
            try:
                canvas = sheet.CH
                canvas.delete("agent_header_bevel")
                height = max(1, canvas.winfo_height())
                positions = list(sheet.MT.col_positions)
                if len(positions) < 2:
                    return
                for left, right in zip(positions[:-1], positions[1:]):
                    if right <= left:
                        continue
                    canvas.create_line(left+1, 1, right-1, 1,
                                       fill="#E0E0E0", width=2,
                                       tags="agent_header_bevel")
                    canvas.create_line(left+1, 2, left+1, height-2,
                                       fill="#A8A8A8", width=2,
                                       tags="agent_header_bevel")
                    canvas.create_line(left+2, height-2, right-1, height-2,
                                       fill="#101010", width=3,
                                       tags="agent_header_bevel")
                    canvas.create_line(right-2, 2, right-2, height-2,
                                       fill="#151515", width=2,
                                       tags="agent_header_bevel")
                canvas.tag_lower("agent_header_bevel")
            except (tk.TclError, AttributeError, IndexError, TypeError):
                pass

        # Keep heading labels vertically centred and redraw the bevel after
        # tksheet refreshes or resizes its header canvas.
        def center_agent_header_text(event=None):
            try:
                header_canvas = sheet.CH
                header_height = header_canvas.winfo_height()
                for item_id in header_canvas.find_all():
                    if header_canvas.type(item_id) != "text":
                        continue
                    bounds = header_canvas.bbox(item_id)
                    if not bounds:
                        continue
                    text_height = bounds[3] - bounds[1]
                    target_top = (header_height - text_height) / 2
                    delta = target_top - bounds[1]
                    if abs(delta) > 0.5:
                        header_canvas.move(item_id, 0, delta)
                draw_agent_header_bevel()
            except (tk.TclError, AttributeError):
                pass

        # tksheet redraws its header canvas during ordinary table interaction.
        # Configure/Expose alone do not cover those redraws, so recenter after
        # every header redraw has finished (rather than moving text before the
        # redraw replaces it).
        header_canvas = sheet.CH
        for redraw_name in ("redraw_grid_and_text", "redraw"):
            original_header_redraw = getattr(header_canvas, redraw_name, None)
            if callable(original_header_redraw):
                def make_centered_redraw(original):
                    def centered_redraw(*args, **kwargs):
                        result = original(*args, **kwargs)
                        try:
                            header_canvas.after_idle(center_agent_header_text)
                        except tk.TclError:
                            pass
                        return result
                    return centered_redraw
                setattr(header_canvas, redraw_name, make_centered_redraw(original_header_redraw))

        sheet.CH.bind("<Configure>", lambda event: sheet.CH.after_idle(center_agent_header_text), add="+")
        sheet.CH.bind("<Expose>", lambda event: sheet.CH.after_idle(center_agent_header_text), add="+")
        # A body click can trigger a sheet refresh/header redraw too. Schedule
        # the final centering after tksheet's own event handlers have completed.
        for event_name in ("<ButtonRelease-1>", "<ButtonRelease-3>", "<KeyRelease>"):
            sheet.MT.bind(event_name, lambda event: sheet.CH.after_idle(center_agent_header_text), add="+")
        sheet.after_idle(center_agent_header_text)

        sheet.enable_bindings("single_select", "drag_select", "row_select",
                              "column_select", "ctrl_select", "copy",
                              "arrowkeys", "select_all")
        sheet.disable_bindings("edit_cell", "edit_header", "edit_index",
                               "rc_insert_row", "rc_delete_row",
                               "rc_insert_column", "rc_delete_column")
        def resize_agent_table(event=None):
            try:
                available_w = max(600, sheet.winfo_width() - 18)
                proportions = (0.06, 0.17, 0.19, 0.14, 0.29, 0.15)
                widths = [int(available_w * p) for p in proportions]
                widths[-1] += available_w - sum(widths)
                sheet.set_column_widths(widths)
                # Expand rows to use the available vertical space.
                available_h = max(0, sheet.winfo_height() - 58)
                row_h = max(42, min(110, int(available_h / max(1, len(data)))))
                sheet.set_all_row_heights(row_h)
            except (tk.TclError, ValueError, AttributeError):
                pass
        sheet.bind("<Configure>", resize_agent_table, add="+")

        rows = self.c.execute(
            "SELECT name,agency_name,nationality,contact_numbers FROM agents WHERE active=1 ORDER BY name"
        ).fetchall()
        data = []
        for row in rows:
            try:
                raw_contacts = json.loads(row["contact_numbers"] or "[]")
                contacts = ", ".join(str(item) for item in raw_contacts) if isinstance(raw_contacts, list) else str(raw_contacts)
            except (TypeError, ValueError):
                contacts = str(row["contact_numbers"] or "")
            count = self.c.execute(
                "SELECT COUNT(DISTINCT w.id) AS n FROM workers w "
                "JOIN values_store v ON v.worker_id=w.id "
                "JOIN fields f ON f.id=v.field_id "
                "WHERE f.name='AGENT' AND TRIM(v.value)=? COLLATE NOCASE",
                (row["name"],)
            ).fetchone()["n"]
            data.append([str(len(data) + 1), row["name"], row["agency_name"] or "",
                         row["nationality"] or "", contacts, str(count)])
        data.sort(key=lambda item: (-int(item[5] or 0), item[1].casefold()))
        for serial, item in enumerate(data, 1):
            item[0] = str(serial)
        sheet.set_sheet_data(data, reset_row_positions=True, redraw=True)
        if data:
            sheet.align_cells(cells=[(r, c) for r in range(len(data)) for c in (0, 5)], align="center", redraw=False)
        sheet.refresh()

        # The toolbar works on selected cells, complete rows, complete columns,
        # or the current cell. It only formats this read-only directory display.
        def selected_targets():
            cells = set()
            try: cells.update(tuple(x) for x in sheet.get_selected_cells())
            except Exception: pass
            try:
                for r in sheet.get_selected_rows():
                    cells.update((r, c) for c in range(len(headers)))
            except Exception: pass
            try:
                for c in sheet.get_selected_columns():
                    cells.update((r, c) for r in range(len(data)))
            except Exception: pass
            if not cells:
                current = sheet.get_currently_selected()
                if current:
                    cells.add((current.row, current.column))
            return {(r, c) for r, c in cells
                    if 0 <= r < len(data) and 0 <= c < len(headers)}

        vertical_styles = {}
        def restore_agent_cell_formatting():
            # Middle is the default; restore saved choices by agent name so
            # sorting or refreshing the directory cannot move formatting.
            vertical_styles.clear()
            for r, agent_row in enumerate(rows):
                for col in range(len(headers)):
                    cell_format = saved_formatting["cells"].get(
                        agent_row["name"] + "|" + str(col), {}
                    )
                    vertical_styles[(r, col)] = cell_format.get("vertical", "middle")
                    horizontal = cell_format.get("align")
                    if horizontal:
                        try:
                            sheet.align_cells(cells=[(r, col)], align=horizontal, redraw=False)
                        except Exception:
                            pass
            if data:
                sheet.align_cells(
                    cells=[(r, c) for r in range(len(data)) for c in (0, 5)],
                    align="center", redraw=False
                )
        restore_agent_cell_formatting()
        mt = getattr(sheet, "MT", None)
        if mt is not None:
            original_redraw = mt.main_table_redraw_grid_and_text
            def redraw_agent_table(*args, **kwargs):
                result = original_redraw(*args, **kwargs)
                try:
                    cell_items = {}
                    for iid in list(getattr(mt, "disp_text", {}).keys()):
                        for tag in mt.gettags(iid):
                            if "_" in tag:
                                left, right = tag.split("_", 1)
                                if left.isdigit() and right.isdigit():
                                    key = (int(left), int(right))
                                    if key in vertical_styles:
                                        cell_items.setdefault(key, []).append(iid)
                                    break
                    for (r, c), mode in vertical_styles.items():
                        if r + 1 >= len(mt.row_positions): continue
                        items = cell_items.get((r, c), [])
                        boxes = [mt.bbox(iid) for iid in items]
                        boxes = [b for b in boxes if b]
                        if not boxes: continue
                        top, bottom = float(mt.row_positions[r]), float(mt.row_positions[r + 1])
                        text_top = min(b[1] for b in boxes)
                        text_bottom = max(b[3] for b in boxes)
                        text_height = text_bottom - text_top
                        cell_height = bottom - top
                        target = top + 3 if mode == "top" else (bottom - 3 - text_height if mode == "bottom" else top + (cell_height - text_height) / 2)
                        delta = target - text_top
                        if abs(delta) > 0.5:
                            for iid in items:
                                coords = mt.coords(iid)
                                if len(coords) >= 2: mt.coords(iid, coords[0], coords[1] + delta)
                except Exception:
                    pass
                return result
            mt.main_table_redraw_grid_and_text = redraw_agent_table

        def apply_horizontal(anchor):
            targets = selected_targets()
            if not targets:
                messagebox.showinfo("Alignment", "Select cells, rows or columns first.", parent=win)
                return
            by_row = {}
            for r, c in targets: by_row.setdefault(r, []).append(c)
            for r, cols in by_row.items():
                sheet.align_cells(cells=[(r, c) for c in cols], align=anchor, redraw=False)
                for c in cols:
                    saved_formatting.setdefault('cells', {}).setdefault(rows[r]['name'] + '|' + str(c), {})['align'] = anchor
            save_agent_directory_settings()
            sheet.refresh()

        def apply_vertical(mode):
            targets = selected_targets()
            if not targets:
                messagebox.showinfo("Vertical alignment", "Select cells, rows or columns first.", parent=win)
                return
            # Apply to one cell or every cell in a selected group and save
            # each choice against the agent identity and column.
            for r, c in sorted(targets):
                vertical_styles[(r, c)] = mode
                saved_formatting["cells"].setdefault(
                    rows[r]["name"] + "|" + str(c), {}
                )["vertical"] = mode
            save_agent_directory_settings()
            sheet.refresh()

        left_group = tk.Frame(toolbar, bg="#000000")
        left_group.pack(side="left", padx=6, pady=5)
        tk.Label(left_group, text="HORIZONTAL:", bg="#000000", fg="#BDBDBD",
                 font=(APP_FONT, 8, "bold")).pack(side="left", padx=(0, 6))
        for label, anchor in (("LEFT", "w"), ("CENTER", "center"), ("RIGHT", "e")):
            tk.Button(left_group, text=label, command=lambda a=anchor: apply_horizontal(a),
                      bg="#292929", fg="#FFFFFF", activebackground="#444444",
                      activeforeground="#FFFFFF", relief="solid", bd=1,
                      font=(APP_FONT, 9, "bold"), padx=12, pady=5).pack(side="left", padx=3)
        vertical_group = tk.Frame(toolbar, bg="#000000")
        vertical_group.pack(side="left", padx=10, pady=5)
        tk.Label(vertical_group, text="VERTICAL:", bg="#000000", fg="#BDBDBD",
                 font=(APP_FONT, 8, "bold")).pack(side="left", padx=(0, 6))
        for label, mode in (("TOP ALIGN", "top"), ("MIDDLE ALIGN", "middle"), ("BOTTOM ALIGN", "bottom")):
            tk.Button(vertical_group, text=label, command=lambda m=mode: apply_vertical(m),
                      bg="#292929", fg="#FFFFFF", activebackground="#444444",
                      activeforeground="#FFFFFF", relief="solid", bd=1,
                      font=(APP_FONT, 9, "bold"), padx=10, pady=5).pack(side="left", padx=3)
        tk.Label(toolbar, text="DRAG TO SELECT • CTRL+C COPY",
                 bg="#000000", fg="#AFAFAF", font=(APP_FONT, 7)).pack(side="left", padx=8)

        def delete_selected_agent():
            selected_rows = set()
            try:
                selected_rows.update(int(r) for r in sheet.get_selected_rows())
            except Exception:
                pass
            try:
                selected_rows.update(int(r) for r, _c in sheet.get_selected_cells())
            except Exception:
                pass
            current = sheet.get_currently_selected()
            if not selected_rows and current is not None:
                selected_rows.add(int(current.row))
            selected_rows = sorted(r for r in selected_rows if 0 <= r < len(rows))
            if not selected_rows:
                messagebox.showwarning("Select agent", "Select one or more agent rows before deleting.", parent=win)
                return
            names = list(dict.fromkeys(rows[r]["name"] for r in selected_rows))
            linked_total = 0
            for name in names:
                linked_total += self.c.execute(
                    "SELECT COUNT(DISTINCT w.id) AS n FROM workers w "
                    "JOIN values_store v ON v.worker_id=w.id "
                    "JOIN fields f ON f.id=v.field_id "
                    "WHERE f.name='AGENT' AND TRIM(v.value)=? COLLATE NOCASE",
                    (name,)
                ).fetchone()["n"]
            preview = "\\n".join("• " + name for name in names[:12])
            if len(names) > 12:
                preview += "\\n… and " + str(len(names)-12) + " more"
            prompt = ("Permanently delete " + str(len(names)) + " selected agent profile(s)?\\n\\n" +
                      preview + "\\n\\n" + str(linked_total) +
                      " worker record(s) are linked to these agents.\\n\\n" +
                      "Only agent profiles will be deleted. Worker records, photos, resumes, and saved worker details will remain. " +
                      "Existing AGENT field values will remain unchanged. This action cannot be undone.")
            if not messagebox.askyesno("Confirm permanent agent deletion", prompt, parent=win):
                return
            try:
                for name in names:
                    self.c.execute("DELETE FROM agents WHERE name=?", (name,))
                    self.c.execute("INSERT OR REPLACE INTO deleted_agents(name,deleted_at) VALUES(?,?)",
                                   (name, datetime.now().isoformat(timespec="seconds")))
                    add_audit(self.c, "DELETE AGENT PROFILE", name + "; linked worker records preserved")
                    agent_page = self.pages.pop(name, None)
                    if agent_page is not None:
                        try:
                            self.nb.forget(agent_page)
                            agent_page.destroy()
                        except (tk.TclError, AttributeError):
                            pass
                    for key in list(self.pages):
                        if key.startswith(name + "_"):
                            self.pages.pop(key, None)
                self.c.commit()
                if getattr(self, "current_view", None) in names:
                    self.show_page("DASHBOARD")
                self.build_navigation()
                self.refresh_all()
                load_agent_rows()
                messagebox.showinfo("Agents deleted",
                                    str(len(names)) + " agent profile(s) permanently deleted. " +
                                    str(linked_total) + " linked worker record(s) remain saved.",
                                    parent=win)
            except Exception as exc:
                self.c.rollback()
                messagebox.showerror("Delete failed", str(exc), parent=win)

        def edit_selected_agent():
            selected_rows = set()
            try:
                selected_rows.update(int(r) for r in sheet.get_selected_rows())
            except Exception:
                pass
            try:
                selected_rows.update(int(r) for r, _c in sheet.get_selected_cells())
            except Exception:
                pass
            current = sheet.get_currently_selected()
            if not selected_rows and current is not None:
                selected_rows.add(int(current.row))
            selected_rows = sorted(r for r in selected_rows if 0 <= r < len(rows))
            if len(selected_rows) != 1:
                messagebox.showwarning("Select one agent", "Select exactly one agent row to edit.", parent=win)
                return

            agent = rows[selected_rows[0]]
            old_name = agent["name"]
            edit_win = tk.Toplevel(win)
            edit_win.title("EDIT AGENT")
            edit_win.configure(bg="#000000")
            edit_win.transient(win)
            edit_win.grab_set()
            edit_win.resizable(False, False)
            body = tk.Frame(edit_win, bg="#000000")
            body.pack(fill="both", expand=True, padx=24, pady=22)
            tk.Label(body, text="EDIT AGENT DETAILS", bg="#000000", fg="#FFFFFF",
                     font=(APP_FONT, 17, "bold")).pack(anchor="w", pady=(0, 18))

            def make_field(label, value):
                tk.Label(body, text=label, bg="#000000", fg="#FFFFFF",
                         font=(APP_FONT, 10)).pack(anchor="w", pady=(8, 4))
                entry = tk.Entry(body, bg="#FFFFFF", fg="#000000",
                                 insertbackground="#000000", font=(APP_FONT, 11),
                                 relief="solid", bd=1)
                entry.pack(fill="x", ipady=7)
                entry.insert(0, value or "")
                return entry

            name_entry = make_field("AGENT NAME", old_name)
            agency_entry = make_field("AGENCY NAME", agent["agency_name"])
            nationality_entry = make_field("NATIONALITY", agent["nationality"])
            tk.Label(body, text="CONTACT NUMBERS", bg="#000000", fg="#FFFFFF",
                     font=(APP_FONT, 10)).pack(anchor="w", pady=(14, 5))
            contacts_frame = tk.Frame(body, bg="#000000")
            contacts_frame.pack(fill="x")
            contact_entries = []

            try:
                old_contacts = json.loads(agent["contact_numbers"] or "[]")
                if not isinstance(old_contacts, list):
                    old_contacts = [str(old_contacts)] if old_contacts else []
            except (TypeError, ValueError):
                old_contacts = [str(agent["contact_numbers"] or "")]

            def add_contact(value=""):
                contact_row = tk.Frame(contacts_frame, bg="#000000")
                contact_row.pack(fill="x", pady=3)
                entry = tk.Entry(contact_row, bg="#FFFFFF", fg="#000000",
                                 insertbackground="#000000", font=(APP_FONT, 11),
                                 relief="solid", bd=1)
                entry.pack(side="left", fill="x", expand=True, ipady=6)
                entry.insert(0, str(value or ""))
                contact_entries.append((entry, contact_row))
                if len(contact_entries) > 1:
                    tk.Button(
                        contact_row, text="−",
                        command=lambda e=entry, rw=contact_row: (
                            contact_entries.remove((e, rw)), rw.destroy()
                        ),
                        bg="#242424", fg="#FFFFFF", font=(APP_FONT, 11, "bold"),
                        width=3, relief="flat"
                    ).pack(side="left", padx=(6, 0))

            for contact in old_contacts:
                add_contact(contact)
            if not contact_entries:
                add_contact()

            tk.Button(
                body, text="+  ADD ANOTHER CONTACT", command=add_contact,
                bg="#242424", fg="#FFFFFF", activebackground="#3A3A3A",
                activeforeground="#FFFFFF", relief="flat",
                font=(APP_FONT, 9), padx=12, pady=8
            ).pack(anchor="w", pady=(8, 18))

            def save_agent_changes():
                new_name = name_entry.get().strip().upper()
                agency_name = agency_entry.get().strip()
                nationality = nationality_entry.get().strip()
                contacts = [
                    entry.get().strip() for entry, _row in contact_entries
                    if entry.winfo_exists() and entry.get().strip()
                ]
                if not new_name:
                    messagebox.showwarning("Name required", "Enter the agent name.", parent=edit_win)
                    name_entry.focus_set()
                    return
                duplicate = self.c.execute(
                    "SELECT 1 FROM agents WHERE name=? COLLATE NOCASE AND name<>? COLLATE NOCASE",
                    (new_name, old_name)
                ).fetchone()
                if duplicate:
                    messagebox.showerror("Already exists", "Another agent already uses this name.", parent=edit_win)
                    return
                try:
                    self.c.execute("BEGIN")
                    self.c.execute(
                        "UPDATE agents SET name=?,agency_name=?,nationality=?,contact_numbers=?,active=1 WHERE name=?",
                        (new_name, agency_name, nationality, json.dumps(contacts), old_name)
                    )
                    if new_name.casefold() != old_name.casefold():
                        agent_field = self.c.execute(
                            "SELECT id FROM fields WHERE name='AGENT' COLLATE NOCASE LIMIT 1"
                        ).fetchone()
                        if agent_field:
                            self.c.execute(
                                "UPDATE values_store SET value=? WHERE field_id=? AND TRIM(value)=? COLLATE NOCASE",
                                (new_name, agent_field["id"], old_name)
                            )
                    add_audit(
                        self.c, "EDIT AGENT PROFILE",
                        old_name + " → " + new_name + "; agency/nationality/contact details updated"
                    )
                    self.c.commit()
                except Exception as exc:
                    self.c.rollback()
                    messagebox.showerror("Update failed", str(exc), parent=edit_win)
                    return

                if new_name != old_name:
                    old_page = self.pages.pop(old_name, None)
                    if old_page is not None:
                        try:
                            self.nb.forget(old_page)
                            old_page.destroy()
                        except (tk.TclError, AttributeError):
                            pass
                    for key in list(self.pages):
                        if key.startswith(old_name + "_"):
                            self.pages.pop(key, None)
                    self.build_ledger_page(new_name)
                    if getattr(self, "current_view", None) == old_name:
                        self.current_view = new_name
                self.build_navigation()
                self.refresh_all()
                load_agent_rows()
                if new_name != old_name and getattr(self, "current_view", None) == new_name:
                    self.show_page(new_name)
                edit_win.destroy()
                messagebox.showinfo("Agent updated", new_name + " was updated successfully.", parent=win)

            tk.Button(
                body, text="UPDATE AGENT", command=save_agent_changes,
                bg="#303030", fg="#FFFFFF", activebackground="#484848",
                activeforeground="#FFFFFF", relief="flat",
                font=(APP_FONT, 10), padx=18, pady=10
            ).pack(anchor="e", pady=10)
            edit_win.update_idletasks()
            width = max(520, edit_win.winfo_reqwidth())
            height = max(620, edit_win.winfo_reqheight())
            screen_w, screen_h = edit_win.winfo_screenwidth(), edit_win.winfo_screenheight()
            edit_win.geometry(f"{width}x{height}+{max(0,(screen_w-width)//2)}+{max(0,(screen_h-height)//2)}")
            edit_win.lift()
            edit_win.focus_force()
            name_entry.focus_set()

        def load_agent_rows():
            nonlocal rows
            rows = self.c.execute(
                "SELECT name,agency_name,nationality,contact_numbers FROM agents WHERE active=1 ORDER BY name"
            ).fetchall()
            data = []
            for row in rows:
                try:
                    raw_contacts = json.loads(row["contact_numbers"] or "[]")
                    contacts = ", ".join(str(item) for item in raw_contacts) if isinstance(raw_contacts, list) else str(raw_contacts)
                except (TypeError, ValueError):
                    contacts = str(row["contact_numbers"] or "")
                count = self.c.execute(
                    "SELECT COUNT(DISTINCT w.id) AS n FROM workers w "
                    "JOIN values_store v ON v.worker_id=w.id "
                    "JOIN fields f ON f.id=v.field_id "
                    "WHERE f.name='AGENT' AND TRIM(v.value)=? COLLATE NOCASE",
                    (row["name"],)
                ).fetchone()["n"]
                data.append([str(len(data) + 1), row["name"], row["agency_name"] or "",
                             row["nationality"] or "", contacts, str(count)])
            data.sort(key=lambda item: (-int(item[5] or 0), item[1].casefold()))
            rows = [next(row for row in rows if row["name"] == item[1]) for item in data]
            for serial, item in enumerate(data, 1):
                item[0] = str(serial)
            sheet.set_sheet_data(data, reset_row_positions=True, redraw=True)
            restore_agent_cell_formatting()
            sheet.refresh()
            resize_agent_table()

        self._refresh_agent_directory_view = load_agent_rows
        load_agent_rows()
        button_style = dict(
            bg="#292929", fg="#FFFFFF", activebackground="#444444",
            activeforeground="#FFFFFF", relief="solid", bd=1,
            font=(APP_FONT, 9, "bold"), width=12, padx=8, pady=5
        )
        def open_agent_actions_menu():
            # Use the application's shared popup renderer so this menu has
            # the same charcoal styling, typography, spacing and hover state
            # as every other dropdown in the software.
            items = [
                ("+ ADD", self.add_agent),
                ("EDIT SELECTED", edit_selected_agent),
                None,
                ("DELETE", delete_selected_agent),
            ]
            self.show_popup_menu(
                items,
                edit_button.winfo_rootx(),
                edit_button.winfo_rooty() + edit_button.winfo_height() + 3
            )

        edit_button = tk.Button(
            toolbar, text="EDIT  ▼", command=open_agent_actions_menu,
            bg="#292929", fg="#FFFFFF", activebackground="#444444",
            activeforeground="#FFFFFF", relief="solid", bd=1,
            font=(APP_FONT, 9, "bold"), padx=14, pady=5
        )
        edit_button.pack(side="right", padx=(8, 8), pady=5)

        win.protocol("WM_DELETE_WINDOW", win.destroy)
        def bring_agent_list_forward():
            if not win.winfo_exists():
                return
            try:
                win.attributes("-topmost", True)
                win.lift()
                win.focus_force()
                win.after(350, lambda: win.attributes("-topmost", False)
                          if win.winfo_exists() else None)
            except tk.TclError:
                pass
        win.after(100, bring_agent_list_forward)

    def add_agent(self):
        win=tk.Toplevel(self); win.title("ADD AGENT"); win.configure(bg="#000000"); win.transient(self)
        win.resizable(False,False)
        body=tk.Frame(win,bg="#000000"); body.pack(fill="both",expand=True,padx=24,pady=22)
        tk.Label(body,text="ADD NEW AGENT",bg="#000000",fg="#FFFFFF",font=(APP_FONT,17,"bold")).pack(anchor="w",pady=(0,18))
        def field(label):
            tk.Label(body,text=label,bg="#000000",fg="#FFFFFF",font=(APP_FONT,10)).pack(anchor="w",pady=(8,4))
            entry=tk.Entry(body,bg="#FFFFFF",fg="#000000",insertbackground="#000000",font=(APP_FONT,11),relief="solid",bd=1)
            entry.pack(fill="x",ipady=7)
            return entry
        name_entry=field("NAME")
        agency_entry=field("AGENCY NAME")
        nationality_entry=field("NATIONALITY")
        tk.Label(body,text="CONTACT NUMBERS",bg="#000000",fg="#FFFFFF",font=(APP_FONT,10)).pack(anchor="w",pady=(14,5))
        contacts_frame=tk.Frame(body,bg="#000000"); contacts_frame.pack(fill="x")
        contact_entries=[]
        def add_contact():
            row=tk.Frame(contacts_frame,bg="#000000"); row.pack(fill="x",pady=3)
            entry=tk.Entry(row,bg="#FFFFFF",fg="#000000",insertbackground="#000000",font=(APP_FONT,11),relief="solid",bd=1)
            entry.pack(side="left",fill="x",expand=True,ipady=6)
            contact_entries.append(entry)
            if len(contact_entries)>1:
                tk.Button(row,text="−",command=lambda:(row.destroy(),contact_entries.remove(entry)),bg="#242424",fg="#FFFFFF",font=(APP_FONT,11,"bold"),width=3,relief="flat").pack(side="left",padx=(6,0))
        add_contact()
        tk.Button(body,text="+  ADD ANOTHER CONTACT",command=add_contact,bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",activeforeground="#FFFFFF",relief="flat",font=(APP_FONT,9),padx=12,pady=8).pack(anchor="w",pady=(8,18))
        def save_agent():
            name=name_entry.get().strip().upper()
            nationality=nationality_entry.get().strip()
            contacts=[entry.get().strip() for entry in contact_entries if entry.winfo_exists() and entry.get().strip()]
            if not name:
                messagebox.showwarning("Name required","Enter the agent name.",parent=win); name_entry.focus_set(); return
            try:
                self.c.execute("DELETE FROM deleted_agents WHERE name=? COLLATE NOCASE",(name,))
                self.c.execute("INSERT INTO agents(name,agency_name,nationality,contact_numbers,active) VALUES(?,?,?,?,1)",(name,agency_entry.get().strip(),nationality,json.dumps(contacts)))
                add_audit(self.c,"ADD AGENT",name); self.c.commit()
                self.build_ledger_page(name); self.build_navigation(); self.refresh_all(); win.destroy()
                messagebox.showinfo("Agent added",f"{name} was added successfully.",parent=self)
            except sqlite3.IntegrityError:
                messagebox.showerror("Already exists","An agent with this name already exists.",parent=win)
        tk.Button(body,text="SAVE AGENT",command=save_agent,bg="#303030",fg="#FFFFFF",activebackground="#484848",activeforeground="#FFFFFF",relief="flat",font=(APP_FONT,10),padx=18,pady=10).pack(anchor="e",pady=10)
        win.update_idletasks()
        width=max(520,win.winfo_reqwidth()); height=max(620,win.winfo_reqheight())
        screen_w=win.winfo_screenwidth(); screen_h=win.winfo_screenheight()
        x=max(0,(screen_w-width)//2); y=max(0,(screen_h-height)//2)
        win.geometry(f"{width}x{height}+{x}+{y}")
        win.lift(); win.focus_force()
        name_entry.focus_set()
    def change_password(self):
        old=self.user_login_password_dialog("Enter your current password:")
        row=self.c.execute("SELECT value FROM settings WHERE key='admin_hash'").fetchone()
        if old is None:return
        if not row or not verify_password(old,row["value"]):
            messagebox.showerror("Error","Current password is incorrect."); return
        new=self.user_login_password_dialog("Enter your new password:")
        if new is None:return
        confirm=self.user_login_password_dialog("Confirm your new password:")
        if confirm is None:return
        if new!=confirm:
            messagebox.showerror("Password mismatch","The passwords do not match.");return
        self.c.execute("UPDATE settings SET value=? WHERE key='admin_hash'",(password_hash(new),))
        add_audit(self.c,"CHANGE ADMIN PASSWORD","Password changed"); self.c.commit()
    def backup(self):
        dest=filedialog.askdirectory(title="Choose backup folder")
        if not dest:return
        target=Path(dest)/f"HiringLedgerBackup_{datetime.now():%Y%m%d_%H%M%S}"
        try: shutil.copytree(BASE,target); messagebox.showinfo("Backup complete",f"Backup saved to {target}")
        except Exception as e:messagebox.showerror("Backup failed",str(e))

if __name__=="__main__":
    App().mainloop()