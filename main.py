"""V-CORE - offline-first Windows desktop application."""
# Startup safety: UAE nationality lookup helpers are initialized before UI classes.
from __future__ import annotations
import os, sys, sqlite3, shutil, hashlib, hmac, secrets, calendar, csv, json, subprocess, platform, base64, io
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

UAE_NATIONALITY_DATA = """
101|UNITED ARAB EMIRATES
103|SAUDI ARABIA
105|KUWAIT
107|BAHRAIN
109|QATAR
111|OMAN
113|IRAQ
115|YEMEN
117|LEBANON
119|SYRIA
121|JORDAN
123|PALESTINE
125|EGYPT
127|LIBYA
129|TUNISIA
131|ALGERIA
133|MOROCCO
135|MAURITANIA
137|SUDAN
138|SOUTH SUDAN
139|SOMALIA
140|REPUBLIC OF SOMALIAN LAND
141|DJIBOUTI
201|IRAN
202|SAMARKAND
203|PAKISTAN
205|INDIA
207|BANGLADESH
209|AFGHANISTAN
211|BHUTAN
213|BURMA UNION MYANMAR
215|CAMBODIA
217|SRI LANKA
219|CHINA
225|SINGAPORE
227|SOUTH KOREA
229|NORTH KOREA
231|JAPAN
233|VIETNAM
235|NEPAL
237|PHILIPPINES
239|THAILAND
241|MALAYSIA
243|INDONESIA
245|LAOS
249|MONGOLIA
253|BRUNEI
255|TONGA
257|MALDIVES
261|KAZAKHSTAN
263|ARMENIA
264|DAGESTAN
265|AZERBAIJAN
267|TAJIKSTAN
268|KYRGYZSTAN
269|TURKMENISTAN
271|UZBEKISTAN
273|GEORGIA
276|FAROE ISLANDS
301|COMOROS
303|ERITREA
305|ANGOLA
307|BURUNDI
309|CAMEROON
311|CHAD
313|CONGO
315|DAHOOMI
317|ETHIOPIA
319|GHANA
321|REPUPLIC OF GUINEA
323|IVORY COAST
325|KENYA
327|LIBERIA
329|MADAGASCAR
331|ZIMBABWE
333|MALAWI
335|MALI
337|MOZAMBIQUE
339|NIGER
341|NIGERIA
343|RWANDA
345|SENEGAL
347|SIERRA LEONE
349|SOUTH AFRICA
351|BURKINA FASO
353|TANZANIA
355|TOGO
357|UGANDA
359|ZAMBIA
361|DEM REP OF CONGO
363|CENTRAL AFRICA REP
365|GREENLAND
367|MAURITIUS
369|BENIN
371|GABON
373|NAMIBIA
375|BOTSWANA
377|LESOTHO
379|SWAZILAND
383|SEYCHELLES
385|GHINIA BISSAU
389|ST CHRISTOPHER
391|KIRIBATI
393|CABO VERDE
395|SAO TOME
401|BRITAIN
403|FRANCE
405|ITALY
407|GERMANY
409|NETHERLANDS
411|BELGIUM
413|LUXEMBOURG
415|SWITZERLAND
417|AUSTRIA
419|SWEDEN
421|NORWAY
423|DENMARK
425|PORTUGAL
427|IRELAND
428|HELLENIC
429|GREECE
430|REPUBLIC OF MACEDONIA
431|CYPRUS
433|FINLAND
435|MALTA
437|SPAIN
439|MONACO
441|VATICAN
443|ICELAND
445|ANDORRA
447|SAN MARINO
449|LIECHTENSTEIN
452|CZECH
453|CROATIA
455|SLOVENIA
457|LITHUANIA
459|ESTONIA
461|LATVIA
462|SLOVAKIA
463|BOSNIA AND HERZEG
464|YUGOSLAVIA
465|BULGARIA
466|SERBIA
467|HUNGARY
469|ROMANIA
471|POLAND
473|ALBANIA
475|REPUBLIC OF TURKEY
477|RUSSIA
478|SOVIET UNION
479|UKRAINE
482|MOLDOVA
483|BELARUS
487|SAINT KITTS AND NEVIS
488|MONTENEGRO
490|ISRAEL
501|CANADA
502|UNITED STATES OF AMERICA
503|KAIMAN ISLAN
601|MEXICO
603|BRAZIL
605|ARGENTINA
606|ST HELENA
607|CHILE
609|BOLIVIA
611|COLOMBIA
613|ECUADOR
615|PERU
617|VENEZUELA
619|BAHAMAS
621|CUBA
623|COSTARICA
625|DOMINICAN REPUBLIC
627|GUATAMALA
629|JAMAICA
631|NICARAGUA
633|PANAMA
634|BERMUDA
635|EL SALVADOR
637|TRINIDAD
639|HAITI
641|PUERTO RICO
642|COMMONWEALTH OF DOMINICA
643|URUGUAY
645|PARAGUAY
647|HONDURAS
649|GRENADA
651|BELIZE
653|GUYANA
655|SURINAME
657|BARBADOS
659|FRENCH GUIANA
661|MARTINIQUE
663|SAINT LUCIAN
665|SAINT VINSENT
669|PALAU
670|ST. CHRISTOPHER AND NEVIS
701|AUSTRALIA
703|NEW ZEALAND
705|FIJI
707|NEW GHINIA
709|TIMOR LESTE
711|TASMANIA
713|TAHITI
715|KALDUNIA NEW
717|MARTINEZ ISLANDS
719|TONGA ISLANDS
721|MARYANA ISLAND
723|OKINAWA
725|SOLOMON ISLAND
727|MARSHALL ISLAND
729|W SAMOA
731|PAPUA NEW GUINEA
732|MICRONESIA
733|VANUATU
735|TUVALU
737|NAURU
750|EQUATORIAL GUINEA
801|KURDISTAN
802|SHISHAN
803|GAMBIA
804|KOSOVO
805|ANTIGUA AND BARBUDA
"""
UAE_NATIONALITY_CODE_BY_NAME = {}
UAE_NATIONALITY_NAMES = []
for _line in UAE_NATIONALITY_DATA.strip().splitlines():
    try:
        _code_text, _country_name = _line.split("|", 1)
        _code, _country_name = _code_text.strip(), _country_name.strip()
        UAE_NATIONALITY_CODE_BY_NAME[_country_name.casefold()] = _code
        UAE_NATIONALITY_NAMES.append(_country_name)
    except ValueError:
        continue
UAE_NATIONALITY_ALIASES = {
    "INDIAN":"INDIA", "PAKISTANI":"PAKISTAN", "BANGLADESHI":"BANGLADESH",
    "NEPALESE":"NEPAL", "SRI LANKAN":"SRI LANKA", "FILIPINO":"PHILIPPINES",
    "EGYPTIAN":"EGYPT", "EMIRATI":"UNITED ARAB EMIRATES", "BRITISH":"BRITAIN",
    "AMERICAN":"UNITED STATES OF AMERICA", "CHINESE":"CHINA", "IRANIAN":"IRAN",
    "IRAQI":"IRAQ", "JORDANIAN":"JORDAN", "LEBANESE":"LEBANON", "SYRIAN":"SYRIA",
    "YEMENI":"YEMEN", "SUDANESE":"SUDAN", "ETHIOPIAN":"ETHIOPIA", "KENYAN":"KENYA",
    "NIGERIAN":"NIGERIA", "GHANAIAN":"GHANA", "UGANDAN":"UGANDA", "SOMALI":"SOMALIA",
    "INDONESIAN":"INDONESIA", "MALAYSIAN":"MALAYSIA", "THAI":"THAILAND",
    "VIETNAMESE":"VIETNAM", "KOREAN":"SOUTH KOREA", "JAPANESE":"JAPAN",
    "RUSSIAN":"RUSSIA", "UKRAINIAN":"UKRAINE", "FRENCH":"FRANCE",
    "GERMAN":"GERMANY", "ITALIAN":"ITALY", "SPANISH":"SPAIN", "TURKISH":"REPUBLIC OF TURKEY",
    "CANADIAN":"CANADA", "AUSTRALIAN":"AUSTRALIA", "SOUTH AFRICAN":"SOUTH AFRICA"
}
def uae_nationality_code(nationality):
    key=str(nationality or "").strip().upper()
    canonical=UAE_NATIONALITY_ALIASES.get(key,key)
    return UAE_NATIONALITY_CODE_BY_NAME.get(canonical.casefold(),"")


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
        self.configure(bg="#000000"); self._bundled_font_files=register_bundled_fonts(); apply_default_tk_fonts(self); self.c=connect(); self.admin=False; self.current_view="ALL"; self.selected_id=None; self.undo_stack=[]; self.entry_undo_history={}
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
        self.nav_buttons={}
        tk.Frame(self,bg="#444444",height=1).pack(fill="x",padx=26)
        # Preserve this intentionally empty area for the user's planned future use.
        self.reserved_header_space=tk.Frame(self,bg="#000000",height=132)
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
            label, command = item
            row = tk.Label(panel, text=label, anchor="w", justify="left",
                           bg="#202020", fg="#F4F4F4", padx=14, pady=7,
                           font=font, cursor="hand2", bd=0)
            row.pack(fill="x")
            row.bind("<Enter>", lambda e, w=row: w.configure(bg="#3A3A3A"))
            row.bind("<Leave>", lambda e, w=row: w.configure(bg="#202020"))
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
        items = [("IMPORT", self.import_excel), ("EXPORT", self.export_csv), ("ARCHIVE", self.archive_worker), None, ("DELETE", self.open_imported_files_delete_window)]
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
                self.worker_resume_actions.place(relx=1.0,rely=1.0,anchor="se",y=-8)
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
        # The section title is displayed in the shared heading bar above.
        # Keep the dashboard workspace completely clear: payment access is
        # available separately and is no longer displayed as a dashboard card.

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
        tk.Button(search_row,text="SEARCH",command=self.run_global_search,
                  bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",
                  activeforeground="#FFFFFF",relief="solid",bd=1,
                  font=(APP_FONT,9),padx=10,pady=7,cursor="hand2").pack(side="left")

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
        for widget in cards.winfo_children():
            widget.destroy()
        # Keep the original compact dashboard panel height and column sizing.
        cards.configure(bg="#000000",height=210)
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
            ("IMMIGRATION STATUS",value_for("IMMIGRATION STATUS")),
            ("TICKET DETAILS",ticket_details),
            ("ARRIVED DATE",arrived_display),
            ("JOINING DATE",joining_display),
            ("WORKER STATUS",worker_status_display(value_for("STATUS","WORKER STATUS","WORK STATUS"), joining, worker_id, self.c)),
            ("6 MONTH MILE STONE",milestone),
        ]
        # Nine columns keep all 17 dashboard cards visible in two compact rows.
        for column in range(9):
            cards.grid_columnconfigure(column,weight=1,uniform="worker_detail")
        for row in range(2):
            cards.grid_rowconfigure(row,weight=1,uniform="worker_detail")
        for index,(label,value) in enumerate(details):
            row,column=divmod(index,9)
            card=tk.Frame(cards,bg="#080808",highlightbackground="#3B3B3B",
                          highlightthickness=1,bd=0)
            card.grid(row=row,column=column,sticky="nsew",padx=(0 if column==0 else 3,0),
                      pady=(0 if row==0 else 3,0))
            # Consistent monochrome symbols identify all 16 dashboard fields.
            dashboard_icons = {
                "BADGE": "▣",
                "NAME": "♙",
                "PASSPORT NUMBER": "▤",
                "PASSPORT EXPIRY DATE": "◷",
                "NATIONALITY": "⚑",
                "CATEGORY": "▦",
                "AGENT": "♟",
                "RESUME SUBMISSION DATE": "▧",
                "COMPANY NAME": "▥",
                "MOL SIGNED DATE": "✓",
                "E-VISA STATUS": "✈",
                "IMMIGRATION STATUS": "⇄",
                "TICKET DETAILS": "▣",
                "ARRIVED DATE": "⇩",
                "JOINING DATE": "＋",
                "WORKER STATUS": "●",
                "6 MONTH MILE STONE": "★",
            }
            heading = tk.Frame(card,bg="#080808")
            heading.pack(fill="x",padx=7,pady=(5,1))
            tk.Label(heading,text=dashboard_icons.get(label,"•"),bg="#080808",
                     fg="#D0D0D0",font=("Segoe UI Symbol",10,"bold"),
                     anchor="w").pack(side="left",padx=(0,4))
            tk.Label(heading,text=label,bg="#080808",fg="#AFAFAF",
                     font=("Segoe UI",7,"bold"),anchor="w").pack(
                         side="left",fill="x",expand=True)
            shown=value if value else "—"
            # UAE immigration nationality code (not a telephone code).
            _nationality_lookup=globals().get("uae_nationality_code")
            nationality_code=(_nationality_lookup(value) if label=="NATIONALITY" and callable(_nationality_lookup)
                              else ({"INDIAN":"205","INDIA":"205"}.get(str(value or "").strip().upper(),"")
                                    if label=="NATIONALITY" else ""))
            option_value=str(value).split(" | ")[0].strip()
            # Use the exact saved colour for the selected popup option.
            # Do not replace dark blues/reds/purples with white: the user
            # explicitly chooses the colour to appear on the CORE card.
            label_aliases={
                "NATIONALITY":"NATIONALITY","NAT":"NATIONALITY",
                "CATEGORY":"CATEGORY","CAT":"CATEGORY",
                "IMMIGRATION STATUS":"IMMIGRATION STATUS",
                "WORKER STATUS":"WORKER STATUS","STATUS":"WORKER STATUS",
                "COMPANY NAME":"COMPANY NAME","COMPANY":"COMPANY NAME",
                "AGENT":"AGENT","AIRPORT":"AIRPORT","TERMINAL":"TERMINAL",
                "TERMINAL NO.":"TERMINAL","TERMINAL NO":"TERMINAL",
            }
            target_label=label_aliases.get(str(label).strip().upper(),str(label).strip())
            option_map=next((v for k,v in dashboard_option_colors.items()
                             if label_aliases.get(str(k).strip().upper(),str(k).strip()).casefold()==target_label.casefold()),{})
            custom_color=next((v for k,v in option_map.items()
                               if str(k).strip().casefold()==option_value.casefold()),None) if isinstance(option_map,dict) else None
            value_color=custom_color or "#FFFFFF"
            has_custom_option_color=bool(custom_color)
            if (not isinstance(value_color,str) or len(value_color)!=7
                    or not value_color.startswith("#")
                    or any(ch not in "0123456789abcdefABCDEF" for ch in value_color[1:])):
                value_color="#FFFFFF"
            # Fixed status-word rules apply to EVERY CORE card and take
            # priority over user-assigned option colours. REJECTED has the
            # highest priority and is detected anywhere in the displayed text.
            displayed_upper=str(shown).upper()
            if "REJECTED" in displayed_upper or "CANCELLED" in displayed_upper:
                value_color="#FF3B30"
            elif "RUNAWAY" in displayed_upper:
                value_color="#FFD54A"
            elif ("APPROVED" in displayed_upper or "NOT REQUIRED" in displayed_upper
                  or "ACTIVE" in displayed_upper):
                value_color="#35C759"
            elif label=="6 MONTH MILE STONE" and milestone_reached:
                value_color="#35C759"
            value_area=tk.Frame(card,bg="#080808")
            value_area.pack(fill="both",expand=True,padx=7,pady=(0,5))
            value_line=tk.Frame(value_area,bg="#080808")
            value_line.pack(fill="both",expand=True)
            value_label=tk.Label(value_line,text=shown,bg="#080808",fg=value_color,
                                 font=("Segoe UI",8 if label == "TICKET DETAILS" else 9,"bold"),
                                 anchor="nw",justify="left")
            value_label.pack(side="left",fill="both",expand=True)
            if label=="NATIONALITY" and nationality_code:
                tk.Label(value_line,text=nationality_code,bg="#080808",fg="#FFFFFF",
                         font=("Segoe UI",9,"bold"),anchor="ne").pack(side="right",padx=(5,0))
            if label in ("PASSPORT NUMBER","PASSPORT EXPIRY DATE","NATIONALITY"):
                copy_value=(nationality_code if label=="NATIONALITY" else str(value or "").strip())
                copy_row=tk.Frame(value_area,bg="#080808")
                copy_row.pack(fill="x",side="bottom",pady=(2,0))
                tk.Button(copy_row,text="COPY",command=lambda v=copy_value:
                    (self.clipboard_clear(),self.clipboard_append(v)) if v and v!="—" else None,
                    bg="#242424",fg="#FFFFFF",activebackground="#3A3A3A",
                    activeforeground="#FFFFFF",relief="flat",bd=0,
                    font=("Segoe UI",6,"bold"),padx=5,pady=1,cursor="hand2").pack(side="right")
            value_label.bind("<Configure>",lambda event,widget=value_label,has_code=(label=="NATIONALITY" and bool(nationality_code)):
                widget.configure(wraplength=max(55,event.width-(42 if has_code else 4))))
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
        data=[]; row_ids=[]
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
        self._apply_header_fonts(name)
        self._draw_header_workspace(name)
        sheet.refresh()
        # Data refresh can restore saved widths; refit only after every grid
        # style/data operation is complete and the parent geometry is settled.
        sheet.after_idle(lambda n=name,s=sheet:self._schedule_sheet_fit(n,s))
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
        if not messagebox.askyesno("Confirm delete",
                f"Delete {len(ids)} selected worker record(s)?\n\nLinked resume records will also be removed from the list. Press Ctrl+Z to undo this deletion before closing the app.",
                parent=self):return
        snapshots=[]
        try:
            for wid in ids:
                worker=self.c.execute("SELECT * FROM workers WHERE id=?",(wid,)).fetchone()
                if not worker:continue
                values={row["field_id"]:row["value"] for row in self.c.execute("SELECT field_id,value FROM values_store WHERE worker_id=?",(wid,)).fetchall()}
                resumes=[dict(row) for row in self.c.execute("SELECT * FROM resumes WHERE worker_id=?",(wid,)).fetchall()]
                photo_row=self.c.execute("SELECT path FROM photos WHERE worker_id=?",(wid,)).fetchone()
                snapshots.append({"id":wid,"archived":worker["archived"],"created_at":worker["created_at"],"values":values,"resumes":resumes,"photo":dict(photo_row) if photo_row else None})
                self.c.execute("DELETE FROM resumes WHERE worker_id=?",(wid,))
                self.c.execute("DELETE FROM workers WHERE id=?",(wid,))
            self.c.commit()
            if snapshots:self.undo_stack.append({"type":"delete","workers":snapshots})
            self.selected_id=None;self.refresh_all()
            messagebox.showinfo("Deleted",f"Deleted {len(snapshots)} worker record(s). Use Ctrl+Z to undo.",parent=self)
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
                    (db_name, "date" if db_name in ("PASSPORT EXPIRY DATE", "RESUME SUBMISSION DATE", "MOL SIGNED DATE", "ARRIVED DATE", "JOINING DATE", "TICKET DATE") else "text", pos)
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

        outer = tk.Frame(win, bg="#000000", padx=8, pady=8)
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
            if label in ("PASSPORT EXPIRY DATE","ARRIVED DATE","JOINING DATE","TICKET DATE") and value and value.upper()!="WAITING FOR TICKET":value=format_date_value(self.c,value) or value
            elif label=="TICKET TIME" and value:value=format_time_value(self.c,value) or value
            return value

        # Local snapshot of nationality codes from the Dubai Police nationality lookup.
        # Bundled locally so nationality selection also works offline.
        UAE_NATIONALITY_DATA = """
101|UNITED ARAB EMIRATES
103|SAUDI ARABIA
105|KUWAIT
107|BAHRAIN
109|QATAR
111|OMAN
113|IRAQ
115|YEMEN
117|LEBANON
119|SYRIA
121|JORDAN
123|PALESTINE
125|EGYPT
127|LIBYA
129|TUNISIA
131|ALGERIA
133|MOROCCO
135|MAURITANIA
137|SUDAN
138|SOUTH SUDAN
139|SOMALIA
140|REPUBLIC OF SOMALIAN LAND
141|DJIBOUTI
201|IRAN
202|SAMARKAND
203|PAKISTAN
205|INDIA
207|BANGLADESH
209|AFGHANISTAN
211|BHUTAN
213|BURMA UNION MYANMAR
215|CAMBODIA
217|SRI LANKA
219|CHINA
225|SINGAPORE
227|SOUTH KOREA
229|NORTH KOREA
231|JAPAN
233|VIETNAM
235|NEPAL
237|PHILIPPINES
239|THAILAND
241|MALAYSIA
243|INDONESIA
245|LAOS
249|MONGOLIA
253|BRUNEI
255|TONGA
257|MALDIVES
261|KAZAKHSTAN
263|ARMENIA
264|DAGESTAN
265|AZERBAIJAN
267|TAJIKSTAN
268|KYRGYZSTAN
269|TURKMENISTAN
271|UZBEKISTAN
273|GEORGIA
276|FAROE ISLANDS
301|COMOROS
303|ERITREA
305|ANGOLA
307|BURUNDI
309|CAMEROON
311|CHAD
313|CONGO
315|DAHOOMI
317|ETHIOPIA
319|GHANA
321|REPUPLIC OF GUINEA
323|IVORY COAST
325|KENYA
327|LIBERIA
329|MADAGASCAR
331|ZIMBABWE
333|MALAWI
335|MALI
337|MOZAMBIQUE
339|NIGER
341|NIGERIA
343|RWANDA
345|SENEGAL
347|SIERRA LEONE
349|SOUTH AFRICA
351|BURKINA FASO
353|TANZANIA
355|TOGO
357|UGANDA
359|ZAMBIA
361|DEM REP OF CONGO
363|CENTRAL AFRICA REP
365|GREENLAND
367|MAURITIUS
369|BENIN
371|GABON
373|NAMIBIA
375|BOTSWANA
377|LESOTHO
379|SWAZILAND
383|SEYCHELLES
385|GHINIA BISSAU
389|ST CHRISTOPHER
391|KIRIBATI
393|CABO VERDE
395|SAO TOME
401|BRITAIN
403|FRANCE
405|ITALY
407|GERMANY
409|NETHERLANDS
411|BELGIUM
413|LUXEMBOURG
415|SWITZERLAND
417|AUSTRIA
419|SWEDEN
421|NORWAY
423|DENMARK
425|PORTUGAL
427|IRELAND
428|HELLENIC
429|GREECE
430|REPUBLIC OF MACEDONIA
431|CYPRUS
433|FINLAND
435|MALTA
437|SPAIN
439|MONACO
441|VATICAN
443|ICELAND
445|ANDORRA
447|SAN MARINO
449|LIECHTENSTEIN
452|CZECH
453|CROATIA
455|SLOVENIA
457|LITHUANIA
459|ESTONIA
461|LATVIA
462|SLOVAKIA
463|BOSNIA AND HERZEG
464|YUGOSLAVIA
465|BULGARIA
466|SERBIA
467|HUNGARY
469|ROMANIA
471|POLAND
473|ALBANIA
475|REPUBLIC OF TURKEY
477|RUSSIA
478|SOVIET UNION
479|UKRAINE
482|MOLDOVA
483|BELARUS
487|SAINT KITTS AND NEVIS
488|MONTENEGRO
490|ISRAEL
501|CANADA
502|UNITED STATES OF AMERICA
503|KAIMAN ISLAN
601|MEXICO
603|BRAZIL
605|ARGENTINA
606|ST HELENA
607|CHILE
609|BOLIVIA
611|COLOMBIA
613|ECUADOR
615|PERU
617|VENEZUELA
619|BAHAMAS
621|CUBA
623|COSTARICA
625|DOMINICAN REPUBLIC
627|GUATAMALA
629|JAMAICA
631|NICARAGUA
633|PANAMA
634|BERMUDA
635|EL SALVADOR
637|TRINIDAD
639|HAITI
641|PUERTO RICO
642|COMMONWEALTH OF DOMINICA
643|URUGUAY
645|PARAGUAY
647|HONDURAS
649|GRENADA
651|BELIZE
653|GUYANA
655|SURINAME
657|BARBADOS
659|FRENCH GUIANA
661|MARTINIQUE
663|SAINT LUCIAN
665|SAINT VINSENT
669|PALAU
670|ST. CHRISTOPHER AND NEVIS
701|AUSTRALIA
703|NEW ZEALAND
705|FIJI
707|NEW GHINIA
709|TIMOR LESTE
711|TASMANIA
713|TAHITI
715|KALDUNIA NEW
717|MARTINEZ ISLANDS
719|TONGA ISLANDS
721|MARYANA ISLAND
723|OKINAWA
725|SOLOMON ISLAND
727|MARSHALL ISLAND
729|W SAMOA
731|PAPUA NEW GUINEA
732|MICRONESIA
733|VANUATU
735|TUVALU
737|NAURU
750|EQUATORIAL GUINEA
801|KURDISTAN
802|SHISHAN
803|GAMBIA
804|KOSOVO
805|ANTIGUA AND BARBUDA
"""
        UAE_NATIONALITY_CODE_BY_NAME = {}
        UAE_NATIONALITY_NAMES = []
        for _line in UAE_NATIONALITY_DATA.strip().splitlines():
            try:
                _code_text, _country_name = _line.split("|", 1)
                _code, _country_name = _code_text.strip(), _country_name.strip()
                UAE_NATIONALITY_CODE_BY_NAME[_country_name.casefold()] = _code
                UAE_NATIONALITY_NAMES.append(_country_name)
            except ValueError:
                continue
        UAE_NATIONALITY_ALIASES = {
            "INDIAN":"INDIA", "PAKISTANI":"PAKISTAN", "BANGLADESHI":"BANGLADESH",
            "NEPALESE":"NEPAL", "SRI LANKAN":"SRI LANKA", "FILIPINO":"PHILIPPINES",
            "EGYPTIAN":"EGYPT", "EMIRATI":"UNITED ARAB EMIRATES", "BRITISH":"BRITAIN",
            "AMERICAN":"UNITED STATES OF AMERICA", "CHINESE":"CHINA", "IRANIAN":"IRAN",
            "IRAQI":"IRAQ", "JORDANIAN":"JORDAN", "LEBANESE":"LEBANON", "SYRIAN":"SYRIA",
            "YEMENI":"YEMEN", "SUDANESE":"SUDAN", "ETHIOPIAN":"ETHIOPIA", "KENYAN":"KENYA",
            "NIGERIAN":"NIGERIA", "GHANAIAN":"GHANA", "UGANDAN":"UGANDA", "SOMALI":"SOMALIA",
            "INDONESIAN":"INDONESIA", "MALAYSIAN":"MALAYSIA", "THAI":"THAILAND",
            "VIETNAMESE":"VIETNAM", "KOREAN":"SOUTH KOREA", "JAPANESE":"JAPAN",
            "RUSSIAN":"RUSSIA", "UKRAINIAN":"UKRAINE", "FRENCH":"FRANCE",
            "GERMAN":"GERMANY", "ITALIAN":"ITALY", "SPANISH":"SPAIN", "TURKISH":"REPUBLIC OF TURKEY",
            "CANADIAN":"CANADA", "AUSTRALIAN":"AUSTRALIA", "SOUTH AFRICAN":"SOUTH AFRICA"
        }
        