# --- Nursery promotion sequence ---
# Nursery promotion is choice-based, not a single linear sequence:
# BABY ANGEL / BABY BRIGHT -> MIDDLE SHARP / MIDDLE VICTORIOUS
# MIDDLE SHARP / MIDDLE VICTORIOUS -> TOP ROYAL / TOP BRILLIANT
# TOP ROYAL / TOP BRILLIANT -> P.1
NURSERY_PROMOTION_OPTIONS = {
    "BABY ANGEL": ["MIDDLE SHARP", "MIDDLE VICTORIOUS"],
    "BABY BRIGHT": ["MIDDLE SHARP", "MIDDLE VICTORIOUS"],
    "MIDDLE SHARP": ["TOP ROYAL", "TOP BRILLIANT"],
    "MIDDLE VICTORIOUS": ["TOP ROYAL", "TOP BRILLIANT"],
    "TOP ROYAL": ["P.1"],
    "TOP BRILLIANT": ["P.1"],
}

import subprocess
import os, sys, sqlite3, shutil, subprocess, platform, hashlib, secrets, re
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# Built-in Excel (.xlsx) support; no openpyxl dependency required.
import zipfile
import xml.etree.ElementTree as ET
# PyMuPDF (fitz) is imported only when the built-in PDF preview is opened.


def _ensure_package(module_name, pip_name, friendly_name=None):
    """Ensure an optional PDF dependency exists; install it automatically when possible."""
    try:
        __import__(module_name)
        return True
    except ImportError:
        label = friendly_name or pip_name
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "--disable-pip-version-check", "--no-input", pip_name])
            __import__(module_name)
            return True
        except Exception as ex:
            raise RuntimeError(
                f"{label} is required for this function but is not installed.\n\n"
                f"Please run this command once in Command Prompt:\n"
                f"{sys.executable} -m pip install {pip_name}\n\n"
                f"Installation error: {ex}"
            )


def _ensure_reportlab():
    return _ensure_package("reportlab", "reportlab", "ReportLab")


def _ensure_fitz():
    return _ensure_package("fitz", "PyMuPDF", "PyMuPDF")

_XLSX_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

def _xlsx_col_name(n):
    out = ""; n += 1
    while n:
        n, r = divmod(n - 1, 26); out = chr(65 + r) + out
    return out

def _xlsx_read(path):
    with zipfile.ZipFile(path, "r") as z:
        shared=[]
        if "xl/sharedStrings.xml" in z.namelist():
            root=ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall(f"{{{_XLSX_NS}}}si"):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{_XLSX_NS}}}t")))
        wb=ET.fromstring(z.read("xl/workbook.xml"))
        rels=ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        relmap={r.attrib.get("Id"):r.attrib.get("Target","") for r in rels.findall(f"{{{_PKG_REL_NS}}}Relationship")}
        sheets=wb.find(f"{{{_XLSX_NS}}}sheets")
        if sheets is None or not list(sheets): return []
        rid=list(sheets)[0].attrib.get(f"{{{_REL_NS}}}id")
        target=relmap.get(rid,"worksheets/sheet1.xml")
        if not target.startswith("xl/"): target="xl/"+target.lstrip("/")
        root=ET.fromstring(z.read(target)); rows=[]
        for row in root.iter(f"{{{_XLSX_NS}}}row"):
            vals={}; max_col=-1
            for cell in row.findall(f"{{{_XLSX_NS}}}c"):
                ref=cell.attrib.get("r","A1"); letters="".join(ch for ch in ref if ch.isalpha())
                col=0
                for ch in letters.upper(): col=col*26+ord(ch)-64
                col-=1; max_col=max(max_col,col); typ=cell.attrib.get("t")
                v=cell.find(f"{{{_XLSX_NS}}}v"); is_node=cell.find(f"{{{_XLSX_NS}}}is")
                if typ=="s" and v is not None:
                    try: value=shared[int(v.text or 0)]
                    except Exception: value=""
                elif typ=="inlineStr" and is_node is not None:
                    value="".join(t.text or "" for t in is_node.iter(f"{{{_XLSX_NS}}}t"))
                elif v is not None:
                    raw=v.text or ""
                    try: value=float(raw) if any(c in raw for c in ".eE") else (int(raw) if raw else "")
                    except Exception: value=raw
                else: value=""
                vals[col]=value
            rows.append([vals.get(i,"") for i in range(max_col+1)])
        return rows

def _xml_escape(value):
    return str(value).replace("&","&amp;").replace("<","&lt;").replace(">","&gt;").replace('"',"&quot;").replace("'","&apos;")

def _xlsx_write(path, rows, sheet_name="Sheet1"):
    ct='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
    rr='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    wb=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{_XLSX_NS}" xmlns:r="{_REL_NS}"><sheets><sheet name="{_xml_escape(sheet_name[:31] or "Sheet1")}" sheetId="1" r:id="rId1"/></sheets></workbook>'
    wr='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
    out=[]
    for ri,row in enumerate(rows,1):
        cells=[]
        for ci,val in enumerate(row):
            if val is None: continue
            ref=f"{_xlsx_col_name(ci)}{ri}"
            if isinstance(val,(int,float)) and not isinstance(val,bool): cells.append(f'<c r="{ref}"><v>{_xml_escape(val)}</v></c>')
            else: cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{_xml_escape(val)}</t></is></c>')
        out.append(f'<row r="{ri}">'+"".join(cells)+"</row>")
    sheet=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{_XLSX_NS}"><sheetData>'+"".join(out)+"</sheetData></worksheet>"
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for name,data in [("[Content_Types].xml",ct),("_rels/.rels",rr),("xl/workbook.xml",wb),("xl/_rels/workbook.xml.rels",wr),("xl/worksheets/sheet1.xml",sheet)]: z.writestr(name,data)

def _excel_error_message(ex):
    return "INVALID OR CORRUPTED EXCEL FILE. PLEASE USE A .XLSX FILE (OR CSV)." if isinstance(ex,zipfile.BadZipFile) else str(ex)


APP_NAME = "CANAAN PRIMARY SCHOOL NDAGGA REPORTS SYSTEM"
APP_VERSION = "3.0.0"
SCHOOL_DEFAULT = "CANAAN PRIMARY SCHOOL NDAGGA"
MOTTO_DEFAULT = "WISDOM IS A PRINCIPLE THING"
LOWER_SUBJECTS = ["MATHEMATICS", "ENGLISH", "SCIENCE", "SST", "R.E.", "READING"]
UPPER_SUBJECTS = ["MATHEMATICS", "ENGLISH", "SCIENCE", "SOCIAL STUDIES"]
NURSERY_SUBJECTS = ["ENGLISH", "NUMBERS", "READING", "GENERAL KNOWLEDGE"]
EXAM_CLASSES = ['BABY ANGEL', 'BABY BRIGHT', 'TOP ROYAL', 'TOP BRILLIANT', 'MIDDLE SHARP', 'MIDDLE VICTORIOUS', 'P.1', 'P.2', 'P.3', 'P.4', 'P.5', 'P.6', 'P.7']

# Nursery/pre-primary classes.  The class name is authoritative when an
# imported/older learner record has a blank or incorrect SECTION value.
NURSERY_CLASSES = {
    "BABY ANGEL", "BABY BRIGHT", "TOP ROYAL", "TOP BRILLIANT",
    "MIDDLE SHARP", "MIDDLE VICTORIOUS"
}

def section_for_class(class_name, section=""):
    """Return the correct section for a learner, using class as a safe fallback."""
    cls = str(class_name or "").strip().upper().replace("  ", " ")
    sec = str(section or "").strip().upper()
    if cls in NURSERY_CLASSES or "NURS" in cls or cls.startswith("BABY ") or cls.startswith("TOP ") or cls.startswith("MIDDLE "):
        return "NURSERY"
    if sec.startswith("NURS"):
        return "NURSERY"
    if any(cls == x or cls.startswith(x + " ") for x in ("P.1","P.2","P.3")):
        return "LOWER PRIMARY"
    if any(cls == x or cls.startswith(x + " ") for x in ("P.4","P.5","P.6","P.7")):
        return "UPPER PRIMARY"
    return sec or "LOWER PRIMARY"

def display_index_no(learner_no, class_name=""):
    """Display the learner's index number in the school-facing format.
    P.7 uses the UNEB-style centre/candidate format configured centre/001.
    Other classes retain the existing four-digit learner number display.
    """
    cls = str(class_name or "").strip().upper().replace("  ", " ")
    try:
        n = int(float(str(learner_no).strip()))
    except Exception:
        return str(learner_no or "")
    if cls == "P.7" or cls.startswith("P.7 ") or cls == "P7" or cls.startswith("P7 "):
        return f"{os.environ.get('CANAAN_PLE_CENTRE', '')}/{n:03d}" if os.environ.get("CANAAN_PLE_CENTRE") else f"{n:03d}"
    return f"{n:04d}"

# Official grading formula supplied by the user:
# IIf([NUMBERS]>=90,"D1",IIf([NUMBERS]>=80,"D2",IIf([NUMBERS]>=70,"C3",
# IIf([NUMBERS]>=60,"C4",IIf([NUMBERS]>=55,"C5",IIf([NUMBERS]>=50,"C6",
# IIf([NUMBERS]>=45,"P7",IIf([NUMBERS]>=40,"P8","F9"))))))))
DEFAULT_GRADES = [
    (90, 100, "D1", "Excellent"),
    (80, 89.999999, "D2", "V.Good"),
    (70, 79.999999, "C3", "Q.Good"),
    (61, 69.999999, "C4", "Q.Good"),
    (60, 60.999999, "C4", "Average"),
    (55, 59.999999, "C5", "Average"),
    (50, 54.999999, "C6", "Average"),
    (45, 49.999999, "P7", "Aim Higher"),
    (40, 44.999999, "P8", "Aim Higher"),
    (0, 39.999999, "F9", "Needs Improvement"),
]


def program_dir():
    return Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent


def writable_base():
    root = program_dir()
    try:
        d = root / "DATA"
        d.mkdir(parents=True, exist_ok=True)
        t = d / ".write_test"
        t.write_text("OK", encoding="utf-8")
        t.unlink(missing_ok=True)
        return root
    except Exception:
        d = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "CanaanPrimarySchoolNdaggaReports"
        d.mkdir(parents=True, exist_ok=True)
        return d

BASE = writable_base()
DATA_DIR = BASE / "DATA"
BACKUP_DIR = BASE / "BACKUPS"
REPORT_DIR = BASE / "REPORTS"
ASSET_DIR = program_dir() / "assets"
for p in (DATA_DIR, BACKUP_DIR, REPORT_DIR):
    p.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / "canaan_primary_ndagga.db"
LOGO_PATH = ASSET_DIR / "Canaan Primary School Ndagga Logo.png"
ICON_PATH = ASSET_DIR / "CPN Icon.ico"

SCHEMA = """
CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT UNIQUE NOT NULL, password_hash TEXT NOT NULL, role TEXT NOT NULL DEFAULT 'ADMIN', active INTEGER NOT NULL DEFAULT 1, assigned_class TEXT DEFAULT '');
CREATE TABLE IF NOT EXISTS exams(id INTEGER PRIMARY KEY AUTOINCREMENT, exam_set TEXT NOT NULL, exam_type TEXT NOT NULL DEFAULT 'INTERNAL', class_name TEXT NOT NULL, term TEXT NOT NULL, academic_year TEXT NOT NULL, class_teacher TEXT DEFAULT '', headteacher TEXT DEFAULT '', status TEXT DEFAULT 'OPEN', created_at TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS learners(id INTEGER PRIMARY KEY AUTOINCREMENT, learner_no INTEGER UNIQUE NOT NULL, name TEXT NOT NULL, class_name TEXT NOT NULL, section TEXT NOT NULL DEFAULT 'LOWER PRIMARY', gender TEXT DEFAULT '', photo TEXT DEFAULT '', active INTEGER NOT NULL DEFAULT 1, created_at TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS subjects(id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE NOT NULL, section TEXT NOT NULL, max_mark REAL NOT NULL DEFAULT 100, active INTEGER NOT NULL DEFAULT 1, sort_order INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS scores(id INTEGER PRIMARY KEY AUTOINCREMENT, exam_id INTEGER NOT NULL, learner_id INTEGER NOT NULL, subject TEXT NOT NULL, mark REAL, UNIQUE(exam_id, learner_id, subject));
CREATE TABLE IF NOT EXISTS comments(id INTEGER PRIMARY KEY AUTOINCREMENT, exam_id INTEGER NOT NULL, learner_id INTEGER NOT NULL, teacher_comment TEXT DEFAULT '', head_comment TEXT DEFAULT '', attendance TEXT DEFAULT '', promotional_status TEXT DEFAULT '', UNIQUE(exam_id, learner_id));
CREATE TABLE IF NOT EXISTS grading(id INTEGER PRIMARY KEY AUTOINCREMENT, min_mark REAL NOT NULL, max_mark REAL NOT NULL, grade TEXT NOT NULL, remark TEXT NOT NULL, UNIQUE(min_mark,max_mark));
CREATE TABLE IF NOT EXISTS attendance(id INTEGER PRIMARY KEY AUTOINCREMENT, exam_id INTEGER NOT NULL, learner_id INTEGER NOT NULL, days_present INTEGER DEFAULT 0, days_absent INTEGER DEFAULT 0, UNIQUE(exam_id, learner_id));
CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT, action TEXT, details TEXT, created_at TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS subject_teachers(id INTEGER PRIMARY KEY AUTOINCREMENT, section TEXT NOT NULL, subject TEXT NOT NULL, teacher TEXT DEFAULT '', active INTEGER NOT NULL DEFAULT 1, UNIQUE(section,subject));
CREATE TABLE IF NOT EXISTS teacher_initials(id INTEGER PRIMARY KEY AUTOINCREMENT, subject TEXT UNIQUE NOT NULL, initials TEXT DEFAULT '');
CREATE TABLE IF NOT EXISTS user_levels(department_id INTEGER PRIMARY KEY, department TEXT NOT NULL, description TEXT DEFAULT '');
"""


def hash_password(password):
    salt = secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode(), salt, 120000)
    return salt.hex() + ":" + digest.hex()


def insert_user_compat(conn, username, password, role="ADMIN", **extra):
    """Compatibility insert for databases that still have a NOT NULL password column."""
    cols = {r[1] for r in conn.execute("PRAGMA table_info(users)")}
    data = {"username": username, "password_hash": hash_password(password), "role": role, "active": 1}
    data.update(extra)
    if "password" in cols:
        data["password"] = password
    use = [c for c in data if c in cols]
    conn.execute(
        "INSERT INTO users(" + ",".join(use) + ") VALUES(" + ",".join(["?"]*len(use)) + ")",
        tuple(data[c] for c in use)
    )

def verify_password(password, stored):
    try:
        salt, digest = stored.split(":", 1)
        calc = hashlib.pbkdf2_hmac("sha256", password.encode(), bytes.fromhex(salt), 120000).hex()
        return secrets.compare_digest(calc, digest)
    except Exception:
        return False


class DB:
    def __init__(self):
        self.conn = sqlite3.connect(str(DB_PATH), timeout=30)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys=ON")
        self.conn.execute("PRAGMA journal_mode=WAL")
        self.conn.execute("PRAGMA synchronous=NORMAL")
        self.conn.executescript(SCHEMA)
        self.migrate()
        self.defaults()

    def migrate(self):
        """Upgrade databases created by earlier releases without deleting school data."""
        def cols(table):
            return {r[1] for r in self.conn.execute(f"PRAGMA table_info({table})")}
        c=cols("users")
        if "password_hash" not in c:
            self.conn.execute("ALTER TABLE users ADD COLUMN password_hash TEXT")
        if "password" in c:
            for r in self.conn.execute("SELECT id,password,password_hash FROM users"):
                if not r["password_hash"]:
                    self.conn.execute(
                        "UPDATE users SET password_hash=? WHERE id=?",
                        (hash_password(r["password"] or ""), r["id"])
                    )
        if "active" not in cols("users"): self.conn.execute("ALTER TABLE users ADD COLUMN active INTEGER NOT NULL DEFAULT 1")
        if "assigned_class" not in cols("users"): self.conn.execute("ALTER TABLE users ADD COLUMN assigned_class TEXT DEFAULT ''")
        if "created_at" not in cols("learners"): self.conn.execute("ALTER TABLE learners ADD COLUMN created_at TEXT DEFAULT ''")
        if "status" not in cols("exams"): self.conn.execute("ALTER TABLE exams ADD COLUMN status TEXT DEFAULT 'OPEN'")
        uc=cols("users")
        for col, definition in [
            ("department_id","INTEGER DEFAULT 0"),("kind","TEXT DEFAULT 'User'"),
            ("can_open","INTEGER NOT NULL DEFAULT 1"),("can_add","INTEGER NOT NULL DEFAULT 1"),
            ("can_edit","INTEGER NOT NULL DEFAULT 1"),("can_delete","INTEGER NOT NULL DEFAULT 1")]:
            if col not in uc: self.conn.execute(f"ALTER TABLE users ADD COLUMN {col} {definition}")

        cc=cols("comments")
        if "promotional_status" not in cc:self.conn.execute("ALTER TABLE comments ADD COLUMN promotional_status TEXT DEFAULT ''")
        if "attendance" not in cc:self.conn.execute("ALTER TABLE comments ADD COLUMN attendance TEXT DEFAULT ''")
        self.conn.commit()

    def defaults(self):
        vals = {
            "school_name": SCHOOL_DEFAULT, "motto": MOTTO_DEFAULT, "address": "",
            "telephone": "", "email": "", "school_code": "", "headteacher": "",
            "next_learner_no": "1", "report_title": "LEARNER REPORT CARD",
            "report_footer": "THANK YOU FOR CHOOSING CANAAN PRIMARY SCHOOL NDAGGA."
        }
        for k, v in vals.items():
            self.conn.execute("INSERT OR IGNORE INTO settings(key,value) VALUES(?,?)", (k, v))
        old = self.conn.execute("SELECT COUNT(*) c FROM users").fetchone()["c"]
        if old == 0:
            
            pwd = os.environ.get("ADMIN_PASSWORD")
            if not pwd: raise RuntimeError("Set ADMIN_PASSWORD before first start")
            insert_user_compat(self.conn, "admin", pwd, "ADMIN")
        if self.conn.execute("SELECT COUNT(*) c FROM grading").fetchone()["c"] == 0:
            self.conn.executemany("INSERT INTO grading(min_mark,max_mark,grade,remark) VALUES(?,?,?,?)", DEFAULT_GRADES)
        for i, s in enumerate(LOWER_SUBJECTS):
            self.conn.execute("INSERT OR IGNORE INTO subjects(name,section,sort_order) VALUES(?,?,?)", (s, "LOWER PRIMARY", i))
        for i, s in enumerate(UPPER_SUBJECTS):
            self.conn.execute("INSERT OR IGNORE INTO subjects(name,section,sort_order) VALUES(?,?,?)", (s, "UPPER PRIMARY", i))
        for i, s in enumerate(NURSERY_SUBJECTS):
            self.conn.execute("INSERT OR IGNORE INTO subjects(name,section,sort_order) VALUES(?,?,?)", (s, "NURSERY", i))
        # Editable data imported from the supplied Excel workbooks.
        levels=[(1,"Admin","CLASS Teacher"),(2,"MTC","MTC Teacher"),(3,"SCI","SCI Teacher"),
                (4,"SST","SST Teacher"),(5,"RE","RE Teacher"),(6,"ENG","ENG Teacher"),(7,"ICT","ICT Teacher")]
        self.conn.executemany("INSERT OR IGNORE INTO user_levels(department_id,department,description) VALUES(?,?,?)",levels)


        # Repair legacy/imported Nursery learners whose SECTION was blank or wrong.
        for lr in self.conn.execute("SELECT id,class_name,section FROM learners").fetchall():
            fixed = section_for_class(lr["class_name"], lr["section"])
            if fixed != (str(lr["section"] or "").strip().upper()):
                self.conn.execute("UPDATE learners SET section=? WHERE id=?", (fixed, lr["id"]))
        self.conn.commit()

    def setting(self, key, default=""):
        r = self.conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return r["value"] if r else default

    def set_setting(self, key, value):
        self.conn.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, str(value)))
        self.conn.commit()

    def audit(self, user, action, details=""):
        self.conn.execute("INSERT INTO audit(username,action,details,created_at) VALUES(?,?,?,?)", (user, action, details, datetime.now().isoformat(timespec="seconds")))
        self.conn.commit()

    def backup(self):
        self.conn.commit()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        dest = BACKUP_DIR / f"canaan_primary_ndagga_{stamp}.db"
        # SQLite backup API safely copies live databases, including WAL state.
        bconn = sqlite3.connect(str(dest))
        self.conn.backup(bconn)
        bconn.close()
        return dest

    def close(self):
        try: self.conn.commit()
        finally: self.conn.close()


class Engine:
    def __init__(self, db): self.db = db

    def subjects(self, section, class_name=""):
        section = section_for_class(class_name, section)
        # Use the official curriculum lists directly.  The legacy subjects table
        # has a global UNIQUE(name) constraint, which otherwise makes shared names
        # such as ENGLISH/SCIENCE disappear from UPPER PRIMARY.
        if section == "NURSERY":
            return list(NURSERY_SUBJECTS)
        if section == "UPPER PRIMARY":
            return list(UPPER_SUBJECTS)
        return list(LOWER_SUBJECTS)

    def grade(self, mark):
        """Apply the exact grade and remark criteria supplied by the user."""
        if mark is None or mark == "": return "", "Missed Exam"
        try: m = float(mark)
        except (TypeError, ValueError): return "", ""
        if m < 0 or m > 100: return "", ""
        if m >= 90: return "D1", "Excellent"
        if m >= 80: return "D2", "V.Good"
        if m >= 70: return "C3", "Q.Good"
        if m >= 60: return "C4", "Average" if m < 61 else "Q.Good"
        if m >= 55: return "C5", "Average"
        if m >= 50: return "C6", "Average"
        if m >= 45: return "P7", "Aim Higher"
        if m >= 40: return "P8", "Aim Higher"
        return "F9", "Needs Improvement"

    def grade_number(self, mark):
        """modAggregates.bas: convert mark to grade number 1-9."""
        if mark is None or mark == "": return None
        try: m = float(mark)
        except (TypeError, ValueError): return None
        if m >= 90: return 1
        if m >= 80: return 2
        if m >= 70: return 3
        if m >= 60: return 4
        if m >= 55: return 5
        if m >= 50: return 6
        if m >= 45: return 7
        if m >= 40: return 8
        return 9

    def aggregate_for_grade(self, grade):
        """modTotalAggreagates.bas: D1=1 through F9=9."""
        mapping = {"D1":1, "D2":2, "C3":3, "C4":4, "C5":5,
                   "C6":6, "P7":7, "P8":8, "F9":9}
        if grade is None or str(grade).strip() == "": return None
        return mapping.get(str(grade).strip().upper())

    def total_aggregates(self, grades):
        vals = [self.aggregate_for_grade(g) for g in grades]
        vals = [v for v in vals if v is not None]
        return sum(vals) if vals else None

    def division(self, total_agg, eng_grade, math_grade):
        """modDivision.bas: division from total aggregate plus English/Math F9 rule."""
        if total_agg is None or total_agg == "": return None
        try: agg = float(total_agg)
        except (TypeError, ValueError): return None

        if 4 <= agg <= 12: div = 1
        elif 13 <= agg <= 24: div = 2
        elif 25 <= agg <= 32: div = 3
        elif 33 <= agg <= 34: div = 4
        elif 35 <= agg <= 36: div = 5
        else: return None

        try: eng = int(eng_grade) if eng_grade not in (None, "") else 0
        except (TypeError, ValueError): eng = 0
        try: math = int(math_grade) if math_grade not in (None, "") else 0
        except (TypeError, ValueError): math = 0

        if eng == 9 or math == 9:
            if div in (1, 2, 3): div += 1
            elif div == 4: div = 4
            elif div == 5: div = 5
        return "U" if div == 5 else str(div)

    def number_to_words(self, num):
        """modNumberToWords.bas equivalent."""
        if num is None or num == "": return ""
        try: n = int(num)
        except (TypeError, ValueError): return ""

        ones = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven",
                "Eight", "Nine", "Ten", "Eleven", "Twelve", "Thirteen",
                "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"]
        tens = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty",
                "Seventy", "Eighty", "Ninety"]

        if n == 0: return "Zero"

        def conv(x):
            out = []
            if x >= 1000000:
                out.append(conv(x // 1000000) + " Million"); x %= 1000000
            if x >= 1000:
                out.append(conv(x // 1000) + " Thousand"); x %= 1000
            if x >= 100:
                out.append(ones[x // 100] + " Hundred"); x %= 100
            if 0 < x < 20:
                out.append(ones[x])
            elif x >= 20:
                out.append(tens[x // 10] + ((" " + ones[x % 10]) if x % 10 else ""))
            return " ".join(out).strip()

        return ("Minus " if n < 0 else "") + conv(abs(n))

    def result_details(self, exam_id, learner_id):
        sc = self.scores(exam_id, learner_id)
        grades, remarks, grade_numbers = {}, {}, {}
        for subject, mark in sc.items():
            g, r = self.grade(mark)
            grades[subject] = g
            remarks[subject] = r if mark not in (None, "") else "Missed Exam"
            grade_numbers[subject] = self.grade_number(mark)

        total, avg, count = self.totals(sc)
        total_agg = self.total_aggregates(grades.values())
        division = self.division(
            total_agg,
            grade_numbers.get("ENGLISH"),
            grade_numbers.get("MATHEMATICS")
        )
        return {
            "scores": sc, "grades": grades, "remarks": remarks,
            "grade_numbers": grade_numbers, "total": total, "average": avg,
            "count": count, "total_aggregate": total_agg, "division": division
        }

    def scores(self, exam_id, learner_id):
        l = self.db.conn.execute("SELECT section FROM learners WHERE id=?", (learner_id,)).fetchone()
        out = {s: None for s in self.subjects(l["section"] if l else "LOWER PRIMARY")}
        for r in self.db.conn.execute("SELECT subject,mark FROM scores WHERE exam_id=? AND learner_id=?", (exam_id, learner_id)):
            out[r["subject"]] = r["mark"]
        return out

    def totals(self, scores):
        vals = [float(v) for v in scores.values() if v is not None and v != ""]
        if not vals: return None, None, 0
        return sum(vals), sum(vals) / len(vals), len(vals)

    def ranking(self, exam_id, learner_id):
        e = self.db.conn.execute("SELECT class_name FROM exams WHERE id=?", (exam_id,)).fetchone()
        if not e: return "", 0
        learners = self.db.conn.execute("SELECT id FROM learners WHERE active=1 AND class_name=?", (e["class_name"],)).fetchall()
        rows=[]
        for l in learners:
            total, avg, n = self.totals(self.scores(exam_id, l["id"]))
            if n: rows.append((l["id"], total))
        rows.sort(key=lambda x: x[1], reverse=True)
        pos = ""
        previous = None
        current_rank = 0
        for idx, (lid, total) in enumerate(rows, 1):
            if total != previous: current_rank = idx
            if lid == learner_id: pos = current_rank; break
            previous = total
        return pos, len(rows)

    def ordinal(self, n):
        if not n: return ""
        n=int(n); return f"{n}{'TH' if 10 < n % 100 < 14 else {1:'ST',2:'ND',3:'RD'}.get(n%10,'TH')}"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        # Open the application maximized on Windows.
        try:
            self.state("zoomed")
        except Exception:
            try:
                self.attributes("-zoomed", True)
            except Exception:
                pass
        self.db=DB(); self.engine=Engine(self.db); self.user=None; self.role=None; self.current_exam=None
        self.title(APP_NAME); self.geometry("1360x820"); self.minsize(1150,700)
        try: self.iconbitmap(str(ICON_PATH))
        except Exception: pass
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.style=ttk.Style(self); self.style.theme_use("clam")
        self.style.configure("Treeview", rowheight=27, font=("Segoe UI",10)); self.style.configure("Treeview.Heading", font=("Segoe UI",10,"bold"))
        self.login()

    def clear(self):
        for w in self.winfo_children(): w.destroy()

    def logo(self, parent, size=(330,90)):
        if not LOGO_PATH.exists(): return
        try:
            from PIL import Image, ImageTk
            im=Image.open(LOGO_PATH); im.thumbnail(size); img=ImageTk.PhotoImage(im); parent._logo=img; ttk.Label(parent,image=img).pack(pady=6)
        except Exception: pass

    def login(self):
        # Reference-inspired EMIS-style login layout.
        # The application's data, authentication, menus and all other screens
        # are untouched; this method changes the login presentation only.
        self.clear()
        self.configure(bg="white")

        # Reference screenshot proportions:
        # coloured panel ≈ 239/681 = 35.1% of the screen width.
        TEAL = "#00566D"
        BUTTON = "#2498BD"
        WHITE = "#FFFFFF"
        LABEL = "#DCE8EC"
        PLACEHOLDER = "#B8C7CC"
        BORDER = "#D6E0E4"

        left = tk.Frame(
            self, bg=TEAL, bd=0, highlightthickness=0
        )
        left.place(relx=0, rely=0, relwidth=0.351, relheight=1)

        right = tk.Frame(
            self, bg="white", bd=0, highlightthickness=0
        )
        right.place(relx=0.351, rely=0, relwidth=0.649, relheight=1)

        # Small square information button in the same top-right position
        # as the reference image.
        info = tk.Label(
            left, text="ⓘ", font=("Arial", 9),
            bg=WHITE, fg="#4B4B4B",
            width=2, height=1, bd=0, cursor="hand2"
        )
        info.place(relx=0.865, rely=0.025, anchor="ne")

        # The reference places the logo/login block in the lower-middle
        # portion of the coloured panel rather than vertically centering it.
        content = tk.Frame(
            left, bg=TEAL, bd=0, highlightthickness=0
        )
        content.place(
            relx=0.5, rely=0.505, anchor="center", relwidth=0.82
        )

        # Existing school logo is preserved.
        if LOGO_PATH.exists():
            try:
                from PIL import Image, ImageTk
                im = Image.open(LOGO_PATH).convert("RGBA")
                im.thumbnail((215, 68), Image.LANCZOS)
                img = ImageTk.PhotoImage(im)
                content._login_logo = img
                tk.Label(
                    content, image=img, bg=TEAL,
                    bd=0, highlightthickness=0
                ).pack(anchor="w", pady=(0, 18))
            except Exception:
                pass

        # Existing application content is preserved, but scaled to the
        # compact typography of the reference screen.
        tk.Label(
            content, text=APP_NAME,
            font=("Segoe UI", 8, "bold"),
            bg=TEAL, fg=WHITE,
            anchor="w", justify="left"
        ).pack(fill="x", pady=(0, 2))

        tk.Label(
            content, text=MOTTO_DEFAULT,
            font=("Segoe UI", 7),
            bg=TEAL, fg=LABEL,
            anchor="w"
        ).pack(fill="x", pady=(0, 15))

        form = tk.Frame(
            content, bg=TEAL, bd=0, highlightthickness=0
        )
        form.pack(fill="x")

        tk.Label(
            form, text="USERNAME",
            font=("Segoe UI", 7),
            bg=TEAL, fg=WHITE,
            anchor="w"
        ).pack(fill="x", pady=(0, 5))

        u = tk.Entry(
            form,
            font=("Segoe UI", 8),
            bg=WHITE, fg="#333333",
            relief="flat", bd=0,
            highlightthickness=1,
            highlightbackground=BORDER,
            highlightcolor=BUTTON,
            insertbackground="#333333"
        )
        u.pack(fill="x", ipady=6, pady=(0, 13))

        tk.Label(
            form, text="PASSWORD",
            font=("Segoe UI", 7),
            bg=TEAL, fg=WHITE,
            anchor="w"
        ).pack(fill="x", pady=(0, 5))

        password_row = tk.Frame(
            form, bg=WHITE,
            bd=0, highlightthickness=1,
            highlightbackground=BORDER
        )
        password_row.pack(fill="x", pady=(0, 14))

        p = tk.Entry(
            password_row,
            font=("Segoe UI", 8),
            bg=WHITE, fg="#333333",
            relief="flat", bd=0,
            show="*",
            insertbackground="#333333"
        )
        p.pack(
            side="left", fill="x", expand=True,
            ipady=6, padx=(7, 1)
        )

        show_password = tk.BooleanVar(value=False)

        def toggle_password():
            p.configure(show="" if show_password.get() else "*")

        eye = tk.Checkbutton(
            password_row,
            text="◉",
            variable=show_password,
            command=toggle_password,
            indicatoron=False,
            font=("Arial", 7),
            bg=WHITE, fg="#8A9AA0",
            activebackground=WHITE,
            activeforeground=TEAL,
            relief="flat", bd=0,
            padx=5, cursor="hand2"
        )
        eye.pack(side="right", padx=1)

        def go(event=None):
            r = self.db.conn.execute(
                "SELECT * FROM users WHERE username=? AND active=1",
                (u.get().strip(),)
            ).fetchone()
            if r and verify_password(p.get(), r["password_hash"]):
                self.user = r["username"]
                self.role = r["role"]
                self.user_assigned_class = (
                    str(r["assigned_class"] or "").strip().upper()
                    if "assigned_class" in r.keys() else ""
                )
                self.db.audit(self.user, "LOGIN")
                self.main()
            else:
                messagebox.showerror(
                    "LOGIN FAILED",
                    "INVALID USERNAME OR PASSWORD."
                )

        sign_in = tk.Button(
            content,
            text="LOGIN",
            command=go,
            font=("Segoe UI", 8, "bold"),
            bg=BUTTON, fg=WHITE,
            activebackground="#2188AA",
            activeforeground=WHITE,
            relief="flat", bd=0,
            cursor="hand2",
            padx=5, pady=6
        )
        sign_in.pack(fill="x", pady=(0, 16))

        # Existing developer/contact information is preserved.
        tk.Label(
            content,
            text=(
                "Developed by Nsubuga Muzafalu\n"
                "Tel. 0770633371 / 0754085853\n"
                "Email: dactaali.muzafalunsubuga@gmail.com"
            ),
            font=("Segoe UI", 6),
            bg=TEAL, fg=LABEL,
            justify="left", anchor="w"
        ).pack(fill="x", pady=(0, 2))

        u.focus_set()
        p.bind("<Return>", go)
        u.bind("<Return>", go)

    def main(self):
        # EMIS-style dashboard shell: fixed dark-blue sidebar + top header +
        # the existing application pages in the main content area.
        # No application/database content is removed or rewritten.
        self.clear()
        self.configure(bg="#F3F5F7")

        self.selected_class = tk.StringVar(value="")
        self._sidebar_buttons = {}
        self._tab_frames = {}
        self._tab_titles = []
        self._sidebar_expanded = True

        self.header()
        self._build_sidebar()

        # Main content area to the right of the sidebar.
        self.content_area = tk.Frame(
            self,
            bg="#F3F5F7",
            bd=0,
            highlightthickness=0
        )
        self.content_area.pack(
            side="left", fill="both", expand=True
        )

        # Remove the native Notebook tab strip. The sidebar is the only
        # navigation surface, while the existing page frames remain intact.
        try:
            style = ttk.Style(self)
            style.layout("Sidebar.TNotebook.Tab", [])
        except Exception:
            pass

        # Main content area. Existing add_tab() pages are placed here.
        self.nb = ttk.Notebook(
            self.content_area,
            style="Sidebar.TNotebook"
        )
        self.nb.pack(fill="both", expand=True, padx=(10, 12), pady=(10, 8))

        # Hide the normal notebook tabs: navigation is now performed from
        # the left sidebar exactly as requested.
        try:
            self.nb.configure(height=1)
        except Exception:
            pass

        self.dashboard_tab()
        self.exam_tab()
        self.learners_tab()
        self.marks_tab()
        self.comments_tab()
        self.reports_tab()
        self.grading_tab()
        self.assignment_tab()
        self.initials_tab()
        self.user_levels_tab()
        self.settings_tab()
        self.users_tab()
        self.help_tab()

        self.status = tk.StringVar(value=f"DATABASE: {DB_PATH}")
        ttk.Label(
            self,
            textvariable=self.status,
            anchor="w",
            padding=(8, 2)
        ).pack(fill="x", side="bottom")

        # Start on Dashboard.
        if self._tab_titles:
            self._select_sidebar_tab(self._tab_titles[0])

        self.refresh_all()

        # Keep learner-dependent screens synchronized while the user remains logged in.
        self._learner_sync_signature = self._learner_data_signature()
        self.after(1200, self._auto_sync_learner_data)

    def _build_sidebar(self):
        sidebar = tk.Frame(
            self,
            bg="#062F52",
            bd=0,
            highlightthickness=0,
            width=235
        )
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)
        self.sidebar = sidebar

        # Header/brand area inside the sidebar.
        brand = tk.Frame(sidebar, bg="#062F52", height=58)
        brand.pack(fill="x")
        brand.pack_propagate(False)

        menu_icon = tk.Label(
            brand, text="☰",
            font=("Segoe UI Symbol", 15),
            bg="#062F52", fg="#DCE8F0",
            cursor="hand2"
        )
        menu_icon.pack(side="left", padx=(15, 9))
        menu_icon.bind("<Button-1>", lambda e: self._toggle_sidebar())

        if LOGO_PATH.exists():
            try:
                from PIL import Image, ImageTk
                im = Image.open(LOGO_PATH).convert("RGBA")
                im.thumbnail((115, 38), Image.LANCZOS)
                self.sidebar_logo_img = ImageTk.PhotoImage(im)
                tk.Label(
                    brand, image=self.sidebar_logo_img,
                    bg="#062F52", bd=0
                ).pack(side="left", padx=(0, 5))
            except Exception:
                tk.Label(
                    brand, text=APP_NAME,
                    font=("Segoe UI", 9, "bold"),
                    bg="#062F52", fg="white"
                ).pack(side="left")

        # Scrollable navigation area so every existing application page
        # remains reachable on small screens.
        nav_host = tk.Frame(sidebar, bg="#062F52", bd=0)
        nav_host.pack(fill="both", expand=True)

        canvas = tk.Canvas(
            nav_host, bg="#062F52", bd=0,
            highlightthickness=0, relief="flat"
        )
        scroll = ttk.Scrollbar(
            nav_host, orient="vertical",
            command=canvas.yview
        )
        nav = tk.Frame(canvas, bg="#062F52", bd=0)
        self.sidebar_nav = nav

        nav_window = canvas.create_window(
            (0, 0), window=nav, anchor="nw"
        )
        canvas.configure(yscrollcommand=scroll.set)

        canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        def configure_nav(event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
            try:
                canvas.itemconfigure(nav_window, width=canvas.winfo_width())
            except Exception:
                pass

        nav.bind("<Configure>", configure_nav)
        canvas.bind("<Configure>", configure_nav)

        # Navigation uses the application's EXISTING tabs. The labels are
        # organized like the supplied EMIS screenshot without changing any
        # underlying page content.
        sections = [
            ("MAIN MENU", [
                ("▦", "DASHBOARD"),
                ("↗", "EXAM SETUP"),
            ]),
            ("MANAGE EMIS DATA", [
                ("⚙", "LEARNERS"),
                ("↗", "BULK PROMOTION"),
                ("▤", "MARKS ENTRY"),
                ("♧", "COMMENTS & ATTENDANCE"),
                ("▣", "REPORT CARDS"),
            ]),
            ("ACADEMIC", [
                ("★", "GRADING"),
                ("♙", "SUBJECT TEACHERS"),
                ("✓", "TEACHER INITIALS"),
            ]),
            ("ADMINISTRATION", [
                ("▤", "USER LEVELS"),
                ("⚙", "SETTINGS"),
                ("♙", "USERS"),
            ]),
            ("HELP-CENTER", [
                ("?", "HELP"),
            ]),
        ]

        for section_title, items in sections:
            tk.Label(
                nav, text=section_title,
                font=("Segoe UI", 7, "bold"),
                bg="#062F52", fg="#86A8BC",
                anchor="w"
            ).pack(fill="x", padx=16, pady=(15, 6))

            for icon, title in items:
                self._make_sidebar_button(nav, icon, title)

    def _make_sidebar_button(self, parent, icon, title):
        btn = tk.Button(
            parent,
            text=f"  {icon}   {title}",
            command=lambda t=title: self._select_sidebar_tab(t),
            font=("Segoe UI", 9),
            bg="#062F52",
            fg="#DCE8F0",
            activebackground="#0A426B",
            activeforeground="white",
            relief="flat",
            bd=0,
            highlightthickness=0,
            anchor="w",
            padx=8,
            pady=8,
            cursor="hand2"
        )
        btn.pack(fill="x", padx=7, pady=1)
        self._sidebar_buttons[title] = btn
        return btn

    def _select_sidebar_tab(self, title):
        # BULK PROMOTION is a sidebar action rather than a Notebook page.
        if title == "BULK PROMOTION":
            self.bulk_promotion()
            return

        frame = self._tab_frames.get(title)
        if frame is None:
            return

        try:
            self.nb.select(frame)
        except Exception:
            pass

        for name, btn in self._sidebar_buttons.items():
            if name == title:
                btn.configure(
                    bg="#0C7892",
                    fg="white",
                    font=("Segoe UI", 9, "bold")
                )
            else:
                btn.configure(
                    bg="#062F52",
                    fg="#DCE8F0",
                    font=("Segoe UI", 9)
                )

    def _toggle_sidebar(self):
        if not hasattr(self, "sidebar"):
            return
        if self._sidebar_expanded:
            self.sidebar.configure(width=62)
            for title, btn in self._sidebar_buttons.items():
                # Keep only the icon portion when collapsed.
                original = btn.cget("text")
                parts = original.strip().split()
                icon = parts[0] if parts else "•"
                btn.configure(
                    text=f" {icon} ",
                    anchor="center",
                    padx=2
                )
            self._sidebar_expanded = False
        else:
            self.sidebar.configure(width=235)
            for title, btn in self._sidebar_buttons.items():
                # Restore full navigation labels.
                icon_map = {
                    "DASHBOARD":"▦", "EXAM SETUP":"↗",
                    "LEARNERS":"⚙", "BULK PROMOTION":"↗", "MARKS ENTRY":"▤",
                    "COMMENTS & ATTENDANCE":"♧", "REPORT CARDS":"▣",
                    "GRADING":"★", "SUBJECT TEACHERS":"♙",
                    "TEACHER INITIALS":"✓", "USER LEVELS":"▤",
                    "SETTINGS":"⚙", "USERS":"♙", "HELP":"?"
                }
                btn.configure(
                    text=f"  {icon_map.get(title, '•')}   {title}",
                    anchor="w",
                    padx=8
                )
            self._sidebar_expanded = True

    def header(self):
        top = tk.Frame(
            self,
            bg="#DCE5F1",
            height=58,
            bd=0,
            highlightthickness=0
        )
        top.pack(fill="x", side="top")
        top.pack_propagate(False)

        # Hamburger/menu indicator at the far left of the top bar.
        tk.Label(
            top, text="☰",
            font=("Segoe UI Symbol", 15),
            bg="#DCE5F1", fg="#3F5568"
        ).pack(side="left", padx=(14, 8))

        if LOGO_PATH.exists():
            try:
                from PIL import Image, ImageTk
                im = Image.open(LOGO_PATH).convert("RGBA")
                im.thumbnail((118, 38), Image.LANCZOS)
                self.header_img = ImageTk.PhotoImage(im)
                tk.Label(
                    top, image=self.header_img,
                    bg="#DCE5F1", bd=0
                ).pack(side="left", padx=(0, 8))
            except Exception:
                pass

        tk.Label(
            top,
            text=APP_NAME,
            font=("Segoe UI", 12, "bold"),
            bg="#DCE5F1",
            fg="#17384E"
        ).pack(side="left")

        # Keep the existing user/session information and controls.
        tk.Button(
            top,
            text="LOG OUT",
            command=self.logout,
            font=("Segoe UI", 8, "bold"),
            bg="#DCE5F1", fg="#385266",
            activebackground="#C9D6E5",
            relief="flat", bd=0, cursor="hand2"
        ).pack(side="right", padx=(4, 12))

        tk.Button(
            top,
            text="BACKUP NOW",
            command=self.do_backup,
            font=("Segoe UI", 8, "bold"),
            bg="#0B8FA8", fg="white",
            activebackground="#087B90",
            relief="flat", bd=0,
            padx=12, pady=5, cursor="hand2"
        ).pack(side="right", padx=5)

        account = tk.Frame(top, bg="#DCE5F1")
        account.pack(side="right", padx=8)

        tk.Label(
            account,
            text="USER ACCOUNT",
            font=("Segoe UI", 6),
            bg="#DCE5F1", fg="#657786"
        ).pack(anchor="e")

        tk.Label(
            account,
            text=f"{self.user}  |  {self.role}",
            font=("Segoe UI", 8, "bold"),
            bg="#DCE5F1", fg="#304A5C"
        ).pack(anchor="e")

    def add_tab(self,title):
        # Existing pages still use ttk.Notebook internally; the notebook's
        # native tab strip is simply hidden by the sidebar navigation.
        f=ttk.Frame(self.nb,padding=10)
        self.nb.add(f,text=title)
        self._tab_frames[title] = f
        self._tab_titles.append(title)
        return f

    def _open_fullpage(self, title):
        """Open a form or preview as a full-page screen inside the app."""
        if not hasattr(self, "nb"):
            return ttk.Frame(self)
        frame = ttk.Frame(self.nb, padding=12)
        self.nb.add(frame, text=title)
        try:
            self.nb.select(frame)
        except Exception:
            pass
        return frame

    def refresh_all(self):
        """Refresh every live view from the current database without re-login."""
        for fn in (getattr(self,"refresh_dashboard",None),getattr(self,"refresh_exams",None),getattr(self,"refresh_learners",None),getattr(self,"refresh_marks_exam",None),getattr(self,"refresh_comment_exam",None),getattr(self,"refresh_report_exam",None),getattr(self,"refresh_users",None),getattr(self,"refresh_assignments",None),getattr(self,"refresh_initials",None),getattr(self,"refresh_levels",None)):
            if fn:
                try: fn()
                except Exception: pass
        # Combo boxes are widgets rather than database views, so update them explicitly.
        for cb_name, var_name in (("mark_exam_cb","mark_exam_var"),("comment_exam_cb","comment_exam_var"),("report_exam_cb","report_exam_var")):
            cb=getattr(self,cb_name,None); var=getattr(self,var_name,None)
            if cb is not None and var is not None:
                try: self.refresh_exam_combo_values(cb,var)
                except Exception: pass

    def _learner_data_signature(self):
        """Return a cheap signature of learner records for automatic live synchronization."""
        try:
            rows=self.db.conn.execute(
                "SELECT id,learner_no,name,class_name,section,gender,photo,active FROM learners ORDER BY id"
            ).fetchall()
            return tuple(tuple(r[k] for k in ("id","learner_no","name","class_name","section","gender","photo","active")) for r in rows)
        except Exception:
            return None

    def _sync_learner_dependent_views(self):
        """Immediately propagate learner changes to all screens that depend on learners."""
        # Keep the logged-in session; only rebuild the visible data.
        for fn_name in ("refresh_learners","refresh_marks_exam","refresh_comment_exam","refresh_report_exam","refresh_dashboard"):
            fn=getattr(self,fn_name,None)
            if fn:
                try: fn()
                except Exception: pass
        for cb_name, var_name in (("mark_exam_cb","mark_exam_var"),("comment_exam_cb","comment_exam_var"),("report_exam_cb","report_exam_var")):
            cb=getattr(self,cb_name,None); var=getattr(self,var_name,None)
            if cb is not None and var is not None:
                try: self.refresh_exam_combo_values(cb,var)
                except Exception: pass

    def _auto_sync_learner_data(self):
        """Poll for learner changes so edits/imports become visible without logout/login."""
        try:
            current=self._learner_data_signature()
            previous=getattr(self,"_learner_sync_signature",None)
            if previous is not None and current != previous:
                self._sync_learner_dependent_views()
            self._learner_sync_signature=current
        except Exception:
            pass
        try:
            self.after(1200, self._auto_sync_learner_data)
        except Exception:
            pass

    def dashboard_tab(self):
        f=self.add_tab("DASHBOARD"); self.dashboard=f
        cards=ttk.Frame(f); cards.pack(fill="x")
        self.dvars={}
        for i,(key,label) in enumerate([("learners","LEARNERS"),("exams","EXAM SETS"),("scores","MARKS ENTERED"),("reports","REPORT CARDS")]):
            c=ttk.LabelFrame(cards,text=label,padding=18); c.grid(row=0,column=i,padx=6,sticky="nsew"); cards.columnconfigure(i,weight=1)
            v=tk.StringVar(value="0"); self.dvars[key]=v; ttk.Label(c,textvariable=v,font=("Segoe UI",24,"bold")).pack()
        self.recent=ttk.Treeview(f,columns=("date","exam","class","term"),show="headings",height=10)
        for c,h in zip(("date","exam","class","term"),("CREATED","EXAM SET","CLASS","TERM")): self.recent.heading(c,text=h); self.recent.column(c,width=180)
        self.recent.pack(fill="both",expand=True,pady=10)

    def refresh_dashboard(self):
        if not hasattr(self,"dvars"): return
        cls=self.active_class_filter()
        if cls:
            self.dvars["learners"].set(self.db.conn.execute("SELECT COUNT(*) c FROM learners WHERE active=1 AND class_name=?",(cls,)).fetchone()["c"])
        else:
            self.dvars["learners"].set(self.db.conn.execute("SELECT COUNT(*) c FROM learners WHERE active=1").fetchone()["c"])
        self.dvars["exams"].set(self.db.conn.execute("SELECT COUNT(*) c FROM exams").fetchone()["c"])
        if cls:
            self.dvars["scores"].set(self.db.conn.execute("SELECT COUNT(*) c FROM scores s JOIN learners l ON l.id=s.learner_id WHERE s.mark IS NOT NULL AND l.active=1 AND l.class_name=?",(cls,)).fetchone()["c"])
        else:
            self.dvars["scores"].set(self.db.conn.execute("SELECT COUNT(*) c FROM scores WHERE mark IS NOT NULL").fetchone()["c"])
        self.dvars["reports"].set(len(list(REPORT_DIR.glob("*.pdf"))))
        for x in self.recent.get_children(): self.recent.delete(x)
        for r in self.db.conn.execute("SELECT created_at,exam_set,class_name,term FROM exams ORDER BY id DESC LIMIT 10"):
            self.recent.insert("","end",values=(r["created_at"],r["exam_set"],r["class_name"],r["term"]))

    def exam_tab(self):
        f=self.add_tab("EXAM SETUP"); self.exam_frame=f
        form=ttk.LabelFrame(f,text="CREATE / EDIT EXAM SET",padding=12); form.pack(fill="x")
        self.exam_vars={k:tk.StringVar() for k in ["set","type","class","term","year","teacher","head"]}
        self.selected_class=tk.StringVar(value="")
        fields=[("set","EXAM SET"),("type","EXAM TYPE"),("class","CLASS"),("term","TERM"),("year","ACADEMIC YEAR"),("teacher","CLASS TEACHER"),("head","HEADTEACHER")]
        for i,(k,l) in enumerate(fields):
            ttk.Label(form,text=l).grid(row=i//4*2,column=i%4,padx=6,pady=4,sticky="w")
            if k=="type": w=ttk.Combobox(form,textvariable=self.exam_vars[k],values=["INTERNAL SET","EXTERNAL SET","MOCK"],state="readonly",width=21)
            elif k=="set": w=ttk.Combobox(form,textvariable=self.exam_vars[k],values=["MID TERM","END OF TERM","TEST"],state="readonly",width=21)
            elif k=="term": w=ttk.Combobox(form,textvariable=self.exam_vars[k],values=["ONE","TWO","THREE"],state="readonly",width=21)
            elif k=="class":
                 w=ttk.Combobox(form,textvariable=self.exam_vars[k],values=EXAM_CLASSES,state="readonly",width=21)
                 w.bind("<<ComboboxSelected>>",lambda e:self.class_selected())
            elif k=="year": w=ttk.Combobox(form,textvariable=self.exam_vars[k],values=[str(y) for y in range(1990,2046)],state="readonly",width=21)
            else: w=ttk.Entry(form,textvariable=self.exam_vars[k],width=23)
            w.grid(row=i//4*2+1,column=i%4,padx=6,pady=4,sticky="ew")
        ttk.Button(form,text="CREATE EXAM",command=self.create_exam).grid(row=4,column=0,pady=10,sticky="ew")
        ttk.Button(form,text="USE SELECTED",command=self.use_selected_exam).grid(row=4,column=1,pady=10,sticky="ew")
        ttk.Button(form,text="EDIT SELECTED",command=self.edit_selected_exam).grid(row=4,column=2,pady=10,sticky="ew")
        ttk.Button(form,text="DELETE SELECTED",command=self.delete_exam).grid(row=4,column=3,pady=10,sticky="ew")
        ttk.Button(form,text="IMPORT EXAM CATEGORY EXCEL",command=self.import_exam_category).grid(row=5,column=0,columnspan=4,pady=10,sticky="ew")
        self.exam_tree=ttk.Treeview(f,columns=("id","set","type","class","term","year","teacher","status"),show="headings")
        heads=[("id","ID",50),("set","EXAM SET",240),("type","TYPE",130),("class","CLASS",110),("term","TERM",70),("year","YEAR",80),("teacher","CLASS TEACHER",150),("status","STATUS",80)]
        for c,h,w in heads:self.exam_tree.heading(c,text=h);self.exam_tree.column(c,width=w)
        self.exam_tree.pack(fill="both",expand=True,pady=10); self.exam_tree.bind("<<TreeviewSelect>>",self.exam_selected)

    def class_selected(self, refresh=True):
        """Apply the class selected in EXAM SETUP as the global learner filter."""
        cls=self.exam_vars["class"].get().strip().upper()
        scoped=self.user_class_scope()
        if scoped and cls and cls != scoped:
            messagebox.showwarning("ACCESS RESTRICTED", f"YOUR LOGIN IS RESTRICTED TO {scoped}.")
            self.exam_vars["class"].set(scoped)
            cls=scoped
        self.selected_class.set(cls)
        # A previously selected exam from another class must not leak learners into other tabs.
        if self.current_exam:
            r=self.db.conn.execute("SELECT class_name FROM exams WHERE id=?",(self.current_exam,)).fetchone()
            if not r or str(r["class_name"]).strip().upper()!=cls:
                self.current_exam=None
        if refresh:
            self.refresh_all()

    def user_class_scope(self):
        """Return the class this logged-in user is allowed to see."""
        if str(getattr(self, "role", "")).upper() == "ADMIN":
            return ""
        cls=str(getattr(self, "user_assigned_class", "") or "").strip().upper()
        if cls in EXAM_CLASSES:
            return cls
        username=str(getattr(self, "user", "") or "").strip().upper()
        return username if username in EXAM_CLASSES else ""

    def active_class_filter(self):
        scoped=self.user_class_scope()
        if scoped:
            return scoped
        return self.selected_class.get().strip().upper() if hasattr(self,"selected_class") else ""

    def create_exam(self):
        v=self.exam_vars
        if not v["set"].get().strip() or not v["class"].get().strip() or not v["term"].get().strip() or not v["year"].get().strip():
            messagebox.showwarning("MISSING INFORMATION","ENTER EXAM SET, CLASS, TERM AND ACADEMIC YEAR."); return
        if v["type"].get().strip() not in ["INTERNAL SET", "EXTERNAL SET", "MOCK"]:
            messagebox.showwarning("INVALID EXAM TYPE","SELECT INTERNAL SET, EXTERNAL SET OR MOCK."); return
        if v["set"].get().strip() not in ["MID TERM", "END OF TERM", "TEST"]:
            messagebox.showwarning("INVALID EXAM SET","SELECT MID TERM, END OF TERM OR TEST."); return
        if v["term"].get().strip() not in ["ONE", "TWO", "THREE"]:
            messagebox.showwarning("INVALID TERM","SELECT ONE, TWO OR THREE."); return
        if v["year"].get().strip() not in [str(y) for y in range(1990,2046)]:
            messagebox.showwarning("INVALID ACADEMIC YEAR","SELECT AN ACADEMIC YEAR FROM 1990 TO 2045."); return
        if v["class"].get().strip() not in EXAM_CLASSES:
            messagebox.showwarning("INVALID CLASS","SELECT THE CLASS FROM THE CLASS DROPDOWN LIST."); return
        self.db.conn.execute("INSERT INTO exams(exam_set,exam_type,class_name,term,academic_year,class_teacher,headteacher,created_at) VALUES(?,?,?,?,?,?,?,?)",(v["set"].get().strip(),v["type"].get().strip() or "INTERNAL",v["class"].get().strip(),v["term"].get().strip(),v["year"].get().strip(),v["teacher"].get().strip(),v["head"].get().strip(),datetime.now().isoformat(timespec="seconds")))
        self.db.conn.commit(); self.db.audit(self.user,"CREATE EXAM",v["set"].get()); self.refresh_exams(); messagebox.showinfo("SAVED","EXAM SET CREATED.")

    def refresh_exams(self):
        if not hasattr(self,"exam_tree"): return
        for x in self.exam_tree.get_children(): self.exam_tree.delete(x)
        cls=self.active_class_filter()
        rows=self.db.conn.execute("SELECT * FROM exams WHERE class_name=? ORDER BY id DESC",(cls,)).fetchall() if cls else self.db.conn.execute("SELECT * FROM exams ORDER BY id DESC").fetchall()
        for r in rows:
            self.exam_tree.insert("","end",iid=str(r["id"]),values=(r["id"],r["exam_set"],r["exam_type"],r["class_name"],r["term"],r["academic_year"],r["class_teacher"],r["status"]))

    def exam_selected(self,event=None):
        """Make the clicked exam row the active/current exam immediately."""
        sel=self.exam_tree.selection()
        if not sel:return
        try:eid=int(sel[0])
        except Exception:return
        r=self.db.conn.execute("SELECT * FROM exams WHERE id=?",(eid,)).fetchone()
        if not r:return

        # Keep the clicked exam visibly highlighted and focused.
        self.exam_tree.selection_set(str(eid))
        self.exam_tree.focus(str(eid))
        self.exam_tree.see(str(eid))

        vals={"set":r["exam_set"],"type":r["exam_type"],"class":r["class_name"],"term":r["term"],"year":r["academic_year"],"teacher":r["class_teacher"],"head":r["headteacher"]}
        for k,v in vals.items():self.exam_vars[k].set(v)

        # Apply the class filter first; set current_exam afterwards so the
        # class filter cannot clear the exam just clicked.
        self.class_selected(refresh=False)
        self.current_exam=eid
        self.refresh_all()

    def edit_selected_exam(self):
        sel=self.exam_tree.selection()
        if not sel:
            messagebox.showinfo("SELECT EXAM","SELECT AN EXAM SET FIRST."); return
        eid=int(sel[0]); v=self.exam_vars
        scoped=self.user_class_scope()
        cls=v["class"].get().strip().upper()
        if scoped and cls!=scoped:
            messagebox.showwarning("ACCESS RESTRICTED",f"YOUR LOGIN IS RESTRICTED TO {scoped}."); return
        if not v["set"].get().strip() or not cls or not v["term"].get().strip() or not v["year"].get().strip():
            messagebox.showwarning("MISSING INFORMATION","ENTER EXAM SET, CLASS, TERM AND ACADEMIC YEAR."); return
        if v["type"].get().strip() not in ["INTERNAL SET","EXTERNAL SET","MOCK"] or v["set"].get().strip() not in ["MID TERM","END OF TERM","TEST"] or v["term"].get().strip() not in ["ONE","TWO","THREE"]:
            messagebox.showwarning("INVALID EXAM","CHECK EXAM TYPE, EXAM SET AND TERM."); return
        self.db.conn.execute("UPDATE exams SET exam_set=?,exam_type=?,class_name=?,term=?,academic_year=?,class_teacher=?,headteacher=? WHERE id=?",(v["set"].get().strip(),v["type"].get().strip(),cls,v["term"].get().strip(),v["year"].get().strip(),v["teacher"].get().strip(),v["head"].get().strip(),eid))
        self.db.conn.commit(); self.db.audit(self.user,"EDIT EXAM",str(eid)); self.current_exam=eid
        self.refresh_exams()
        if self.exam_tree.exists(str(eid)):
            self.exam_tree.selection_set(str(eid)); self.exam_tree.focus(str(eid)); self.exam_tree.see(str(eid))
        self.refresh_all(); messagebox.showinfo("UPDATED","EXAM SET UPDATED.")

    def use_selected_exam(self):
        sel=self.exam_tree.selection()
        if not sel: messagebox.showinfo("SELECT EXAM","SELECT AN EXAM SET FIRST.");return
        self.current_exam=int(sel[0]); self.refresh_all(); messagebox.showinfo("EXAM SELECTED",f"CURRENT EXAM: {self.db.conn.execute('SELECT exam_set FROM exams WHERE id=?',(self.current_exam,)).fetchone()['exam_set']}")

    def delete_exam(self):
        sel=self.exam_tree.selection()
        if not sel:return
        if not messagebox.askyesno("CONFIRM","DELETE SELECTED EXAM AND ITS MARKS/COMMENTS?"):return
        eid=int(sel[0]); self.db.conn.execute("DELETE FROM scores WHERE exam_id=?",(eid,));self.db.conn.execute("DELETE FROM comments WHERE exam_id=?",(eid,));self.db.conn.execute("DELETE FROM attendance WHERE exam_id=?",(eid,));self.db.conn.execute("DELETE FROM exams WHERE id=?",(eid,));self.db.conn.commit();self.db.audit(self.user,"DELETE EXAM",str(eid));self.current_exam=None;self.refresh_all()

    def import_exam_category(self):
        path=filedialog.askopenfilename(filetypes=[("Excel workbook","*.xlsx"),("CSV","*.csv"),("All files","*.*")])
        if not path:return
        try:
            ext=Path(path).suffix.lower()
            if ext==".csv":
                import csv
                with open(path,newline="",encoding="utf-8-sig") as f: rows=list(csv.reader(f))
            elif ext==".xlsx": rows=_xlsx_read(path)
            else: raise ValueError("UNSUPPORTED FILE TYPE. USE .XLSX OR .CSV.")
            if not rows: raise ValueError("EMPTY FILE")
            hdr=[str(x or "").strip().upper() for x in rows[0]]
            idx={h:i for i,h in enumerate(hdr)}
            for row in rows[1:]:
                def val(k): return row[idx[k]] if k in idx and idx[k]<len(row) else ""
                self.exam_vars["set"].set(str(val("SET") or ""));self.exam_vars["type"].set(str(val("EXAM TYPE") or "INTERNAL"));self.exam_vars["class"].set(str(val("CLASS") or ""));self.exam_vars["term"].set(str(val("TERM") or ""));self.exam_vars["year"].set(str(val("YEAR") or "2026"))
                self.create_exam();break
        except Exception as ex:messagebox.showerror("IMPORT ERROR",_excel_error_message(ex))

    def learners_tab(self):
        f=self.add_tab("LEARNERS"); self.learners_frame=f
        bar=ttk.Frame(f);bar.pack(fill="x")
        ttk.Button(bar,text="ADD LEARNER",command=self.add_learner).pack(side="left",padx=3);ttk.Button(bar,text="EDIT SELECTED",command=self.edit_learner).pack(side="left",padx=3);ttk.Button(bar,text="IMPORT LEARNERS / MARKS",command=self.import_learners).pack(side="left",padx=3);ttk.Button(bar,text="EXPORT EXCEL",command=self.export_learners).pack(side="left",padx=3);ttk.Button(bar,text="DEACTIVATE",command=self.deactivate_learner).pack(side="left",padx=3);ttk.Button(bar,text="REACTIVATE",command=self.reactivate_learner).pack(side="left",padx=3);
        self.learner_search=tk.StringVar();ttk.Label(bar,text="SEARCH:").pack(side="left",padx=(20,4));ttk.Entry(bar,textvariable=self.learner_search,width=25).pack(side="left");ttk.Button(bar,text="SEARCH",command=self.refresh_learners).pack(side="left",padx=3)
        self.learner_tree=ttk.Treeview(f,columns=("no","name","class","section","gender","active"),show="headings")
        for c,h,w in [("no","NO.",100),("name","NAME",330),("class","CLASS",120),("section","SECTION",160),("gender","GENDER",90),("active","ACTIVE",80)]:self.learner_tree.heading(c,text=h);self.learner_tree.column(c,width=w)
        self.learner_tree.pack(fill="both",expand=True,pady=10);self.learner_tree.bind("<Double-1>",lambda e:self.edit_learner())

    def next_learner_no(self):
        n=int(self.db.setting("next_learner_no","1")); used=self.db.conn.execute("SELECT learner_no FROM learners ORDER BY learner_no").fetchall(); taken={r["learner_no"] for r in used}
        while n in taken:n+=1
        return n

    def learner_form(self,row=None):
        win=self._open_fullpage("EDIT LEARNER" if row else "ADD LEARNER")
        vars={k:tk.StringVar(value=str(row[k]) if row and row[k] is not None else "") for k in ["name","class_name","section","gender","photo"]}
        if row and not vars["section"].get().strip(): vars["section"].set(section_for_class(row["class_name"], ""))
        ttk.Label(win,text="LEARNER NUMBER").pack(anchor="w",padx=20,pady=(20,2));no=ttk.Entry(win,width=20);no.insert(0,display_index_no(row["learner_no"], row["class_name"]) if row else display_index_no(self.next_learner_no(), vars["class_name"].get() if "vars" in locals() else ""));no.configure(state="readonly");no.pack(anchor="w",padx=20)
        for k,l in [("name","NAME"),("class_name","CLASS"),("section","SECTION"),("gender","GENDER")]:
            ttk.Label(win,text=l).pack(anchor="w",padx=20,pady=(10,2));w=ttk.Entry(win,textvariable=vars[k],width=48);w.pack(anchor="w",padx=20)
        ttk.Button(win,text="CHOOSE PHOTO",command=lambda:vars["photo"].set(filedialog.askopenfilename(filetypes=[("Images","*.png *.jpg *.jpeg")]) or vars["photo"].get())).pack(anchor="w",padx=20,pady=10)
        def save():
            if not vars["name"].get().strip() or not vars["class_name"].get().strip():messagebox.showwarning("MISSING","NAME AND CLASS ARE REQUIRED.");return
            if row:
                class_name = vars["class_name"].get().strip().upper()
                section = section_for_class(class_name, vars["section"].get())
                self.db.conn.execute("UPDATE learners SET name=?,class_name=?,section=?,gender=?,photo=? WHERE id=?",(vars["name"].get().strip().upper(),class_name,section,vars["gender"].get().strip().upper(),vars["photo"].get().strip(),row["id"]))
            else:
                no_i=self.next_learner_no(); class_name=vars["class_name"].get().strip().upper(); section=section_for_class(class_name, vars["section"].get()); self.db.conn.execute("INSERT INTO learners(learner_no,name,class_name,section,gender,photo,created_at) VALUES(?,?,?,?,?,?,?)",(no_i,vars["name"].get().strip().upper(),class_name,section,vars["gender"].get().strip().upper(),vars["photo"].get().strip(),datetime.now().isoformat(timespec="seconds")));self.db.set_setting("next_learner_no",no_i+1)
            self.db.conn.commit()
            self.db.audit(self.user,"SAVE LEARNER",vars["name"].get())
            # Update every dependent screen immediately; no logout/login required.
            self._sync_learner_dependent_views()
            self._learner_sync_signature=self._learner_data_signature()
            win.destroy()
        ttk.Button(win,text="SAVE CHANGES",command=save).pack(fill="x",padx=20,pady=15)

    def add_learner(self):self.learner_form()
    def edit_learner(self,event=None):
        sel=self.learner_tree.selection()
        if not sel:return
        self.learner_form(self.db.conn.execute("SELECT * FROM learners WHERE id=?",(int(sel[0]),)).fetchone())

    def deactivate_learner(self):
        sel=self.learner_tree.selection()
        if not sel:return
        learner_id=int(sel[0])
        self.db.conn.execute("UPDATE learners SET active=0 WHERE id=?",(learner_id,))
        self.db.conn.commit()
        self.db.audit(self.user,"DEACTIVATE LEARNER",str(learner_id))
        self._sync_learner_dependent_views()
        self._learner_sync_signature=self._learner_data_signature()

    def reactivate_learner(self):
        sel=self.learner_tree.selection()
        if not sel:return
        learner_id=int(sel[0])
        row=self.db.conn.execute("SELECT name,active FROM learners WHERE id=?",(learner_id,)).fetchone()
        if not row:return
        if row["active"]:
            messagebox.showinfo("ALREADY ACTIVE","THE SELECTED LEARNER IS ALREADY ACTIVE.")
            return
        if not messagebox.askyesno("CONFIRM","REACTIVATE SELECTED LEARNER?"):
            return
        self.db.conn.execute("UPDATE learners SET active=1 WHERE id=?",(learner_id,))
        self.db.conn.commit()
        self.db.audit(self.user,"REACTIVATE LEARNER",f"{learner_id} - {row['name']}")
        self._sync_learner_dependent_views()
        self._learner_sync_signature=self._learner_data_signature()

    def bulk_promotion(self):
        """Open Bulk Promotion with fully independent FROM/TO class selectors."""
        if hasattr(self, "_bulk_promotion_frame") and self._bulk_promotion_frame.winfo_exists():
            try:
                self.nb.select(self._bulk_promotion_frame)
            except Exception:
                pass
            return

        f = self.add_tab("BULK PROMOTION")
        self._bulk_promotion_frame = f

        header = tk.Frame(f, bg="#F3F5F7")
        header.pack(fill="x", padx=16, pady=(12, 8))
        tk.Label(header, text="BULK PROMOTION",
                 font=("Segoe UI", 16, "bold"),
                 bg="#F3F5F7", fg="#17384D").pack(anchor="w")
        tk.Label(header,
                 text="Select any FROM CLASS and any TO CLASS, then choose the learners to promote.",
                 font=("Segoe UI", 9), bg="#F3F5F7", fg="#607586").pack(anchor="w", pady=(2, 0))

        top = ttk.Frame(f)
        top.pack(fill="x", padx=16, pady=8)

        # Both selectors intentionally contain ALL classes and have no
        # promotion-sequence or user-assigned-class restriction.
        class_values = list(EXAM_CLASSES)

        ttk.Label(top, text="FROM CLASS:", font=("Segoe UI", 9, "bold")).pack(side="left")
        from_var = tk.StringVar(value="")
        from_combo = ttk.Combobox(
            top, textvariable=from_var, values=class_values,
            state="readonly", width=25, height=min(15, len(class_values))
        )
        from_combo.pack(side="left", padx=(8, 20))

        ttk.Label(top, text="TO CLASS:", font=("Segoe UI", 9, "bold")).pack(side="left")
        to_var = tk.StringVar(value="")
        to_combo = ttk.Combobox(
            top, textvariable=to_var, values=class_values,
            state="readonly", width=25, height=min(15, len(class_values))
        )
        to_combo.pack(side="left", padx=8)

        ttk.Label(
            f,
            text="Both class lists are independent. You may select any class as the source and any class as the destination.",
            font=("Segoe UI", 9)
        ).pack(anchor="w", padx=16, pady=(0, 6))

        list_frame = ttk.Frame(f)
        list_frame.pack(fill="both", expand=True, padx=16, pady=8)

        canvas = tk.Canvas(list_frame, highlightthickness=0, bg="white")
        scroll = ttk.Scrollbar(list_frame, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas_window = canvas.create_window((0, 0), window=inner, anchor="nw")

        def configure_canvas(event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
            try:
                canvas.itemconfigure(canvas_window, width=canvas.winfo_width())
            except Exception:
                pass

        canvas.bind("<Configure>", configure_canvas)
        canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        vars_by_id = {}
        learners_by_id = {}

        def load_learners(*_):
            for child in inner.winfo_children():
                child.destroy()
            vars_by_id.clear()
            learners_by_id.clear()

            current = from_var.get().strip().upper()
            target = to_var.get().strip().upper()

            if not current:
                ttk.Label(inner, text="SELECT A FROM CLASS TO DISPLAY LEARNERS.",
                           font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=10, pady=12)
                return

            if target:
                ttk.Label(
                    inner,
                    text=f"PROMOTION: {current}  →  {target}",
                    font=("Segoe UI", 10, "bold")
                ).pack(anchor="w", padx=10, pady=(10, 8))
            else:
                ttk.Label(
                    inner,
                    text=f"FROM CLASS: {current}",
                    font=("Segoe UI", 10, "bold")
                ).pack(anchor="w", padx=10, pady=(10, 8))

            rows = self.db.conn.execute(
                "SELECT * FROM learners WHERE active=1 AND class_name=? ORDER BY learner_no",
                (current,)
            ).fetchall()

            ttk.Label(
                inner,
                text=f"SELECT LEARNERS TO PROMOTE ({len(rows)}):",
                font=("TkDefaultFont", 10, "bold")
            ).pack(anchor="w", padx=10, pady=(0, 8))

            if not rows:
                ttk.Label(inner, text="NO ACTIVE LEARNERS FOUND IN THIS CLASS.").pack(
                    anchor="w", padx=10, pady=8
                )

            for r in rows:
                v = tk.BooleanVar(value=True)
                vars_by_id[r["id"]] = v
                learners_by_id[r["id"]] = r
                ttk.Checkbutton(
                    inner,
                    text=f'{display_index_no(r["learner_no"], r["class_name"])}   {r["name"]}',
                    variable=v
                ).pack(anchor="w", padx=10, pady=2)

        def select_all(value):
            for v in vars_by_id.values():
                v.set(value)

        actions = ttk.Frame(f)
        actions.pack(fill="x", padx=16, pady=(4, 12))

        ttk.Button(actions, text="SELECT ALL",
                   command=lambda: select_all(True)).pack(side="left", padx=3)
        ttk.Button(actions, text="CLEAR ALL",
                   command=lambda: select_all(False)).pack(side="left", padx=3)

        def promote():
            current = from_var.get().strip().upper()
            target = to_var.get().strip().upper()

            if not current or not target:
                messagebox.showwarning(
                    "PROMOTION",
                    "SELECT BOTH FROM CLASS AND TO CLASS."
                )
                return

            if current == target:
                messagebox.showwarning(
                    "PROMOTION",
                    "FROM CLASS AND TO CLASS CANNOT BE THE SAME."
                )
                return

            selected = [
                r for rid, r in learners_by_id.items()
                if vars_by_id[rid].get()
            ]

            if not selected:
                messagebox.showwarning("PROMOTION", "SELECT AT LEAST ONE LEARNER.")
                return

            if not messagebox.askyesno(
                "CONFIRM BULK PROMOTION",
                f"Promote {len(selected)} learner(s) from {current} to {target}?"
            ):
                return

            try:
                self.db.conn.execute("BEGIN")
                section = section_for_class(target, "")
                for r in selected:
                    self.db.conn.execute(
                        "UPDATE learners SET class_name=?,section=? WHERE id=?",
                        (target, section, r["id"])
                    )
                    self.db.audit(
                        self.user,
                        "BULK PROMOTION",
                        f'{r["id"]}: {current} -> {target}'
                    )
                self.db.conn.commit()
            except Exception as ex:
                self.db.conn.rollback()
                messagebox.showerror("PROMOTION ERROR", str(ex))
                return

            self._sync_learner_dependent_views()
            self._learner_sync_signature = self._learner_data_signature()
            messagebox.showinfo(
                "PROMOTION COMPLETE",
                f"{len(selected)} learner(s) promoted from {current} to {target}."
            )
            load_learners()

        ttk.Button(
            actions, text="PROMOTE SELECTED", command=promote
        ).pack(side="right", padx=3)

        from_combo.bind("<<ComboboxSelected>>", load_learners)
        to_combo.bind("<<ComboboxSelected>>", load_learners)
        load_learners()

        try:
            self.nb.select(f)
        except Exception:
            pass

        for name, btn in self._sidebar_buttons.items():
            if name == "BULK PROMOTION":
                btn.configure(bg="#0C7892", fg="white",
                              font=("Segoe UI", 9, "bold"))
            else:
                btn.configure(bg="#062F52", fg="#DCE8F0",
                              font=("Segoe UI", 9))

    def refresh_learners(self):
        if not hasattr(self,"learner_tree"):return
        q=self.learner_search.get().strip().upper() if hasattr(self,"learner_search") else ""
        for x in self.learner_tree.get_children():self.learner_tree.delete(x)
        cls=self.active_class_filter()

        # Nursery through P.6 use "NO."; only P.7 uses "INDEX NO.".
        def is_p7(value):
            v=str(value or "").strip().upper().replace("  "," ")
            return v == "P.7" or v.startswith("P.7 ") or v == "P7" or v.startswith("P7 ")

        self.learner_tree.heading("no",text="INDEX NO." if is_p7(cls) else "NO.")

        if cls:
            sql="SELECT * FROM learners WHERE active=1 AND class_name=? AND (name LIKE ? OR class_name LIKE ? OR printf('%04d',learner_no) LIKE ?) ORDER BY learner_no"
            args=(cls,f"%{q}%",f"%{q}%",f"%{q}%")
        else:
            sql="SELECT * FROM learners WHERE active=1 AND (name LIKE ? OR class_name LIKE ? OR printf('%04d',learner_no) LIKE ?) ORDER BY learner_no"
            args=(f"%{q}%",f"%{q}%",f"%{q}%")

        for r in self.db.conn.execute(sql,args):
            self.learner_tree.insert(
                "","end",iid=str(r["id"]),
                values=(display_index_no(r["learner_no"],r["class_name"]),
                        r["name"],r["class_name"],r["section"],
                        r["gender"],"YES" if r["active"] else "NO")
            )

    def import_learners(self):
        path=filedialog.askopenfilename(filetypes=[("Excel workbook","*.xlsx"),("CSV","*.csv")])
        if not path:return
        try:
            ext=Path(path).suffix.lower()
            if ext==".csv":
                import csv
                with open(path,newline="",encoding="utf-8-sig") as f: rows=list(csv.reader(f))
            else:
                if ext==".xlsx": rows=_xlsx_read(path)
                else: raise ValueError("UNSUPPORTED FILE TYPE. USE .XLSX OR .CSV.")
            if not rows:raise ValueError("EMPTY FILE")
            hdr=[str(x or "").strip().upper() for x in rows[0]];idx={h:i for i,h in enumerate(hdr)}

            # IMPORT FIX: Excel/CSV rows are allowed to have fewer cells than
            # the header row (especially when optional columns are blank).
            # The old importer indexed row[idx[name]] directly, which raised
            # "list index out of range" for those classes.  Read missing cells
            # as blank instead.  This does not change the P.7 import format or
            # its special INDEX NO. handling.
            def get(row,*names):
                for n in names:
                    pos=idx.get(n)
                    if pos is not None and pos < len(row):
                        return row[pos]
                return None
            if not self.current_exam:
                messagebox.showinfo("EXAM SET","SELECT/CREATE AN EXAM SET FIRST. LEARNERS CAN STILL BE IMPORTED AFTER YOU SELECT ONE.");return
            exam=self.db.conn.execute("SELECT * FROM exams WHERE id=?",(self.current_exam,)).fetchone();newcount=0;updatecount=0;scorecount=0
            mapping={"MATH":"MATHEMATICS","MATHEMATICS":"MATHEMATICS","ENG":"ENGLISH","ENGLISH":"ENGLISH","SCI":"SCIENCE","SCIENCE":"SCIENCE","SST":"SST","RE":"R.E.","READING":"READING","NUMBERS":"NUMBERS","GK":"GENERAL KNOWLEDGE","GENERAL KNOWLEDGE":"GENERAL KNOWLEDGE"}
            for import_row_no,row in enumerate(rows[1:],2):
                name=get(row,"NAME")
                if not name:continue

                # Use the learner number from the import file when supplied.
                # Also accept common header variants.
                old_id=get(row,"INDEX NO.","INDEX NO","LEARNER NO","LEARNER NUMBER","NO","ID")
                existing=None
                if old_id not in (None,""):
                    try:
                        raw_no=str(old_id).strip()
                        if "/" in raw_no:
                            raw_no=raw_no.rsplit("/",1)[-1].strip()
                        existing=self.db.conn.execute(
                            "SELECT * FROM learners WHERE learner_no=?",
                            (int(float(raw_no)),)
                        ).fetchone()
                    except: pass

                # If no usable learner number was supplied, match an existing
                # learner by name + class instead of creating a duplicate.
                imported_class=get(row,"CLASS","CLASS NAME")
                class_name=str(imported_class).strip().upper() if imported_class not in (None,"") else str(exam["class_name"]).strip().upper()
                if existing is None:
                    existing=self.db.conn.execute(
                        "SELECT * FROM learners WHERE UPPER(name)=? AND UPPER(class_name)=? ORDER BY id LIMIT 1",
                        (str(name).strip().upper(),class_name)
                    ).fetchone()

                # IMPORTANT: SECTION comes directly from the imported file.
                # Do not infer NURSERY/LOWER PRIMARY from subject columns.
                imported_section=get(row,"SECTION","STREAM")
                section=section_for_class(class_name, str(imported_section).strip() if imported_section not in (None,"") else "")

                gender=str(get(row,"GENDER") or "").strip().upper()
                photo=str(get(row,"PHOTO") or "").strip()

                if existing:
                    # Update the existing learner rather than inserting another copy.
                    # Keep the existing learner number unless the import explicitly
                    # supplied a valid number that identifies this same record.
                    self.db.conn.execute(
                        "UPDATE learners SET name=?,class_name=?,section=?,gender=?,photo=? WHERE id=?",
                        (str(name).strip().upper(),class_name,section,gender,photo,existing["id"])
                    )
                    l=self.db.conn.execute("SELECT * FROM learners WHERE id=?",(existing["id"],)).fetchone()
                    updatecount+=1
                else:
                    no=self.next_learner_no()
                    self.db.conn.execute(
                        "INSERT INTO learners(learner_no,name,class_name,section,gender,photo,created_at) VALUES(?,?,?,?,?,?,?)",
                        (no,str(name).strip().upper(),class_name,section,gender,photo,datetime.now().isoformat(timespec="seconds"))
                    )
                    self.db.set_setting("next_learner_no",no+1)
                    l=self.db.conn.execute("SELECT * FROM learners WHERE learner_no=?",(no,)).fetchone()
                    newcount+=1
                for h,s in mapping.items():
                    if h in idx:
                        val=get(row,h)
                        if val not in (None,""):
                            try:
                                m=float(val)
                                if 0<=m<=100:
                                    self.db.conn.execute("INSERT INTO scores(exam_id,learner_id,subject,mark) VALUES(?,?,?,?) ON CONFLICT(exam_id,learner_id,subject) DO UPDATE SET mark=excluded.mark",(self.current_exam,l["id"],s,m));scorecount+=1
                            except: pass
            self.db.conn.commit()
            self.db.audit(self.user,"IMPORT LEARNERS",Path(path).name)
            self._sync_learner_dependent_views()
            self._learner_sync_signature=self._learner_data_signature()
            messagebox.showinfo("IMPORT COMPLETE",f"NEW LEARNERS: {newcount}\nEXISTING LEARNERS UPDATED: {updatecount}\nMARKS IMPORTED/UPDATED: {scorecount}")
        except Exception as ex:messagebox.showerror("IMPORT ERROR",_excel_error_message(ex))

    def export_learners(self):
        path=filedialog.asksaveasfilename(defaultextension=".xlsx",filetypes=[("Excel workbook","*.xlsx")],initialfile="City_Icon_School_Learners.xlsx")
        if not path:return
        try:
            rows=[["LEARNER NO","NAME","CLASS","SECTION","GENDER","ACTIVE"]]
            cls=self.active_class_filter()
            learner_rows=self.db.conn.execute("SELECT * FROM learners WHERE class_name=? ORDER BY learner_no",(cls,)).fetchall() if cls else self.db.conn.execute("SELECT * FROM learners ORDER BY learner_no").fetchall()
            for r in learner_rows:
                rows.append([display_index_no(r["learner_no"], r["class_name"]),r["name"],r["class_name"],r["section"],r["gender"],"YES" if r["active"] else "NO"])
            _xlsx_write(path,rows,"LEARNERS")
            messagebox.showinfo("EXPORTED",path)
        except Exception as ex:messagebox.showerror("EXPORT ERROR",_excel_error_message(ex))

    def select_exam_combo(self, parent, variable):
        cls=self.active_class_filter()
        if cls:
            exam_rows=self.db.conn.execute("SELECT * FROM exams WHERE class_name=? ORDER BY id DESC",(cls,)).fetchall()
        else:
            exam_rows=self.db.conn.execute("SELECT * FROM exams ORDER BY id DESC").fetchall()
        exams=[(r["id"],f"{r['exam_set']} | {r['class_name']} | {r['term']} | {r['academic_year']}") for r in exam_rows]
        cb=ttk.Combobox(parent,textvariable=variable,values=[f"{i}: {t}" for i,t in exams],state="readonly",width=65);return cb

    def refresh_exam_combo_values(self, cb, variable):
        cls=self.active_class_filter()
        if cls:
            rows=self.db.conn.execute("SELECT * FROM exams WHERE class_name=? ORDER BY id DESC",(cls,)).fetchall()
        else:
            rows=self.db.conn.execute("SELECT * FROM exams ORDER BY id DESC").fetchall()
        values=[f"{r['id']}: {r['exam_set']} | {r['class_name']} | {r['term']} | {r['academic_year']}" for r in rows]
        cb["values"]=values
        current=variable.get()
        if current and current not in values:
            variable.set("")

    def parse_combo_id(self, value):
        try:return int(value.split(":",1)[0])
        except:return self.current_exam

    def marks_tab(self):
        f=self.add_tab("MARKS ENTRY"); self.marks_frame=f
        top=ttk.Frame(f);top.pack(fill="x")
        ttk.Label(top,text="EXAM SET:").pack(side="left")
        self.mark_exam_var=tk.StringVar()
        self.mark_exam_cb=self.select_exam_combo(top,self.mark_exam_var)
        self.mark_exam_cb.pack(side="left",padx=5)
        self.mark_exam_cb.bind("<<ComboboxSelected>>",lambda e:self.refresh_marks_exam())
        ttk.Button(top,text="LOAD",command=self.refresh_marks_exam).pack(side="left",padx=4)
        ttk.Button(top,text="SAVE CURRENT MARK",command=self.save_marks).pack(side="left",padx=4)
        self.marks_area=ttk.Frame(f);self.marks_area.pack(fill="both",expand=True,pady=10)
        self.marks_tree=None; self.mark_entries={}; self._mark_editor=None

    def refresh_marks_exam(self):
        if not hasattr(self,"mark_exam_var"): return
        if self.mark_exam_var.get(): self.current_exam=self.parse_combo_id(self.mark_exam_var.get())
        elif self.current_exam:
            r=self.db.conn.execute("SELECT exam_set,class_name,term,academic_year FROM exams WHERE id=?",(self.current_exam,)).fetchone()
            if r:self.mark_exam_var.set(f"{self.current_exam}: {r['exam_set']} | {r['class_name']} | {r['term']} | {r['academic_year']}")
        for w in self.marks_area.winfo_children(): w.destroy()
        self.mark_entries={}
        if not self.current_exam:return
        e=self.db.conn.execute("SELECT * FROM exams WHERE id=?",(self.current_exam,)).fetchone()
        if not e:return
        scoped=self.active_class_filter()
        if scoped and str(e["class_name"]).strip().upper()!=scoped:
            messagebox.showwarning("ACCESS RESTRICTED", f"THIS EXAM IS NOT FOR {scoped}.")
            return
        learners=self.db.conn.execute("SELECT * FROM learners WHERE active=1 AND class_name=? ORDER BY learner_no",(scoped or e["class_name"],)).fetchall()
        if learners:
            for lr in learners:
                fixed_sec = section_for_class(lr["class_name"], lr["section"])
                if fixed_sec != str(lr["section"] or "").strip().upper():
                    self.db.conn.execute("UPDATE learners SET section=? WHERE id=?", (fixed_sec, lr["id"]))
            self.db.conn.commit()
        subs=self.engine.subjects(learners[0]["section"] if learners else "LOWER PRIMARY", learners[0]["class_name"] if learners else e["class_name"])
        cols=["no","name"]+subs+["total","average","total_agg","division","position"]
        self.marks_tree=ttk.Treeview(self.marks_area,columns=cols,show="headings")
        for c in cols:
            self.marks_tree.heading(c,text=c.upper())
            self.marks_tree.column(c,width=95 if c not in ("name",) else 260,anchor="center" if c not in ("name",) else "w")
        self.marks_tree.pack(fill="both",expand=True)
        for l in learners:
            d=self.engine.result_details(self.current_exam,l["id"]); total,avg=d["total"],d["average"]
            pos,den=self.engine.ranking(self.current_exam,l["id"])
            vals=[display_index_no(l["learner_no"], l["class_name"]),l["name"]]+["" if d["scores"].get(s) is None else f"{d['scores'][s]:.0f}" for s in subs]+[
                "" if total is None else f"{total:.0f}","" if avg is None else f"{avg:.1f}",
                "" if d["total_aggregate"] is None else str(d["total_aggregate"]),d["division"] or "",self.engine.ordinal(pos)]
            self.marks_tree.insert("","end",iid=str(l["id"]),values=vals)
        self.marks_tree.bind("<Button-1>",self.start_direct_mark_edit)
        self.marks_tree.bind("<Double-1>",self.start_direct_mark_edit)
        ttk.Label(self.marks_area,text="MULTIPLE DIRECT MARK ENTRY: CLICK THE FIRST MARK CELL, TYPE A MARK, THEN PRESS ENTER OR TAB. THE NEXT MARK CELL OPENS AUTOMATICALLY. EACH MARK IS SAVED IMMEDIATELY.",foreground="gray").pack(anchor="w",pady=5)

    def start_direct_mark_edit(self,event):
        if not self.marks_tree or not self.current_exam:return "break"
        if self.marks_tree.identify("region",event.x,event.y)!="cell":return
        row=self.marks_tree.identify_row(event.y); col=self.marks_tree.identify_column(event.x)
        if not row:return "break"
        col_index=int(col[1:])-1; columns=list(self.marks_tree["columns"])
        subject_count=len(columns)-7
        if col_index<2 or col_index>=2+subject_count:return "break"
        self._edit_tree_mark(row,columns[col_index],col_index)
        return "break"

    def _edit_tree_mark(self,lid,subject,col_index):
        old=getattr(self,"_mark_editor",None)
        if old is not None:
            try:
                if old.winfo_exists():old.destroy()
            except Exception:pass
        self._mark_editor=None
        if not self.marks_tree or not self.marks_tree.exists(lid):return
        bbox=self.marks_tree.bbox(lid,f"#{col_index+1}")
        if not bbox:return
        x,y,w,h=bbox; current=self.marks_tree.set(lid,subject); v=tk.StringVar(value=current)
        entry=tk.Entry(self.marks_tree,textvariable=v,justify="center",font=("Segoe UI",10))
        entry.place(x=x,y=y,width=w,height=h); self._mark_editor=entry; entry.focus_set(); entry.select_range(0,"end")
        finished=False
        def commit(move=True):
            nonlocal finished
            if finished:return
            text=v.get().strip(); learner_id=int(lid)
            if text=="":
                mark=None
            else:
                try:
                    mark=float(text)
                    if not 0<=mark<=100:raise ValueError
                except Exception:
                    messagebox.showwarning("INVALID MARK",f"ENTER A NUMBER BETWEEN 0 AND 100 FOR {subject}.")
                    entry.focus_set();entry.select_range(0,"end");return
            finished=True
            if mark is None:self.db.conn.execute("DELETE FROM scores WHERE exam_id=? AND learner_id=? AND subject=?",(self.current_exam,learner_id,subject))
            else:self.db.conn.execute("INSERT INTO scores(exam_id,learner_id,subject,mark) VALUES(?,?,?,?) ON CONFLICT(exam_id,learner_id,subject) DO UPDATE SET mark=excluded.mark",(self.current_exam,learner_id,subject,mark))
            self.db.conn.commit();self.db.audit(self.user,"SAVE MARK",f"{learner_id}:{subject}")
            try:entry.destroy()
            except Exception:pass
            if self._mark_editor is entry:self._mark_editor=None
            children=list(self.marks_tree.get_children())
            try:ridx=children.index(str(learner_id))
            except ValueError:return
            subject_count=len(self.marks_tree["columns"])-7
            next_col=col_index+1
            if next_col<2+subject_count:next_row=children[ridx]
            elif ridx+1<len(children):next_col=2;next_row=children[ridx+1]
            else:next_row=None
            self.refresh_marks_exam();self.refresh_dashboard()
            if move and next_row is not None:
                next_subject=self.marks_tree["columns"][next_col]
                self.after(60,lambda:self._edit_tree_mark(next_row,next_subject,next_col))
        def cancel():
            nonlocal finished
            finished=True
            try:entry.destroy()
            except Exception:pass
            if self._mark_editor is entry:self._mark_editor=None
        entry.bind("<Return>",lambda e:(commit(True),"break")[1])
        entry.bind("<Tab>",lambda e:(commit(True),"break")[1])
        entry.bind("<Shift-Tab>",lambda e:(commit(False),"break")[1])
        entry.bind("<Escape>",lambda e:(cancel(),"break")[1])
        entry.bind("<FocusOut>",lambda e:commit(False))

    def edit_mark_row(self,event=None):
        if event is not None:return self.start_direct_mark_edit(event)

    def save_marks(self):
        editor=getattr(self,"_mark_editor",None)
        if editor is not None:
            try:
                if editor.winfo_exists():editor.event_generate("<Return>");return
            except Exception:pass
        messagebox.showinfo("ENTER MARKS","Click the first mark cell, type the mark, then press ENTER or TAB. The next mark cell will open automatically for continuous entry.")

    def comments_tab(self):
        f=self.add_tab("COMMENTS & ATTENDANCE");self.comments_frame=f
        top=ttk.Frame(f);top.pack(fill="x");ttk.Label(top,text="EXAM SET:").pack(side="left");self.comment_exam_var=tk.StringVar();self.comment_exam_cb=self.select_exam_combo(top,self.comment_exam_var);self.comment_exam_cb.pack(side="left",padx=5);self.comment_exam_cb.bind("<<ComboboxSelected>>",lambda e:self.refresh_comment_exam())
        self.comment_tree=ttk.Treeview(f,columns=("no","name","attendance","teacher","head","status"),show="headings")
        for c,h,w in [("no","INDEX NO.",100),("name","LEARNER",270),("attendance","ATTENDANCE",130),("teacher","CLASS TEACHER COMMENT",250),("head","HEADTEACHER COMMENT",250),("status","PROMOTIONAL STATUS",150)]:self.comment_tree.heading(c,text=h);self.comment_tree.column(c,width=w)
        self.comment_tree.pack(fill="both",expand=True,pady=10);self.comment_tree.bind("<Double-1>",self.edit_comment)
        ttk.Label(f,text="DOUBLE-CLICK A LEARNER TO EDIT COMMENTS, ATTENDANCE AND PROMOTIONAL STATUS.",foreground="gray").pack(anchor="w")

    def refresh_comment_exam(self):
        if self.comment_exam_var.get():self.current_exam=self.parse_combo_id(self.comment_exam_var.get())
        if not hasattr(self,"comment_tree") or not self.current_exam:return
        for x in self.comment_tree.get_children():self.comment_tree.delete(x)
        e=self.db.conn.execute("SELECT * FROM exams WHERE id=?",(self.current_exam,)).fetchone();cls=self.active_class_filter() or str(e["class_name"]).strip().upper();rows=self.db.conn.execute("SELECT * FROM learners WHERE active=1 AND class_name=? ORDER BY learner_no",(cls,)).fetchall()
        for l in rows:
            c=self.db.conn.execute("SELECT * FROM comments WHERE exam_id=? AND learner_id=?",(self.current_exam,l["id"])).fetchone();a=self.db.conn.execute("SELECT * FROM attendance WHERE exam_id=? AND learner_id=?",(self.current_exam,l["id"])).fetchone();
            att=f"{a['days_present']}/{(a['days_present']+a['days_absent'])}" if a else ""
            self.comment_tree.insert("","end",iid=str(l["id"]),values=(display_index_no(l["learner_no"], l["class_name"]),l["name"],att,c["teacher_comment"] if c else "",c["head_comment"] if c else "",c["promotional_status"] if c else ""))

    def edit_comment(self,event=None):
        sel=self.comment_tree.selection()
        if not sel:return
        lid=int(sel[0]);l=self.db.conn.execute("SELECT * FROM learners WHERE id=?",(lid,)).fetchone();c=self.db.conn.execute("SELECT * FROM comments WHERE exam_id=? AND learner_id=?",(self.current_exam,lid)).fetchone();a=self.db.conn.execute("SELECT * FROM attendance WHERE exam_id=? AND learner_id=?",(self.current_exam,lid)).fetchone()
        w=self._open_fullpage(f"COMMENTS - {l['name']}")
        vars={k:tk.StringVar(value=(c[k] if c else "")) for k in ["teacher_comment","head_comment","promotional_status"]};vars["present"]=tk.StringVar(value=str(a["days_present"] if a else 0));vars["absent"]=tk.StringVar(value=str(a["days_absent"] if a else 0))
        for i,(k,lab) in enumerate([("teacher_comment","CLASS TEACHER COMMENT"),("head_comment","HEADTEACHER COMMENT")]):
            ttk.Label(w,text=lab).grid(row=i*2,column=0,padx=15,pady=5,sticky="nw");t=tk.Text(w,width=55,height=4);t.grid(row=i*2+1,column=0,padx=15,pady=5);t.insert("1.0",vars[k].get());vars[k+"_text"]=t
        ttk.Label(w,text="DAYS PRESENT").grid(row=4,column=0,padx=15,pady=5,sticky="w");ttk.Entry(w,textvariable=vars["present"],width=15).grid(row=4,column=0,padx=150,pady=5,sticky="w")
        ttk.Label(w,text="DAYS ABSENT").grid(row=5,column=0,padx=15,pady=5,sticky="w");ttk.Entry(w,textvariable=vars["absent"],width=15).grid(row=5,column=0,padx=150,pady=5,sticky="w")
        ttk.Label(w,text="PROMOTIONAL STATUS").grid(row=6,column=0,padx=15,pady=5,sticky="w");ttk.Combobox(w,textvariable=vars["promotional_status"],values=["PROMOTED","PROMOTED TO NEXT CLASS","REPEAT","PENDING","COMPLETED"],state="normal",width=30).grid(row=6,column=0,padx=150,pady=5,sticky="w")
        def save():
            tc=vars["teacher_comment_text"].get("1.0","end").strip();hc=vars["head_comment_text"].get("1.0","end").strip()
            try:pr=int(vars["present"].get() or 0);ab=int(vars["absent"].get() or 0);assert pr>=0 and ab>=0
            except:messagebox.showwarning("INVALID","ATTENDANCE MUST BE WHOLE NUMBERS.");return
            self.db.conn.execute("INSERT INTO comments(exam_id,learner_id,teacher_comment,head_comment,promotional_status) VALUES(?,?,?,?,?) ON CONFLICT(exam_id,learner_id) DO UPDATE SET teacher_comment=excluded.teacher_comment,head_comment=excluded.head_comment,promotional_status=excluded.promotional_status",(self.current_exam,lid,tc,hc,vars["promotional_status"].get()))
            self.db.conn.execute("INSERT INTO attendance(exam_id,learner_id,days_present,days_absent) VALUES(?,?,?,?) ON CONFLICT(exam_id,learner_id) DO UPDATE SET days_present=excluded.days_present,days_absent=excluded.days_absent",(self.current_exam,lid,pr,ab));self.db.conn.commit();self.db.audit(self.user,"SAVE COMMENTS",l["name"]);w.destroy();self.refresh_comment_exam()
        ttk.Button(w,text="SAVE",command=save).grid(row=7,column=0,padx=15,pady=15,sticky="ew")

    def reports_tab(self):
        f=self.add_tab("REPORT CARDS");self.reports_frame=f
        top=ttk.Frame(f);top.pack(fill="x");ttk.Label(top,text="EXAM SET:").pack(side="left");self.report_exam_var=tk.StringVar();self.report_exam_cb=self.select_exam_combo(top,self.report_exam_var);self.report_exam_cb.pack(side="left",padx=5);self.report_exam_cb.bind("<<ComboboxSelected>>",lambda e:self.refresh_report_exam())
        ttk.Button(top,text="PREVIEW REPORT",command=self.preview_selected_report).pack(side="left",padx=3);ttk.Button(top,text="GENERATE SELECTED",command=self.generate_selected_report).pack(side="left",padx=3);ttk.Button(top,text="GENERATE ALL",command=self.generate_all_reports).pack(side="left",padx=3);ttk.Button(top,text="PREVIEW MARK SHEET",command=self.preview_class_report).pack(side="left",padx=3);ttk.Button(top,text="CLASS PERFORMANCE",command=self.generate_class_report).pack(side="left",padx=3);ttk.Button(top,text="OPEN REPORTS",command=lambda:self.open_path(REPORT_DIR)).pack(side="left",padx=3)
        self.report_tree=ttk.Treeview(f,columns=("no","name","class","total","average","aggregate","division","position","status"),show="headings")
        for c,h,w in [("no","INDEX NO.",100),("name","NAME",260),("class","CLASS",110),("total","TOTAL",80),("average","AVERAGE",80),("aggregate","TOTAL AGG",90),("division","DIVISION",80),("position","POSITION",100),("status","STATUS",180)]:self.report_tree.heading(c,text=h);self.report_tree.column(c,width=w)
        self.report_tree.pack(fill="both",expand=True,pady=10)

    def refresh_report_exam(self):
        if self.report_exam_var.get():self.current_exam=self.parse_combo_id(self.report_exam_var.get())
        if hasattr(self,"report_tree") and self.current_exam:self.refresh_report_learners()

    def refresh_report_learners(self):
        for x in self.report_tree.get_children():self.report_tree.delete(x)
        if not self.current_exam:return
        e=self.db.conn.execute("SELECT * FROM exams WHERE id=?",(self.current_exam,)).fetchone();cls=self.active_class_filter() or str(e["class_name"]).strip().upper();rows=self.db.conn.execute("SELECT * FROM learners WHERE active=1 AND class_name=? ORDER BY learner_no",(cls,)).fetchall()
        for l in rows:
            d=self.engine.result_details(self.current_exam,l["id"]);total,avg=d["total"],d["average"];pos,den=self.engine.ranking(self.current_exam,l["id"]);c=self.db.conn.execute("SELECT promotional_status FROM comments WHERE exam_id=? AND learner_id=?",(self.current_exam,l["id"])).fetchone()
            self.report_tree.insert("","end",iid=str(l["id"]),values=(display_index_no(l["learner_no"], l["class_name"]),l["name"],l["class_name"],"" if total is None else f"{total:.0f}","" if avg is None else f"{avg:.1f}","" if d["total_aggregate"] is None else str(d["total_aggregate"]),d["division"] or "",self.engine.ordinal(pos),c["promotional_status"] if c else ""))

    def selected_report_learner(self):
        sel=self.report_tree.selection();return self.db.conn.execute("SELECT * FROM learners WHERE id=?",(int(sel[0]),)).fetchone() if sel else None

    def preview_selected_report(self):
        """Generate the selected learner report and show its PDF pages in an in-app preview window."""
        l = self.selected_report_learner()
        if not l:
            messagebox.showinfo("SELECT LEARNER", "SELECT A LEARNER FIRST.")
            return

        try:
            path = self.make_report_pdf(l)
            self._show_pdf_preview(path, title=f"REPORT PREVIEW - {l['name']}")
        except Exception as ex:
            messagebox.showerror("PREVIEW ERROR", f"COULD NOT PREVIEW REPORT:\n{ex}")

    def _show_pdf_preview(self, pdf_path, title="REPORT PREVIEW"):
        """Display a generated PDF inside the application with page navigation and zoom."""
        try:
            _ensure_fitz()
            import fitz
        except Exception as ex:
            messagebox.showerror(
                "PDF PREVIEW",
                "PYMUPDF (FITZ) IS REQUIRED FOR THE BUILT-IN PDF PREVIEW.\n\n"
                "The program attempted to install it automatically.\n\n" + str(ex)
            )
            return

        try:
            pdf = fitz.open(str(pdf_path))
        except Exception as ex:
            messagebox.showerror("PREVIEW ERROR", f"COULD NOT OPEN REPORT PDF:\n{ex}")
            return

        win = self._open_fullpage(title)

        # Keep a reference so Tk does not garbage-collect rendered page images.
        win._preview_pdf = pdf
        win._preview_page = 0
        win._preview_zoom = 1.25
        win._preview_image = None

        toolbar = ttk.Frame(win, padding=6)
        toolbar.pack(fill="x")

        ttk.Button(
            toolbar, text="◀ PREVIOUS",
            command=lambda: self._preview_pdf_page(win, -1)
        ).pack(side="left", padx=2)

        ttk.Button(
            toolbar, text="NEXT ▶",
            command=lambda: self._preview_pdf_page(win, 1)
        ).pack(side="left", padx=2)

        ttk.Button(
            toolbar, text="− ZOOM OUT",
            command=lambda: self._preview_pdf_zoom(win, -0.20)
        ).pack(side="left", padx=(12, 2))

        ttk.Button(
            toolbar, text="ZOOM IN +",
            command=lambda: self._preview_pdf_zoom(win, 0.20)
        ).pack(side="left", padx=2)

        ttk.Button(
            toolbar, text="FIT PAGE",
            command=lambda: self._preview_pdf_fit(win)
        ).pack(side="left", padx=(12, 2))

        ttk.Button(
            toolbar, text="PRINT",
            command=lambda: self._print_preview_pdf(win)
        ).pack(side="left", padx=(12, 2))

        ttk.Button(
            toolbar, text="SAVE AS",
            command=lambda: self._save_preview_pdf_as(win)
        ).pack(side="left", padx=2)

        ttk.Button(
            toolbar, text="EXPORT",
            command=lambda: self._export_preview_pdf(win)
        ).pack(side="left", padx=2)

        ttk.Button(
            toolbar, text="CLOSE",
            command=win.destroy
        ).pack(side="right", padx=2)

        page_var = tk.StringVar()
        win._preview_page_var = page_var
        ttk.Label(toolbar, textvariable=page_var).pack(side="right", padx=12)

        body = ttk.Frame(win)
        body.pack(fill="both", expand=True)

        vbar = ttk.Scrollbar(body, orient="vertical")
        vbar.pack(side="right", fill="y")

        hbar = ttk.Scrollbar(body, orient="horizontal")
        hbar.pack(side="bottom", fill="x")

        canvas = tk.Canvas(
            body,
            background="#808080",
            highlightthickness=0,
            xscrollcommand=hbar.set,
            yscrollcommand=vbar.set
        )
        canvas.pack(side="left", fill="both", expand=True)
        hbar.config(command=canvas.xview)
        vbar.config(command=canvas.yview)

        win._preview_canvas = canvas

        # Keyboard navigation.
        win.bind("<Left>", lambda e: self._preview_pdf_page(win, -1))
        win.bind("<Right>", lambda e: self._preview_pdf_page(win, 1))
        win.bind("<plus>", lambda e: self._preview_pdf_zoom(win, 0.20))
        win.bind("<equal>", lambda e: self._preview_pdf_zoom(win, 0.20))
        win.bind("<minus>", lambda e: self._preview_pdf_zoom(win, -0.20))
        win.bind("<Escape>", lambda e: win.destroy())

        def close_pdf():
            try:
                pdf.close()
            except Exception:
                pass
            win.destroy()

        win.protocol("WM_DELETE_WINDOW", close_pdf)

        self._preview_pdf_fit(win)
        self._preview_pdf_page(win, 0, absolute=True)

    def _print_preview_pdf(self, win):
        """Print the currently previewed PDF using the operating system's print command."""
        pdf = getattr(win, "_preview_pdf", None)
        if pdf is None:
            return

        try:
            pdf_path = getattr(pdf, "name", None)
            if not pdf_path:
                messagebox.showerror("PRINT", "THE REPORT FILE COULD NOT BE LOCATED.")
                return

            import os, platform
            system = platform.system()

            if system == "Windows":
                os.startfile(str(pdf_path), "print")
            elif system == "Darwin":
                subprocess.run(["lp", str(pdf_path)], check=True)
            else:
                # Linux/Ubuntu and most school-computer environments.
                subprocess.run(["lp", str(pdf_path)], check=True)

            messagebox.showinfo("PRINT", "THE REPORT HAS BEEN SENT TO THE PRINTER.")
        except Exception as ex:
            messagebox.showerror(
                "PRINT ERROR",
                "COULD NOT PRINT THE REPORT.\n\n"
                f"{ex}\n\n"
                "MAKE SURE A PRINTER IS INSTALLED AND AVAILABLE."
            )

    def _save_preview_pdf_as(self, win):
        """Save a copy of the currently previewed PDF under a user-selected filename."""
        pdf = getattr(win, "_preview_pdf", None)
        if pdf is None:
            return

        try:
            from tkinter import filedialog
            source = getattr(pdf, "name", None)
            if not source:
                messagebox.showerror("SAVE AS", "THE REPORT FILE COULD NOT BE LOCATED.")
                return

            target = filedialog.asksaveasfilename(
                parent=win,
                title="SAVE REPORT AS",
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")]
            )
            if not target:
                return

            import shutil
            shutil.copy2(source, target)
            messagebox.showinfo("SAVE AS", f"REPORT SAVED SUCCESSFULLY:\n{target}")
        except Exception as ex:
            messagebox.showerror("SAVE ERROR", f"COULD NOT SAVE THE REPORT:\n{ex}")

    def _export_preview_pdf(self, win):
        """Export the report to a selected folder with a useful filename."""
        pdf = getattr(win, "_preview_pdf", None)
        if pdf is None:
            return

        try:
            from tkinter import filedialog
            source = getattr(pdf, "name", None)
            if not source:
                messagebox.showerror("EXPORT", "THE REPORT FILE COULD NOT BE LOCATED.")
                return

            folder = filedialog.askdirectory(
                parent=win,
                title="SELECT EXPORT FOLDER"
            )
            if not folder:
                return

            original = Path(source)
            target = Path(folder) / original.name
            shutil.copy2(source, target)

            messagebox.showinfo(
                "EXPORT COMPLETE",
                f"REPORT EXPORTED SUCCESSFULLY:\n{target}"
            )
        except Exception as ex:
            messagebox.showerror("EXPORT ERROR", f"COULD NOT EXPORT THE REPORT:\n{ex}")

    def _preview_pdf_page(self, win, direction=0, absolute=False):
        if not win.winfo_exists():
            return
        pdf = getattr(win, "_preview_pdf", None)
        if pdf is None or len(pdf) == 0:
            return

        if absolute:
            page_no = direction
        else:
            page_no = win._preview_page + direction

        page_no = max(0, min(page_no, len(pdf) - 1))
        win._preview_page = page_no

        try:
            page = pdf.load_page(page_no)
            matrix = fitz.Matrix(win._preview_zoom, win._preview_zoom)
            pix = page.get_pixmap(matrix=matrix, alpha=False)

            from PIL import Image, ImageTk
            image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            photo = ImageTk.PhotoImage(image)

            canvas = win._preview_canvas
            canvas.delete("all")
            canvas.create_image(0, 0, anchor="nw", image=photo)
            canvas.image = photo
            win._preview_image = photo

            canvas.configure(scrollregion=(0, 0, pix.width, pix.height))
            win._preview_page_var.set(
                f"PAGE {page_no + 1} OF {len(pdf)}   •   ZOOM {int(win._preview_zoom * 100)}%"
            )
            canvas.xview_moveto(0)
            canvas.yview_moveto(0)
        except Exception as ex:
            messagebox.showerror("PREVIEW ERROR", f"COULD NOT RENDER PAGE:\n{ex}")

    def _preview_pdf_zoom(self, win, change):
        if not win.winfo_exists():
            return
        win._preview_zoom = max(0.50, min(3.00, win._preview_zoom + change))
        self._preview_pdf_page(win, 0, absolute=True)

    def _preview_pdf_fit(self, win):
        if not win.winfo_exists():
            return
        pdf = getattr(win, "_preview_pdf", None)
        canvas = getattr(win, "_preview_canvas", None)
        if pdf is None or canvas is None or len(pdf) == 0:
            return

        try:
            page = pdf.load_page(win._preview_page)
            rect = page.rect
            canvas.update_idletasks()
            available_w = max(200, canvas.winfo_width() - 20)
            available_h = max(200, canvas.winfo_height() - 20)
            win._preview_zoom = min(
                available_w / rect.width,
                available_h / rect.height
            )
            win._preview_zoom = max(0.25, min(3.00, win._preview_zoom))
            self._preview_pdf_page(win, 0, absolute=True)
        except Exception as ex:
            messagebox.showerror("PREVIEW ERROR", f"COULD NOT FIT PAGE:\n{ex}")

    def generate_selected_report(self):
        l = self.selected_report_learner()
        if not l:
            messagebox.showinfo("SELECT LEARNER", "SELECT A LEARNER FIRST.")
            return
        if not self.current_exam:
            messagebox.showinfo("EXAM SET", "SELECT AN EXAM SET FIRST.")
            return
        try:
            p = self.make_report_pdf(l)
            messagebox.showinfo("REPORT GENERATED", f"REPORT CARD CREATED:\n{p}")
            self.open_path(p)
        except Exception as ex:
            messagebox.showerror("REPORT ERROR", f"COULD NOT GENERATE SELECTED REPORT:\n{ex}")

    def generate_all_reports(self):
        if not self.current_exam:
            messagebox.showinfo("EXAM SET", "SELECT AN EXAM SET FIRST.")
            return
        try:
            e = self.db.conn.execute("SELECT * FROM exams WHERE id=?", (self.current_exam,)).fetchone()
            if not e:
                messagebox.showerror("EXAM SET", "THE SELECTED EXAM SET COULD NOT BE FOUND.")
                return
            cls = self.active_class_filter() or str(e["class_name"]).strip().upper()
            rows = self.db.conn.execute(
                "SELECT * FROM learners WHERE active=1 AND class_name=? ORDER BY learner_no", (cls,)
            ).fetchall()
            if not rows:
                messagebox.showinfo("NO LEARNERS", f"NO ACTIVE LEARNERS FOUND FOR {cls}.")
                return
            failures = []
            for l in rows:
                try:
                    self.make_report_pdf(l)
                except Exception as ex:
                    failures.append(f"{l['name']}: {ex}")
            if failures:
                messagebox.showwarning(
                    "REPORTS COMPLETED WITH ERRORS",
                    f"CREATED {len(rows)-len(failures)} OF {len(rows)} REPORTS.\n\n" + "\n".join(failures[:8])
                )
            else:
                messagebox.showinfo("COMPLETE", f"{len(rows)} REPORT CARDS CREATED IN:\n{REPORT_DIR}")
            self.open_path(REPORT_DIR)
        except Exception as ex:
            messagebox.showerror("REPORT ERROR", f"COULD NOT GENERATE REPORTS:\n{ex}")

    def make_report_pdf(self,l):
        # Report card layout matched to the supplied Reports Nursery/Lower/Upper Primary PDFs:
        # A4 portrait, three learner cards per page, school logo/header, black subject header,
        # compact result block and dashed separator.
        _ensure_reportlab()
        from reportlab.lib.pagesizes import A4
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage, KeepTogether
        from reportlab.lib import colors
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.enums import TA_CENTER
        from reportlab.lib.units import mm

        e=self.db.conn.execute("SELECT * FROM exams WHERE id=?",(self.current_exam,)).fetchone()
        d=self.engine.result_details(self.current_exam,l["id"])
        pos,den=self.engine.ranking(self.current_exam,l["id"])
        c=self.db.conn.execute("SELECT * FROM comments WHERE exam_id=? AND learner_id=?",(self.current_exam,l["id"])).fetchone()
        safe=re.sub(r"[^A-Za-z0-9]+","_",l["name"]).strip("_")
        path=REPORT_DIR/f"{int(l['learner_no']):04d}_{safe}_{e['term']}_{e['academic_year']}.pdf"

        doc=SimpleDocTemplate(str(path),pagesize=A4,rightMargin=14*mm,leftMargin=14*mm,topMargin=8*mm,bottomMargin=8*mm)
        styles=getSampleStyleSheet()
        title=ParagraphStyle("rtitle",parent=styles["Normal"],fontName="Helvetica-Bold",fontSize=10.5,leading=12,alignment=TA_CENTER)
        normal=ParagraphStyle("rnormal",parent=styles["Normal"],fontSize=8.2,leading=10)
        bold=ParagraphStyle("rbold",parent=normal,fontName="Helvetica-Bold")
        head=ParagraphStyle("rhead",parent=normal,fontName="Helvetica-Bold",alignment=TA_CENTER,textColor=colors.white,fontSize=7.4,leading=8)
        center=ParagraphStyle("rcenter",parent=normal,alignment=TA_CENTER)
        story=[]

        school=self.db.setting("school_name",SCHOOL_DEFAULT)
        motto=self.db.setting("motto",MOTTO_DEFAULT)
        report_title="RESULTS FOR THE END OF TERM ASSESSMENT EXAMINATIONS"
        term=str(e["term"] or "").title()
        year=str(e["academic_year"] or "")
        cls=str(l["class_name"] or "")
        idx=display_index_no(l["learner_no"], l["class_name"])

        header=[]
        if LOGO_PATH.exists():
            logo=RLImage(str(LOGO_PATH),width=24*mm,height=16*mm)
            logo.hAlign="LEFT"
            header.append([logo, Paragraph(f"<b>{report_title}</b>",title), Paragraph(f"Year: <b>{year}</b>",bold)])
            ht=Table(header,colWidths=[28*mm,118*mm,30*mm])
        else:
            header.append([Paragraph(f"<b>{school}</b><br/>{motto}",bold),Paragraph(f"<b>{report_title}</b>",title),Paragraph(f"Year: <b>{year}</b>",bold)])
            ht=Table(header,colWidths=[45*mm,101*mm,30*mm])
        ht.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"MIDDLE"),("ALIGN",(2,0),(2,0),"RIGHT"),("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0),("TOPPADDING",(0,0),(-1,-1),0),("BOTTOMPADDING",(0,0),(-1,-1),0)]))

        info=Table([
            [Paragraph("Class:",normal),Paragraph(f"<b>{cls}</b>",normal),Paragraph("Term:",normal),Paragraph(f"<b>{term}</b>",normal),Paragraph(f"Year: <b>{year}</b>",bold)],
            [Paragraph("Learner Name",normal),Paragraph(f"<b>{l['name']}</b>",bold),Paragraph("Index No.",normal),Paragraph(f"<b>{idx}</b>",bold),""]
        ],colWidths=[20*mm,86*mm,20*mm,38*mm,18*mm])
        info.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"MIDDLE"),("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0),("TOPPADDING",(0,0),(-1,-1),1),("BOTTOMPADDING",(0,0),(-1,-1),1)]))

        subjects=self.engine.subjects(l["section"], l["class_name"])
        data=[[Paragraph("SUBJECT",head),Paragraph("Marks",head),Paragraph("Agg",head),Paragraph("Agg in Words",head),Paragraph("Remarks",head),Paragraph("Initials",head)]]
        for sub in subjects:
            m=d["scores"].get(sub); gn=d["grade_numbers"].get(sub); r=d["remarks"].get(sub,"Missed Exam")
            words=self.engine.number_to_words(gn) if gn is not None else ""
            initials=""
            # Prefer configured subject teacher initials when available.
            try:
                sr=self.db.conn.execute("SELECT initials FROM subjects WHERE UPPER(name)=UPPER(?) LIMIT 1",(sub,)).fetchone()
                if sr and sr["initials"]: initials=str(sr["initials"])
            except Exception: pass
            data.append([sub,"" if m is None else f"{float(m):.0f}","" if gn is None else str(gn),words,r,initials])
        total=d["total"]
        agg=d["total_aggregate"]
        result="" if agg is None else ("1" if (d.get("division") or "") in ("1","I") else "2" if (d.get("division") or "") in ("2","II") else str(d.get("division") or ""))
        result_row=[["*****",Paragraph("<b>RESULT</b>",center),Paragraph(f"<b>{result}</b>",center),"*****",Paragraph("<b>GRADE AGGREGATE</b>",center),Paragraph("<b>"+("" if agg is None else str(agg))+"</b>",center)]]
        remarks=(c["teacher_comment"] if c else "") if c else ""
        result_tbl=Table(result_row,colWidths=[25*mm,30*mm,18*mm,30*mm,45*mm,25*mm])
        result_tbl.setStyle(TableStyle([("ALIGN",(0,0),(-1,-1),"CENTER"),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0),("TOPPADDING",(0,0),(-1,-1),2),("BOTTOMPADDING",(0,0),(-1,-1),2)]))
        ct=Table([[Paragraph("Class Teacher's Remarks: ................................................................................................",normal),Paragraph("Signature:........................",normal)]],colWidths=[145*mm,28*mm])
        ct.setStyle(TableStyle([("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0),("TOPPADDING",(0,0),(-1,-1),1),("BOTTOMPADDING",(0,0),(-1,-1),1)]))
        sep=Table([["— — — — — — — — — — — — — — — — — — — — — — — — — — — — — — — — — — — — — —"]],colWidths=[173*mm])
        sep.setStyle(TableStyle([("FONTNAME",(0,0),(-1,-1),"Helvetica"),("FONTSIZE",(0,0),(-1,-1),7),("ALIGN",(0,0),(-1,-1),"CENTER"),("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0)]))
        card=[ht,info,Table(data,colWidths=[62*mm,20*mm,17*mm,32*mm,30*mm,12*mm],repeatRows=1),result_tbl,ct,sep]
        st=card[2]
        st.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.black),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),0.35,colors.black),("FONTNAME",(0,1),(-1,-1),"Helvetica"),("FONTSIZE",(0,1),(-1,-1),7.2),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("ALIGN",(1,1),(3,-1),"CENTER"),("LEFTPADDING",(0,0),(-1,-1),2),("RIGHTPADDING",(0,0),(-1,-1),2),("TOPPADDING",(0,0),(-1,-1),2.2),("BOTTOMPADDING",(0,0),(-1,-1),2.2)]))
        story.append(KeepTogether(card))
        doc.build(story)
        return path

    def preview_class_report(self):
        """Generate the class mark sheet and display it in the built-in PDF preview."""
        if not self.current_exam:
            messagebox.showinfo("EXAM SET", "SELECT AN EXAM SET FIRST.")
            return
        try:
            self.generate_class_report()
            e = self.db.conn.execute(
                "SELECT * FROM exams WHERE id=?", (self.current_exam,)
            ).fetchone()
            cls = self.active_class_filter() or str(e["class_name"]).strip().upper()
            safe_cls = re.sub(r"[^A-Za-z0-9]+", "_", str(cls).upper()).strip("_")
            path = REPORT_DIR / f"CLASS_MARKSHEET_{safe_cls}_{e['term']}_{e['academic_year']}.pdf"
            if path.exists():
                self._show_pdf_preview(path, title=f"MARK SHEET PREVIEW - {cls}")
            else:
                messagebox.showerror("PREVIEW ERROR", "THE GENERATED MARK SHEET PDF COULD NOT BE FOUND.")
        except Exception as ex:
            messagebox.showerror("PREVIEW ERROR", f"COULD NOT PREVIEW MARK SHEET:\n{ex}")

    def generate_class_report(self):
        try:
            """Generate the class performance mark sheet in the same A4 portrait structure as the supplied mark sheets."""
            if not self.current_exam:
                messagebox.showinfo("EXAM SET","SELECT AN EXAM SET FIRST."); return
            e=self.db.conn.execute("SELECT * FROM exams WHERE id=?",(self.current_exam,)).fetchone()
            if not e: messagebox.showerror("EXAM SET","THE SELECTED EXAM SET COULD NOT BE FOUND."); return
            cls=self.active_class_filter() or str(e["class_name"]).strip().upper()
            rows=self.db.conn.execute("SELECT * FROM learners WHERE active=1 AND class_name=? ORDER BY learner_no",(cls,)).fetchall()
            if not rows: messagebox.showinfo("NO LEARNERS",f"NO ACTIVE LEARNERS FOUND FOR {cls}."); return
            _ensure_reportlab()
            _ensure_reportlab()
            from reportlab.lib.pagesizes import A4
            from reportlab.platypus import SimpleDocTemplate,Paragraph,Spacer,Table,TableStyle,PageBreak,Image as RLImage
            from reportlab.lib import colors
            from reportlab.lib.styles import getSampleStyleSheet,ParagraphStyle
            from reportlab.lib.enums import TA_CENTER,TA_RIGHT
            from reportlab.lib.units import mm

            def grade(m):
                if m is None:return ""
                try:n=float(m)
                except:return ""
                return "D1" if n>=90 else "D2" if n>=80 else "C3" if n>=70 else "C4" if n>=60 else "C5" if n>=55 else "C6" if n>=50 else "P7" if n>=45 else "P8" if n>=40 else "F9"
            def agg(m): return {"D1":1,"D2":2,"C3":3,"C4":4,"C5":5,"C6":6,"P7":7,"P8":8,"F9":9}.get(grade(m),"")
            ck=cls.upper().replace(".","")
            if "TOP" in ck or "NURS" in ck: subjects=[("Eng","ENGLISH"),("Numbers","NUMBERS"),("Reading","READING"),("GK","GENERAL KNOWLEDGE")]
            elif any(ck.startswith(x) for x in ("P4","P5","P6","P7")):
                subjects=[("Mathematics","MATHEMATICS"),("English","ENGLISH"),("Science","SCIENCE"),("Social Studies","SOCIAL STUDIES")]
            else: subjects=[("Eng","ENGLISH"),("Math","MATHEMATICS"),("Sci","SCIENCE"),("SST","SST")]

            data=[]
            for l in rows:
                details=self.engine.result_details(self.current_exam,l["id"])
                marks=[]
                aliases={"ENGLISH":["english","eng"],"NUMBERS":["numbers","math"],"READING":["reading"],"GENERAL KNOWLEDGE":["gk","general knowledge"],"MATHEMATICS":["math","mathematics"],"SCIENCE":["science","sci","basic science"],"SOCIAL STUDIES":["social studies","sst","soc"]}
                for _,label in subjects:
                    found=None
                    for k in aliases.get(label,[label.lower()]):
                        if k in details and details[k] is not None: found=details[k]; break
                    if found is None:
                        try:
                            rr=self.db.conn.execute("SELECT mark FROM scores WHERE exam_id=? AND learner_id=? AND UPPER(subject)=UPPER(?) LIMIT 1",(self.current_exam,l["id"],label)).fetchone()
                            if rr: found=rr["mark"]
                        except Exception: pass
                    try: marks.append(float(found) if found is not None else None)
                    except: marks.append(None)
                total=sum(x for x in marks if x is not None); aggs=[agg(x) for x in marks if x is not None]; at=sum(aggs)
                div=""
                if len(aggs)==len(subjects) and aggs:
                    div="1" if at<=len(subjects)*2 else "2" if at<=len(subjects)*4 else "3" if at<=len(subjects)*6 else "4" if at<=len(subjects)*8 else "U"
                data.append((l,marks,total,at,div))
            data.sort(key=lambda x:(x[3] if x[3] else 9999,-x[2],x[0]["learner_no"]))
            positions={}
            last=None; pos=0
            for i,item in enumerate(data,1):
                k=(item[3],item[2])
                if k!=last: pos=i; last=k
                positions[item[0]["id"]]=pos

            safe_cls=re.sub(r"[^A-Za-z0-9]+","_",cls).strip("_")
            path=REPORT_DIR/f"CLASS_MARKSHEET_{safe_cls}_{e['term']}_{e['academic_year']}.pdf"
            styles=getSampleStyleSheet(); title=ParagraphStyle("mt",parent=styles["Normal"],fontName="Helvetica-Bold",fontSize=12,leading=14,alignment=TA_CENTER); small=ParagraphStyle("ms",parent=styles["Normal"],fontSize=7,leading=8); head=ParagraphStyle("mh",parent=small,fontName="Helvetica-Bold",alignment=TA_CENTER,textColor=colors.white); right=ParagraphStyle("mr",parent=small,fontName="Helvetica-Bold",alignment=TA_RIGHT)
            doc=SimpleDocTemplate(str(path),pagesize=A4,leftMargin=7*mm,rightMargin=7*mm,topMargin=7*mm,bottomMargin=8*mm)
            story=[]
            school=self.db.setting("school_name",SCHOOL_DEFAULT); motto=self.db.setting("motto",MOTTO_DEFAULT)
            if LOGO_PATH.exists():
                h=Table([[RLImage(str(LOGO_PATH),width=31*mm,height=18*mm),"",Paragraph(f"END OF TERM {str(e['term']).upper()} RESULTS {e['academic_year']}<br/><font size='8'>INTERNAL SET</font><br/><font size='8'>{cls}</font>",right)]],colWidths=[45*mm,88*mm,50*mm])
            else:
                h=Table([[Paragraph(f"<b>{school}</b><br/><font size='7'>{motto}</font>",small),"",Paragraph(f"END OF TERM {str(e['term']).upper()} RESULTS {e['academic_year']}<br/><font size='8'>INTERNAL SET</font><br/><font size='8'>{cls}</font>",right)]],colWidths=[45*mm,88*mm,50*mm])
            h.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"MIDDLE"),("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0),("TOPPADDING",(0,0),(-1,-1),0),("BOTTOMPADDING",(0,0),(-1,-1),0)])); story += [h,Spacer(1,2*mm)]
            hdr=[Paragraph("Name",head)]
            for short,_ in subjects: hdr += [Paragraph(short,head),Paragraph("Agg",head)]
            hdr += [Paragraph("Total Marks",head),Paragraph("Total Agg",head),Paragraph("Division",head)]
            td=[hdr]
            for l,marks,total,at,div in data:
                row=[Paragraph(str(l["name"]),small)]
                for m in marks: row += [Paragraph("" if m is None else f"{m:.0f}",small),Paragraph("" if m is None else grade(m),small)]
                row += [Paragraph(f"{total:.0f}" if any(x is not None for x in marks) else "",small),Paragraph(str(at) if all(x is not None for x in marks) else "",small),Paragraph(div,small)]
                td.append(row)
            widths=[52*mm]
            for _ in subjects: widths += [12*mm,9*mm]
            widths += [17*mm,15*mm,17*mm]
            t=Table(td,colWidths=widths,repeatRows=1)
            t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.black),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.35,colors.black),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("FONTNAME",(0,1),(-1,-1),"Helvetica"),("ALIGN",(1,1),(-1,-1),"CENTER"),("LEFTPADDING",(0,0),(-1,-1),2),("RIGHTPADDING",(0,0),(-1,-1),2),("TOPPADDING",(0,0),(-1,-1),2.8),("BOTTOMPADDING",(0,0),(-1,-1),2.8)])); story += [t,PageBreak()]

            story.append(Paragraph("GRADING SCALE",title)); scale=[["D1","D2","C3","C4","C5","C6","P7","P8","F9"],["90-100","80-89","70-79","60-69","55-59","50-54","45-49","40-44","0-39"]]
            st=Table(scale,colWidths=[19*mm]*9); st.setStyle(TableStyle([("GRID",(0,0),(-1,-1),.35,colors.black),("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("ALIGN",(0,0),(-1,-1),"CENTER"),("FONTSIZE",(0,0),(-1,-1),7)])); story += [st,Spacer(1,4*mm)]
            gh=["SUBJECT","D1","D2","C3","C4","C5","C6","P7","P8","F9"]; ar=[gh]; keys=gh[1:]
            for si,(short,_) in enumerate(subjects):
                counts={k:0 for k in keys}
                for _,marks,*_ in data:
                    g=grade(marks[si]) if si<len(marks) else ""; 
                    if g in counts: counts[g]+=1
                ar.append([short]+[str(counts[k]) for k in keys])
            at=Table(ar,colWidths=[30*mm]+[15*mm]*9); at.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.black),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.35,colors.black),("ALIGN",(0,0),(-1,-1),"CENTER"),("FONTSIZE",(0,0),(-1,-1),6.5)]))
            divc={str(i):0 for i in range(1,5)}; divc["U"]=0
            for x in data:
                if x[4] in divc: divc[x[4]]+=1
            perf=[["GENERAL PERFORMANCE","", "", ""],["Division 1",divc["1"],f"{divc['1']/len(data)*100:.1f}%" if data else "0.0%",""],["Division 2",divc["2"],f"{divc['2']/len(data)*100:.1f}%" if data else "0.0%",""],["Division 3",divc["3"],f"{divc['3']/len(data)*100:.1f}%" if data else "0.0%",""],["Division 4",divc["4"],f"{divc['4']/len(data)*100:.1f}%" if data else "0.0%",""],["Division U",divc["U"],f"{divc['U']/len(data)*100:.1f}%" if data else "0.0%",""]]
            pt=Table(perf,colWidths=[35*mm,15*mm,25*mm,15*mm]); pt.setStyle(TableStyle([("SPAN",(0,0),(-1,0)),("BACKGROUND",(0,0),(-1,0),colors.black),("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("GRID",(0,0),(-1,-1),.35,colors.black),("ALIGN",(1,1),(-1,-1),"CENTER"),("FONTSIZE",(0,0),(-1,-1),7)]))
            combo=Table([[at,pt]],colWidths=[105*mm,90*mm]); combo.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"TOP"),("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0)])); story += [Paragraph("SUBJECT ANALYSIS",title),combo,Spacer(1,5*mm),Paragraph(f"<b>Total number of Learners</b>                                      <b>{len(data)}</b>",small),Spacer(1,8*mm),Paragraph("<b>SUBJECT TEACHER'S NAME</b>",small)]
            doc.build(story)
            messagebox.showinfo("MARK SHEET GENERATED",f"CLASS PERFORMANCE MARK SHEET CREATED:\n{path}"); self.open_path(path)

        except Exception as ex:
            messagebox.showerror("REPORT ERROR", f"COULD NOT GENERATE CLASS PERFORMANCE MARK SHEET:\n{ex}")
    def grading_tab(self):
        f=self.add_tab("GRADING");self.grading_frame=f
        bar=ttk.Frame(f);bar.pack(fill="x");ttk.Button(bar,text="ADD GRADE",command=self.add_grade).pack(side="left");ttk.Button(bar,text="EDIT SELECTED",command=self.edit_grade).pack(side="left",padx=4);ttk.Button(bar,text="DELETE SELECTED",command=self.delete_grade).pack(side="left",padx=4)
        self.grade_tree=ttk.Treeview(f,columns=("min","max","grade","remark"),show="headings")
        for c,h,w in [("min","MIN MARK",120),("max","MAX MARK",120),("grade","GRADE",120),("remark","REMARK",350)]:self.grade_tree.heading(c,text=h);self.grade_tree.column(c,width=w)
        self.grade_tree.pack(fill="both",expand=True,pady=10);self.refresh_grades()

    def refresh_grades(self):
        if not hasattr(self,"grade_tree"):return
        for x in self.grade_tree.get_children():self.grade_tree.delete(x)
        for r in self.db.conn.execute("SELECT * FROM grading ORDER BY min_mark DESC"):self.grade_tree.insert("","end",iid=str(r["id"]),values=(r["min_mark"],r["max_mark"],r["grade"],r["remark"]))

    def add_grade(self):self.grade_form()
    def edit_grade(self):
        sel=self.grade_tree.selection()
        if sel:self.grade_form(self.db.conn.execute("SELECT * FROM grading WHERE id=?",(int(sel[0]),)).fetchone())
    def grade_form(self,row=None):
        w=self._open_fullpage("GRADE");vars={k:tk.StringVar(value=str(row[k]) if row else "") for k in ["min_mark","max_mark","grade","remark"]}
        for i,(k,l) in enumerate([( "min_mark","MIN MARK"),("max_mark","MAX MARK"),("grade","GRADE"),("remark","REMARK")]):ttk.Label(w,text=l).pack(anchor="w",padx=20,pady=(12,2));ttk.Entry(w,textvariable=vars[k],width=40).pack(anchor="w",padx=20)
        def save():
            try:a=float(vars["min_mark"].get());b=float(vars["max_mark"].get());assert 0<=a<=b<=100
            except:messagebox.showwarning("INVALID","MARK RANGE MUST BE BETWEEN 0 AND 100.");return
            if row:self.db.conn.execute("UPDATE grading SET min_mark=?,max_mark=?,grade=?,remark=? WHERE id=?",(a,b,vars["grade"].get().upper(),vars["remark"].get().upper(),row["id"]))
            else:self.db.conn.execute("INSERT INTO grading(min_mark,max_mark,grade,remark) VALUES(?,?,?,?)",(a,b,vars["grade"].get().upper(),vars["remark"].get().upper()))
            self.db.conn.commit();self.refresh_grades();w.destroy()
        ttk.Button(w,text="SAVE",command=save).pack(fill="x",padx=20,pady=18)
    def delete_grade(self):
        sel=self.grade_tree.selection()
        if sel and messagebox.askyesno("CONFIRM","DELETE SELECTED GRADE?"):self.db.conn.execute("DELETE FROM grading WHERE id=?",(int(sel[0]),));self.db.conn.commit();self.refresh_grades()

    def assignment_tab(self):
        f=self.add_tab("SUBJECT TEACHERS")
        bar=ttk.Frame(f); bar.pack(fill="x")
        ttk.Button(bar,text="ADD / EDIT SELECTED",command=self.assignment_form).pack(side="left")
        ttk.Button(bar,text="DELETE SELECTED",command=self.delete_assignment).pack(side="left",padx=4)
        self.assignment_tree=ttk.Treeview(f,columns=("id","section","subject","teacher","active"),show="headings")
        for c,h,w in [("id","ID",60),("section","SECTION",180),("subject","SUBJECT",220),("teacher","SUBJECT TEACHER",300),("active","ACTIVE",90)]:
            self.assignment_tree.heading(c,text=h);self.assignment_tree.column(c,width=w)
        self.assignment_tree.pack(fill="both",expand=True,pady=10);self.refresh_assignments()

    def refresh_assignments(self):
        if not hasattr(self,"assignment_tree"): return
        for x in self.assignment_tree.get_children(): self.assignment_tree.delete(x)
        for r in self.db.conn.execute("SELECT * FROM subject_teachers ORDER BY section,subject"):
            self.assignment_tree.insert("","end",iid=str(r["id"]),values=(r["id"],r["section"],r["subject"],r["teacher"],"YES" if r["active"] else "NO"))

    def assignment_form(self):
        sel=self.assignment_tree.selection()
        row=self.db.conn.execute("SELECT * FROM subject_teachers WHERE id=?",(int(sel[0]),)).fetchone() if sel else None
        w=self._open_fullpage("SUBJECT TEACHER")
        sec=tk.StringVar(value=row["section"] if row else "LOWER PRIMARY");sub=tk.StringVar(value=row["subject"] if row else "");tea=tk.StringVar(value=row["teacher"] if row else "");active=tk.BooleanVar(value=bool(row["active"]) if row else True)
        for var,label in [(sec,"SECTION"),(sub,"SUBJECT"),(tea,"TEACHER")]:
            ttk.Label(w,text=label).pack(anchor="w",padx=20,pady=(15,2))
            if var is sec: ttk.Combobox(w,textvariable=var,values=["LOWER PRIMARY","NURSERY"],state="readonly",width=38).pack(anchor="w",padx=20)
            else: ttk.Entry(w,textvariable=var,width=40).pack(anchor="w",padx=20)
        ttk.Checkbutton(w,text="ACTIVE",variable=active).pack(anchor="w",padx=20,pady=8)
        def save():
            if not sub.get().strip(): return
            try:
                if row:self.db.conn.execute("UPDATE subject_teachers SET section=?,subject=?,teacher=?,active=? WHERE id=?",(sec.get(),sub.get().strip().upper(),tea.get().strip().upper(),int(active.get()),row["id"]))
                else:self.db.conn.execute("INSERT INTO subject_teachers(section,subject,teacher,active) VALUES(?,?,?,?)",(sec.get(),sub.get().strip().upper(),tea.get().strip().upper(),int(active.get())))
                self.db.conn.commit();self.refresh_assignments();w.destroy()
            except Exception as ex:messagebox.showerror("SAVE ERROR",str(ex))
        ttk.Button(w,text="SAVE",command=save).pack(fill="x",padx=20,pady=15)

    def delete_assignment(self):
        sel=self.assignment_tree.selection()
        if sel and messagebox.askyesno("CONFIRM","DELETE SELECTED SUBJECT TEACHER?"):
            self.db.conn.execute("DELETE FROM subject_teachers WHERE id=?",(int(sel[0]),));self.db.conn.commit();self.refresh_assignments()

    def initials_tab(self):
        f=self.add_tab("TEACHER INITIALS")
        bar=ttk.Frame(f);bar.pack(fill="x")
        ttk.Button(bar,text="ADD / EDIT SELECTED",command=self.initial_form).pack(side="left")
        ttk.Button(bar,text="DELETE SELECTED",command=self.delete_initial).pack(side="left",padx=4)
        self.initial_tree=ttk.Treeview(f,columns=("id","subject","initials"),show="headings")
        for c,h,w in [("id","ID",70),("subject","SUBJECT",300),("initials","TEACHER INITIALS",250)]:
            self.initial_tree.heading(c,text=h);self.initial_tree.column(c,width=w)
        self.initial_tree.pack(fill="both",expand=True,pady=10);self.refresh_initials()

    def refresh_initials(self):
        if not hasattr(self,"initial_tree"): return
        for x in self.initial_tree.get_children():self.initial_tree.delete(x)
        for r in self.db.conn.execute("SELECT * FROM teacher_initials ORDER BY subject"):
            self.initial_tree.insert("","end",iid=str(r["id"]),values=(r["id"],r["subject"],r["initials"]))

    def initial_form(self):
        sel=self.initial_tree.selection()
        row=self.db.conn.execute("SELECT * FROM teacher_initials WHERE id=?",(int(sel[0]),)).fetchone() if sel else None
        w=self._open_fullpage("TEACHER INITIALS")
        sub=tk.StringVar(value=row["subject"] if row else "");ini=tk.StringVar(value=row["initials"] if row else "")
        for var,label in [(sub,"SUBJECT"),(ini,"INITIALS")]:
            ttk.Label(w,text=label).pack(anchor="w",padx=20,pady=(15,2));ttk.Entry(w,textvariable=var,width=35).pack(anchor="w",padx=20)
        def save():
            try:
                if row:self.db.conn.execute("UPDATE teacher_initials SET subject=?,initials=? WHERE id=?",(sub.get().strip().upper(),ini.get().strip().upper(),row["id"]))
                else:self.db.conn.execute("INSERT INTO teacher_initials(subject,initials) VALUES(?,?)",(sub.get().strip().upper(),ini.get().strip().upper()))
                self.db.conn.commit();self.refresh_initials();w.destroy()
            except Exception as ex:messagebox.showerror("SAVE ERROR",str(ex))
        ttk.Button(w,text="SAVE",command=save).pack(fill="x",padx=20,pady=15)

    def delete_initial(self):
        sel=self.initial_tree.selection()
        if sel and messagebox.askyesno("CONFIRM","DELETE SELECTED INITIAL?"):
            self.db.conn.execute("DELETE FROM teacher_initials WHERE id=?",(int(sel[0]),));self.db.conn.commit();self.refresh_initials()

    def user_levels_tab(self):
        f=self.add_tab("USER LEVELS")
        bar=ttk.Frame(f);bar.pack(fill="x")
        ttk.Button(bar,text="ADD / EDIT SELECTED",command=self.level_form).pack(side="left")
        ttk.Button(bar,text="DELETE SELECTED",command=self.delete_level).pack(side="left",padx=4)
        self.level_tree=ttk.Treeview(f,columns=("id","department","description"),show="headings")
        for c,h,w in [("id","DEPARTMENT ID",120),("department","DEPARTMENT",220),("description","DESCRIPTION",350)]:
            self.level_tree.heading(c,text=h);self.level_tree.column(c,width=w)
        self.level_tree.pack(fill="both",expand=True,pady=10);self.refresh_levels()

    def refresh_levels(self):
        if not hasattr(self,"level_tree"):return
        for x in self.level_tree.get_children():self.level_tree.delete(x)
        for r in self.db.conn.execute("SELECT * FROM user_levels ORDER BY department_id"):
            self.level_tree.insert("","end",iid=str(r["department_id"]),values=(r["department_id"],r["department"],r["description"]))

    def level_form(self):
        sel=self.level_tree.selection()
        row=self.db.conn.execute("SELECT * FROM user_levels WHERE department_id=?",(int(sel[0]),)).fetchone() if sel else None
        w=self._open_fullpage("USER LEVEL")
        did=tk.StringVar(value=str(row["department_id"]) if row else "");dep=tk.StringVar(value=row["department"] if row else "");desc=tk.StringVar(value=row["description"] if row else "")
        for var,label in [(did,"DEPARTMENT ID"),(dep,"DEPARTMENT"),(desc,"DESCRIPTION")]:
            ttk.Label(w,text=label).pack(anchor="w",padx=20,pady=(15,2));ttk.Entry(w,textvariable=var,width=40).pack(anchor="w",padx=20)
        def save():
            try:
                n=int(did.get())
                if row:self.db.conn.execute("UPDATE user_levels SET department_id=?,department=?,description=? WHERE department_id=?",(n,dep.get().strip().upper(),desc.get().strip(),row["department_id"]))
                else:self.db.conn.execute("INSERT INTO user_levels(department_id,department,description) VALUES(?,?,?)",(n,dep.get().strip().upper(),desc.get().strip()))
                self.db.conn.commit();self.refresh_levels();w.destroy()
            except Exception as ex:messagebox.showerror("SAVE ERROR",str(ex))
        ttk.Button(w,text="SAVE",command=save).pack(fill="x",padx=20,pady=15)

    def delete_level(self):
        sel=self.level_tree.selection()
        if sel and messagebox.askyesno("CONFIRM","DELETE SELECTED USER LEVEL?"):
            self.db.conn.execute("DELETE FROM user_levels WHERE department_id=?",(int(sel[0]),));self.db.conn.commit();self.refresh_levels()

    def settings_tab(self):
        f=self.add_tab("SETTINGS");self.settings_frame=f
        left=ttk.LabelFrame(f,text="SCHOOL DETAILS",padding=15);left.pack(side="left",fill="both",expand=True,padx=5)
        keys=[("school_name","SCHOOL NAME"),("motto","MOTTO"),("school_code","SCHOOL CODE"),("address","ADDRESS"),("telephone","TELEPHONE"),("email","EMAIL"),("headteacher","HEADTEACHER"),("report_title","REPORT TITLE"),("report_footer","REPORT FOOTER")];self.setting_entries={}
        for i,(k,l) in enumerate(keys):ttk.Label(left,text=l).grid(row=i,column=0,sticky="w",pady=5);e=ttk.Entry(left,width=50);e.insert(0,self.db.setting(k));e.grid(row=i,column=1,pady=5);self.setting_entries[k]=e
        ttk.Button(left,text="SAVE SCHOOL SETTINGS",command=self.save_settings).grid(row=len(keys),column=0,columnspan=2,sticky="ew",pady=12)
        right=ttk.LabelFrame(f,text="DATABASE / BACKUP / FOLDERS",padding=15);right.pack(side="left",fill="both",expand=True,padx=5)
        ttk.Label(right,text="ALL CHANGES ARE COMMITTED TO THE DATABASE WHEN SAVED.\nTHE DATABASE IS STORED OUTSIDE THE PROGRAM CODE.\nTHIS PREVENTS APPLICATION UPDATES FROM OVERWRITING SCHOOL DATA.",justify="left").pack(anchor="w",pady=8)
        for text,cmd in [("BACKUP DATABASE",self.do_backup),("RESTORE DATABASE BACKUP",self.restore_backup),("OPEN DATA FOLDER",lambda:self.open_path(DATA_DIR)),("OPEN BACKUPS FOLDER",lambda:self.open_path(BACKUP_DIR)),("OPEN REPORTS FOLDER",lambda:self.open_path(REPORT_DIR))]:ttk.Button(right,text=text,command=cmd).pack(fill="x",pady=4)
        ttk.Label(right,text=f"APPLICATION VERSION: {APP_VERSION}\nDATABASE: {DB_PATH}",justify="left").pack(anchor="w",pady=20)

    def save_settings(self):
        for k,e in self.setting_entries.items():self.db.set_setting(k,e.get().strip())
        self.db.audit(self.user,"SAVE SETTINGS");messagebox.showinfo("SAVED","SCHOOL SETTINGS SAVED.")

    def restore_backup(self):
        p=filedialog.askopenfilename(initialdir=str(BACKUP_DIR),filetypes=[("Database backups","*.db")])
        if not p:return
        if not messagebox.askyesno("CONFIRM RESTORE","RESTORE THIS BACKUP? CURRENT DATA WILL BE REPLACED."):return
        try:
            self.db.conn.close();shutil.copy2(p,DB_PATH);self.db=DB();self.engine=Engine(self.db);self.db.audit(self.user,"RESTORE BACKUP",Path(p).name);self.refresh_all();messagebox.showinfo("RESTORED","DATABASE RESTORED SUCCESSFULLY.")
        except Exception as ex:messagebox.showerror("RESTORE ERROR",str(ex))

    def users_tab(self):
        f=self.add_tab("USERS")
        if self.role!="ADMIN":
            ttk.Label(f,text="ADMINISTRATOR ONLY.",font=("Segoe UI",14,"bold")).pack(pady=30);return
        bar=ttk.Frame(f);bar.pack(fill="x")
        ttk.Button(bar,text="ADD USER",command=self.add_user).pack(side="left")
        ttk.Button(bar,text="EDIT USER / PERMISSIONS",command=self.edit_user).pack(side="left",padx=4)
        ttk.Button(bar,text="DISABLE USER",command=self.disable_user).pack(side="left",padx=4)
        self.user_tree=ttk.Treeview(f,columns=("id","username","role","department","kind","assigned_class","open","add","edit","delete","active"),show="headings")
        for c,h,w in [("id","ID",60),("username","USERNAME",160),("role","ROLE",90),("department","DEPARTMENT",110),("kind","KIND",90),("assigned_class","ASSIGNED CLASS",130),("open","OPEN",60),("add","ADD",60),("edit","EDIT",60),("delete","DELETE",70),("active","ACTIVE",70)]:
            self.user_tree.heading(c,text=h);self.user_tree.column(c,width=w)
        self.user_tree.pack(fill="both",expand=True,pady=10);self.refresh_users()

    def refresh_users(self):
        if not hasattr(self,"user_tree"):return
        for x in self.user_tree.get_children():self.user_tree.delete(x)
        q="""SELECT u.*,COALESCE(l.department,'') department_name FROM users u
             LEFT JOIN user_levels l ON l.department_id=u.department_id ORDER BY u.username"""
        for r in self.db.conn.execute(q):
            self.user_tree.insert("","end",iid=str(r["id"]),values=(r["id"],r["username"],r["role"],r["department_name"],r["kind"],r["assigned_class"] or "ALL",
                "YES" if r["can_open"] else "NO","YES" if r["can_add"] else "NO","YES" if r["can_edit"] else "NO",
                "YES" if r["can_delete"] else "NO","YES" if r["active"] else "NO"))

    def user_form(self,row=None):
        w=self._open_fullpage("EDIT USER" if row else "ADD USER")
        username=tk.StringVar(value=str(row["username"]) if row else "");role=tk.StringVar(value=str(row["role"]) if row else "TEACHER")
        dept=tk.StringVar(value=str(row["department_id"]) if row else "0");kind=tk.StringVar(value=str(row["kind"]) if row else "User");pw=tk.StringVar()
        assigned_class=tk.StringVar(value=str(row["assigned_class"] or "").strip().upper() if row and "assigned_class" in row.keys() else "")
        perms={k:tk.BooleanVar(value=bool(row[k]) if row else True) for k in ["can_open","can_add","can_edit","can_delete"]}
        for var,label,width in [(username,"USERNAME",38),(dept,"DEPARTMENT ID",15),(kind,"KIND",30)]:
            ttk.Label(w,text=label).pack(anchor="w",padx=20,pady=(15,2));ttk.Entry(w,textvariable=var,width=width).pack(anchor="w",padx=20)
        ttk.Label(w,text="ASSIGNED CLASS (NON-ADMIN USERS)").pack(anchor="w",padx=20,pady=(12,2))
        ttk.Combobox(w,textvariable=assigned_class,values=[""]+EXAM_CLASSES,state="readonly",width=35).pack(anchor="w",padx=20)
        ttk.Label(w,text="ROLE").pack(anchor="w",padx=20,pady=(12,2));ttk.Combobox(w,textvariable=role,values=["ADMIN","TEACHER","VIEWER"],state="readonly",width=35).pack(anchor="w",padx=20)
        ttk.Label(w,text="PASSWORD (LEAVE BLANK TO KEEP CURRENT)").pack(anchor="w",padx=20,pady=(12,2));ttk.Entry(w,textvariable=pw,show="*",width=38).pack(anchor="w",padx=20)
        ttk.Label(w,text="PERMISSIONS").pack(anchor="w",padx=20,pady=(16,4))
        for key,label in [("can_open","OPEN / VIEW"),("can_add","ADD"),("can_edit","EDIT"),("can_delete","DELETE")]:
            ttk.Checkbutton(w,text=label,variable=perms[key]).pack(anchor="w",padx=35,pady=2)
        def save():
            if not username.get().strip():return
            try:
                d=int(dept.get() or 0); vals=(username.get().strip(),role.get().upper(),d,kind.get().strip() or "User",
                    assigned_class.get().strip().upper(),int(perms["can_open"].get()),int(perms["can_add"].get()),int(perms["can_edit"].get()),int(perms["can_delete"].get()))
                if role.get().upper()=="ADMIN": vals=vals[:4]+("",)+vals[5:]
                if row:
                    if pw.get():self.db.conn.execute("UPDATE users SET username=?,role=?,department_id=?,kind=?,assigned_class=?,can_open=?,can_add=?,can_edit=?,can_delete=?,password_hash=? WHERE id=?",vals+(hash_password(pw.get()),row["id"]))
                    else:self.db.conn.execute("UPDATE users SET username=?,role=?,department_id=?,kind=?,assigned_class=?,can_open=?,can_add=?,can_edit=?,can_delete=? WHERE id=?",vals+(row["id"],))
                else:
                    if not pw.get():messagebox.showwarning("PASSWORD","ENTER A PASSWORD.");return
                    insert_user_compat(
                        self.db.conn, vals[0], pw.get(), vals[1],
                        department_id=vals[2], kind=vals[3], assigned_class=vals[4], can_open=vals[5],
                        can_add=vals[6], can_edit=vals[7], can_delete=vals[8]
                    )
                self.db.conn.commit();self.db.audit(self.user,"SAVE USER",username.get());self.refresh_users();w.destroy()
            except Exception as ex:messagebox.showerror("USER ERROR",str(ex))
        ttk.Button(w,text="SAVE USER",command=save).pack(fill="x",padx=20,pady=20)

    def add_user(self):self.user_form()
    def edit_user(self):
        sel=self.user_tree.selection()
        if sel:self.user_form(self.db.conn.execute("SELECT * FROM users WHERE id=?",(int(sel[0]),)).fetchone())
    def disable_user(self):
        sel=self.user_tree.selection()
        if sel and messagebox.askyesno("CONFIRM","DISABLE SELECTED USER?"):
            self.db.conn.execute("UPDATE users SET active=0 WHERE id=?",(int(sel[0]),));self.db.conn.commit();self.refresh_users()

    def help_tab(self):
        f=self.add_tab("HELP");txt=f"""{APP_NAME}  v{APP_VERSION}\n\nMAIN WORKFLOW\n1. EXAM SETUP - create or import an exam category.\n2. LEARNERS - add, edit, deactivate or import learners.\n3. MARKS ENTRY - enter marks directly in the mark cells and use Enter/Tab for multiple entries.\n4. COMMENTS & ATTENDANCE - enter teacher/headteacher comments and attendance.\n5. REPORT CARDS - generate one, all learner reports, or class performance reports.\n6. SETTINGS - edit school details and manage backups.\n7. GRADING - customize mark ranges, grades and remarks.\n8. USERS - administrators can create teacher/viewer accounts.\n\nAUTOMATIC DATABASE SAVING\nEvery Save operation commits changes to the SQLite database immediately.\nThe DATA folder is separate from the program files, so application updates do not overwrite learner records, marks or settings. If the installation folder is not writable, the system automatically uses Windows LocalAppData.\n\nAUTOMATIC LEARNER NUMBERS\nNew learners receive the next available number and are displayed as 0001, 0002, 0003... Duplicate learner numbers are prevented by the database.\n\nBACKUPS\nUse BACKUP NOW regularly. Backups are timestamped and stored in the BACKUPS folder. Restore is available under SETTINGS.\n\nDEFAULT LOGIN\nUSERNAME: admin\nPASSWORD: admin123\nChange this password after installation.""";ttk.Label(f,text=txt,justify="left",font=("Segoe UI",11)).pack(anchor="nw",padx=10,pady=10)

    def do_backup(self):
        try:p=self.db.backup();self.db.audit(self.user,"BACKUP",Path(p).name);messagebox.showinfo("BACKUP COMPLETE",f"BACKUP CREATED:\n{p}")
        except Exception as ex:messagebox.showerror("BACKUP ERROR",str(ex))

    def open_path(self,p):
        p=Path(p);p.mkdir(parents=True,exist_ok=True)
        try:
            if platform.system()=="Windows":os.startfile(str(p))
            elif platform.system()=="Darwin":subprocess.Popen(["open",str(p)])
            else:subprocess.Popen(["xdg-open",str(p)])
        except Exception:messagebox.showinfo("LOCATION",str(p))

    def logout(self):
        self.db.audit(self.user,"LOGOUT");self.user=None;self.role=None;self.current_exam=None;self.login()

    def on_close(self):
        try:self.db.conn.commit();self.db.close()
        finally:self.destroy()



    # ------------------------------------------------------------------
    # BUILT-IN REPORT ENGINE
    # Does not require ReportLab or PyMuPDF.  Reports are drawn directly
    # in Tkinter for preview and a small self-contained PDF writer is used
    # for SAVE/EXPORT/PRINT.
    # ------------------------------------------------------------------
    def _pdf_safe_text(self, value):
        s = "" if value is None else str(value)
        s = s.replace("\r", " ").replace("\n", " ")
        return s.encode("latin-1", "replace").decode("latin-1")

    def _simple_pdf(self, path, pages):
        """Create a small dependency-free PDF from drawing command lists."""
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        objects = []
        objects.append(b"<< /Type /Catalog /Pages 2 0 R >>")
        objects.append(b"<< /Type /Pages /Kids [] /Count 0 >>")
        page_refs = []
        # objects 1=Catalog, 2=Pages. Start at object 3.
        next_obj = 3
        content_refs = []
        for commands in pages:
            stream = "\n".join(commands).encode("latin-1", "replace")
            content_refs.append(next_obj)
            objects.append(b"<< /Length %d >>\nstream\n%s\nendstream" % (len(stream), stream))
            next_obj += 1
            page_refs.append(next_obj)
            # placeholder page object; fill below after count known
            objects.append(b"")
            next_obj += 1

        kids = " ".join(f"{r} 0 R" for r in page_refs)
        objects[1] = f"<< /Type /Pages /Kids [{kids}] /Count {len(page_refs)} >>".encode("ascii")

        # Page objects reference Helvetica font object at the end.
        font_obj = next_obj
        objects.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
        for i, page_ref in enumerate(page_refs):
            content_ref = content_refs[i]
            obj_index = page_ref - 1
            objects[obj_index] = (
                f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
                f"/Resources << /Font << /F1 {font_obj} 0 R >> >> "
                f"/Contents {content_ref} 0 R >>"
            ).encode("ascii")

        out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offsets = [0]
        for n, obj in enumerate(objects, 1):
            offsets.append(len(out))
            out += f"{n} 0 obj\n".encode("ascii")
            out += obj + b"\nendobj\n"
        xref = len(out)
        out += f"xref\n0 {len(objects)+1}\n".encode("ascii")
        out += b"0000000000 65535 f \n"
        for off in offsets[1:]:
            out += f"{off:010d} 00000 n \n".encode("ascii")
        out += (
            f"trailer\n<< /Size {len(objects)+1} /Root 1 0 R >>\n"
            f"startxref\n{xref}\n%%EOF\n"
        ).encode("ascii")
        path.write_bytes(out)
        return path

    def _pdf_text(self, x, y, text, size=10, bold=False):
        t = self._pdf_safe_text(text).replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        font = "/F1"
        return f"BT {font} {size} Tf {x:.1f} {y:.1f} Td ({t}) Tj ET"

    def _pdf_line(self, x1, y1, x2, y2, width=0.5):
        return f"{width} w {x1:.1f} {y1:.1f} m {x2:.1f} {y2:.1f} l S"

    def _report_values(self, learner):
        # Always derive the academic section from the learner class when needed.
        # This prevents old/imported Nursery records from losing English/Reading.
        learner_section = section_for_class(learner["class_name"], learner["section"])
        if learner_section != str(learner["section"] or "").strip().upper():
            try:
                self.db.conn.execute("UPDATE learners SET section=? WHERE id=?", (learner_section, learner["id"]))
                self.db.conn.commit()
            except Exception:
                pass
        e = self.db.conn.execute("SELECT * FROM exams WHERE id=?", (self.current_exam,)).fetchone()
        d = self.engine.result_details(self.current_exam, learner["id"])
        pos, den = self.engine.ranking(self.current_exam, learner["id"])
        c = self.db.conn.execute(
            "SELECT * FROM comments WHERE exam_id=? AND learner_id=?",
            (self.current_exam, learner["id"])
        ).fetchone()
        subjects = self.engine.subjects(learner["section"], learner["class_name"])
        return e, d, pos, den, c, subjects

    def _make_report_pdf_native(self, learner):
        e, d, pos, den, c, subjects = self._report_values(learner)
        safe = re.sub(r"[^A-Za-z0-9]+", "_", str(learner["name"])).strip("_")
        path = REPORT_DIR / f"{int(learner['learner_no']):04d}_{safe}_{e['term']}_{e['academic_year']}.pdf"

        school = self.db.setting("school_name", SCHOOL_DEFAULT)
        motto = self.db.setting("motto", MOTTO_DEFAULT)
        term = str(e["term"] or "").title()
        year = str(e["academic_year"] or "")
        cls = str(learner["class_name"] or "")
        cmds = []
        # A4 portrait: 595 x 842 points.
        cmds += [self._pdf_text(42, 808, school, 16, True),
                 self._pdf_text(42, 792, motto, 8),
                 self._pdf_text(42, 770, "RESULTS FOR THE END OF TERM ASSESSMENT EXAMINATIONS", 11, True),
                 self._pdf_text(42, 752, f"Class: {cls}    Term: {term}    Year: {year}", 9, True),
                 self._pdf_text(42, 736, f"Learner Name: {learner['name']}    Index No.: {display_index_no(learner['learner_no'], learner['class_name'])}", 9, True)]

        left, right = 42, 553
        top, row_h = 710, 25
        widths = [180, 55, 45, 120, 111]
        xs = [left]
        for w in widths: xs.append(xs[-1] + w)
        cmds += [self._pdf_text(left, top+10, "SUBJECT", 8, True),
                 self._pdf_text(xs[1]+18, top+10, "MARKS", 8, True),
                 self._pdf_text(xs[2]+14, top+10, "AGG", 8, True),
                 self._pdf_text(xs[3]+18, top+10, "AGG IN WORDS", 8, True),
                 self._pdf_text(xs[4]+18, top+10, "REMARKS", 8, True)]
        for x in xs:
            cmds.append(self._pdf_line(x, top+18, x, top-(len(subjects)+1)*row_h, .6))
        cmds.append(self._pdf_line(left, top+18, right, top+18, .8))
        y = top - 12
        for sub in subjects:
            m = d["scores"].get(sub)
            gn = d["grade_numbers"].get(sub)
            rem = d["remarks"].get(sub, "Missed Exam")
            words = self.engine.number_to_words(gn) if gn is not None else ""
            vals = [sub, "" if m is None else f"{float(m):.0f}", "" if gn is None else str(gn), words, rem]
            for i, val in enumerate(vals):
                cmds.append(self._pdf_text(xs[i]+3, y, val, 7.5, i == 0))
            cmds.append(self._pdf_line(left, y-7, right, y-7, .35))
            y -= row_h
        y -= 6
        total = d.get("total")
        agg = d.get("total_aggregate")
        div = d.get("division") or ""
        cmds += [self._pdf_text(left, y, f"TOTAL: {'' if total is None else total}", 9, True),
                 self._pdf_text(220, y, f"GRADE AGGREGATE: {'' if agg is None else agg}", 9, True),
                 self._pdf_text(430, y, f"DIVISION: {div}", 9, True),
                 self._pdf_text(left, y-28, f"POSITION: {self.engine.ordinal(pos)} OF {den}", 9, True),
                 self._pdf_text(left, y-50, "CLASS TEACHER'S REMARKS:", 9, True),
                 self._pdf_text(left, y-68, (c["teacher_comment"] if c else "") or "______________________________________________", 8),
                 self._pdf_text(left, y-95, "CLASS TEACHER SIGNATURE: __________________________", 8),
                 self._pdf_text(330, y-95, "HEADTEACHER: __________________________", 8)]
        return self._simple_pdf(path, [cmds])

    def _make_class_pdf_native(self):
        if not self.current_exam:
            return None
        e = self.db.conn.execute("SELECT * FROM exams WHERE id=?", (self.current_exam,)).fetchone()
        cls = self.active_class_filter() or str(e["class_name"]).strip().upper()
        rows = self.db.conn.execute(
            "SELECT * FROM learners WHERE active=1 AND class_name=? ORDER BY learner_no", (cls,)
        ).fetchall()
        if not rows:
            return None

        ck = cls.upper().replace(".", "")
        if "TOP" in ck or "NURS" in ck:
            subjects = [("ENGLISH","ENGLISH"),("NUMBERS","NUMBERS"),("READING","READING"),("GENERAL KNOWLEDGE","GENERAL KNOWLEDGE")]
        elif any(ck.startswith(x) for x in ("P4","P5","P6","P7")):
            subjects = [("MATHEMATICS","MATHEMATICS"),("ENGLISH","ENGLISH"),("SCIENCE","SCIENCE"),("SOCIAL STUDIES","SOCIAL STUDIES")]
        else:
            subjects = [("MATHEMATICS","MATHEMATICS"),("ENGLISH","ENGLISH"),("SCIENCE","SCIENCE"),("SST","SST")]

        def grade(m):
            if m is None: return ""
            try: n=float(m)
            except: return ""
            return "D1" if n>=90 else "D2" if n>=80 else "C3" if n>=70 else "C4" if n>=60 else "C5" if n>=55 else "C6" if n>=50 else "P7" if n>=45 else "P8" if n>=40 else "F9"
        def agg(m):
            return {"D1":1,"D2":2,"C3":3,"C4":4,"C5":5,"C6":6,"P7":7,"P8":8,"F9":9}.get(grade(m), "")

        results=[]
        for l in rows:
            d=self.engine.result_details(self.current_exam,l["id"])
            marks=[]
            for _,label in subjects:
                found=d.get(label)
                if found is None:
                    aliases={
                        "ENGLISH":["english","eng"],"NUMBERS":["numbers","math"],"READING":["reading"],
                        "GENERAL KNOWLEDGE":["gk","general knowledge"],"MATHEMATICS":["math","mathematics"],
                        "SCIENCE":["science","sci","basic science"],
                        "SOCIAL STUDIES":["social studies","sst","soc"]
                    }.get(label.lower(), [label.lower()])
                    for k in aliases:
                        if k in d and d[k] is not None:
                            found=d[k]; break
                try: marks.append(float(found) if found is not None else None)
                except: marks.append(None)
            total=sum(x for x in marks if x is not None)
            ag=sum(agg(x) for x in marks if agg(x)!="")
            div="1" if len([x for x in marks if x is not None])==len(subjects) and ag<=len(subjects)*2 else "2" if ag<=len(subjects)*4 else "3" if ag<=len(subjects)*6 else "4" if ag<=len(subjects)*8 else "U"
            results.append((l,marks,total,ag,div))
        results.sort(key=lambda z:(z[3],-z[2],str(z[0]["learner_no"])))

        safe_cls=re.sub(r"[^A-Za-z0-9]+","_",cls).strip("_")
        path=REPORT_DIR/f"CLASS_MARKSHEET_{safe_cls}_{e['term']}_{e['academic_year']}.pdf"
        cmds=[self._pdf_text(36, 812, self.db.setting("school_name",SCHOOL_DEFAULT), 15, True),
              self._pdf_text(36, 795, f"END OF TERM {str(e['term']).upper()} RESULTS {e['academic_year']} - CLASS PERFORMANCE", 10, True),
              self._pdf_text(36, 779, f"CLASS: {cls}    LEARNERS: {len(rows)}", 9, True)]
        cols=[36,78,238,315,380,445,500,553]
        headers=(["INDEX NO.","NAME","ENGLISH","NUMBERS","READING","GENERAL KNOWLEDGE","TOTAL","DIV"]
                  if ("TOP" in ck or "NURS" in ck or "BABY" in ck or "MIDDLE" in ck)
                  else (["INDEX NO.","NAME","MATHEMATICS","ENGLISH","SCIENCE","SOCIAL STUDIES","TOTAL","DIV"]
                        if any(ck.startswith(x) for x in ("P4","P5","P6","P7"))
                        else ["INDEX NO.","NAME","ENGLISH","MATHEMATICS","SCIENCE","SST","TOTAL","DIV"]))
        y=755
        for x in cols: cmds.append(self._pdf_line(x,y+14,x,y-(len(results)+1)*22,.5))
        cmds.append(self._pdf_line(cols[0],y+14,cols[-1],y+14,.8))
        for i,h in enumerate(headers): cmds.append(self._pdf_text(cols[i]+3,y,h,7,True))
        y-=18
        for n,(l,marks,total,ag,div) in enumerate(results,1):
            vals=[display_index_no(l["learner_no"], l["class_name"]),str(l["name"])[:25]]
            vals += ["" if m is None else f"{m:.0f}" for m in marks[:4]]
            vals += [f"{total:.0f}",div]
            for i,v in enumerate(vals): cmds.append(self._pdf_text(cols[i]+3,y,v,7, i<2))
            cmds.append(self._pdf_line(cols[0],y-5,cols[-1],y-5,.3))
            y-=22
            if y < 55:
                break
        cmds += [self._pdf_text(36,38,"CLASS TEACHER: ____________________     HEADTEACHER: ____________________",8)]
        return self._simple_pdf(path,[cmds])

    def _native_report_preview(self, learner, pdf_path, title):
        """True in-system preview: Tkinter Canvas, no browser and no PDF viewer dependency."""
        win=self._open_fullpage(title)

        toolbar=ttk.Frame(win,padding=6); toolbar.pack(fill="x")
        canvas=tk.Canvas(win,background="#707070",highlightthickness=0)
        canvas.pack(fill="both",expand=True)
        state={"scale":1.0}

        def draw():
            canvas.delete("all")
            W,H=595,842
            s=state["scale"]
            ox=max(20,(canvas.winfo_width()-W*s)/2)
            oy=20
            canvas.create_rectangle(ox,oy,ox+W*s,oy+H*s,fill="white",outline="black")
            def tx(x,y,text,size=9,bold=False):
                canvas.create_text(ox+x*s,oy+(H-y)*s,text=str(text),anchor="sw",
                                  font=("Arial",max(6,int(size*s)), "bold" if bold else "normal"),fill="black")
            e,d,pos,den,c,subjects=self._report_values(learner)
            school=self.db.setting("school_name",SCHOOL_DEFAULT)
            motto=self.db.setting("motto",MOTTO_DEFAULT)
            tx(42,808,school,16,True); tx(42,792,motto,8)
            tx(42,770,"RESULTS FOR THE END OF TERM ASSESSMENT EXAMINATIONS",11,True)
            tx(42,752,f"Class: {learner['class_name']}    Term: {e['term']}    Year: {e['academic_year']}",9,True)
            tx(42,736,f"Learner: {learner['name']}    Index No.: {display_index_no(learner['learner_no'], learner['class_name'])}",9,True)
            left,right=42,553; top=710; rh=25
            xs=[42,222,277,322,442,553]
            for x in xs: canvas.create_line(ox+x*s,oy+(842-(top+18))*s,ox+x*s,oy+(842-(top-(len(subjects)+1)*rh))*s)
            canvas.create_line(ox+left*s,oy+(842-(top+18))*s,ox+right*s,oy+(842-(top+18))*s)
            for i,h in enumerate(["SUBJECT","MARKS","AGG","AGG IN WORDS","REMARKS"]):
                tx(xs[i]+3,top+10,h,8,True)
            y=top-12
            for sub in subjects:
                m=d["scores"].get(sub); gn=d["grade_numbers"].get(sub)
                vals=[sub,"" if m is None else f"{float(m):.0f}","" if gn is None else str(gn),
                      self.engine.number_to_words(gn) if gn is not None else "",
                      d["remarks"].get(sub,"Missed Exam")]
                for i,v in enumerate(vals): tx(xs[i]+3,y,v,7.5,i==0)
                canvas.create_line(ox+left*s,oy+(842-(y-7))*s,ox+right*s,oy+(842-(y-7))*s)
                y-=rh
            y-=6
            tx(42,y,f"TOTAL: {'' if d.get('total') is None else d.get('total')}",9,True)
            tx(220,y,f"GRADE AGGREGATE: {'' if d.get('total_aggregate') is None else d.get('total_aggregate')}",9,True)
            tx(430,y,f"DIVISION: {d.get('division') or ''}",9,True)
            tx(42,y-28,f"POSITION: {self.engine.ordinal(pos)} OF {den}",9,True)
            tx(42,y-50,"CLASS TEACHER'S REMARKS:",9,True)
            tx(42,y-68,(c["teacher_comment"] if c else "") or "____________________________________________",8)
            tx(42,y-95,"CLASS TEACHER SIGNATURE: ______________________",8)
            tx(330,y-95,"HEADTEACHER: ______________________",8)
            canvas.configure(scrollregion=(0,0,ox+W*s+20,oy+H*s+20))

        def zoom(delta):
            state["scale"]=max(.55,min(1.8,state["scale"]+delta)); draw()
        ttk.Button(toolbar,text="− ZOOM",command=lambda:zoom(-.15)).pack(side="left")
        ttk.Button(toolbar,text="ZOOM +",command=lambda:zoom(.15)).pack(side="left",padx=3)
        ttk.Button(toolbar,text="FIT PAGE",command=lambda:(state.update(scale=.85),draw())).pack(side="left",padx=3)
        ttk.Button(toolbar,text="PRINT",command=lambda:self._native_print_file(pdf_path)).pack(side="left",padx=(12,3))
        ttk.Button(toolbar,text="SAVE AS",command=lambda:self._native_save_file(pdf_path)).pack(side="left",padx=3)
        ttk.Button(toolbar,text="EXPORT",command=lambda:self._native_export_file(pdf_path)).pack(side="left",padx=3)
        ttk.Button(toolbar,text="CLOSE",command=win.destroy).pack(side="right")
        canvas.bind("<Configure>",lambda e:draw())
        win.after(100,draw)

    def _native_class_preview(self, pdf_path, title):
        # Reuse a canvas-based class-sheet preview without opening an external PDF viewer.
        win=self._open_fullpage(title)
        toolbar=ttk.Frame(win,padding=6); toolbar.pack(fill="x")
        canvas=tk.Canvas(win,background="#707070",highlightthickness=0); canvas.pack(fill="both",expand=True)
        scale=[1.0]
        def draw():
            canvas.delete("all")
            W,H=842,595; s=scale[0]; ox=max(15,(canvas.winfo_width()-W*s)/2); oy=15
            canvas.create_rectangle(ox,oy,ox+W*s,oy+H*s,fill="white",outline="black")
            def tx(x,y,t,size=8,b=False):
                canvas.create_text(ox+x*s,oy+(H-y)*s,text=str(t),anchor="sw",font=("Arial",max(6,int(size*s)),"bold" if b else "normal"),fill="black")
            e=self.db.conn.execute("SELECT * FROM exams WHERE id=?",(self.current_exam,)).fetchone()
            cls=self.active_class_filter() or str(e["class_name"]).strip().upper()
            rows=self.db.conn.execute("SELECT * FROM learners WHERE active=1 AND class_name=? ORDER BY learner_no",(cls,)).fetchall()
            tx(36,570,self.db.setting("school_name",SCHOOL_DEFAULT),15,True)
            tx(36,552,f"END OF TERM {str(e['term']).upper()} RESULTS {e['academic_year']} - CLASS PERFORMANCE",10,True)
            tx(36,536,f"CLASS: {cls}    LEARNERS: {len(rows)}",9,True)
            xs=[36,78,238,315,380,445,500,553]; y=512
            for x in xs: canvas.create_line(ox+x*s,oy+(H-(y+14))*s,ox+x*s,oy+(H-55)*s)
            if "TOP" in ck or "NURS" in ck or "BABY" in ck or "MIDDLE" in ck:
                preview_headers=["INDEX NO.","NAME","ENGLISH","NUMBERS","READING","GENERAL KNOWLEDGE","TOTAL","DIV"]
            elif any(ck.startswith(x) for x in ("P4","P5","P6","P7")):
                preview_headers=["INDEX NO.","NAME","MATHEMATICS","ENGLISH","SCIENCE","SOCIAL STUDIES","TOTAL","DIV"]
            else:
                preview_headers=["INDEX NO.","NAME","ENGLISH","MATHEMATICS","SCIENCE","SST","TOTAL","DIV"]
            for i,h in enumerate(preview_headers): tx(xs[i]+3,y,h,7,True)
            y-=18
            for n,l in enumerate(rows,1):
                d=self.engine.result_details(self.current_exam,l["id"])
                marks=[]
                for sub in self.engine.subjects(l["section"], l["class_name"])[:4]:
                    m=d["scores"].get(sub)
                    marks.append("" if m is None else f"{float(m):.0f}")
                total=d.get("total")
                vals=[display_index_no(l["learner_no"], l["class_name"]),l["name"][:25]]+marks+[("" if total is None else f"{float(total):.0f}"),d.get("division") or ""]
                for i,v in enumerate(vals[:8]): tx(xs[i]+3,y,v,7,i<2)
                y-=22
                if y<55: break
            canvas.configure(scrollregion=(0,0,ox+W*s+20,oy+H*s+20))
        def zoom(d): scale[0]=max(.55,min(1.5,scale[0]+d)); draw()
        ttk.Button(toolbar,text="− ZOOM",command=lambda:zoom(-.15)).pack(side="left")
        ttk.Button(toolbar,text="ZOOM +",command=lambda:zoom(.15)).pack(side="left",padx=3)
        ttk.Button(toolbar,text="FIT PAGE",command=lambda:(scale.__setitem__(0,.9),draw())).pack(side="left",padx=3)
        ttk.Button(toolbar,text="PRINT",command=lambda:self._native_print_file(pdf_path)).pack(side="left",padx=(12,3))
        ttk.Button(toolbar,text="SAVE AS",command=lambda:self._native_save_file(pdf_path)).pack(side="left",padx=3)
        ttk.Button(toolbar,text="EXPORT",command=lambda:self._native_export_file(pdf_path)).pack(side="left",padx=3)
        ttk.Button(toolbar,text="CLOSE",command=win.destroy).pack(side="right")
        canvas.bind("<Configure>",lambda e:draw()); win.after(100,draw)

    def _native_print_file(self,path):
        try:
            if platform.system()=="Windows":
                os.startfile(str(path),"print")
            else:
                subprocess.run(["lp",str(path)],check=True)
            messagebox.showinfo("PRINT","REPORT SENT TO THE PRINTER.")
        except Exception as ex:
            messagebox.showerror("PRINT ERROR",str(ex))

    def _native_save_file(self,path):
        dest=filedialog.asksaveasfilename(title="SAVE REPORT AS",defaultextension=".pdf",
                                          filetypes=[("PDF files","*.pdf")])
        if dest:
            shutil.copy2(str(path),dest)
            messagebox.showinfo("SAVE AS","REPORT SAVED SUCCESSFULLY.")

    def _native_export_file(self,path):
        dest=filedialog.askdirectory(title="EXPORT REPORT")
        if dest:
            shutil.copy2(str(path),str(Path(dest)/Path(path).name))
            messagebox.showinfo("EXPORT","REPORT EXPORTED SUCCESSFULLY.")

    # Override report actions so they never require ReportLab/PyMuPDF.
    def make_report_pdf(self,l):
        return self._make_report_pdf_native(l)

    def generate_selected_report(self):
        l=self.selected_report_learner()
        if not l:
            messagebox.showinfo("SELECT LEARNER","SELECT A LEARNER FIRST."); return
        if not self.current_exam:
            messagebox.showinfo("EXAM SET","SELECT AN EXAM SET FIRST."); return
        try:
            p=self.make_report_pdf(l)
            messagebox.showinfo("REPORT GENERATED",f"REPORT CARD CREATED:\n{p}")
        except Exception as ex:
            messagebox.showerror("REPORT ERROR",f"COULD NOT GENERATE REPORT:\n{ex}")

    def generate_all_reports(self):
        if not self.current_exam:
            messagebox.showinfo("EXAM SET","SELECT AN EXAM SET FIRST."); return
        try:
            e=self.db.conn.execute("SELECT * FROM exams WHERE id=?",(self.current_exam,)).fetchone()
            cls=self.active_class_filter() or str(e["class_name"]).strip().upper()
            rows=self.db.conn.execute("SELECT * FROM learners WHERE active=1 AND class_name=? ORDER BY learner_no",(cls,)).fetchall()
            if not rows:
                messagebox.showinfo("NO LEARNERS",f"NO ACTIVE LEARNERS FOUND FOR {cls}."); return
            ok=0; errors=[]
            for l in rows:
                try: self.make_report_pdf(l); ok+=1
                except Exception as ex: errors.append(f"{l['name']}: {ex}")
            msg=f"{ok} REPORT CARD(S) CREATED IN:\n{REPORT_DIR}"
            if errors: msg += "\n\nFAILED:\n" + "\n".join(errors[:8])
            messagebox.showinfo("GENERATE ALL",msg)
        except Exception as ex:
            messagebox.showerror("REPORT ERROR",str(ex))

    def preview_selected_report(self):
        l=self.selected_report_learner()
        if not l:
            messagebox.showinfo("SELECT LEARNER","SELECT A LEARNER FIRST."); return
        if not self.current_exam:
            messagebox.showinfo("EXAM SET","SELECT AN EXAM SET FIRST."); return
        try:
            p=self.make_report_pdf(l)
            self._native_report_preview(l,p,f"REPORT PREVIEW - {l['name']}")
        except Exception as ex:
            messagebox.showerror("PREVIEW ERROR",f"COULD NOT PREVIEW REPORT:\n{ex}")

    def generate_class_report(self):
        if not self.current_exam:
            messagebox.showinfo("EXAM SET","SELECT AN EXAM SET FIRST."); return
        try:
            p=self._make_class_pdf_native()
            if not p:
                messagebox.showinfo("NO LEARNERS","NO ACTIVE LEARNERS FOUND FOR THE SELECTED CLASS."); return
            messagebox.showinfo("CLASS PERFORMANCE",f"CLASS PERFORMANCE MARK SHEET CREATED:\n{p}")
        except Exception as ex:
            messagebox.showerror("REPORT ERROR",f"COULD NOT GENERATE CLASS PERFORMANCE:\n{ex}")

    def preview_class_report(self):
        if not self.current_exam:
            messagebox.showinfo("EXAM SET","SELECT AN EXAM SET FIRST."); return
        try:
            p=self._make_class_pdf_native()
            if not p:
                messagebox.showinfo("NO LEARNERS","NO ACTIVE LEARNERS FOUND FOR THE SELECTED CLASS."); return
            e=self.db.conn.execute("SELECT * FROM exams WHERE id=?",(self.current_exam,)).fetchone()
            cls=self.active_class_filter() or str(e["class_name"]).strip().upper()
            self._native_class_preview(p,f"MARK SHEET PREVIEW - {cls}")
        except Exception as ex:
            messagebox.showerror("PREVIEW ERROR",f"COULD NOT PREVIEW MARK SHEET:\n{ex}")

if __name__ == "__main__":
    try:
        app = App()
        try:
            app.state("zoomed")
        except Exception:
            try:
                app.attributes("-zoomed", True)
            except Exception:
                pass
        app.update_idletasks()
        app.mainloop()
    except Exception as exc:
        try:
            log_dir = writable_base() / "DATA"
            log_dir.mkdir(parents=True, exist_ok=True)
            import traceback
            (log_dir / "startup_error.log").write_text(
                "".join(traceback.format_exception(type(exc), exc, exc.__traceback__)),
                encoding="utf-8"
            )
        except Exception:
            pass
        try:
            messagebox.showerror(
                "CANAAN PRIMARY SCHOOL NDAGGA REPORTS SYSTEM",
                "The application could not start.\\n\\n"
                + type(exc).__name__ + ": " + str(exc)
            )
        except Exception:
            pass
