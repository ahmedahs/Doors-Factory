"""
برنامج ابواب - عطاء الوارث - بالدولار
الواجهة الحديثة بـ PyQt6 (Python 3.11 - RTL) مربوطة مباشرة بقاعدة البيانات doors.db الحالية
مع الحفاظ الكامل على جميع الجداول، القوائم، الإحصائيات، الفواتير (header.png / watermark.png)،
واستيراد/تصدير Excel (.xlsx).
"""

from __future__ import annotations

import base64
import os
import re
import shutil
import sqlite3
import sys
import tempfile
import traceback
import webbrowser
from datetime import date, datetime
from pathlib import Path
from typing import Optional

from PyQt6.QtCore import QPoint, Qt
from PyQt6.QtGui import QColor, QFont, QPixmap
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QAbstractSpinBox,
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

try:
    import openpyxl
    from openpyxl.drawing.image import Image as OpenpyxlImage
    from openpyxl.styles import Alignment, Border, Font as XlFont, PatternFill, Side
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    BASE_DIR = Path(__file__).resolve().parent
except Exception:
    BASE_DIR = Path(os.getcwd())

_CWD_DB = Path(os.getcwd()) / "doors.db"
DB_FILE = BASE_DIR / "doors.db" if (BASE_DIR / "doors.db").exists() or not _CWD_DB.exists() else _CWD_DB
IMAGES_DIR = DB_FILE.parent / "door_images"
FONT_PRINT = "'Times New Roman'"

DB_KEYS = [
    "id",
    "order_no",
    "customer",
    "phone",
    "governorate",
    "doors_count",
    "measure",
    "model",
    "color",
    "jargouba_length",
    "jargouba_count",
    "kafarat_length",
    "kafarat_count",
    "jargouba_width",
    "lock_type",
    "maliya",
    "maliya_count",
    "maliya_price",
    "price",
    "paid",
    "paid_currency",
    "exchange_rate",
    "mfg_date",
    "delivery_date",
    "receiver",
    "other_details",
    "remaining",
    "image_path",
    "order_date",
    "doors_received",
    "jargouba_received",
    "kafarat_received",
    "jargouba_price",
    "kafarat_price",
    "siraj_sold",
    "siraj_invoice_no",
    "siraj_sold_date",
]

ORDERS_SELECT_COLS = ",".join(DB_KEYS)


def _to_int(v: object) -> int:
    try:
        return int(float(str(v if v is not None else 0).strip() or 0))
    except Exception:
        return 0


def _to_float(v: object) -> float:
    try:
        return float(str(v if v is not None else 0).replace(",", "").strip() or 0)
    except Exception:
        return 0.0


# (name, unit, min_alert, category, item_kind, default_veneer, default_edge_band)
DEFAULT_WAREHOUSE_ITEMS: list[tuple[str, str, float, str, str, str, str]] = [
    ("خشب جام", "m3", 0.2, "shared", "shared", "", ""),
    ("لوح MDF 280*210", "قطعة", 10.0, "cnc", "mdf", "", ""),
    ("قشرة - جوزي غامق", "m2", 30.0, "cnc", "veneer", "", "جوزي غامق"),
    ("قشرة - سنديان طبيعي", "m2", 30.0, "cnc", "veneer", "", "سنديان طبيعي"),
    ("قشرة - أبيض لؤلؤي", "m2", 30.0, "cnc", "veneer", "", "أبيض لؤلؤي"),
    ("شريط - جوزي غامق", "m", 70.0, "shared", "edge_band", "", ""),
    ("شريط - سنديان طبيعي", "m", 70.0, "shared", "edge_band", "", ""),
    ("شريط - أبيض لؤلؤي", "m", 70.0, "shared", "edge_band", "", ""),
    ("وجه 91×235 - XING-01", "قطعة", 20.0, "imported", "face_large", "جوزي غامق", "جوزي غامق"),
    ("وجه 91×235 - AGI-001", "قطعة", 20.0, "imported", "face_large", "سنديان طبيعي", "سنديان طبيعي"),
    ("وجه 91×215 - XING-01", "قطعة", 20.0, "imported", "face_small", "جوزي غامق", "جوزي غامق"),
    ("وجه 91×215 - AGI-001", "قطعة", 20.0, "imported", "face_small", "سنديان طبيعي", "سنديان طبيعي"),
]

DEFAULT_BOM_RULES: list[tuple[str, str, str, str, float]] = [
    # (door_type, size_bracket, item_name, unit, qty_per_door)
    ("cnc", "small", "قشرة", "m2", 6.0),
    ("cnc", "small", "لوح MDF 280*210", "قطعة", 1.0),
    ("cnc", "small", "شريط الحافة", "m", 7.0),
    ("cnc", "small", "خشب جام", "m3", 0.02),
    ("cnc", "large", "قشرة", "m2", 8.0),
    ("cnc", "large", "لوح MDF 280*210", "قطعة", 1.0),
    ("cnc", "large", "شريط الحافة", "m", 8.0),
    ("cnc", "large", "خشب جام", "m3", 0.025),
    ("imported", "small", "وجه باب جاهز 91*215", "قطعة", 2.0),
    ("imported", "small", "شريط الحافة", "m", 7.0),
    ("imported", "small", "خشب جام", "m3", 0.02),
    ("imported", "large", "وجه باب جاهز 91*235", "قطعة", 2.0),
    ("imported", "large", "شريط الحافة", "m", 8.0),
    ("imported", "large", "خشب جام", "m3", 0.025),
]

_ARABIC_DIGITS_MAP = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def normalize_digits(raw: str) -> str:
    return str(raw or "").translate(_ARABIC_DIGITS_MAP)


def is_cnc_model(model: str) -> bool:
    s = normalize_digits(str(model or "").strip())
    return bool(re.search(r"cnc-[0-9A-Za-z\u0600-\u06FF]", s, re.IGNORECASE))


def parse_door_height(measure: str) -> float:
    nums = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", normalize_digits(str(measure or "")))]
    return max(nums) if nums else 210.0


def parse_length_cm(raw: str) -> float:
    m = re.search(r"\d+(?:\.\d+)?", normalize_digits(str(raw or "")))
    if not m:
        return 0.0
    val = float(m.group(0))
    return val if val > 0 else 0.0


def door_size_bracket(measure: str) -> str:
    return "small" if parse_door_height(measure) <= 215.0 else "large"


def extract_veneer_color_name(item_name: str) -> str:
    s = str(item_name or "").strip()
    stripped = re.sub(r"^قشرة(?:\s*خارجية)?(?:\s*[-–:]\s*|\s+)", "", s, flags=re.IGNORECASE).strip()
    return stripped or s


def format_veneer_item_name(color_name: str) -> str:
    c = str(color_name or "").strip()
    if not c:
        return "قشرة"
    if re.match(r"^قشرة(?:\s|$|-)", c, re.IGNORECASE):
        return c
    return f"قشرة - {c}"


def extract_edge_band_name(item_name: str) -> str:
    s = str(item_name or "").strip()
    stripped = re.sub(r"^شريط(?:\s*الحافة)?(?:\s*[-–:]\s*|\s+)", "", s, flags=re.IGNORECASE).strip()
    return stripped or s


def format_edge_band_item_name(edge_name: str) -> str:
    e = str(edge_name or "").strip()
    if not e:
        return "شريط الحافة"
    if re.match(r"^شريط(?:\s|$|-)", e, re.IGNORECASE):
        return e
    return f"شريط - {e}"


def extract_face_model_name(item_name: str) -> str:
    s = str(item_name or "").strip()
    stripped = re.sub(
        r"^وجه(?:\s+باب)?(?:\s+جاهز)?(?:\s*91\s*[×*xX]\s*(?:215|235))?(?:\s*[-–:]\s*|\s+)",
        "",
        s,
        flags=re.IGNORECASE,
    ).strip()
    return stripped or s


def format_face_item_name(model_name: str, bracket: str) -> str:
    m = extract_face_model_name(model_name)
    dim = "91×235" if bracket == "large" else "91×215"
    if not m:
        return f"وجه باب جاهز {'91*235' if bracket == 'large' else '91*215'}"
    return f"وجه {dim} - {m}"


def resolve_item_kind(item_name: str, db_category: str = "", db_kind: str = "") -> str:
    k = str(db_kind or "").strip()
    if k in ("mdf", "veneer", "edge_band", "face_small", "face_large"):
        return k
    nm = str(item_name or "").strip()
    if "شريط" in nm:
        return "edge_band"
    if k == "shared":
        return "shared"
    for spec_nm, _, _, _, spec_kind, _, _ in DEFAULT_WAREHOUSE_ITEMS:
        if spec_nm == nm:
            return spec_kind
    if re.search(r"mdf", nm, re.IGNORECASE):
        return "mdf"
    if "قشرة" in nm:
        return "veneer"
    if "235" in nm and "وجه" in nm:
        return "face_large"
    if "215" in nm and "وجه" in nm:
        return "face_small"
    if db_category == "cnc":
        return "veneer"
    if db_category == "imported":
        return "face_large"
    return "shared"


def lookup_jarjooba_with_doors_veneer(length_cm: float) -> float:
    if length_cm <= 210:
        return 2.0
    if length_cm <= 240:
        return 2.0
    if length_cm <= 270:
        return 2.5
    return 3.0


def lookup_covers_with_doors_veneer(length_cm: float) -> float:
    if length_cm <= 230:
        return 3.0
    if length_cm <= 250:
        return 3.25
    if length_cm <= 300:
        return 3.8
    return 4.0


def category_label(cat: str) -> str:
    if cat == "cnc":
        return "CNC"
    if cat == "imported":
        return "وجه جاهز"
    return "مادة مشتركة"


def parse_date_obj(s: object) -> Optional[date]:
    txt = str(s or "").strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(txt, fmt).date()
        except Exception:
            continue
    return None


def parse_excel_date(v: object) -> str:
    if v is None:
        return ""
    if hasattr(v, "strftime"):
        try:
            return v.strftime("%Y-%m-%d")
        except Exception:
            pass
    s = str(v).strip()
    if s in ("", "-", "nan", "None"):
        return ""
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d %B %Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except Exception:
            continue
    return s[:10]


def to_num_excel(v: object) -> float:
    if v is None:
        return 0.0
    s = str(v).strip()
    if s in ("", "-", "nan", "None"):
        return 0.0
    try:
        return float(s.replace(",", ""))
    except Exception:
        return 0.0


def clean_excel(v: object) -> str:
    if v is None:
        return ""
    s = str(v).strip()
    if s in ("nan", "None", "-"):
        return ""
    return s


def img_to_base64(path: str) -> str:
    try:
        if path and os.path.exists(path):
            with open(path, "rb") as f:
                ext = os.path.splitext(path)[1].lower().replace(".", "") or "png"
                if ext == "jpg":
                    ext = "jpeg"
                return f"data:image/{ext};base64," + base64.b64encode(f.read()).decode()
    except Exception:
        pass
    return ""


def is_fully_received(dn: int, jn: int, kn: int, dg: int, jg: int, kg: int) -> bool:
    total_needed = dn + jn + kn
    if total_needed <= 0:
        return False
    return dg >= dn and jg >= jn and kg >= kn


class LegacyDoorsDB:
    """متوافق 100% مع بنية قاعدة بيانات doors.db الخاصة بالبرنامج الأصلي"""

    def __init__(self, db_path: Path = DB_FILE) -> None:
        self.conn = sqlite3.connect(str(db_path))
        self.cur = self.conn.cursor()
        self._init_schema()

    def _init_schema(self) -> None:
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS orders ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "order_no TEXT UNIQUE,"
            "customer TEXT,"
            "phone TEXT,"
            "governorate TEXT,"
            "doors_count TEXT,"
            "measure TEXT,"
            "model TEXT,"
            "color TEXT,"
            "jargouba_length TEXT,"
            "jargouba_count TEXT,"
            "kafarat_length TEXT,"
            "kafarat_count TEXT,"
            "jargouba_width TEXT,"
            "lock_type TEXT,"
            "maliya TEXT,"
            "maliya_count TEXT,"
            "maliya_price REAL,"
            "price REAL,"
            "paid REAL,"
            "paid_currency TEXT,"
            "exchange_rate REAL,"
            "mfg_date TEXT,"
            "delivery_date TEXT,"
            "receiver TEXT,"
            "other_details TEXT,"
            "remaining REAL,"
            "image_path TEXT,"
            "order_date TEXT,"
            "doors_received TEXT,"
            "jargouba_received TEXT,"
            "kafarat_received TEXT,"
            "jargouba_price REAL,"
            "kafarat_price REAL,"
            "siraj_sold TEXT DEFAULT '0',"
            "siraj_invoice_no TEXT DEFAULT '',"
            "siraj_sold_date TEXT DEFAULT '')"
        )
        for _col in [
            "order_date",
            "doors_received",
            "jargouba_received",
            "kafarat_received",
            "jargouba_price",
            "kafarat_price",
            "doors_produced",
            "jargouba_produced",
            "kafarat_produced",
            "siraj_sold",
            "siraj_invoice_no",
            "siraj_sold_date",
        ]:
            try:
                self.cur.execute(f"ALTER TABLE orders ADD COLUMN {_col} TEXT")
            except Exception:
                pass
        self.conn.commit()

        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS dropdown_options (id INTEGER PRIMARY KEY AUTOINCREMENT, cat TEXT, val TEXT)"
        )
        self.cur.execute("CREATE TABLE IF NOT EXISTS settings (k TEXT PRIMARY KEY, v TEXT)")
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS production_logs ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "order_no TEXT,"
            "prod_date TEXT,"
            "doors_qty INTEGER DEFAULT 0,"
            "jargouba_qty INTEGER DEFAULT 0,"
            "kafarat_qty INTEGER DEFAULT 0,"
            "notes TEXT)"
        )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS delivery_logs ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "order_no TEXT,"
            "delivery_date TEXT,"
            "doors_qty INTEGER DEFAULT 0,"
            "jargouba_qty INTEGER DEFAULT 0,"
            "kafarat_qty INTEGER DEFAULT 0,"
            "receiver_name TEXT,"
            "notes TEXT)"
        )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS production_stock ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "item_type TEXT,"
            "measure TEXT,"
            "color TEXT,"
            "model TEXT,"
            "qty INTEGER DEFAULT 0,"
            "source_order_no TEXT,"
            "created_date TEXT,"
            "notes TEXT)"
        )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS production_stock_movements ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "stock_id INTEGER,"
            "move_type TEXT,"
            "qty INTEGER DEFAULT 0,"
            "move_date TEXT,"
            "ref_order_no TEXT,"
            "notes TEXT)"
        )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS payment_logs ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "order_no TEXT,"
            "pay_date TEXT,"
            "amount REAL DEFAULT 0,"
            "currency TEXT DEFAULT 'د.ع',"
            "exchange_rate REAL DEFAULT 1500,"
            "amount_usd REAL DEFAULT 0,"
            "notes TEXT)"
        )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS warehouse_items ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "name TEXT UNIQUE,"
            "unit TEXT DEFAULT 'قطعة',"
            "incoming_qty REAL DEFAULT 0,"
            "consumed_qty REAL DEFAULT 0,"
            "min_alert REAL DEFAULT 0,"
            "category TEXT DEFAULT 'shared',"
            "item_kind TEXT DEFAULT '',"
            "default_veneer TEXT DEFAULT '',"
            "default_edge_band TEXT DEFAULT '',"
            "image_path TEXT DEFAULT '',"
            "item_code TEXT DEFAULT '',"
            "notes TEXT)"
        )
        for _wcol in [
            "category TEXT DEFAULT 'shared'",
            "item_kind TEXT DEFAULT ''",
            "default_veneer TEXT DEFAULT ''",
            "default_edge_band TEXT DEFAULT ''",
            "image_path TEXT DEFAULT ''",
            "item_code TEXT DEFAULT ''",
        ]:
            try:
                self.cur.execute(f"ALTER TABLE warehouse_items ADD COLUMN {_wcol}")
            except Exception:
                pass
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS warehouse_movements ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "item_name TEXT,"
            "move_type TEXT,"
            "qty REAL DEFAULT 0,"
            "move_date TEXT,"
            "ref_order_no TEXT,"
            "category TEXT DEFAULT '',"
            "notes TEXT)"
        )
        try:
            self.cur.execute("ALTER TABLE warehouse_movements ADD COLUMN category TEXT DEFAULT ''")
        except Exception:
            pass
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS bom_rules ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "door_type TEXT,"
            "size_bracket TEXT,"
            "item_name TEXT,"
            "unit TEXT,"
            "qty_per_door REAL DEFAULT 0)"
        )
        self.conn.commit()

        # تهيئة المواد الافتراضية وتركيبة الأبواب إذا كانت فارغة
        self.cur.execute("SELECT COUNT(*) FROM warehouse_items")
        if (self.cur.fetchone() or [0])[0] == 0:
            for nm, unit, min_a, cat, ikind, dven, dedge in DEFAULT_WAREHOUSE_ITEMS:
                self.cur.execute(
                    "INSERT OR IGNORE INTO warehouse_items (name, unit, incoming_qty, consumed_qty, min_alert, category, item_kind, default_veneer, default_edge_band, notes) "
                    "VALUES (?,?,0,0,?,?,?,?,?,?)",
                    (nm, unit, min_a, cat, ikind, dven, dedge, "مادة قياسية"),
                )
        else:
            for nm, _, _, cat, ikind, dven, dedge in DEFAULT_WAREHOUSE_ITEMS:
                self.cur.execute(
                    "UPDATE warehouse_items SET category=?, item_kind=CASE WHEN COALESCE(item_kind,'')='' THEN ? ELSE item_kind END, "
                    "default_veneer=CASE WHEN COALESCE(default_veneer,'')='' THEN ? ELSE default_veneer END, "
                    "default_edge_band=CASE WHEN COALESCE(default_edge_band,'')='' THEN ? ELSE default_edge_band END WHERE name=?",
                    (cat, ikind, dven, dedge, nm),
                )
        self.cur.execute("SELECT COUNT(*) FROM bom_rules")
        if (self.cur.fetchone() or [0])[0] == 0:
            for dt, sb, nm, unit, q in DEFAULT_BOM_RULES:
                self.cur.execute(
                    "INSERT INTO bom_rules (door_type, size_bracket, item_name, unit, qty_per_door) VALUES (?,?,?,?,?)",
                    (dt, sb, nm, unit, q),
                )
        self.conn.commit()

        defaults = {
            "model": ["CNC-01", "CNC-02", "XING-01", "AGI-001", "موديل كلاسيك", "موديل تركي"],
            "color": ["جوزي غامق", "سنديان طبيعي", "أبيض لؤلؤي", "رمادي فحمي", "بني محروق", "أسود مطفي"],
            "lock_type": ["كيلون نوع 1", "كيلون نوع 2", "كيلون تركي", "بدون"],
            "maliya": ["نعم", "لا"],
            "paid_currency": ["$", "د.ع"],
        }
        for cat, vals in defaults.items():
            self.cur.execute("SELECT COUNT(*) FROM dropdown_options WHERE cat=?", (cat,))
            if self.cur.fetchone()[0] == 0:
                for v in vals:
                    self.cur.execute("INSERT INTO dropdown_options (cat,val) VALUES (?,?)", (cat, v))
        self.conn.commit()

    def get_setting(self, k: str, default: str = "") -> str:
        try:
            self.cur.execute("SELECT v FROM settings WHERE k=?", (k,))
            r = self.cur.fetchone()
            return r[0] if r else default
        except Exception:
            return default

    def set_setting(self, k: str, v: str) -> None:
        try:
            self.cur.execute("INSERT OR REPLACE INTO settings (k,v) VALUES (?,?)", (k, v))
            self.conn.commit()
        except Exception:
            pass

    def get_opts(self, cat: str) -> list[str]:
        self.cur.execute("SELECT val FROM dropdown_options WHERE cat=? ORDER BY id", (cat,))
        return [r[0] for r in self.cur.fetchall()]

    def get_delivery_logs(self, order_no: str) -> list[tuple]:
        self.cur.execute(
            "SELECT id, delivery_date, receiver_name, doors_qty, jargouba_qty, kafarat_qty, notes "
            "FROM delivery_logs WHERE order_no=? ORDER BY id ASC",
            (str(order_no),),
        )
        return self.cur.fetchall()

    def get_last_receiver_text(self, order_no: str, fallback: str = "") -> str:
        logs = self.get_delivery_logs(order_no)
        last_name = ""
        for row in logs:
            nm = str(row[2] or "").strip()
            if nm:
                last_name = nm
        if last_name:
            return last_name
        fb = str(fallback or "").strip()
        if "،" in fb:
            parts = [p.strip() for p in fb.split("،") if p.strip()]
            return parts[-1] if parts else ""
        return fb

    def get_produced_totals(self, order_no: str) -> tuple[int, int, int]:
        self.cur.execute(
            "SELECT COUNT(*), COALESCE(SUM(doors_qty),0), COALESCE(SUM(jargouba_qty),0), COALESCE(SUM(kafarat_qty),0) "
            "FROM production_logs WHERE order_no=?",
            (str(order_no),),
        )
        prow = self.cur.fetchone()
        # FIX3: مصدر واحد فقط = مجموع وجبات الانتاج، ما اكو سجلات = 0
        return _to_int(prow[1]), _to_int(prow[2]), _to_int(prow[3])

    def get_payment_logs(self, order_no: str) -> list[tuple]:
        self.cur.execute(
            "SELECT id, pay_date, amount, currency, exchange_rate, amount_usd, notes "
            "FROM payment_logs WHERE order_no=? ORDER BY id ASC",
            (str(order_no),),
        )
        return self.cur.fetchall()

    def get_paid_totals(self, order_no: str):
        rows = self.get_payment_logs(str(order_no))
        if not rows:
            return 0.0, 0
        return sum(_to_float(r[5]) for r in rows), len(rows)

    def get_delivered_totals(self, order_no: str):
        self.cur.execute("SELECT COALESCE(SUM(doors_qty),0), COALESCE(SUM(jargouba_qty),0), COALESCE(SUM(kafarat_qty),0) FROM delivery_logs WHERE order_no=?", (str(order_no),))
        r = self.cur.fetchone() or (0, 0, 0)
        return _to_int(r[0]), _to_int(r[1]), _to_int(r[2])

    def sync_deposit(self, order_no: str, deposit_amount: float, currency: str, rate: float, pay_date: str = ""):
        # العربون = الدفعة الاولى في payment_logs
        ono = str(order_no or "").strip()
        if not ono:
            return
        rows = self.get_payment_logs(ono)
        dep_usd = _to_float(deposit_amount) if str(currency).strip() == "$" else (_to_float(deposit_amount) / (_to_float(rate) or 1500.0) if _to_float(deposit_amount) else 0.0)
        if rows:
            first_id = rows[0][0]
            if _to_float(deposit_amount) <= 0:
                self.cur.execute("DELETE FROM payment_logs WHERE id=?", (first_id,))
            else:
                self.cur.execute("UPDATE payment_logs SET amount=?, currency=?, exchange_rate=?, amount_usd=? WHERE id=?", (_to_float(deposit_amount), currency, rate, round(dep_usd, 2), first_id))
        else:
            if _to_float(deposit_amount) > 0:
                self.cur.execute("INSERT INTO payment_logs (order_no, pay_date, amount, currency, exchange_rate, amount_usd, notes) VALUES (?,?,?,?,?,?,?)", (ono, pay_date or str(date.today()), _to_float(deposit_amount), currency, rate, round(dep_usd, 2), "عربون / دفعة مسجلة مسبقاً"))
        self.conn.commit()

    def transfer_surplus_to_stock(self, order_no: str):
        ono = str(order_no or "").strip()
        if not ono:
            return
        self.cur.execute("SELECT doors_count, jargouba_count, kafarat_count, measure, model, color, jargouba_length, kafarat_length FROM orders WHERE order_no=?", (ono,))
        o = self.cur.fetchone()
        if not o:
            return
        dn, jn, kn = _to_int(o[0]), _to_int(o[1]), _to_int(o[2])
        meas, mod, col = str(o[3] or ""), str(o[4] or ""), str(o[5] or "")
        jlen, klen = str(o[6] or ""), str(o[7] or "")
        dg, jg, kg = self.get_delivered_totals(ono)
        if not (dg >= dn and jg >= jn and kg >= kn):
            return
        pd, pj, pk = self.get_produced_totals(ono)
        surplus = [("باب", meas, col, mod, max(0, pd - dn)), ("جرجوبة", jlen or "210", col, "", max(0, pj - jn)), ("كفرات", klen or "230", col, "", max(0, pk - kn))]
        for typ, ms, cl, md, qty in surplus:
            if qty <= 0:
                continue
            self.cur.execute("SELECT id, qty FROM production_stock WHERE source_order_no=? AND item_type=? AND measure=? AND color=? AND model=?", (ono, typ, ms, cl, md))
            ex = self.cur.fetchone()
            if ex:
                if _to_int(ex[1]) != qty:
                    self.cur.execute("UPDATE production_stock SET qty=? WHERE id=?", (qty, ex[0]))
            else:
                self.cur.execute("INSERT INTO production_stock (item_type, measure, color, model, qty, source_order_no, created_date, notes) VALUES (?,?,?,?,?,?,?,?)", (typ, ms, cl, md, qty, ono, str(date.today()), "فائض بعد التسليم الكلي"))
        self.conn.commit()

    def get_production_stock(self):
        self.cur.execute("SELECT id, item_type, measure, color, model, qty, source_order_no, created_date FROM production_stock WHERE qty>0 ORDER BY item_type, measure, color, model")
        return self.cur.fetchall()

    def use_production_stock(self, stock_id: int, qty: int, target_order_no: str):
        self.cur.execute("SELECT qty FROM production_stock WHERE id=?", (stock_id,))
        r = self.cur.fetchone()
        if not r or _to_int(r[0]) < _to_int(qty) or _to_int(qty) <= 0:
            return False
        self.cur.execute("UPDATE production_stock SET qty=qty-? WHERE id=?", (_to_int(qty), stock_id))
        self.cur.execute("INSERT INTO production_stock_movements (stock_id, move_type, qty, move_date, ref_order_no, notes) VALUES (?,?,?,?,?,?)", (stock_id, "استخدام لطلب", _to_int(qty), str(date.today()), str(target_order_no), "استخدام فائض لطلب جديد"))
        self.conn.commit()
        return True

    def update_production_stock(self, stock_id: int, qty: int, reason: str = ""):
        if _to_int(qty) < 0:
            return False
        self.cur.execute("UPDATE production_stock SET qty=? WHERE id=?", (_to_int(qty), stock_id))
        self.cur.execute("INSERT INTO production_stock_movements (stock_id, move_type, qty, move_date, ref_order_no, notes) VALUES (?,?,?,?,?,?)", (stock_id, "تعديل جرد", _to_int(qty), str(date.today()), "", reason))
        self.conn.commit()
        return True

    def delete_production_stock(self, stock_id: int, reason: str = ""):
        self.cur.execute("INSERT INTO production_stock_movements (stock_id, move_type, qty, move_date, ref_order_no, notes) VALUES (?,?,?,?,?,?)", (stock_id, "مسح", 0, str(date.today()), "", reason))
        self.cur.execute("DELETE FROM production_stock WHERE id=?", (stock_id,))
        self.conn.commit()

    def set_siraj_status(
        self, order_no: str, sold: bool, invoice_no: str = "", sold_date: str = ""
    ) -> None:
        self.cur.execute(
            "UPDATE orders SET siraj_sold=?, siraj_invoice_no=?, siraj_sold_date=? WHERE order_no=?",
            ("1" if sold else "0", invoice_no.strip() if sold else "", sold_date.strip() if sold else "", str(order_no)),
        )
        self.conn.commit()

    def reset_default_bom_rules(self) -> None:
        for nm, unit, min_a, cat, ikind, dven, dedge in DEFAULT_WAREHOUSE_ITEMS:
            self.cur.execute(
                "INSERT OR IGNORE INTO warehouse_items (name, unit, incoming_qty, consumed_qty, min_alert, category, item_kind, default_veneer, default_edge_band, notes) "
                "VALUES (?,?,0,0,?,?,?,?,?,?)",
                (nm, unit, min_a, cat, ikind, dven, dedge, "مادة قياسية"),
            )
            self.cur.execute(
                "UPDATE warehouse_items SET category=?, item_kind=?, "
                "default_veneer=CASE WHEN COALESCE(default_veneer,'')='' THEN ? ELSE default_veneer END, "
                "default_edge_band=CASE WHEN COALESCE(default_edge_band,'')='' THEN ? ELSE default_edge_band END WHERE name=?",
                (cat, ikind, dven, dedge, nm),
            )
        self.cur.execute("DELETE FROM bom_rules")
        for dt, sb, nm, unit, q in DEFAULT_BOM_RULES:
            self.cur.execute(
                "INSERT INTO bom_rules (door_type, size_bracket, item_name, unit, qty_per_door) VALUES (?,?,?,?,?)",
                (dt, sb, nm, unit, q),
            )
        self.conn.commit()

    def get_bom_rules(self) -> list[tuple]:
        self.cur.execute(
            "SELECT id, door_type, size_bracket, item_name, unit, qty_per_door FROM bom_rules ORDER BY door_type, size_bracket DESC, id"
        )
        return self.cur.fetchall()

    def resolve_item_category(self, item_name: str, db_category: str = "", bom_rules: Optional[list[tuple]] = None, db_kind: str = "") -> str:
        c = str(db_category or "").strip()
        if c in ("cnc", "imported", "shared"):
            return c
        kind = resolve_item_kind(item_name, c, db_kind)
        if kind in ("mdf", "veneer"):
            return "cnc"
        if kind in ("face_small", "face_large"):
            return "imported"
        if kind == "edge_band":
            return "shared"
        rules = bom_rules if bom_rules is not None else self.get_bom_rules()
        used_cnc = any(str(r[3]) == item_name and str(r[1]) == "cnc" for r in rules)
        used_imp = any(str(r[3]) == item_name and str(r[1]) == "imported" for r in rules)
        if used_cnc and used_imp:
            return "shared"
        if used_cnc:
            return "cnc"
        if used_imp:
            return "imported"
        return "shared"

    def find_veneer_item_by_color(self, color: str) -> Optional[tuple[str, str]]:
        clean = extract_veneer_color_name(color).lower()
        if not clean:
            return None
        self.cur.execute("SELECT name, COALESCE(category,''), COALESCE(item_kind,''), COALESCE(default_edge_band,'') FROM warehouse_items")
        for nm, db_cat, db_kind, dedge in self.cur.fetchall():
            if resolve_item_kind(str(nm), str(db_cat), str(db_kind)) != "veneer":
                continue
            if str(nm).strip().lower() == color.strip().lower() or extract_veneer_color_name(str(nm)).lower() == clean:
                return str(nm), str(dedge or "")
        return None

    def find_edge_band_item(self, edge_name: str) -> Optional[str]:
        clean = extract_edge_band_name(edge_name).lower()
        if not clean:
            return None
        self.cur.execute("SELECT name, COALESCE(category,''), COALESCE(item_kind,'') FROM warehouse_items")
        for nm, db_cat, db_kind in self.cur.fetchall():
            if resolve_item_kind(str(nm), str(db_cat), str(db_kind)) != "edge_band":
                continue
            if str(nm).strip().lower() == edge_name.strip().lower() or extract_edge_band_name(str(nm)).lower() == clean:
                return str(nm)
        return None

    def find_ready_face_item(self, model: str, bracket: str) -> Optional[tuple[str, str, str]]:
        target_kind = "face_large" if bracket == "large" else "face_small"
        clean = extract_face_model_name(model).lower()
        if not clean:
            return None
        self.cur.execute(
            "SELECT name, COALESCE(category,''), COALESCE(item_kind,''), COALESCE(default_veneer,''), COALESCE(default_edge_band,'') FROM warehouse_items"
        )
        for nm, db_cat, db_kind, dven, dedge in self.cur.fetchall():
            if resolve_item_kind(str(nm), str(db_cat), str(db_kind)) != target_kind:
                continue
            if str(nm).strip().lower() == model.strip().lower() or extract_face_model_name(str(nm)).lower() == clean:
                return str(nm), str(dven or ""), str(dedge or "")
        return None

    def find_mdf_item_name(self) -> str:
        self.cur.execute("SELECT name, COALESCE(category,''), COALESCE(item_kind,'') FROM warehouse_items")
        rows = self.cur.fetchall()
        for nm, _, _ in rows:
            if str(nm) == "لوح MDF 280*210":
                return str(nm)
        for nm, db_cat, db_kind in rows:
            if resolve_item_kind(str(nm), str(db_cat), str(db_kind)) == "mdf":
                return str(nm)
        return "لوح MDF 280*210"

    def resolve_auto_door_image(self, model: str, measure: str, color: str) -> tuple[str, str]:
        def _img_for_name(nm: str) -> str:
            if not nm:
                return ""
            row = self.cur.execute(
                "SELECT COALESCE(image_path,'') FROM warehouse_items WHERE name=?", (nm,)
            ).fetchone()
            p = str(row[0] or "") if row else ""
            return p if p and os.path.exists(p) else ""

        bracket = door_size_bracket(measure)
        cnc = is_cnc_model(model)
        if not cnc and str(model or "").strip():
            face = self.find_ready_face_item(model, bracket)
            if face:
                p = _img_for_name(face[0])
                if p:
                    return p, face[0]
                if face[1]:
                    ven_f = self.find_veneer_item_by_color(face[1])
                    if ven_f:
                        pv = _img_for_name(ven_f[0])
                        if pv:
                            return pv, ven_f[0]

        if str(color or "").strip():
            ven = self.find_veneer_item_by_color(color)
            if ven:
                pv = _img_for_name(ven[0])
                if pv:
                    return pv, ven[0]
            eb = self.find_edge_band_item(color)
            if eb:
                pe = _img_for_name(eb)
                if pe:
                    return pe, eb
        return "", ""

    def get_veneer_color_options(self) -> list[str]:
        self.cur.execute("SELECT name, COALESCE(category,''), COALESCE(item_kind,'') FROM warehouse_items ORDER BY name")
        out: list[str] = []
        for nm, db_cat, db_kind in self.cur.fetchall():
            if resolve_item_kind(str(nm), str(db_cat), str(db_kind)) == "veneer":
                c = extract_veneer_color_name(str(nm))
                if c and c not in out:
                    out.append(c)
        return out

    def get_edge_band_options(self) -> list[str]:
        self.cur.execute("SELECT name, COALESCE(category,''), COALESCE(item_kind,'') FROM warehouse_items ORDER BY name")
        out: list[str] = []
        for nm, db_cat, db_kind in self.cur.fetchall():
            if resolve_item_kind(str(nm), str(db_cat), str(db_kind)) == "edge_band":
                e = extract_edge_band_name(str(nm))
                if e and e not in out:
                    out.append(e)
        return out

    def get_face_models_for_bracket(self, bracket: str) -> list[str]:
        target_kind = "face_large" if bracket == "large" else "face_small"
        self.cur.execute("SELECT name, COALESCE(category,''), COALESCE(item_kind,'') FROM warehouse_items ORDER BY name")
        out: list[str] = []
        for nm, db_cat, db_kind in self.cur.fetchall():
            if resolve_item_kind(str(nm), str(db_cat), str(db_kind)) == target_kind:
                m = extract_face_model_name(str(nm))
                if m and m not in out:
                    out.append(m)
        return out

    def compute_order_material_plan(
        self,
        model: str,
        measure: str,
        color: str,
        doors_count: int,
        has_doors: bool = True,
        jarjooba_included: bool = False,
        jarjooba_count: int = 0,
        jarjooba_length: str = "",
        covers_included: bool = False,
        covers_count: int = 0,
        covers_length: str = "",
    ) -> dict:
        dn = max(0, doors_count) if has_doors else 0
        doors_active = dn > 0
        dtype = "cnc" if is_cnc_model(model) else "imported"
        bracket = door_size_bracket(measure)

        j_raw = max(0, jarjooba_count)
        k_raw = max(0, covers_count)
        j_len = parse_length_cm(jarjooba_length)
        k_len = parse_length_cm(covers_length)

        eff_j = (j_raw if j_raw > 0 else dn) if (doors_active and (jarjooba_included or j_raw > 0)) else (0 if doors_active else j_raw)
        eff_k = (k_raw if k_raw > 0 else dn) if (doors_active and (covers_included or k_raw > 0)) else (0 if doors_active else k_raw)

        matched_face_name = ""
        matched_face_veneer = ""
        matched_face_edge = ""
        if doors_active and dtype == "imported":
            found_face = self.find_ready_face_item(model, bracket)
            if found_face:
                matched_face_name, matched_face_veneer, matched_face_edge = found_face
            elif str(model or "").strip():
                matched_face_name = format_face_item_name(model, bracket)
            else:
                matched_face_name = "وجه باب جاهز 91*235" if bracket == "large" else "وجه باب جاهز 91*215"

        raw_color = str(color or "").strip() or matched_face_veneer
        matched_veneer = self.find_veneer_item_by_color(raw_color) if raw_color else None
        veneer_item_name = matched_veneer[0] if matched_veneer else (format_veneer_item_name(raw_color) if raw_color else "قشرة")

        raw_edge_band = (
            (matched_face_edge or raw_color)
            if dtype == "imported"
            else ((matched_veneer[1] if matched_veneer else "") or raw_color)
        )
        matched_edge_band = self.find_edge_band_item(raw_edge_band) if raw_edge_band else None
        edge_band_item_name = (
            matched_edge_band
            if matched_edge_band
            else (format_edge_band_item_name(raw_edge_band) if raw_edge_band else "شريط الحافة")
        )

        line_map: dict[str, dict] = {}

        def _add_line(nm: str, unit: str, qty: float, cat: str, ikind: str, detail: str) -> None:
            q = round(qty, 4)
            if q <= 0 or not nm:
                return
            if nm in line_map:
                line_map[nm]["qty"] = round(line_map[nm]["qty"] + q, 4)
                if detail and detail not in line_map[nm]["detail"]:
                    line_map[nm]["detail"] += f" + {detail}"
            else:
                line_map[nm] = {
                    "item_name": nm,
                    "unit": unit,
                    "qty": q,
                    "category": cat,
                    "item_kind": ikind,
                    "detail": detail,
                }

        if doors_active:
            self.cur.execute(
                "SELECT item_name, unit, qty_per_door FROM bom_rules WHERE door_type=? AND size_bracket=?",
                (dtype, bracket),
            )
            for r_nm, r_unit, r_qper in self.cur.fetchall():
                qty_val = round(_to_float(r_qper) * dn, 4)
                if qty_val <= 0:
                    continue
                r_nm_s = str(r_nm).strip()
                r_kind = resolve_item_kind(r_nm_s, dtype)
                if r_kind == "veneer":
                    _add_line(veneer_item_name, str(r_unit or "m2"), qty_val, "cnc", "veneer", f"CNC × {dn}")
                elif r_kind == "edge_band":
                    _add_line(
                        edge_band_item_name,
                        str(r_unit or "m"),
                        qty_val,
                        "shared",
                        "edge_band",
                        f"{'CNC' if dtype == 'cnc' else 'وجه جاهز'} × {dn}",
                    )
                elif r_kind in ("face_small", "face_large"):
                    _add_line(
                        matched_face_name,
                        str(r_unit or "قطعة"),
                        qty_val,
                        "imported",
                        "face_large" if bracket == "large" else "face_small",
                        f"وجه جاهز × {dn}",
                    )
                elif r_kind == "mdf":
                    _add_line(self.find_mdf_item_name(), str(r_unit or "قطعة"), qty_val, "cnc", "mdf", f"CNC × {dn}")
                else:
                    _add_line(r_nm_s, str(r_unit or "قطعة"), qty_val, "shared", "shared", f"{dn} باب")

        if eff_j > 0:
            if doors_active:
                rate = lookup_jarjooba_with_doors_veneer(j_len if j_len > 0 else 210.0)
                _add_line(veneer_item_name, "m2", eff_j * rate, "cnc", "veneer", f"جرجوب ({int(j_len) if j_len > 0 else 210}) × {eff_j}")
            elif j_len > 0:
                _add_line(veneer_item_name, "m2", eff_j * (j_len / 100.0) * 0.4, "cnc", "veneer", f"جرجوب منفرد {j_len:g}سم × {eff_j}")

        if eff_k > 0:
            if doors_active:
                rate = lookup_covers_with_doors_veneer(k_len if k_len > 0 else 230.0)
                _add_line(veneer_item_name, "m2", eff_k * rate, "cnc", "veneer", f"كفرات ({int(k_len) if k_len > 0 else 230}) × {eff_k}")
            elif k_len > 0:
                _add_line(veneer_item_name, "m2", eff_k * (k_len / 100.0) * 0.3, "cnc", "veneer", f"كفرات منفردة {k_len:g}سم × {eff_k}")

        return {
            "has_doors": doors_active,
            "doors_count": dn,
            "door_type": dtype,
            "bracket": bracket,
            "lines": list(line_map.values()),
        }

    def reverse_order_warehouse_deduction(self, order_no: str) -> None:
        ono = str(order_no or "").strip()
        if not ono:
            return
        self.cur.execute(
            "SELECT id, item_name, qty FROM warehouse_movements "
            "WHERE ref_order_no=? AND notes LIKE '[تلقائي - فاتورة]%'",
            (ono,),
        )
        prev_rows = self.cur.fetchall()
        for _, nm, qty in prev_rows:
            self.cur.execute(
                "UPDATE warehouse_items SET consumed_qty = MAX(0, consumed_qty - ?) WHERE name=?",
                (_to_float(qty), str(nm)),
            )
        if prev_rows:
            self.cur.execute(
                "DELETE FROM warehouse_movements WHERE ref_order_no=? AND notes LIKE '[تلقائي - فاتورة]%'",
                (ono,),
            )
            self.conn.commit()

    def sync_order_warehouse_deduction(
        self,
        order_no: str,
        model: str,
        measure: str,
        color: str,
        doors_count: int,
        order_date: str,
        has_doors: bool = True,
        jarjooba_included: bool = False,
        jarjooba_count: int = 0,
        jarjooba_length: str = "",
        covers_included: bool = False,
        covers_count: int = 0,
        covers_length: str = "",
    ) -> list[tuple[str, float, str, float]]:
        ono = str(order_no or "").strip()
        if not ono:
            return []
        self.reverse_order_warehouse_deduction(ono)

        plan = self.compute_order_material_plan(
            model=model,
            measure=measure,
            color=color,
            doors_count=doors_count,
            has_doors=has_doors,
            jarjooba_included=jarjooba_included,
            jarjooba_count=jarjooba_count,
            jarjooba_length=jarjooba_length,
            covers_included=covers_included,
            covers_count=covers_count,
            covers_length=covers_length,
        )
        if not plan["lines"]:
            return []

        dt_str = str(order_date or "").strip() or str(date.today())
        header_tag = (
            f"{'CNC' if plan['door_type'] == 'cnc' else 'وجه جاهز'} ({measure or 'قياسي'}) × {plan['doors_count']} باب"
            if plan["has_doors"]
            else "جرجوب/كفرات منفرد"
        )
        touched: set[str] = set()

        for line in plan["lines"]:
            item_nm = line["item_name"]
            q_val = line["qty"]
            cat = line["category"]
            ikind = line["item_kind"]
            unit = line["unit"]
            note_txt = f"[تلقائي - فاتورة] {header_tag} — {line['detail']}"
            touched.add(item_nm)

            self.cur.execute("SELECT id FROM warehouse_items WHERE name=?", (item_nm,))
            if not self.cur.fetchone():
                self.cur.execute(
                    "INSERT INTO warehouse_items (name, unit, incoming_qty, consumed_qty, min_alert, category, item_kind, notes) "
                    "VALUES (?,?,0,0,0,?,?,?)",
                    (item_nm, unit, cat, ikind, "مضاف تلقائياً من التركيبة"),
                )
            self.cur.execute(
                "UPDATE warehouse_items SET consumed_qty = consumed_qty + ? WHERE name=?",
                (q_val, item_nm),
            )
            self.cur.execute(
                "INSERT INTO warehouse_movements (item_name, move_type, qty, move_date, ref_order_no, category, notes) "
                "VALUES (?,?,?,?,?,?,?)",
                (item_nm, "مستهلك", q_val, dt_str, ono, cat, note_txt),
            )
        self.conn.commit()
        return [c for c in self.get_critical_warehouse_items() if c[0] in touched]

    def get_critical_warehouse_items(self) -> list[tuple[str, float, str, float]]:
        self.cur.execute(
            "SELECT name, unit, incoming_qty, consumed_qty, min_alert FROM warehouse_items ORDER BY name"
        )
        critical: list[tuple[str, float, str, float]] = []
        for nm, unit, inc, cons, min_a in self.cur.fetchall():
            inc_f, cons_f, min_f = _to_float(inc), _to_float(cons), _to_float(min_a)
            rem = inc_f - cons_f
            if rem < 0 or ((inc_f > 0 or cons_f > 0) and (rem <= 0 or (min_f > 0 and rem <= min_f))):
                critical.append((str(nm), rem, str(unit or ""), min_f))
        return critical

    def get_approx_doors_capacity(
        self, jar_len_cm: float = 0.0, cov_len_cm: float = 0.0
    ) -> tuple[dict[str, int], dict[str, dict[str, int]], dict[str, str], dict[str, float]]:
        self.cur.execute(
            "SELECT name, incoming_qty, consumed_qty, COALESCE(category, ''), COALESCE(item_kind, ''), "
            "COALESCE(default_veneer, '') FROM warehouse_items"
        )
        wrows = self.cur.fetchall()
        rules = self.get_bom_rules()

        def _rate_by_kind(dtype: str, bracket: str, target_kind: str, fallback: float) -> float:
            for _, rdt, rbr, rnm, _, rq in rules:
                if str(rdt) == dtype and str(rbr) == bracket and resolve_item_kind(str(rnm), dtype) == target_kind:
                    qf = _to_float(rq)
                    if qf > 0:
                        return qf
            return fallback

        def _rate_by_name(dtype: str, bracket: str, part: str, fallback: float) -> float:
            for _, rdt, rbr, rnm, _, rq in rules:
                if str(rdt) == dtype and str(rbr) == bracket and part in str(rnm):
                    qf = _to_float(rq)
                    if qf > 0:
                        return qf
            return fallback

        jar_v = lookup_jarjooba_with_doors_veneer(jar_len_cm) if jar_len_cm > 0 else 0.0
        cov_v = lookup_covers_with_doors_veneer(cov_len_cm) if cov_len_cm > 0 else 0.0
        acc_v = round(jar_v + cov_v, 4)

        wood_rem = 0.0
        edge_rem = 0.0
        mdf_rem = 0.0
        total_veneer_rem = 0.0
        veneer_rem_by_color: dict[str, float] = {}

        item_rems: list[tuple[str, float, str, str]] = []
        for nm, inc, cons, db_cat, db_kind, dven in wrows:
            nm_s = str(nm)
            rem = max(0.0, _to_float(inc) - _to_float(cons))
            kind = resolve_item_kind(nm_s, str(db_cat), str(db_kind))
            dven_s = str(dven or "").strip()
            item_rems.append((nm_s, rem, kind, dven_s))
            if "خشب جام" in nm_s:
                wood_rem += rem
            elif kind == "edge_band" or "شريط" in nm_s:
                edge_rem += rem
            elif kind == "mdf":
                mdf_rem += rem
            elif kind == "veneer":
                total_veneer_rem += rem
                veneer_rem_by_color[extract_veneer_color_name(nm_s).lower()] = rem

        cnc_wood_s = _rate_by_name("cnc", "small", "خشب جام", 0.02)
        cnc_wood_l = _rate_by_name("cnc", "large", "خشب جام", 0.025)
        cnc_edge_s = _rate_by_name("cnc", "small", "شريط", 7.0)
        cnc_edge_l = _rate_by_name("cnc", "large", "شريط", 8.0)
        cnc_mdf_s = _rate_by_kind("cnc", "small", "mdf", 1.0)
        cnc_mdf_l = _rate_by_kind("cnc", "large", "mdf", 1.0)
        cnc_base_ven_s = _rate_by_kind("cnc", "small", "veneer", 6.0)
        cnc_base_ven_l = _rate_by_kind("cnc", "large", "veneer", 8.0)
        cnc_full_ven_s = round(cnc_base_ven_s + acc_v, 4)
        cnc_full_ven_l = round(cnc_base_ven_l + acc_v, 4)

        imp_wood_s = _rate_by_name("imported", "small", "خشب جام", 0.02)
        imp_wood_l = _rate_by_name("imported", "large", "خشب جام", 0.025)
        imp_edge_s = _rate_by_name("imported", "small", "شريط", 7.0)
        imp_edge_l = _rate_by_name("imported", "large", "شريط", 8.0)
        imp_face_s = _rate_by_kind("imported", "small", "face_small", 2.0)
        imp_face_l = _rate_by_kind("imported", "large", "face_large", 2.0)

        cnc_shared_s = min(int(wood_rem // cnc_wood_s), int(edge_rem // cnc_edge_s), int(mdf_rem // cnc_mdf_s))
        cnc_shared_l = min(int(wood_rem // cnc_wood_l), int(edge_rem // cnc_edge_l), int(mdf_rem // cnc_mdf_l))
        imp_shared_s = min(int(wood_rem // imp_wood_s), int(edge_rem // imp_edge_s))
        imp_shared_l = min(int(wood_rem // imp_wood_l), int(edge_rem // imp_edge_l))

        item_door_caps: dict[str, dict[str, int]] = {}
        item_bottlenecks: dict[str, str] = {}
        face_small_sum = 0
        face_large_sum = 0

        for nm_s, rem, kind, dven_s in item_rems:
            if kind == "veneer":
                item_door_caps[nm_s] = {
                    "small": int(rem // cnc_full_ven_s),
                    "large": int(rem // cnc_full_ven_l),
                }
            elif kind in ("face_large", "face_small"):
                rate = imp_face_l if kind == "face_large" else imp_face_s
                face_only = int(rem // rate)
                cap = face_only
                if acc_v > 0 and dven_s:
                    clean_v = extract_veneer_color_name(dven_s)
                    key_v = clean_v.lower()
                    if key_v in veneer_rem_by_color:
                        ven_only = int(veneer_rem_by_color[key_v] // acc_v)
                        cap = min(face_only, ven_only)
                        if ven_only < face_only:
                            item_bottlenecks[nm_s] = f"العائق: قشرة {clean_v} ({ven_only})"
                if kind == "face_large":
                    item_door_caps[nm_s] = {"large": cap}
                    face_large_sum += cap
                else:
                    item_door_caps[nm_s] = {"small": cap}
                    face_small_sum += cap
            elif kind == "mdf":
                item_door_caps[nm_s] = {"small": int(rem // cnc_mdf_s), "large": int(rem // cnc_mdf_l)}
            elif "خشب جام" in nm_s:
                item_door_caps[nm_s] = {
                    "small": int(rem // max(cnc_wood_s, imp_wood_s)),
                    "large": int(rem // max(cnc_wood_l, imp_wood_l)),
                }
            elif kind == "edge_band" or "شريط" in nm_s:
                item_door_caps[nm_s] = {
                    "small": int(rem // max(cnc_edge_s, imp_edge_s)),
                    "large": int(rem // max(cnc_edge_l, imp_edge_l)),
                }

        ven_acc_global = int(total_veneer_rem // acc_v) if acc_v > 0 else 10**9
        face_small_only_sum = sum(
            int(rem // imp_face_s) for _, rem, kind, _ in item_rems if kind == "face_small"
        )
        face_large_only_sum = sum(
            int(rem // imp_face_l) for _, rem, kind, _ in item_rems if kind == "face_large"
        )
        raw_primary = {
            "cnc_small": int(total_veneer_rem // cnc_full_ven_s),
            "cnc_large": int(total_veneer_rem // cnc_full_ven_l),
            "imported_small": face_small_only_sum,
            "imported_large": face_large_only_sum,
        }
        cnc_deficits: list[str] = []
        imp_deficits: list[str] = []
        if wood_rem <= 0:
            cnc_deficits.append("خشب جام")
            imp_deficits.append("خشب جام")
        if edge_rem <= 0:
            cnc_deficits.append("شريط الحافة")
            imp_deficits.append("شريط الحافة")
        if mdf_rem <= 0:
            cnc_deficits.append("لوح MDF")

        summary_caps = {
            "cnc_small": min(cnc_shared_s, raw_primary["cnc_small"]),
            "cnc_large": min(cnc_shared_l, raw_primary["cnc_large"]),
            "imported_small": min(imp_shared_s, face_small_sum, ven_acc_global),
            "imported_large": min(imp_shared_l, face_large_sum, ven_acc_global),
        }
        meta = {
            "acc_v": acc_v,
            "cnc_base_s": cnc_base_ven_s,
            "cnc_base_l": cnc_base_ven_l,
            "cnc_full_s": cnc_full_ven_s,
            "cnc_full_l": cnc_full_ven_l,
            "raw_primary": raw_primary,
            "cnc_deficits": cnc_deficits,
            "imp_deficits": imp_deficits,
            "wood_rem": wood_rem,
            "edge_rem": edge_rem,
            "mdf_rem": mdf_rem,
            "cnc_wood_s": cnc_wood_s,
            "cnc_wood_l": cnc_wood_l,
            "cnc_edge_s": cnc_edge_s,
            "cnc_edge_l": cnc_edge_l,
            "cnc_mdf_s": cnc_mdf_s,
            "cnc_mdf_l": cnc_mdf_l,
            "imp_face_s": imp_face_s,
            "imp_face_l": imp_face_l,
        }
        return summary_caps, item_door_caps, item_bottlenecks, meta


MODERN_QSS = """
QMainWindow, QDialog {
    background-color: #F8FAFC;
    color: #0F172A;
    font-family: "Segoe UI", "Tahoma", sans-serif;
    font-size: 15px;
}

QFrame#Card {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 10px;
}

QFrame#HeaderBar, QFrame#ToolBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #E2E8F0;
}

QFrame#FormHeader {
    background-color: #F8FAFC;
    border-bottom: 1px solid #E2E8F0;
    border-top-left-radius: 10px;
    border-top-right-radius: 10px;
}

QFrame#FormFooter {
    background-color: #F8FAFC;
    border-top: 1px solid #E2E8F0;
    border-bottom-left-radius: 10px;
    border-bottom-right-radius: 10px;
}

QFrame#SummaryBox {
    background-color: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
}

QFrame#PricingGrid {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
}

QLabel#BrandTitle {
    font-size: 18px;
    font-weight: 700;
    color: #0F172A;
}

QLabel#SectionTitle {
    font-size: 16px;
    font-weight: 700;
    color: #0F172A;
    padding-top: 4px;
}

QLabel#FieldLabel {
    font-size: 14px;
    font-weight: 700;
    color: #1E293B;
}

QLabel#StatLabel {
    font-size: 14px;
    font-weight: 600;
    color: #334155;
}

QLabel#StatGreen {
    font-size: 18px;
    font-weight: 700;
    color: #047857;
}

QLabel#StatRed {
    font-size: 18px;
    font-weight: 700;
    color: #BE123C;
}

QLineEdit, QComboBox, QTextEdit, QSpinBox, QDoubleSpinBox {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 6px 10px;
    color: #0F172A;
    font-size: 16px;
    font-weight: 600;
    min-height: 28px;
}

QComboBox QAbstractItemView {
    font-size: 15px;
    padding: 4px;
    selection-background-color: #CCFBF1;
    selection-color: #0F172A;
}

QLineEdit:disabled, QLineEdit:read-only {
    background-color: #F1F5F9;
    color: #334155;
}

QLineEdit:focus, QComboBox:focus, QTextEdit:focus, QSpinBox:focus, QDoubleSpinBox:focus {
    border: 2px solid #0F766E;
}

QCheckBox {
    font-size: 15px;
    font-weight: 600;
    color: #0F172A;
    spacing: 6px;
}

QPushButton {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 7px 14px;
    color: #1E293B;
    font-size: 15px;
    font-weight: 600;
}

QPushButton:hover {
    background-color: #F1F5F9;
    color: #0F172A;
}

QPushButton#PrimaryBtn {
    background-color: #0F766E;
    border: 1px solid #0F766E;
    color: #FFFFFF;
    font-size: 15px;
    font-weight: 700;
    padding: 8px 18px;
}

QPushButton#PrimaryBtn:hover {
    background-color: #115E59;
}

QPushButton#UpdateBtn {
    background-color: #FEF3C7;
    border: 1px solid #FCD34D;
    color: #92400E;
    font-size: 15px;
    font-weight: 700;
    padding: 8px 16px;
}

QPushButton#UpdateBtn:hover {
    background-color: #FDE68A;
}

QPushButton#DeleteBtn {
    background-color: #FFFFFF;
    border: 1px solid #FECDD3;
    color: #BE123C;
    font-size: 15px;
    font-weight: 700;
    padding: 8px 16px;
}

QPushButton#DeleteBtn:hover {
    background-color: #FFF1F2;
}

QPushButton#NavLink {
    background-color: transparent;
    border: none;
    color: #334155;
    font-size: 15px;
    font-weight: 600;
    padding: 6px 10px;
}

QPushButton#NavLink:hover {
    color: #0F172A;
    text-decoration: underline;
}

QPushButton#FilterTab {
    background-color: #F1F5F9;
    border: 1px solid transparent;
    color: #334155;
    font-size: 14px;
    padding: 6px 11px;
}

QPushButton#FilterTab[active="true"] {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    color: #0F172A;
}

QPushButton#AlertBanner {
    background-color: #FFF1F2;
    border: 1px solid #FECDD3;
    color: #9F1239;
    font-size: 14px;
    font-weight: 700;
    padding: 6px 12px;
}

QPushButton#AlertBanner[ok="true"] {
    background-color: #ECFDF5;
    border: 1px solid #A7F3D0;
    color: #065F46;
}

QPushButton#AlertBanner[warn="true"] {
    background-color: #FFFBEB;
    border: 1px solid #FDE68A;
    color: #92400E;
}

QMenu {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 8px;
    padding: 6px;
    font-size: 15px;
    font-weight: 600;
    color: #0F172A;
}

QMenu::item {
    padding: 8px 18px;
    border-radius: 6px;
}

QMenu::item:selected {
    background-color: #CCFBF1;
    color: #0F766E;
}

QTableWidget {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 6px;
    gridline-color: #F1F5F9;
    selection-background-color: #CCFBF1;
    selection-color: #0F172A;
    font-size: 15px;
    font-weight: 600;
}

QHeaderView::section {
    background-color: #F8FAFC;
    color: #1E293B;
    font-weight: 700;
    font-size: 14px;
    padding: 9px 6px;
    border: none;
    border-bottom: 1px solid #E2E8F0;
    border-left: 1px solid #F1F5F9;
}

QScrollArea {
    border: none;
    background-color: transparent;
}
"""


class OptionsEditorDialog(QDialog):
    def __init__(self, db: LegacyDoorsDB, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.db = db
        self.setWindowTitle("تعديل القوائم")
        self.resize(520, 460)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        cat_names = {
            "model": "الموديل",
            "color": "اللون",
            "lock_type": "نوع الكيلون",
            "maliya": "المالية",
            "paid_currency": "عملة العربون",
        }
        self.tabs = QTabWidget()
        for cat, label in cat_names.items():
            page = QWidget()
            v = QVBoxLayout(page)
            v.setSpacing(8)
            row = QHBoxLayout()
            inp = QLineEdit()
            inp.setPlaceholderText(f"أضف قيمة جديدة إلى {label}...")
            add_btn = QPushButton("اضافة قيمة جديدة")
            add_btn.setObjectName("PrimaryBtn")
            lw = QListWidget()
            lw.addItems(self.db.get_opts(cat))
            del_btn = QPushButton("حذف المحدد")
            del_btn.setObjectName("DeleteBtn")

            add_btn.clicked.connect(lambda _=False, c=cat, i=inp, l=lw: self._add(c, i, l))
            del_btn.clicked.connect(lambda _=False, c=cat, l=lw: self._del(c, l))

            row.addWidget(inp)
            row.addWidget(add_btn)
            v.addLayout(row)
            v.addWidget(lw)
            v.addWidget(del_btn)
            self.tabs.addTab(page, label)

        layout.addWidget(self.tabs)

    def _add(self, cat: str, inp: QLineEdit, lw: QListWidget) -> None:
        v = inp.text().strip()
        if not v:
            return
        self.db.cur.execute("INSERT INTO dropdown_options (cat,val) VALUES (?,?)", (cat, v))
        self.db.conn.commit()
        lw.addItem(v)
        inp.clear()

    def _del(self, cat: str, lw: QListWidget) -> None:
        item = lw.currentItem()
        if not item:
            return
        self.db.cur.execute("DELETE FROM dropdown_options WHERE cat=? AND val=?", (cat, item.text()))
        self.db.conn.commit()
        lw.takeItem(lw.row(item))


class StatsDialog(QDialog):
    def __init__(self, db: LegacyDoorsDB, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.db = db
        self.setWindowTitle("احصائيات - سحب العميل + قياسات + الوان")
        self.resize(1060, 720)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        top = QHBoxLayout()
        top.addWidget(QLabel("اسم العميل:"))
        self.cust_entry = QLineEdit()
        self.cust_entry.setFixedWidth(180)
        top.addWidget(self.cust_entry)

        top.addWidget(QLabel("الشهر (2026-12):"))
        self.month_entry = QLineEdit()
        self.month_entry.setFixedWidth(100)
        top.addWidget(self.month_entry)

        top.addWidget(QLabel("السنة (2026):"))
        self.year_entry = QLineEdit()
        self.year_entry.setFixedWidth(85)
        top.addWidget(self.year_entry)

        hint = QLabel("اترك الشهر والسنة فارغة = كل الفترة")
        hint.setObjectName("StatLabel")
        top.addWidget(hint)
        top.addStretch(1)

        show_btn = QPushButton("عرض الاحصائية")
        show_btn.setObjectName("PrimaryBtn")
        show_btn.clicked.connect(self.load_stats)
        top.addWidget(show_btn)

        print_btn = QPushButton("طباعة الاحصائيات")
        print_btn.clicked.connect(self.print_stats_now)
        top.addWidget(print_btn)
        layout.addLayout(top)

        self.summary_lbl = QLabel("")
        self.summary_lbl.setStyleSheet(
            "background:#ECFDF5; border:1px solid #A7F3D0; border-radius:8px; padding:10px; font-weight:700; color:#065F46;"
        )
        layout.addWidget(self.summary_lbl)

        tabs = QTabWidget()
        self.t2 = QTableWidget(0, 7)
        self.t2.setHorizontalHeaderLabels(
            ["العميل", "عدد الفواتير", "عدد الابواب", "المبلغ الكلي $", "المدفوع $", "المتبقي $", "طلبات متبقية"]
        )
        self.t2.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.t2.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        tabs.addTab(self.t2, "1) ملخص سحب العملاء")

        self.t3 = QTableWidget(0, 4)
        self.t3.setHorizontalHeaderLabels(["القياس", "عدد الابواب", "قيمة الابواب $", "عدد الفواتير"])
        self.t3.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.t3.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        tabs.addTab(self.t3, "2) القياسات المطلوبة")

        self.t4 = QTableWidget(0, 4)
        self.t4.setHorizontalHeaderLabels(["الموديل", "اللون", "العدد", "القيمة $"])
        self.t4.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.t4.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        tabs.addTab(self.t4, "3) اللون + الموديل سوية")

        layout.addWidget(tabs, 1)
        self.load_stats()

    def load_stats(self) -> None:
        self.t2.setRowCount(0)
        self.t3.setRowCount(0)
        self.t4.setRowCount(0)

        cust = self.cust_entry.text().strip()
        m = self.month_entry.text().strip().replace("/", "-")
        y = self.year_entry.text().strip()

        conds: list[str] = []
        params: list[str] = []
        if cust:
            conds.append("customer LIKE ?")
            params.append(f"%{cust}%")
        if m:
            if len(m) == 2 and m.isdigit():
                m = f"{date.today().year}-{m}"
            conds.append("(order_date LIKE ? OR mfg_date LIKE ?)")
            params += [f"{m}%", f"{m}%"]
        if y:
            conds.append("(order_date LIKE ? OR mfg_date LIKE ?)")
            params += [f"{y}%", f"{y}%"]

        where = " WHERE " + " AND ".join(conds) if conds else ""
        self.db.cur.execute(
            f"SELECT customer,doors_count,measure,model,color,price,paid,paid_currency,exchange_rate,"
            f"maliya_price,maliya_count,maliya,jargouba_price,kafarat_price,jargouba_count,kafarat_count "
            f"FROM orders{where}",
            params,
        )
        rows = self.db.cur.fetchall()
        if not rows:
            self.summary_lbl.setText("لا توجد نتائج لهذا البحث")
            return

        agg: dict[str, list[float]] = {}
        meas_agg: dict[str, list[float]] = {}
        color_model_agg: dict[tuple[str, str], list[float]] = {}
        total_doors_all = 0.0
        total_val_all = 0.0
        total_paid_all = 0.0

        for cust2, dc, meas, mod, col, price, paid, curr, rate, mp, mc, mal, jp, kp, jc2, kc2 in rows:
            n = _to_float(dc)
            pr = _to_float(price)
            pd = _to_float(paid)
            if str(mal).strip() == "لا":
                mpp = 0.0
                mcc = 0.0
            else:
                mpp = _to_float(mp)
                mcc = _to_float(mc)
            rt = _to_float(rate or 1500) or 1500.0
            tot = (pr * n) + (_to_float(jp) * _to_float(jc2)) + (_to_float(kp) * _to_float(kc2)) + (mpp * mcc)
            paid_usd = pd if str(curr).strip() == "$" else pd / rt
            rem2 = tot - paid_usd
            total_doors_all += n
            total_val_all += tot
            total_paid_all += paid_usd

            c_key = str(cust2 or "بدون اسم")
            if c_key not in agg:
                agg[c_key] = [0.0, 0.0, 0.0, 0.0, 0.0, 0.0]
            agg[c_key][0] += 1
            agg[c_key][1] += n
            agg[c_key][2] += tot
            agg[c_key][3] += paid_usd
            agg[c_key][4] += rem2
            if rem2 > 0.01:
                agg[c_key][5] += 1

            key_m = str(meas or "بدون قياس").strip() or "بدون قياس"
            if key_m not in meas_agg:
                meas_agg[key_m] = [0.0, 0.0, 0.0]
            meas_agg[key_m][0] += n
            meas_agg[key_m][1] += pr * n
            meas_agg[key_m][2] += 1

            key_cm = (str(mod or "بدون موديل").strip() or "بدون موديل", str(col or "بدون لون").strip() or "بدون لون")
            if key_cm not in color_model_agg:
                color_model_agg[key_cm] = [0.0, 0.0]
            color_model_agg[key_cm][0] += n
            color_model_agg[key_cm][1] += pr * n

        self.t2.setRowCount(len(agg))
        for r_idx, (c_name, v) in enumerate(agg.items()):
            vals = [c_name, str(int(v[0])), str(int(v[1])), f"{v[2]:.2f}", f"{v[3]:.2f}", f"{v[4]:.2f}", str(int(v[5]))]
            for c_idx, txt in enumerate(vals):
                self.t2.setItem(r_idx, c_idx, QTableWidgetItem(txt))

        sorted_meas = sorted(meas_agg.items(), key=lambda x: -x[1][0])
        self.t3.setRowCount(len(sorted_meas))
        for r_idx, (k2, v) in enumerate(sorted_meas):
            vals = [k2, str(int(v[0])), f"{v[1]:.2f}", str(int(v[2]))]
            for c_idx, txt in enumerate(vals):
                self.t3.setItem(r_idx, c_idx, QTableWidgetItem(txt))

        sorted_cm = sorted(color_model_agg.items(), key=lambda x: -x[1][0])
        self.t4.setRowCount(len(sorted_cm))
        for r_idx, ((mod_k, col_k), v) in enumerate(sorted_cm):
            vals = [mod_k, col_k, str(int(v[0])), f"{v[1]:.2f}"]
            for c_idx, txt in enumerate(vals):
                self.t4.setItem(r_idx, c_idx, QTableWidgetItem(txt))

        period = f"شهر {m}" if m else f"سنة {y}" if y else "كل الفترة"
        who = f"العميل: {cust}" if cust else "كل العملاء"
        self.summary_lbl.setText(
            f"{who} | {period} | فواتير: {len(rows)} | ابواب: {int(total_doors_all)} | "
            f"القيمة: {total_val_all:.2f}$ | المدفوع: {total_paid_all:.2f}$ | الباقي: {total_val_all - total_paid_all:.2f}$"
        )

    def print_stats_now(self) -> None:
        def read_rows(t: QTableWidget) -> list[list[str]]:
            return [
                [t.item(r, c).text() if t.item(r, c) else "" for c in range(t.columnCount())]
                for r in range(t.rowCount())
            ]

        rows2 = "".join(f"<tr>{''.join(f'<td>{cell}</td>' for cell in r)}</tr>" for r in read_rows(self.t2))
        rows3 = "".join(f"<tr>{''.join(f'<td>{cell}</td>' for cell in r)}</tr>" for r in read_rows(self.t3))
        rows4 = "".join(f"<tr>{''.join(f'<td>{cell}</td>' for cell in r)}</tr>" for r in read_rows(self.t4))

        html = f"""
        <html dir="rtl"><head><meta charset="utf-8"><title>تقرير الاحصائيات</title>
        <style>
        body{{font-family:'Times New Roman'; margin:20px; background:#fff;}}
        h2{{text-align:center; color:#0a4d3f;}}
        .summary{{text-align:center; font-size:18px; font-weight:bold; border:2px solid #0a4d3f; padding:10px; margin:15px 0; background:#e8f5e9;}}
        h3{{color:#0a4d3f; border-bottom:2px solid #0a4d3f; padding-bottom:5px;}}
        table{{width:100%; border-collapse:collapse; margin-bottom:20px;}}
        th{{background:#0a4d3f; color:white; padding:8px; border:1px solid #000; font-size:16px;}}
        td{{padding:7px; border:1px solid #000; text-align:center; font-size:16px; font-weight:bold;}}
        tr:nth-child(even) td{{background:#f2f2f2;}}
        @media print{{ button{{display:none;}} }}
        </style></head><body>
        <h2>تقرير الاحصائيات - عطاء الوارث</h2>
        <div class="summary">{self.summary_lbl.text()}</div>
        <h3>1) سحب العملاء</h3>
        <table><tr><th>العميل</th><th>عدد الفواتير</th><th>عدد الابواب</th><th>المبلغ الكلي $</th><th>المدفوع $</th><th>المتبقي $</th><th>طلبات متبقية</th></tr>{rows2}</table>
        <h3>2) القياسات المطلوبة</h3>
        <table><tr><th>القياس</th><th>عدد الابواب</th><th>قيمة الابواب $</th><th>عدد الفواتير</th></tr>{rows3}</table>
        <h3>3) اللون + الموديل</h3>
        <table><tr><th>الموديل</th><th>اللون</th><th>العدد</th><th>القيمة $</th></tr>{rows4}</table>
        <center><button onclick="window.print()" style="font-size:18px; padding:10px 30px; background:#2196F3; color:white; border:none; cursor:pointer;">طباعة</button></center>
        </body></html>
        """
        ff = tempfile.NamedTemporaryFile(delete=False, suffix=".html", mode="w", encoding="utf-8")
        ff.write(html)
        ff.close()
        webbrowser.open(ff.name)


class AlertsDialog(QDialog):
    def __init__(
        self,
        late: list[str],
        soon: list[str],
        siraj_pending: Optional[list[str]] = None,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("تنبيهات التسليم والسراج")
        self.resize(650, 480)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        txt = QTextEdit()
        txt.setReadOnly(True)
        sections: list[str] = []
        if siraj_pending:
            sections.append(
                "⚠️ طلبات مستلمة بالكامل — يجب بيع الفاتورة في برنامج السراج:\n"
                + "\n".join(siraj_pending)
            )
        if late:
            sections.append("متاخرة عن التسليم:\n" + "\n".join(late))
        if soon:
            sections.append("قريبة من موعد التسليم:\n" + "\n".join(soon))
        content = "\n\n".join(sections) if sections else "لا توجد تنبيهات - كلشي تمام"
        txt.setPlainText(content)
        layout.addWidget(txt)

        btn = QPushButton("تم")
        btn.setObjectName("PrimaryBtn")
        btn.clicked.connect(self.accept)
        layout.addWidget(btn)


class PaymentDialog(QDialog):
    """نافذة تسليم الدفعات المالية وسجل الدفعات المرتبط بالعربون والمتبقي"""

    def __init__(
        self,
        db: LegacyDoorsDB,
        order_no: str,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.db = db
        self.order_no = str(order_no)
        self.db.cur.execute(
            "SELECT customer, price, doors_count, jargouba_price, jargouba_count, kafarat_price, kafarat_count, "
            "maliya, maliya_count, maliya_price, paid, paid_currency, exchange_rate, order_date "
            "FROM orders WHERE order_no=?",
            (self.order_no,),
        )
        row = self.db.cur.fetchone()
        if not row:
            self.customer = ""
            self.tot_usd = 0.0
            self.order_curr = "د.ع"
            self.order_rate = 1500.0
            self.result_paid_in = 0.0
            self.result_rem_usd = 0.0
            return

        (
            cust, price, dc, jp, jc, kp, kc,
            mal, mc, mp, paid, paid_curr, rate, odate,
        ) = row
        self.customer = str(cust or "")
        mal_sub = 0.0 if str(mal or "").strip() == "لا" else _to_float(mp) * _to_float(mc)
        self.tot_usd = (
            _to_float(price) * _to_float(dc)
            + _to_float(jp) * _to_float(jc)
            + _to_float(kp) * _to_float(kc)
            + mal_sub
        )
        self.order_curr = str(paid_curr or "د.ع").strip() or "د.ع"
        self.order_rate = _to_float(rate or 1500) or 1500.0
        paid_in = _to_float(paid)
        self.result_paid_in = paid_in
        paid_usd_legacy = paid_in if self.order_curr == "$" else paid_in / self.order_rate
        self.result_rem_usd = max(0.0, self.tot_usd - paid_usd_legacy)

        # ترحيل العربون المسجل مسبقاً كأول دفعة إذا لم يكن هناك سجل دفعات بعد
        self.db.cur.execute("SELECT COUNT(*) FROM payment_logs WHERE order_no=?", (self.order_no,))
        if (self.db.cur.fetchone() or [0])[0] == 0 and paid_in > 0:
            self.db.cur.execute(
                "INSERT INTO payment_logs (order_no, pay_date, amount, currency, exchange_rate, amount_usd, notes) "
                "VALUES (?,?,?,?,?,?,?)",
                (
                    self.order_no,
                    str(odate or date.today()),
                    paid_in,
                    self.order_curr,
                    self.order_rate,
                    round(paid_usd_legacy, 2),
                    "عربون / دفعة مسجلة مسبقاً",
                ),
            )
            self.db.conn.commit()

        self.setWindowTitle(f"تسليم دفعات مالية - طلب {self.order_no}")
        self.resize(720, 560)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        top = QHBoxLayout()
        lbl_cust = QLabel(f"سجل الدفعات المالية للطلب #{self.order_no} · {self.customer}")
        lbl_cust.setStyleSheet("font-size: 16px; font-weight: 700; color: #0F172A;")
        fill_btn = QPushButton("تسديد المتبقي بالكامل")
        fill_btn.clicked.connect(self._fill_remaining)
        top.addWidget(lbl_cust)
        top.addStretch(1)
        top.addWidget(fill_btn)
        layout.addLayout(top)

        self.summary_box = QFrame()
        self.summary_box.setObjectName("SummaryBox")
        sb = QHBoxLayout(self.summary_box)
        sb.setContentsMargins(12, 8, 12, 8)
        self.lbl_pay_summary = QLabel("")
        self.lbl_pay_summary.setStyleSheet("font-size: 14px; font-weight: 700; color: #047857;")
        sb.addWidget(self.lbl_pay_summary)
        layout.addWidget(self.summary_box)

        form_box = QFrame()
        form_box.setObjectName("PricingGrid")
        fg = QGridLayout(form_box)
        fg.setContentsMargins(12, 10, 12, 10)
        fg.setSpacing(8)

        self.sp_amount = QDoubleSpinBox()
        self.sp_amount.setRange(0, 999999999)
        self.sp_amount.setDecimals(2)
        self.cb_curr = QComboBox()
        self.cb_curr.addItems(["د.ع", "$"])
        self.cb_curr.setCurrentText(self.order_curr if self.order_curr in ("د.ع", "$") else "د.ع")
        self.cb_curr.currentTextChanged.connect(self._on_curr_changed)
        self.sp_rate = QDoubleSpinBox()
        self.sp_rate.setRange(1, 100000)
        self.sp_rate.setDecimals(0)
        self.sp_rate.setValue(self.order_rate)
        self.inp_date = QLineEdit(str(date.today()))
        self.inp_notes = QLineEdit()
        self.inp_notes.setPlaceholderText("ملاحظة الدفعة (مثال: دفعة ثانية، تسديد حساب...)...")

        fg.addWidget(QLabel("المبلغ المدفوع:"), 0, 0)
        fg.addWidget(self.sp_amount, 0, 1)
        fg.addWidget(QLabel("العملة:"), 0, 2)
        fg.addWidget(self.cb_curr, 0, 3)
        fg.addWidget(QLabel("سعر الصرف:"), 1, 0)
        fg.addWidget(self.sp_rate, 1, 1)
        fg.addWidget(QLabel("تاريخ الدفع:"), 1, 2)
        fg.addWidget(self.inp_date, 1, 3)
        fg.addWidget(QLabel("ملاحظات:"), 2, 0)
        fg.addWidget(self.inp_notes, 2, 1, 1, 3)

        add_btn = QPushButton("تسجيل الدفعة")
        add_btn.setObjectName("PrimaryBtn")
        add_btn.clicked.connect(self._add_payment)
        fg.addWidget(add_btn, 3, 0, 1, 4)
        layout.addWidget(form_box)

        self.logs_table = QTableWidget(0, 7)
        self.logs_table.setHorizontalHeaderLabels(
            ["المعرف", "التاريخ", "المبلغ", "العملة", "الصرف", "المعادل ($)", "ملاحظات"]
        )
        self.logs_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.logs_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.logs_table.verticalHeader().setVisible(False)
        self.logs_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.logs_table.setColumnHidden(0, True)
        layout.addWidget(self.logs_table, 1)

        btns = QHBoxLayout()
        del_btn = QPushButton("حذف الدفعة المحددة")
        del_btn.setObjectName("DeleteBtn")
        del_btn.clicked.connect(self._delete_payment)
        close_btn = QPushButton("إغلاق")
        close_btn.clicked.connect(self.accept)
        btns.addWidget(del_btn)
        btns.addStretch(1)
        btns.addWidget(close_btn)
        layout.addLayout(btns)

        self._on_curr_changed()
        self._reload()

    def _on_curr_changed(self) -> None:
        self.sp_rate.setEnabled(self.cb_curr.currentText().strip() != "$")

    def _reload(self) -> None:
        self.db.cur.execute(
            "SELECT id, pay_date, amount, currency, exchange_rate, amount_usd, notes "
            "FROM payment_logs WHERE order_no=? ORDER BY id DESC",
            (self.order_no,),
        )
        rows = self.db.cur.fetchall()
        self.logs_table.setRowCount(len(rows))

        tot_paid_usd = 0.0
        for r_idx, (lid, pdate, amt, curr, rt, amt_usd, notes) in enumerate(rows):
            u_val = _to_float(amt_usd)
            tot_paid_usd += u_val
            amt_txt = f"{_to_float(amt):,.2f}" if str(curr).strip() == "$" else f"{_to_float(amt):,.0f}"
            rt_txt = "-" if str(curr).strip() == "$" else f"{_to_float(rt):,.0f}"
            for c_idx, val in enumerate([lid, pdate or "", amt_txt, curr or "د.ع", rt_txt, f"${u_val:,.2f}", notes or ""]):
                it = QTableWidgetItem(str(val))
                if c_idx in (1, 2, 3, 4, 5):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.logs_table.setItem(r_idx, c_idx, it)

        rem_usd = max(0.0, self.tot_usd - tot_paid_usd)
        rem_iqd = int(round(rem_usd * self.order_rate))
        next_paid_in = round(tot_paid_usd, 2) if self.order_curr == "$" else round(tot_paid_usd * self.order_rate, 0)

        self.db.cur.execute(
            "UPDATE orders SET paid=?, remaining=? WHERE order_no=?",
            (next_paid_in, rem_usd, self.order_no),
        )
        self.db.conn.commit()

        self.result_paid_in = next_paid_in
        self.result_rem_usd = rem_usd
        self.lbl_pay_summary.setText(
            f"المبلغ الكلي: ${self.tot_usd:,.2f}   |   إجمالي المدفوع: ${tot_paid_usd:,.2f}   |   "
            f"المتبقي: ${rem_usd:,.2f} ({rem_iqd:,} د.ع)"
        )

    def _fill_remaining(self) -> None:
        if self.result_rem_usd <= 0:
            QMessageBox.information(self, "مسدد بالكامل", "هذا الطلب مسدد بالكامل ولا يوجد مبلغ متبقي.")
            return
        if self.cb_curr.currentText().strip() == "$":
            self.sp_amount.setValue(round(self.result_rem_usd, 2))
        else:
            rt = self.sp_rate.value() or self.order_rate
            self.sp_amount.setValue(round(self.result_rem_usd * rt, 0))
        if not self.inp_notes.text().strip():
            self.inp_notes.setText("تسديد المبلغ المتبقي")

    def _add_payment(self) -> None:
        amt = self.sp_amount.value()
        if amt <= 0:
            QMessageBox.warning(self, "تنبيه", "يرجى إدخال مبلغ الدفعة أكبر من صفر")
            return
        curr = self.cb_curr.currentText().strip() or "د.ع"
        rt = 1.0 if curr == "$" else (self.sp_rate.value() or self.order_rate)
        amt_usd = amt if curr == "$" else (amt / rt)
        self.db.cur.execute(
            "INSERT INTO payment_logs (order_no, pay_date, amount, currency, exchange_rate, amount_usd, notes) "
            "VALUES (?,?,?,?,?,?,?)",
            (
                self.order_no,
                self.inp_date.text().strip() or str(date.today()),
                amt,
                curr,
                self.order_rate if curr == "$" else rt,
                round(amt_usd, 2),
                self.inp_notes.text().strip(),
            ),
        )
        self.db.conn.commit()
        self.sp_amount.setValue(0)
        self.inp_notes.clear()
        self._reload()

    def _delete_payment(self) -> None:
        row = self.logs_table.currentRow()
        if row < 0:
            return
        lid_item = self.logs_table.item(row, 0)
        if not lid_item:
            return
        self.db.cur.execute("DELETE FROM payment_logs WHERE id=?", (_to_int(lid_item.text()),))
        self.db.conn.commit()
        self._reload()


class SirajSaleDialog(QDialog):
    """نافذة تأكيد ومتابعة البيع في برنامج السراج بعد تسليم الطلب"""

    def __init__(
        self,
        db: LegacyDoorsDB,
        order_no: str,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.db = db
        self.order_no = str(order_no)
        self.db.cur.execute(
            "SELECT customer, doors_count, jargouba_count, kafarat_count, "
            "doors_received, jargouba_received, kafarat_received, "
            "price, jargouba_price, kafarat_price, maliya, maliya_count, maliya_price, "
            "paid, paid_currency, exchange_rate, siraj_sold, siraj_invoice_no, siraj_sold_date "
            "FROM orders WHERE order_no=?",
            (self.order_no,),
        )
        row = self.db.cur.fetchone()
        if not row:
            return

        (
            cust, dc, jc, kc, dg, jg, kg,
            pr, jp, kp, mal, mc, mp,
            paid, curr, rate, sold_raw, inv_no, sdate,
        ) = row
        dn, jn, kn = _to_int(dc), _to_int(jc), _to_int(kc)
        dgot, jgot, kgot = _to_int(dg), _to_int(jg), _to_int(kg)
        fully_rec = is_fully_received(dn, jn, kn, dgot, jgot, kgot)
        is_sold = _to_int(sold_raw) == 1
        rt = _to_float(rate or 1500) or 1500.0
        mal_sub = 0.0 if str(mal or "").strip() == "لا" else _to_float(mp) * _to_float(mc)
        tot_usd = _to_float(pr) * dn + _to_float(jp) * jn + _to_float(kp) * kn + mal_sub
        paid_usd = _to_float(paid) if str(curr or "").strip() == "$" else _to_float(paid) / rt
        rem_usd = max(0.0, tot_usd - paid_usd)

        self.setWindowTitle(f"حالة البيع في برنامج السراج - طلب {self.order_no}")
        self.resize(520, 340)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        info = QFrame()
        info.setObjectName("SummaryBox")
        ig = QGridLayout(info)
        ig.setContentsMargins(12, 10, 12, 10)
        ig.setSpacing(6)
        ig.addWidget(QLabel("رقم الطلب / العميل:"), 0, 0)
        ig.addWidget(QLabel(f"#{self.order_no} — {cust}"), 0, 1)
        ig.addWidget(QLabel("حالة الاستلام:"), 1, 0)
        st_lbl = QLabel("تم الاستلام بالكامل ✅" if fully_rec else "لم يكتمل الاستلام بعد")
        st_lbl.setStyleSheet(f"font-weight:700; color:{'#047857' if fully_rec else '#B45309'};")
        ig.addWidget(st_lbl, 1, 1)
        ig.addWidget(QLabel("المبلغ / المدفوع / المتبقي:"), 2, 0)
        ig.addWidget(QLabel(f"${tot_usd:,.2f}  /  ${paid_usd:,.2f}  /  ${rem_usd:,.2f}"), 2, 1)
        layout.addWidget(info)

        banner = QLabel()
        banner.setWordWrap(True)
        if is_sold:
            banner.setText("✅ هذا الطلب مسجل كمباع في برنامج السراج حالياً.")
            banner.setStyleSheet("background:#ECFDF5; border:1px solid #A7F3D0; border-radius:6px; padding:8px; color:#065F46; font-weight:700;")
        elif fully_rec:
            banner.setText("⚠️ تم استلام هذا الطلب بالكامل — يجب بيع الفاتورة في برنامج السراج.")
            banner.setStyleSheet("background:#FFF1F2; border:1px solid #FECDD3; border-radius:6px; padding:8px; color:#9F1239; font-weight:700;")
        else:
            banner.setText("ملاحظة: التنبيه التلقائي للبيع في السراج يظهر عند اكتمال استلام الطلب بالكامل.")
            banner.setStyleSheet("background:#FFFBEB; border:1px solid #FDE68A; border-radius:6px; padding:8px; color:#92400E;")
        layout.addWidget(banner)

        fg = QGridLayout()
        fg.setSpacing(8)
        self.inp_inv = QLineEdit(str(inv_no or ""))
        self.inp_inv.setPlaceholderText("مثال: S-2045 (اختياري)")
        self.inp_sdate = QLineEdit(str(sdate or date.today()))
        fg.addWidget(QLabel("رقم فاتورة السراج:"), 0, 0)
        fg.addWidget(self.inp_inv, 0, 1)
        fg.addWidget(QLabel("تاريخ البيع في السراج:"), 1, 0)
        fg.addWidget(self.inp_sdate, 1, 1)
        layout.addLayout(fg)

        btns = QHBoxLayout()
        if is_sold:
            undo_btn = QPushButton("إلغاء حالة البيع")
            undo_btn.setObjectName("DeleteBtn")
            undo_btn.clicked.connect(self._undo_sale)
            btns.addWidget(undo_btn)
        btns.addStretch(1)
        cancel_btn = QPushButton("إلغاء")
        cancel_btn.clicked.connect(self.reject)
        confirm_btn = QPushButton("حفظ تعديل السراج ✅" if is_sold else "تأكيد: تم البيع في السراج ✅")
        confirm_btn.setObjectName("PrimaryBtn")
        confirm_btn.clicked.connect(self._confirm_sale)
        btns.addWidget(cancel_btn)
        btns.addWidget(confirm_btn)
        layout.addLayout(btns)

    def _confirm_sale(self) -> None:
        self.db.set_siraj_status(
            self.order_no,
            True,
            self.inp_inv.text().strip(),
            self.inp_sdate.text().strip() or str(date.today()),
        )
        self.accept()

    def _undo_sale(self) -> None:
        self.db.set_siraj_status(self.order_no, False)
        self.accept()


class DeliveryDialog(QDialog):
    """نافذة تسجيل وعرض وجبات الاستلام (التاريخ، اسم المستلم، الكميات) عند اختيار قائمة الاستلام"""

    def __init__(
        self,
        db: LegacyDoorsDB,
        order_no: str,
        customer: str,
        dn: int,
        jn: int,
        kn: int,
        dg: int,
        jg: int,
        kg: int,
        receiver: str,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.db = db
        self.order_no = str(order_no)
        self.dn, self.jn, self.kn = dn, jn, kn
        self.rem_d = max(0, dn - dg)
        self.rem_j = max(0, jn - jg)
        self.rem_k = max(0, kn - kg)
        self.result_dg = dg
        self.result_jg = jg
        self.result_kg = kg
        self.result_receiver = str(receiver or "").strip()

        # ترحيل الكمية المستلمة مسبقاً كأول وجبة إذا لم يكن هناك سجل وجبات بعد
        self.db.cur.execute("SELECT COUNT(*) FROM delivery_logs WHERE order_no=?", (self.order_no,))
        if (self.db.cur.fetchone() or [0])[0] == 0 and (dg > 0 or jg > 0 or kg > 0):
            self.db.cur.execute(
                "INSERT INTO delivery_logs (order_no, delivery_date, doors_qty, jargouba_qty, kafarat_qty, receiver_name, notes) "
                "VALUES (?,?,?,?,?,?,?)",
                (
                    self.order_no,
                    str(date.today()),
                    dg,
                    jg,
                    kg,
                    self.result_receiver or "مستلم سابق",
                    "استلام مسجل مسبقاً",
                ),
            )
            self.db.conn.commit()

        self.setWindowTitle(f"سجل وجبات الاستلام - طلب {self.order_no}")
        self.resize(720, 560)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        top = QHBoxLayout()
        lbl_cust = QLabel(f"وجبات الاستلام للطلب #{self.order_no} · {customer}")
        lbl_cust.setStyleSheet("font-size: 16px; font-weight: 700; color: #0F172A;")
        fill_btn = QPushButton("استلام المتاح للتسليم")
        fill_btn.clicked.connect(self._fill_remaining)
        top.addWidget(lbl_cust)
        top.addStretch(1)
        top.addWidget(fill_btn)
        layout.addLayout(top)

        self.summary_box = QFrame()
        self.summary_box.setObjectName("SummaryBox")
        sb = QHBoxLayout(self.summary_box)
        sb.setContentsMargins(12, 8, 12, 8)
        self.lbl_status = QLabel("")
        self.lbl_deliv_summary = QLabel("")
        self.lbl_deliv_summary.setStyleSheet("font-size: 14px; font-weight: 700; color: #0F766E;")
        sb.addWidget(self.lbl_status)
        sb.addStretch(1)
        sb.addWidget(self.lbl_deliv_summary)
        layout.addWidget(self.summary_box)

        form_box = QFrame()
        form_box.setObjectName("PricingGrid")
        fg = QGridLayout(form_box)
        fg.setContentsMargins(12, 10, 12, 10)
        fg.setSpacing(8)

        self.sp_d = QSpinBox()
        self.sp_d.setRange(0, 999999)
        self.sp_j = QSpinBox()
        self.sp_j.setRange(0, 999999)
        self.sp_k = QSpinBox()
        self.sp_k.setRange(0, 999999)
        self.inp_date = QLineEdit(str(date.today()))
        self.inp_rec = QLineEdit(self.result_receiver)
        self.inp_rec.setPlaceholderText("اسم الشخص المستلم لهذه الوجبة...")
        self.inp_notes = QLineEdit()
        self.inp_notes.setPlaceholderText("ملاحظات الاستلام (اختياري)...")

        fg.addWidget(QLabel("أبواب مستلمة الآن:"), 0, 0)
        fg.addWidget(self.sp_d, 0, 1)
        fg.addWidget(QLabel("جراجيب مستلمة الآن:"), 0, 2)
        fg.addWidget(self.sp_j, 0, 3)
        fg.addWidget(QLabel("كفرات مستلمة الآن:"), 1, 0)
        fg.addWidget(self.sp_k, 1, 1)
        fg.addWidget(QLabel("تاريخ الاستلام:"), 1, 2)
        fg.addWidget(self.inp_date, 1, 3)
        fg.addWidget(QLabel("اسم المستلم:"), 2, 0)
        fg.addWidget(self.inp_rec, 2, 1)
        fg.addWidget(QLabel("ملاحظات:"), 2, 2)
        fg.addWidget(self.inp_notes, 2, 3)

        add_btn = QPushButton("تسجيل وجبة استلام")
        add_btn.setObjectName("PrimaryBtn")
        add_btn.clicked.connect(self._add_batch)
        fg.addWidget(add_btn, 3, 0, 1, 4)
        layout.addWidget(form_box)

        self.lbl_receivers_list = QLabel("المستلم (آخر مستلم): -")
        self.lbl_receivers_list.setStyleSheet("font-size: 14px; font-weight: 700; color: #334155;")
        self.lbl_receivers_list.setWordWrap(True)
        layout.addWidget(self.lbl_receivers_list)

        self.logs_table = QTableWidget(0, 7)
        self.logs_table.setHorizontalHeaderLabels(
            ["المعرف", "التاريخ", "اسم المستلم", "أبواب", "جرجوبة", "كفرات", "ملاحظات"]
        )
        self.logs_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.logs_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.logs_table.verticalHeader().setVisible(False)
        self.logs_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.logs_table.setColumnHidden(0, True)
        layout.addWidget(self.logs_table, 1)

        btns = QHBoxLayout()
        del_btn = QPushButton("حذف الدفعة المحددة")
        del_btn.setObjectName("DeleteBtn")
        del_btn.clicked.connect(self._delete_batch)
        close_btn = QPushButton("إغلاق")
        close_btn.clicked.connect(self.accept)
        btns.addWidget(del_btn)
        btns.addStretch(1)
        btns.addWidget(close_btn)
        layout.addLayout(btns)

        self._reload()

    def _reload(self) -> None:
        self.db.cur.execute(
            "SELECT id, delivery_date, receiver_name, doors_qty, jargouba_qty, kafarat_qty, notes "
            "FROM delivery_logs WHERE order_no=? ORDER BY id DESC",
            (self.order_no,),
        )
        rows = self.db.cur.fetchall()
        self.logs_table.setRowCount(len(rows))

        tot_d = tot_j = tot_k = 0
        for r_idx, (lid, ddate, rname, dq, jq, kq, notes) in enumerate(rows):
            di, ji, ki = _to_int(dq), _to_int(jq), _to_int(kq)
            tot_d += di
            tot_j += ji
            tot_k += ki
            for c_idx, val in enumerate([lid, ddate or "", rname or "", di, ji, ki, notes or ""]):
                it = QTableWidgetItem(str(val))
                if c_idx in (1, 3, 4, 5):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.logs_table.setItem(r_idx, c_idx, it)

        # تسجيل آخر شخص استلم في الطلب (rows مرتبة من الأحدث للأقدم)
        last_receiver = ""
        for _, _, rname, _, _, _, _ in rows:
            nm = str(rname or "").strip()
            if nm:
                last_receiver = nm
                break

        self.db.cur.execute(
            "UPDATE orders SET doors_received=?, jargouba_received=?, kafarat_received=?, receiver=? WHERE order_no=?",
            (str(tot_d), str(tot_j), str(tot_k), last_receiver, self.order_no),
        )
        self.db.conn.commit()
        try:
            self.db.transfer_surplus_to_stock(self.order_no)
        except Exception:
            pass

        self.result_dg = tot_d
        self.result_jg = tot_j
        self.result_kg = tot_k
        self.result_receiver = last_receiver

        self.prod_d, self.prod_j, self.prod_k = self.db.get_produced_totals(self.order_no)
        self.tot_d, self.tot_j, self.tot_k = tot_d, tot_j, tot_k
        self.rem_d = max(0, self.dn - tot_d)
        self.rem_j = max(0, self.jn - tot_j)
        self.rem_k = max(0, self.kn - tot_k)
        self.avail_d = max(0, min(self.dn, self.prod_d) - tot_d) if self.dn > 0 else max(0, self.prod_d - tot_d)
        self.avail_j = max(0, min(self.jn, self.prod_j) - tot_j) if self.jn > 0 else max(0, self.prod_j - tot_j)
        self.avail_k = max(0, min(self.kn, self.prod_k) - tot_k) if self.kn > 0 else max(0, self.prod_k - tot_k)

        if is_fully_received(self.dn, self.jn, self.kn, tot_d, tot_j, tot_k):
            st = "تم الاستلام - كلي ✅"
            col = "#047857"
        elif tot_d > 0 or tot_j > 0 or tot_k > 0:
            st = "تم الاستلام - جزئي"
            col = "#B45309"
        else:
            st = "قيد التصنيع"
            col = "#0F172A"

        self.lbl_status.setText(f"الحالة: {st}")
        self.lbl_status.setStyleSheet(f"font-size: 15px; font-weight: 700; color: {col};")
        self.lbl_deliv_summary.setText(
            f"الأبواب: مستلم {tot_d} / مصنّع {self.prod_d} / مطلوب {self.dn} (متاح {self.avail_d})  |  "
            f"الجراجيب: {tot_j}/{self.prod_j}/{self.jn} (متاح {self.avail_j})  |  "
            f"الكفرات: {tot_k}/{self.prod_k}/{self.kn} (متاح {self.avail_k})"
        )
        self.lbl_receivers_list.setText(f"المستلم (آخر مستلم): {last_receiver or 'لا يوجد مستلم مسجل بعد'}")

    def _fill_remaining(self) -> None:
        if self.avail_d == 0 and self.avail_j == 0 and self.avail_k == 0 and (self.rem_d > 0 or self.rem_j > 0 or self.rem_k > 0):
            QMessageBox.information(
                self,
                "تنبيه التصنيع",
                "لا توجد كمية مصنّعة متاحة للتسليم حالياً.\nيرجى تسجيل كمية الإنتاج أولاً من قائمة الإنتاج.",
            )
            return
        self.sp_d.setValue(self.avail_d)
        self.sp_j.setValue(self.avail_j)
        self.sp_k.setValue(self.avail_k)

    def _add_batch(self) -> None:
        dq, jq, kq = self.sp_d.value(), self.sp_j.value(), self.sp_k.value()
        rec_name = self.inp_rec.text().strip()
        if dq == 0 and jq == 0 and kq == 0:
            QMessageBox.warning(self, "تنبيه", "أدخل كمية واحدة على الأقل للاستلام")
            return
        if not rec_name:
            QMessageBox.warning(self, "تنبيه", "يرجى إدخال اسم المستلم لهذه الوجبة")
            self.inp_rec.setFocus()
            return

        # الربط مع كمية التصنيع: لا يمكن تسليم كمية أكبر من الكمية المصنعة
        self.prod_d, self.prod_j, self.prod_k = self.db.get_produced_totals(self.order_no)
        errs = []
        if self.tot_d + dq > self.dn:
            errs.append(f"الأبواب: المطلوب بالفاتورة ({self.dn})، المستلم سابقاً ({self.tot_d})، المتاح للفاتورة ({max(0, self.dn - self.tot_d)}).")
        if self.tot_d + dq > self.prod_d:
            errs.append(
                f"الأبواب: المصنّع ({self.prod_d})، المستلم سابقاً ({self.tot_d})، المتاح للتسليم ({max(0, self.prod_d - self.tot_d)})."
            )
        if self.tot_j + jq > self.jn:
            errs.append(f"الجراجيب: المطلوب بالفاتورة ({self.jn})، المستلم سابقاً ({self.tot_j})، المتاح للفاتورة ({max(0, self.jn - self.tot_j)}).")
        if self.tot_j + jq > self.prod_j:
            errs.append(
                f"الجراجيب: المصنّع ({self.prod_j})، المستلم سابقاً ({self.tot_j})، المتاح للتسليم ({max(0, self.prod_j - self.tot_j)})."
            )
        if self.tot_k + kq > self.kn:
            errs.append(f"الكفرات: المطلوب بالفاتورة ({self.kn})، المستلم سابقاً ({self.tot_k})، المتاح للفاتورة ({max(0, self.kn - self.tot_k)}).")
        if self.tot_k + kq > self.prod_k:
            errs.append(
                f"الكفرات: المصنّع ({self.prod_k})، المستلم سابقاً ({self.tot_k})، المتاح للتسليم ({max(0, self.prod_k - self.tot_k)})."
            )
        if errs:
            QMessageBox.warning(
                self,
                "تجاوز كمية التصنيع",
                "لا يمكن تسليم كمية أكبر من الكمية المصنّعة في قسم الإنتاج:\n\n" + "\n".join(errs),
            )
            return

        self.db.cur.execute(
            "INSERT INTO delivery_logs (order_no, delivery_date, doors_qty, jargouba_qty, kafarat_qty, receiver_name, notes) "
            "VALUES (?,?,?,?,?,?,?)",
            (
                self.order_no,
                self.inp_date.text().strip() or str(date.today()),
                dq,
                jq,
                kq,
                rec_name,
                self.inp_notes.text().strip(),
            ),
        )
        self.db.conn.commit()
        self.sp_d.setValue(0)
        self.sp_j.setValue(0)
        self.sp_k.setValue(0)
        self.inp_notes.clear()
        self._reload()

    def _delete_batch(self) -> None:
        row = self.logs_table.currentRow()
        if row < 0:
            return
        lid_item = self.logs_table.item(row, 0)
        if not lid_item:
            return
        self.db.cur.execute("DELETE FROM delivery_logs WHERE id=?", (_to_int(lid_item.text()),))
        self.db.conn.commit()
        self._reload()



class ProductionDialog(QDialog):
    """نافذة تسجيل وعرض كمية الإنتاج من هذا الطلب"""

    def __init__(
        self,
        db: LegacyDoorsDB,
        order_no: str,
        customer: str,
        dn: int,
        jn: int,
        kn: int,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.db = db
        self.order_no = order_no
        self.dn, self.jn, self.kn = dn, jn, kn

        self.setWindowTitle(f"كمية الإنتاج - طلب {order_no}")
        self.resize(620, 520)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        top = QHBoxLayout()
        lbl = QLabel(f"كمية الإنتاج للطلب #{order_no} · {customer}")
        lbl.setStyleSheet("font-size: 13px; font-weight: 700; color: #0F172A;")
        fill_btn = QPushButton("إنتاج المتبقي بالكامل")
        fill_btn.clicked.connect(self._fill_remaining)
        top.addWidget(lbl)
        top.addStretch(1)
        top.addWidget(fill_btn)
        layout.addLayout(top)

        self.summary_box = QFrame()
        self.summary_box.setObjectName("SummaryBox")
        sl = QHBoxLayout(self.summary_box)
        sl.setContentsMargins(12, 8, 12, 8)
        self.lbl_prod_summary = QLabel("")
        self.lbl_prod_summary.setStyleSheet("font-weight: 700; color: #0F766E;")
        sl.addWidget(self.lbl_prod_summary)
        layout.addWidget(self.summary_box)

        form_box = QFrame()
        form_box.setObjectName("PricingGrid")
        fg = QGridLayout(form_box)
        fg.setContentsMargins(12, 10, 12, 10)
        fg.setSpacing(8)

        self.sp_d = QSpinBox()
        self.sp_d.setRange(0, 999999)
        self.sp_j = QSpinBox()
        self.sp_j.setRange(0, 999999)
        self.sp_k = QSpinBox()
        self.sp_k.setRange(0, 999999)
        self.inp_date = QLineEdit(str(date.today()))
        self.inp_notes = QLineEdit()
        self.inp_notes.setPlaceholderText("ملاحظة وجبة الإنتاج (اختياري)...")

        fg.addWidget(QLabel("أبواب منتجة الآن:"), 0, 0)
        fg.addWidget(self.sp_d, 0, 1)
        fg.addWidget(QLabel("جراجيب منتجة الآن:"), 0, 2)
        fg.addWidget(self.sp_j, 0, 3)
        fg.addWidget(QLabel("كفرات منتجة الآن:"), 1, 0)
        fg.addWidget(self.sp_k, 1, 1)
        fg.addWidget(QLabel("تاريخ الإنتاج:"), 1, 2)
        fg.addWidget(self.inp_date, 1, 3)
        fg.addWidget(QLabel("ملاحظات:"), 2, 0)
        fg.addWidget(self.inp_notes, 2, 1, 1, 3)

        add_btn = QPushButton("تسجيل وجبة إنتاج")
        add_btn.setObjectName("PrimaryBtn")
        add_btn.clicked.connect(self._add_batch)
        fg.addWidget(add_btn, 3, 0, 1, 4)
        layout.addWidget(form_box)

        self.logs_table = QTableWidget(0, 6)
        self.logs_table.setHorizontalHeaderLabels(["المعرف", "التاريخ", "أبواب", "جرجوبة", "كفرات", "ملاحظات"])
        self.logs_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.logs_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.logs_table.verticalHeader().setVisible(False)
        self.logs_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.logs_table.setColumnHidden(0, True)
        layout.addWidget(self.logs_table, 1)

        btns = QHBoxLayout()
        del_btn = QPushButton("حذف الدفعة المحددة")
        del_btn.setObjectName("DeleteBtn")
        del_btn.clicked.connect(self._delete_batch)
        close_btn = QPushButton("إغلاق")
        close_btn.clicked.connect(self.accept)
        btns.addWidget(del_btn)
        btns.addStretch(1)
        btns.addWidget(close_btn)
        layout.addLayout(btns)

        self._reload()

    def _reload(self) -> None:
        self.db.cur.execute(
            "SELECT id, prod_date, doors_qty, jargouba_qty, kafarat_qty, notes "
            "FROM production_logs WHERE order_no=? ORDER BY id DESC",
            (self.order_no,),
        )
        rows = self.db.cur.fetchall()
        self.logs_table.setRowCount(len(rows))
        tot_d = tot_j = tot_k = 0
        for r_idx, (lid, pdate, dq, jq, kq, notes) in enumerate(rows):
            di, ji, ki = _to_int(dq), _to_int(jq), _to_int(kq)
            tot_d += di
            tot_j += ji
            tot_k += ki
            for c_idx, val in enumerate([lid, pdate or "", di, ji, ki, notes or ""]):
                it = QTableWidgetItem(str(val))
                if c_idx in (2, 3, 4):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.logs_table.setItem(r_idx, c_idx, it)

        # FIX3: ما اكو سجلات = 0
        if not rows:
            tot_d, tot_j, tot_k = 0, 0, 0
        else:
            self.db.cur.execute(
                "UPDATE orders SET doors_produced=?, jargouba_produced=?, kafarat_produced=? WHERE order_no=?",
                (str(tot_d), str(tot_j), str(tot_k), self.order_no),
            )
            self.db.conn.commit()

        rem_d = max(0, self.dn - tot_d)
        rem_j = max(0, self.jn - tot_j)
        rem_k = max(0, self.kn - tot_k)
        self.rem_d, self.rem_j, self.rem_k = rem_d, rem_j, rem_k
        self.lbl_prod_summary.setText(
            f"الأبواب: {tot_d} / {self.dn} (متبقي {rem_d})  |  "
            f"الجراجيب: {tot_j} / {self.jn} (متبقي {rem_j})  |  "
            f"الكفرات: {tot_k} / {self.kn} (متبقي {rem_k})"
        )

    def _fill_remaining(self) -> None:
        self.sp_d.setValue(self.rem_d)
        self.sp_j.setValue(self.rem_j)
        self.sp_k.setValue(self.rem_k)

    def _add_batch(self) -> None:
        dq, jq, kq = self.sp_d.value(), self.sp_j.value(), self.sp_k.value()
        if dq == 0 and jq == 0 and kq == 0:
            QMessageBox.warning(self, "تنبيه", "أدخل كمية واحدة على الأقل للإنتاج")
            return
        self.db.cur.execute(
            "INSERT INTO production_logs (order_no, prod_date, doors_qty, jargouba_qty, kafarat_qty, notes) "
            "VALUES (?,?,?,?,?,?)",
            (self.order_no, self.inp_date.text().strip() or str(date.today()), dq, jq, kq, self.inp_notes.text().strip()),
        )
        self.db.conn.commit()
        self.sp_d.setValue(0)
        self.sp_j.setValue(0)
        self.sp_k.setValue(0)
        self.inp_notes.clear()
        self._reload()

    def _delete_batch(self) -> None:
        row = self.logs_table.currentRow()
        if row < 0:
            return
        lid_item = self.logs_table.item(row, 0)
        if not lid_item:
            return
        lid = _to_int(lid_item.text())
        self.db.cur.execute(
            "SELECT COALESCE(SUM(doors_qty),0), COALESCE(SUM(jargouba_qty),0), COALESCE(SUM(kafarat_qty),0) "
            "FROM production_logs WHERE order_no=? AND id!=?",
            (self.order_no, lid),
        )
        new_pd, new_pj, new_pk = [ _to_int(x) for x in (self.db.cur.fetchone() or (0, 0, 0)) ]
        self.db.cur.execute(
            "SELECT doors_received, jargouba_received, kafarat_received FROM orders WHERE order_no=?",
            (self.order_no,),
        )
        drow = self.db.cur.fetchone() or (0, 0, 0)
        del_d, del_j, del_k = _to_int(drow[0]), _to_int(drow[1]), _to_int(drow[2])
        if new_pd < del_d or new_pj < del_j or new_pk < del_k:
            QMessageBox.warning(
                self,
                "مرتبط بالاستلام",
                "لا يمكن حذف وجبة الإنتاج هذه لأن جزءاً من هذه الكمية تم تسليمه للعميل بالفعل.\n"
                "احذف أو عدّل وجبات الاستلام أولاً.",
            )
            return
        self.db.cur.execute("DELETE FROM production_logs WHERE id=?", (lid,))
        self.db.conn.commit()
        self._reload()


class OrderDetailsDialog(QDialog):
    """نافذة عرض تفاصيل الطلب الكاملة عند الضغط مرتين على الطلب في الجدول"""

    def __init__(self, db: LegacyDoorsDB, db_row: tuple, main_win: "MainWindow") -> None:
        super().__init__(main_win)
        self.db = db
        self.main_win = main_win
        row_list = list(db_row) + [""] * (len(DB_KEYS) - len(db_row))
        self.d = dict(zip(DB_KEYS, row_list))
        self.order_no = str(self.d["order_no"] or "")

        self.setWindowTitle(f"تفاصيل الطلب #{self.order_no} · {self.d['customer']}")
        self.resize(760, 650)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        dp, jp_cnt, kp_cnt = self.db.get_produced_totals(self.order_no)

        dn, jn, kn = _to_int(self.d["doors_count"]), _to_int(self.d["jargouba_count"]), _to_int(self.d["kafarat_count"])
        dg, jg, kg = _to_int(self.d["doors_received"]), _to_int(self.d["jargouba_received"]), _to_int(self.d["kafarat_received"])
        fully_rec = is_fully_received(dn, jn, kn, dg, jg, kg)
        siraj_sold = _to_int(self.d.get("siraj_sold")) == 1
        siraj_inv = str(self.d.get("siraj_invoice_no") or "").strip()
        siraj_date = str(self.d.get("siraj_sold_date") or "").strip()

        if fully_rec:
            st_txt, st_css = "تم الاستلام - كلي ✅", "background:#DCFCE7; color:#166534; border:1px solid #86EFAC;"
        elif dg > 0 or jg > 0 or kg > 0:
            st_txt, st_css = "تم الاستلام - جزئي", "background:#FEF9C3; color:#854D0E; border:1px solid #FDE047;"
        else:
            st_txt, st_css = "قيد التصنيع", "background:#FEF3C7; color:#92400E; border:1px solid #FDE68A;"

        hdr = QHBoxLayout()
        title = QLabel(f"طلب رقم #{self.order_no} — {self.d['customer']}")
        title.setStyleSheet("font-size: 15px; font-weight: 700; color: #0F172A;")
        badge = QLabel(st_txt)
        badge.setStyleSheet(f"{st_css} border-radius: 6px; padding: 4px 12px; font-weight: 700;")
        hdr.addWidget(title)
        hdr.addStretch(1)
        if siraj_sold:
            sb_lbl = QLabel(f"✅ مباع بالسراج{f' #{siraj_inv}' if siraj_inv else ''}")
            sb_lbl.setStyleSheet("background:#ECFDF5; color:#047857; border:1px solid #A7F3D0; border-radius:6px; padding:4px 10px; font-weight:700;")
            hdr.addWidget(sb_lbl)
        elif fully_rec:
            sb_lbl = QLabel("⚠️ يجب البيع بالسراج")
            sb_lbl.setStyleSheet("background:#FFF1F2; color:#9F1239; border:1px solid #FECDD3; border-radius:6px; padding:4px 10px; font-weight:700;")
            hdr.addWidget(sb_lbl)
        hdr.addWidget(badge)
        layout.addLayout(hdr)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        body = QWidget()
        bl = QVBoxLayout(body)
        bl.setSpacing(10)

        if fully_rec and not siraj_sold:
            siraj_box = QFrame()
            siraj_box.setStyleSheet("background:#FFF1F2; border:1px solid #FECDD3; border-radius:8px;")
            sbl = QHBoxLayout(siraj_box)
            sbl.setContentsMargins(12, 8, 12, 8)
            sl = QLabel("⚠️ تم تسليم الطلب بالكامل — يجب بيع الفاتورة في برنامج السراج")
            sl.setStyleSheet("color:#9F1239; font-weight:700;")
            sb_btn = QPushButton("تأكيد البيع في السراج")
            sb_btn.setObjectName("PrimaryBtn")
            sb_btn.clicked.connect(lambda: (self.accept(), self.main_win.open_siraj_for_order(self.order_no)))
            sbl.addWidget(sl)
            sbl.addStretch(1)
            sbl.addWidget(sb_btn)
            bl.addWidget(siraj_box)
        elif siraj_sold:
            siraj_box = QFrame()
            siraj_box.setStyleSheet("background:#ECFDF5; border:1px solid #A7F3D0; border-radius:8px;")
            sbl = QHBoxLayout(siraj_box)
            sbl.setContentsMargins(12, 8, 12, 8)
            details_txt = f" · فاتورة #{siraj_inv}" if siraj_inv else ""
            date_txt = f" · بتاريخ {siraj_date}" if siraj_date else ""
            sl = QLabel(f"✅ تم البيع في برنامج السراج{details_txt}{date_txt}")
            sl.setStyleSheet("color:#065F46; font-weight:700;")
            sbl.addWidget(sl)
            bl.addWidget(siraj_box)

        # Card 1: Customer & Dates
        c1 = QFrame()
        c1.setObjectName("SummaryBox")
        g1 = QGridLayout(c1)
        g1.setContentsMargins(12, 10, 12, 10)
        g1.setSpacing(8)
        info_pairs = [
            ("اسم العميل:", str(self.d["customer"] or "-")),
            ("رقم الهاتف:", str(self.d["phone"] or "-")),
            ("المحافظة:", str(self.d["governorate"] or "-")),
            ("تاريخ الطلب:", str(self.d["order_date"] or "-")),
            ("تاريخ التصنيع:", str(self.d["mfg_date"] or "-")),
            ("تاريخ التسليم:", str(self.d["delivery_date"] or "-")),
            ("المستلم:", str(self.d["receiver"] or "-")),
            ("القياس:", str(self.d["measure"] or "-")),
            ("الموديل:", str(self.d["model"] or "-")),
            ("اللون:", str(self.d["color"] or "-")),
            ("نوع الكيلون:", str(self.d["lock_type"] or "-")),
            ("طول / عرض الجرجوبة:", f"{self.d['jargouba_length'] or '-'} / {self.d['jargouba_width'] or '-'}"),
            ("طول الكفرات:", str(self.d["kafarat_length"] or "-")),
            ("المالية:", f"{self.d['maliya'] or 'لا'} ({self.d['maliya_count'] or 0} × {self.d['maliya_price'] or 0}$)"),
        ]
        for idx, (k_lbl, v_txt) in enumerate(info_pairs):
            r_i, c_i = divmod(idx, 2)
            kl = QLabel(k_lbl)
            kl.setObjectName("FieldLabel")
            vl = QLabel(v_txt)
            vl.setStyleSheet("font-weight: 700; color: #0F172A;")
            g1.addWidget(kl, r_i, c_i * 2)
            g1.addWidget(vl, r_i, c_i * 2 + 1)
        bl.addWidget(c1)

        # Card 2: Quantities Matrix (Required / Produced / Received / Remaining)
        qt = QTableWidget(3, 5)
        qt.setHorizontalHeaderLabels(["الصنف", "المطلوب", "المنتج", "المستلم", "المتبقي للاستلام"])
        qt.verticalHeader().setVisible(False)
        qt.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        qt.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        qt.setFixedHeight(140)
        for r_i, (nm, req, prd, rec) in enumerate([
            ("الأبواب", dn, dp, dg),
            ("الجراجيب", jn, jp_cnt, jg),
            ("الكفرات", kn, kp_cnt, kg),
        ]):
            for c_i, val in enumerate([nm, req, prd, rec, max(0, req - rec)]):
                it = QTableWidgetItem(str(val))
                if c_i > 0:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                qt.setItem(r_i, c_i, it)
        bl.addWidget(qt)

        # Card 3: Financials & Image
        fin_row = QHBoxLayout()
        c3 = QFrame()
        c3.setObjectName("PricingGrid")
        g3 = QGridLayout(c3)
        g3.setContentsMargins(12, 10, 12, 10)
        rate = _to_float(self.d["exchange_rate"] or 1500) or 1500.0
        mal_sub = 0.0 if str(self.d["maliya"]).strip() == "لا" else _to_float(self.d["maliya_price"]) * _to_float(self.d["maliya_count"])
        tot_usd = (
            _to_float(self.d["price"]) * dn
            + _to_float(self.d["jargouba_price"]) * jn
            + _to_float(self.d["kafarat_price"]) * kn
            + mal_sub
        )
        paid_in = _to_float(self.d["paid"])
        curr = str(self.d["paid_currency"] or "د.ع").strip()
        paid_usd = paid_in if curr == "$" else paid_in / rate
        rem_usd = tot_usd - paid_usd
        rem_iqd = rem_usd * rate
        pay_logs = self.db.get_payment_logs(self.order_no)

        fin_pairs = [
            ("سعر الباب / الجرجوبة / الكفرات:", f"{_to_float(self.d['price']):.2f}$ / {_to_float(self.d['jargouba_price']):.2f}$ / {_to_float(self.d['kafarat_price']):.2f}$"),
            ("المبلغ الكلي ($):", f"${tot_usd:,.2f}"),
            ("العربون / إجمالي المدفوع:", f"{paid_in:,.0f} {curr} (${paid_usd:,.2f}) · صرف {rate:,.0f}"),
            ("المتبقي ($):", f"${rem_usd:,.2f}"),
            ("المتبقي (د.ع):", f"{int(rem_iqd):,} د.ع"),
            ("سجل الدفعات:", f"{len(pay_logs)} دفعة مسجلة" if pay_logs else "دفعة واحدة / غير مجزأة"),
            ("تفاصيل أخرى:", str(self.d["other_details"] or "لا توجد")),
        ]
        for idx, (kl_t, vl_t) in enumerate(fin_pairs):
            kl = QLabel(kl_t)
            kl.setObjectName("FieldLabel")
            vl = QLabel(vl_t)
            vl.setStyleSheet("font-weight: 700; color: #0F172A;")
            vl.setWordWrap(True)
            g3.addWidget(kl, idx, 0)
            g3.addWidget(vl, idx, 1)
        fin_row.addWidget(c3, 1)

        img_path = str(self.d["image_path"] or "")
        img_lbl = QLabel("لا توجد صورة")
        img_lbl.setFixedSize(170, 170)
        img_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        img_lbl.setStyleSheet("border: 1px solid #CBD5E1; border-radius: 8px; background: #FFFFFF; color: #94A3B8;")
        if img_path and os.path.exists(img_path):
            img_lbl.setPixmap(
                QPixmap(img_path).scaled(164, 164, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            )
        fin_row.addWidget(img_lbl)
        bl.addLayout(fin_row)

        scroll.setWidget(body)
        layout.addWidget(scroll, 1)

        btns = QHBoxLayout()
        b_rec = QPushButton("قائمة الاستلام")
        b_rec.setObjectName("PrimaryBtn")
        b_rec.clicked.connect(lambda: (self.accept(), self.main_win.open_delivery_for_order(self.order_no)))
        b_pay = QPushButton("تسليم دفعات")
        b_pay.setObjectName("PrimaryBtn")
        b_pay.clicked.connect(lambda: (self.accept(), self.main_win.open_payments_for_order(self.order_no)))
        b_prd = QPushButton("كمية الإنتاج")
        b_prd.setObjectName("UpdateBtn")
        b_prd.clicked.connect(lambda: (self.accept(), self.main_win.open_production_for_order(self.order_no)))
        b_srj = QPushButton("تم البيع بالسراج ✅" if siraj_sold else "تأكيد البيع في السراج")
        b_srj.clicked.connect(lambda: (self.accept(), self.main_win.open_siraj_for_order(self.order_no)))
        b_pc = QPushButton("طباعة للعميل")
        b_pc.clicked.connect(lambda: self.main_win.show_invoice(db_row, mode="client"))
        b_pp = QPushButton("طباعة للإنتاج")
        b_pp.clicked.connect(lambda: self.main_win.show_invoice(db_row, mode="production"))
        b_cls = QPushButton("إغلاق")
        b_cls.clicked.connect(self.accept)

        btns.addWidget(b_rec)
        btns.addWidget(b_pay)
        btns.addWidget(b_prd)
        btns.addWidget(b_srj)
        btns.addWidget(b_pc)
        btns.addWidget(b_pp)
        btns.addStretch(1)
        btns.addWidget(b_cls)
        layout.addLayout(btns)


class WarehouseDialog(QDialog):
    """نافذة المخزن: الفرز حسب القياس (عالي / ناصي) ونوع التصنيع (CNC مقابل الأوجه الجاهزة) وربط القشرة وشريط الحافة"""

    def __init__(self, db: LegacyDoorsDB, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.db = db
        self.setObjectName("WarehouseDlg")
        self.setWindowTitle("إدارة المخزن - تصنيف القياس و CNC والأوجه الجاهزة والقشرات وأشرطة الحافة")
        self.resize(1380, 860)
        self.setMinimumSize(1180, 720)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        self.setStyleSheet(
            """
            QDialog#WarehouseDlg, QDialog#WarehouseDlg QWidget {
                font-size: 12px;
            }
            QDialog#WarehouseDlg QTableWidget {
                font-size: 11px;
            }
            QDialog#WarehouseDlg QTableWidget::item {
                padding: 3px 6px;
            }
            QDialog#WarehouseDlg QHeaderView::section {
                font-size: 11px;
                padding: 4px 6px;
            }
            QDialog#WarehouseDlg QComboBox,
            QDialog#WarehouseDlg QLineEdit,
            QDialog#WarehouseDlg QDoubleSpinBox {
                font-size: 12px;
                min-height: 26px;
            }
            QDialog#WarehouseDlg QPushButton,
            QDialog#WarehouseDlg QTabBar::tab {
                font-size: 12px;
                padding: 5px 10px;
            }
            """
        )

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 12, 14, 12)
        layout.setSpacing(10)

        # Compact 4-Metric Capacity Strip
        sum_row = QHBoxLayout()
        sum_row.setSpacing(8)
        self.lbl_cap_cnc_s = QLabel("")
        self.lbl_cap_cnc_l = QLabel("")
        self.lbl_cap_imp_s = QLabel("")
        self.lbl_cap_imp_l = QLabel("")
        for lbl, bg, brd, fg in (
            (self.lbl_cap_cnc_s, "#FFFBEB", "#FDE68A", "#92400E"),
            (self.lbl_cap_cnc_l, "#F0F9FF", "#BAE6FD", "#075985"),
            (self.lbl_cap_imp_s, "#F0FDFA", "#99F6E4", "#115E59"),
            (self.lbl_cap_imp_l, "#EEF2FF", "#C7D2FE", "#3730A3"),
        ):
            lbl.setWordWrap(True)
            lbl.setStyleSheet(
                f"background:{bg}; border:1px solid {brd}; border-radius:8px; padding:7px 10px; font-weight:700; color:{fg}; font-size:12px;"
            )
            sum_row.addWidget(lbl, 1)
        layout.addLayout(sum_row)

        self.crit_bar = QFrame()
        self.crit_bar.setVisible(False)
        self.crit_bar.setStyleSheet(
            "background:#FEF2F2; border:1px solid #FECACA; border-radius:8px;"
        )
        cbl = QHBoxLayout(self.crit_bar)
        cbl.setContentsMargins(10, 6, 10, 6)
        self.lbl_crit_banner = QLabel("")
        self.lbl_crit_banner.setWordWrap(True)
        self.lbl_crit_banner.setStyleSheet("border:none; background:transparent; font-weight:700; color:#991B1B; font-size:12px;")
        btn_show_crit = QPushButton("عرض النواقص فقط")
        btn_show_crit.setStyleSheet("background:#FFFFFF; color:#BE123C; border:1px solid #FECACA; border-radius:6px; padding:3px 10px; font-weight:700;")
        btn_show_crit.clicked.connect(lambda: (self.tabs.setCurrentIndex(0), self._set_balance_filter("critical")))
        cbl.addWidget(self.lbl_crit_banner, 1)
        cbl.addWidget(btn_show_crit)
        layout.addWidget(self.crit_bar)

        self.tabs = QTabWidget()
        tabs = self.tabs

        # Tab 1: Unified Filterable & Searchable Inventory Balance Table
        p1 = QWidget()
        v1 = QVBoxLayout(p1)
        v1.setSpacing(8)
        v1.setContentsMargins(6, 8, 6, 6)

        flt_bar = QHBoxLayout()
        flt_bar.setSpacing(5)
        self._balance_filter = "all"
        self.bal_filter_btns: dict[str, QPushButton] = {}
        for fkey, flabel in (
            ("all", "الكل"),
            ("shared", "أساسية و MDF"),
            ("veneer", "القشرات"),
            ("edge_band", "أشرطة الحافة"),
            ("face_large", "أوجه 91×235"),
            ("face_small", "أوجه 91×215"),
            ("critical", "نواقص وحرجة"),
        ):
            fb = QPushButton(flabel)
            fb.setCheckable(True)
            fb.setChecked(fkey == "all")
            fb.clicked.connect(lambda _=False, k=fkey: self._set_balance_filter(k))
            self.bal_filter_btns[fkey] = fb
            flt_bar.addWidget(fb)

        flt_bar.addStretch(1)
        self.bal_search = QLineEdit()
        self.bal_search.setPlaceholderText("بحث باسم المادة أو اللون أو الربط...")
        self.bal_search.setFixedWidth(230)
        self.bal_search.textChanged.connect(lambda _t: self._render_balance_table())
        flt_bar.addWidget(self.bal_search)

        btn_open_prev = QPushButton("معاينة وحاسبة الباب الكامل")
        btn_open_prev.setStyleSheet(
            "background:#F0FDFA; color:#0F766E; border:1px solid #99F6E4; border-radius:6px; padding:5px 10px; font-weight:700;"
        )
        btn_open_prev.clicked.connect(lambda: self.tabs.setCurrentIndex(4))
        flt_bar.addWidget(btn_open_prev)

        btn_quick_new = QPushButton("+ إدخال مادة / شريط / قشرة")
        btn_quick_new.setObjectName("PrimaryBtn")
        btn_quick_new.clicked.connect(lambda: (self.in_qty.setValue(0), self.tabs.setCurrentIndex(1)))
        flt_bar.addWidget(btn_quick_new)
        v1.addLayout(flt_bar)

        self.inv_table = QTableWidget(0, 11)
        self.inv_table.setHorizontalHeaderLabels([
            "القسم",
            "المادة / الموديل / اللون",
            "الربط (قشرة / شريط)",
            "الوحدة",
            "الوارد",
            "المستهلك",
            "المتبقي",
            "يكفي تقريباً (باب)",
            "الحد الحرج",
            "الحالة",
            "إجراء سريع",
        ])
        self.inv_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.inv_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.inv_table.verticalHeader().setVisible(False)
        self.inv_table.verticalHeader().setDefaultSectionSize(32)
        hdr = self.inv_table.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.inv_table.setColumnWidth(0, 108)
        self.inv_table.setColumnWidth(3, 62)
        self.inv_table.setColumnWidth(4, 72)
        self.inv_table.setColumnWidth(5, 72)
        self.inv_table.setColumnWidth(6, 76)
        self.inv_table.setColumnWidth(7, 155)
        self.inv_table.setColumnWidth(8, 72)
        self.inv_table.setColumnWidth(9, 100)
        self.inv_table.setColumnWidth(10, 78)
        self.inv_table.cellDoubleClicked.connect(self._on_inv_row_double_clicked)
        v1.addWidget(self.inv_table, 1)

        del_row = QHBoxLayout()
        seed_btn = QPushButton("تهيئة مواد التركيبة الافتراضية")
        seed_btn.clicked.connect(self._reset_defaults)
        hint_lbl = QLabel("نقرتين على أي مادة أو زر «+ وارد» يفتح صفحة التزويد لهذه المادة مباشرة")
        hint_lbl.setStyleSheet("color:#64748B; font-size:11px;")
        del_item_btn = QPushButton("حذف المادة المحددة")
        del_item_btn.setObjectName("DeleteBtn")
        del_item_btn.clicked.connect(self._delete_item)
        del_row.addWidget(seed_btn)
        del_row.addSpacing(10)
        del_row.addWidget(hint_lbl)
        del_row.addStretch(1)
        del_row.addWidget(del_item_btn)
        v1.addLayout(del_row)
        tabs.addTab(p1, "1) رصيد المخزن")

        # Tab 2: Add / Incoming Materials (Reorganized + Live Remaining + Linked Card Checks + Material Image)
        p2 = QWidget()
        v2 = QVBoxLayout(p2)
        p2_scroll = QScrollArea()
        p2_scroll.setWidgetResizable(True)
        p2_scroll.setFrameShape(QFrame.Shape.NoFrame)
        in_box = QFrame()
        in_box.setObjectName("PricingGrid")
        ig = QGridLayout(in_box)
        ig.setContentsMargins(12, 10, 12, 10)
        ig.setSpacing(8)
        self.in_kind = QComboBox()
        self.in_kind.addItem("قشرة خارجية (m² — حسب اللون)", "veneer")
        self.in_kind.addItem("شريط الحافة حسب اللون / النوع (m)", "edge_band")
        self.in_kind.addItem("وجه جاهز 91×235 (الفئة العالية)", "face_large")
        self.in_kind.addItem("وجه جاهز 91×215 (الفئة الناصية)", "face_small")
        self.in_kind.addItem("لوح MDF 280×210 (CNC)", "mdf")
        self.in_kind.addItem("مادة مشتركة (خشب جام / أخرى)", "shared")
        self.in_kind.setVisible(False)
        self.in_kind.currentIndexChanged.connect(self._on_incoming_kind_changed)

        self.in_kind_btns: dict[str, QPushButton] = {}
        kind_btn_row = QHBoxLayout()
        kind_btn_row.setSpacing(6)
        for kcode, klabel in (
            ("veneer", "قشرة خارجية (m2)"),
            ("edge_band", "شريط الحافة (m)"),
            ("face_large", "وجه جاهز 91×235"),
            ("face_small", "وجه جاهز 91×215"),
            ("mdf", "لوح MDF 280×210"),
            ("shared", "خشب جام / أخرى"),
        ):
            kb = QPushButton(klabel)
            kb.setCheckable(True)
            kb.clicked.connect(lambda _=False, kc=kcode: self._select_incoming_kind(kc))
            self.in_kind_btns[kcode] = kb
            kind_btn_row.addWidget(kb, 1)

        self.in_name = QComboBox()
        self.in_name.setEditable(True)
        self.in_name.lineEdit().setPlaceholderText("اختر مادة أو اكتب اسم اللون/الموديل/الشريط...")
        self.in_name.currentTextChanged.connect(self._on_incoming_name_changed)

        self.in_unit = QComboBox()
        self.in_unit.setEditable(True)
        self.in_unit.addItems(["m2", "قطعة", "m", "m3", "لوح", "كيلو", "لتر", "كرتون", "رول"])
        self.in_unit.currentTextChanged.connect(lambda _t: self._refresh_incoming_remaining_bar())

        self.in_qty = QDoubleSpinBox()
        self.in_qty.setRange(0, 9999999)
        self.in_qty.setDecimals(3)
        self.in_qty.setButtonSymbols(QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.in_qty.valueChanged.connect(lambda _v: self._refresh_incoming_remaining_bar())

        self.in_min = QDoubleSpinBox()
        self.in_min.setRange(0, 9999999)
        self.in_min.setDecimals(3)
        self.in_min.setButtonSymbols(QAbstractSpinBox.ButtonSymbols.NoButtons)

        self.in_date = QLineEdit(str(date.today()))
        self.in_item_code = QLineEdit()
        self.in_item_code.setPlaceholderText("مثال: FK-181 أو SUP-04")
        self.in_notes = QLineEdit()
        self.in_notes.setPlaceholderText("اختياري: رقم الفاتورة أو ملاحظة الوارد...")

        self._dismissed_ven_link = ""
        self._dismissed_edge_link = ""
        self.in_image_path = ""
        self._item_images: dict[str, str] = {}
        self._item_codes: dict[str, str] = {}
        self._latest_movements: dict[str, tuple[str, str, float]] = {}

        # Card Management Header Bar
        card_bar = QFrame()
        card_bar.setStyleSheet("background:#F8FAFC; border:1px solid #E2E8F0; border-radius:6px;")
        cbl = QHBoxLayout(card_bar)
        cbl.setContentsMargins(10, 6, 10, 6)
        cbl.setSpacing(6)
        self.lbl_card_status = QLabel("إدارة بطاقة المادة: إدخال جديد / اختر مادة لتعديلها")
        self.lbl_card_status.setStyleSheet("border:none; background:transparent; color:#1E293B; font-weight:700; font-size:12px;")
        cbl.addWidget(self.lbl_card_status, 1)

        self.btn_new_card = QPushButton("بطاقة جديدة / تفريغ")
        self.btn_new_card.setStyleSheet("background:#FFFFFF; color:#334155; border:1px solid #CBD5E1; border-radius:5px; padding:4px 10px; font-weight:700; font-size:11px;")
        self.btn_new_card.clicked.connect(self._reset_incoming_card)
        cbl.addWidget(self.btn_new_card)

        self.btn_rename_card = QPushButton("تعديل الاسم")
        self.btn_rename_card.setStyleSheet("background:#F0F9FF; color:#0369A1; border:1px solid #BAE6FD; border-radius:5px; padding:4px 10px; font-weight:700; font-size:11px;")
        self.btn_rename_card.clicked.connect(self._rename_current_card)
        self.btn_rename_card.setEnabled(False)
        cbl.addWidget(self.btn_rename_card)

        self.btn_adjust_stock = QPushButton("تعديل الرصيد (جرد)")
        self.btn_adjust_stock.setStyleSheet("background:#FFFBEB; color:#B45309; border:1px solid #FDE68A; border-radius:5px; padding:4px 10px; font-weight:700; font-size:11px;")
        self.btn_adjust_stock.clicked.connect(self._adjust_current_stock)
        self.btn_adjust_stock.setEnabled(False)
        cbl.addWidget(self.btn_adjust_stock)

        self.btn_delete_card = QPushButton("حذف البطاقة")
        self.btn_delete_card.setStyleSheet("background:#FFF1F2; color:#BE123C; border:1px solid #FECDD3; border-radius:5px; padding:4px 10px; font-weight:700; font-size:11px;")
        self.btn_delete_card.clicked.connect(self._delete_current_card)
        self.btn_delete_card.setEnabled(False)
        cbl.addWidget(self.btn_delete_card)

        self.lbl_in_default_veneer = QLabel("القشرة المرتبطة (للجراجيب والكفرات):")
        self.in_default_veneer = QComboBox()
        self.in_default_veneer.setEditable(True)
        self.in_default_veneer.lineEdit().setPlaceholderText("اختياري: اسم القشرة المطابقة عند الشركة...")
        self.in_default_veneer.currentTextChanged.connect(lambda _t: self._on_link_text_changed("veneer"))

        self.lbl_in_default_edge = QLabel("شريط الحافة المرتبط:")
        self.in_default_edge = QComboBox()
        self.in_default_edge.setEditable(True)
        self.in_default_edge.lineEdit().setPlaceholderText("اختياري: اسم/لون شريط الحافة الخاص بهذا الصنف...")
        self.in_default_edge.currentTextChanged.connect(lambda _t: self._on_link_text_changed("edge_band"))

        # Inline smart linked-card verification boxes
        self.ven_link_box = QFrame()
        self.ven_link_box.setVisible(False)
        vl_lay = QHBoxLayout(self.ven_link_box)
        vl_lay.setContentsMargins(8, 5, 8, 5)
        vl_lay.setSpacing(6)
        self.lbl_ven_link_status = QLabel("")
        self.lbl_ven_link_status.setWordWrap(True)
        self.ven_quick_qty = QDoubleSpinBox()
        self.ven_quick_qty.setRange(0, 9999999)
        self.ven_quick_qty.setDecimals(2)
        self.ven_quick_qty.setFixedWidth(78)
        self.ven_quick_qty.setButtonSymbols(QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.btn_ven_quick_add = QPushButton("تزويد")
        self.btn_ven_quick_add.clicked.connect(lambda: self._quick_topup_linked_card("veneer"))
        self.btn_ven_create_yes = QPushButton("نعم، إضافة البطاقة")
        self.btn_ven_create_yes.clicked.connect(lambda: self._create_linked_card("veneer"))
        self.btn_ven_create_no = QPushButton("لا")
        self.btn_ven_create_no.clicked.connect(lambda: self._dismiss_linked_prompt("veneer"))
        vl_lay.addWidget(self.lbl_ven_link_status, 1)
        vl_lay.addWidget(self.ven_quick_qty)
        vl_lay.addWidget(self.btn_ven_quick_add)
        vl_lay.addWidget(self.btn_ven_create_yes)
        vl_lay.addWidget(self.btn_ven_create_no)

        self.edge_link_box = QFrame()
        self.edge_link_box.setVisible(False)
        el_lay = QHBoxLayout(self.edge_link_box)
        el_lay.setContentsMargins(8, 5, 8, 5)
        el_lay.setSpacing(6)
        self.lbl_edge_link_status = QLabel("")
        self.lbl_edge_link_status.setWordWrap(True)
        self.edge_quick_qty = QDoubleSpinBox()
        self.edge_quick_qty.setRange(0, 9999999)
        self.edge_quick_qty.setDecimals(2)
        self.edge_quick_qty.setFixedWidth(78)
        self.edge_quick_qty.setButtonSymbols(QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.btn_edge_quick_add = QPushButton("تزويد")
        self.btn_edge_quick_add.clicked.connect(lambda: self._quick_topup_linked_card("edge_band"))
        self.btn_edge_create_yes = QPushButton("نعم، إضافة البطاقة")
        self.btn_edge_create_yes.clicked.connect(lambda: self._create_linked_card("edge_band"))
        self.btn_edge_create_no = QPushButton("لا")
        self.btn_edge_create_no.clicked.connect(lambda: self._dismiss_linked_prompt("edge_band"))
        el_lay.addWidget(self.lbl_edge_link_status, 1)
        el_lay.addWidget(self.edge_quick_qty)
        el_lay.addWidget(self.btn_edge_quick_add)
        el_lay.addWidget(self.btn_edge_create_yes)
        el_lay.addWidget(self.btn_edge_create_no)

        # Material image picker (for veneer, edge_band, ready faces)
        self.lbl_in_img = QLabel("صورة المادة:")
        self.in_img_box = QFrame()
        self.in_img_box.setObjectName("SummaryBox")
        imb = QHBoxLayout(self.in_img_box)
        imb.setContentsMargins(8, 6, 8, 6)
        imb.setSpacing(10)
        self.in_img_preview = QLabel("لا توجد\nصورة")
        self.in_img_preview.setFixedSize(52, 52)
        self.in_img_preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.in_img_preview.setStyleSheet(
            "border: 1px dashed #CBD5E1; background: #FFFFFF; border-radius: 6px; color: #94A3B8; font-size: 10px;"
        )
        self.in_img_status = QLabel("اختياري: صورة للوجه الجاهز أو القشرة أو الشريط (تظهر تلقائياً في فاتورة العميل)")
        self.in_img_status.setStyleSheet("color:#475569; font-size:12px;")
        self.in_img_status.setWordWrap(True)
        btn_pick_mat_img = QPushButton("اختر صورة")
        btn_pick_mat_img.clicked.connect(self._choose_mat_image)
        self.btn_clr_mat_img = QPushButton("إزالة")
        self.btn_clr_mat_img.clicked.connect(lambda: self._set_mat_image_preview(""))
        self.btn_clr_mat_img.setVisible(False)
        imb.addWidget(self.in_img_preview)
        imb.addWidget(self.in_img_status, 1)
        imb.addWidget(btn_pick_mat_img)
        imb.addWidget(self.btn_clr_mat_img)

        ig.addWidget(card_bar, 0, 0, 1, 4)
        ig.addWidget(QLabel("1) اختر نوع المادة:"), 1, 0)
        ig.addLayout(kind_btn_row, 1, 1, 1, 3)
        ig.addWidget(QLabel("اسم المادة / اللون / الموديل:"), 2, 0)
        ig.addWidget(self.in_name, 2, 1)
        ig.addWidget(QLabel("الكمية الواردة:"), 2, 2)
        ig.addWidget(self.in_qty, 2, 3)
        ig.addWidget(QLabel("الوحدة:"), 3, 0)
        ig.addWidget(self.in_unit, 3, 1)
        ig.addWidget(QLabel("الحد الحرج للتنبيه:"), 3, 2)
        ig.addWidget(self.in_min, 3, 3)
        ig.addWidget(QLabel("التاريخ:"), 4, 0)
        ig.addWidget(self.in_date, 4, 1)
        ig.addWidget(QLabel("كود المادة / المورد:"), 4, 2)
        ig.addWidget(self.in_item_code, 4, 3)
        ig.addWidget(QLabel("ملاحظات:"), 5, 0)
        ig.addWidget(self.in_notes, 5, 1, 1, 3)
        ig.addWidget(self.lbl_in_default_veneer, 6, 0)
        ig.addWidget(self.in_default_veneer, 6, 1)
        ig.addWidget(self.lbl_in_default_edge, 6, 2)
        ig.addWidget(self.in_default_edge, 6, 3)
        ig.addWidget(self.ven_link_box, 7, 0, 1, 2)
        ig.addWidget(self.edge_link_box, 7, 2, 1, 2)
        ig.addWidget(self.lbl_in_img, 8, 0)
        ig.addWidget(self.in_img_box, 8, 1, 1, 3)

        self.btn_add_in = QPushButton("إضافة للمخزن (تزويد وارد)")
        self.btn_add_in.setObjectName("PrimaryBtn")
        self.btn_add_in.clicked.connect(self._add_incoming)
        ig.addWidget(self.btn_add_in, 9, 0, 1, 4)

        self.in_rem_box = QFrame()
        self.in_rem_box.setStyleSheet(
            "background:#F0FDFA; border:1px solid #99F6E4; border-radius:6px;"
        )
        rb_lay = QHBoxLayout(self.in_rem_box)
        rb_lay.setContentsMargins(10, 7, 10, 7)
        self.lbl_in_remaining = QLabel("اختر مادة أو اكتب اسمها لعرض الكمية المتبقية لها هنا مباشرة.")
        self.lbl_in_remaining.setStyleSheet("border:none; background:transparent; color:#134E4A; font-weight:700; font-size:13px;")
        self.lbl_in_remaining.setWordWrap(True)
        rb_lay.addWidget(self.lbl_in_remaining, 1)
        ig.addWidget(self.in_rem_box, 10, 0, 1, 4)

        p2_scroll.setWidget(in_box)
        v2.addWidget(p2_scroll, 1)
        tabs.addTab(p2, "2) تزويد المخزن / إضافة مادة")

        # Tab 3: Consumed Materials & Movements
        p3 = QWidget()
        v3 = QVBoxLayout(p3)
        out_box = QFrame()
        out_box.setObjectName("PricingGrid")
        og = QGridLayout(out_box)
        og.setContentsMargins(10, 8, 10, 8)
        og.setSpacing(8)
        self.out_item = QComboBox()
        self.out_qty = QDoubleSpinBox()
        self.out_qty.setRange(0, 9999999)
        self.out_qty.setDecimals(3)
        self.out_order = QLineEdit()
        self.out_order.setPlaceholderText("رقم الطلب (اختياري)")
        self.out_date = QLineEdit(str(date.today()))
        self.out_notes = QLineEdit()

        og.addWidget(QLabel("المادة:"), 0, 0)
        og.addWidget(self.out_item, 0, 1)
        og.addWidget(QLabel("الكمية المستهلكة:"), 0, 2)
        og.addWidget(self.out_qty, 0, 3)
        og.addWidget(QLabel("رقم الطلب:"), 1, 0)
        og.addWidget(self.out_order, 1, 1)
        og.addWidget(QLabel("التاريخ:"), 1, 2)
        og.addWidget(self.out_date, 1, 3)
        og.addWidget(QLabel("ملاحظات:"), 2, 0)
        og.addWidget(self.out_notes, 2, 1, 1, 3)
        b_add_out = QPushButton("تسجيل استهلاك يدوي")
        b_add_out.setObjectName("UpdateBtn")
        b_add_out.clicked.connect(self._add_consumed)
        og.addWidget(b_add_out, 3, 0, 1, 4)
        v3.addWidget(out_box)

        mov_flt_row = QHBoxLayout()
        mov_flt_row.addWidget(QLabel("تصفية الحركات حسب النوع:"))
        self.mov_filter_cb = QComboBox()
        self.mov_filter_cb.addItem("الكل", "all")
        self.mov_filter_cb.addItem("CNC وقشرات", "cnc")
        self.mov_filter_cb.addItem("وجه جاهز", "imported")
        self.mov_filter_cb.addItem("مواد مشتركة وأشرطة", "shared")
        self.mov_filter_cb.currentIndexChanged.connect(lambda: self._reload_movements())
        mov_flt_row.addWidget(self.mov_filter_cb)
        mov_flt_row.addStretch(1)
        v3.addLayout(mov_flt_row)

        self.mov_table = QTableWidget(0, 7)
        self.mov_table.setHorizontalHeaderLabels(["التاريخ", "المادة", "التصنيف", "النوع", "الكمية", "رقم الطلب", "ملاحظات"])
        self.mov_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.mov_table.verticalHeader().setVisible(False)
        self.mov_table.verticalHeader().setDefaultSectionSize(28)
        self.mov_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        v3.addWidget(self.mov_table, 1)
        tabs.addTab(p3, "3) حركات الاستهلاك والوارد")

        # Tab 4: Separated BOM Rules + Jarjooba/Covers Reference
        p4 = QWidget()
        v4 = QVBoxLayout(p4)
        bom_top = QHBoxLayout()
        bom_info = QLabel("قاعدة الفرز: كل موديل يبدأ/يحتوي CNC- مع رقم أو حرف يذهب لقسم CNC، وباقي الموديلات تذهب للأوجه الجاهزة.")
        bom_info.setStyleSheet("color:#334155; font-weight:700;")
        bom_info.setWordWrap(True)
        b_rst_bom = QPushButton("استعادة التركيبة الافتراضية")
        b_rst_bom.clicked.connect(self._reset_defaults)
        bom_top.addWidget(bom_info, 1)
        bom_top.addWidget(b_rst_bom)
        v4.addLayout(bom_top)

        bom_split = QHBoxLayout()
        bom_split.setSpacing(10)

        # Panel 1: CNC Panel
        cnc_box = QFrame()
        cnc_box.setObjectName("PricingGrid")
        cnc_lay = QVBoxLayout(cnc_box)
        cnc_hdr = QLabel("1) CNC (الموديل يبدأ بـ CNC- + رقم/حرف)")
        cnc_hdr.setStyleSheet("font-weight:700; color:#0369A1; font-size:12px;")
        cnc_lay.addWidget(cnc_hdr)

        cnc_fg = QGridLayout()
        self.cnc_bom_bracket = QComboBox()
        self.cnc_bom_bracket.addItem("90×215 فما دون", "small")
        self.cnc_bom_bracket.addItem("90×216 إلى 90×233", "large")
        self.cnc_bom_item = QComboBox()
        self.cnc_bom_item.setEditable(True)
        self.cnc_bom_qty = QDoubleSpinBox()
        self.cnc_bom_qty.setRange(0, 99999)
        self.cnc_bom_qty.setDecimals(3)
        self.cnc_bom_unit = QComboBox()
        self.cnc_bom_unit.setEditable(True)
        self.cnc_bom_unit.addItems(["m2", "قطعة", "m", "m3"])
        cnc_fg.addWidget(QLabel("القياس:"), 0, 0)
        cnc_fg.addWidget(self.cnc_bom_bracket, 0, 1)
        cnc_fg.addWidget(QLabel("المادة:"), 0, 2)
        cnc_fg.addWidget(self.cnc_bom_item, 0, 3)
        cnc_fg.addWidget(QLabel("الكمية / باب:"), 1, 0)
        cnc_fg.addWidget(self.cnc_bom_qty, 1, 1)
        cnc_fg.addWidget(QLabel("الوحدة:"), 1, 2)
        cnc_fg.addWidget(self.cnc_bom_unit, 1, 3)
        b_save_cnc = QPushButton("حفظ قاعدة CNC")
        b_save_cnc.setObjectName("PrimaryBtn")
        b_save_cnc.clicked.connect(lambda: self._save_bom_rule("cnc"))
        cnc_fg.addWidget(b_save_cnc, 2, 0, 1, 4)
        cnc_lay.addLayout(cnc_fg)

        self.bom_cnc_table = QTableWidget(0, 5)
        self.bom_cnc_table.setHorizontalHeaderLabels(["المعرف", "القياس", "المادة", "الوحدة", "الكمية / باب"])
        self.bom_cnc_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.bom_cnc_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.bom_cnc_table.verticalHeader().setVisible(False)
        self.bom_cnc_table.verticalHeader().setDefaultSectionSize(28)
        self.bom_cnc_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.bom_cnc_table.setColumnHidden(0, True)
        cnc_lay.addWidget(self.bom_cnc_table, 1)

        b_del_cnc = QPushButton("حذف القاعدة المحددة (CNC)")
        b_del_cnc.setObjectName("DeleteBtn")
        b_del_cnc.clicked.connect(lambda: self._delete_bom_rule(self.bom_cnc_table))
        cnc_lay.addWidget(b_del_cnc)
        bom_split.addWidget(cnc_box, 1)

        # Panel 2: Ready-Made Faces Panel
        imp_box = QFrame()
        imp_box.setObjectName("PricingGrid")
        imp_lay = QVBoxLayout(imp_box)
        imp_hdr = QLabel("2) الأوجه الجاهزة (جميع الموديلات بدون CNC-)")
        imp_hdr.setStyleSheet("font-weight:700; color:#B45309; font-size:12px;")
        imp_lay.addWidget(imp_hdr)

        imp_fg = QGridLayout()
        self.imp_bom_bracket = QComboBox()
        self.imp_bom_bracket.addItem("90×215 فما دون (وجه 91×215)", "small")
        self.imp_bom_bracket.addItem("90×216–90×233 (وجه 91×235)", "large")
        self.imp_bom_item = QComboBox()
        self.imp_bom_item.setEditable(True)
        self.imp_bom_qty = QDoubleSpinBox()
        self.imp_bom_qty.setRange(0, 99999)
        self.imp_bom_qty.setDecimals(3)
        self.imp_bom_unit = QComboBox()
        self.imp_bom_unit.setEditable(True)
        self.imp_bom_unit.addItems(["قطعة", "m", "m3", "m2"])
        imp_fg.addWidget(QLabel("القياس:"), 0, 0)
        imp_fg.addWidget(self.imp_bom_bracket, 0, 1)
        imp_fg.addWidget(QLabel("المادة:"), 0, 2)
        imp_fg.addWidget(self.imp_bom_item, 0, 3)
        imp_fg.addWidget(QLabel("الكمية / باب:"), 1, 0)
        imp_fg.addWidget(self.imp_bom_qty, 1, 1)
        imp_fg.addWidget(QLabel("الوحدة:"), 1, 2)
        imp_fg.addWidget(self.imp_bom_unit, 1, 3)
        b_save_imp = QPushButton("حفظ قاعدة الوجه الجاهز")
        b_save_imp.setObjectName("UpdateBtn")
        b_save_imp.clicked.connect(lambda: self._save_bom_rule("imported"))
        imp_fg.addWidget(b_save_imp, 2, 0, 1, 4)
        imp_lay.addLayout(imp_fg)

        self.bom_imp_table = QTableWidget(0, 5)
        self.bom_imp_table.setHorizontalHeaderLabels(["المعرف", "القياس", "المادة", "الوحدة", "الكمية / باب"])
        self.bom_imp_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.bom_imp_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.bom_imp_table.verticalHeader().setVisible(False)
        self.bom_imp_table.verticalHeader().setDefaultSectionSize(28)
        self.bom_imp_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.bom_imp_table.setColumnHidden(0, True)
        imp_lay.addWidget(self.bom_imp_table, 1)

        b_del_imp = QPushButton("حذف القاعدة المحددة (الوجه الجاهز)")
        b_del_imp.setObjectName("DeleteBtn")
        b_del_imp.clicked.connect(lambda: self._delete_bom_rule(self.bom_imp_table))
        imp_lay.addWidget(b_del_imp)
        bom_split.addWidget(imp_box, 1)

        v4.addLayout(bom_split, 1)

        acc_ref = QLabel(
            "ملحقات PVC (قشرة فقط حسب اللون):  "
            "• الجراجيب مع الأبواب: 210←2m² | 240←2m² | 270←2.5m² | 300←3m²   "
            "• الكفرات مع الأبواب: 230←3m² | 250←3.25m² | 300←3.8m² | 315←4m²   "
            "• بدون أبواب (منفرد): الجرجوبة = الطول(م)×0.4×العدد  |  الكفرات = الطول(م)×0.3×العدد"
        )
        acc_ref.setWordWrap(True)
        acc_ref.setStyleSheet(
            "background:#F8FAFC; border:1px solid #CBD5E1; border-radius:8px; padding:7px; color:#334155; font-size:12px;"
        )
        v4.addWidget(acc_ref)
        tabs.addTab(p4, "4) تركيبة المواد (قواعد الخصم والجراجيب والكفرات)")

        # Tab 5: Complete Door Preview & Calculator (Jarjooba + Covers + Veneer + Face + Other Material)
        p5 = QWidget()
        v5 = QVBoxLayout(p5)
        v5.setSpacing(8)
        v5.setContentsMargins(6, 8, 6, 6)

        pv_ctrl = QFrame()
        pv_ctrl.setStyleSheet("background:#F0FDFA; border:1px solid #99F6E4; border-radius:8px;")
        pv_lay = QVBoxLayout(pv_ctrl)
        pv_lay.setContentsMargins(10, 8, 10, 8)
        pv_lay.setSpacing(6)

        pv_top_row = QHBoxLayout()
        pv_title = QLabel("حاسبة ومعاينة الباب الكامل (اختر طول الجرجوب والكفرات ونوع القشرة أو الوجه الجاهز أو أي مادة):")
        pv_title.setStyleSheet("border:none; background:transparent; font-weight:700; color:#134E4A; font-size:12px;")
        pv_top_row.addWidget(pv_title, 1)
        self.lbl_calc_summary = QLabel("")
        self.lbl_calc_summary.setStyleSheet("border:none; background:transparent; font-weight:700; color:#115E59; font-size:11px;")
        pv_top_row.addWidget(self.lbl_calc_summary)
        pv_lay.addLayout(pv_top_row)

        pv_grid = QGridLayout()
        pv_grid.setSpacing(6)
        for col_idx, cap_txt in enumerate([
            "طول الجرجوب",
            "طول الكفرات",
            "القشرة (لـ CNC)",
            "الوجه الجاهز",
            "بقية المواد (MDF / خشب / شريط)",
        ]):
            cl = QLabel(cap_txt)
            cl.setStyleSheet("border:none; background:transparent; font-weight:700; color:#475569; font-size:11px;")
            pv_grid.addWidget(cl, 0, col_idx)

        self.calc_jar_len = QComboBox()
        for jlbl, jval in (
            ("بدون جرجوب (0 م²)", 0.0),
            ("210 (2 م²)", 210.0),
            ("240 (2 م²)", 240.0),
            ("270 (2.5 م²)", 270.0),
            ("300 (3 م²)", 300.0),
        ):
            self.calc_jar_len.addItem(jlbl, jval)
        self.calc_jar_len.setCurrentIndex(4)
        self.calc_jar_len.currentIndexChanged.connect(lambda _i: self._update_preview_tab())
        pv_grid.addWidget(self.calc_jar_len, 1, 0)

        self.calc_cov_len = QComboBox()
        for clbl, cval in (
            ("بدون كفرات (0 م²)", 0.0),
            ("230 (3 م²)", 230.0),
            ("250 (3.25 م²)", 250.0),
            ("300 (3.8 م²)", 300.0),
            ("315 (4 م²)", 315.0),
        ):
            self.calc_cov_len.addItem(clbl, cval)
        self.calc_cov_len.setCurrentIndex(2)
        self.calc_cov_len.currentIndexChanged.connect(lambda _i: self._update_preview_tab())
        pv_grid.addWidget(self.calc_cov_len, 1, 1)

        self.pv_veneer_cb = QComboBox()
        self.pv_veneer_cb.currentIndexChanged.connect(lambda _i: self._update_preview_tab())
        pv_grid.addWidget(self.pv_veneer_cb, 1, 2)

        self.pv_face_cb = QComboBox()
        self.pv_face_cb.currentIndexChanged.connect(lambda _i: self._update_preview_tab())
        pv_grid.addWidget(self.pv_face_cb, 1, 3)

        self.pv_other_cb = QComboBox()
        self.pv_other_cb.currentIndexChanged.connect(lambda _i: self._update_preview_tab())
        pv_grid.addWidget(self.pv_other_cb, 1, 4)

        pv_lay.addLayout(pv_grid)
        v5.addWidget(pv_ctrl)

        # Live Top 4 Result Cards for Selected Material + Accessories
        pv_cards = QHBoxLayout()
        pv_cards.setSpacing(8)
        self.lbl_pv_cnc_s = QLabel("")
        self.lbl_pv_cnc_l = QLabel("")
        self.lbl_pv_imp_s = QLabel("")
        self.lbl_pv_imp_l = QLabel("")
        for lbl, bg, brd, fg in (
            (self.lbl_pv_cnc_s, "#FFFBEB", "#FDE68A", "#92400E"),
            (self.lbl_pv_cnc_l, "#F0F9FF", "#BAE6FD", "#075985"),
            (self.lbl_pv_imp_s, "#F0FDFA", "#99F6E4", "#115E59"),
            (self.lbl_pv_imp_l, "#EEF2FF", "#C7D2FE", "#3730A3"),
        ):
            lbl.setWordWrap(True)
            lbl.setStyleSheet(
                f"background:{bg}; border:1px solid {brd}; border-radius:8px; padding:8px 10px; font-weight:700; color:{fg}; font-size:12px;"
            )
            pv_cards.addWidget(lbl, 1)
        v5.addLayout(pv_cards)

        self.lbl_pv_other_bar = QLabel("")
        self.lbl_pv_other_bar.setVisible(False)
        self.lbl_pv_other_bar.setStyleSheet(
            "background:#F8FAFC; border:1px solid #CBD5E1; border-radius:6px; padding:6px 10px; color:#0F172A; font-weight:700; font-size:11px;"
        )
        v5.addWidget(self.lbl_pv_other_bar)

        self.pv_table = QTableWidget(0, 7)
        self.pv_table.setHorizontalHeaderLabels([
            "القسم",
            "المادة / الموديل / اللون (انقر للتركيز بالأعلى)",
            "الربط (قشرة / شريط)",
            "الوحدة",
            "المتبقي",
            "يكفي (مع الملحقات المختارة)",
            "الحالة",
        ])
        self.pv_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.pv_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.pv_table.verticalHeader().setVisible(False)
        self.pv_table.verticalHeader().setDefaultSectionSize(32)
        phdr = self.pv_table.horizontalHeader()
        phdr.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        phdr.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        phdr.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.pv_table.setColumnWidth(0, 108)
        self.pv_table.setColumnWidth(3, 62)
        self.pv_table.setColumnWidth(4, 80)
        self.pv_table.setColumnWidth(5, 220)
        self.pv_table.setColumnWidth(6, 105)
        self.pv_table.cellClicked.connect(self._on_pv_row_clicked)
        v5.addWidget(self.pv_table, 1)
        tabs.addTab(p5, "5) معاينة وحاسبة الباب الكامل")

        layout.addWidget(tabs, 1)
        self._item_meta: dict[str, tuple[str, float, str, str, str, str]] = {}
        self._cached_rows: list[tuple] = []
        self._raw_items_cache: list[tuple] = []
        self._on_incoming_kind_changed()
        self._update_filter_btn_styles()
        self._reload()

    def _update_filter_btn_styles(self) -> None:
        for fkey, btn in self.bal_filter_btns.items():
            active = fkey == self._balance_filter
            btn.setChecked(active)
            if active:
                if fkey == "critical":
                    btn.setStyleSheet("background:#BE123C; color:#FFFFFF; border:1px solid #BE123C; border-radius:6px; font-weight:700;")
                else:
                    btn.setStyleSheet("background:#0F172A; color:#FFFFFF; border:1px solid #0F172A; border-radius:6px; font-weight:700;")
            else:
                btn.setStyleSheet("background:#F8FAFC; color:#334155; border:1px solid #CBD5E1; border-radius:6px;")

    def _set_balance_filter(self, key: str) -> None:
        self._balance_filter = key
        self._update_filter_btn_styles()
        self._render_balance_table()

    def _open_quick_incoming(self, nm: str) -> None:
        meta = self._item_meta.get(nm)
        if meta:
            unit, min_f, _cat, kind, dven, dedge = meta
            idx = self.in_kind.findData(kind)
            if idx >= 0:
                self.in_kind.setCurrentIndex(idx)
            self.in_name.setCurrentText(nm)
            self.in_unit.setCurrentText(unit)
            self.in_min.setValue(min_f)
            self.in_item_code.setText(self._item_codes.get(nm, ""))
            self.in_default_veneer.setCurrentText(dven)
            self.in_default_edge.setCurrentText(dedge)
            self._set_mat_image_preview(self._item_images.get(nm, ""))
        else:
            self.in_name.setCurrentText(nm)
            self.in_item_code.clear()
            self._set_mat_image_preview("")
        self.in_qty.setValue(0)
        self.in_notes.clear()
        self._refresh_incoming_remaining_bar()
        self._refresh_link_notices()
        self.tabs.setCurrentIndex(1)
        self.in_qty.setFocus()

    def _on_inv_row_double_clicked(self, row: int, _col: int) -> None:
        it = self.inv_table.item(row, 1)
        if it and it.text().strip():
            self._open_quick_incoming(it.text().strip())

    def _on_pv_row_clicked(self, row: int, _col: int) -> None:
        it = self.pv_table.item(row, 1)
        if not it:
            return
        nm = it.text().strip()
        meta = self._item_meta.get(nm)
        if not meta:
            return
        kind = meta[3]
        if kind == "veneer":
            idx = self.pv_veneer_cb.findData(nm)
            if idx >= 0:
                self.pv_veneer_cb.setCurrentIndex(idx)
        elif kind in ("face_large", "face_small"):
            idx = self.pv_face_cb.findData(nm)
            if idx >= 0:
                self.pv_face_cb.setCurrentIndex(idx)
        else:
            idx = self.pv_other_cb.findData(nm)
            if idx >= 0:
                self.pv_other_cb.setCurrentIndex(idx)

    def _update_preview_tab(self) -> None:
        jar_len = _to_float(self.calc_jar_len.currentData() or 0)
        cov_len = _to_float(self.calc_cov_len.currentData() or 0)
        pv_summary, pv_item_caps, pv_bottlenecks, pv_meta = self.db.get_approx_doors_capacity(jar_len, cov_len)
        acc_v = _to_float(pv_meta.get("acc_v", 0))
        if acc_v > 0:
            self.lbl_calc_summary.setText(
                f"قشرة الباب الكامل: ناصي CNC {pv_meta['cnc_full_s']:g} م² · عالي CNC {pv_meta['cnc_full_l']:g} م² · ملحق وجه جاهز {acc_v:g} م²"
            )
        else:
            self.lbl_calc_summary.setText(
                f"الوضع الحالي: باب فقط (ناصي CNC {pv_meta['cnc_base_s']:g} م² · عالي CNC {pv_meta['cnc_base_l']:g} م²)"
            )

        sel_v = str(self.pv_veneer_cb.currentData() or "all")
        sel_f = str(self.pv_face_cb.currentData() or "all")
        sel_o = str(self.pv_other_cb.currentData() or "all")

        ven_rows = [r for r in self._raw_items_cache if r[1] == "veneer"]
        face_s_rows = [r for r in self._raw_items_cache if r[1] == "face_small"]
        face_l_rows = [r for r in self._raw_items_cache if r[1] == "face_large"]
        mdf_rows = [r for r in self._raw_items_cache if r[1] == "mdf"]
        wood_rows = [r for r in self._raw_items_cache if "خشب جام" in r[0]]
        edge_rows = [r for r in self._raw_items_cache if r[1] == "edge_band"]

        if sel_v != "all":
            active_ven_rem = sum(max(0.0, r[6]) for r in ven_rows if r[0] == sel_v)
            ven_lbl = sel_v
        else:
            active_ven_rem = sum(max(0.0, r[6]) for r in ven_rows)
            ven_lbl = "مجموع القشرات المتوفرة"

        cnc_s_ven = int(active_ven_rem // pv_meta["cnc_full_s"])
        cnc_l_ven = int(active_ven_rem // pv_meta["cnc_full_l"])

        mdf_cap_s = sum(pv_item_caps.get(r[0], {}).get("small", 0) for r in mdf_rows)
        mdf_cap_l = sum(pv_item_caps.get(r[0], {}).get("large", 0) for r in mdf_rows)
        wood_cap_s = sum(pv_item_caps.get(r[0], {}).get("small", 0) for r in wood_rows)
        wood_cap_l = sum(pv_item_caps.get(r[0], {}).get("large", 0) for r in wood_rows)
        edge_cap_s = sum(pv_item_caps.get(r[0], {}).get("small", 0) for r in edge_rows)
        edge_cap_l = sum(pv_item_caps.get(r[0], {}).get("large", 0) for r in edge_rows)

        cnc_s_card = cnc_s_ven
        cnc_l_card = cnc_l_ven
        if sel_o != "all":
            ocaps = pv_item_caps.get(sel_o, {})
            if ocaps.get("small", 0) > 0:
                cnc_s_card = min(cnc_s_ven, ocaps["small"])
            if ocaps.get("large", 0) > 0:
                cnc_l_card = min(cnc_l_ven, ocaps["large"])

        alerts_s = [t for cond, t in ((mdf_cap_s == 0, "MDF: 0"), (wood_cap_s == 0, "خشب جام: 0"), (edge_cap_s == 0, "شريط الحافة ناقص (0)")) if cond]
        alerts_l = [t for cond, t in ((mdf_cap_l == 0, "MDF: 0"), (wood_cap_l == 0, "خشب جام: 0"), (edge_cap_l == 0, "شريط الحافة ناقص (0)")) if cond]

        self.lbl_pv_cnc_s.setText(
            f"CNC ناصي (≤ 215): {cnc_s_card} باب\n"
            f"{ven_lbl} ({cnc_s_ven} باب)"
            + (f"\n⚠️ تنبيه: {' · '.join(alerts_s)}" if alerts_s else "")
        )
        self.lbl_pv_cnc_l.setText(
            f"CNC عالي (216–233): {cnc_l_card} باب\n"
            f"{ven_lbl} ({cnc_l_ven} باب)"
            + (f"\n⚠️ تنبيه: {' · '.join(alerts_l)}" if alerts_l else "")
        )

        def _eval_faces(pool: list[tuple], target_kind: str) -> tuple[int, str]:
            matching = [r for r in pool if r[1] == target_kind]
            if not matching:
                return 0, "لا يوجد صنف مطابق للاختيار"
            rate = pv_meta["imp_face_l"] if target_kind == "face_large" else pv_meta["imp_face_s"]
            face_doors = sum(int(max(0.0, r[6]) // rate) for r in matching)
            if acc_v <= 0:
                return face_doors, "باب فقط بدون ملحقات"
            if len(matching) == 1:
                r0 = matching[0]
                nm0 = r0[0]
                if nm0 in pv_bottlenecks:
                    return face_doors, pv_bottlenecks[nm0]
                dven = self._item_meta.get(nm0, ("", 0, "", "", "", ""))[4]
                if dven:
                    clean_v = extract_veneer_color_name(dven).lower()
                    v_match = [vr for vr in ven_rows if extract_veneer_color_name(vr[0]).lower() == clean_v]
                    if not v_match or max(0.0, v_match[0][6]) <= 0:
                        return face_doors, f"⚠️ قشرة {dven} غير متوفرة/0 م² للملحقات"
                    v_only = int(max(0.0, v_match[0][6]) // acc_v)
                    return face_doors, f"مع قشرة {dven}: {min(face_doors, v_only)} باب كامل"
            dim_key = "large" if target_kind == "face_large" else "small"
            sum_with_v = sum(pv_item_caps.get(r[0], {}).get(dim_key, 0) for r in matching)
            return face_doors, f"مع القشرات المرتبطة: {sum_with_v} باب كامل"

        imp_s_doors, imp_s_note = _eval_faces(
            [r for r in self._raw_items_cache if r[0] == sel_f] if sel_f != "all" else face_s_rows,
            "face_small",
        )
        imp_l_doors, imp_l_note = _eval_faces(
            [r for r in self._raw_items_cache if r[0] == sel_f] if sel_f != "all" else face_l_rows,
            "face_large",
        )
        sh_imp_s = [t for cond, t in ((wood_cap_s == 0, "خشب جام: 0"), (edge_cap_s == 0, "شريط الحافة ناقص (0)")) if cond]
        sh_imp_l = [t for cond, t in ((wood_cap_l == 0, "خشب جام: 0"), (edge_cap_l == 0, "شريط الحافة ناقص (0)")) if cond]

        self.lbl_pv_imp_s.setText(
            f"وجه جاهز ناصي (91×215): {imp_s_doors} باب\n{imp_s_note}"
            + (f"\n⚠️ {' · '.join(sh_imp_s)}" if sh_imp_s else "")
        )
        self.lbl_pv_imp_l.setText(
            f"وجه جاهز عالي (91×235): {imp_l_doors} باب\n{imp_l_note}"
            + (f"\n⚠️ {' · '.join(sh_imp_l)}" if sh_imp_l else "")
        )

        if sel_o != "all":
            o_row = next((r for r in self._raw_items_cache if r[0] == sel_o), None)
            if o_row:
                o_rem = o_row[6]
                o_unit = o_row[3]
                o_cap = self._fmt_cap_display(o_row[1], o_row[0], pv_item_caps.get(o_row[0], {}), o_rem)
                self.lbl_pv_other_bar.setText(
                    f"المادة المختارة: {o_row[0]}  |  المتبقي: {o_rem:g} {o_unit}  |  يكفي تقريباً: {o_cap}"
                )
                self.lbl_pv_other_bar.setVisible(True)
            else:
                self.lbl_pv_other_bar.setVisible(False)
        else:
            self.lbl_pv_other_bar.setVisible(False)

        self.pv_table.setRowCount(len(self._raw_items_cache))
        for r_idx, (nm_s, kind, link_txt, u_s, _inc, _cons, rem, _approx, _min, st_txt, st_col, is_crit) in enumerate(self._raw_items_cache):
            sec_lbl, sec_col, _ = self._kind_sec_info(kind)
            cap_txt = self._fmt_cap_display(kind, nm_s, pv_item_caps.get(nm_s, {}), rem)
            if nm_s in pv_bottlenecks:
                cap_txt = f"{cap_txt} ({pv_bottlenecks[nm_s]})"
            is_sel = nm_s in (sel_v, sel_f, sel_o)
            row_bg = QColor("#CCFBF1") if is_sel else (QColor("#FFF1F2") if is_crit else QColor("#FFFFFF"))
            vals = [sec_lbl, nm_s, link_txt, u_s, f"{rem:g}", cap_txt, st_txt]
            for c_idx, val in enumerate(vals):
                it = QTableWidgetItem(str(val))
                it.setBackground(row_bg)
                if c_idx in (0, 3, 4, 5, 6):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if c_idx == 0:
                    it.setForeground(sec_col)
                elif c_idx == 4 and rem <= 0:
                    it.setForeground(QColor("#BE123C"))
                elif c_idx == 5:
                    it.setForeground(QColor("#0F766E"))
                elif c_idx == 6:
                    it.setForeground(st_col)
                self.pv_table.setItem(r_idx, c_idx, it)

    @staticmethod
    def _format_name_for_kind(raw_nm: str, kind: str) -> str:
        raw = str(raw_nm or "").strip()
        if not raw:
            return ""
        if kind == "veneer":
            return format_veneer_item_name(raw)
        if kind == "edge_band":
            return format_edge_band_item_name(raw)
        if kind == "face_large":
            return format_face_item_name(raw, "large")
        if kind == "face_small":
            return format_face_item_name(raw, "small")
        return raw

    def _find_incoming_item_match(self, raw_nm: str, kind: str) -> Optional[str]:
        raw = str(raw_nm or "").strip().lower()
        fmt = self._format_name_for_kind(raw_nm, kind).lower()
        if not raw:
            return None
        for existing_nm in self._item_meta:
            el = existing_nm.strip().lower()
            if el == raw or (fmt and el == fmt):
                return existing_nm
        return None

    def _choose_mat_image(self) -> None:
        p, _ = QFileDialog.getOpenFileName(
            self, "اختر صورة المادة", "", "صور (*.jpg *.jpeg *.png *.bmp *.webp);;كل الملفات (*.*)"
        )
        if not p:
            return
        try:
            mat_dir = IMAGES_DIR / "materials"
            mat_dir.mkdir(parents=True, exist_ok=True)
            ext = Path(p).suffix or ".jpg"
            dest = mat_dir / f"mat_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}{ext}"
            shutil.copy2(p, dest)
            self._set_mat_image_preview(str(dest))
        except Exception:
            self._set_mat_image_preview(p)

    def _set_mat_image_preview(self, path: str) -> None:
        self.in_image_path = str(path or "").strip()
        if self.in_image_path and os.path.exists(self.in_image_path):
            pix = QPixmap(self.in_image_path).scaled(
                50, 50, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
            self.in_img_preview.setPixmap(pix)
            self.in_img_status.setText(f"تم إرفاق: {os.path.basename(self.in_image_path)}")
            self.btn_clr_mat_img.setVisible(True)
        else:
            self.in_img_preview.setPixmap(QPixmap())
            self.in_img_preview.setText("لا توجد\nصورة")
            self.in_img_status.setText("اختياري: صورة للوجه الجاهز أو القشرة أو الشريط (تظهر تلقائياً في فاتورة العميل)")
            self.btn_clr_mat_img.setVisible(False)

    def _select_incoming_kind(self, kind_code: str) -> None:
        idx = self.in_kind.findData(kind_code)
        if idx >= 0:
            self.in_kind.setCurrentIndex(idx)

    def _on_incoming_kind_changed(self) -> None:
        kind = str(self.in_kind.currentData() or "shared")
        for kcode, btn in self.in_kind_btns.items():
            active = kcode == kind
            btn.setChecked(active)
            if active:
                btn.setStyleSheet("background:#0F766E; color:#FFFFFF; border:1px solid #0F766E; border-radius:6px; font-weight:700;")
            else:
                btn.setStyleSheet("background:#FFFFFF; color:#334155; border:1px solid #CBD5E1; border-radius:6px;")
        is_face = kind in ("face_large", "face_small")
        show_edge = is_face or kind == "veneer"
        show_img = kind in ("veneer", "edge_band", "face_large", "face_small")
        self.lbl_in_default_veneer.setVisible(is_face)
        self.in_default_veneer.setVisible(is_face)
        self.lbl_in_default_edge.setVisible(show_edge)
        self.in_default_edge.setVisible(show_edge)
        self.lbl_in_img.setVisible(show_img)
        self.in_img_box.setVisible(show_img)
        if not self.in_name.currentText().strip():
            if kind == "veneer":
                self.in_unit.setCurrentText("m2")
                self.in_min.setValue(30.0)
            elif kind == "edge_band":
                self.in_unit.setCurrentText("m")
                self.in_min.setValue(70.0)
            elif kind in ("face_large", "face_small", "mdf"):
                self.in_unit.setCurrentText("قطعة")
        self._refresh_link_notices()
        self._refresh_incoming_remaining_bar()

    def _on_incoming_name_changed(self, nm: str) -> None:
        kind = str(self.in_kind.currentData() or "shared")
        matched_nm = self._find_incoming_item_match(nm, kind)
        meta = self._item_meta.get(matched_nm) if matched_nm else None
        if meta and matched_nm:
            unit, min_f, _cat, mkind, dven, dedge = meta
            self.in_unit.setCurrentText(unit)
            self.in_min.setValue(min_f)
            idx = self.in_kind.findData(mkind)
            if idx >= 0:
                self.in_kind.setCurrentIndex(idx)
            self.in_item_code.setText(self._item_codes.get(matched_nm, ""))
            self.in_default_veneer.setCurrentText(dven)
            self.in_default_edge.setCurrentText(dedge)
            self._set_mat_image_preview(self._item_images.get(matched_nm, ""))
        else:
            self.in_item_code.clear()
            self._set_mat_image_preview("")
        self._refresh_link_notices()
        self._refresh_incoming_remaining_bar()

    def _reset_incoming_card(self) -> None:
        self.in_name.setCurrentText("")
        self.in_item_code.clear()
        self.in_qty.setValue(0)
        self.in_notes.clear()
        self.in_default_veneer.setCurrentText("")
        self.in_default_edge.setCurrentText("")
        self._dismissed_ven_link = ""
        self._dismissed_edge_link = ""
        self._set_mat_image_preview("")
        self._on_incoming_kind_changed()
        self.in_name.setFocus()

    def _rename_current_card(self) -> None:
        raw_nm = self.in_name.currentText().strip()
        kind = str(self.in_kind.currentData() or "shared")
        old_nm = self._find_incoming_item_match(raw_nm, kind)
        if not old_nm:
            return
        new_nm, ok = QInputDialog.getText(
            self,
            "تعديل اسم المادة",
            f"تعديل اسم بطاقة «{old_nm}»:\n(سيتم تحديث الحركات والروابط والتركيبة تلقائياً)",
            QLineEdit.EchoMode.Normal,
            old_nm,
        )
        new_nm = new_nm.strip()
        if not ok or not new_nm or new_nm == old_nm:
            return
        dup = self.db.cur.execute(
            "SELECT name FROM warehouse_items WHERE LOWER(TRIM(name))=LOWER(?) AND name<>?",
            (new_nm, old_nm),
        ).fetchone()
        if dup:
            QMessageBox.warning(self, "اسم مكرر", f"يوجد صنف آخر بنفس الاسم: {dup[0]}")
            return

        old_ven = extract_veneer_color_name(old_nm).lower()
        new_ven = extract_veneer_color_name(new_nm)
        old_edg = extract_edge_band_name(old_nm).lower()
        new_edg = extract_edge_band_name(new_nm)

        self.db.cur.execute("UPDATE warehouse_items SET name=? WHERE name=?", (new_nm, old_nm))
        self.db.cur.execute("UPDATE warehouse_movements SET item_name=? WHERE item_name=?", (new_nm, old_nm))
        self.db.cur.execute("UPDATE bom_rules SET item_name=? WHERE item_name=?", (new_nm, old_nm))

        all_links = self.db.cur.execute(
            "SELECT id, COALESCE(default_veneer,''), COALESCE(default_edge_band,'') FROM warehouse_items"
        ).fetchall()
        for rid, dv, de in all_links:
            dv_s, de_s = str(dv or "").strip(), str(de or "").strip()
            upd_dv, upd_de = dv_s, de_s
            if dv_s and (dv_s.lower() == old_nm.lower() or (old_ven and dv_s.lower() == old_ven)):
                upd_dv = new_ven
            if de_s and (de_s.lower() == old_nm.lower() or (old_edg and de_s.lower() == old_edg)):
                upd_de = new_edg
            if upd_dv != dv_s or upd_de != de_s:
                self.db.cur.execute(
                    "UPDATE warehouse_items SET default_veneer=?, default_edge_band=? WHERE id=?",
                    (upd_dv, upd_de, rid),
                )

        self.db.conn.commit()
        self.in_name.blockSignals(True)
        self.in_name.setCurrentText(new_nm)
        self.in_name.blockSignals(False)
        self._reload()
        self._open_quick_incoming(new_nm)
        QMessageBox.information(self, "تم", f"تم تعديل اسم البطاقة إلى «{new_nm}» بنجاح.")

    def _adjust_current_stock(self) -> None:
        raw_nm = self.in_name.currentText().strip()
        kind = str(self.in_kind.currentData() or "shared")
        target_nm = self._find_incoming_item_match(raw_nm, kind)
        if not target_nm:
            return
        row_db = self.db.cur.execute(
            "SELECT id, unit, incoming_qty, consumed_qty, COALESCE(category,'shared') FROM warehouse_items WHERE name=?",
            (target_nm,),
        ).fetchone()
        if not row_db:
            return
        wid, unit_s, inc_f, cons_f, cat_s = row_db
        cur_rem = _to_float(inc_f) - _to_float(cons_f)

        dlg = QDialog(self)
        dlg.setWindowTitle(f"تعديل الرصيد الفعلي (جرد) — {target_nm}")
        dlg.setMinimumWidth(380)
        lay = QVBoxLayout(dlg)
        info_lbl = QLabel(f"الرصيد المسجل حالياً: {cur_rem:g} {unit_s}")
        info_lbl.setStyleSheet("font-weight:700; color:#0F766E; padding:4px;")
        lay.addWidget(info_lbl)

        form = QFormLayout()
        sp_target = QDoubleSpinBox()
        sp_target.setRange(-999999, 9999999)
        sp_target.setDecimals(3)
        sp_target.setButtonSymbols(QAbstractSpinBox.ButtonSymbols.NoButtons)
        sp_target.setValue(cur_rem)
        ed_note = QLineEdit()
        ed_note.setPlaceholderText("مثال: جرد فعلي نهاية الشهر...")
        form.addRow(f"الرصيد الفعلي بعد الجرد ({unit_s}):", sp_target)
        form.addRow("سبب التسوية (اختياري):", ed_note)
        lay.addLayout(form)

        btns = QHBoxLayout()
        btn_ok = QPushButton("تطبيق التسوية")
        btn_ok.setObjectName("PrimaryBtn")
        btn_cancel = QPushButton("إلغاء")
        btn_ok.clicked.connect(dlg.accept)
        btn_cancel.clicked.connect(dlg.reject)
        btns.addStretch(1)
        btns.addWidget(btn_ok)
        btns.addWidget(btn_cancel)
        lay.addLayout(btns)

        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        target_rem = _to_float(sp_target.value())
        diff = round(target_rem - cur_rem, 4)
        if abs(diff) < 0.0001:
            return
        dt = self.in_date.text().strip() or str(date.today())
        note_txt = ed_note.text().strip()
        adj_note = f"تسوية جردية: {note_txt}" if note_txt else "تسوية جردية للرصيد الفعلي"

        if diff > 0:
            self.db.cur.execute(
                "UPDATE warehouse_items SET incoming_qty=? WHERE id=?",
                (round(_to_float(inc_f) + diff, 4), wid),
            )
            mtype = "وارد"
        else:
            self.db.cur.execute(
                "UPDATE warehouse_items SET consumed_qty=? WHERE id=?",
                (round(_to_float(cons_f) + abs(diff), 4), wid),
            )
            mtype = "مستهلك"

        self.db.cur.execute(
            "INSERT INTO warehouse_movements (item_name, move_type, qty, move_date, ref_order_no, category, notes) "
            "VALUES (?,?,?,?,?,?,?)",
            (target_nm, mtype, abs(diff), dt, "جرد", str(cat_s or "shared"), adj_note),
        )
        self.db.conn.commit()
        self._reload()
        self._open_quick_incoming(target_nm)

    def _delete_current_card(self) -> None:
        raw_nm = self.in_name.currentText().strip()
        kind = str(self.in_kind.currentData() or "shared")
        target_nm = self._find_incoming_item_match(raw_nm, kind)
        if not target_nm:
            return

        bom_cnt = self.db.cur.execute(
            "SELECT COUNT(*) FROM bom_rules WHERE item_name=?", (target_nm,)
        ).fetchone()[0]
        ven_l = extract_veneer_color_name(target_nm).lower()
        edg_l = extract_edge_band_name(target_nm).lower()
        nm_l = target_nm.strip().lower()
        linked_names: list[str] = []
        for onm, _u, _m, _c, _k, dv, de in (
            (k, *v) for k, v in self._item_meta.items() if k != target_nm
        ):
            if (dv and dv.strip().lower() in (nm_l, ven_l)) or (
                de and de.strip().lower() in (nm_l, edg_l)
            ):
                linked_names.append(onm)

        warn_lines = []
        if bom_cnt > 0:
            warn_lines.append(f"- مرتبطة بـ {bom_cnt} قاعدة في تركيبة المواد")
        if linked_names:
            warn_lines.append(f"- مرتبطة بأصناف أخرى ({'، '.join(linked_names[:3])})")
        warn_txt = ("\n\n⚠️ تنبيه ارتباط:\n" + "\n".join(warn_lines)) if warn_lines else ""

        if (
            QMessageBox.question(
                self,
                "حذف بطاقة المادة",
                f"هل تريد حذف بطاقة «{target_nm}» بالكامل من المخزن؟{warn_txt}",
            )
            == QMessageBox.StandardButton.Yes
        ):
            self.db.cur.execute("DELETE FROM warehouse_items WHERE name=?", (target_nm,))
            self.db.conn.commit()
            self._reset_incoming_card()
            self._reload()

    def _refresh_incoming_remaining_bar(self) -> None:
        raw_nm = self.in_name.currentText().strip()
        kind = str(self.in_kind.currentData() or "shared")
        matched_nm = self._find_incoming_item_match(raw_nm, kind)
        has_match = bool(matched_nm)
        self.btn_rename_card.setEnabled(has_match)
        self.btn_adjust_stock.setEnabled(has_match)
        self.btn_delete_card.setEnabled(has_match)
        qty_add = _to_float(self.in_qty.value())
        unit_txt = self.in_unit.currentText().strip() or "قطعة"
        if matched_nm:
            self.lbl_card_status.setText(f"إدارة بطاقة المادة: بطاقة مسجلة ({matched_nm})")
            row = next((r for r in self._raw_items_cache if r[0] == matched_nm), None)
            inc_f = _to_float(row[4]) if row else 0.0
            cons_f = _to_float(row[5]) if row else 0.0
            rem = _to_float(row[6]) if row else 0.0
            u_s = row[3] if row else unit_txt
            approx = row[7] if row else "—"
            proj = rem + qty_add
            if rem <= 0:
                self.in_rem_box.setStyleSheet("background:#FFF1F2; border:1px solid #FECDD3; border-radius:6px;")
                self.lbl_in_remaining.setStyleSheet("border:none; background:transparent; color:#9F1239; font-weight:700; font-size:13px;")
            else:
                self.in_rem_box.setStyleSheet("background:#F0FDFA; border:1px solid #99F6E4; border-radius:6px;")
                self.lbl_in_remaining.setStyleSheet("border:none; background:transparent; color:#134E4A; font-weight:700; font-size:13px;")
            extra_proj = f"   ·   المتوقع بعد الإضافة: {proj:g} {u_s}" if qty_add > 0 else ""
            code_s = self._item_codes.get(matched_nm, "")
            lm = self._latest_movements.get(matched_nm)
            sub_parts = [f"إجمالي الوارد: {inc_f:g}", f"إجمالي المستهلك: {cons_f:g}"]
            if code_s:
                sub_parts.append(f"كود: {code_s}")
            if lm:
                sub_parts.append(f"آخر حركة: {lm[0]} ({lm[1]} · {lm[2]:g})")
            self.lbl_in_remaining.setText(
                f"المتبقي الحالي ({matched_nm}): {rem:g} {u_s}{extra_proj}   ·   يكفي تقريباً: {approx}\n"
                + "   |   ".join(sub_parts)
            )
            if qty_add <= 0:
                self.btn_add_in.setText("حفظ تعديلات البطاقة (الكود والصورة والربط)")
            else:
                self.btn_add_in.setText("إضافة للمخزن (تزويد وارد)")
        elif raw_nm:
            self.lbl_card_status.setText("إدارة بطاقة المادة: بطاقة جديدة (سيتم إنشاؤها)")
            target_nm = self._format_name_for_kind(raw_nm, kind)
            self.in_rem_box.setStyleSheet("background:#F8FAFC; border:1px solid #CBD5E1; border-radius:6px;")
            self.lbl_in_remaining.setStyleSheet("border:none; background:transparent; color:#334155; font-weight:700; font-size:13px;")
            self.lbl_in_remaining.setText(
                f"بطاقة جديدة ({target_nm}): سيتم إنشاؤها برصيد مبدئي {qty_add:g} {unit_txt}"
            )
            self.btn_add_in.setText("إضافة للمخزن (تزويد وارد)")
        else:
            self.lbl_card_status.setText("إدارة بطاقة المادة: إدخال جديد / اختر مادة لتعديلها")
            self.in_rem_box.setStyleSheet("background:#F8FAFC; border:1px solid #E2E8F0; border-radius:6px;")
            self.lbl_in_remaining.setStyleSheet("border:none; background:transparent; color:#64748B; font-weight:600; font-size:13px;")
            self.lbl_in_remaining.setText("اختر مادة أو اكتب اسمها لعرض الكمية المتبقية لها هنا مباشرة.")
            self.btn_add_in.setText("إضافة للمخزن (تزويد وارد)")

    def _on_link_text_changed(self, link_type: str) -> None:
        if link_type == "veneer":
            self._dismissed_ven_link = ""
        else:
            self._dismissed_edge_link = ""
        self._refresh_link_notices()

    def _dismiss_linked_prompt(self, link_type: str) -> None:
        if link_type == "veneer":
            self._dismissed_ven_link = self.in_default_veneer.currentText().strip()
        else:
            self._dismissed_edge_link = self.in_default_edge.currentText().strip()
        self._refresh_link_notices()

    def _refresh_link_notices(self) -> None:
        kind = str(self.in_kind.currentData() or "shared")
        is_face = kind in ("face_large", "face_small")
        show_edge = is_face or kind == "veneer"

        # Veneer link box
        ven_txt = self.in_default_veneer.currentText().strip() if is_face else ""
        if ven_txt:
            found_v = self.db.find_veneer_item_by_color(ven_txt)
            if found_v:
                v_nm = found_v[0]
                v_row = next((r for r in self._raw_items_cache if r[0] == v_nm), None)
                v_rem = _to_float(v_row[6]) if v_row else 0.0
                v_u = v_row[3] if v_row else "m2"
                self.ven_link_box.setStyleSheet("background:#F0F9FF; border:1px solid #BAE6FD; border-radius:6px;")
                self.lbl_ven_link_status.setStyleSheet("border:none; background:transparent; color:#075985; font-weight:700; font-size:12px;")
                self.lbl_ven_link_status.setText(f"✅ بطاقة {v_nm} موجودة — المتبقي: {v_rem:g} {v_u}")
                self.ven_quick_qty.setVisible(True)
                self.btn_ven_quick_add.setVisible(True)
                self.btn_ven_create_yes.setVisible(False)
                self.btn_ven_create_no.setVisible(False)
                self.ven_link_box.setVisible(True)
            elif ven_txt != self._dismissed_ven_link:
                fmt_v = format_veneer_item_name(ven_txt)
                self.ven_link_box.setStyleSheet("background:#FFFBEB; border:1px solid #FDE68A; border-radius:6px;")
                self.lbl_ven_link_status.setStyleSheet("border:none; background:transparent; color:#92400E; font-weight:700; font-size:12px;")
                self.lbl_ven_link_status.setText(f"⚠️ بطاقة «{fmt_v}» غير موجودة — إضافة بطاقة المادة؟")
                self.ven_quick_qty.setVisible(False)
                self.btn_ven_quick_add.setVisible(False)
                self.btn_ven_create_yes.setVisible(True)
                self.btn_ven_create_no.setVisible(True)
                self.ven_link_box.setVisible(True)
            else:
                self.ven_link_box.setVisible(False)
        else:
            self.ven_link_box.setVisible(False)

        # Edge band link box
        edge_txt = self.in_default_edge.currentText().strip() if show_edge else ""
        if edge_txt:
            found_e = self.db.find_edge_band_item(edge_txt)
            if found_e:
                e_row = next((r for r in self._raw_items_cache if r[0] == found_e), None)
                e_rem = _to_float(e_row[6]) if e_row else 0.0
                e_u = e_row[3] if e_row else "m"
                self.edge_link_box.setStyleSheet("background:#F0FDFA; border:1px solid #99F6E4; border-radius:6px;")
                self.lbl_edge_link_status.setStyleSheet("border:none; background:transparent; color:#115E59; font-weight:700; font-size:12px;")
                self.lbl_edge_link_status.setText(f"✅ بطاقة {found_e} موجودة — المتبقي: {e_rem:g} {e_u}")
                self.edge_quick_qty.setVisible(True)
                self.btn_edge_quick_add.setVisible(True)
                self.btn_edge_create_yes.setVisible(False)
                self.btn_edge_create_no.setVisible(False)
                self.edge_link_box.setVisible(True)
            elif edge_txt != self._dismissed_edge_link:
                fmt_e = format_edge_band_item_name(edge_txt)
                self.edge_link_box.setStyleSheet("background:#FFFBEB; border:1px solid #FDE68A; border-radius:6px;")
                self.lbl_edge_link_status.setStyleSheet("border:none; background:transparent; color:#92400E; font-weight:700; font-size:12px;")
                self.lbl_edge_link_status.setText(f"⚠️ بطاقة «{fmt_e}» غير موجودة — إضافة بطاقة المادة؟")
                self.edge_quick_qty.setVisible(False)
                self.btn_edge_quick_add.setVisible(False)
                self.btn_edge_create_yes.setVisible(True)
                self.btn_edge_create_no.setVisible(True)
                self.edge_link_box.setVisible(True)
            else:
                self.edge_link_box.setVisible(False)
        else:
            self.edge_link_box.setVisible(False)

    def _create_linked_card(self, link_type: str) -> None:
        if link_type == "veneer":
            raw = self.in_default_veneer.currentText().strip()
            if not raw:
                return
            nm, unit, min_a, cat, ikind = format_veneer_item_name(raw), "m2", 30.0, "cnc", "veneer"
        else:
            raw = self.in_default_edge.currentText().strip()
            if not raw:
                return
            nm, unit, min_a, cat, ikind = format_edge_band_item_name(raw), "m", 70.0, "shared", "edge_band"

        self.db.cur.execute(
            "INSERT OR IGNORE INTO warehouse_items (name, unit, incoming_qty, consumed_qty, min_alert, category, item_kind, notes) "
            "VALUES (?,?,0,0,?,?,?,?)",
            (nm, unit, min_a, cat, ikind, "إنشاء بطاقة تلقائي من نافذة الربط"),
        )
        self.db.conn.commit()
        self._reload()

    def _quick_topup_linked_card(self, link_type: str) -> None:
        if link_type == "veneer":
            qty = _to_float(self.ven_quick_qty.value())
            found = self.db.find_veneer_item_by_color(self.in_default_veneer.currentText().strip())
            if not found or qty <= 0:
                return
            nm, cat = found[0], "cnc"
            self.ven_quick_qty.setValue(0)
        else:
            qty = _to_float(self.edge_quick_qty.value())
            found_e = self.db.find_edge_band_item(self.in_default_edge.currentText().strip())
            if not found_e or qty <= 0:
                return
            nm, cat = found_e, "shared"
            self.edge_quick_qty.setValue(0)

        dt = self.in_date.text().strip() or str(date.today())
        self.db.cur.execute(
            "UPDATE warehouse_items SET incoming_qty = incoming_qty + ? WHERE name=?",
            (qty, nm),
        )
        self.db.cur.execute(
            "INSERT INTO warehouse_movements (item_name, move_type, qty, move_date, ref_order_no, category, notes) "
            "VALUES (?,?,?,?,?,?,?)",
            (nm, "وارد", qty, dt, "", cat, "تزويد سريع من صفحة الربط"),
        )
        self.db.conn.commit()
        self._reload()

    @staticmethod
    def _fmt_cap_display(kind: str, nm: str, caps: dict[str, int], rem: float) -> str:
        if not caps:
            return "—"
        if rem <= 0:
            return "0 باب"
        if kind == "face_large":
            return f"≈ {caps.get('large', 0)} باب"
        if kind == "face_small":
            return f"≈ {caps.get('small', 0)} باب"
        return f"≤215: {caps.get('small', 0)} | 216–233: {caps.get('large', 0)}"

    @staticmethod
    def _kind_sec_info(kind: str) -> tuple[str, QColor, int]:
        if kind == "shared":
            return "مادة أساسية", QColor("#334155"), 0
        if kind == "mdf":
            return "لوح MDF", QColor("#334155"), 1
        if kind == "veneer":
            return "قشرة خارجية", QColor("#0369A1"), 2
        if kind == "edge_band":
            return "شريط حافة", QColor("#4338CA"), 3
        if kind == "face_large":
            return "وجه 91×235", QColor("#B45309"), 4
        if kind == "face_small":
            return "وجه 91×215", QColor("#047857"), 5
        return "أخرى", QColor("#475569"), 9

    def _reload_movements(self) -> None:
        flt = str(self.mov_filter_cb.currentData() or "all")
        self.db.cur.execute(
            "SELECT move_date, item_name, COALESCE(category, ''), move_type, qty, ref_order_no, notes "
            "FROM warehouse_movements ORDER BY id DESC"
        )
        mrows = self.db.cur.fetchall()
        filtered = []
        for row in mrows:
            dt, nm, mcat, mt, qty, ref_no, notes = row
            cat = str(mcat or "").strip()
            if cat not in ("cnc", "imported", "shared"):
                meta = self._item_meta.get(str(nm))
                cat = meta[2] if meta else "shared"
            if flt == "all" or cat == flt:
                filtered.append((dt, nm, category_label(cat), mt, qty, ref_no, notes))

        self.mov_table.setRowCount(len(filtered))
        for r_idx, row in enumerate(filtered):
            for c_idx, val in enumerate(row):
                it = QTableWidgetItem(str(val or "-"))
                if c_idx in (2, 3, 4):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.mov_table.setItem(r_idx, c_idx, it)

    def _render_balance_table(self) -> None:
        q = self.bal_search.text().strip().lower()
        rows: list[tuple] = []
        for rec in self._cached_rows:
            nm_s, kind, link_txt, u_s, inc_f, cons_f, rem, approx_txt, min_f, st_txt, st_col, is_crit = rec
            if self._balance_filter == "shared" and kind not in ("shared", "mdf"):
                continue
            if self._balance_filter == "veneer" and kind != "veneer":
                continue
            if self._balance_filter == "edge_band" and kind != "edge_band":
                continue
            if self._balance_filter == "face_large" and kind != "face_large":
                continue
            if self._balance_filter == "face_small" and kind != "face_small":
                continue
            if self._balance_filter == "critical" and not is_crit:
                continue
            if q and q not in f"{nm_s} {self._item_codes.get(nm_s, '')} {link_txt} {u_s}".lower():
                continue
            rows.append(rec)

        self.inv_table.setRowCount(len(rows))
        for r_idx, (nm_s, kind, link_txt, u_s, inc_f, cons_f, rem, approx_txt, min_f, st_txt, st_col, is_crit) in enumerate(rows):
            sec_lbl, sec_col, _ = self._kind_sec_info(kind)
            vals = [
                sec_lbl,
                nm_s,
                link_txt,
                u_s,
                f"{inc_f:g}",
                f"{cons_f:g}",
                f"{rem:g}",
                approx_txt,
                f"{min_f:g}",
                st_txt,
            ]
            row_bg = QColor("#FFF1F2") if is_crit else QColor("#FFFFFF")
            for c_idx, val in enumerate(vals):
                it = QTableWidgetItem(str(val))
                it.setBackground(row_bg)
                if c_idx == 1 and self._item_codes.get(nm_s):
                    it.setToolTip(f"كود المادة: {self._item_codes[nm_s]}")
                if c_idx in (0, 3, 4, 5, 6, 7, 8, 9):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if c_idx == 0:
                    it.setForeground(sec_col)
                elif c_idx == 6 and rem <= 0 and (inc_f > 0 or cons_f > 0):
                    it.setForeground(QColor("#BE123C"))
                elif c_idx == 7:
                    it.setForeground(QColor("#0F766E"))
                elif c_idx == 9:
                    it.setForeground(st_col)
                self.inv_table.setItem(r_idx, c_idx, it)

            btn_topup = QPushButton("+ وارد")
            btn_topup.setStyleSheet(
                "background:#F0FDFA; color:#0F766E; border:1px solid #99F6E4; border-radius:4px; padding:2px 6px; font-weight:700; font-size:11px;"
            )
            btn_topup.clicked.connect(lambda _=False, target=nm_s: self._open_quick_incoming(target))
            self.inv_table.setCellWidget(r_idx, 10, btn_topup)

    def _reload(self) -> None:
        self.db.cur.execute(
            "SELECT name, unit, incoming_qty, consumed_qty, min_alert, COALESCE(category, ''), "
            "COALESCE(item_kind, ''), COALESCE(default_veneer, ''), COALESCE(default_edge_band, ''), "
            "COALESCE(image_path, ''), COALESCE(item_code, '') "
            "FROM warehouse_items ORDER BY name"
        )
        items = self.db.cur.fetchall()
        bom_rows = self.db.get_bom_rules()

        cur_in = self.in_name.currentText()
        cur_dven = self.in_default_veneer.currentText()
        cur_dedge = self.in_default_edge.currentText()
        self.in_name.blockSignals(True)
        self.in_default_veneer.blockSignals(True)
        self.in_default_edge.blockSignals(True)
        self.in_name.clear()
        self.in_default_veneer.clear()
        self.in_default_edge.clear()
        self.out_item.clear()
        self.cnc_bom_item.clear()
        self.imp_bom_item.clear()
        self._item_meta = {}
        self._item_images = {}
        self._item_codes = {}
        self._latest_movements = {}
        for mv_nm, mv_dt, mv_tp, mv_qty in self.db.cur.execute(
            "SELECT item_name, move_date, move_type, qty FROM warehouse_movements ORDER BY id DESC"
        ).fetchall():
            k_mv = str(mv_nm or "")
            if k_mv and k_mv not in self._latest_movements:
                self._latest_movements[k_mv] = (str(mv_dt or ""), str(mv_tp or ""), _to_float(mv_qty))

        for c in self.db.get_veneer_color_options():
            self.in_default_veneer.addItem(c)
        if cur_dven:
            self.in_default_veneer.setCurrentText(cur_dven)

        for eb in self.db.get_edge_band_options():
            self.in_default_edge.addItem(eb)
        if cur_dedge:
            self.in_default_edge.setCurrentText(cur_dedge)
        self.in_default_veneer.blockSignals(False)
        self.in_default_edge.blockSignals(False)

        summary_caps, item_door_caps, _item_bottlenecks, cap_meta = self.db.get_approx_doors_capacity(0.0, 0.0)

        low_items: list[tuple[str, float, str]] = []
        counts = {"all": 0, "shared": 0, "veneer": 0, "edge_band": 0, "face_large": 0, "face_small": 0, "critical": 0}
        cached: list[tuple] = []

        for nm, unit, inc, cons, min_a, db_cat, db_kind, dven, dedge, img_p, code_v in items:
            nm_s = str(nm)
            u_s = str(unit or "قطعة")
            inc_f, cons_f, min_f = _to_float(inc), _to_float(cons), _to_float(min_a)
            kind = resolve_item_kind(nm_s, str(db_cat or ""), str(db_kind or ""))
            cat = self.db.resolve_item_category(nm_s, str(db_cat or ""), bom_rows, kind)
            dven_s = str(dven or "")
            dedge_s = str(dedge or "")
            code_s = str(code_v or "").strip()
            self._item_meta[nm_s] = (u_s, min_f, cat, kind, dven_s, dedge_s)
            self._item_images[nm_s] = str(img_p or "")
            self._item_codes[nm_s] = code_s
            self.in_name.addItem(nm_s)
            self.out_item.addItem(nm_s)
            if cat in ("cnc", "shared") or kind in ("mdf", "veneer", "edge_band", "shared"):
                self.cnc_bom_item.addItem(nm_s)
            if cat in ("imported", "shared") or kind in ("face_small", "face_large", "edge_band", "shared"):
                self.imp_bom_item.addItem(nm_s)

            rem = inc_f - cons_f
            has_activity = inc_f > 0 or cons_f > 0
            is_neg = rem < 0
            is_empty = has_activity and rem <= 0
            is_low = has_activity and min_f > 0 and rem <= min_f
            is_crit = is_neg or is_empty or is_low
            if is_crit:
                low_items.append((nm_s, rem, u_s))
                counts["critical"] += 1

            counts["all"] += 1
            if kind in ("shared", "mdf"):
                counts["shared"] += 1
            elif kind in counts:
                counts[kind] += 1

            if is_neg or is_empty:
                st_txt, st_col = "نفذ المخزون!", QColor("#BE123C")
            elif is_low:
                st_txt, st_col = "حد حرج ⚠️", QColor("#B45309")
            elif not has_activity:
                st_txt, st_col = "بانتظار الإدخال", QColor("#64748B")
            else:
                st_txt, st_col = "متوفر ✅", QColor("#047857")

            link_parts: list[str] = []
            if code_s:
                link_parts.append(f"كود: {code_s}")
            if dven_s:
                link_parts.append(f"قشرة: {dven_s}")
            if dedge_s:
                link_parts.append(f"شريط: {dedge_s}")
            link_txt = " · ".join(link_parts) if link_parts else "—"

            approx_txt = self._fmt_cap_display(kind, nm_s, item_door_caps.get(nm_s, {}), rem)
            cached.append((nm_s, kind, link_txt, u_s, inc_f, cons_f, rem, approx_txt, min_f, st_txt, st_col, is_crit))

        cached.sort(key=lambda r: (self._kind_sec_info(r[1])[2], r[0]))
        self._cached_rows = cached
        self._raw_items_cache = cached

        # Populate Preview dropdowns while keeping previous selection
        prev_v = str(self.pv_veneer_cb.currentData() or "all")
        prev_f = str(self.pv_face_cb.currentData() or "all")
        prev_o = str(self.pv_other_cb.currentData() or "all")
        for cb in (self.pv_veneer_cb, self.pv_face_cb, self.pv_other_cb):
            cb.blockSignals(True)
            cb.clear()
        self.pv_veneer_cb.addItem("كل القشرات المتوفرة", "all")
        self.pv_face_cb.addItem("كل الأوجه الجاهزة", "all")
        self.pv_other_cb.addItem("تلقائي (جميع المواد المشتركة)", "all")
        for nm_s, kind, _link, u_s, _inc, _cons, rem, *_rest in cached:
            if kind == "veneer":
                self.pv_veneer_cb.addItem(f"{nm_s} ({rem:g} {u_s})", nm_s)
            elif kind in ("face_small", "face_large"):
                self.pv_face_cb.addItem(f"{nm_s} ({rem:g} {u_s})", nm_s)
            else:
                self.pv_other_cb.addItem(f"{nm_s} ({rem:g} {u_s})", nm_s)
        for cb, val in ((self.pv_veneer_cb, prev_v), (self.pv_face_cb, prev_f), (self.pv_other_cb, prev_o)):
            idx = cb.findData(val)
            cb.setCurrentIndex(idx if idx >= 0 else 0)
            cb.blockSignals(False)

        lbl_base = {
            "all": "الكل",
            "shared": "أساسية و MDF",
            "veneer": "القشرات",
            "edge_band": "أشرطة الحافة",
            "face_large": "أوجه 91×235",
            "face_small": "أوجه 91×215",
            "critical": "نواقص وحرجة",
        }
        for fk, fb in self.bal_filter_btns.items():
            fb.setText(f"{lbl_base[fk]} ({counts.get(fk, 0)})")
        self.tabs.setTabText(0, f"1) رصيد المخزن ({counts['all']})")

        self._render_balance_table()
        self._update_preview_tab()

        if cur_in:
            self.in_name.setCurrentText(cur_in)
        self.in_name.blockSignals(False)
        self._refresh_incoming_remaining_bar()
        self._refresh_link_notices()

        self._reload_movements()

        cnc_rules = [r for r in bom_rows if str(r[1]) == "cnc"]
        imp_rules = [r for r in bom_rows if str(r[1]) == "imported"]

        self.bom_cnc_table.setRowCount(len(cnc_rules))
        for r_idx, (bid, _, bracket, nm, unit, q_per) in enumerate(cnc_rules):
            br_lbl = "≤ 215" if bracket == "small" else "216–233"
            for c_idx, val in enumerate([bid, br_lbl, nm, unit, f"{_to_float(q_per):g}"]):
                it = QTableWidgetItem(str(val))
                if c_idx in (3, 4):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.bom_cnc_table.setItem(r_idx, c_idx, it)

        self.bom_imp_table.setRowCount(len(imp_rules))
        for r_idx, (bid, _, bracket, nm, unit, q_per) in enumerate(imp_rules):
            br_lbl = "91×215" if bracket == "small" else "91×235"
            for c_idx, val in enumerate([bid, br_lbl, nm, unit, f"{_to_float(q_per):g}"]):
                it = QTableWidgetItem(str(val))
                if c_idx in (3, 4):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.bom_imp_table.setItem(r_idx, c_idx, it)

        raw_prim = cap_meta.get("raw_primary", {})
        cnc_defs = cap_meta.get("cnc_deficits", [])
        imp_defs = cap_meta.get("imp_deficits", [])
        for lbl_w, title_s, cap_k, defs in (
            (self.lbl_cap_cnc_s, "CNC ناصي (≤ 215)", "cnc_small", cnc_defs),
            (self.lbl_cap_cnc_l, "CNC عالي (216–233)", "cnc_large", cnc_defs),
            (self.lbl_cap_imp_s, "أوجه جاهزة ناصية (91×215)", "imported_small", imp_defs),
            (self.lbl_cap_imp_l, "أوجه جاهزة عالية (91×235)", "imported_large", imp_defs),
        ):
            sc = summary_caps[cap_k]
            rc = raw_prim.get(cap_k, sc)
            if sc == 0 and rc > 0 and defs:
                lbl_w.setText(f"{title_s}:\n{rc} باب (ناقص: {' و'.join(defs)})")
            else:
                lbl_w.setText(f"{title_s}:\n{sc} باب")

        if low_items:
            self.crit_bar.setVisible(True)
            txt = " · ".join(f"{nm} ({rem:g} {u})" for nm, rem, u in low_items[:5])
            if len(low_items) > 5:
                txt += f" · +{len(low_items) - 5} أخرى"
            self.lbl_crit_banner.setText(f"⚠️ تنبيه مخزن حرج ({len(low_items)} مادة): {txt}")
        else:
            self.crit_bar.setVisible(False)

    def _add_incoming(self) -> None:
        raw_nm = self.in_name.currentText().strip()
        qty = self.in_qty.value()
        kind = str(self.in_kind.currentData() or "shared")
        matched_existing = self._find_incoming_item_match(raw_nm, kind)
        if not raw_nm:
            QMessageBox.warning(self, "تنبيه", "أدخل اسم المادة أولاً")
            return
        if qty <= 0 and not matched_existing:
            QMessageBox.warning(self, "تنبيه", "أدخل كمية أكبر من صفر للمادة الجديدة")
            return

        if kind == "veneer":
            nm = format_veneer_item_name(raw_nm)
            cat = "cnc"
        elif kind == "edge_band":
            nm = format_edge_band_item_name(raw_nm)
            cat = "shared"
        elif kind == "face_large":
            nm = format_face_item_name(raw_nm, "large")
            cat = "imported"
        elif kind == "face_small":
            nm = format_face_item_name(raw_nm, "small")
            cat = "imported"
        elif kind == "mdf":
            nm = raw_nm
            cat = "cnc"
        else:
            nm = raw_nm
            cat = "shared"

        default_veneer = (
            self.in_default_veneer.currentText().strip()
            if kind in ("face_large", "face_small")
            else ""
        )
        default_edge = (
            self.in_default_edge.currentText().strip()
            if kind in ("veneer", "face_large", "face_small")
            else ""
        )
        default_unit = "m2" if kind == "veneer" else ("m" if kind == "edge_band" else "قطعة")
        unit = self.in_unit.currentText().strip() or default_unit
        min_a = self.in_min.value()
        dt = self.in_date.text().strip() or str(date.today())
        item_code = self.in_item_code.text().strip()
        notes = self.in_notes.text().strip()
        save_img = (
            self.in_image_path
            if kind in ("veneer", "edge_band", "face_large", "face_small")
            else ""
        )

        ex = self.db.cur.execute(
            "SELECT id, incoming_qty, min_alert, COALESCE(default_veneer,''), COALESCE(default_edge_band,''), COALESCE(image_path,'') FROM warehouse_items WHERE name=?",
            (nm,),
        ).fetchone()
        if ex:
            new_min = min_a if min_a > 0 else _to_float(ex[2])
            new_dven = default_veneer if default_veneer else str(ex[3] or "")
            new_dedge = default_edge if default_edge else str(ex[4] or "")
            self.db.cur.execute(
                "UPDATE warehouse_items SET unit=?, incoming_qty=?, min_alert=?, category=?, item_kind=?, default_veneer=?, default_edge_band=?, image_path=?, item_code=? WHERE id=?",
                (unit, _to_float(ex[1]) + max(0.0, qty), new_min, cat, kind, new_dven, new_dedge, save_img, item_code, ex[0]),
            )
        else:
            self.db.cur.execute(
                "INSERT INTO warehouse_items (name, unit, incoming_qty, consumed_qty, min_alert, category, item_kind, default_veneer, default_edge_band, image_path, item_code, notes) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                (nm, unit, max(0.0, qty), 0.0, min_a, cat, kind, default_veneer, default_edge, save_img, item_code, notes),
            )
        if qty > 0:
            self.db.cur.execute(
                "INSERT INTO warehouse_movements (item_name, move_type, qty, move_date, ref_order_no, category, notes) "
                "VALUES (?,?,?,?,?,?,?)",
                (nm, "وارد", qty, dt, "", cat, notes),
            )
        self.db.conn.commit()
        self.in_qty.setValue(0)
        self.in_item_code.clear()
        self.in_notes.clear()
        self.in_default_veneer.setCurrentText("")
        self.in_default_edge.setCurrentText("")
        self._set_mat_image_preview("")
        self._reload()
        self.tabs.setCurrentIndex(0)

    def _add_consumed(self) -> None:
        nm = self.out_item.currentText().strip()
        qty = self.out_qty.value()
        if not nm or qty <= 0:
            QMessageBox.warning(self, "تنبيه", "اختر المادة وأدخل الكمية المستهلكة")
            return
        dt = self.out_date.text().strip() or str(date.today())
        ord_no = self.out_order.text().strip()
        notes = self.out_notes.text().strip()
        meta = self._item_meta.get(nm)
        cat = meta[2] if meta else "shared"
        ex = self.db.cur.execute("SELECT id, consumed_qty FROM warehouse_items WHERE name=?", (nm,)).fetchone()
        if ex:
            self.db.cur.execute(
                "UPDATE warehouse_items SET consumed_qty=? WHERE id=?",
                (_to_float(ex[1]) + qty, ex[0]),
            )
        self.db.cur.execute(
            "INSERT INTO warehouse_movements (item_name, move_type, qty, move_date, ref_order_no, category, notes) "
            "VALUES (?,?,?,?,?,?,?)",
            (nm, "مستهلك", qty, dt, ord_no, cat, notes),
        )
        self.db.conn.commit()
        self.out_qty.setValue(0)
        self.out_notes.clear()
        self._reload()

    def _save_bom_rule(self, dtype: str) -> None:
        if dtype == "cnc":
            bracket = str(self.cnc_bom_bracket.currentData())
            nm = self.cnc_bom_item.currentText().strip()
            unit = self.cnc_bom_unit.currentText().strip() or "قطعة"
            q_per = self.cnc_bom_qty.value()
            qty_box = self.cnc_bom_qty
        else:
            bracket = str(self.imp_bom_bracket.currentData())
            nm = self.imp_bom_item.currentText().strip()
            unit = self.imp_bom_unit.currentText().strip() or "قطعة"
            q_per = self.imp_bom_qty.value()
            qty_box = self.imp_bom_qty

        if not nm or q_per <= 0:
            QMessageBox.warning(self, "تنبيه", "اختر المادة وأدخل الكمية للباب الواحد")
            return
        ex = self.db.cur.execute(
            "SELECT id FROM bom_rules WHERE door_type=? AND size_bracket=? AND item_name=?",
            (dtype, bracket, nm),
        ).fetchone()
        if ex:
            self.db.cur.execute(
                "UPDATE bom_rules SET unit=?, qty_per_door=? WHERE id=?",
                (unit, q_per, ex[0]),
            )
        else:
            self.db.cur.execute(
                "INSERT INTO bom_rules (door_type, size_bracket, item_name, unit, qty_per_door) VALUES (?,?,?,?,?)",
                (dtype, bracket, nm, unit, q_per),
            )
        existing_wh = self.db.cur.execute(
            "SELECT id, COALESCE(category, '') FROM warehouse_items WHERE name=?", (nm,)
        ).fetchone()
        if existing_wh:
            cur_cat = str(existing_wh[1] or "").strip()
            if cur_cat in ("cnc", "imported") and cur_cat != dtype:
                self.db.cur.execute(
                    "UPDATE warehouse_items SET category='shared' WHERE id=?", (existing_wh[0],)
                )
        else:
            ikind = resolve_item_kind(nm, dtype)
            self.db.cur.execute(
                "INSERT INTO warehouse_items (name, unit, incoming_qty, consumed_qty, min_alert, category, item_kind, notes) "
                "VALUES (?,?,0,0,0,?,?,?)",
                (nm, unit, dtype, ikind, "مضاف من التركيبة"),
            )
        self.db.conn.commit()
        qty_box.setValue(0)
        self._reload()

    def _delete_bom_rule(self, tbl: QTableWidget) -> None:
        r = tbl.currentRow()
        if r < 0:
            return
        bid_it = tbl.item(r, 0)
        if not bid_it:
            return
        self.db.cur.execute("DELETE FROM bom_rules WHERE id=?", (_to_int(bid_it.text()),))
        self.db.conn.commit()
        self._reload()

    def _reset_defaults(self) -> None:
        if QMessageBox.question(self, "تهيئة التركيبة", "إضافة المواد القياسية واستعادة قواعد الخصم الافتراضية؟") == QMessageBox.StandardButton.Yes:
            self.db.reset_default_bom_rules()
            self._reload()

    def _delete_item(self) -> None:
        r = self.inv_table.currentRow()
        if r < 0:
            return
        it = self.inv_table.item(r, 1)
        if not it:
            return
        nm = it.text()
        if QMessageBox.question(self, "حذف", f"حذف المادة '{nm}' من المخزن؟") == QMessageBox.StandardButton.Yes:
            self.db.cur.execute("DELETE FROM warehouse_items WHERE name=?", (nm,))
            self.db.conn.commit()
            self._reload()


class ProductionStockDialog(QDialog):
    """الانتاج المخزني: النوع / القياس حسب النوع / اللون / الموديل للباب / العدد / من اي فاتورة"""
    def __init__(self, db, parent=None):
        super().__init__(parent)
        self.db = db
        self.setWindowTitle("الانتاج المخزني - الفائض")
        self.resize(820, 520)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        layout = QVBoxLayout(self)
        filt = QHBoxLayout()
        filt.addWidget(QLabel("فلتر النوع:"))
        self.cb_type = QComboBox()
        self.cb_type.addItems(["الكل", "باب", "جرجوبة", "كفرات"])
        self.cb_type.currentTextChanged.connect(self._reload)
        filt.addWidget(self.cb_type)
        filt.addWidget(QLabel("بحث (لون / موديل / فاتورة):"))
        self.inp_search = QLineEdit()
        self.inp_search.textChanged.connect(self._reload)
        filt.addWidget(self.inp_search)
        filt.addStretch(1)
        layout.addLayout(filt)
        self.table = QTableWidget(0, 8)
        self.table.setHorizontalHeaderLabels(["المعرف", "النوع", "القياس", "اللون", "الموديل", "العدد", "من فاتورة", "تاريخ الدخول"])
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setColumnHidden(0, True)
        layout.addWidget(self.table, 1)
        btns = QHBoxLayout()
        use_btn = QPushButton("استخدام لطلب جديد")
        use_btn.clicked.connect(self._use)
        edit_btn = QPushButton("تعديل - جرد")
        edit_btn.clicked.connect(self._edit)
        del_btn = QPushButton("مسح")
        del_btn.setObjectName("DeleteBtn")
        del_btn.clicked.connect(self._delete)
        close_btn = QPushButton("إغلاق")
        close_btn.clicked.connect(self.accept)
        btns.addWidget(use_btn)
        btns.addWidget(edit_btn)
        btns.addWidget(del_btn)
        btns.addStretch(1)
        btns.addWidget(close_btn)
        layout.addLayout(btns)
        self._reload()
    def _rows(self):
        rows = self.db.get_production_stock()
        typ = self.cb_type.currentText().strip()
        q = self.inp_search.text().strip()
        out = []
        for r in rows:
            if typ != "الكل" and str(r[1]) != typ:
                continue
            if q and q not in f"{r[3]} {r[4]} {r[6]} {r[2]}":
                continue
            out.append(r)
        return out
    def _reload(self):
        rows = self._rows()
        self.table.setRowCount(len(rows))
        for i, r in enumerate(rows):
            vals = [r[0], r[1], r[2], r[3], r[4] or "-", r[5], r[6], r[7]]
            for c, v in enumerate(vals):
                it = QTableWidgetItem(str(v))
                if c in (2, 5, 6):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(i, c, it)
    def _cur(self):
        row = self.table.currentRow()
        if row < 0:
            return None
        it = self.table.item(row, 0)
        return _to_int(it.text()) if it else None
    def _use(self):
        sid = self._cur()
        if not sid:
            return
        self.db.cur.execute("SELECT item_type FROM production_stock WHERE id=?", (sid,))
        _tr = self.db.cur.fetchone()
        _typ = str(_tr[0]) if _tr else "باب"
        ono, ok = QInputDialog.getText(self, "استخدام لطلب جديد", "رقم الطلب الجديد:")
        if not ok or not str(ono).strip():
            return
        qty, ok2 = QInputDialog.getInt(self, "العدد", "كم عدد تريد تستخدم؟", 1, 1, 999999, 1)
        if not ok2:
            return
        if self.db.use_production_stock(sid, qty, str(ono).strip()):
            _dq = qty if _typ == "باب" else 0
            _jq = qty if _typ == "جرجوبة" else 0
            _kq = qty if _typ == "كفرات" else 0
            self.db.cur.execute("INSERT INTO production_logs (order_no, prod_date, doors_qty, jargouba_qty, kafarat_qty, notes) VALUES (?,?,?,?,?,?)", (str(ono).strip(), str(date.today()), _dq, _jq, _kq, "من الانتاج المخزني"))
            self.db.conn.commit()
            QMessageBox.information(self, "تم", f"تم خصم {qty} من الانتاج المخزني للطلب {ono}")
            self._reload()
        else:
            QMessageBox.warning(self, "تنبيه", "العدد اكبر من الموجود بالمخزني")
    def _edit(self):
        sid = self._cur()
        if not sid:
            return
        qty, ok = QInputDialog.getInt(self, "تعديل - جرد", "العدد الصحيح بعد الجرد:", 0, 0, 999999, 1)
        if not ok:
            return
        reason, ok2 = QInputDialog.getText(self, "سبب التعديل", "سبب التعديل (مثال: كسر بالجرد):")
        if not ok2:
            return
        self.db.update_production_stock(sid, qty, str(reason))
        self._reload()
    def _delete(self):
        sid = self._cur()
        if not sid:
            return
        reason, ok = QInputDialog.getText(self, "مسح", "سبب المسح:")
        if not ok:
            return
        ans = QMessageBox.question(self, "مسح", "متأكد تمسح هذا السطر من الانتاج المخزني؟", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        if ans == QMessageBox.StandardButton.Yes:
            self.db.delete_production_stock(sid, str(reason))
            self._reload()

class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.db = LegacyDoorsDB()
        self.fields: dict[str, QWidget] = {}
        self.combos: dict[str, QComboBox] = {}
        self.current_status_filter = "all"
        self.current_image_path = ""
        self._last_auto_image_path = ""
        self.doors_received = 0
        self.jargouba_received = 0
        self.kafarat_received = 0
        self.visible_order_nos: list[str] = []

        self.setWindowTitle("برنامج ابواب - عطاء الوارث - بالدولار")
        self.resize(1460, 880)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        self.setStyleSheet(MODERN_QSS)

        self._build_ui()
        self.clear_form()
        self.refresh()
        self.check_alerts(show_popup=False)
        self.refresh_warehouse_badge()

        # دعم جسر addons.py إن وُجد
        try:
            import addons
            addons.load_addons(self, self.refresh)
        except Exception:
            pass

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        # Top Header Bar
        header = QFrame()
        header.setObjectName("HeaderBar")
        header.setFixedHeight(52)
        hl = QHBoxLayout(header)
        hl.setContentsMargins(20, 0, 20, 0)
        hl.setSpacing(14)

        brand = QLabel("عطاء الوارث · برنامج الأبواب ($)")
        brand.setObjectName("BrandTitle")
        hl.addWidget(brand)
        hl.addStretch(1)

        self.nav_warehouse_btn: Optional[QPushButton] = None
        self.nav_production_stock_btn: Optional[QPushButton] = None
        for txt, slot in [
            ("عرض الكل", self.clear_search),
            ("فحص التنبيهات", lambda: self.check_alerts(show_popup=True)),
            ("تعديل القوائم", self.open_options_editor),
            ("احصائيات", self.open_stats),
            ("المخزن", self.open_warehouse),
            ("الانتاج المخزني", self.open_production_stock),
        ]:
            b = QPushButton(txt)
            b.setObjectName("NavLink")
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(slot)
            if txt == "المخزن":
                self.nav_warehouse_btn = b
            if txt == "الانتاج المخزني":
                self.nav_production_stock_btn = b
            hl.addWidget(b)

        hl.addStretch(1)
        exp_btn = QPushButton("تصدير Excel")
        exp_btn.setObjectName("PrimaryBtn")
        exp_btn.clicked.connect(self.export_to_excel)
        hl.addWidget(exp_btn)
        root_layout.addWidget(header)

        # Toolbar
        toolbar = QFrame()
        toolbar.setObjectName("ToolBar")
        tl = QHBoxLayout(toolbar)
        tl.setContentsMargins(20, 8, 20, 8)
        tl.setSpacing(8)

        self.search_entry = QLineEdit()
        self.search_entry.setPlaceholderText("بحث بالعميل أو رقم الطلب أو الهاتف...")
        self.search_entry.setFixedWidth(210)
        self.search_entry.returnPressed.connect(self.search_invoice)
        self.search_entry.textChanged.connect(self.refresh)
        tl.addWidget(self.search_entry)

        self.month_entry = QLineEdit()
        self.month_entry.setPlaceholderText("الشهر (2026-12)")
        self.month_entry.setFixedWidth(105)
        self.month_entry.textChanged.connect(self.refresh)
        tl.addWidget(self.month_entry)

        self.year_entry = QLineEdit()
        self.year_entry.setPlaceholderText("السنة (2026)")
        self.year_entry.setFixedWidth(90)
        self.year_entry.textChanged.connect(self.refresh)
        tl.addWidget(self.year_entry)

        search_btn = QPushButton("بحث")
        search_btn.clicked.connect(self.search_invoice)
        tl.addWidget(search_btn)

        clr_btn = QPushButton("مسح البحث")
        clr_btn.clicked.connect(self.clear_search)
        tl.addWidget(clr_btn)

        tl.addSpacing(8)
        tl.addWidget(QLabel("القطع:"))
        self.chk_doors = QCheckBox("ابواب")
        self.chk_doors.setChecked(True)
        self.chk_doors.toggled.connect(self._toggle_item)
        tl.addWidget(self.chk_doors)

        self.chk_jargouba = QCheckBox("جرجوبة")
        self.chk_jargouba.setChecked(True)
        self.chk_jargouba.toggled.connect(self._toggle_item)
        tl.addWidget(self.chk_jargouba)

        self.chk_kafarat = QCheckBox("كفرات")
        self.chk_kafarat.setChecked(True)
        self.chk_kafarat.toggled.connect(self._toggle_item)
        tl.addWidget(self.chk_kafarat)

        tl.addStretch(1)

        imp_btn = QPushButton("استيراد Excel")
        imp_btn.clicked.connect(self.import_from_excel)
        tl.addWidget(imp_btn)

        pr_c = QPushButton("طباعة للعميل")
        pr_c.clicked.connect(lambda: self.show_invoice(mode="client"))
        tl.addWidget(pr_c)

        pr_p = QPushButton("طباعة للإنتاج")
        pr_p.clicked.connect(lambda: self.show_invoice(mode="production"))
        tl.addWidget(pr_p)

        root_layout.addWidget(toolbar)

        # Workspace Splitter
        ws = QWidget()
        wl = QHBoxLayout(ws)
        wl.setContentsMargins(16, 16, 16, 16)
        wl.setSpacing(16)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        # في RTL العنصر الأول يظهر على اليمين (تسجيل طلب جديد) والثاني على اليسار (قائمة الطلبات)
        splitter.addWidget(self._build_form_card())
        splitter.addWidget(self._build_table_card())
        splitter.setStretchFactor(0, 6)
        splitter.setStretchFactor(1, 4)
        splitter.setSizes([830, 570])

        wl.addWidget(splitter)
        root_layout.addWidget(ws, 1)

    def _build_table_card(self) -> QFrame:
        card = QFrame()
        card.setObjectName("Card")
        v = QVBoxLayout(card)
        v.setContentsMargins(12, 12, 12, 12)
        v.setSpacing(10)

        top = QHBoxLayout()
        top.setSpacing(6)
        self.filter_tabs: dict[str, QPushButton] = {}
        for k, label in [
            ("all", "الكل"),
            ("active", "قيد التصنيع"),
            ("overdue", "متأخر"),
            ("upcoming", "قريب"),
            ("completed", "تم الاستلام"),
            ("siraj_pending", "السراج"),
        ]:
            b = QPushButton(label)
            b.setObjectName("FilterTab")
            b.setProperty("active", k == "all")
            b.clicked.connect(lambda _=False, key=k: self.set_status_filter(key))
            self.filter_tabs[k] = b
            top.addWidget(b)

        top.addStretch(1)
        self.alert_banner = QPushButton("لا توجد تنبيهات - كلشي تمام")
        self.alert_banner.setObjectName("AlertBanner")
        self.alert_banner.setProperty("ok", True)
        self.alert_banner.clicked.connect(lambda: self.check_alerts(show_popup=True))
        top.addWidget(self.alert_banner)
        v.addLayout(top)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels([
            "رقم الطلب",
            "اسم العميل",
            "الابواب",
            "الجراجيب",
            "الكفرات",
        ])
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(40)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.table.setColumnWidth(0, 86)
        self.table.setColumnWidth(2, 78)
        self.table.setColumnWidth(3, 82)
        self.table.setColumnWidth(4, 78)
        self.table.cellClicked.connect(self.on_row_clicked)
        self.table.cellDoubleClicked.connect(self.on_row_double_clicked)
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.on_table_context_menu)
        v.addWidget(self.table, 1)

        self.table_footer_lbl = QLabel("انقر للتعديل · نقرتين للتفاصيل الكاملة · كليك يمين للاستلام أو الدفعات أو السراج")
        self.table_footer_lbl.setObjectName("StatLabel")
        v.addWidget(self.table_footer_lbl)
        return card

    def _build_form_card(self) -> QFrame:
        card = QFrame()
        card.setObjectName("Card")
        outer = QVBoxLayout(card)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        f_head = QFrame()
        f_head.setObjectName("FormHeader")
        fh = QHBoxLayout(f_head)
        fh.setContentsMargins(14, 10, 14, 10)
        self.form_title_lbl = QLabel("تسجيل طلب جديد")
        self.form_title_lbl.setStyleSheet("font-size: 16px; font-weight: 700; color: #0F172A;")
        fh.addWidget(self.form_title_lbl)
        fh.addStretch(1)
        new_btn = QPushButton("طلب جديد")
        new_btn.clicked.connect(self.clear_form)
        fh.addWidget(new_btn)
        outer.addWidget(f_head)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        body = QWidget()
        bl = QVBoxLayout(body)
        bl.setContentsMargins(14, 12, 14, 12)
        bl.setSpacing(12)

        # --- 01. بيانات العميل والطلب ---
        s1 = QLabel("01. بيانات العميل والطلب")
        s1.setObjectName("SectionTitle")
        bl.addWidget(s1)

        g1 = QGridLayout()
        g1.setSpacing(8)
        self._make_line("order_no")
        self._make_line("order_date", readonly=True)
        self._make_line("governorate")
        self._make_line("customer")
        self._make_line("phone")

        g1.addWidget(self._fl("رقم الطلب *"), 0, 0)
        g1.addWidget(self.fields["order_no"], 1, 0)
        g1.addWidget(self._fl("تاريخ الطلب"), 0, 1)
        g1.addWidget(self.fields["order_date"], 1, 1)
        g1.addWidget(self._fl("المحافظة"), 0, 2)
        g1.addWidget(self.fields["governorate"], 1, 2)
        g1.addWidget(self._fl("اسم العميل *"), 2, 0, 1, 2)
        g1.addWidget(self.fields["customer"], 3, 0, 1, 2)
        g1.addWidget(self._fl("رقم الهاتف"), 2, 2)
        g1.addWidget(self.fields["phone"], 3, 2)
        bl.addLayout(g1)
        bl.addWidget(self._divider())

        # --- 02. المواصفات والكميات والتسعير ($) ---
        s2 = QLabel("02. المواصفات والكميات والتسعير ($)")
        s2.setObjectName("SectionTitle")
        bl.addWidget(s2)

        self._suppress_wh_hooks = False

        g2s = QGridLayout()
        g2s.setSpacing(8)
        self._make_combo(
            "measure",
            editable=True,
            extra_items=["90×215", "90×233", "210×90", "220×90", "220×100", "200×80"],
        )
        self._make_combo("model")
        self._make_combo("color")
        g2s.addWidget(self._fl("القياس"), 0, 0)
        g2s.addWidget(self.fields["measure"], 1, 0)
        g2s.addWidget(self._fl("الموديل"), 0, 1)
        g2s.addWidget(self.fields["model"], 1, 1)
        g2s.addWidget(self._fl("اللون (القشرة)"), 0, 2)
        g2s.addWidget(self.fields["color"], 1, 2)
        bl.addLayout(g2s)

        self.lbl_wh_type_badge = QLabel("")
        self.lbl_wh_type_badge.setWordWrap(True)
        self.lbl_wh_type_badge.setStyleSheet(
            "background:#F0F9FF; border:1px solid #BAE6FD; border-radius:6px; padding:6px 10px; font-weight:700; color:#0369A1; font-size:13px;"
        )
        bl.addWidget(self.lbl_wh_type_badge)

        # Pricing Grid
        p_frame = QFrame()
        p_frame.setObjectName("PricingGrid")
        pg = QGridLayout(p_frame)
        pg.setContentsMargins(10, 8, 10, 8)
        pg.setSpacing(6)
        for idx, h in enumerate(["الصنف", "العدد", "السعر ($)", "الإجمالي ($)"]):
            hl = QLabel(h)
            hl.setObjectName("FieldLabel")
            pg.addWidget(hl, 0, idx)

        self._make_line("doors_count", calc_bind=True)
        self._make_line("price", calc_bind=True)
        self.lbl_doors_sub = QLabel("$0.00")

        self._make_line("jargouba_count", calc_bind=True)
        self._make_line("jargouba_price", calc_bind=True)
        self.lbl_jar_sub = QLabel("$0.00")
        self.chk_jar_with_doors = QCheckBox("مع الأبواب")
        self.chk_jar_with_doors.toggled.connect(self._refresh_warehouse_preview)

        self._make_line("kafarat_count", calc_bind=True)
        self._make_line("kafarat_price", calc_bind=True)
        self.lbl_kaf_sub = QLabel("$0.00")
        self.chk_kaf_with_doors = QCheckBox("مع الأبواب")
        self.chk_kaf_with_doors.toggled.connect(self._refresh_warehouse_preview)

        self._make_line("maliya_count", calc_bind=True)
        self._make_line("maliya_price", calc_bind=True)
        self.lbl_mal_sub = QLabel("$0.00")

        for r_idx, (title, k_cnt, k_prc, lbl_sub, extra_chk) in enumerate([
            ("الأبواب", "doors_count", "price", self.lbl_doors_sub, None),
            ("الجراجيب", "jargouba_count", "jargouba_price", self.lbl_jar_sub, self.chk_jar_with_doors),
            ("الكفرات", "kafarat_count", "kafarat_price", self.lbl_kaf_sub, self.chk_kaf_with_doors),
            ("المالية", "maliya_count", "maliya_price", self.lbl_mal_sub, None),
        ], start=1):
            if extra_chk is not None:
                cell_w = QWidget()
                cell_l = QHBoxLayout(cell_w)
                cell_l.setContentsMargins(0, 0, 0, 0)
                cell_l.setSpacing(6)
                row_lbl = QLabel(title)
                row_lbl.setStyleSheet("font-size: 15px; font-weight: 700; color: #0F172A;")
                cell_l.addWidget(row_lbl)
                cell_l.addWidget(extra_chk)
                cell_l.addStretch(1)
                pg.addWidget(cell_w, r_idx, 0)
            else:
                row_lbl = QLabel(title)
                row_lbl.setStyleSheet("font-size: 15px; font-weight: 700; color: #0F172A;")
                pg.addWidget(row_lbl, r_idx, 0)
            pg.addWidget(self.fields[k_cnt], r_idx, 1)
            pg.addWidget(self.fields[k_prc], r_idx, 2)
            lbl_sub.setStyleSheet("font-size: 15px; font-weight: 700; color: #0F172A;")
            pg.addWidget(lbl_sub, r_idx, 3)

        bl.addWidget(p_frame)

        g2d = QGridLayout()
        g2d.setSpacing(8)
        self._make_combo("jargouba_length", editable=True, extra_items=["210", "240", "270", "300"])
        self._make_combo("kafarat_length", editable=True, extra_items=["230", "250", "300", "315"])
        self._make_line("jargouba_width")
        self._make_combo("lock_type")
        self._make_combo("maliya", editable=False, combo_bind=True)

        g2d.addWidget(self._fl("طول الجرجوبة (سم)"), 0, 0)
        g2d.addWidget(self.fields["jargouba_length"], 1, 0)
        g2d.addWidget(self._fl("طول الكفرات (سم)"), 0, 1)
        g2d.addWidget(self.fields["kafarat_length"], 1, 1)
        g2d.addWidget(self._fl("عرض الجرجوبة"), 0, 2)
        g2d.addWidget(self.fields["jargouba_width"], 1, 2)
        g2d.addWidget(self._fl("نوع الكيلون"), 2, 0)
        g2d.addWidget(self.fields["lock_type"], 3, 0, 1, 2)
        g2d.addWidget(self._fl("المالية"), 2, 2)
        g2d.addWidget(self.fields["maliya"], 3, 2)
        bl.addLayout(g2d)

        self.lbl_wh_preview = QLabel("")
        self.lbl_wh_preview.setWordWrap(True)
        self.lbl_wh_preview.setStyleSheet(
            "background:#F8FAFC; border:1px solid #CBD5E1; border-radius:6px; padding:7px 10px; color:#334155; font-size:12px;"
        )
        bl.addWidget(self.lbl_wh_preview)

        self.combos["measure"].currentTextChanged.connect(self._on_measure_changed)
        self.combos["model"].currentTextChanged.connect(self._on_model_changed)
        self.combos["color"].currentTextChanged.connect(self._on_color_changed)
        self.combos["jargouba_length"].currentTextChanged.connect(self._refresh_warehouse_preview)
        self.combos["kafarat_length"].currentTextChanged.connect(self._refresh_warehouse_preview)
        for _wk in ("doors_count", "jargouba_count", "kafarat_count"):
            w_line = self.fields[_wk]
            if isinstance(w_line, QLineEdit):
                w_line.textChanged.connect(self._refresh_warehouse_preview)

        bl.addWidget(self._divider())

        # --- 03. المالية والدفعات ---
        s3_row = QHBoxLayout()
        s3 = QLabel("03. المالية والدفعات")
        s3.setObjectName("SectionTitle")
        self.btn_payments = QPushButton("تسليم دفعات")
        self.btn_payments.clicked.connect(self._open_current_payments)
        s3_row.addWidget(s3)
        s3_row.addStretch(1)
        s3_row.addWidget(self.btn_payments)
        bl.addLayout(s3_row)

        g3 = QGridLayout()
        g3.setSpacing(8)
        self._make_combo("paid_currency", editable=False, combo_bind=True)
        self._make_line("exchange_rate", calc_bind=True)
        self._make_line("paid", calc_bind=True)

        g3.addWidget(self._fl("العملة"), 0, 0)
        g3.addWidget(self.fields["paid_currency"], 1, 0)
        g3.addWidget(self._fl("الصرف"), 0, 1)
        g3.addWidget(self.fields["exchange_rate"], 1, 1)
        g3.addWidget(self._fl("العربون / المدفوع"), 0, 2)
        g3.addWidget(self.fields["paid"], 1, 2)
        bl.addLayout(g3)

        self.lbl_pay_logs_hint = QLabel("")
        self.lbl_pay_logs_hint.setStyleSheet("font-size: 12px; color: #047857; font-weight: 600;")
        self.lbl_pay_logs_hint.setVisible(False)
        bl.addWidget(self.lbl_pay_logs_hint)

        sum_box = QFrame()
        sum_box.setObjectName("SummaryBox")
        sb = QGridLayout(sum_box)
        sb.setContentsMargins(10, 8, 10, 8)
        sb.setSpacing(6)
        self.out_total_usd = QLabel("0.00")
        self.out_total_usd.setObjectName("StatGreen")
        self.out_paid_usd = QLabel("0.00")
        self.out_paid_usd.setObjectName("StatGreen")
        self.out_rem_usd = QLabel("0.00")
        self.out_rem_usd.setObjectName("StatRed")
        self.out_rem_iqd = QLabel("0")
        self.out_rem_iqd.setObjectName("StatRed")

        for idx, (cap, w) in enumerate([
            ("المبلغ الكلي ($)", self.out_total_usd),
            ("العربون ($)", self.out_paid_usd),
            ("الباقي ($)", self.out_rem_usd),
            ("الباقي (د.ع)", self.out_rem_iqd),
        ]):
            t = QLabel(cap)
            t.setObjectName("StatLabel")
            sb.addWidget(t, 0, idx)
            sb.addWidget(w, 1, idx)
        bl.addWidget(sum_box)
        bl.addWidget(self._divider())

        # --- 04. التصنيع والاستلام والمرفقات ---
        s4 = QLabel("04. التصنيع والاستلام والمرفقات")
        s4.setObjectName("SectionTitle")
        bl.addWidget(s4)

        g4 = QGridLayout()
        g4.setSpacing(8)
        self._make_line("mfg_date")
        self._make_line("delivery_date")
        self._make_line("receiver")
        self.status_badge = QLabel("قيد التصنيع")
        self.status_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.status_badge.setStyleSheet(
            "background:#FEF3C7; border:1px solid #FDE68A; border-radius:6px; padding:7px; font-size:15px; font-weight:700; color:#92400E;"
        )

        g4.addWidget(self._fl("ت.التصنيع"), 0, 0)
        g4.addWidget(self.fields["mfg_date"], 1, 0)
        g4.addWidget(self._fl("ت.التسليم"), 0, 1)
        g4.addWidget(self.fields["delivery_date"], 1, 1)
        g4.addWidget(self._fl("اسم المستلم"), 2, 0)
        g4.addWidget(self.fields["receiver"], 3, 0)
        g4.addWidget(self._fl("حالة الاستلام"), 2, 1)
        g4.addWidget(self.status_badge, 3, 1)
        bl.addLayout(g4)

        siraj_bar = QFrame()
        siraj_bar.setObjectName("SummaryBox")
        sbl = QHBoxLayout(siraj_bar)
        sbl.setContentsMargins(10, 6, 10, 6)
        self.siraj_form_lbl = QLabel("برنامج السراج: بانتظار اكتمال التسليم")
        self.siraj_form_lbl.setStyleSheet("font-size: 13px; font-weight: 700; color: #475569;")
        self.btn_siraj_form = QPushButton("تأكيد البيع في السراج")
        self.btn_siraj_form.clicked.connect(self._open_current_siraj)
        sbl.addWidget(self.siraj_form_lbl, 1)
        sbl.addWidget(self.btn_siraj_form)
        bl.addWidget(siraj_bar)

        bl.addWidget(self._fl("تفاصيل أخرى"))
        self._make_line("other_details")
        bl.addWidget(self.fields["other_details"])

        # Door image picker
        img_box = QFrame()
        img_box.setObjectName("SummaryBox")
        ib = QHBoxLayout(img_box)
        ib.setContentsMargins(10, 8, 10, 8)
        self.img_preview = QLabel("لا توجد\nصورة")
        self.img_preview.setFixedSize(68, 68)
        self.img_preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.img_preview.setStyleSheet(
            "border: 1px dashed #CBD5E1; background: #FFFFFF; border-radius: 6px; color: #94A3B8; font-size: 10px;"
        )
        ib.addWidget(self.img_preview)

        img_ctrl = QVBoxLayout()
        self.img_status_lbl = QLabel("صورة الباب: لا توجد صورة")
        self.img_status_lbl.setObjectName("FieldLabel")
        img_ctrl.addWidget(self.img_status_lbl)

        br = QHBoxLayout()
        pick_btn = QPushButton("اختر صورة الباب")
        pick_btn.clicked.connect(self.choose_image)
        self.btn_use_wh_img = QPushButton("صورة المخزن")
        self.btn_use_wh_img.clicked.connect(self._use_warehouse_door_image)
        self.btn_use_wh_img.setVisible(False)
        clr_img = QPushButton("إزالة")
        clr_img.clicked.connect(self._clear_door_image)
        br.addWidget(pick_btn)
        br.addWidget(self.btn_use_wh_img)
        br.addWidget(clr_img)
        br.addStretch(1)
        img_ctrl.addLayout(br)
        ib.addLayout(img_ctrl, 1)
        bl.addWidget(img_box)

        scroll.setWidget(body)
        outer.addWidget(scroll, 1)

        # Action Buttons Footer
        f_foot = QFrame()
        f_foot.setObjectName("FormFooter")
        ff = QHBoxLayout(f_foot)
        ff.setContentsMargins(14, 10, 14, 10)
        ff.setSpacing(8)

        b_save = QPushButton("حفظ")
        b_save.setObjectName("PrimaryBtn")
        b_save.clicked.connect(self.save)

        b_upd = QPushButton("تحديث")
        b_upd.setObjectName("UpdateBtn")
        b_upd.clicked.connect(self.update_order)

        b_clr = QPushButton("اضافة")
        b_clr.clicked.connect(self.clear_form)

        b_del = QPushButton("حذف")
        b_del.setObjectName("DeleteBtn")
        b_del.clicked.connect(self.delete_order)

        ff.addWidget(b_save)
        ff.addWidget(b_upd)
        ff.addWidget(b_clr)
        ff.addStretch(1)
        ff.addWidget(b_del)
        outer.addWidget(f_foot)
        return card

    def _fl(self, txt: str) -> QLabel:
        l = QLabel(txt)
        l.setObjectName("FieldLabel")
        return l

    def _divider(self) -> QFrame:
        line = QFrame()
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #E2E8F0;")
        return line

    def _make_line(self, key: str, readonly: bool = False, calc_bind: bool = False) -> None:
        e = QLineEdit()
        e.setReadOnly(readonly)
        if calc_bind:
            e.textChanged.connect(self.calc)
        self.fields[key] = e

    def _make_combo(
        self,
        key: str,
        editable: bool = True,
        combo_bind: bool = False,
        extra_items: Optional[list[str]] = None,
    ) -> None:
        cb = QComboBox()
        cb.setEditable(editable)
        items = list(self.db.get_opts(key))
        if extra_items:
            for it in extra_items:
                if it not in items:
                    items.append(it)
        cb.addItems(items)
        if combo_bind:
            cb.currentIndexChanged.connect(self.on_combo_change)
        self.combos[key] = cb
        self.fields[key] = cb

    def _sync_warehouse_dropdowns(self) -> None:
        bracket = door_size_bracket(self._get("measure"))
        # Sync model options: keep DB options + CNC- presets + faces matching selected bracket
        cb_mod = self.combos.get("model")
        if cb_mod:
            cur_m = cb_mod.currentText()
            opts = []
            for v in self.db.get_opts("model") + self.db.get_face_models_for_bracket(bracket):
                if v and v not in opts:
                    opts.append(v)
            cb_mod.blockSignals(True)
            cb_mod.clear()
            cb_mod.addItems(opts)
            cb_mod.setCurrentText(cur_m)
            cb_mod.blockSignals(False)

        # Sync color options with warehouse veneer colors
        cb_col = self.combos.get("color")
        if cb_col:
            cur_c = cb_col.currentText()
            opts_c = []
            for v in self.db.get_veneer_color_options() + self.db.get_opts("color"):
                if v and v not in opts_c:
                    opts_c.append(v)
            cb_col.blockSignals(True)
            cb_col.clear()
            cb_col.addItems(opts_c)
            cb_col.setCurrentText(cur_c)
            cb_col.blockSignals(False)

    def _apply_auto_door_image(self, force: bool = False) -> None:
        img_p, src_nm = self.db.resolve_auto_door_image(
            self._get("model").strip(),
            self._get("measure").strip(),
            self._get("color").strip(),
        )
        can_auto = force or (not self.current_image_path) or (self.current_image_path == self._last_auto_image_path)
        if can_auto:
            if img_p:
                self._last_auto_image_path = img_p
                self._set_image_preview(img_p, auto_source=src_nm)
            elif self.current_image_path == self._last_auto_image_path:
                self._last_auto_image_path = ""
                self._set_image_preview("")
        if hasattr(self, "btn_use_wh_img"):
            self.btn_use_wh_img.setVisible(bool(img_p and img_p != self.current_image_path))
            if img_p:
                self.btn_use_wh_img.setText(f"صورة المخزن ({src_nm})")

    def _use_warehouse_door_image(self) -> None:
        self._apply_auto_door_image(force=True)

    def _clear_door_image(self) -> None:
        self._last_auto_image_path = ""
        self._set_image_preview("")

    def _on_measure_changed(self) -> None:
        if not self._suppress_wh_hooks:
            self._sync_warehouse_dropdowns()
            self._apply_auto_door_image()
        self._refresh_warehouse_preview()

    def _on_model_changed(self) -> None:
        if not self._suppress_wh_hooks:
            model = self._get("model").strip()
            if model and not is_cnc_model(model):
                bracket = door_size_bracket(self._get("measure"))
                found = self.db.find_ready_face_item(model, bracket)
                if found and found[1]:
                    self._set("color", found[1])
            self._apply_auto_door_image()
        self._refresh_warehouse_preview()

    def _on_color_changed(self) -> None:
        if not self._suppress_wh_hooks:
            self._apply_auto_door_image()
        self._refresh_warehouse_preview()

    def _refresh_warehouse_preview(self) -> None:
        if not hasattr(self, "lbl_wh_type_badge"):
            return
        model = self._get("model").strip()
        measure = self._get("measure").strip()
        color = self._get("color").strip()
        dn = _to_int(self._get("doors_count"))
        has_d = self.chk_doors.isChecked()
        bracket = door_size_bracket(measure)
        cnc = is_cnc_model(model)
        br_lbl = "الفئة العالية (90×216 – 90×233)" if bracket == "large" else "الفئة الناصية (90×215 فما دون)"

        if has_d:
            if cnc:
                self.lbl_wh_type_badge.setText(
                    f"تصنيف الطلب: CNC · {br_lbl} · القشرة/اللون: {color or 'غير محدد'}"
                )
                self.lbl_wh_type_badge.setStyleSheet(
                    "background:#F0F9FF; border:1px solid #BAE6FD; border-radius:6px; padding:6px 10px; font-weight:700; color:#0369A1; font-size:13px;"
                )
            else:
                face_sz = "91×235" if bracket == "large" else "91×215"
                self.lbl_wh_type_badge.setText(
                    f"تصنيف الطلب: وجه جاهز ({face_sz}) · {br_lbl} · القشرة للجراجيب/الكفرات: {color or 'غير محدد'}"
                )
                self.lbl_wh_type_badge.setStyleSheet(
                    "background:#FFFBEB; border:1px solid #FDE68A; border-radius:6px; padding:6px 10px; font-weight:700; color:#B45309; font-size:13px;"
                )
        else:
            self.lbl_wh_type_badge.setText(
                f"تصنيف الطلب: جراجيب / كفرات فقط (PVC — يخصم قشرة حسب الطول واللون: {color or 'غير محدد'})"
            )
            self.lbl_wh_type_badge.setStyleSheet(
                "background:#ECFDF5; border:1px solid #A7F3D0; border-radius:6px; padding:6px 10px; font-weight:700; color:#047857; font-size:13px;"
            )

        plan = self.db.compute_order_material_plan(
            model=model,
            measure=measure,
            color=color,
            doors_count=dn,
            has_doors=has_d,
            jarjooba_included=self.chk_jargouba.isChecked() and (self.chk_jar_with_doors.isChecked() if has_d else _to_int(self._get("jargouba_count")) > 0),
            jarjooba_count=_to_int(self._get("jargouba_count")),
            jarjooba_length=self._get("jargouba_length"),
            covers_included=self.chk_kafarat.isChecked() and (self.chk_kaf_with_doors.isChecked() if has_d else _to_int(self._get("kafarat_count")) > 0),
            covers_count=_to_int(self._get("kafarat_count")),
            covers_length=self._get("kafarat_length"),
        )
        if plan["lines"]:
            parts = [f"{ln['item_name']}: {ln['qty']:g} {ln['unit']}" for ln in plan["lines"]]
            self.lbl_wh_preview.setText("الخصم المتوقع من المخزن عند الحفظ:  " + "  |  ".join(parts))
        else:
            self.lbl_wh_preview.setText("الخصم المتوقع من المخزن عند الحفظ: لا توجد مواد محسوبة بعد (أدخل عدد الأبواب أو طول وعدد الجرجوب/الكفرات).")

    def _get(self, key: str) -> str:
        w = self.fields.get(key)
        if isinstance(w, QLineEdit):
            return w.text()
        if isinstance(w, QComboBox):
            return w.currentText()
        return ""

    def _set(self, key: str, val: str) -> None:
        w = self.fields.get(key)
        if isinstance(w, QLineEdit):
            w.blockSignals(True)
            w.setText(val)
            w.blockSignals(False)
        elif isinstance(w, QComboBox):
            w.blockSignals(True)
            w.setCurrentText(val)
            w.blockSignals(False)

    def _set_enabled(self, key: str, enabled: bool) -> None:
        w = self.fields.get(key)
        if w is not None:
            w.setEnabled(enabled)

    def toggle_maliya(self) -> None:
        if self._get("maliya").strip() == "لا":
            self._set("maliya_count", "0")
            self._set("maliya_price", "0")
            self._set_enabled("maliya_count", False)
            self._set_enabled("maliya_price", False)
        else:
            self._set_enabled("maliya_count", True)
            self._set_enabled("maliya_price", True)
        self.calc_total()

    def toggle_currency(self) -> None:
        if self._get("paid_currency").strip() == "$":
            self._set_enabled("exchange_rate", False)
        else:
            self._set_enabled("exchange_rate", True)

    def _toggle_item(self) -> None:
        has_d = self.chk_doors.isChecked()
        if has_d:
            for kk in ["doors_count", "price", "measure"]:
                self._set_enabled(kk, True)
        else:
            for kk in ["doors_count", "price", "measure"]:
                self._set(kk, "0" if kk in ("doors_count", "price") else "")
                self._set_enabled(kk, False)

        if self.chk_jargouba.isChecked():
            for kk in ["jargouba_count", "jargouba_price", "jargouba_length", "jargouba_width"]:
                self._set_enabled(kk, True)
            self.chk_jar_with_doors.setEnabled(has_d)
            if not has_d:
                self.chk_jar_with_doors.setChecked(False)
        else:
            for kk in ["jargouba_count", "jargouba_price", "jargouba_length", "jargouba_width"]:
                self._set(kk, "0")
                self._set_enabled(kk, False)
            self.chk_jar_with_doors.setChecked(False)
            self.chk_jar_with_doors.setEnabled(False)

        if self.chk_kafarat.isChecked():
            for kk in ["kafarat_count", "kafarat_price", "kafarat_length"]:
                self._set_enabled(kk, True)
            self.chk_kaf_with_doors.setEnabled(has_d)
            if not has_d:
                self.chk_kaf_with_doors.setChecked(False)
        else:
            for kk in ["kafarat_count", "kafarat_price", "kafarat_length"]:
                self._set(kk, "0")
                self._set_enabled(kk, False)
            self.chk_kaf_with_doors.setChecked(False)
            self.chk_kaf_with_doors.setEnabled(False)

        self.calc_total()
        self._refresh_warehouse_preview()

    def on_combo_change(self) -> None:
        self.toggle_maliya()
        self.toggle_currency()
        self.calc()

    def update_status_badge(self) -> int:
        dn = _to_int(self._get("doors_count"))
        jn = _to_int(self._get("jargouba_count"))
        kn = _to_int(self._get("kafarat_count"))
        dg = self.doors_received
        jg = self.jargouba_received
        kg = self.kafarat_received
        rem = max(0, (dn - dg) + (jn - jg) + (kn - kg))

        if is_fully_received(dn, jn, kn, dg, jg, kg):
            self.status_badge.setText("تم الاستلام - كلي ✅")
            self.status_badge.setStyleSheet(
                "background:#DCFCE7; border:1px solid #86EFAC; border-radius:6px; padding:7px; font-size:15px; font-weight:700; color:#166534;"
            )
        elif dg > 0 or jg > 0 or kg > 0:
            self.status_badge.setText("تم الاستلام - جزئي")
            self.status_badge.setStyleSheet(
                "background:#FEF9C3; border:1px solid #FDE047; border-radius:6px; padding:7px; font-size:15px; font-weight:700; color:#854D0E;"
            )
        else:
            self.status_badge.setText("قيد التصنيع")
            self.status_badge.setStyleSheet(
                "background:#FEF3C7; border:1px solid #FDE68A; border-radius:6px; padding:7px; font-size:15px; font-weight:700; color:#92400E;"
            )
        return rem

    def calc_total(self) -> tuple[float, float, float, float, float, float]:
        try:
            p = _to_float(self._get("price"))
            n = _to_float(self._get("doors_count")) if self.chk_doors.isChecked() else 0.0
            jp = _to_float(self._get("jargouba_price"))
            jn = _to_float(self._get("jargouba_count")) if self.chk_jargouba.isChecked() else 0.0
            kp = _to_float(self._get("kafarat_price"))
            kn = _to_float(self._get("kafarat_count")) if self.chk_kafarat.isChecked() else 0.0

            if self._get("maliya").strip() == "لا":
                mp = 0.0
                mc = 0.0
            else:
                mp = _to_float(self._get("maliya_price"))
                mc = _to_float(self._get("maliya_count"))

            paid_in = _to_float(self._get("paid"))
            rate = _to_float(self._get("exchange_rate") or 1500) or 1500.0
            curr = self._get("paid_currency") or "د.ع"

            d_sub = p * n
            j_sub = jp * jn
            k_sub = kp * kn
            m_sub = mp * mc
            tot_usd = d_sub + j_sub + k_sub + m_sub

            if curr.strip() == "$":
                paid_usd = paid_in
                paid_iqd = paid_in * rate
            else:
                paid_usd = paid_in / rate
                paid_iqd = paid_in

            rem_usd = max(0.0, tot_usd - paid_usd)
            rem_iqd = rem_usd * rate

            self.lbl_doors_sub.setText(f"${d_sub:,.2f}")
            self.lbl_jar_sub.setText(f"${j_sub:,.2f}")
            self.lbl_kaf_sub.setText(f"${k_sub:,.2f}")
            self.lbl_mal_sub.setText(f"${m_sub:,.2f}")

            self.out_total_usd.setText(f"{tot_usd:,.2f}")
            self.out_paid_usd.setText(f"{paid_usd:,.2f}")
            self.out_rem_usd.setText(f"{rem_usd:,.2f}")
            self.out_rem_iqd.setText(f"{int(rem_iqd):,}")
            self.update_status_badge()
            return tot_usd, paid_iqd, paid_usd, rem_usd, rem_iqd, rate
        except Exception:
            return 0.0, 0.0, 0.0, 0.0, 0.0, 1500.0

    def calc(self) -> None:
        self.calc_total()
        rate_txt = self._get("exchange_rate").strip()
        if rate_txt:
            self.db.set_setting("exchange_rate", rate_txt)

    def check_alerts(self, show_popup: bool = False) -> dict[str, tuple[str, str]]:
        today = date.today()
        self.db.cur.execute(
            "SELECT order_no,customer,delivery_date,doors_count,jargouba_count,kafarat_count,"
            "doors_received,jargouba_received,kafarat_received,siraj_sold FROM orders"
        )
        soon: list[str] = []
        late: list[str] = []
        siraj_pending: list[str] = []
        amap: dict[str, tuple[str, str]] = {}

        for ono, cust, dele, dc, jc, kc, dg, jg, kg, ssold in self.db.cur.fetchall():
            if is_fully_received(_to_int(dc), _to_int(jc), _to_int(kc), _to_int(dg), _to_int(jg), _to_int(kg)):
                if _to_int(ssold) == 0:
                    siraj_pending.append(f"#{ono} - {cust} — مستلم بالكامل (يجب البيع في برنامج السراج)")
                    amap[str(ono)] = ("يجب البيع بالسراج ⚠️", "siraj")
                else:
                    amap[str(ono)] = ("تم الاستلام ✅", "green")
                continue
            d = parse_date_obj(dele)
            if not d:
                continue
            diff = (d - today).days
            if 0 <= diff <= 4:
                txt = "التسليم اليوم!" if diff == 0 else "باقي يوم واحد" if diff == 1 else f"باقي {diff} ايام"
                soon.append(f"{ono} - {cust} - {txt}")
                amap[str(ono)] = (txt, "yellow")
            elif diff <= -2:
                txt = f"متاخر {-diff} ايام!"
                late.append(f"{ono} - {cust} - {txt}")
                amap[str(ono)] = (txt, "red")
            elif diff == -1:
                txt = "متاخر يوم واحد"
                soon.append(f"{ono} - {cust} - {txt}")
                amap[str(ono)] = (txt, "yellow")

        siraj_tab = self.filter_tabs.get("siraj_pending")
        if siraj_tab is not None:
            siraj_tab.setText(f"السراج ({len(siraj_pending)})" if siraj_pending else "السراج")

        if siraj_pending or late:
            parts: list[str] = []
            if siraj_pending:
                parts.append(f"{len(siraj_pending)} للسراج")
            if late:
                parts.append(f"{len(late)} متاخر")
            if soon:
                parts.append(f"{len(soon)} قريب")
            self.alert_banner.setText("تنبيه: " + " · ".join(parts))
            self.alert_banner.setProperty("ok", False)
            self.alert_banner.setProperty("warn", False)
        elif soon:
            self.alert_banner.setText(f"عندك {len(soon)} قريب التسليم")
            self.alert_banner.setProperty("ok", False)
            self.alert_banner.setProperty("warn", True)
        else:
            self.alert_banner.setText("لا توجد تنبيهات - كلشي تمام")
            self.alert_banner.setProperty("ok", True)
            self.alert_banner.setProperty("warn", False)

        self.alert_banner.style().unpolish(self.alert_banner)
        self.alert_banner.style().polish(self.alert_banner)

        if show_popup:
            AlertsDialog(late, soon, siraj_pending, self).exec()
        return amap

    def set_status_filter(self, key: str) -> None:
        self.current_status_filter = key
        for k, btn in self.filter_tabs.items():
            btn.setProperty("active", k == key)
            btn.style().unpolish(btn)
            btn.style().polish(btn)
        self.refresh()

    def clear_search(self) -> None:
        self.search_entry.clear()
        self.month_entry.clear()
        self.year_entry.clear()
        self.set_status_filter("all")

    def _build_filter(self) -> tuple[str, list[str]]:
        search = self.search_entry.text().strip()
        month = self.month_entry.text().strip()
        year = self.year_entry.text().strip()
        conds: list[str] = []
        params: list[str] = []
        if search:
            conds.append("(order_no = ? OR customer LIKE ? OR phone LIKE ?)")
            params += [search, f"%{search}%", f"%{search}%"]
        if month:
            m = month.replace("/", "-")
            if len(m) == 2 and m.isdigit():
                m = f"{date.today().year}-{m}"
            conds.append("(order_date LIKE ? OR mfg_date LIKE ?)")
            params += [f"{m}%", f"{m}%"]
        if year:
            conds.append("(order_date LIKE ? OR mfg_date LIKE ?)")
            params += [f"{year}%", f"{year}%"]
        where = " WHERE " + " AND ".join(conds) if conds else ""
        return where, params

    def refresh(self) -> None:
        alerts = self.check_alerts(show_popup=False)
        where, params = self._build_filter()
        q = (
            "SELECT order_no,customer,doors_count,jargouba_count,kafarat_count,"
            "doors_received,jargouba_received,kafarat_received,delivery_date,receiver,remaining,"
            "siraj_sold,siraj_invoice_no "
            f"FROM orders{where} ORDER BY order_date DESC, id DESC"
        )
        self.db.cur.execute(q, params)
        rows = self.db.cur.fetchall()

        filtered: list[tuple[tuple, str, str]] = []
        for row in rows:
            ono, cust, dc, jc, kc, dg, jg, kg, dele, recv, rem_usd, ssold, sinv = row
            dn, jn, kn = _to_int(dc), _to_int(jc), _to_int(kc)
            dgot, jgot, kgot = _to_int(dg), _to_int(jg), _to_int(kg)
            rem_qty = max(0, (dn - dgot) + (jn - jgot) + (kn - kgot))
            fully_rec = is_fully_received(dn, jn, kn, dgot, jgot, kgot)
            is_siraj_sold = _to_int(ssold) == 1
            pending_siraj = fully_rec and not is_siraj_sold
            atxt, tag = alerts.get(str(ono), ("-", "ok"))
            if fully_rec:
                tag = "siraj" if pending_siraj else "green"
                atxt = "يجب البيع بالسراج ⚠️" if pending_siraj else "تم الاستلام ✅"
            elif tag == "ok":
                if rem_qty > 0:
                    tag, atxt = "yellow", f"متبقي {rem_qty}"
                else:
                    tag, atxt = "green", "تم ✅"

            if self.current_status_filter == "siraj_pending" and not pending_siraj:
                continue
            if self.current_status_filter == "completed" and not fully_rec:
                continue
            if self.current_status_filter == "overdue" and tag != "red":
                continue
            if self.current_status_filter == "upcoming" and tag != "yellow":
                continue
            if self.current_status_filter == "active" and fully_rec:
                continue

            cust_disp = str(cust or "")
            if is_siraj_sold:
                inv_part = f" #{sinv}" if str(sinv or "").strip() else ""
                cust_disp = f"{cust_disp}  ·  ✅ مباع بالسراج{inv_part}"
            elif pending_siraj:
                cust_disp = f"{cust_disp}  ·  ⚠️ يجب البيع بالسراج"

            filtered.append(((ono, cust_disp, dn, jn, kn), tag, str(ono)))

        self.table.setRowCount(len(filtered))
        self.visible_order_nos = []
        for r_idx, (vals, tag, ono_str) in enumerate(filtered):
            self.visible_order_nos.append(ono_str)
            bg = QColor("#FFFFFF")
            if tag == "siraj":
                bg = QColor("#EEF2FF")
            elif tag == "red":
                bg = QColor("#FFF1F2")
            elif tag == "green":
                bg = QColor("#ECFDF5")

            for c_idx, val in enumerate(vals):
                item = QTableWidgetItem(str(val or ""))
                item.setBackground(bg)
                if c_idx in (0, 2, 3, 4):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(r_idx, c_idx, item)

        self.table_footer_lbl.setText(
            f"المعروض: {len(filtered)} طلب · نقرتين للتفاصيل الكاملة · كليك يمين للاستلام أو الدفعات أو السراج"
        )

    def _fetch_order_row(self, ono: str) -> Optional[tuple]:
        self.db.cur.execute(f"SELECT {ORDERS_SELECT_COLS} FROM orders WHERE order_no=?", (ono,))
        return self.db.cur.fetchone()

    def on_row_clicked(self, row: int, _col: int) -> None:
        if not (0 <= row < len(self.visible_order_nos)):
            return
        db_row = self._fetch_order_row(self.visible_order_nos[row])
        if db_row:
            self.fill_fields(db_row)

    def on_row_double_clicked(self, row: int, _col: int) -> None:
        if not (0 <= row < len(self.visible_order_nos)):
            return
        db_row = self._fetch_order_row(self.visible_order_nos[row])
        if not db_row:
            return
        self.fill_fields(db_row)
        OrderDetailsDialog(self.db, db_row, self).exec()

    def on_table_context_menu(self, pos: QPoint) -> None:
        idx = self.table.indexAt(pos)
        if not idx.isValid():
            return
        row = idx.row()
        if not (0 <= row < len(self.visible_order_nos)):
            return
        self.table.selectRow(row)
        ono = self.visible_order_nos[row]
        db_row = self._fetch_order_row(ono)
        is_sold = False
        if db_row:
            self.fill_fields(db_row)
            d_ctx = dict(zip(DB_KEYS, list(db_row) + [""] * (len(DB_KEYS) - len(db_row))))
            is_sold = _to_int(d_ctx.get("siraj_sold")) == 1

        menu = QMenu(self)
        menu.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        act_delivery = menu.addAction("قائمة الاستلام")
        act_payments = menu.addAction("تسليم دفعات (سجل الدفعات)")
        act_production = menu.addAction("كمية الإنتاج من هذا الطلب")
        act_siraj = menu.addAction(
            "✅ مباع في برنامج السراج (تعديل)" if is_sold else "تأكيد البيع في برنامج السراج"
        )
        menu.addSeparator()
        act_details = menu.addAction("عرض الطلب كامل مع التفاصيل")

        chosen = menu.exec(self.table.viewport().mapToGlobal(pos))
        if chosen == act_delivery:
            self.open_delivery_for_order(ono)
        elif chosen == act_payments:
            self.open_payments_for_order(ono)
        elif chosen == act_production:
            self.open_production_for_order(ono)
        elif chosen == act_siraj:
            self.open_siraj_for_order(ono)
        elif chosen == act_details and db_row:
            OrderDetailsDialog(self.db, db_row, self).exec()

    def _update_form_siraj_and_payments_state(
        self,
        ono: str,
        siraj_sold: int = 0,
        siraj_inv: str = "",
        siraj_date: str = "",
        fully_rec: bool = False,
    ) -> None:
        pay_logs = self.db.get_payment_logs(ono) if ono else []
        paid_widget = self.fields.get("paid")
        if isinstance(paid_widget, QLineEdit):
            paid_widget.setReadOnly(len(pay_logs) > 0)
        if pay_logs:
            self.lbl_pay_logs_hint.setText(
                f"مسجل {len(pay_logs)} دفعة في سجل الدفعات — أضف أو عدّل الدفعات من زر «تسليم دفعات»"
            )
            self.lbl_pay_logs_hint.setVisible(True)
        else:
            self.lbl_pay_logs_hint.setVisible(False)

        if siraj_sold == 1:
            inv_part = f" · فاتورة #{siraj_inv}" if siraj_inv else ""
            dt_part = f" ({siraj_date})" if siraj_date else ""
            self.siraj_form_lbl.setText(f"✅ تم البيع في برنامج السراج{inv_part}{dt_part}")
            self.siraj_form_lbl.setStyleSheet("font-size: 13px; font-weight: 700; color: #047857;")
            self.btn_siraj_form.setText("تم البيع بالسراج ✅")
        elif fully_rec and ono:
            self.siraj_form_lbl.setText("⚠️ تم الاستلام بالكامل — يجب بيع الفاتورة في برنامج السراج")
            self.siraj_form_lbl.setStyleSheet("font-size: 13px; font-weight: 700; color: #BE123C;")
            self.btn_siraj_form.setText("تأكيد البيع في السراج")
        else:
            self.siraj_form_lbl.setText("برنامج السراج: بانتظار اكتمال التسليم")
            self.siraj_form_lbl.setStyleSheet("font-size: 13px; font-weight: 700; color: #475569;")
            self.btn_siraj_form.setText("حالة السراج")

    def _open_current_payments(self) -> None:
        ono = self._get("order_no").strip()
        if not ono or not self._fetch_order_row(ono):
            QMessageBox.warning(self, "تنبيه", "يرجى حفظ الطلب أولاً أو اختيار طلب موجود لفتح سجل الدفعات.")
            return
        self.open_payments_for_order(ono)

    def _open_current_siraj(self) -> None:
        ono = self._get("order_no").strip()
        if not ono or not self._fetch_order_row(ono):
            QMessageBox.warning(self, "تنبيه", "يرجى حفظ الطلب أولاً أو اختيار طلب موجود لتحديث حالة السراج.")
            return
        self.open_siraj_for_order(ono)

    def open_payments_for_order(self, ono: str) -> None:
        db_row = self._fetch_order_row(ono)
        if not db_row:
            return
        dlg = PaymentDialog(self.db, ono, self)
        dlg.exec()
        if self._get("order_no").strip() == str(ono):
            self._set("paid", str(dlg.result_paid_in))
            self.calc_total()
            updated = self._fetch_order_row(ono)
            if updated:
                d_u = dict(zip(DB_KEYS, list(updated) + [""] * (len(DB_KEYS) - len(updated))))
                fully_rec = is_fully_received(
                    _to_int(d_u["doors_count"]), _to_int(d_u["jargouba_count"]), _to_int(d_u["kafarat_count"]),
                    _to_int(d_u["doors_received"]), _to_int(d_u["jargouba_received"]), _to_int(d_u["kafarat_received"]),
                )
                self._update_form_siraj_and_payments_state(
                    str(ono),
                    _to_int(d_u.get("siraj_sold")),
                    str(d_u.get("siraj_invoice_no") or ""),
                    str(d_u.get("siraj_sold_date") or ""),
                    fully_rec,
                )
        self.refresh()

    def open_siraj_for_order(self, ono: str) -> None:
        db_row = self._fetch_order_row(ono)
        if not db_row:
            return
        SirajSaleDialog(self.db, ono, self).exec()
        updated = self._fetch_order_row(ono)
        if updated and self._get("order_no").strip() == str(ono):
            d_u = dict(zip(DB_KEYS, list(updated) + [""] * (len(DB_KEYS) - len(updated))))
            fully_rec = is_fully_received(
                _to_int(d_u["doors_count"]), _to_int(d_u["jargouba_count"]), _to_int(d_u["kafarat_count"]),
                _to_int(d_u["doors_received"]), _to_int(d_u["jargouba_received"]), _to_int(d_u["kafarat_received"]),
            )
            self._update_form_siraj_and_payments_state(
                str(ono),
                _to_int(d_u.get("siraj_sold")),
                str(d_u.get("siraj_invoice_no") or ""),
                str(d_u.get("siraj_sold_date") or ""),
                fully_rec,
            )
        self.refresh()

    def open_delivery_for_order(self, ono: str) -> None:
        db_row = self._fetch_order_row(ono)
        if not db_row:
            return
        d = dict(zip(DB_KEYS, list(db_row) + [""] * (len(DB_KEYS) - len(db_row))))
        dlg = DeliveryDialog(
            db=self.db,
            order_no=str(d["order_no"] or ""),
            customer=str(d["customer"] or ""),
            dn=_to_int(d["doors_count"]),
            jn=_to_int(d["jargouba_count"]),
            kn=_to_int(d["kafarat_count"]),
            dg=_to_int(d["doors_received"]),
            jg=_to_int(d["jargouba_received"]),
            kg=_to_int(d["kafarat_received"]),
            receiver=str(d["receiver"] or ""),
            parent=self,
        )
        dlg.exec()
        fully_rec_now = is_fully_received(
            _to_int(d["doors_count"]), _to_int(d["jargouba_count"]), _to_int(d["kafarat_count"]),
            dlg.result_dg, dlg.result_jg, dlg.result_kg,
        )
        siraj_sold = _to_int(d.get("siraj_sold"))
        if self._get("order_no").strip() == str(ono):
            self.doors_received = dlg.result_dg
            self.jargouba_received = dlg.result_jg
            self.kafarat_received = dlg.result_kg
            self._set("receiver", dlg.result_receiver)
            self.update_status_badge()
            self._update_form_siraj_and_payments_state(
                str(ono),
                siraj_sold,
                str(d.get("siraj_invoice_no") or ""),
                str(d.get("siraj_sold_date") or ""),
                fully_rec_now,
            )
        self.refresh()
        if fully_rec_now and siraj_sold == 0:
            QMessageBox.information(
                self,
                "تنبيه برنامج السراج",
                f"تم تسليم الطلب #{ono} بالكامل ✅\n\n⚠️ يجب بيع الفاتورة في برنامج السراج الآن.",
            )

    def open_production_for_order(self, ono: str) -> None:
        db_row = self._fetch_order_row(ono)
        if not db_row:
            return
        d = dict(zip(DB_KEYS, list(db_row) + [""] * (len(DB_KEYS) - len(db_row))))
        ProductionDialog(
            db=self.db,
            order_no=str(d["order_no"] or ""),
            customer=str(d["customer"] or ""),
            dn=_to_int(d["doors_count"]),
            jn=_to_int(d["jargouba_count"]),
            kn=_to_int(d["kafarat_count"]),
            parent=self,
        ).exec()
        self.refresh()

    def fill_fields(self, row: tuple) -> None:
        row_list = list(row) + [""] * (len(DB_KEYS) - len(row))
        d = dict(zip(DB_KEYS, row_list))
        self.form_title_lbl.setText(f"تعديل الطلب #{d['order_no']} · {d['customer']}")
        # FIX1: رقم الطلب ثابت عند التعديل
        try:
            self.fields["order_no"].setReadOnly(True)
        except Exception:
            pass

        self._suppress_wh_hooks = True
        try:
            for k in DB_KEYS[1:]:
                if k in self.fields:
                    val = d[k]
                    default = "0" if k in ("jargouba_price", "kafarat_price") else ""
                    self._set(k, str(val if val not in (None, "") else default))

            if not self._get("order_date"):
                self._set("order_date", str(date.today()))

            self.doors_received = _to_int(d["doors_received"])
            self.jargouba_received = _to_int(d["jargouba_received"])
            self.kafarat_received = _to_int(d["kafarat_received"])

            self._last_auto_image_path = ""
            self._set_image_preview(str(d["image_path"] or ""))

            has_d = _to_int(self._get("doors_count")) > 0
            has_j = _to_int(self._get("jargouba_count")) > 0 or (has_d and parse_length_cm(self._get("jargouba_length")) > 0)
            has_k = _to_int(self._get("kafarat_count")) > 0 or (has_d and parse_length_cm(self._get("kafarat_length")) > 0)
            if not has_d and not has_j and not has_k:
                has_d = has_j = has_k = True

            self.chk_doors.blockSignals(True)
            self.chk_jargouba.blockSignals(True)
            self.chk_kafarat.blockSignals(True)
            self.chk_jar_with_doors.blockSignals(True)
            self.chk_kaf_with_doors.blockSignals(True)
            self.chk_doors.setChecked(has_d)
            self.chk_jargouba.setChecked(has_j)
            self.chk_kafarat.setChecked(has_k)
            self.chk_jar_with_doors.setChecked(has_d and has_j)
            self.chk_kaf_with_doors.setChecked(has_d and has_k)
            self.chk_doors.blockSignals(False)
            self.chk_jargouba.blockSignals(False)
            self.chk_kafarat.blockSignals(False)
            self.chk_jar_with_doors.blockSignals(False)
            self.chk_kaf_with_doors.blockSignals(False)

            self._sync_warehouse_dropdowns()
            self._toggle_item()
            self.toggle_maliya()
            self.toggle_currency()
            self.calc_total()
            fully_rec = is_fully_received(
                _to_int(d["doors_count"]), _to_int(d["jargouba_count"]), _to_int(d["kafarat_count"]),
                self.doors_received, self.jargouba_received, self.kafarat_received,
            )
            self._update_form_siraj_and_payments_state(
                str(d["order_no"] or ""),
                _to_int(d.get("siraj_sold")),
                str(d.get("siraj_invoice_no") or ""),
                str(d.get("siraj_sold_date") or ""),
                fully_rec,
            )
        finally:
            self._suppress_wh_hooks = False
        self._refresh_warehouse_preview()

    def clear_form(self) -> None:
        self.form_title_lbl.setText("تسجيل طلب جديد")
        try:
            self.fields["order_no"].setReadOnly(False)
        except Exception:
            pass
        self._suppress_wh_hooks = True
        try:
            for k in self.fields:
                self._set(k, "")
            today_str = str(date.today())
            self._set("mfg_date", today_str)
            self._set("delivery_date", today_str)
            self._set("order_date", today_str)
            self._set("measure", "90×215")
            self._set("maliya", "نعم")
            self._set("paid_currency", "د.ع")
            self._set("governorate", "كربلاء المقدسة")
            for z_key in ("jargouba_length", "jargouba_count", "kafarat_length", "kafarat_count", "maliya_count", "maliya_price", "jargouba_price", "kafarat_price"):
                self._set(z_key, "0")
            self._set("exchange_rate", self.db.get_setting("exchange_rate", "1500"))
            self.doors_received = 0
            self.jargouba_received = 0
            self.kafarat_received = 0
            self._last_auto_image_path = ""
            self._set_image_preview("")

            self.chk_doors.setChecked(True)
            self.chk_jargouba.setChecked(True)
            self.chk_kafarat.setChecked(True)
            self.chk_jar_with_doors.setChecked(True)
            self.chk_kaf_with_doors.setChecked(True)
            self._sync_warehouse_dropdowns()
            self._toggle_item()
            self.toggle_maliya()
            self.toggle_currency()
            self.calc_total()
            self._update_form_siraj_and_payments_state("")
        finally:
            self._suppress_wh_hooks = False
        self._refresh_warehouse_preview()

    def _collect_vals(self) -> dict[str, str]:
        self.calc_total()
        d = {k: self._get(k) for k in self.fields}
        d["image_path"] = self.current_image_path
        if not d.get("order_date"):
            d["order_date"] = str(date.today())
        d["doors_received"] = str(self.doors_received)
        d["jargouba_received"] = str(self.jargouba_received)
        d["kafarat_received"] = str(self.kafarat_received)
        return d

    def _sync_order_wh(self, v: dict[str, str]) -> list[tuple[str, float, str, float]]:
        has_d = self.chk_doors.isChecked()
        return self.db.sync_order_warehouse_deduction(
            order_no=v["order_no"].strip(),
            model=v["model"],
            measure=v["measure"],
            color=v["color"],
            doors_count=_to_int(v["doors_count"]),
            order_date=v["order_date"],
            has_doors=has_d,
            jarjooba_included=self.chk_jargouba.isChecked() and (self.chk_jar_with_doors.isChecked() if has_d else _to_int(v["jargouba_count"]) > 0),
            jarjooba_count=_to_int(v["jargouba_count"]),
            jarjooba_length=v["jargouba_length"],
            covers_included=self.chk_kafarat.isChecked() and (self.chk_kaf_with_doors.isChecked() if has_d else _to_int(v["kafarat_count"]) > 0),
            covers_count=_to_int(v["kafarat_count"]),
            covers_length=v["kafarat_length"],
        )

    def save(self) -> None:
        v = self._collect_vals()
        v["order_date"] = parse_excel_date(v.get("order_date")) or str(date.today())
        v["delivery_date"] = parse_excel_date(v.get("delivery_date"))
        v["mfg_date"] = parse_excel_date(v.get("mfg_date"))
        if not v["order_no"].strip() or not v["customer"].strip():
            QMessageBox.warning(self, "تنبيه", "رقم الطلب واسم العميل مطلوبين")
            return
        try:
            tot_usd, paid_iqd, paid_usd, rem_usd, rem_iqd, rate = self.calc_total()
            price = _to_float(v["price"])
            mc_val = "0" if v["maliya"].strip() == "لا" else v["maliya_count"]
            mp_val = 0.0 if v["maliya"].strip() == "لا" else _to_float(v["maliya_price"])

            self.db.cur.execute(
                "INSERT INTO orders (order_no,customer,phone,governorate,doors_count,measure,model,color,"
                "jargouba_length,jargouba_count,kafarat_length,kafarat_count,jargouba_width,lock_type,"
                "maliya,maliya_count,maliya_price,price,paid,paid_currency,exchange_rate,mfg_date,"
                "delivery_date,receiver,other_details,remaining,image_path,order_date,doors_received,"
                "jargouba_received,kafarat_received,jargouba_price,kafarat_price) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (
                    v["order_no"].strip(), v["customer"].strip(), v["phone"], v["governorate"],
                    v["doors_count"], v["measure"], v["model"], v["color"],
                    v["jargouba_length"], v["jargouba_count"], v["kafarat_length"], v["kafarat_count"],
                    v["jargouba_width"], v["lock_type"], v["maliya"], mc_val, mp_val, price,
                    _to_float(v["paid"]), v["paid_currency"], rate, v["mfg_date"], v["delivery_date"],
                    v["receiver"], v["other_details"], rem_usd, v["image_path"], v["order_date"],
                    v["doors_received"], v["jargouba_received"], v["kafarat_received"],
                    _to_float(v["jargouba_price"]), _to_float(v["kafarat_price"]),
                ),
            )
            self.db.conn.commit()
            try:
                self.db.sync_deposit(v["order_no"].strip(), _to_float(v["paid"]), v["paid_currency"], rate, v["order_date"])
            except Exception:
                pass
            crit = self._sync_order_wh(v)
            self.refresh_warehouse_badge()
            msg = "تم حفظ الطلب وطرح مواده من المخزن بنجاح."
            if crit:
                crit_lines = "\n".join(
                    f"• {nm}: المتبقي {rem:g} {u} (الحد الحرج {ma:g})" for nm, rem, u, ma in crit
                )
                msg += f"\n\n⚠️ تنبيه مخزن حرج:\n{crit_lines}"
                QMessageBox.warning(self, "تم الحفظ · تنبيه مخزن حرج", msg)
            else:
                QMessageBox.information(self, "تم", msg)
            self.refresh()
        except sqlite3.IntegrityError:
            ans = QMessageBox.question(
                self, "موجود", "رقم الطلب موجود مسبقاً، هل تريد تحديثه؟",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if ans == QMessageBox.StandardButton.Yes:
                self.update_order()
        except Exception as e:
            QMessageBox.critical(self, "خطأ حفظ", str(e))

    def update_order(self) -> None:
        v = self._collect_vals()
        if not v["order_no"].strip():
            QMessageBox.warning(self, "تنبيه", "اختر طلباً أو أدخل رقم الطلب أولاً")
            return
        v["order_date"] = parse_excel_date(v.get("order_date")) or str(date.today())
        v["delivery_date"] = parse_excel_date(v.get("delivery_date"))
        v["mfg_date"] = parse_excel_date(v.get("mfg_date"))
        tot_usd, paid_iqd, paid_usd, rem_usd, rem_iqd, rate = self.calc_total()
        price = _to_float(v["price"])
        mc_val = "0" if v["maliya"].strip() == "لا" else v["maliya_count"]
        mp_val = 0.0 if v["maliya"].strip() == "لا" else _to_float(v["maliya_price"])

        self.db.cur.execute(
            "UPDATE orders SET customer=?,phone=?,governorate=?,doors_count=?,measure=?,model=?,color=?,"
            "jargouba_length=?,jargouba_count=?,kafarat_length=?,kafarat_count=?,jargouba_width=?,lock_type=?,"
            "maliya=?,maliya_count=?,maliya_price=?,price=?,paid=?,paid_currency=?,exchange_rate=?,"
            "mfg_date=?,delivery_date=?,receiver=?,other_details=?,remaining=?,image_path=?,order_date=?,"
            "doors_received=?,jargouba_received=?,kafarat_received=?,jargouba_price=?,kafarat_price=? "
            "WHERE order_no=?",
            (
                v["customer"].strip(), v["phone"], v["governorate"], v["doors_count"],
                v["measure"], v["model"], v["color"], v["jargouba_length"], v["jargouba_count"],
                v["kafarat_length"], v["kafarat_count"], v["jargouba_width"], v["lock_type"],
                v["maliya"], mc_val, mp_val, price, _to_float(v["paid"]), v["paid_currency"], rate,
                v["mfg_date"], v["delivery_date"], v["receiver"], v["other_details"], rem_usd,
                v["image_path"], v["order_date"], v["doors_received"], v["jargouba_received"],
                v["kafarat_received"], _to_float(v["jargouba_price"]), _to_float(v["kafarat_price"]),
                v["order_no"].strip(),
            ),
        )
        self.db.conn.commit()
        try:
            self.db.sync_deposit(v["order_no"].strip(), _to_float(v["paid"]), v["paid_currency"], rate, v["order_date"])
        except Exception:
            pass
        crit = self._sync_order_wh(v)
        self.refresh_warehouse_badge()
        if crit:
            crit_lines = "\n".join(
                f"• {nm}: المتبقي {rem:g} {u} (الحد الحرج {ma:g})" for nm, rem, u, ma in crit
            )
            QMessageBox.warning(self, "تم التحديث · تنبيه مخزن حرج", f"تم التحديث وتعديل المخزن.\n\n⚠️ مواد وصلت للحد الحرج:\n{crit_lines}")
        else:
            QMessageBox.information(self, "تم", "تم التحديث وتحديث خصم المخزن")
        self.refresh()

    def delete_order(self) -> None:
        no = self._get("order_no").strip()
        if not no:
            return
        ans = QMessageBox.question(
            self, "حذف", f"تحذف الطلب {no} ؟",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if ans == QMessageBox.StandardButton.Yes:
            self.db.reverse_order_warehouse_deduction(no)
            self.db.cur.execute("DELETE FROM production_stock WHERE source_order_no=?", (no,))
            self.db.cur.execute("DELETE FROM payment_logs WHERE order_no=?", (no,))
            self.db.cur.execute("DELETE FROM delivery_logs WHERE order_no=?", (no,))
            self.db.cur.execute("DELETE FROM production_logs WHERE order_no=?", (no,))
            self.db.cur.execute("DELETE FROM orders WHERE order_no=?", (no,))
            self.db.conn.commit()
            self.refresh_warehouse_badge()
            self.refresh()
            self.clear_form()

    def search_invoice(self) -> None:
        q = self.search_entry.text().strip()
        m = self.month_entry.text().strip()
        y = self.year_entry.text().strip()
        if not q and not m and not y:
            q = self._get("order_no").strip() or self._get("customer").strip()
        if not q and not m and not y:
            QMessageBox.warning(self, "بحث", "اكتب اسم العميل او رقم الفاتورة، او حدد شهر / سنة")
            return
        if q:
            self.db.cur.execute(f"SELECT {ORDERS_SELECT_COLS} FROM orders WHERE order_no=?", (q,))
            row_exact = self.db.cur.fetchone()
            if row_exact:
                self.refresh()
                self.fill_fields(row_exact)
                self.show_invoice(row_exact, mode="client")
                return
        self.refresh()
        if len(self.visible_order_nos) == 1:
            r = self._fetch_order_row(self.visible_order_nos[0])
            if r:
                self.fill_fields(r)

    def choose_image(self) -> None:
        p, _ = QFileDialog.getOpenFileName(
            self, "اختر صورة الباب", "", "صور (*.jpg *.jpeg *.png *.bmp *.webp);;كل الملفات (*.*)"
        )
        if p:
            self._last_auto_image_path = ""
            self._set_image_preview(p)

    def _set_image_preview(self, path: str, auto_source: str = "") -> None:
        self.current_image_path = path
        if path and os.path.exists(path):
            pix = QPixmap(path).scaled(
                64, 64, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
            self.img_preview.setPixmap(pix)
            if auto_source:
                self.img_status_lbl.setText(f"صورة تلقائية من المخزن ({auto_source})")
            else:
                self.img_status_lbl.setText(f"تم إرفاق: {os.path.basename(path)}")
        else:
            self.img_preview.setPixmap(QPixmap())
            self.img_preview.setText("لا توجد\nصورة")
            self.img_status_lbl.setText("صورة الباب: لا توجد صورة")
        if hasattr(self, "btn_use_wh_img"):
            img_p, src_nm = self.db.resolve_auto_door_image(
                self._get("model").strip(),
                self._get("measure").strip(),
                self._get("color").strip(),
            )
            self.btn_use_wh_img.setVisible(bool(img_p and img_p != self.current_image_path))
            if img_p:
                self.btn_use_wh_img.setText(f"صورة المخزن ({src_nm})")

    def open_options_editor(self) -> None:
        dlg = OptionsEditorDialog(self.db, self)
        dlg.exec()
        for k, cb in self.combos.items():
            cur_val = cb.currentText()
            cb.blockSignals(True)
            cb.clear()
            cb.addItems(self.db.get_opts(k))
            cb.setCurrentText(cur_val)
            cb.blockSignals(False)

    def open_stats(self) -> None:
        StatsDialog(self.db, self).exec()

    def refresh_warehouse_badge(self) -> None:
        if not self.nav_warehouse_btn:
            return
        crit = self.db.get_critical_warehouse_items()
        if crit:
            self.nav_warehouse_btn.setText(f"المخزن ⚠️ ({len(crit)} حرج)")
            self.nav_warehouse_btn.setStyleSheet(
                "color: #BE123C; background-color: #FEF2F2; border: 1px solid #FECACA; "
                "border-radius: 6px; padding: 4px 10px; font-weight: 700;"
            )
        else:
            self.nav_warehouse_btn.setText("المخزن")
            self.nav_warehouse_btn.setStyleSheet("")

    def open_warehouse(self) -> None:
        WarehouseDialog(self.db, self).exec()
        self.refresh_warehouse_badge()

    def open_production_stock(self) -> None:
        ProductionStockDialog(self.db, self).exec()
        self.refresh_warehouse_badge()

    def show_invoice(self, row: Optional[tuple] = None, mode: str = "client") -> None:
        if row is None:
            v = self._collect_vals()
            if not v["order_no"]:
                QMessageBox.warning(self, "فاتورة", "اختر طلب اولا")
                return
            tot_usd, paid_iqd, paid_usd, rem_usd, rem_iqd, rate = self.calc_total()
            row = (
                0, v["order_no"], v["customer"], v["phone"], v["governorate"], v["doors_count"],
                v["measure"], v["model"], v["color"], v["jargouba_length"], v["jargouba_count"],
                v["kafarat_length"], v["kafarat_count"], v["jargouba_width"], v["lock_type"],
                v["maliya"], v["maliya_count"], _to_float(v["maliya_price"]), _to_float(v["price"]),
                _to_float(v["paid"]), v["paid_currency"], rate, v["mfg_date"], v["delivery_date"],
                v["receiver"], v["other_details"], rem_usd, v["image_path"], v["order_date"],
                v["doors_received"], v["jargouba_received"], v["kafarat_received"],
                _to_float(v["jargouba_price"]), _to_float(v["kafarat_price"]),
                "0", "", "",
            )

        row_list = list(row) + [""] * (len(DB_KEYS) - len(row))
        d = dict(zip(DB_KEYS, row_list))
        ono = d["order_no"]
        cust = d["customer"]
        phone = d["phone"]
        gov = d["governorate"]
        dc = d["doors_count"]
        meas = d["measure"]
        mod = d["model"]
        col = d["color"]
        jl = d["jargouba_length"]
        jcount = d["jargouba_count"]
        kf = d["kafarat_length"]
        kcount = d["kafarat_count"]
        jw = d["jargouba_width"]
        lock = d["lock_type"]
        mal = d["maliya"]
        mcount = d["maliya_count"] if str(mal).strip() != "لا" else "0"
        mprice = d["maliya_price"] if str(mal).strip() != "لا" else 0
        price = d["price"]
        paid_in = d["paid"]
        curr = d["paid_currency"] or "د.ع"
        rate = d["exchange_rate"] or 1500
        mfg = d["mfg_date"]
        dele = d["delivery_date"]
        recv = d["receiver"]
        other = d["other_details"]
        rem_usd = d["remaining"] or 0
        img = str(d["image_path"] or "")
        jp = d["jargouba_price"] or 0
        kp = d["kafarat_price"] or 0
        order_date = d["order_date"] or mfg or str(date.today())

        dg = _to_int(d["doors_received"])
        jg = _to_int(d["jargouba_received"])
        kg = _to_int(d["kafarat_received"])
        rem_qty = max(0, (_to_int(dc) - dg) + (_to_int(jcount) - jg) + (_to_int(kcount) - kg))
        status_txt = (
            "تم الاستلام - كلي ✅"
            if rem_qty == 0 and (_to_int(dc) + _to_int(jcount) + _to_int(kcount) > 0)
            else f"المتبقي: {rem_qty} - جزئي"
            if rem_qty > 0
            else "قيد التصنيع"
        )

        has_doors = _to_int(dc) > 0
        has_jargouba = _to_int(jcount) > 0
        has_kafarat = _to_int(kcount) > 0
        if has_doors and has_jargouba and has_kafarat:
            order_type_txt = "ابواب مع جراجيب وكفرات"
        elif has_doors and has_jargouba:
            order_type_txt = "ابواب مع جراجيب"
        elif has_doors and has_kafarat:
            order_type_txt = "ابواب مع كفرات"
        elif has_doors:
            order_type_txt = "ابواب فقط"
        elif has_jargouba and has_kafarat:
            order_type_txt = "جرجوبة مع كفرات"
        elif has_jargouba:
            order_type_txt = "جرجوبة فقط"
        elif has_kafarat:
            order_type_txt = "كفرات فقط"
        else:
            order_type_txt = "طلب"

        doors_meas_txt = meas if has_doors else "-"
        doors_count_txt = dc if has_doors else "-"
        jargouba_len_txt = jl if has_jargouba else "-"
        jargouba_cnt_txt = jcount if has_jargouba else "-"
        kafarat_len_txt = kf if has_kafarat else "-"
        kafarat_cnt_txt = kcount if has_kafarat else "-"
        jargouba_width_txt = jw if has_jargouba else "-"

        try:
            n = _to_float(dc)
            mpp = _to_float(mprice)
            mcc = _to_float(mcount)
            tot_usd = _to_float(price) * n + _to_float(jp) * _to_float(jcount) + _to_float(kp) * _to_float(kcount) + mpp * mcc
            rt = _to_float(rate or 1500) or 1500.0
            if str(curr).strip() == "$":
                paid_usd = _to_float(paid_in)
                paid_iqd = paid_usd * rt
            else:
                paid_iqd = _to_float(paid_in)
                paid_usd = paid_iqd / rt
            rem_iqd = _to_float(rem_usd or 0) * rt
        except Exception:
            tot_usd = _to_float(price)
            paid_usd = 0.0
            paid_iqd = _to_float(paid_in)
            rem_iqd = 0.0
            rt = 1500.0

        wm_path = BASE_DIR / "watermark.png"
        if not wm_path.exists():
            wm_path = Path(os.getcwd()) / "watermark.png"
        wm_html = ""
        if wm_path.exists():
            wm_b64 = img_to_base64(str(wm_path))
            if wm_b64:
                wm_html = f'<img src="{wm_b64}" class="watermark-img">'

        if img and os.path.exists(img):
            b64 = img_to_base64(img)
            img_tag = f'<img src="{b64}" style="width:100%; height:460px; object-fit:contain; display:block;">'
        else:
            img_tag = '<div style="height:460px; display:flex; align-items:center; justify-content:center; color:#999;">لا توجد صورة</div>'

        header_b64 = ""
        for hname in ("header.png", "header.jpg", "header.jpeg", "header.JPG", "header.PNG"):
            full = BASE_DIR / hname
            if full.exists():
                header_b64 = img_to_base64(str(full))
                break
            if os.path.exists(hname):
                header_b64 = img_to_base64(hname)
                break
        if header_b64:
            header_html = f'<div class="header"><img src="{header_b64}" class="header-img"></div>'
        else:
            header_html = '<div class="header" style="height:60px; border:2px dashed red; text-align:center; padding:15px; color:red; font-weight:bold;">⚠️ ما لگيت header.png يم البرنامج</div>'

        deliv_logs = self.db.get_delivery_logs(str(ono))
        pay_logs = self.db.get_payment_logs(str(ono))
        last_receiver_txt = self.db.get_last_receiver_text(str(ono), fallback=str(recv or "")) or "-"
        deliv_second_page = ""
        if mode == "client" and (deliv_logs or pay_logs):
            sec_blocks: list[str] = []
            if deliv_logs:
                rows_html = []
                for idx_b, (_, ddate, rname, bdq, bjq, bkq, bnotes) in enumerate(deliv_logs, start=1):
                    rows_html.append(
                        f"<tr><td>{idx_b}</td><td>{ddate or '-'}</td><td>{rname or '-'}</td>"
                        f"<td>{_to_int(bdq)}</td><td>{_to_int(bjq)}</td><td>{_to_int(bkq)}</td>"
                        f"<td>{bnotes or '-'}</td></tr>"
                    )
                sec_blocks.append(
                    f'<div class="batches-head"><div>سجل وجبات الاستلام — طلب رقم: {ono}</div>'
                    f'<div>اسم العميل: {cust} &nbsp; | &nbsp; المستلم الأخير: {last_receiver_txt}</div></div>'
                    '<table class="batches">'
                    '<tr><th>الوجبة</th><th>التاريخ</th><th>اسم المستلم</th><th>أبواب</th><th>جراجيب</th><th>كفرات</th><th>ملاحظات</th></tr>'
                    + "".join(rows_html)
                    + f'<tr><td colspan="3">المجموع المستلم ({status_txt})</td><td>{dg}</td><td>{jg}</td><td>{kg}</td><td>المتبقي: {rem_qty}</td></tr>'
                    + "</table>"
                )
            if pay_logs:
                pay_rows_html = []
                for idx_p, (_, pdate, pamt, pcurr, prate, pusd, pnotes) in enumerate(pay_logs, start=1):
                    amt_s = f"{_to_float(pamt):,.2f}" if str(pcurr).strip() == "$" else f"{_to_float(pamt):,.0f}"
                    pay_rows_html.append(
                        f"<tr><td>{idx_p}</td><td>{pdate or '-'}</td><td>{amt_s} {pcurr or ''}</td>"
                        f"<td>${_to_float(pusd):,.2f}</td><td>{pnotes or '-'}</td></tr>"
                    )
                sec_blocks.append(
                    f'<div class="batches-head"><div>سجل الدفعات المالية — طلب رقم: {ono}</div>'
                    f'<div>إجمالي المدفوع: ${paid_usd:.2f} &nbsp; | &nbsp; المتبقي: {_to_float(rem_usd):.2f}$</div></div>'
                    '<table class="batches">'
                    '<tr><th>#</th><th>التاريخ</th><th>المبلغ المدفوع</th><th>المعادل ($)</th><th>ملاحظات</th></tr>'
                    + "".join(pay_rows_html)
                    + "</table>"
                )
            deliv_second_page = (
                f'<div class="page page-second">{wm_html}<div class="content">{header_html}'
                + "".join(sec_blocks)
                + "</div></div>"
            )

        if mode == "client":
            title2 = "نسخة العميل - مع الاسعار"
            finance = (
                f'<div class="finance">'
                f'<div>سعر الباب: {price}$ &nbsp; | &nbsp; سعر الجرجوبة: {jp}$ &nbsp; | &nbsp; '
                f'سعر الكفرات: {kp}$ &nbsp; | &nbsp; المالية: {mcount} × {mprice}$ = {_to_float(mcount)*_to_float(mprice):.2f}$ &nbsp; | &nbsp; '
                f'المبلغ الكلي: {tot_usd:.2f}$ &nbsp; | &nbsp; سعر الصرف: {rt:,.0f} د.ع</div>'
                f'<div>العربون: {paid_iqd:,.0f} د.ع = {paid_usd:.2f}$ (عملة العربون: {curr}) &nbsp; | &nbsp; '
                f'الباقي: {_to_float(rem_usd):.2f}$ = {rem_iqd:,.0f} د.ع</div>'
                f'<div>حالة الاستلام: {status_txt} &nbsp; | &nbsp; المستلم: ابواب {dg} - جراجيب {jg} - كفرات {kg} &nbsp; | &nbsp; المتبقي عدد: {rem_qty} &nbsp; | &nbsp; المستلم: {last_receiver_txt}</div>'
                f'</div>'
            )
        else:
            title2 = "نسخة الانتاج - بدون اسعار"
            finance = (
                f'<div class="finance">'
                f'<div>حالة الاستلام: {status_txt} &nbsp; | &nbsp; '
                f'المستلم: ابواب {dg} - جراجيب {jg} - كفرات {kg} &nbsp; | &nbsp; المتبقي عدد: {rem_qty}</div>'
                f'</div>'
            )

        html = f"""
        <html dir="rtl"><head><meta charset="utf-8"><title>فاتورة {ono} - {title2}</title>
        <style>
        @page{{size:A4; margin:0;}} body{{font-family:{FONT_PRINT}; margin:0; background:#fff; font-size:14pt;}}
        .page{{max-width:820px; margin:auto; position:relative; background:#fff; overflow:hidden; min-height:1020px; padding-top:2mm; padding-bottom:0; box-sizing:border-box;}}
        .page-second{{page-break-before:always; break-before:page; margin-top:20px;}}
        .watermark-img{{position:absolute; top:0; left:0; width:100%; height:100%; object-fit:cover; opacity:0.15; z-index:0; pointer-events:none;}}
        .content{{position:relative; z-index:1;}} .header{{position:relative; width:calc(100% - 4mm); height:auto; overflow:hidden; background:#fff; margin:0 2mm 0 2mm;}} .header-img{{width:100%; height:auto; object-fit:contain; display:block;}}
        .top-info{{display:flex; justify-content:space-between; align-items:flex-start; padding:18px 25px 0 25px;}} .right-info{{font-size:17px; font-weight:bold; line-height:1.6; text-align:right; font-family:{FONT_PRINT};}}
        .center-box{{background:linear-gradient(to bottom,#eaf6ff,#a8d8f0); border:1px solid #7fb8d8; border-radius:18px; padding:8px 22px; text-align:center; font-size:20px; font-weight:bold; font-family:{FONT_PRINT}; margin-top:8px;}}
        .left-col{{display:flex; flex-direction:column; align-items:center; gap:8px;}} .left-info-box{{border:2px solid #000; border-radius:10px; padding:12px 14px; font-size:18px; font-weight:bold; line-height:1.9; text-align:center; background:#fff; font-family:{FONT_PRINT}; min-width:210px;}} .left-info-box .num{{font-size:20px;}}
        table.main{{width:calc(100% - 50px); margin:12px 25px 0 25px; border-collapse:collapse;}} table.main th, table.main td{{border:1px solid #000; padding:12px; text-align:center; font-size:18px; font-weight:bold; font-family:{FONT_PRINT};}}
        .img-cell{{width:33%; padding:0; vertical-align:top;}} .receiver-under-img{{margin-top:6px; padding:6px; border:1px solid #000; font-size:16px; font-weight:bold; text-align:center; background:#fff;}}
        .finance{{margin:12px 25px; border:1px solid #000; padding:8px 12px; font-size:16px; font-weight:bold; line-height:1.8; font-family:{FONT_PRINT};}}
        .batches-head{{margin:18px 25px 10px 25px; padding:10px 14px; border:2px solid #000; border-radius:8px; display:flex; justify-content:space-between; font-size:17px; font-weight:bold; background:#f8fafc; font-family:{FONT_PRINT};}}
        table.batches{{width:calc(100% - 50px); margin:8px 25px 18px 25px; border-collapse:collapse;}} table.batches th, table.batches td{{border:1px solid #000; padding:9px 8px; text-align:center; font-size:15px; font-weight:bold; font-family:{FONT_PRINT};}} table.batches th{{background:#eaf6ff;}}
        .other{{padding:10px 25px 10px 25px; color:#d60000; font-weight:bold; font-size:18px; text-align:right; min-height:70px; border-bottom:none; margin:0 25px;}}
        .print-bar{{text-align:center; padding:14px;}}
        @media print{{ body{{ -webkit-print-color-adjust:exact; print-color-adjust:exact; }} .page{{ min-height:1020px; }} .page-second{{ margin-top:0; }} .print-bar, button{{ display:none; }} }}
        </style></head><body>
        <div class="page">{wm_html}<div class="content">{header_html}
        <div class="top-info"><div class="right-info"><div>اسم العميل : {cust}</div><div>الهاتف : {phone}</div><div>المحافظة : {gov}</div><div>نوع الطلب : {order_type_txt}</div></div><div class="center-box">{order_type_txt}</div><div class="left-col"><div class="left-info-box"><div class="num">العدد : {ono}</div><div>تاريخ الطلب : {order_date}</div><div>تاريخ التسليم : {dele}</div></div></div></div>
        <table class="main"><tr><th>المحتوى</th><th>القياس</th><th>العدد</th><th>صورة</th></tr><tr><td>ابعاد الباب</td><td>{doors_meas_txt}</td><td>{doors_count_txt}</td><td rowspan="8" class="img-cell">{img_tag}<div class="receiver-under-img">المستلم : {last_receiver_txt}</div></td></tr><tr><td>طول الجرجوبة</td><td>{jargouba_len_txt}</td><td>{jargouba_cnt_txt}</td></tr><tr><td>طول الكفرات</td><td>{kafarat_len_txt}</td><td>{kafarat_cnt_txt}</td></tr><tr><td>عرض الجرجوبة</td><td>{jargouba_width_txt}</td><td>-</td></tr><tr><td>الموديل</td><td>{mod}</td><td>-</td></tr><tr><td>اللون</td><td>{col}</td><td>-</td></tr><tr><td>نوع الكيلون</td><td>{lock}</td><td>-</td></tr><tr><td>المالية</td><td>{mal}</td><td>{mcount}</td></tr></table>
        {finance}<div class="other">تفاصيل أخرى : {other}</div></div></div>
        {deliv_second_page}
        <div class="print-bar"><button onclick="window.print()">طباعة</button></div>
        </body></html>
        """
        out_path = BASE_DIR / f"invoice_{ono}_{mode}.html"
        out_path.write_text(html, encoding="utf-8")
        webbrowser.open(str(out_path.resolve()))

    def export_to_excel(self) -> None:
        if not HAS_OPENPYXL:
            QMessageBox.warning(self, "مكتبة مفقودة", "يرجى تثبيت openpyxl و Pillow")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "تصدير إلى Excel", "orders.xlsx", "Excel (*.xlsx)"
        )
        if not path:
            return
        try:
            self.db.cur.execute(f"SELECT {ORDERS_SELECT_COLS} FROM orders ORDER BY order_date, id")
            rows = self.db.cur.fetchall()
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "ورقة1"
            ws.views.sheetView[0].rightToLeft = True

            widths = [
                6, 22, 18, 15, 11, 13,
                13, 12, 14, 11,
                13, 12, 13, 13,
                13, 12, 13,
                12, 14, 14, 12, 14, 14, 16, 14,
            ]
            for idx, w in enumerate(widths, start=1):
                ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w

            ws.row_dimensions[1].height = 24
            ws.row_dimensions[2].height = 22

            single_headers = {
                "A1": "",
                "B1": "اسم العميل",
                "C1": "العنوان",
                "D1": "رقم الهاتف",
                "E1": "رقم الطلب",
                "F1": "تاريخ الطلب",
                "R1": "اللون",
                "S1": "السعر الإجمالي",
                "T1": "العربون",
                "U1": "سعر الصرف",
                "V1": "المتبقي",
                "W1": "تاريخ التسليم",
                "X1": "اسم المستلم",
                "Y1": "صوره الباب",
            }
            for ref, label in single_headers.items():
                ws[ref] = label
                col_letter = ref[:-1]
                ws.merge_cells(f"{col_letter}1:{col_letter}2")

            ws["G1"] = "تفاصيل الأبواب"
            ws.merge_cells("G1:J1")
            ws["G2"] = "قياس الأبواب"
            ws["H2"] = "عدد الأبواب"
            ws["I2"] = "الموديل"
            ws["J2"] = "السعر($)"

            ws["K1"] = "تفاصيل الجراجيب"
            ws.merge_cells("K1:N1")
            ws["K2"] = "طول الجرجوب"
            ws["L2"] = "عرض جرجوبة"
            ws["M2"] = "عدد الجراجيب"
            ws["N2"] = "سعر الجرجوبة"

            ws["O1"] = "تفاصيل الكفرات"
            ws.merge_cells("O1:Q1")
            ws["O2"] = "طول الكفرات"
            ws["P2"] = "عدد الكفرات"
            ws["Q2"] = "سعر الكفرات"

            thin = Side(border_style="thin", color="000000")
            border = Border(top=thin, left=thin, bottom=thin, right=thin)
            header_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
            header_font = XlFont(name="Tahoma", size=11, bold=True, color="000000")
            data_font = XlFont(name="Tahoma", size=10, color="000000")
            center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

            for r in range(1, 3):
                for c in range(1, 26):
                    cell = ws.cell(row=r, column=c)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = center_align
                    cell.border = border

            for i, r in enumerate(rows, start=1):
                row_num = i + 2
                d = dict(zip(DB_KEYS, list(r) + [""] * (len(DB_KEYS) - len(r))))
                mal_flag = str(d.get("maliya") or "نعم").strip()
                mal_sub = 0.0 if mal_flag == "لا" else _to_float(d.get("maliya_price")) * _to_float(d.get("maliya_count"))
                tot = (
                    _to_float(d.get("price")) * _to_float(d.get("doors_count"))
                    + _to_float(d.get("jargouba_price")) * _to_float(d.get("jargouba_count"))
                    + _to_float(d.get("kafarat_price")) * _to_float(d.get("kafarat_count"))
                    + mal_sub
                )
                curr = str(d.get("paid_currency") or "د.ع").strip()
                rate = _to_float(d.get("exchange_rate") or 1500) or 1500.0
                paid_in = _to_float(d.get("paid"))
                paid_usd = paid_in if curr == "$" else (paid_in / rate)
                rem = tot - paid_usd

                row_vals = [
                    i,
                    d.get("customer") or "",
                    d.get("governorate") or "-",
                    d.get("phone") or "-",
                    d.get("order_no") or "",
                    parse_excel_date(d.get("order_date")) or "-",
                    d.get("measure") or "-",
                    _to_int(d.get("doors_count")),
                    d.get("model") or "-",
                    _to_float(d.get("price")),
                    d.get("jargouba_length") or "-",
                    d.get("jargouba_width") or "-",
                    _to_int(d.get("jargouba_count")),
                    _to_float(d.get("jargouba_price")) if _to_float(d.get("jargouba_price")) > 0 else "-",
                    d.get("kafarat_length") or "-",
                    _to_int(d.get("kafarat_count")),
                    _to_float(d.get("kafarat_price")) if _to_float(d.get("kafarat_price")) > 0 else "-",
                    d.get("color") or "-",
                    round(tot, 2),
                    paid_in,
                    "-" if curr == "$" else rate,
                    round(rem, 2),
                    parse_excel_date(d.get("delivery_date")) or "-",
                    d.get("receiver") or "-",
                    "",
                ]
                for col_num, val in enumerate(row_vals, start=1):
                    cell = ws.cell(row=row_num, column=col_num, value=val)
                    cell.font = data_font
                    cell.alignment = center_align
                    cell.border = border

                img_path = str(d.get("image_path") or "")
                has_img = bool(img_path and os.path.exists(img_path))
                ws.row_dimensions[row_num].height = 54 if has_img else 24
                if has_img:
                    try:
                        xl_img = OpenpyxlImage(img_path)
                        xl_img.width = 58
                        xl_img.height = 58
                        ws.add_image(xl_img, f"Y{row_num}")
                    except Exception:
                        pass

            wb.save(path)
            QMessageBox.information(self, "تم", f"تم تصدير {len(rows)} طلب")
        except Exception as e:
            QMessageBox.critical(self, "خطأ", str(e))

    def import_from_excel(self) -> None:
        if not HAS_OPENPYXL:
            QMessageBox.warning(self, "مكتبة مفقودة", "يرجى تثبيت openpyxl و Pillow")
            return
        path, _ = QFileDialog.getOpenFileName(
            self, "استيراد من Excel", "", "Excel (*.xlsx *.xls)"
        )
        if not path:
            return
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            ws = wb.active

            row_images: dict[int, str] = {}
            IMAGES_DIR.mkdir(parents=True, exist_ok=True)
            for img_idx, img in enumerate(getattr(ws, "_images", [])):
                try:
                    anchor = img.anchor
                    row_0 = anchor._from.row if hasattr(anchor, "_from") else None
                    if row_0 is not None:
                        img_bytes = img._data()
                        ext = getattr(img, "format", "png") or "png"
                        out_p = IMAGES_DIR / f"import_{int(datetime.now().timestamp())}_{row_0}_{img_idx}.{ext}"
                        out_p.write_bytes(img_bytes)
                        row_images[row_0 + 1] = str(out_p)
                except Exception:
                    pass

            added = updated = skipped = 0
            for row_num, row in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
                if len(row) < 24:
                    row = list(row) + [""] * (24 - len(row))
                order_no = clean_excel(row[4])
                if not order_no:
                    skipped += 1
                    continue
                cust = clean_excel(row[1])
                gov = clean_excel(row[2])
                phone = clean_excel(row[3])
                order_date = parse_excel_date(row[5])
                measure = clean_excel(row[6])
                dc = str(int(to_num_excel(row[7])))
                model = clean_excel(row[8])
                price = to_num_excel(row[9])
                jl = str(to_num_excel(row[10]))
                jw = str(to_num_excel(row[11]))
                jc = str(int(to_num_excel(row[12])))
                jp = to_num_excel(row[13])
                kf = str(to_num_excel(row[14]))
                kc = str(int(to_num_excel(row[15])))
                kp = to_num_excel(row[16])
                color = clean_excel(row[17])
                paid = to_num_excel(row[19])
                rate_raw = to_num_excel(row[20])
                is_usd = rate_raw <= 0
                paid_curr = "$" if is_usd else "د.ع"
                rate = 1500.0 if is_usd else rate_raw
                dele = parse_excel_date(row[22])
                recv = clean_excel(row[23])

                tot_usd = price * _to_float(dc) + jp * _to_float(jc) + kp * _to_float(kc)
                paid_usd = paid if is_usd else (paid / rate)
                rem_usd = tot_usd - paid_usd
                img_path = row_images.get(row_num, "")

                exists = self.db.cur.execute("SELECT id, image_path FROM orders WHERE order_no=?", (order_no,)).fetchone()
                if exists:
                    final_img = img_path or (exists[1] or "")
                    self.db.cur.execute(
                        "UPDATE orders SET customer=?,governorate=?,phone=?,order_date=?,measure=?,doors_count=?,"
                        "model=?,price=?,jargouba_length=?,jargouba_width=?,jargouba_count=?,jargouba_price=?,"
                        "kafarat_length=?,kafarat_count=?,kafarat_price=?,color=?,paid=?,paid_currency=?,"
                        "exchange_rate=?,delivery_date=?,receiver=?,remaining=?,mfg_date=?,image_path=? WHERE order_no=?",
                        (
                            cust, gov, phone, order_date, measure, dc, model, price,
                            jl, jw, jc, jp, kf, kc, kp, color, paid, paid_curr, rate,
                            dele, recv, rem_usd, order_date, final_img, order_no,
                        ),
                    )
                    updated += 1
                else:
                    self.db.cur.execute(
                        "INSERT INTO orders (order_no,customer,phone,governorate,doors_count,measure,model,color,"
                        "jargouba_length,jargouba_count,kafarat_length,kafarat_count,jargouba_width,lock_type,"
                        "maliya,maliya_count,maliya_price,price,paid,paid_currency,exchange_rate,mfg_date,"
                        "delivery_date,receiver,other_details,remaining,image_path,order_date,doors_received,"
                        "jargouba_received,kafarat_received,jargouba_price,kafarat_price) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                        (
                            order_no, cust, phone, gov, dc, measure, model, color,
                            jl, jc, kf, kc, jw, "", "نعم", "0", 0.0, price, paid, paid_curr,
                            rate, order_date, dele, recv, "", rem_usd, img_path, order_date,
                            "0", "0", "0", jp, kp,
                        ),
                    )
                    added += 1

            self.db.conn.commit()
            self.refresh()
            QMessageBox.information(
                self, "تم", f"تم اضافة {added} جديد\nتم تحديث {updated} موجود\nتم تخطي {skipped} فارغ"
            )
        except Exception as e:
            QMessageBox.critical(self, "خطأ بالاستيراد", str(e))


def main() -> None:
    app = QApplication(sys.argv)
    app.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
    app.setFont(QFont("Segoe UI", 12))
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    try:
        main()
    except Exception:
        err = traceback.format_exc()
        print(err)
        try:
            app = QApplication.instance() or QApplication(sys.argv)
            QMessageBox.critical(None, "خطأ بالبرنامج", err)
        except Exception:
            pass
