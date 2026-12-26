"""
شركه عطاء الوارث - مصنع الابواب - برنامج الفواتير
الواجهة الحديثة بـ PyQt6 (Python 3.11 - RTL) مربوطة مباشرة بقاعدة البيانات doors.db الحالية
مع الحفاظ الكامل على جميع الجداول، القوائم، الإحصائيات، الفواتير (header.png / watermark.png)،
واستيراد/تصدير Excel (.xlsx).
"""

from __future__ import annotations

import ctypes
import base64
import gzip
import hashlib
import hmac
import json
import os
import re
import secrets
import shutil
import sqlite3
import sys
import tempfile
import traceback
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Optional
from PyQt6.QtCore import QBuffer, QByteArray, QDate, QEvent, QIODevice, QPoint, QRect, QRectF, Qt, QThread, QTimer, pyqtSignal
from PyQt6.QtGui import QAction, QColor, QFont, QIcon, QImage, QPainter, QPalette, QPen, QPixmap
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QAbstractSpinBox,
    QApplication,
    QCalendarWidget,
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
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QToolTip,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

try:
    import openpyxl
    from openpyxl.drawing.image import Image as OpenpyxlImage
    from openpyxl.styles import Alignment, Border, Font as XlFont, PatternFill, Side
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
    BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", BASE_DIR))
else:
    try:
        BASE_DIR = Path(__file__).resolve().parent
    except Exception:
        BASE_DIR = Path(os.getcwd())
    BUNDLE_DIR = BASE_DIR


def resource_path(filename: str) -> Path:
    p_local = BASE_DIR / filename
    if p_local.exists():
        return p_local
    p_bundle = BUNDLE_DIR / filename
    if p_bundle.exists():
        return p_bundle
    return p_local


def find_app_logo() -> Optional[Path]:
    for fname in ("logo.ico", "logo.png"):
        p = resource_path(fname)
        if p.exists():
            return p
    return None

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

ROLE_LABELS: dict[str, str] = {
    "admin": "مدير النظام (صلاحيات كاملة)",
    "warehouse": "حساب مخصص (مخزن سابقاً)",
    "delivery_prod": "حساب مخصص (تسليم وإنتاج سابقاً)",
    "custom": "حساب مخصص (يحدده المدير)",
}

PERM_ITEMS: list[tuple[str, str]] = [
    ("orders_view", "عرض الطلبات والبحث"),
    ("orders_edit", "تسجيل وتعديل الطلبات"),
    ("orders_delete", "حذف الطلبات"),
    ("finance_view", "عرض الأسعار والمالية والدولار"),
    ("payments", "تسليم الدفعات المالية"),
    ("production", "تسجيل كمية الإنتاج"),
    ("delivery", "تسجيل قائمة الاستلام"),
    ("siraj", "تأكيد البيع في برنامج السراج"),
    ("warehouse", "إدارة المخزن"),
    ("production_stock", "إدارة الإنتاج المخزني (الفائض)"),
    ("stats", "التقارير وكشوفات الإنتاج"),
    ("alerts", "فحص التنبيهات"),
    ("lists", "تعديل القوائم المنسدلة"),
    ("print_client", "طباعة فاتورة للعميل"),
    ("print_prod", "طباعة استمارة الإنتاج"),
    ("export_excel", "استيراد وتصدير Excel"),
    ("users_admin", "إدارة المستخدمين والمزامنة السحابية"),
]


def default_perms_for_role(role: str) -> dict[str, bool]:
    r = str(role or "custom").strip()
    if r == "admin":
        return {k: True for k, _ in PERM_ITEMS}
    if r == "warehouse":
        allowed = {"orders_view", "warehouse", "production_stock", "stats", "alerts"}
        return {k: (k in allowed) for k, _ in PERM_ITEMS}
    if r == "delivery_prod":
        allowed = {"orders_view", "production", "delivery", "production_stock", "alerts", "print_prod", "stats"}
        return {k: (k in allowed) for k, _ in PERM_ITEMS}
    return {k: (k in {"orders_view", "alerts"}) for k, _ in PERM_ITEMS}
def validate_delivery(order_qty, made_qty, delivered_qty, name):
    # التصنيع مفتوح - ما نفحصه
    # التسليم فقط: لازم <= الطلب و <= التصنيع
    try:
        order_qty = int(order_qty or 0)
        made_qty = int(made_qty or 0)
        delivered_qty = int(delivered_qty or 0)
    except:
        return True
    if delivered_qty > order_qty:
        raise ValueError(f"تسليم {name} ({delivered_qty}) أكبر من الطلب ({order_qty}) - مرفوض")
    if delivered_qty > made_qty:
        raise ValueError(f"تسليم {name} ({delivered_qty}) أكبر من التصنيع ({made_qty}) - شلون تسلم شي ما مصنعه؟")
    return True

def validate_all_deliveries(order_data: dict):
    # order_data هو قاموس الطلب
    validate_delivery(order_data.get("doors_count"), order_data.get("doors_made"), order_data.get("doors_received"), "الأبواب")
    validate_delivery(order_data.get("jargouba_count"), order_data.get("jargouba_made"), order_data.get("jargouba_received"), "الجارجوبة")
    validate_delivery(order_data.get("kafarat_count"), order_data.get("kafarat_made"), order_data.get("kafarat_received"), "الكفرات")

def now_iso_utc() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="milliseconds").replace("+00:00", "Z")


def hash_password_pbkdf2(password: str, salt_hex: Optional[str] = None) -> tuple[str, str]:
    salt_b = bytes.fromhex(salt_hex) if salt_hex else secrets.token_bytes(16)
    digest = hashlib.sha256(salt_b + str(password).encode("utf-8")).hexdigest()
    return digest, salt_b.hex()

def verify_password_pbkdf2(password: str, stored_hash: str, salt_hex: str) -> bool:
    if not stored_hash or not salt_hex:
        return False
    try:
        sh = str(stored_hash).strip().lower()
        if len(sh) == 128:
            # Node.js crypto.scryptSync(password, saltHex, 64) compatibility
            derived = hashlib.scrypt(
                str(password).encode("utf-8"),
                salt=str(salt_hex).encode("utf-8"),
                n=16384,
                r=8,
                p=1,
                dklen=64,
            )
            return hmac.compare_digest(derived.hex(), sh)
        calc_hex, _ = hash_password_pbkdf2(password, salt_hex)
        return hmac.compare_digest(calc_hex, sh)
    except Exception:
        return False


def parse_length_meters(raw: object) -> float:
    cleaned = str(raw or "").strip()
    if not cleaned or cleaned in ("—", "-"):
        return 0.0
    cleaned = cleaned.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")).replace("×", "*")
    parts = cleaned.split("*")
    target = parts[-1] if len(parts) > 1 else parts[0]
    m = re.search(r"(\d+(?:\.\d+)?)", target)
    if not m:
        return 0.0
    val = float(m.group(1) or 0)
    if val <= 0:
        return 0.0
    return val if val < 15 else val / 100.0


def compress_image_to_local_jpeg(
    src_path: str,
    dest_dir: Path,
    prefix: str = "img",
    max_dim: int = 800,
    max_bytes: int = 80 * 1024,
) -> str:
    dest_dir.mkdir(parents=True, exist_ok=True)
    img = QImage(src_path)
    if img.isNull():
        ext = Path(src_path).suffix or ".jpg"
        out_p = dest_dir / f"{prefix}_{int(datetime.now().timestamp())}_{secrets.token_hex(3)}{ext}"
        shutil.copy2(src_path, out_p)
        return str(out_p)
    if img.width() > max_dim or img.height() > max_dim:
        img = img.scaled(
            max_dim,
            max_dim,
            Qt.AspectRatioMode.KeepAspectRatio,
            Qt.TransformationMode.SmoothTransformation,
        )
    best_bytes = b""
    for q in (82, 72, 62, 52, 42, 34, 26):
        ba = QByteArray()
        buf = QBuffer(ba)
        buf.open(QIODevice.OpenModeFlag.WriteOnly)
        img.save(buf, "JPG", q)
        buf.close()
        raw = bytes(ba)
        best_bytes = raw
        if len(raw) <= max_bytes:
            break
    out_p = dest_dir / f"{prefix}_{int(datetime.now().timestamp())}_{secrets.token_hex(3)}.jpg"
    out_p.write_bytes(best_bytes)
    return str(out_p)


def image_path_to_data_url(path: str, max_bytes: int = 90 * 1024) -> str:
    p_str = str(path or "").strip()
    if not p_str:
        return ""
    if p_str.startswith("data:image/"):
        return p_str
    if not os.path.exists(p_str):
        return ""
    try:
        raw = Path(p_str).read_bytes()
        if len(raw) <= max_bytes:
            ext = Path(p_str).suffix.lower().lstrip(".")
            mime = "image/png" if ext == "png" else ("image/webp" if ext == "webp" else "image/jpeg")
            return f"data:{mime};base64,{base64.b64encode(raw).decode('ascii')}"
        img = QImage(p_str)
        if img.isNull():
            return ""
        if img.width() > 800 or img.height() > 800:
            img = img.scaled(800, 800, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
        best = b""
        for q in (75, 62, 48, 35, 25):
            ba = QByteArray()
            buf = QBuffer(ba)
            buf.open(QIODevice.OpenModeFlag.WriteOnly)
            img.save(buf, "JPG", q)
            buf.close()
            best = bytes(ba)
            if len(best) <= max_bytes:
                break
        return f"data:image/jpeg;base64,{base64.b64encode(best).decode('ascii')}"
    except Exception:
        return ""


def data_url_to_local_file(data_url: str, dest_dir: Path, filename_hint: str) -> str:
    s = str(data_url or "").strip()
    if not s.startswith("data:image/") or "," not in s:
        return ""
    try:
        header, b64 = s.split(",", 1)
        raw = base64.b64decode(b64)
        dest_dir.mkdir(parents=True, exist_ok=True)
        ext = ".png" if "png" in header else (".webp" if "webp" in header else ".jpg")
        safe_hint = re.sub(r"[^A-Za-z0-9_-]", "_", filename_hint) or "sync"
        out_p = dest_dir / f"{safe_hint}{ext}"
        out_p.write_bytes(raw)
        return str(out_p)
    except Exception:
        return ""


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

DEFAULT_TRIM_BOM_RULES: list[tuple[str, str, str, float, float]] = [
    # (sync_uid, trim_type, calc_mode, max_length_cm [0 = open-ended / meter], veneer_qty)
    ("trim-jar-set-210", "jarjooba", "set", 210.0, 2.0),
    ("trim-jar-set-240", "jarjooba", "set", 240.0, 2.0),
    ("trim-jar-set-270", "jarjooba", "set", 270.0, 2.5),
    ("trim-jar-set-open", "jarjooba", "set", 0.0, 3.0),
    ("trim-cov-set-230", "covers", "set", 230.0, 3.0),
    ("trim-cov-set-250", "covers", "set", 250.0, 3.25),
    ("trim-cov-set-300", "covers", "set", 300.0, 3.8),
    ("trim-cov-set-open", "covers", "set", 0.0, 4.0),
    ("trim-jar-meter", "jarjooba", "meter", 0.0, 0.4),
    ("trim-cov-meter", "covers", "meter", 0.0, 0.3),
]

_ARABIC_DIGITS_MAP = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def normalize_digits(raw: str) -> str:
    return str(raw or "").translate(_ARABIC_DIGITS_MAP)


def is_cnc_model(model: str) -> bool:
    s = normalize_digits(str(model or "").strip())
    return bool(re.search(r"cnc-(?:[hl]-)?[0-9A-Za-z\u0600-\u06FF]", s, re.IGNORECASE))


def cnc_model_bracket(model: str) -> str:
    s = normalize_digits(str(model or "").strip()).upper()
    if re.search(r"(?:^|[\s_-])CNC-H(?:-|$)", s):
        return "large"
    if re.search(r"(?:^|[\s_-])CNC-L(?:-|$)", s):
        return "small"
    return ""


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
    e = re.sub(r"\s+", " ", str(edge_name or "").strip())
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
        self.db_path = Path(db_path)
        self.conn = sqlite3.connect(str(self.db_path))
        self.cur = self.conn.cursor()
        self._init_schema()

    def backup_to(self, target_path: Path) -> int:
        """Create a consistent atomic SQLite backup using sqlite3 backup API."""
        tgt = Path(target_path)
        tgt.parent.mkdir(parents=True, exist_ok=True)
        self.conn.commit()
        dest_conn = sqlite3.connect(str(tgt))
        try:
            self.conn.backup(dest_conn)
            dest_conn.commit()
        finally:
            dest_conn.close()
        return int(tgt.stat().st_size)

    def restore_from(self, source_path: Path) -> tuple[bool, str]:
        """Validate a SQLite backup, save an automatic safety copy, and restore cleanly."""
        src = Path(source_path)
        if not src.exists() or not src.is_file():
            return False, "ملف النسخة الاحتياطية غير موجود."
        try:
            test_conn = sqlite3.connect(str(src))
            try:
                chk = test_conn.execute("PRAGMA integrity_check").fetchone()
                if not chk or str(chk[0]).lower() != "ok":
                    return False, "ملف النسخة الاحتياطية تالف أو غير صالح."
                has_orders = test_conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table' AND name='orders'"
                ).fetchone()
                if not has_orders:
                    return False, "هذا الملف لا يحتوي على جداول برنامج الأبواب (جدول الطلبات غير موجود)."
            finally:
                test_conn.close()
        except Exception as e:
            return False, f"تعذّر قراءة ملف النسخة الاحتياطية: {e}"

        ts_tag = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        safety_bak = self.db_path.parent / f"{self.db_path.stem}_before_restore_{ts_tag}.db"
        try:
            self.backup_to(safety_bak)
        except Exception:
            pass

        try:
            self.conn.close()
        except Exception:
            pass
        shutil.copy2(str(src), str(self.db_path))
        self.conn = sqlite3.connect(str(self.db_path))
        self.cur = self.conn.cursor()
        self._init_schema()
        # Reset sync hash caches so next sync reconciles safely with server/mobile
        self.set_setting("cloud_sync_pushed_hashes", "")
        self.set_setting("cloud_sync_last_hash", "")
        self.set_setting("cloud_sync_remote_ts", "")
        return True, f"تمت استعادة النسخة الاحتياطية بنجاح.\n(حُفظت نسخة أمان سابقة باسم: {safety_bak.name})"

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
            "updated_at",
        ]:
            try:
                self.cur.execute(f"ALTER TABLE orders ADD COLUMN {_col} TEXT DEFAULT ''")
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
            "notes TEXT,"
            "sync_uid TEXT DEFAULT '')"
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
            "notes TEXT,"
            "sync_uid TEXT DEFAULT '')"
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
            "notes TEXT,"
            "sync_uid TEXT DEFAULT '',"
            "updated_at TEXT DEFAULT '')"
        )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS production_stock_movements ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "stock_id INTEGER,"
            "move_type TEXT,"
            "qty INTEGER DEFAULT 0,"
            "move_date TEXT,"
            "ref_order_no TEXT,"
            "notes TEXT,"
            "sync_uid TEXT DEFAULT '')"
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
            "notes TEXT,"
            "sync_uid TEXT DEFAULT '')"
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
            "notes TEXT,"
            "updated_at TEXT DEFAULT '')"
        )
        for _wcol in [
            "category TEXT DEFAULT 'shared'",
            "item_kind TEXT DEFAULT ''",
            "default_veneer TEXT DEFAULT ''",
            "default_edge_band TEXT DEFAULT ''",
            "image_path TEXT DEFAULT ''",
            "item_code TEXT DEFAULT ''",
            "updated_at TEXT DEFAULT ''",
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
            "notes TEXT,"
            "sync_uid TEXT DEFAULT '')"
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
            "qty_per_door REAL DEFAULT 0,"
            "sync_uid TEXT DEFAULT '',"
            "updated_at TEXT DEFAULT '')"
        )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS users ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "username TEXT UNIQUE NOT NULL,"
            "full_name TEXT DEFAULT '',"
            "password_hash TEXT NOT NULL,"
            "password_salt TEXT NOT NULL,"
            "role TEXT NOT NULL DEFAULT 'delivery_prod',"
            "permissions_json TEXT NOT NULL DEFAULT '{}',"
            "max_usage INTEGER DEFAULT 0,"
            "usage_count INTEGER DEFAULT 0,"
            "is_active INTEGER DEFAULT 1,"
            "last_login TEXT DEFAULT '',"
            "created_at TEXT DEFAULT '',"
            "updated_at TEXT DEFAULT '')"
        )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS cnc_models ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "name TEXT UNIQUE NOT NULL,"
            "size_bracket TEXT NOT NULL DEFAULT 'large',"
            "default_veneer TEXT NOT NULL DEFAULT '',"
            "image_path TEXT DEFAULT '',"
            "notes TEXT DEFAULT '',"
            "updated_at TEXT DEFAULT '')"
        )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS trim_bom_rules ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "trim_type TEXT NOT NULL,"
            "calc_mode TEXT NOT NULL,"
            "max_length_cm REAL DEFAULT 0,"
            "veneer_qty REAL DEFAULT 0,"
            "sync_uid TEXT DEFAULT '',"
            "updated_at TEXT DEFAULT '')"
        )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS sync_tombstones ("
            "kind TEXT NOT NULL,"
            "key TEXT NOT NULL,"
            "deleted_at TEXT NOT NULL,"
            "PRIMARY KEY (kind, key))"
        )
        for _tbl, _coldef in [
            ("production_logs", "sync_uid TEXT DEFAULT ''"),
            ("delivery_logs", "sync_uid TEXT DEFAULT ''"),
            ("payment_logs", "sync_uid TEXT DEFAULT ''"),
            ("warehouse_movements", "sync_uid TEXT DEFAULT ''"),
            ("production_stock", "sync_uid TEXT DEFAULT ''"),
            ("production_stock", "updated_at TEXT DEFAULT ''"),
            ("production_stock_movements", "sync_uid TEXT DEFAULT ''"),
            ("bom_rules", "sync_uid TEXT DEFAULT ''"),
            ("bom_rules", "updated_at TEXT DEFAULT ''"),
            ("users", "updated_at TEXT DEFAULT ''"),
        ]:
            try:
                self.cur.execute(f"ALTER TABLE {_tbl} ADD COLUMN {_coldef}")
            except Exception:
                pass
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
        self.cur.execute("SELECT COUNT(*) FROM trim_bom_rules")
        if (self.cur.fetchone() or [0])[0] == 0:
            for suid, ttype, cmode, mlen, vqty in DEFAULT_TRIM_BOM_RULES:
                self.cur.execute(
                    "INSERT INTO trim_bom_rules (trim_type, calc_mode, max_length_cm, veneer_qty, sync_uid, updated_at) "
                    "VALUES (?,?,?,?,?,?)",
                    (ttype, cmode, mlen, vqty, suid, ""),
                )
        self.cur.execute(
            "CREATE TABLE IF NOT EXISTS lock_types ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "name TEXT UNIQUE NOT NULL,"
            "qty REAL DEFAULT 0,"
            "min_alert REAL DEFAULT 0,"
            "image_path TEXT DEFAULT '',"
            "notes TEXT DEFAULT '',"
            "sync_uid TEXT DEFAULT '',"
            "updated_at TEXT DEFAULT '')"
        )
        self.conn.commit()
        self._migrate_edge_links_to_veneers()

        defaults = {
            "model": ["CNC-H-01", "CNC-L-01", "CNC-01", "CNC-02", "XING-01", "AGI-001", "موديل كلاسيك", "موديل تركي"],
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

        # Seed lock_types catalog from existing dropdown_options['lock_type'] if empty
        self.cur.execute("SELECT COUNT(*) FROM lock_types")
        if (self.cur.fetchone() or [0])[0] == 0:
            existing_locks = [
                str(r[0] or "").strip()
                for r in self.cur.execute("SELECT val FROM dropdown_options WHERE cat='lock_type' ORDER BY id ASC").fetchall()
                if str(r[0] or "").strip()
            ]
            if not existing_locks:
                existing_locks = ["كيلون نوع 1", "كيلون نوع 2", "كيلون تركي", "بدون"]
            if "بدون" not in existing_locks:
                existing_locks.append("بدون")
            for lname in existing_locks:
                suid = f"lock-{secrets.token_hex(4)}"
                self.cur.execute(
                    "INSERT OR IGNORE INTO lock_types (name, qty, min_alert, image_path, notes, sync_uid, updated_at) "
                    "VALUES (?,?,?,?,?,?,?)",
                    (lname, 0.0, 0.0, "", "", suid, ""),
                )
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
        # العربون = الدفعة الأولى في payment_logs (مع حماية تعدد الدفعات من الاستبدال)
        ono = str(order_no or "").strip()
        if not ono:
            return
        rows = self.get_payment_logs(ono)
        dep_amt = _to_float(deposit_amount)
        rt = _to_float(rate) or 1500.0
        dep_usd = dep_amt if str(currency).strip() == "$" else (dep_amt / rt if dep_amt else 0.0)
        if len(rows) > 1:
            # توجد عدة دفعات مسجلة: لا نمسح أو نضاعف الدفعة الأولى؛ نُبقي حقل orders.paid متطابقاً مع المجموع الحقيقي
            true_usd = sum(_to_float(r[5]) for r in rows)
            true_paid = true_usd if str(currency).strip() == "$" else round(true_usd * rt)
            self.cur.execute("UPDATE orders SET paid=? WHERE order_no=?", (true_paid, ono))
            self.conn.commit()
            return
        if rows:
            first_id = rows[0][0]
            if dep_amt <= 0:
                self.cur.execute("DELETE FROM payment_logs WHERE id=?", (first_id,))
            else:
                self.cur.execute(
                    "UPDATE payment_logs SET amount=?, currency=?, exchange_rate=?, amount_usd=? WHERE id=?",
                    (dep_amt, currency, rt, round(dep_usd, 2), first_id),
                )
        else:
            if dep_amt > 0:
                self.cur.execute(
                    "INSERT INTO payment_logs (order_no, pay_date, amount, currency, exchange_rate, amount_usd, notes) "
                    "VALUES (?,?,?,?,?,?,?)",
                    (ono, pay_date or str(date.today()), dep_amt, currency, rt, round(dep_usd, 2), "عربون / دفعة مسجلة مسبقاً"),
                )
        self.conn.commit()

    def transfer_surplus_to_stock(self, order_no: str):
        ono = str(order_no or "").strip()
        if not ono:
            return
        self.cur.execute(
            "SELECT doors_count, jargouba_count, kafarat_count, measure, model, color, jargouba_length, kafarat_length "
            "FROM orders WHERE order_no=?",
            (ono,),
        )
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
        surplus = [
            ("باب", meas, col, mod, max(0, pd - dn)),
            ("جرجوبة", jlen or "210", col, "", max(0, pj - jn)),
            ("كفرات", klen or "230", col, "", max(0, pk - kn)),
        ]
        for typ, ms, cl, md, raw_qty in surplus:
            self.cur.execute(
                "SELECT id, qty FROM production_stock WHERE source_order_no=? AND item_type=? AND measure=? AND color=? AND model=?",
                (ono, typ, ms, cl, md),
            )
            ex = self.cur.fetchone()
            if ex:
                sid = ex[0]
                mvs = self.cur.execute(
                    "SELECT move_type, qty FROM production_stock_movements WHERE stock_id=?",
                    (sid,),
                ).fetchall()
                was_deleted_or_edited = any(str(mt) in ("مسح", "تعديل جرد") for mt, _ in mvs)
                if was_deleted_or_edited:
                    continue
                used_qty = sum(_to_int(mq) for mt, mq in mvs if str(mt) == "استخدام لطلب")
                target_qty = max(0, raw_qty - used_qty)
                if _to_int(ex[1]) != target_qty:
                    self.cur.execute("UPDATE production_stock SET qty=? WHERE id=?", (target_qty, sid))
            elif raw_qty > 0:
                self.cur.execute(
                    "INSERT INTO production_stock (item_type, measure, color, model, qty, source_order_no, created_date, notes, updated_at) "
                    "VALUES (?,?,?,?,?,?,?,?,?)",
                    (typ, ms, cl, md, raw_qty, ono, str(date.today()), "فائض بعد التسليم الكلي", now_iso_utc()),
                )
        self.conn.commit()

    def get_production_stock(self):
        self.cur.execute(
            "SELECT id, item_type, measure, color, model, qty, source_order_no, created_date "
            "FROM production_stock WHERE qty>0 ORDER BY created_date DESC, item_type, measure, color, model"
        )
        return self.cur.fetchall()

    def get_production_stock_full(self):
        self.cur.execute(
            "SELECT id, item_type, measure, color, model, qty, source_order_no, created_date, COALESCE(notes,'') "
            "FROM production_stock WHERE qty>0 ORDER BY created_date DESC, item_type, measure, color, model"
        )
        return self.cur.fetchall()

    def add_manual_production_stock(
        self,
        item_type: str,
        measure: str,
        color: str,
        model: str,
        qty: int,
        source_label: str = "إدخال يدوي",
        created_date: str = "",
        notes: str = "",
    ) -> int:
        q_i = max(0, _to_int(qty))
        if q_i <= 0:
            return 0
        now_ts = now_iso_utc()
        dt_s = str(created_date or date.today()).strip() or str(date.today())
        suid = f"ps-m-{int(time.time() * 1000)}-{q_i}"
        self.cur.execute(
            "INSERT INTO production_stock (item_type, measure, color, model, qty, source_order_no, created_date, notes, sync_uid, updated_at) "
            "VALUES (?,?,?,?,?,?,?,?,?,?)",
            (
                str(item_type or "باب").strip(),
                str(measure or "").strip(),
                str(color or "").strip(),
                str(model or "").strip(),
                q_i,
                str(source_label or "إدخال يدوي").strip(),
                dt_s,
                str(notes or "").strip(),
                suid,
                now_ts,
            ),
        )
        sid = int(self.cur.lastrowid or 0)
        self.cur.execute(
            "INSERT INTO production_stock_movements (stock_id, move_type, qty, move_date, ref_order_no, notes, sync_uid) "
            "VALUES (?,?,?,?,?,?,?)",
            (sid, "إدخال يدوي", q_i, dt_s, str(source_label or "إدخال يدوي").strip(), str(notes or "").strip(), f"psm-m-{int(time.time() * 1000)}"),
        )
        self.conn.commit()
        return sid

    def use_production_stock(self, stock_id: int, qty: int, target_order_no: str):
        self.cur.execute("SELECT qty FROM production_stock WHERE id=?", (stock_id,))
        r = self.cur.fetchone()
        if not r or _to_int(r[0]) < _to_int(qty) or _to_int(qty) <= 0:
            return False
        self.cur.execute("UPDATE production_stock SET qty=qty-?, updated_at=? WHERE id=?", (_to_int(qty), now_iso_utc(), stock_id))
        self.cur.execute(
            "INSERT INTO production_stock_movements (stock_id, move_type, qty, move_date, ref_order_no, notes) VALUES (?,?,?,?,?,?)",
            (stock_id, "استخدام لطلب", _to_int(qty), str(date.today()), str(target_order_no), "استخدام فائض لطلب جديد"),
        )
        self.conn.commit()
        return True

    def update_production_stock(self, stock_id: int, qty: int, reason: str = ""):
        if _to_int(qty) < 0:
            return False
        self.cur.execute("UPDATE production_stock SET qty=?, updated_at=? WHERE id=?", (_to_int(qty), now_iso_utc(), stock_id))
        self.cur.execute(
            "INSERT INTO production_stock_movements (stock_id, move_type, qty, move_date, ref_order_no, notes) VALUES (?,?,?,?,?,?)",
            (stock_id, "تعديل جرد", _to_int(qty), str(date.today()), "", reason),
        )
        self.conn.commit()
        return True

    def delete_production_stock(self, stock_id: int, reason: str = ""):
        row = self.cur.execute("SELECT sync_uid FROM production_stock WHERE id=?", (stock_id,)).fetchone()
        suid = str(row[0] or "").strip() if row else ""
        self.record_tombstone("productionStock", suid or f"ps-{stock_id}")
        self.cur.execute(
            "INSERT INTO production_stock_movements (stock_id, move_type, qty, move_date, ref_order_no, notes) VALUES (?,?,?,?,?,?)",
            (stock_id, "مسح", 0, str(date.today()), "", reason),
        )
        self.cur.execute("UPDATE production_stock SET qty=0, updated_at=? WHERE id=?", (now_iso_utc(), stock_id))
        self.conn.commit()

    def touch_order(self, order_no: str, ts: Optional[str] = None) -> None:
        ono = str(order_no or "").strip()
        if ono:
            self.cur.execute("UPDATE orders SET updated_at=? WHERE order_no=?", (ts or now_iso_utc(), ono))
            self.conn.commit()

    def touch_warehouse_item(self, name: str, ts: Optional[str] = None) -> None:
        nm = str(name or "").strip()
        if nm:
            self.cur.execute("UPDATE warehouse_items SET updated_at=? WHERE name=?", (ts or now_iso_utc(), nm))
            self.conn.commit()

    def record_tombstone(self, kind: str, key: str, ts: Optional[str] = None) -> None:
        k_s = str(key or "").strip()
        if not k_s:
            return
        new_ts = str(ts or now_iso_utc())
        row = self.cur.execute(
            "SELECT deleted_at FROM sync_tombstones WHERE kind=? AND key=?",
            (str(kind), k_s),
        ).fetchone()
        if row and str(row[0] or "") >= new_ts:
            return
        self.cur.execute(
            "INSERT OR REPLACE INTO sync_tombstones (kind, key, deleted_at) VALUES (?,?,?)",
            (str(kind), k_s, new_ts),
        )

    def clear_tombstone(self, kind: str, key: str) -> None:
        k_s = str(key or "").strip()
        if k_s:
            self.cur.execute("DELETE FROM sync_tombstones WHERE kind=? AND key=?", (str(kind), k_s))

    def get_tombstones(self) -> dict[str, dict[str, str]]:
        out: dict[str, dict[str, str]] = {
            "orders": {},
            "warehouseItems": {},
            "cncModels": {},
            "bomRules": {},
            "trimBomRules": {},
            "lockTypeItems": {},
            "productionStock": {},
            "users": {},
            "subLogs": {},
        }
        for kind, key, del_at in self.cur.execute("SELECT kind, key, deleted_at FROM sync_tombstones").fetchall():
            if kind in out and key:
                out[kind][str(key)] = str(del_at or "")
        return out

    # ---------------- Users & RBAC ----------------
    def get_users_count(self) -> int:
        row = self.cur.execute("SELECT COUNT(*) FROM users").fetchone()
        return _to_int(row[0] if row else 0)

    def get_max_users_limit(self) -> int:
        return _to_int(self.get_setting("max_users_limit", "0"))

    def set_max_users_limit(self, limit_val: int) -> None:
        self.set_setting("max_users_limit", str(max(0, _to_int(limit_val))))

    def list_users(self) -> list[dict]:
        rows = self.cur.execute(
            "SELECT id, username, full_name, role, permissions_json, max_usage, usage_count, is_active, last_login, created_at "
            "FROM users ORDER BY id ASC"
        ).fetchall()
        out: list[dict] = []
        for uid, uname, fname, role, pjson, max_u, u_cnt, active, llogin, cat in rows:
            try:
                perms = json.loads(pjson or "{}")
                if not isinstance(perms, dict):
                    perms = default_perms_for_role(str(role))
            except Exception:
                perms = default_perms_for_role(str(role))
            out.append({
                "id": _to_int(uid),
                "username": str(uname or ""),
                "full_name": str(fname or ""),
                "role": str(role or "custom"),
                "permissions": perms,
                "max_usage": _to_int(max_u),
                "usage_count": _to_int(u_cnt),
                "is_active": bool(_to_int(active)),
                "last_login": str(llogin or ""),
                "created_at": str(cat or ""),
            })
        return out

    def create_user(
        self,
        username: str,
        password: str,
        full_name: str,
        role: str,
        permissions: Optional[dict[str, bool]] = None,
        max_usage: int = 0,
        is_active: bool = True,
        bypass_limit: bool = False,
    ) -> tuple[bool, str]:
        uname = str(username or "").strip()
        if not uname or len(password or "") < 4:
            return False, "اسم المستخدم وكلمة المرور (4 أحرف على الأقل) مطلوبان."
        limit_val = self.get_max_users_limit()
        if not bypass_limit and limit_val > 0 and self.get_users_count() >= limit_val:
            return False, f"تم الوصول للحد الأقصى المسموح لعدد الحسابات ({limit_val})."
        ex = self.cur.execute("SELECT id FROM users WHERE LOWER(username)=LOWER(?)", (uname,)).fetchone()
        if ex:
            return False, "اسم المستخدم موجود مسبقاً."
        ph, ps = hash_password_pbkdf2(password)
        role_norm = "admin" if str(role or "").strip() == "admin" else "custom"
        perms = default_perms_for_role("admin") if role_norm == "admin" else (
            permissions if isinstance(permissions, dict) else default_perms_for_role(str(role or "custom"))
        )
        self.cur.execute(
            "INSERT INTO users (username, full_name, password_hash, password_salt, role, permissions_json, max_usage, usage_count, is_active, last_login, created_at, updated_at) "
            "VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
            (
                uname,
                str(full_name or uname).strip(),
                ph,
                ps,
                role_norm,
                json.dumps(perms, ensure_ascii=False),
                max(0, _to_int(max_usage)),
                0,
                1 if is_active else 0,
                "",
                str(date.today()),
                now_iso_utc(),
            ),
        )
        self.clear_tombstone("users", uname.lower())
        self.conn.commit()
        return True, "تم إنشاء الحساب بنجاح."

    def update_user(
        self,
        user_id: int,
        full_name: str,
        role: str,
        permissions: dict[str, bool],
        max_usage: int,
        is_active: bool,
        new_password: str = "",
        new_username: str = "",
    ) -> tuple[bool, str]:
        row = self.cur.execute("SELECT id, username, role FROM users WHERE id=?", (user_id,)).fetchone()
        if not row:
            return False, "الحساب غير موجود."
        old_uname = str(row[1] or "").strip()
        target_uname = str(new_username or "").strip() or old_uname
        if not target_uname:
            return False, "اسم المستخدم مطلوب."
        if target_uname.lower() != old_uname.lower():
            dup = self.cur.execute(
                "SELECT id FROM users WHERE LOWER(username)=LOWER(?) AND id!=?",
                (target_uname, user_id),
            ).fetchone()
            if dup:
                return False, "اسم المستخدم الجديد مستخدم لحساب آخر بالفعل."
        role_norm = "admin" if str(role or "").strip() == "admin" else "custom"
        if str(row[2]) == "admin" and (not is_active or role_norm != "admin"):
            other_admins = self.cur.execute(
                "SELECT COUNT(*) FROM users WHERE role='admin' AND is_active=1 AND id!=?", (user_id,)
            ).fetchone()
            if _to_int(other_admins[0] if other_admins else 0) == 0:
                return False, "لا يمكن تعطيل أو تخفيض صلاحية المدير الوحيد الفعّال."
        now_ts = now_iso_utc()
        final_perms = default_perms_for_role("admin") if role_norm == "admin" else dict(permissions or {})
        self.cur.execute(
            "UPDATE users SET username=?, full_name=?, role=?, permissions_json=?, max_usage=?, is_active=?, updated_at=? WHERE id=?",
            (
                target_uname,
                str(full_name or target_uname).strip(),
                role_norm,
                json.dumps(final_perms, ensure_ascii=False),
                max(0, _to_int(max_usage)),
                1 if is_active else 0,
                now_ts,
                user_id,
            ),
        )
        if target_uname.lower() != old_uname.lower():
            self.record_tombstone("users", old_uname.lower(), now_ts)
            self.clear_tombstone("users", target_uname.lower())
        if new_password:
            if len(new_password) < 4:
                self.conn.rollback()
                return False, "كلمة المرور الجديدة يجب أن تكون 4 أحرف على الأقل."
            ph, ps = hash_password_pbkdf2(new_password)
            self.cur.execute("UPDATE users SET password_hash=?, password_salt=?, updated_at=? WHERE id=?", (ph, ps, now_ts, user_id))
        self.conn.commit()
        return True, "تم تحديث بيانات الحساب."

    def delete_user(self, user_id: int) -> tuple[bool, str]:
        row = self.cur.execute("SELECT username, role FROM users WHERE id=?", (user_id,)).fetchone()
        if not row:
            return False, "الحساب غير موجود."
        if str(row[1]) == "admin":
            other_admins = self.cur.execute(
                "SELECT COUNT(*) FROM users WHERE role='admin' AND is_active=1 AND id!=?", (user_id,)
            ).fetchone()
            if _to_int(other_admins[0] if other_admins else 0) == 0:
                return False, "لا يمكن حذف حساب المدير الوحيد."
        self.record_tombstone("users", str(row[0] or "").strip().lower())
        self.cur.execute("DELETE FROM users WHERE id=?", (user_id,))
        self.conn.commit()
        return True, "تم حذف الحساب."

    def reset_user_usage(self, user_id: int) -> None:
        self.cur.execute("UPDATE users SET usage_count=0, updated_at=? WHERE id=?", (now_iso_utc(), user_id))
        self.conn.commit()

    def reset_user_password(self, user_id: int, new_password: str) -> tuple[bool, str]:
        if not new_password or len(new_password) < 4:
            return False, "كلمة المرور الجديدة يجب أن تكون 4 أحرف على الأقل."
        row = self.cur.execute("SELECT id FROM users WHERE id=?", (user_id,)).fetchone()
        if not row:
            return False, "الحساب غير موجود."
        ph, ps = hash_password_pbkdf2(new_password)
        self.cur.execute("UPDATE users SET password_hash=?, password_salt=?, updated_at=? WHERE id=?", (ph, ps, now_iso_utc(), user_id))
        self.conn.commit()
        return True, "تم إعادة تعيين كلمة المرور بنجاح."

    def update_own_profile(
        self,
        user_id: int,
        full_name: str,
        current_password: str = "",
        new_password: str = "",
    ) -> tuple[bool, str]:
        row = self.cur.execute(
            "SELECT username, password_hash, password_salt FROM users WHERE id=?", (user_id,)
        ).fetchone()
        if not row:
            return False, "الحساب غير موجود."
        uname, stored_h, stored_s = row
        clean_name = str(full_name or "").strip() or str(uname or "")
        now_ts = now_iso_utc()
        if new_password:
            if not verify_password_pbkdf2(current_password, str(stored_h), str(stored_s)):
                return False, "كلمة المرور الحالية غير صحيحة."
            if len(new_password) < 4:
                return False, "كلمة المرور الجديدة يجب أن تكون 4 أحرف على الأقل."
            ph, ps = hash_password_pbkdf2(new_password)
            self.cur.execute(
                "UPDATE users SET full_name=?, password_hash=?, password_salt=?, updated_at=? WHERE id=?",
                (clean_name, ph, ps, now_ts, user_id),
            )
        else:
            self.cur.execute(
                "UPDATE users SET full_name=?, updated_at=? WHERE id=?",
                (clean_name, now_ts, user_id),
            )
        self.conn.commit()
        return True, "تم حفظ بيانات حسابك بنجاح."

    def authenticate_user(self, username: str, password: str) -> tuple[Optional[dict], str]:
        uname = str(username or "").strip()
        row = self.cur.execute(
            "SELECT id, username, full_name, password_hash, password_salt, role, permissions_json, max_usage, usage_count, is_active "
            "FROM users WHERE LOWER(username)=LOWER(?)",
            (uname,),
        ).fetchone()
        if not row:
            return None, "اسم المستخدم أو كلمة المرور غير صحيحة."
        uid, db_uname, fname, ph, ps, role, pjson, max_u, u_cnt, active = row
        if not verify_password_pbkdf2(password, str(ph), str(ps)):
            return None, "اسم المستخدم أو كلمة المرور غير صحيحة."
        if not _to_int(active):
            return None, "هذا الحساب موقوف حالياً. تواصل مع المدير."
        max_u_i = _to_int(max_u)
        u_cnt_i = _to_int(u_cnt)
        if max_u_i > 0 and u_cnt_i >= max_u_i:
            return None, f"انتهى عدد مرات الاستخدام المسموح لهذا الحساب ({u_cnt_i}/{max_u_i})."
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
        self.cur.execute(
            "UPDATE users SET usage_count=usage_count+1, last_login=? WHERE id=?",
            (now_str, uid),
        )
        self.conn.commit()
        try:
            perms = json.loads(pjson or "{}")
            if not isinstance(perms, dict):
                perms = default_perms_for_role(str(role))
        except Exception:
            perms = default_perms_for_role(str(role))
        if str(role) == "admin":
            perms = default_perms_for_role("admin")
        return {
            "id": _to_int(uid),
            "username": str(db_uname),
            "full_name": str(fname or db_uname),
            "role": str(role),
            "permissions": perms,
            "max_usage": max_u_i,
            "usage_count": u_cnt_i + 1,
            "last_login": now_str,
        }, ""

    def set_siraj_status(
        self, order_no: str, sold: bool, invoice_no: str = "", sold_date: str = ""
    ) -> None:
        self.cur.execute(
            "UPDATE orders SET siraj_sold=?, siraj_invoice_no=?, siraj_sold_date=?, updated_at=? WHERE order_no=?",
            ("1" if sold else "0", invoice_no.strip() if sold else "", sold_date.strip() if sold else "", now_iso_utc(), str(order_no)),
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

    def _migrate_edge_links_to_veneers(self) -> int:
        self.cur.execute(
            "SELECT name, COALESCE(category,''), COALESCE(item_kind,''), COALESCE(default_veneer,'') FROM warehouse_items"
        )
        rows = self.cur.fetchall()
        now_ts = now_iso_utc()
        migrated = 0
        for nm, db_cat, db_kind, dven in rows:
            if resolve_item_kind(str(nm), str(db_cat), str(db_kind)) != "edge_band":
                continue
            dv_s = str(dven or "").strip()
            if not dv_s:
                continue
            ven_match = self.find_veneer_item_by_color(dv_s)
            if ven_match and not str(ven_match[1] or "").strip():
                edge_short = extract_edge_band_name(str(nm))
                self.cur.execute(
                    "UPDATE warehouse_items SET default_edge_band=?, updated_at=? WHERE name=?",
                    (edge_short, now_ts, ven_match[0]),
                )
                migrated += 1
        if migrated:
            self.conn.commit()
        return migrated

    def find_veneers_linked_to_edge_band(self, edge_name: str) -> list[str]:
        raw = str(edge_name or "").strip()
        clean = extract_edge_band_name(raw).lower()
        if not clean:
            return []
        self.cur.execute(
            "SELECT name, COALESCE(category,''), COALESCE(item_kind,''), COALESCE(default_edge_band,'') "
            "FROM warehouse_items ORDER BY name"
        )
        out: list[str] = []
        for nm, db_cat, db_kind, dedge in self.cur.fetchall():
            if resolve_item_kind(str(nm), str(db_cat), str(db_kind)) != "veneer":
                continue
            de_s = str(dedge or "").strip()
            if not de_s:
                continue
            if de_s.lower() == raw.lower() or extract_edge_band_name(de_s).lower() == clean:
                color_lbl = extract_veneer_color_name(str(nm))
                if color_lbl and color_lbl not in out:
                    out.append(color_lbl)
        return out

    def find_edge_band_by_veneer(self, veneer_or_color: str) -> Optional[str]:
        ven_match = self.find_veneer_item_by_color(str(veneer_or_color or "").strip())
        if not ven_match or not str(ven_match[1] or "").strip():
            return None
        dedge = str(ven_match[1]).strip()
        return self.find_edge_band_item(dedge) or format_edge_band_item_name(dedge)

    def get_cnc_models(self, bracket: Optional[str] = None) -> list[tuple]:
        if bracket in ("large", "small"):
            self.cur.execute(
                "SELECT name, COALESCE(size_bracket,'large'), COALESCE(default_veneer,''), "
                "COALESCE(image_path,''), COALESCE(notes,''), COALESCE(updated_at,'') "
                "FROM cnc_models WHERE size_bracket=? ORDER BY name",
                (bracket,),
            )
        else:
            self.cur.execute(
                "SELECT name, COALESCE(size_bracket,'large'), COALESCE(default_veneer,''), "
                "COALESCE(image_path,''), COALESCE(notes,''), COALESCE(updated_at,'') "
                "FROM cnc_models ORDER BY size_bracket DESC, name"
            )
        return self.cur.fetchall()

    def get_cnc_model_names_for_bracket(self, bracket: str) -> list[str]:
        br = "large" if bracket == "large" else "small"
        return [str(r[0]) for r in self.get_cnc_models(br) if str(r[0] or "").strip()]

    def find_cnc_model(self, model: str, bracket: Optional[str] = None) -> Optional[tuple[str, str, str, str]]:
        m_raw = str(model or "").strip().lower()
        if not m_raw:
            return None
        rows = self.cur.execute(
            "SELECT name, COALESCE(size_bracket,'large'), COALESCE(default_veneer,''), COALESCE(image_path,'') "
            "FROM cnc_models"
        ).fetchall()
        fallback = None
        for nm, br, dven, img_p in rows:
            if str(nm or "").strip().lower() == m_raw:
                rec = (str(nm), str(br or "large"), str(dven or ""), str(img_p or ""))
                if not bracket or rec[1] == bracket:
                    return rec
                fallback = rec
        return fallback

    def is_cnc_order_model(self, model: str) -> bool:
        m = str(model or "").strip()
        if not m:
            return False
        if self.find_cnc_model(m):
            return True
        return is_cnc_model(m)

    def save_cnc_model(
        self,
        name: str,
        size_bracket: str,
        default_veneer: str,
        image_path: Optional[str] = None,
        notes: str = "",
        old_name: str = "",
        clear_image: bool = False,
    ) -> str:
        nm = str(name or "").strip()
        br = str(size_bracket or "").strip()
        ven_raw = str(default_veneer or "").strip()
        old_nm = str(old_name or "").strip()
        if not nm:
            raise ValueError("أدخل اسم موديل CNC أولاً.")
        if br not in ("large", "small"):
            raise ValueError("اختر ارتباط القياس (عالي أو ناصي).")
        if not ven_raw:
            raise ValueError("اختر القشرة المرتبطة بالموديل (إجبارية).")
        ven_match = self.find_veneer_item_by_color(ven_raw)
        if not ven_match:
            raise ValueError(f"القشرة «{ven_raw}» غير موجودة حالياً في المخزن كنوع قشرة (veneer).")
        ven_color = extract_veneer_color_name(ven_match[0])

        dup = self.cur.execute(
            "SELECT name FROM cnc_models WHERE LOWER(TRIM(name))=LOWER(?) AND name<>?",
            (nm, old_nm),
        ).fetchone()
        if dup:
            raise ValueError(f"يوجد موديل CNC آخر بنفس الاسم: {dup[0]}")

        now_ts = now_iso_utc()
        if old_nm and old_nm != nm:
            ex_old = self.cur.execute(
                "SELECT id, COALESCE(image_path,'') FROM cnc_models WHERE name=?", (old_nm,)
            ).fetchone()
            if ex_old:
                new_img = "" if clear_image else (str(image_path) if image_path else str(ex_old[1] or ""))
                self.record_tombstone("cncModels", old_nm, now_ts)
                self.clear_tombstone("cncModels", nm)
                self.cur.execute(
                    "UPDATE cnc_models SET name=?, size_bracket=?, default_veneer=?, image_path=?, notes=?, updated_at=? WHERE id=?",
                    (nm, br, ven_color, new_img, str(notes or "").strip(), now_ts, ex_old[0]),
                )
                self.conn.commit()
                return nm

        ex = self.cur.execute(
            "SELECT id, COALESCE(image_path,'') FROM cnc_models WHERE name=?", (nm,)
        ).fetchone()
        self.clear_tombstone("cncModels", nm)
        if ex:
            new_img = "" if clear_image else (str(image_path) if image_path else str(ex[1] or ""))
            self.cur.execute(
                "UPDATE cnc_models SET size_bracket=?, default_veneer=?, image_path=?, notes=?, updated_at=? WHERE id=?",
                (br, ven_color, new_img, str(notes or "").strip(), now_ts, ex[0]),
            )
        else:
            new_img = "" if clear_image else str(image_path or "")
            self.cur.execute(
                "INSERT INTO cnc_models (name, size_bracket, default_veneer, image_path, notes, updated_at) VALUES (?,?,?,?,?,?)",
                (nm, br, ven_color, new_img, str(notes or "").strip(), now_ts),
            )
        self.conn.commit()
        return nm

    # ---------------- Trim (Jarjooba / Covers) BOM Rules ----------------
    def get_trim_bom_rules(
        self, trim_type: Optional[str] = None, calc_mode: Optional[str] = None
    ) -> list[tuple[int, str, str, float, float, str, str]]:
        sql = (
            "SELECT id, trim_type, calc_mode, COALESCE(max_length_cm,0), COALESCE(veneer_qty,0), "
            "COALESCE(sync_uid,''), COALESCE(updated_at,'') FROM trim_bom_rules"
        )
        clauses: list[str] = []
        params: list = []
        if trim_type:
            clauses.append("trim_type=?")
            params.append(str(trim_type))
        if calc_mode:
            clauses.append("calc_mode=?")
            params.append(str(calc_mode))
        if clauses:
            sql += " WHERE " + " AND ".join(clauses)
        rows = self.cur.execute(sql, tuple(params)).fetchall()
        out = [
            (
                int(r[0]),
                str(r[1] or "jarjooba"),
                str(r[2] or "set"),
                _to_float(r[3]),
                _to_float(r[4]),
                str(r[5] or ""),
                str(r[6] or ""),
            )
            for r in rows
        ]
        out.sort(key=lambda x: (0 if x[1] == "jarjooba" else 1, 0 if x[2] == "set" else 1, 1 if x[3] <= 0 else 0, x[3], x[0]))
        return out

    def lookup_trim_set_veneer(self, trim_type: str, length_cm: float) -> float:
        ttype = "covers" if trim_type == "covers" else "jarjooba"
        rows = self.get_trim_bom_rules(trim_type=ttype, calc_mode="set")
        if not rows:
            return (
                lookup_covers_with_doors_veneer(length_cm)
                if ttype == "covers"
                else lookup_jarjooba_with_doors_veneer(length_cm)
            )
        finite = [r for r in rows if r[3] > 0]
        open_ended = [r for r in rows if r[3] <= 0]
        for r in finite:
            if length_cm <= r[3]:
                return max(0.0, r[4])
        if open_ended:
            return max(0.0, open_ended[-1][4])
        return max(0.0, finite[-1][4])

    def lookup_trim_meter_rate(self, trim_type: str) -> float:
        ttype = "covers" if trim_type == "covers" else "jarjooba"
        rows = self.get_trim_bom_rules(trim_type=ttype, calc_mode="meter")
        if rows and rows[0][4] > 0:
            return rows[0][4]
        return 0.3 if ttype == "covers" else 0.4

    def save_trim_bom_rule(
        self,
        trim_type: str,
        calc_mode: str,
        max_length_cm: float,
        veneer_qty: float,
        rule_id: Optional[int] = None,
    ) -> str:
        ttype = "covers" if str(trim_type) == "covers" else "jarjooba"
        cmode = "meter" if str(calc_mode) == "meter" else "set"
        mlen = 0.0 if cmode == "meter" else max(0.0, round(_to_float(max_length_cm), 2))
        vqty = round(_to_float(veneer_qty), 4)
        if vqty <= 0:
            raise ValueError("أدخل كمية قشرة أكبر من صفر.")
        now_ts = now_iso_utc()

        if rule_id is not None:
            ex = self.cur.execute(
                "SELECT id, COALESCE(sync_uid,'') FROM trim_bom_rules WHERE id=?", (int(rule_id),)
            ).fetchone()
            if ex:
                suid = str(ex[1] or "").strip() or f"trim-{secrets.token_hex(5)}"
                self.clear_tombstone("trimBomRules", suid)
                self.cur.execute(
                    "UPDATE trim_bom_rules SET trim_type=?, calc_mode=?, max_length_cm=?, veneer_qty=?, sync_uid=?, updated_at=? WHERE id=?",
                    (ttype, cmode, mlen, vqty, suid, now_ts, int(ex[0])),
                )
                self.conn.commit()
                return suid

        if cmode == "meter":
            ex_m = self.cur.execute(
                "SELECT id, COALESCE(sync_uid,'') FROM trim_bom_rules WHERE trim_type=? AND calc_mode='meter' ORDER BY id ASC LIMIT 1",
                (ttype,),
            ).fetchone()
            if ex_m:
                suid = str(ex_m[1] or "").strip() or (f"trim-{'cov' if ttype == 'covers' else 'jar'}-meter")
                self.clear_tombstone("trimBomRules", suid)
                self.cur.execute(
                    "UPDATE trim_bom_rules SET max_length_cm=0, veneer_qty=?, sync_uid=?, updated_at=? WHERE id=?",
                    (vqty, suid, now_ts, int(ex_m[0])),
                )
                self.conn.commit()
                return suid
            suid = f"trim-{'cov' if ttype == 'covers' else 'jar'}-meter"
        else:
            ex_s = self.cur.execute(
                "SELECT id, COALESCE(sync_uid,'') FROM trim_bom_rules WHERE trim_type=? AND calc_mode='set' AND ABS(COALESCE(max_length_cm,0)-?)<0.001 LIMIT 1",
                (ttype, mlen),
            ).fetchone()
            if ex_s:
                suid = str(ex_s[1] or "").strip() or f"trim-{secrets.token_hex(5)}"
                self.clear_tombstone("trimBomRules", suid)
                self.cur.execute(
                    "UPDATE trim_bom_rules SET veneer_qty=?, sync_uid=?, updated_at=? WHERE id=?",
                    (vqty, suid, now_ts, int(ex_s[0])),
                )
                self.conn.commit()
                return suid
            len_tag = "open" if mlen <= 0 else str(int(mlen) if float(mlen).is_integer() else mlen)
            suid = f"trim-{'cov' if ttype == 'covers' else 'jar'}-set-{len_tag}-{secrets.token_hex(3)}"

        self.clear_tombstone("trimBomRules", suid)
        self.cur.execute(
            "INSERT INTO trim_bom_rules (trim_type, calc_mode, max_length_cm, veneer_qty, sync_uid, updated_at) VALUES (?,?,?,?,?,?)",
            (ttype, cmode, mlen, vqty, suid, now_ts),
        )
        self.conn.commit()
        return suid

    def delete_trim_bom_rule(self, rule_id: int) -> None:
        row = self.cur.execute(
            "SELECT id, calc_mode, COALESCE(sync_uid,'') FROM trim_bom_rules WHERE id=?", (int(rule_id),)
        ).fetchone()
        if not row:
            return
        if str(row[1] or "") == "meter":
            raise ValueError("لا يمكن حذف معامل المتر الأساسي؛ يمكنك تعديل قيمته فقط.")
        suid = str(row[2] or "").strip() or f"trim-row-{row[0]}"
        self.record_tombstone("trimBomRules", suid, now_iso_utc())
        self.cur.execute("DELETE FROM trim_bom_rules WHERE id=?", (int(row[0]),))
        self.conn.commit()

    def reset_trim_bom_rules(self) -> None:
        now_ts = now_iso_utc()
        for r in self.get_trim_bom_rules():
            if r[5]:
                self.clear_tombstone("trimBomRules", r[5])
        self.cur.execute("DELETE FROM trim_bom_rules")
        for suid, ttype, cmode, mlen, vqty in DEFAULT_TRIM_BOM_RULES:
            self.clear_tombstone("trimBomRules", suid)
            self.cur.execute(
                "INSERT INTO trim_bom_rules (trim_type, calc_mode, max_length_cm, veneer_qty, sync_uid, updated_at) VALUES (?,?,?,?,?,?)",
                (ttype, cmode, mlen, vqty, suid, now_ts),
            )
        self.conn.commit()

    def delete_cnc_model(self, name: str) -> None:
        nm = str(name or "").strip()
        if not nm:
            return
        self.record_tombstone("cncModels", nm, now_iso_utc())
        self.cur.execute("DELETE FROM cnc_models WHERE name=?", (nm,))
        self.conn.commit()

    # ---------------- Lock Types Catalog (Warehouse Tab 8) ----------------
    def _sync_lock_dropdown_from_catalog(self) -> None:
        names = [
            str(r[0] or "").strip()
            for r in self.cur.execute("SELECT name FROM lock_types ORDER BY id ASC").fetchall()
            if str(r[0] or "").strip()
        ]
        if "بدون" not in names:
            names.append("بدون")
        self.cur.execute("DELETE FROM dropdown_options WHERE cat='lock_type'")
        for nm in names:
            self.cur.execute("INSERT INTO dropdown_options (cat, val) VALUES ('lock_type', ?)", (nm,))
        self.set_setting("lists_updated_at", now_iso_utc())

    def get_lock_types(self) -> list[tuple]:
        return self.cur.execute(
            "SELECT id, name, COALESCE(qty,0), COALESCE(min_alert,0), COALESCE(image_path,''), "
            "COALESCE(notes,''), COALESCE(sync_uid,''), COALESCE(updated_at,'') "
            "FROM lock_types ORDER BY CASE WHEN name='بدون' THEN 1 ELSE 0 END, id ASC"
        ).fetchall()

    def find_lock_type_by_name(self, name: str) -> Optional[tuple]:
        nm = str(name or "").strip()
        if not nm:
            return None
        return self.cur.execute(
            "SELECT id, name, COALESCE(qty,0), COALESCE(min_alert,0), COALESCE(image_path,''), "
            "COALESCE(notes,''), COALESCE(sync_uid,''), COALESCE(updated_at,'') "
            "FROM lock_types WHERE LOWER(TRIM(name))=LOWER(TRIM(?)) LIMIT 1",
            (nm,),
        ).fetchone()

    def save_lock_type(
        self,
        name: str,
        qty: float = 0.0,
        min_alert: float = 0.0,
        image_path: str = "",
        notes: str = "",
        lock_id: Optional[int] = None,
    ) -> str:
        nm = str(name or "").strip()
        if not nm:
            raise ValueError("يرجى إدخال اسم نوع الكيلون.")
        now_ts = now_iso_utc()
        q_val = max(0.0, _to_float(qty))
        m_val = max(0.0, _to_float(min_alert))
        img_val = str(image_path or "").strip()
        nt_val = str(notes or "").strip()

        if lock_id is not None:
            row = self.cur.execute(
                "SELECT id, name, COALESCE(sync_uid,''), COALESCE(image_path,'') FROM lock_types WHERE id=?",
                (int(lock_id),),
            ).fetchone()
            if row:
                old_name = str(row[1] or "").strip()
                suid = str(row[2] or "").strip() or f"lock-{secrets.token_hex(4)}"
                final_img = img_val if img_val != "__KEEP__" else str(row[3] or "")
                conflict = self.cur.execute(
                    "SELECT id FROM lock_types WHERE LOWER(TRIM(name))=LOWER(TRIM(?)) AND id!=?",
                    (nm, int(lock_id)),
                ).fetchone()
                if conflict:
                    raise ValueError(f"يوجد كيلون آخر بنفس الاسم: {nm}")
                self.clear_tombstone("lockTypeItems", suid)
                self.cur.execute(
                    "UPDATE lock_types SET name=?, qty=?, min_alert=?, image_path=?, notes=?, sync_uid=?, updated_at=? WHERE id=?",
                    (nm, q_val, m_val, final_img, nt_val, suid, now_ts, int(lock_id)),
                )
                if old_name and old_name != nm:
                    self.cur.execute("UPDATE orders SET lock_type=? WHERE lock_type=?", (nm, old_name))
                self._sync_lock_dropdown_from_catalog()
                self.conn.commit()
                return suid

        ex = self.cur.execute(
            "SELECT id, COALESCE(sync_uid,''), COALESCE(image_path,'') FROM lock_types WHERE LOWER(TRIM(name))=LOWER(TRIM(?))",
            (nm,),
        ).fetchone()
        if ex:
            suid = str(ex[1] or "").strip() or f"lock-{secrets.token_hex(4)}"
            final_img = img_val if img_val not in ("", "__KEEP__") else str(ex[2] or "")
            self.clear_tombstone("lockTypeItems", suid)
            self.cur.execute(
                "UPDATE lock_types SET name=?, qty=?, min_alert=?, image_path=?, notes=?, sync_uid=?, updated_at=? WHERE id=?",
                (nm, q_val, m_val, final_img, nt_val, suid, now_ts, int(ex[0])),
            )
            self._sync_lock_dropdown_from_catalog()
            self.conn.commit()
            return suid

        suid = f"lock-{secrets.token_hex(4)}"
        final_img = "" if img_val == "__KEEP__" else img_val
        self.clear_tombstone("lockTypeItems", suid)
        self.cur.execute(
            "INSERT INTO lock_types (name, qty, min_alert, image_path, notes, sync_uid, updated_at) VALUES (?,?,?,?,?,?,?)",
            (nm, q_val, m_val, final_img, nt_val, suid, now_ts),
        )
        self._sync_lock_dropdown_from_catalog()
        self.conn.commit()
        return suid

    def delete_lock_type(self, lock_id: int) -> None:
        row = self.cur.execute(
            "SELECT id, name, COALESCE(sync_uid,'') FROM lock_types WHERE id=?",
            (int(lock_id),),
        ).fetchone()
        if not row:
            return
        if str(row[1] or "").strip() == "بدون":
            raise ValueError("لا يمكن حذف خيار «بدون».")
        suid = str(row[2] or "").strip() or f"lock-row-{row[0]}"
        self.record_tombstone("lockTypeItems", suid, now_iso_utc())
        self.cur.execute("DELETE FROM lock_types WHERE id=?", (int(row[0]),))
        self._sync_lock_dropdown_from_catalog()
        self.conn.commit()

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
        if str(model or "").strip():
            cnc_m = self.find_cnc_model(model, bracket)
            if cnc_m:
                p_cnc = str(cnc_m[3] or "")
                if p_cnc and os.path.exists(p_cnc):
                    return p_cnc, f"موديل {cnc_m[0]}"

        cnc = self.is_cnc_order_model(model)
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
        jarjooba_as_set: Optional[bool] = None,
        covers_as_set: Optional[bool] = None,
    ) -> dict:
        dn = max(0, doors_count) if has_doors else 0
        doors_active = dn > 0
        dtype = "cnc" if self.is_cnc_order_model(model) else "imported"
        bracket = door_size_bracket(measure)

        j_raw = max(0, jarjooba_count)
        k_raw = max(0, covers_count)
        j_len = parse_length_cm(jarjooba_length)
        k_len = parse_length_cm(covers_length)

        if jarjooba_as_set is None:
            jar_as_set = bool(doors_active and (jarjooba_included or j_raw > 0))
            eff_j = (j_raw if j_raw > 0 else dn) if jar_as_set else (0 if doors_active else j_raw)
        else:
            jar_as_set = bool(doors_active and jarjooba_included and jarjooba_as_set)
            if jar_as_set:
                eff_j = j_raw if j_raw > 0 else dn
            elif jarjooba_included:
                eff_j = j_raw
            else:
                eff_j = 0

        if covers_as_set is None:
            cov_as_set = bool(doors_active and (covers_included or k_raw > 0))
            eff_k = (k_raw if k_raw > 0 else dn) if cov_as_set else (0 if doors_active else k_raw)
        else:
            cov_as_set = bool(doors_active and covers_included and covers_as_set)
            if cov_as_set:
                eff_k = k_raw if k_raw > 0 else dn
            elif covers_included:
                eff_k = k_raw
            else:
                eff_k = 0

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

        matched_cnc_veneer = ""
        if doors_active and dtype == "cnc" and str(model or "").strip():
            found_cnc = self.find_cnc_model(model, bracket)
            if found_cnc and found_cnc[2]:
                matched_cnc_veneer = found_cnc[2]

        raw_color = str(color or "").strip() or matched_cnc_veneer or matched_face_veneer
        matched_veneer = self.find_veneer_item_by_color(raw_color) if raw_color else None
        veneer_item_name = matched_veneer[0] if matched_veneer else (format_veneer_item_name(raw_color) if raw_color else "قشرة")

        matched_edge_band = None
        ven_edge_ref = str(matched_veneer[1] or "").strip() if matched_veneer else ""
        edge_band_linked = False
        if ven_edge_ref:
            matched_edge_band = self.find_edge_band_item(ven_edge_ref) or format_edge_band_item_name(ven_edge_ref)
            edge_band_linked = True
        elif dtype == "imported" and matched_face_edge:
            matched_edge_band = self.find_edge_band_item(matched_face_edge) or format_edge_band_item_name(matched_face_edge)
            edge_band_linked = True
        elif raw_color:
            matched_edge_band = self.find_edge_band_item(raw_color)
        raw_edge_band = ven_edge_ref or matched_face_edge or raw_color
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
            if jar_as_set:
                eff_jlen = j_len if j_len > 0 else 210.0
                rate = self.lookup_trim_set_veneer("jarjooba", eff_jlen)
                _add_line(
                    veneer_item_name,
                    "m2",
                    eff_j * rate,
                    "cnc",
                    "veneer",
                    f"جرجوب طقم ({eff_jlen:g}سم: 2 قائم + رأس) × {eff_j}",
                )
            elif j_len > 0:
                m_rate = self.lookup_trim_meter_rate("jarjooba")
                _add_line(
                    veneer_item_name,
                    "m2",
                    eff_j * (j_len / 100.0) * m_rate,
                    "cnc",
                    "veneer",
                    f"جرجوب منفرد ({j_len:g}سم × {eff_j} قطعة)",
                )

        if eff_k > 0:
            if cov_as_set:
                eff_klen = k_len if k_len > 0 else 230.0
                rate = self.lookup_trim_set_veneer("covers", eff_klen)
                _add_line(
                    veneer_item_name,
                    "m2",
                    eff_k * rate,
                    "cnc",
                    "veneer",
                    f"كفرات طقم ({eff_klen:g}سم: 4 قوائم + 2 رأس قصيرة) × {eff_k}",
                )
            elif k_len > 0:
                m_rate = self.lookup_trim_meter_rate("covers")
                _add_line(
                    veneer_item_name,
                    "m2",
                    eff_k * (k_len / 100.0) * m_rate,
                    "cnc",
                    "veneer",
                    f"كفرات منفردة ({k_len:g}سم × {eff_k} قطعة)",
                )

        return {
            "has_doors": doors_active,
            "doors_count": dn,
            "door_type": dtype,
            "bracket": bracket,
            "edge_band_linked": edge_band_linked,
            "edge_band_item": edge_band_item_name,
            "veneer_item": veneer_item_name,
            "jar_as_set": jar_as_set,
            "cov_as_set": cov_as_set,
            "lines": list(line_map.values()),
        }

    def check_order_stock_availability(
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
        jarjooba_as_set: Optional[bool] = None,
        covers_as_set: Optional[bool] = None,
        existing_order_no: str = "",
    ) -> dict:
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
            jarjooba_as_set=jarjooba_as_set,
            covers_as_set=covers_as_set,
        )
        refund_map: dict[str, float] = {}
        ono = str(existing_order_no or "").strip()
        if ono:
            for r_nm, r_qty in self.cur.execute(
                "SELECT item_name, qty FROM warehouse_movements "
                "WHERE ref_order_no=? AND notes LIKE '[تلقائي - فاتورة]%'",
                (ono,),
            ).fetchall():
                key = str(r_nm or "")
                refund_map[key] = round(refund_map.get(key, 0.0) + _to_float(r_qty), 4)

        missing_items: list[dict] = []
        shortages: list[dict] = []
        critical: list[dict] = []
        for ln in plan["lines"]:
            nm = ln["item_name"]
            req = round(_to_float(ln["qty"]), 4)
            row = self.cur.execute(
                "SELECT incoming_qty, consumed_qty, min_alert, unit FROM warehouse_items WHERE name=?",
                (nm,),
            ).fetchone()
            if not row:
                ln["available"] = 0.0
                ln["after"] = round(-req, 4)
                ln["min_alert"] = 0.0
                ln["status"] = "missing"
                missing_items.append({"item_name": nm, "required": req, "unit": ln["unit"]})
                continue
            inc_f, cons_f, min_f = _to_float(row[0]), _to_float(row[1]), _to_float(row[2])
            unit_s = str(row[3] or ln["unit"] or "")
            avail = round(inc_f - cons_f + refund_map.get(nm, 0.0), 4)
            after = round(avail - req, 4)
            ln["available"] = avail
            ln["after"] = after
            ln["min_alert"] = min_f
            ln["unit"] = unit_s or ln["unit"]
            if after < -1e-6:
                ln["status"] = "shortage"
                shortages.append({
                    "item_name": nm,
                    "required": req,
                    "available": avail,
                    "shortage": round(req - avail, 4),
                    "unit": ln["unit"],
                    "min_alert": min_f,
                })
            elif after <= 0 or (min_f > 0 and after <= min_f):
                ln["status"] = "critical"
                critical.append({
                    "item_name": nm,
                    "required": req,
                    "available": avail,
                    "after": after,
                    "unit": ln["unit"],
                    "min_alert": min_f,
                })
            else:
                ln["status"] = "ok"

        return {
            "plan": plan,
            "missing_items": missing_items,
            "shortages": shortages,
            "critical": critical,
            "ok": (not missing_items and not shortages),
        }

    def reverse_order_warehouse_deduction(self, order_no: str) -> None:
        ono = str(order_no or "").strip()
        if not ono:
            return
        self.cur.execute(
            "SELECT id, item_name, qty, COALESCE(sync_uid,'') FROM warehouse_movements "
            "WHERE ref_order_no=? AND notes LIKE '[تلقائي - فاتورة]%'",
            (ono,),
        )
        prev_rows = self.cur.fetchall()
        now_ts = now_iso_utc()
        for mid, nm, qty, suid in prev_rows:
            self.record_tombstone("subLogs", str(suid or "").strip() or f"whm-{mid}", now_ts)
            self.cur.execute(
                "UPDATE warehouse_items SET consumed_qty = consumed_qty - ?, updated_at=? WHERE name=?",
                (_to_float(qty), now_ts, str(nm)),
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
        jarjooba_as_set: Optional[bool] = None,
        covers_as_set: Optional[bool] = None,
    ) -> list[tuple[str, float, str, float]]:
        self.last_missing_warehouse_items: list[str] = []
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
            jarjooba_as_set=jarjooba_as_set,
            covers_as_set=covers_as_set,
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
        missing_items: list[str] = []
        now_ts = now_iso_utc()

        for line in plan["lines"]:
            item_nm = line["item_name"]
            q_val = line["qty"]
            cat = line["category"]
            note_txt = f"[تلقائي - فاتورة] {header_tag} — {line['detail']}"

            self.cur.execute("SELECT id FROM warehouse_items WHERE name=?", (item_nm,))
            if not self.cur.fetchone():
                print(f"[warehouse] missing item for order {ono}: {item_nm}")
                if item_nm not in missing_items:
                    missing_items.append(item_nm)
                continue
            touched.add(item_nm)
            self.cur.execute(
                "UPDATE warehouse_items SET consumed_qty = consumed_qty + ?, updated_at=? WHERE name=?",
                (q_val, now_ts, item_nm),
            )
            suid = f"whm-{ono}-{secrets.token_hex(5)}"
            self.cur.execute(
                "INSERT INTO warehouse_movements (item_name, move_type, qty, move_date, ref_order_no, category, notes, sync_uid) "
                "VALUES (?,?,?,?,?,?,?,?)",
                (item_nm, "مستهلك", q_val, dt_str, ono, cat, note_txt, suid),
            )
        self.last_missing_warehouse_items = missing_items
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

        jar_v = self.lookup_trim_set_veneer("jarjooba", jar_len_cm) if jar_len_cm > 0 else 0.0
        cov_v = self.lookup_trim_set_veneer("covers", cov_len_cm) if cov_len_cm > 0 else 0.0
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
    border-radius: 8px;
    gridline-color: #F1F5F9;
    selection-background-color: #CCFBF1;
    selection-color: #0F172A;
    font-size: 15px;
    font-weight: 600;
    outline: 0;
}

QTableWidget::item {
    border: none;
    outline: none;
}

QTableWidget::item:selected {
    background-color: #CCFBF1;
    color: #0F172A;
    border: none;
    outline: none;
}

QTableWidget::item:focus {
    border: none;
    outline: none;
}

QFrame#KpiCard {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
}

QFrame#KpiCard:hover {
    border: 1px solid #0F766E;
    background-color: #F8FAFC;
}

QToolTip {
    background-color: #0F172A;
    color: #FFFFFF;
    border: 1px solid #334155;
    padding: 6px 10px;
    font-size: 13px;
    font-weight: 600;
}

QPushButton#AutoDrawerHandle {
    background-color: #0F766E;
    color: #FFFFFF;
    border: none;
    border-top-right-radius: 10px;
    border-bottom-right-radius: 10px;
}

QPushButton#AutoDrawerHandle:hover {
    background-color: #115E59;
}

QFrame#AutoDrawerPanel {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-left: none;
    border-top-right-radius: 12px;
    border-bottom-right-radius: 12px;
}

QPushButton#DrawerNavBtn {
    background-color: #F8FAFC;
    border: 1px solid transparent;
    border-radius: 8px;
    color: #1E293B;
    font-size: 14px;
    font-weight: 700;
    padding: 9px 12px;
    text-align: right;
}

QPushButton#DrawerNavBtn:hover {
    background-color: #F0FDFA;
    border: 1px solid #99F6E4;
    color: #0F766E;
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
        self.db.set_setting("lists_updated_at", now_iso_utc())
        lw.addItem(v)
        inp.clear()

    def _del(self, cat: str, lw: QListWidget) -> None:
        item = lw.currentItem()
        if not item:
            return
        self.db.cur.execute("DELETE FROM dropdown_options WHERE cat=? AND val=?", (cat, item.text()))
        self.db.conn.commit()
        self.db.set_setting("lists_updated_at", now_iso_utc())
        lw.takeItem(lw.row(item))


class StatsDialog(QDialog):
    def __init__(
        self,
        db: LegacyDoorsDB,
        parent: Optional[QWidget] = None,
        can_view_finance: bool = True,
    ) -> None:
        super().__init__(parent)
        self.db = db
        self.can_view_finance = can_view_finance
        self.setWindowTitle("التقارير وكشوفات الإنتاج والجرد العام")
        self.resize(1220, 780)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        top = QHBoxLayout()
        top.setSpacing(8)
        self.date_filter_btn = _CompactDateFilterButton(self, placeholder="التاريخ: الكل")
        self.date_filter_btn.filterChanged.connect(self.load_stats)
        top.addWidget(self.date_filter_btn)

        for lbl_p, fn_p in [
            ("اليوم", lambda: self.date_filter_btn.set_filter("day", str(date.today()))),
            ("هذا الشهر", lambda: self.date_filter_btn.set_filter("month", str(date.today())[:7])),
            ("هذه السنة", lambda: self.date_filter_btn.set_filter("year", str(date.today().year))),
        ]:
            bp = QPushButton(lbl_p)
            bp.setStyleSheet("padding:5px 10px; font-size:12px; font-weight:700;")
            bp.clicked.connect(fn_p)
            top.addWidget(bp)

        self.cust_entry = QLineEdit()
        self.cust_entry.setPlaceholderText("بحث بالعميل...")
        self.cust_entry.setFixedWidth(165)
        self.cust_entry.returnPressed.connect(self.load_stats)
        top.addWidget(self.cust_entry)

        top.addStretch(1)

        clr_btn = QPushButton("الكل")
        clr_btn.clicked.connect(self._clear_date_filters)
        top.addWidget(clr_btn)

        show_btn = QPushButton("تحديث")
        show_btn.setObjectName("PrimaryBtn")
        show_btn.clicked.connect(self.load_stats)
        top.addWidget(show_btn)

        print_btn = QPushButton("طباعة التقارير")
        print_btn.clicked.connect(self.print_stats_now)
        top.addWidget(print_btn)
        layout.addLayout(top)

        self.summary_lbl = QLabel("")
        self.summary_lbl.setWordWrap(True)
        self.summary_lbl.setStyleSheet(
            "background:#F8FAFC; border:1px solid #CBD5E1; border-radius:8px; padding:8px 12px; font-size:13px; font-weight:700; color:#0F172A;"
        )
        layout.addWidget(self.summary_lbl)

        self.tabs = QTabWidget()

        # Tab 1: Dedicated full-height Production Statement
        prod_page = QWidget()
        pv = QVBoxLayout(prod_page)
        pv.setContentsMargins(6, 8, 6, 6)
        pv.setSpacing(8)

        p_flt = QHBoxLayout()
        p_flt.setSpacing(8)
        p_flt.addWidget(QLabel("الحالة:"))
        self.cb_prod_state = QComboBox()
        self.cb_prod_state.addItems(["الكل", "كامل", "جزئي"])
        self.cb_prod_state.currentTextChanged.connect(lambda _t: self.load_stats())
        p_flt.addWidget(self.cb_prod_state)

        p_flt.addWidget(QLabel("النوع:"))
        self.cb_prod_kind = QComboBox()
        self.cb_prod_kind.addItems(["الكل", "باب", "جرجوبة", "كفر"])
        self.cb_prod_kind.currentTextChanged.connect(lambda _t: self.load_stats())
        p_flt.addWidget(self.cb_prod_kind)
        p_flt.addStretch(1)
        self.lbl_prod_count = QLabel("")
        self.lbl_prod_count.setObjectName("StatLabel")
        p_flt.addWidget(self.lbl_prod_count)
        pv.addLayout(p_flt)

        self.t_prod_full = QTableWidget(0, 8)
        self.t_prod_full.setHorizontalHeaderLabels(
            ["التاريخ", "رقم الطلب", "العدد", "القياس", "اللون", "الموديل", "النوع", "الحالة"]
        )
        self.t_prod_full.verticalHeader().setVisible(False)
        self.t_prod_full.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.t_prod_full.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        pv.addWidget(self.t_prod_full, 1)
        self.tabs.addTab(prod_page, "1) كشف الإنتاج")

        # Tab 2: Dedicated full-height Production Stock (Surplus + Manual)
        stock_page = QWidget()
        sv = QVBoxLayout(stock_page)
        sv.setContentsMargins(6, 8, 6, 6)
        sv.setSpacing(8)
        stock_hdr = QHBoxLayout()
        lbl_stk = QLabel("الإنتاج المخزني (الفائض والإدخال المباشر)")
        lbl_stk.setObjectName("SectionTitle")
        stock_hdr.addWidget(lbl_stk)
        stock_hdr.addStretch(1)
        self.lbl_stock_count = QLabel("")
        self.lbl_stock_count.setObjectName("StatLabel")
        stock_hdr.addWidget(self.lbl_stock_count)
        sv.addLayout(stock_hdr)

        self.t_prod_stock = QTableWidget(0, 7)
        self.t_prod_stock.setHorizontalHeaderLabels(
            ["التاريخ", "المصدر / الطلب", "العدد", "القياس", "اللون", "الموديل", "النوع"]
        )
        self.t_prod_stock.verticalHeader().setVisible(False)
        self.t_prod_stock.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.t_prod_stock.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        sv.addWidget(self.t_prod_stock, 1)
        self.tabs.addTab(stock_page, "2) الإنتاج المخزني")

        # Tab 3: Spacious General Inventory Summary Cards
        inv_page = QWidget()
        inv_l = QVBoxLayout(inv_page)
        inv_l.setContentsMargins(12, 14, 12, 12)
        inv_l.setSpacing(12)
        inv_title = QLabel("الجرد العام للإنتاج والمخزون حسب الفئة")
        inv_title.setStyleSheet("font-size:16px; font-weight:800; color:#0F172A;")
        inv_l.addWidget(inv_title)

        inv_grid = QGridLayout()
        inv_grid.setSpacing(12)
        self.lbl_inv_cnc = QLabel("أبواب CNC: 0")
        self.lbl_inv_ready = QLabel("أبواب جاهزة: 0")
        self.lbl_inv_jar = QLabel("الجراجيب: 0")
        self.lbl_inv_cov = QLabel("الكفرات: 0")
        self.lbl_inv_meters = QLabel("الجرجوب بالمتر: 0 م (0)\nالكفر بالمتر: 0 م (0)")
        for idx_c, (w, bg, brd, fg) in enumerate((
            (self.lbl_inv_cnc, "#F0F9FF", "#BAE6FD", "#075985"),
            (self.lbl_inv_ready, "#FFFBEB", "#FDE68A", "#92400E"),
            (self.lbl_inv_jar, "#F0FDFA", "#99F6E4", "#115E59"),
            (self.lbl_inv_cov, "#EEF2FF", "#C7D2FE", "#3730A3"),
            (self.lbl_inv_meters, "#ECFDF5", "#6EE7B7", "#065F46"),
        )):
            w.setWordWrap(True)
            w.setMinimumHeight(110)
            w.setAlignment(Qt.AlignmentFlag.AlignCenter)
            w.setStyleSheet(
                f"background:{bg}; border:1px solid {brd}; border-radius:12px; padding:16px; font-size:15px; font-weight:800; color:{fg};"
            )
            if idx_c < 4:
                inv_grid.addWidget(w, idx_c // 2, idx_c % 2)
            else:
                inv_grid.addWidget(w, 2, 0, 1, 2)
        inv_l.addLayout(inv_grid)
        inv_l.addStretch(1)
        self.tabs.addTab(inv_page, "3) الجرد العام")

        self.t2 = QTableWidget(0, 7)
        self.t2.setHorizontalHeaderLabels(
            ["العميل", "عدد الفواتير", "عدد الابواب", "المبلغ الكلي $", "المدفوع $", "المتبقي $", "طلبات متبقية"]
        )
        self.t2.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.t2.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabs.addTab(self.t2, "4) ملخص العملاء")

        self.t3 = QTableWidget(0, 4)
        self.t3.setHorizontalHeaderLabels(["القياس", "عدد الابواب", "قيمة الابواب $", "عدد الفواتير"])
        self.t3.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.t3.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabs.addTab(self.t3, "5) القياسات المطلوبة")

        self.t4 = QTableWidget(0, 4)
        self.t4.setHorizontalHeaderLabels(["الموديل", "اللون", "العدد", "القيمة $"])
        self.t4.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.t4.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabs.addTab(self.t4, "6) اللون + الموديل")

        if not self.can_view_finance:
            self.t2.setColumnHidden(3, True)
            self.t2.setColumnHidden(4, True)
            self.t2.setColumnHidden(5, True)
            self.t3.setColumnHidden(2, True)
            self.t4.setColumnHidden(3, True)

        layout.addWidget(self.tabs, 1)
        self._last_inv_counts = {
            "prod_cnc": 0,
            "prod_ready": 0,
            "prod_jar": 0,
            "prod_cov": 0,
            "stk_cnc": 0,
            "stk_ready": 0,
            "stk_jar": 0,
            "stk_cov": 0,
            "standalone_jar_qty": 0,
            "standalone_jar_m": 0.0,
            "total_jar_m": 0.0,
            "standalone_cov_qty": 0,
            "standalone_cov_m": 0.0,
            "total_cov_m": 0.0,
        }
        self.load_stats()

    def _clear_date_filters(self) -> None:
        self.date_filter_btn.clear_filter()
        self.cust_entry.clear()
        self.load_stats()

    def _matches_period(self, dt_val: str, exact_d: str, m: str, y: str) -> bool:
        s = str(dt_val or "").replace("/", "-").strip()
        if exact_d:
            return s.startswith(exact_d)
        if m and not s.startswith(m):
            return False
        if y and not s.startswith(y):
            return False
        return True

    def load_stats(self) -> None:
        self.t_prod_full.setRowCount(0)
        self.t_prod_stock.setRowCount(0)
        self.t2.setRowCount(0)
        self.t3.setRowCount(0)
        self.t4.setRowCount(0)

        cust = self.cust_entry.text().strip()
        exact_d, m, y = self.date_filter_btn.get_parts()

        # Load all orders map for classification & customer matching
        all_orders_map: dict[str, dict] = {}
        self.db.cur.execute(
            "SELECT order_no, customer, doors_count, jargouba_count, kafarat_count, "
            "measure, model, color, jargouba_length, kafarat_length, order_date, mfg_date "
            "FROM orders"
        )
        for ono, c_nm, dc, jc, kc, meas, mod, col, jl, kl, odt, mdt in self.db.cur.fetchall():
            all_orders_map[str(ono)] = {
                "customer": str(c_nm or ""),
                "dn": _to_int(dc),
                "jn": _to_int(jc),
                "kn": _to_int(kc),
                "measure": str(meas or ""),
                "model": str(mod or ""),
                "color": str(col or ""),
                "jlen": str(jl or ""),
                "klen": str(kl or ""),
                "order_date": str(odt or ""),
                "mfg_date": str(mdt or ""),
            }

        # Precompute total produced per order to classify كامل vs جزئي
        produced_by_order: dict[str, tuple[int, int, int]] = {}
        for ono_k, pd_s, pj_s, pk_s in self.db.cur.execute(
            "SELECT order_no, COALESCE(SUM(doors_qty),0), COALESCE(SUM(jargouba_qty),0), COALESCE(SUM(kafarat_qty),0) "
            "FROM production_logs GROUP BY order_no"
        ).fetchall():
            produced_by_order[str(ono_k)] = (_to_int(pd_s), _to_int(pj_s), _to_int(pk_s))

        state_filter = self.cb_prod_state.currentText().strip()
        kind_filter = self.cb_prod_kind.currentText().strip()

        prod_rows_display: list[tuple[str, str, int, str, str, str, str, str]] = []
        prod_cnc = prod_ready = prod_jar = prod_cov = 0
        standalone_jar_qty = 0
        standalone_jar_m = 0.0
        total_jar_m = 0.0
        standalone_cov_qty = 0
        standalone_cov_m = 0.0
        total_cov_m = 0.0

        self.db.cur.execute(
            "SELECT order_no, prod_date, doors_qty, jargouba_qty, kafarat_qty "
            "FROM production_logs ORDER BY prod_date DESC, id DESC"
        )
        for ono, pdate, dq, jq, kq in self.db.cur.fetchall():
            ono_s = str(ono or "").strip()
            pdate_s = str(pdate or "").strip()
            oinfo = all_orders_map.get(ono_s, {})
            if cust and cust.lower() not in str(oinfo.get("customer", "")).lower():
                continue
            if not self._matches_period(pdate_s, exact_d, m, y):
                continue

            meas = str(oinfo.get("measure") or "-")
            col = str(oinfo.get("color") or "-")
            mod_raw = str(oinfo.get("model") or "").strip()
            jlen = str(oinfo.get("jlen") or "").strip() or meas
            klen = str(oinfo.get("klen") or "").strip() or meas

            tot_pd, tot_pj, tot_pk = produced_by_order.get(ono_s, (0, 0, 0))
            dn = _to_int(oinfo.get("dn", 0))
            jn = _to_int(oinfo.get("jn", 0))
            kn = _to_int(oinfo.get("kn", 0))
            is_standalone = dn <= 0

            dq_i, jq_i, kq_i = _to_int(dq), _to_int(jq), _to_int(kq)
            ono_fmt = f"{ono_s} #"

            if dq_i > 0:
                is_cnc = self.db.is_cnc_order_model(mod_raw) or ("cnc" in mod_raw.lower())
                mod_disp = f"cnc ({mod_raw})" if (is_cnc and mod_raw and mod_raw.lower() != "cnc") else ("cnc" if is_cnc else (mod_raw or "جاهز"))
                st_lbl = "كامل" if (dn > 0 and tot_pd >= dn) else "جزئي"
                if (state_filter == "الكل" or state_filter == st_lbl) and (kind_filter in ("الكل", "باب")):
                    prod_rows_display.append((pdate_s, ono_fmt, dq_i, meas, col, mod_disp, "باب", st_lbl))
                    if is_cnc:
                        prod_cnc += dq_i
                    else:
                        prod_ready += dq_i

            if jq_i > 0:
                jm = jq_i * parse_length_meters(jlen)
                total_jar_m += jm
                if is_standalone:
                    standalone_jar_qty += jq_i
                    standalone_jar_m += jm
                st_lbl = "كامل" if (jn > 0 and tot_pj >= jn) else "جزئي"
                if (state_filter == "الكل" or state_filter == st_lbl) and (kind_filter in ("الكل", "جرجوبة")):
                    prod_rows_display.append((pdate_s, ono_fmt, jq_i, jlen, col, "-", "جرجوبة", st_lbl))
                    prod_jar += jq_i

            if kq_i > 0:
                km = kq_i * parse_length_meters(klen)
                total_cov_m += km
                if is_standalone:
                    standalone_cov_qty += kq_i
                    standalone_cov_m += km
                st_lbl = "كامل" if (kn > 0 and tot_pk >= kn) else "جزئي"
                if (state_filter == "الكل" or state_filter == st_lbl) and (kind_filter in ("الكل", "كفر")):
                    prod_rows_display.append((pdate_s, ono_fmt, kq_i, klen, col, "-", "كفر", st_lbl))
                    prod_cov += kq_i

        self.t_prod_full.setRowCount(len(prod_rows_display))
        for r_i, row_vals in enumerate(prod_rows_display):
            st_val = row_vals[7]
            bg = QColor("#ECFDF5") if st_val == "كامل" else QColor("#FFFBEB")
            for c_i, val in enumerate(row_vals):
                it = QTableWidgetItem(str(val))
                it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                it.setBackground(bg)
                if c_i == 7:
                    it.setForeground(QColor("#065F46") if st_val == "كامل" else QColor("#92400E"))
                self.t_prod_full.setItem(r_i, c_i, it)
        self.lbl_prod_count.setText(f"السجلات: {len(prod_rows_display)}")

        # Table 2 in Tab 1: Production Stock (Surplus)
        stock_rows_display: list[tuple[str, str, int, str, str, str, str]] = []
        stk_cnc = stk_ready = stk_jar = stk_cov = 0
        for _sid, itype, ms, cl, md, sqty, src_ono, cdate in self.db.get_production_stock():
            src_s = str(src_ono or "").strip()
            cdate_s = str(cdate or "").strip()
            oinfo = all_orders_map.get(src_s, {})
            if cust and cust.lower() not in str(oinfo.get("customer", "")).lower():
                continue
            if not self._matches_period(cdate_s, exact_d, m, y):
                continue
            itype_s = str(itype or "").strip()
            disp_type = "كفر" if itype_s in ("كفرات", "كفر") else itype_s
            is_standalone_surplus = _to_int(oinfo.get("dn", 0)) <= 0
            sq_i = _to_int(sqty)
            if disp_type == "جرجوبة":
                jm_s = sq_i * parse_length_meters(str(ms or ""))
                total_jar_m += jm_s
                if is_standalone_surplus:
                    standalone_jar_qty += sq_i
                    standalone_jar_m += jm_s
            elif disp_type == "كفر":
                km_s = sq_i * parse_length_meters(str(ms or ""))
                total_cov_m += km_s
                if is_standalone_surplus:
                    standalone_cov_qty += sq_i
                    standalone_cov_m += km_s
            if kind_filter != "الكل" and disp_type != kind_filter:
                continue
            md_s = str(md or "").strip()
            if disp_type == "باب":
                is_cnc = self.db.is_cnc_order_model(md_s) or ("cnc" in md_s.lower())
                mod_disp = f"cnc ({md_s})" if (is_cnc and md_s and md_s.lower() != "cnc") else ("cnc" if is_cnc else (md_s or "جاهز"))
                if is_cnc:
                    stk_cnc += sq_i
                else:
                    stk_ready += sq_i
            elif disp_type == "جرجوبة":
                mod_disp = "-"
                stk_jar += sq_i
            else:
                mod_disp = "-"
                stk_cov += sq_i
            ono_disp = f"{src_s} #" if src_s else "-"
            stock_rows_display.append((cdate_s or "-", ono_disp, sq_i, str(ms or "-"), str(cl or "-"), mod_disp, disp_type))

        self.t_prod_stock.setRowCount(len(stock_rows_display))
        for r_i, row_vals in enumerate(stock_rows_display):
            for c_i, val in enumerate(row_vals):
                it = QTableWidgetItem(str(val))
                it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.t_prod_stock.setItem(r_i, c_i, it)
        self.lbl_stock_count.setText(f"أصناف المخزون الفائض: {len(stock_rows_display)}")

        self._last_inv_counts = {
            "prod_cnc": prod_cnc,
            "prod_ready": prod_ready,
            "prod_jar": prod_jar,
            "prod_cov": prod_cov,
            "stk_cnc": stk_cnc,
            "stk_ready": stk_ready,
            "stk_jar": stk_jar,
            "stk_cov": stk_cov,
            "standalone_jar_qty": standalone_jar_qty,
            "standalone_jar_m": standalone_jar_m,
            "total_jar_m": total_jar_m,
            "standalone_cov_qty": standalone_cov_qty,
            "standalone_cov_m": standalone_cov_m,
            "total_cov_m": total_cov_m,
        }
        self.lbl_inv_cnc.setText(f"أبواب CNC\nمنفّذ: {prod_cnc} | مخزني: {stk_cnc} | الإجمالي: {prod_cnc + stk_cnc}")
        self.lbl_inv_ready.setText(f"أبواب جاهزة\nمنفّذ: {prod_ready} | مخزني: {stk_ready} | الإجمالي: {prod_ready + stk_ready}")
        self.lbl_inv_jar.setText(f"الجراجيب\nمنفّذ: {prod_jar} | مخزني: {stk_jar} | الإجمالي: {prod_jar + stk_jar}")
        self.lbl_inv_cov.setText(f"الكفرات\nمنفّذ: {prod_cov} | مخزني: {stk_cov} | الإجمالي: {prod_cov + stk_cov}")
        self.lbl_inv_meters.setText(
            f"الجرجوب (منفصل): {standalone_jar_m:.2f} م ({standalone_jar_qty} عدد)\n"
            f"الكفر (منفصل): {standalone_cov_m:.2f} م ({standalone_cov_qty} عدد)\n"
            f"إجمالي الأمتار بالملحق: {total_jar_m:.2f} م | {total_cov_m:.2f} م"
        )

        # Orders / Customers / Measurements / Model+Color tabs
        conds: list[str] = []
        params: list[str] = []
        if cust:
            conds.append("customer LIKE ?")
            params.append(f"%{cust}%")
        if exact_d:
            conds.append("(order_date LIKE ? OR mfg_date LIKE ?)")
            params += [f"{exact_d}%", f"{exact_d}%"]
        elif m:
            conds.append("(order_date LIKE ? OR mfg_date LIKE ?)")
            params += [f"{m}%", f"{m}%"]
        elif y:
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
            rem2 = max(0.0, tot - paid_usd)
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

        period = f"تاريخ {exact_d}" if exact_d else (f"شهر {m}" if m else (f"سنة {y}" if y else "من بداية العمل لليوم"))
        who = f"العميل: {cust}" if cust else "كل العملاء"
        fin_part = (
            f" | القيمة: {total_val_all:.2f}$ | المدفوع: {total_paid_all:.2f}$ | الباقي: {max(0.0, total_val_all - total_paid_all):.2f}$"
            if self.can_view_finance
            else ""
        )
        self.summary_lbl.setText(
            f"{who} | الفترة: {period} | الفواتير: {len(rows)} | الأبواب المطلوبة: {int(total_doors_all)} | "
            f"وجبات الإنتاج: {len(prod_rows_display)} | المخزون الفائض: {len(stock_rows_display)}{fin_part}"
        )

    def print_stats_now(self) -> None:
        def read_rows(t: QTableWidget) -> list[list[str]]:
            return [
                [t.item(r, c).text() if t.item(r, c) else "" for c in range(t.columnCount())]
                for r in range(t.rowCount())
            ]

        rows_pf = "".join(f"<tr>{''.join(f'<td>{cell}</td>' for cell in r)}</tr>" for r in read_rows(self.t_prod_full))
        rows_ps = "".join(f"<tr>{''.join(f'<td>{cell}</td>' for cell in r)}</tr>" for r in read_rows(self.t_prod_stock))
        rows2 = "".join(
            f"<tr>{''.join(f'<td>{cell}</td>' for c_i, cell in enumerate(r) if self.can_view_finance or c_i not in (3, 4, 5))}</tr>"
            for r in read_rows(self.t2)
        )
        rows3 = "".join(
            f"<tr>{''.join(f'<td>{cell}</td>' for c_i, cell in enumerate(r) if self.can_view_finance or c_i != 2)}</tr>"
            for r in read_rows(self.t3)
        )
        rows4 = "".join(
            f"<tr>{''.join(f'<td>{cell}</td>' for c_i, cell in enumerate(r) if self.can_view_finance or c_i != 3)}</tr>"
            for r in read_rows(self.t4)
        )
        ic = self._last_inv_counts
        t2_head = (
            "<tr><th>العميل</th><th>عدد الفواتير</th><th>عدد الابواب</th><th>المبلغ الكلي $</th><th>المدفوع $</th><th>المتبقي $</th><th>طلبات متبقية</th></tr>"
            if self.can_view_finance
            else "<tr><th>العميل</th><th>عدد الفواتير</th><th>عدد الابواب</th><th>طلبات متبقية</th></tr>"
        )
        t3_head = (
            "<tr><th>القياس</th><th>عدد الابواب</th><th>قيمة الابواب $</th><th>عدد الفواتير</th></tr>"
            if self.can_view_finance
            else "<tr><th>القياس</th><th>عدد الابواب</th><th>عدد الفواتير</th></tr>"
        )
        t4_head = (
            "<tr><th>الموديل</th><th>اللون</th><th>العدد</th><th>القيمة $</th></tr>"
            if self.can_view_finance
            else "<tr><th>الموديل</th><th>اللون</th><th>العدد</th></tr>"
        )

        html = f"""
        <html dir="rtl"><head><meta charset="utf-8"><title>التقارير وكشف الإنتاج</title>
        <style>
        body{{font-family:'Times New Roman', Tahoma; margin:20px; background:#fff; color:#0f172a;}}
        h2{{text-align:center; color:#0F766E; margin-bottom:6px;}}
        .summary{{text-align:center; font-size:16px; font-weight:bold; border:1px solid #99F6E4; border-radius:8px; padding:10px; margin:12px 0; background:#F0FDFA; color:#115E59;}}
        .inv-grid{{display:grid; grid-template-columns:repeat(5,1fr); gap:8px; margin:12px 0 18px 0;}}
        .inv-card{{border:1px solid #CBD5E1; border-radius:8px; padding:10px; text-align:center; background:#F8FAFC; font-weight:bold; font-size:13px; line-height:1.6;}}
        h3{{color:#0F766E; border-bottom:2px solid #0F766E; padding-bottom:4px; margin-top:18px;}}
        table{{width:100%; border-collapse:collapse; margin-bottom:16px;}}
        th{{background:#0F766E; color:white; padding:7px; border:1px solid #334155; font-size:14px;}}
        td{{padding:6px; border:1px solid #CBD5E1; text-align:center; font-size:14px; font-weight:bold;}}
        tr:nth-child(even) td{{background:#F8FAFC;}}
        @media print{{ button{{display:none;}} }}
        </style></head><body>
        <h2>التقارير وكشوفات الإنتاج — عطاء الوارث</h2>
        <div class="summary">{self.summary_lbl.text()}</div>
        <h3>1) كشوفات الإنتاج الكامل والجزئي</h3>
        <table><tr><th>التاريخ</th><th>رقم الطلب</th><th>العدد</th><th>القياس</th><th>اللون</th><th>الموديل</th><th>النوع</th><th>الحالة</th></tr>{rows_pf or '<tr><td colspan="8">لا توجد سجلات إنتاج في هذه الفترة</td></tr>'}</table>
        <h3>2) جدول الإنتاج المخزني (الفائض)</h3>
        <table><tr><th>التاريخ</th><th>رقم الطلب</th><th>العدد</th><th>القياس</th><th>اللون</th><th>الموديل</th><th>النوع</th></tr>{rows_ps or '<tr><td colspan="7">لا يوجد إنتاج مخزني فائض في هذه الفترة</td></tr>'}</table>
        <h3>3) الجرد العام (منفّذ + مخزني)</h3>
        <div class="inv-grid">
          <div class="inv-card">أبواب CNC<br>منفّذ: {ic['prod_cnc']} | مخزني: {ic['stk_cnc']}<br>الإجمالي: {ic['prod_cnc'] + ic['stk_cnc']}</div>
          <div class="inv-card">أبواب جاهزة<br>منفّذ: {ic['prod_ready']} | مخزني: {ic['stk_ready']}<br>الإجمالي: {ic['prod_ready'] + ic['stk_ready']}</div>
          <div class="inv-card">الجراجيب<br>منفّذ: {ic['prod_jar']} | مخزني: {ic['stk_jar']}<br>الإجمالي: {ic['prod_jar'] + ic['stk_jar']}</div>
          <div class="inv-card">الكفرات<br>منفّذ: {ic['prod_cov']} | مخزني: {ic['stk_cov']}<br>الإجمالي: {ic['prod_cov'] + ic['stk_cov']}</div>
          <div class="inv-card" style="background:#ECFDF5;border-color:#6EE7B7;color:#065F46;">الجرجوب (منفصل): {ic.get('standalone_jar_m', 0.0):.2f} م ({ic.get('standalone_jar_qty', 0)} عدد)<br>الكفر (منفصل): {ic.get('standalone_cov_m', 0.0):.2f} م ({ic.get('standalone_cov_qty', 0)} عدد)<br>الكل بالملحق: {ic.get('total_jar_m', 0.0):.2f} م | {ic.get('total_cov_m', 0.0):.2f} م</div>
        </div>
        <h3>4) ملخص سحب العملاء</h3>
        <table>{t2_head}{rows2}</table>
        <h3>5) القياسات المطلوبة</h3>
        <table>{t3_head}{rows3}</table>
        <h3>6) اللون + الموديل</h3>
        <table>{t4_head}{rows4}</table>
        <center><button onclick="window.print()" style="font-size:17px; padding:10px 32px; background:#0F766E; color:white; border:none; border-radius:8px; cursor:pointer;">طباعة التقرير</button></center>
        </body></html>
        """
        ff = tempfile.NamedTemporaryFile(delete=False, suffix=".html", mode="w", encoding="utf-8")
        ff.write(html)
        ff.close()
        webbrowser.open(ff.name)


class AlertsDialog(QDialog):
    """واجهة تنبيهات حديثة ومنظمة للتأخير، القريب، السراج، ونواقص المخزن"""

    def __init__(
        self,
        late_rows: list[dict],
        soon_rows: list[dict],
        siraj_rows: list[dict],
        warehouse_rows: list[tuple[str, float, str, float]],
        main_win: Optional["MainWindow"] = None,
    ) -> None:
        super().__init__(main_win)
        self.main_win = main_win
        self.setWindowTitle("مركز التنبيهات الذكي — التسليم والسراج والمخزن")
        self.resize(940, 620)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        # Top Header & KPI Cards
        hdr = QHBoxLayout()
        title = QLabel("مركز التنبيهات والمتابعة اليومية")
        title.setStyleSheet("font-size:17px; font-weight:700; color:#0F172A;")
        sub = QLabel(f"تحديث اليوم: {date.today()}")
        sub.setObjectName("StatLabel")
        hdr.addWidget(title)
        hdr.addStretch(1)
        hdr.addWidget(sub)
        layout.addLayout(hdr)

        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(10)
        kpi_defs = [
            ("بانتظار السراج", len(siraj_rows), "#EEF2FF", "#C7D2FE", "#3730A3", 0),
            ("طلبات متأخرة", len(late_rows), "#FFF1F2", "#FECDD3", "#9F1239", 1),
            ("قريبة التسليم", len(soon_rows), "#FFFBEB", "#FDE68A", "#92400E", 2),
            ("نواقص المخزن", len(warehouse_rows), "#F0FDFA", "#99F6E4", "#115E59", 3),
        ]
        self.tabs = QTabWidget()
        for cap, cnt, bg, brd, fg, tab_idx in kpi_defs:
            card_btn = QPushButton(f"{cap}\n{cnt}")
            card_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            card_btn.setStyleSheet(
                f"background:{bg}; border:1px solid {brd}; border-radius:10px; padding:10px 12px; "
                f"font-size:14px; font-weight:700; color:{fg}; text-align:center;"
            )
            card_btn.clicked.connect(lambda _=False, idx=tab_idx: self.tabs.setCurrentIndex(idx))
            kpi_row.addWidget(card_btn, 1)
        layout.addLayout(kpi_row)

        # Tab 1: Pending Siraj Sales
        t_siraj = QTableWidget(0, 6)
        t_siraj.setHorizontalHeaderLabels(["رقم الطلب", "اسم العميل", "الإجمالي $", "المدفوع $", "الحالة", "إجراء"])
        t_siraj.verticalHeader().setVisible(False)
        t_siraj.verticalHeader().setDefaultSectionSize(38)
        t_siraj.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        t_siraj.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        t_siraj.setRowCount(len(siraj_rows))
        for r_i, item in enumerate(siraj_rows):
            ono = str(item["order_no"])
            vals = [
                f"#{ono}",
                str(item["customer"]),
                f"${item['total_usd']:,.2f}",
                f"${item['paid_usd']:,.2f}",
                "مستلم بالكامل — بانتظار السراج",
            ]
            for c_i, val in enumerate(vals):
                it = QTableWidgetItem(val)
                it.setBackground(QColor("#EEF2FF"))
                if c_i != 1:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                t_siraj.setItem(r_i, c_i, it)
            act_btn = QPushButton("تأكيد السراج")
            act_btn.setStyleSheet(
                "background:#4338CA; color:#FFFFFF; border:none; border-radius:6px; padding:4px 10px; font-size:12px; font-weight:700;"
            )
            act_btn.clicked.connect(lambda _=False, target=ono: self._open_siraj(target))
            t_siraj.setCellWidget(r_i, 5, act_btn)
        self.tabs.addTab(t_siraj, f"السراج ({len(siraj_rows)})")

        # Tab 2 & 3 helper for delivery alerts
        def build_deliv_table(rows_data: list[dict], bg_hex: str, fg_hex: str) -> QTableWidget:
            tbl = QTableWidget(0, 6)
            tbl.setHorizontalHeaderLabels(["رقم الطلب", "اسم العميل", "تاريخ التسليم", "المتبقي قطع", "التنبيه", "فتح"])
            tbl.verticalHeader().setVisible(False)
            tbl.verticalHeader().setDefaultSectionSize(38)
            tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
            tbl.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
            tbl.setRowCount(len(rows_data))
            for r_i, item in enumerate(rows_data):
                ono = str(item["order_no"])
                vals = [
                    f"#{ono}",
                    str(item["customer"]),
                    str(item["delivery_date"]),
                    str(item["rem_pieces"]),
                    str(item["alert_txt"]),
                ]
                for c_i, val in enumerate(vals):
                    it = QTableWidgetItem(val)
                    it.setBackground(QColor(bg_hex))
                    if c_i != 1:
                        it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                    if c_i == 4:
                        it.setForeground(QColor(fg_hex))
                    tbl.setItem(r_i, c_i, it)
                obtn = QPushButton("عرض الطلب")
                obtn.setStyleSheet(
                    "background:#0F766E; color:#FFFFFF; border:none; border-radius:6px; padding:4px 10px; font-size:12px; font-weight:700;"
                )
                obtn.clicked.connect(lambda _=False, target=ono: self._open_order(target))
                tbl.setCellWidget(r_i, 5, obtn)
            return tbl

        self.tabs.addTab(build_deliv_table(late_rows, "#FFF1F2", "#9F1239"), f"متأخرة ({len(late_rows)})")
        self.tabs.addTab(build_deliv_table(soon_rows, "#FFFBEB", "#92400E"), f"قريبة التسليم ({len(soon_rows)})")

        # Tab 4: Critical Warehouse Alerts
        t_wh = QTableWidget(0, 4)
        t_wh.setHorizontalHeaderLabels(["المادة", "المتبقي الحالي", "الوحدة", "الحد الحرج"])
        t_wh.verticalHeader().setVisible(False)
        t_wh.verticalHeader().setDefaultSectionSize(36)
        t_wh.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        t_wh.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        t_wh.setRowCount(len(warehouse_rows))
        for r_i, (nm, rem, u, min_a) in enumerate(warehouse_rows):
            bg = QColor("#FFF1F2") if rem <= 0 else QColor("#FFFBEB")
            for c_i, val in enumerate([nm, f"{rem:g}", u, f"{min_a:g}"]):
                it = QTableWidgetItem(str(val))
                it.setBackground(bg)
                if c_i > 0:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                t_wh.setItem(r_i, c_i, it)
        self.tabs.addTab(t_wh, f"نواقص المخزن ({len(warehouse_rows)})")

        # Auto-select first non-empty tab
        if siraj_rows:
            self.tabs.setCurrentIndex(0)
        elif late_rows:
            self.tabs.setCurrentIndex(1)
        elif soon_rows:
            self.tabs.setCurrentIndex(2)
        elif warehouse_rows:
            self.tabs.setCurrentIndex(3)

        layout.addWidget(self.tabs, 1)

        footer = QHBoxLayout()
        if self.main_win and self.main_win.has_perm("warehouse"):
            wh_btn = QPushButton("فتح المخزن")
            wh_btn.clicked.connect(lambda: (self.accept(), self.main_win.open_warehouse()))
            footer.addWidget(wh_btn)
        footer.addStretch(1)
        done_btn = QPushButton("إغلاق")
        done_btn.setObjectName("PrimaryBtn")
        done_btn.clicked.connect(self.accept)
        footer.addWidget(done_btn)
        layout.addLayout(footer)

    def _open_order(self, order_no: str) -> None:
        if not self.main_win:
            return
        row = self.main_win._fetch_order_row(order_no)
        if row:
            self.main_win.fill_fields(row)
        self.accept()

    def _open_siraj(self, order_no: str) -> None:
        if not self.main_win:
            return
        self.accept()
        self.main_win.open_siraj_for_order(order_no)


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
            f"المتبقي: ${rem_usd:,.2f}"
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
        if curr == "$":
            rt = 1.0
            amt_usd = amt
        else:
            rt = self.sp_rate.value()
            if rt <= 0:
                QMessageBox.warning(self, "تنبيه", "أدخل سعر الصرف لتحويل الدفعة من الدينار إلى الدولار.")
                return
            amt_usd = amt / rt
        self.db.cur.execute(
            "INSERT INTO payment_logs (order_no, pay_date, amount, currency, exchange_rate, amount_usd, notes) "
            "VALUES (?,?,?,?,?,?,?)",
            (
                self.order_no,
                self.inp_date.text().strip() or str(date.today()),
                amt,
                curr,
                rt,
                round(amt_usd, 2),
                self.inp_notes.text().strip(),
            ),
        )
        self.db.conn.commit()
        self.db.touch_order(self.order_no)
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
        lid = _to_int(lid_item.text())
        srow = self.db.cur.execute("SELECT sync_uid FROM payment_logs WHERE id=?", (lid,)).fetchone()
        suid = str(srow[0] or "").strip() if srow else ""
        self.db.record_tombstone("subLogs", suid or f"pay-{lid}")
        self.db.cur.execute("DELETE FROM payment_logs WHERE id=?", (lid,))
        self.db.conn.commit()
        self.db.touch_order(self.order_no)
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

        deliv_rule_lbl = QLabel("ملاحظة: الوجبات المسجلة ثابتة لمنع التضارب — للتصحيح احذف الوجبة وأدخلها من جديد.")
        deliv_rule_lbl.setStyleSheet("background:#FFFBEB; border:1px solid #FDE68A; border-radius:6px; padding:6px 10px; font-size:12px; font-weight:700; color:#92400E;")
        layout.addWidget(deliv_rule_lbl)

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
        self.db.touch_order(self.order_no)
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
        srow = self.db.cur.execute("SELECT sync_uid FROM delivery_logs WHERE id=?", (lid,)).fetchone()
        suid = str(srow[0] or "").strip() if srow else ""
        self.db.record_tombstone("subLogs", suid or f"deliv-{lid}")
        self.db.cur.execute("DELETE FROM delivery_logs WHERE id=?", (lid,))
        self.db.conn.commit()
        self.db.touch_order(self.order_no)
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

        prod_rule_lbl = QLabel("ملاحظة: الوجبات المسجلة ثابتة لمنع التضارب — للتصحيح احذف الوجبة وأدخلها من جديد.")
        prod_rule_lbl.setStyleSheet("background:#FFFBEB; border:1px solid #FDE68A; border-radius:6px; padding:6px 10px; font-size:12px; font-weight:700; color:#92400E;")
        layout.addWidget(prod_rule_lbl)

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
        cur_pd, cur_pj, cur_pk = self.db.get_produced_totals(self.order_no)
        over_parts: list[str] = []
        if cur_pd + dq > self.dn:
            over_parts.append(f"الأبواب: سيتم تسجيل {cur_pd + dq} من أصل {self.dn} مطلوب")
        if cur_pj + jq > self.jn:
            over_parts.append(f"الجراجيب: سيتم تسجيل {cur_pj + jq} من أصل {self.jn} مطلوب")
        if cur_pk + kq > self.kn:
            over_parts.append(f"الكفرات: سيتم تسجيل {cur_pk + kq} من أصل {self.kn} مطلوب")
        if over_parts:
            ans = QMessageBox.question(
                self,
                "تأكيد تسجيل كمية فائضة",
                "الكمية المدخلة تتجاوز المطلوب في الفاتورة وسيتم تحويل الفائض للإنتاج المخزني:\n\n"
                + "\n".join(over_parts)
                + "\n\nهل تريد متابعة التسجيل؟",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if ans != QMessageBox.StandardButton.Yes:
                return
        self.db.cur.execute(
            "INSERT INTO production_logs (order_no, prod_date, doors_qty, jargouba_qty, kafarat_qty, notes) "
            "VALUES (?,?,?,?,?,?)",
            (self.order_no, self.inp_date.text().strip() or str(date.today()), dq, jq, kq, self.inp_notes.text().strip()),
        )
        self.db.conn.commit()
        self.db.touch_order(self.order_no)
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
        srow = self.db.cur.execute("SELECT sync_uid FROM production_logs WHERE id=?", (lid,)).fetchone()
        suid = str(srow[0] or "").strip() if srow else ""
        self.db.record_tombstone("subLogs", suid or f"prod-{lid}")
        self.db.cur.execute("DELETE FROM production_logs WHERE id=?", (lid,))
        self.db.conn.commit()
        self.db.touch_order(self.order_no)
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
        rem_usd = max(0.0, tot_usd - paid_usd)
        pay_logs = self.db.get_payment_logs(self.order_no)
        dep_txt = (
            f"${paid_in:,.2f}"
            if curr == "$"
            else f"{paid_in:,.0f} د.ع = ${paid_usd:,.2f} (صرف {rate:,.0f})"
        )

        fin_pairs = [
            ("سعر الباب / الجرجوبة / الكفرات:", f"{_to_float(self.d['price']):.2f}$ / {_to_float(self.d['jargouba_price']):.2f}$ / {_to_float(self.d['kafarat_price']):.2f}$"),
            ("المبلغ الكلي ($):", f"${tot_usd:,.2f}"),
            ("العربون / إجمالي المدفوع:", dep_txt),
            ("المتبقي ($):", f"${rem_usd:,.2f}"),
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
        b_edit = QPushButton("تعديل الطلب")
        b_edit.clicked.connect(lambda: (self.accept(), self.main_win.open_edit_order_dialog(self.order_no)))
        b_pc = QPushButton("طباعة للعميل")
        b_pc.clicked.connect(lambda: self.main_win.show_invoice(db_row, mode="client"))
        b_pp = QPushButton("طباعة للإنتاج")
        b_pp.clicked.connect(lambda: self.main_win.show_invoice(db_row, mode="production"))
        b_cls = QPushButton("إغلاق")
        b_cls.clicked.connect(self.accept)

        b_rec.setVisible(self.main_win.has_perm("delivery"))
        b_pay.setVisible(self.main_win.has_perm("payments") and self.main_win.has_perm("finance_view"))
        b_prd.setVisible(self.main_win.has_perm("production"))
        b_srj.setVisible(self.main_win.has_perm("siraj"))
        b_edit.setVisible(self.main_win.has_perm("orders_edit"))
        b_pc.setVisible(self.main_win.has_perm("print_client") and self.main_win.has_perm("finance_view"))
        b_pp.setVisible(self.main_win.has_perm("print_prod"))

        btns.addWidget(b_rec)
        btns.addWidget(b_pay)
        btns.addWidget(b_prd)
        btns.addWidget(b_srj)
        btns.addWidget(b_edit)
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

        # Top Operational Alerts & Insights Strip (clickable action cards)
        self._first_setup_issue_item: str = ""
        sum_row = QHBoxLayout()
        sum_row.setSpacing(8)
        self.btn_alert_depleted = QPushButton("")
        self.btn_alert_low = QPushButton("")
        self.btn_alert_links = QPushButton("")
        self.btn_alert_core_mov = QPushButton("")

        self.btn_alert_depleted.clicked.connect(
            lambda: (self.tabs.setCurrentIndex(0), self._set_balance_filter("critical"))
        )
        self.btn_alert_low.clicked.connect(
            lambda: (self.tabs.setCurrentIndex(0), self._set_balance_filter("critical"))
        )
        self.btn_alert_links.clicked.connect(self._open_first_setup_issue)
        self.btn_alert_core_mov.clicked.connect(lambda: self.tabs.setCurrentIndex(2))

        for btn in (
            self.btn_alert_depleted,
            self.btn_alert_low,
            self.btn_alert_links,
            self.btn_alert_core_mov,
        ):
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setStyleSheet(
                "text-align:right; background:#F8FAFC; border:1px solid #E2E8F0; border-radius:8px; "
                "padding:7px 10px; font-weight:700; color:#1E293B; font-size:12px;"
            )
            sum_row.addWidget(btn, 1)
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
        btn_open_prev.clicked.connect(lambda: self.tabs.setCurrentIndex(5))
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

        self.lbl_in_default_veneer = QLabel("القشرة المرتبطة:")
        self.in_default_veneer = QComboBox()
        self.in_default_veneer.setEditable(True)
        self.in_default_veneer.lineEdit().setPlaceholderText("اختياري: اسم القشرة المرتبطة بهذا الصنف...")
        self.in_default_veneer.currentTextChanged.connect(lambda _t: self._on_link_text_changed("veneer"))

        self.lbl_in_default_edge = QLabel("شريط الحافة المرتبط:")
        self.in_default_edge = QComboBox()
        self.in_default_edge.setEditable(True)
        self.in_default_edge.lineEdit().setPlaceholderText("اختر شريط الحافة المرتبط بهذه القشرة/الصنف...")
        self.in_default_edge.currentTextChanged.connect(lambda _t: self._on_link_text_changed("edge_band"))

        self.lbl_in_edge_veneer_ro = QLabel("القشرة المرتبطة (للقراءة فقط):")
        self.in_edge_veneer_ro = QLineEdit()
        self.in_edge_veneer_ro.setReadOnly(True)
        self.in_edge_veneer_ro.setPlaceholderText("غير مربوط")
        self.in_edge_veneer_ro.setStyleSheet(
            "background:#F1F5F9; color:#334155; border:1px solid #CBD5E1; border-radius:6px; padding:5px 8px; font-weight:700;"
        )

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
        ig.addWidget(self.lbl_in_edge_veneer_ro, 6, 0)
        ig.addWidget(self.in_edge_veneer_ro, 6, 1, 1, 3)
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

        self.lbl_acc_ref = QLabel("")
        self.lbl_acc_ref.setWordWrap(True)
        self.lbl_acc_ref.setStyleSheet(
            "background:#F8FAFC; border:1px solid #CBD5E1; border-radius:8px; padding:7px; color:#334155; font-size:12px;"
        )
        v4.addWidget(self.lbl_acc_ref)
        tabs.addTab(p4, "4) تركيبة المواد (الأبواب)")

        # Tab 5: CNC Models (independent catalog — no warehouse balance or deduction)
        self._cnc_model_image_path = ""
        self._cnc_model_clear_image = False
        self._editing_cnc_model_name = ""

        p_cnc = QWidget()
        v_cnc = QVBoxLayout(p_cnc)
        v_cnc.setSpacing(8)
        v_cnc.setContentsMargins(6, 8, 6, 6)

        cnc_info = QLabel(
            "موديلات CNC تعريفية فقط (ليست مادة مخزنية، لا رصيد لها ولا تُخصم من المخزن). "
            "يتم فلترتها في الطلب حسب القياس (عالي ≥ 216 / ناصي ≤ 215)، والقشرة المرتبطة إجبارية من قشرات المخزن الحالية فقط."
        )
        cnc_info.setWordWrap(True)
        cnc_info.setStyleSheet(
            "background:#F0F9FF; border:1px solid #BAE6FD; border-radius:8px; padding:8px; color:#0C4A6E; font-weight:700; font-size:12px;"
        )
        v_cnc.addWidget(cnc_info)

        cm_box = QFrame()
        cm_box.setObjectName("PricingGrid")
        cm_g = QGridLayout(cm_box)
        cm_g.setSpacing(8)
        cm_g.setContentsMargins(10, 10, 10, 10)

        self.cnc_m_name = QLineEdit()
        self.cnc_m_name.setPlaceholderText("مثال: CNC-01 (بدون الحاجة لكتابة H أو L)")

        self.cnc_m_bracket = QComboBox()
        self.cnc_m_bracket.addItem("— اختر القياس —", "")
        self.cnc_m_bracket.addItem("عالي (216 فما فوق)", "large")
        self.cnc_m_bracket.addItem("ناصي (215 فما دون)", "small")

        self.cnc_m_veneer = QComboBox()
        self.cnc_m_veneer.setEditable(False)

        self.cnc_m_notes = QLineEdit()
        self.cnc_m_notes.setPlaceholderText("ملاحظات اختيارية...")

        cm_img_box = QFrame()
        cm_img_box.setObjectName("SummaryBox")
        cm_ib = QHBoxLayout(cm_img_box)
        cm_ib.setContentsMargins(8, 6, 8, 6)
        cm_ib.setSpacing(10)
        self.cnc_m_img_preview = QLabel("لا توجد\nصورة")
        self.cnc_m_img_preview.setFixedSize(56, 56)
        self.cnc_m_img_preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.cnc_m_img_preview.setStyleSheet(
            "border: 1px dashed #CBD5E1; background: #FFFFFF; border-radius: 6px; color: #94A3B8; font-size: 10px;"
        )
        self.cnc_m_img_status = QLabel("اختياري: صورة الباب (تظهر تلقائياً في أسفل الفاتورة عند اختيار الموديل)")
        self.cnc_m_img_status.setStyleSheet("color:#475569; font-size:12px;")
        self.cnc_m_img_status.setWordWrap(True)
        btn_cm_pick_img = QPushButton("اختر صورة")
        btn_cm_pick_img.clicked.connect(self._choose_cnc_model_image)
        self.btn_cm_clr_img = QPushButton("إزالة")
        self.btn_cm_clr_img.clicked.connect(lambda: self._set_cnc_model_image_preview("", cleared=True))
        self.btn_cm_clr_img.setVisible(False)
        cm_ib.addWidget(self.cnc_m_img_preview)
        cm_ib.addWidget(self.cnc_m_img_status, 1)
        cm_ib.addWidget(btn_cm_pick_img)
        cm_ib.addWidget(self.btn_cm_clr_img)

        cm_g.addWidget(QLabel("اسم الموديل:"), 0, 0)
        cm_g.addWidget(self.cnc_m_name, 0, 1)
        cm_g.addWidget(QLabel("الارتباط بالقياس:"), 0, 2)
        cm_g.addWidget(self.cnc_m_bracket, 0, 3)
        cm_g.addWidget(QLabel("القشرة المرتبطة (إجبارية):"), 1, 0)
        cm_g.addWidget(self.cnc_m_veneer, 1, 1)
        cm_g.addWidget(QLabel("ملاحظات:"), 1, 2)
        cm_g.addWidget(self.cnc_m_notes, 1, 3)
        cm_g.addWidget(QLabel("صورة الباب:"), 2, 0)
        cm_g.addWidget(cm_img_box, 2, 1, 1, 3)

        cm_btns = QHBoxLayout()
        cm_btns.setSpacing(8)
        self.btn_cm_save = QPushButton("حفظ الموديل")
        self.btn_cm_save.setObjectName("PrimaryBtn")
        self.btn_cm_save.clicked.connect(self._save_cnc_model)
        btn_cm_new = QPushButton("موديل جديد / مسح الحقول")
        btn_cm_new.clicked.connect(self._reset_cnc_model_form)
        self.btn_cm_del = QPushButton("حذف الموديل المحدد")
        self.btn_cm_del.setStyleSheet(
            "background:#FFF1F2; color:#BE123C; border:1px solid #FECDD3; border-radius:6px; padding:6px 12px; font-weight:700;"
        )
        self.btn_cm_del.clicked.connect(self._delete_cnc_model)
        cm_btns.addWidget(self.btn_cm_save, 2)
        cm_btns.addWidget(btn_cm_new, 1)
        cm_btns.addWidget(self.btn_cm_del, 1)
        cm_g.addLayout(cm_btns, 3, 0, 1, 4)

        v_cnc.addWidget(cm_box)

        self.cnc_models_table = QTableWidget(0, 5)
        self.cnc_models_table.setHorizontalHeaderLabels(["صورة", "اسم الموديل", "القياس", "القشرة المرتبطة", "ملاحظات"])
        self.cnc_models_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.cnc_models_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.cnc_models_table.verticalHeader().setDefaultSectionSize(48)
        cm_hdr = self.cnc_models_table.horizontalHeader()
        cm_hdr.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        cm_hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        cm_hdr.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        cm_hdr.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.cnc_models_table.setColumnWidth(0, 68)
        self.cnc_models_table.setColumnWidth(2, 130)
        self.cnc_models_table.cellClicked.connect(self._on_cnc_model_row_clicked)
        v_cnc.addWidget(self.cnc_models_table, 1)
        tabs.addTab(p_cnc, "5) موديلات CNC")

        # Tab 6: Complete Door Preview & Calculator (Jarjooba + Covers + Veneer + Face + Other Material)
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
        tabs.addTab(p5, "6) معاينة وحاسبة الباب الكامل")

        # Tab 7: Jarjooba & Covers BOM Rules (Set mode + Per-meter standalone mode)
        self._editing_trim_rule_id: Optional[int] = None
        p_trim = QWidget()
        v_trim = QVBoxLayout(p_trim)
        v_trim.setSpacing(10)
        v_trim.setContentsMargins(6, 8, 6, 6)

        trim_info = QLabel(
            "تحديد استهلاك القشرة (m²) للجراجيب والكفرات: "
            "نظام الطقم يُستخدم عند تفعيل «مع الأبواب» (الجرجوب = 2 قائم + رأس، الكفرات = 4 قوائم + 2 رأس قصيرة)، "
            "ونظام المتر يُستخدم للقطع المنفردة بدون أبواب أو عند إلغاء «مع الأبواب»."
        )
        trim_info.setWordWrap(True)
        trim_info.setStyleSheet(
            "background:#F0FDFA; border:1px solid #99F6E4; border-radius:8px; padding:8px; color:#134E4A; font-weight:700; font-size:12px;"
        )
        v_trim.addWidget(trim_info)

        # Section 1: Set Rules (with doors)
        set_box = QFrame()
        set_box.setObjectName("PricingGrid")
        set_lay = QVBoxLayout(set_box)
        set_lay.setSpacing(8)
        set_lay.setContentsMargins(10, 10, 10, 10)
        set_hdr = QLabel("أولاً: نظام الطقم (مع الأبواب) — شرائح الطول")
        set_hdr.setStyleSheet("font-weight:800; color:#0F172A; font-size:13px;")
        set_lay.addWidget(set_hdr)

        ts_form = QHBoxLayout()
        ts_form.setSpacing(8)
        self.trim_set_type = QComboBox()
        self.trim_set_type.addItem("جرجوب (2 قائم + رأس)", "jarjooba")
        self.trim_set_type.addItem("كفرات (4 قوائم + 2 رأس قصيرة)", "covers")
        self.trim_set_maxlen = QDoubleSpinBox()
        self.trim_set_maxlen.setRange(0.0, 1000.0)
        self.trim_set_maxlen.setDecimals(1)
        self.trim_set_maxlen.setSingleStep(5.0)
        self.trim_set_maxlen.setSpecialValueText("مفتوح (فما فوق)")
        self.trim_set_qty = QDoubleSpinBox()
        self.trim_set_qty.setRange(0.01, 100.0)
        self.trim_set_qty.setDecimals(3)
        self.trim_set_qty.setSingleStep(0.25)
        self.trim_set_qty.setValue(2.0)

        btn_ts_save = QPushButton("حفظ / إضافة شريحة")
        btn_ts_save.setObjectName("SaveBtn")
        btn_ts_save.clicked.connect(self._save_trim_set_rule)
        btn_ts_new = QPushButton("تفريغ")
        btn_ts_new.clicked.connect(self._reset_trim_set_form)

        ts_form.addWidget(QLabel("النوع:"))
        ts_form.addWidget(self.trim_set_type)
        ts_form.addWidget(QLabel("حتى طول (سم):"))
        ts_form.addWidget(self.trim_set_maxlen)
        ts_form.addWidget(QLabel("القشرة (م² / طقم):"))
        ts_form.addWidget(self.trim_set_qty)
        ts_form.addWidget(btn_ts_save)
        ts_form.addWidget(btn_ts_new)
        set_lay.addLayout(ts_form)

        self.trim_set_table = QTableWidget(0, 4)
        self.trim_set_table.setHorizontalHeaderLabels(["المعرف", "النوع", "شريحة الطول", "القشرة (م² / طقم)"])
        self.trim_set_table.setColumnHidden(0, True)
        self.trim_set_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.trim_set_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.trim_set_table.verticalHeader().setVisible(False)
        self.trim_set_table.verticalHeader().setDefaultSectionSize(28)
        self.trim_set_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.trim_set_table.cellClicked.connect(self._on_trim_set_row_clicked)
        set_lay.addWidget(self.trim_set_table, 1)

        ts_foot = QHBoxLayout()
        btn_ts_del = QPushButton("حذف الشريحة المحددة")
        btn_ts_del.setObjectName("DeleteBtn")
        btn_ts_del.clicked.connect(self._delete_trim_set_rule)
        btn_ts_reset = QPushButton("إعادة القيم الافتراضية")
        btn_ts_reset.clicked.connect(self._reset_trim_bom_defaults)
        ts_foot.addWidget(btn_ts_del)
        ts_foot.addStretch(1)
        ts_foot.addWidget(btn_ts_reset)
        set_lay.addLayout(ts_foot)
        v_trim.addWidget(set_box, 1)

        # Section 2: Per-meter standalone rules
        m_box = QFrame()
        m_box.setObjectName("PricingGrid")
        m_lay = QVBoxLayout(m_box)
        m_lay.setSpacing(8)
        m_lay.setContentsMargins(10, 10, 10, 10)
        m_hdr = QLabel("ثانياً: نظام القطعة المنفردة (بالمتر — بدون أبواب أو عند إلغاء «مع الأبواب»)")
        m_hdr.setStyleSheet("font-weight:800; color:#0F172A; font-size:13px;")
        m_lay.addWidget(m_hdr)

        m_row = QHBoxLayout()
        m_row.setSpacing(10)
        self.trim_jar_meter_sp = QDoubleSpinBox()
        self.trim_jar_meter_sp.setRange(0.01, 10.0)
        self.trim_jar_meter_sp.setDecimals(3)
        self.trim_jar_meter_sp.setSingleStep(0.05)
        self.trim_jar_meter_sp.setValue(0.4)
        self.trim_jar_meter_sp.valueChanged.connect(self._update_trim_meter_example)

        self.trim_cov_meter_sp = QDoubleSpinBox()
        self.trim_cov_meter_sp.setRange(0.01, 10.0)
        self.trim_cov_meter_sp.setDecimals(3)
        self.trim_cov_meter_sp.setSingleStep(0.05)
        self.trim_cov_meter_sp.setValue(0.3)
        self.trim_cov_meter_sp.valueChanged.connect(self._update_trim_meter_example)

        btn_m_save = QPushButton("حفظ معاملات المتر")
        btn_m_save.setObjectName("SaveBtn")
        btn_m_save.clicked.connect(self._save_trim_meter_rates)

        m_row.addWidget(QLabel("الجرجوب المنفرد (م² لكل متر طول):"))
        m_row.addWidget(self.trim_jar_meter_sp)
        m_row.addWidget(QLabel("الكفر المنفرد (م² لكل متر طول):"))
        m_row.addWidget(self.trim_cov_meter_sp)
        m_row.addWidget(btn_m_save)
        m_row.addStretch(1)
        m_lay.addLayout(m_row)

        self.lbl_trim_meter_ex = QLabel("")
        self.lbl_trim_meter_ex.setWordWrap(True)
        self.lbl_trim_meter_ex.setStyleSheet(
            "background:#F8FAFC; border:1px solid #CBD5E1; border-radius:6px; padding:7px; color:#334155; font-size:12px;"
        )
        m_lay.addWidget(self.lbl_trim_meter_ex)
        v_trim.addWidget(m_box)

        tabs.addTab(p_trim, "7) تركيبة الجراجيب والكفرات")

        # Tab 8: أنواع الكيلونات (معاينة الشكل والاسم والعدد — تعديل يدوي فقط)
        p_locks = QWidget()
        v_locks = QVBoxLayout(p_locks)
        v_locks.setContentsMargins(10, 10, 10, 10)
        v_locks.setSpacing(10)

        lbl_lock_note = QLabel(
            "إدارة أنواع الكيلونات المتوفرة في المخزن (صورة / شكل الكيلون + الاسم + العدد). "
            "تظهر هذه القائمة مباشرة في فاتورة الطلب للاختيار، ويتم تعديل العدد يدوياً هنا بدون خصم تلقائي."
        )
        lbl_lock_note.setWordWrap(True)
        lbl_lock_note.setStyleSheet(
            "background:#F0FDFA; border:1px solid #99F6E4; border-radius:6px; padding:8px 10px; color:#0F766E; font-weight:600;"
        )
        v_locks.addWidget(lbl_lock_note)

        lock_form_box = QFrame()
        lock_form_box.setObjectName("Card")
        lf_lay = QHBoxLayout(lock_form_box)
        lf_lay.setContentsMargins(12, 10, 12, 10)
        lf_lay.setSpacing(14)

        # Right side: fields
        lf_grid = QGridLayout()
        lf_grid.setSpacing(8)
        self._editing_lock_id: Optional[int] = None
        self._lock_image_token: str = "__KEEP__"

        self.lock_name_inp = QLineEdit()
        self.lock_name_inp.setPlaceholderText("مثال: كيلون تركي ذهبي")
        self.lock_qty_sp = QDoubleSpinBox()
        self.lock_qty_sp.setRange(0, 1_000_000)
        self.lock_qty_sp.setDecimals(0)
        self.lock_min_sp = QDoubleSpinBox()
        self.lock_min_sp.setRange(0, 1_000_000)
        self.lock_min_sp.setDecimals(0)
        self.lock_notes_inp = QLineEdit()
        self.lock_notes_inp.setPlaceholderText("ملاحظات اختيارية (الماركة / اللون / الموديل)...")

        lf_grid.addWidget(QLabel("اسم الكيلون:"), 0, 0)
        lf_grid.addWidget(self.lock_name_inp, 0, 1, 1, 3)
        lf_grid.addWidget(QLabel("العدد المتوفر:"), 1, 0)
        lf_grid.addWidget(self.lock_qty_sp, 1, 1)
        lf_grid.addWidget(QLabel("حد التنبيه:"), 1, 2)
        lf_grid.addWidget(self.lock_min_sp, 1, 3)
        lf_grid.addWidget(QLabel("ملاحظات:"), 2, 0)
        lf_grid.addWidget(self.lock_notes_inp, 2, 1, 1, 3)

        lock_btns = QHBoxLayout()
        btn_lock_save = QPushButton("حفظ الكيلون")
        btn_lock_save.setObjectName("SaveBtn")
        btn_lock_save.clicked.connect(self._save_lock_type)
        btn_lock_new = QPushButton("إضافة جديد")
        btn_lock_new.clicked.connect(self._reset_lock_form)
        btn_lock_del = QPushButton("حذف المحدد")
        btn_lock_del.setObjectName("DeleteBtn")
        btn_lock_del.clicked.connect(self._delete_lock_type)
        lock_btns.addWidget(btn_lock_save)
        lock_btns.addWidget(btn_lock_new)
        lock_btns.addWidget(btn_lock_del)
        lock_btns.addStretch(1)
        lf_grid.addLayout(lock_btns, 3, 0, 1, 4)
        lf_lay.addLayout(lf_grid, 1)

        # Left side: image preview & picker
        img_col = QVBoxLayout()
        img_col.setSpacing(6)
        self.lock_img_preview = QLabel("لا توجد صورة")
        self.lock_img_preview.setFixedSize(116, 116)
        self.lock_img_preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lock_img_preview.setStyleSheet(
            "background:#F8FAFC; border:1px dashed #94A3B8; border-radius:8px; color:#64748B; font-size:11px;"
        )
        img_btn_row = QHBoxLayout()
        btn_lock_img = QPushButton("اختيار صورة")
        btn_lock_img.clicked.connect(self._choose_lock_image)
        btn_lock_img_clr = QPushButton("مسح")
        btn_lock_img_clr.clicked.connect(self._clear_lock_image)
        img_btn_row.addWidget(btn_lock_img)
        img_btn_row.addWidget(btn_lock_img_clr)
        img_col.addWidget(self.lock_img_preview, 0, Qt.AlignmentFlag.AlignCenter)
        img_col.addLayout(img_btn_row)
        lf_lay.addLayout(img_col)

        v_locks.addWidget(lock_form_box)

        self.lock_types_table = QTableWidget(0, 6)
        self.lock_types_table.setHorizontalHeaderLabels(["المعرف", "الشكل", "اسم الكيلون", "العدد المتوفر", "حد التنبيه / الحالة", "ملاحظات"])
        self.lock_types_table.setColumnHidden(0, True)
        self.lock_types_table.verticalHeader().setVisible(False)
        self.lock_types_table.verticalHeader().setDefaultSectionSize(56)
        self.lock_types_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.lock_types_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.lock_types_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        lh = self.lock_types_table.horizontalHeader()
        lh.setSectionResizeMode(1, QHeaderView.ResizeMode.Fixed)
        self.lock_types_table.setColumnWidth(1, 74)
        lh.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        lh.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        lh.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        lh.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        self.lock_types_table.cellClicked.connect(self._on_lock_row_clicked)
        v_locks.addWidget(self.lock_types_table, 1)

        tabs.addTab(p_locks, "8) أنواع الكيلونات")

        layout.addWidget(tabs, 1)
        self._item_meta: dict[str, tuple[str, float, str, str, str, str]] = {}
        self._cached_rows: list[tuple] = []
        self._raw_items_cache: list[tuple] = []
        self._on_incoming_kind_changed()
        self._update_filter_btn_styles()
        self._reload()
        self._reload_lock_types_tab()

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
            if kind == "edge_band":
                linked_vs = self.db.find_veneers_linked_to_edge_band(nm)
                self.in_edge_veneer_ro.setText("، ".join(linked_vs) if linked_vs else "غير مربوط")
            else:
                self.in_edge_veneer_ro.setText("غير مربوط")
            self._set_mat_image_preview(self._item_images.get(nm, ""))
        else:
            self.in_name.setCurrentText(nm)
            self.in_item_code.clear()
            self.in_edge_veneer_ro.setText("غير مربوط")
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
            dest = compress_image_to_local_jpeg(p, mat_dir, prefix="mat", max_dim=800, max_bytes=80 * 1024)
            self._set_mat_image_preview(dest)
        except Exception as e:
            print(f"[warehouse] image compress failed for {p}: {e}")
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
        show_veneer_link = is_face
        show_edge = is_face or kind == "veneer"
        show_edge_ro = (kind == "edge_band")
        show_img = kind in ("veneer", "edge_band", "face_large", "face_small")
        self.lbl_in_default_veneer.setVisible(show_veneer_link)
        self.in_default_veneer.setVisible(show_veneer_link)
        self.lbl_in_default_edge.setVisible(show_edge)
        self.in_default_edge.setVisible(show_edge)
        self.lbl_in_edge_veneer_ro.setVisible(show_edge_ro)
        self.in_edge_veneer_ro.setVisible(show_edge_ro)
        if show_edge_ro:
            cur_nm = self.in_name.currentText().strip()
            matched_nm = self._find_incoming_item_match(cur_nm, kind) if cur_nm else None
            linked_vs = self.db.find_veneers_linked_to_edge_band(matched_nm or cur_nm) if (matched_nm or cur_nm) else []
            self.in_edge_veneer_ro.setText("، ".join(linked_vs) if linked_vs else "غير مربوط")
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
            if mkind == "edge_band":
                linked_vs = self.db.find_veneers_linked_to_edge_band(matched_nm)
                self.in_edge_veneer_ro.setText("، ".join(linked_vs) if linked_vs else "غير مربوط")
            self._set_mat_image_preview(self._item_images.get(matched_nm, ""))
        else:
            self.in_item_code.clear()
            if kind == "edge_band":
                linked_vs = self.db.find_veneers_linked_to_edge_band(nm) if nm.strip() else []
                self.in_edge_veneer_ro.setText("، ".join(linked_vs) if linked_vs else "غير مربوط")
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
        self.in_edge_veneer_ro.setText("غير مربوط")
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

        now_ts = now_iso_utc()
        self.db.record_tombstone("warehouseItems", old_nm, now_ts)
        self.db.clear_tombstone("warehouseItems", new_nm)
        self.db.cur.execute("UPDATE warehouse_items SET name=?, updated_at=? WHERE name=?", (new_nm, now_ts, old_nm))
        self.db.cur.execute("UPDATE warehouse_movements SET item_name=? WHERE item_name=?", (new_nm, old_nm))
        self.db.cur.execute("UPDATE bom_rules SET item_name=?, updated_at=? WHERE item_name=?", (new_nm, now_ts, old_nm))

        all_links = self.db.cur.execute(
            "SELECT id, COALESCE(default_veneer,''), COALESCE(default_edge_band,'') FROM warehouse_items"
        ).fetchall()
        for rid, dv, de in all_links:
            dv_s, de_s = str(dv or "").strip(), str(de or "").strip()
            upd_dv, upd_de = dv_s, de_s
            if dv_s and (dv_s.lower() == old_nm.lower() or (old_ven and extract_veneer_color_name(dv_s).lower() == old_ven)):
                upd_dv = new_ven
            if de_s and (de_s.lower() == old_nm.lower() or (old_edg and extract_edge_band_name(de_s).lower() == old_edg)):
                upd_de = new_edg
            if upd_dv != dv_s or upd_de != de_s:
                self.db.cur.execute(
                    "UPDATE warehouse_items SET default_veneer=?, default_edge_band=?, updated_at=? WHERE id=?",
                    (upd_dv, upd_de, now_ts, rid),
                )

        # Keep CNC models linked to renamed veneer in sync
        for cm_id, cm_dv in self.db.cur.execute("SELECT id, COALESCE(default_veneer,'') FROM cnc_models").fetchall():
            cm_dv_s = str(cm_dv or "").strip()
            if cm_dv_s and (cm_dv_s.lower() == old_nm.lower() or (old_ven and extract_veneer_color_name(cm_dv_s).lower() == old_ven)):
                self.db.cur.execute(
                    "UPDATE cnc_models SET default_veneer=?, updated_at=? WHERE id=?",
                    (new_ven, now_ts, cm_id),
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
                "UPDATE warehouse_items SET incoming_qty=?, updated_at=? WHERE id=?",
                (round(_to_float(inc_f) + diff, 4), now_iso_utc(), wid),
            )
            mtype = "وارد"
        else:
            self.db.cur.execute(
                "UPDATE warehouse_items SET consumed_qty=?, updated_at=? WHERE id=?",
                (round(_to_float(cons_f) + abs(diff), 4), now_iso_utc(), wid),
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
            self.db.record_tombstone("warehouseItems", target_nm)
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
        show_veneer_link = is_face
        show_edge = is_face or kind == "veneer"

        # Veneer link box
        ven_txt = self.in_default_veneer.currentText().strip() if show_veneer_link else ""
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

        now_ts = now_iso_utc()
        self.db.clear_tombstone("warehouseItems", nm)
        self.db.cur.execute(
            "INSERT OR IGNORE INTO warehouse_items (name, unit, incoming_qty, consumed_qty, min_alert, category, item_kind, notes, updated_at) "
            "VALUES (?,?,0,0,?,?,?,?,?)",
            (nm, unit, min_a, cat, ikind, "إنشاء بطاقة تلقائي من نافذة الربط", now_ts),
        )
        self.db.cur.execute(
            "UPDATE warehouse_items SET updated_at=? WHERE name=? AND COALESCE(updated_at,'')=''",
            (now_ts, nm),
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
        now_ts = now_iso_utc()
        self.db.clear_tombstone("warehouseItems", nm)
        self.db.cur.execute(
            "UPDATE warehouse_items SET incoming_qty = incoming_qty + ?, updated_at=? WHERE name=?",
            (qty, now_ts, nm),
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

        self.in_default_veneer.addItem("")
        for c in self.db.get_veneer_color_options():
            self.in_default_veneer.addItem(c)
        if cur_dven:
            self.in_default_veneer.setCurrentText(cur_dven)
        else:
            self.in_default_veneer.setCurrentText("")

        self.in_default_edge.addItem("")
        for eb in self.db.get_edge_band_options():
            self.in_default_edge.addItem(eb)
        if cur_dedge:
            self.in_default_edge.setCurrentText(cur_dedge)
        else:
            self.in_default_edge.setCurrentText("")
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
            if kind == "edge_band":
                linked_vs = self.db.find_veneers_linked_to_edge_band(nm_s)
                link_parts.append(f"قشرة: {'، '.join(linked_vs)}" if linked_vs else "غير مربوط")
            else:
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

        depleted_items: list[tuple[str, float, str]] = []
        near_low_items: list[tuple[str, float, str]] = []
        unlinked_faces: list[str] = []
        unlinked_edges: list[str] = []
        missing_edge: list[str] = []
        missing_images: list[str] = []
        core_bottleneck: Optional[tuple[str, float, str, int]] = None

        for nm_s, kind, _link, u_s, inc_f, cons_f, rem, _approx, min_f, *_rest in cached:
            has_act = inc_f > 0 or cons_f > 0
            if has_act and rem <= 0:
                depleted_items.append((nm_s, rem, u_s))
            elif has_act and min_f > 0 and rem <= min_f:
                near_low_items.append((nm_s, rem, u_s))

            _u, _m, _c, _k, dven_s, dedge_s = self._item_meta.get(nm_s, ("", 0.0, "", kind, "", ""))
            img_s = self._item_images.get(nm_s, "")
            if kind in ("face_large", "face_small") and not dven_s.strip():
                unlinked_faces.append(nm_s)
            if kind == "edge_band" and not self.db.find_veneers_linked_to_edge_band(nm_s):
                unlinked_edges.append(nm_s)
            if kind in ("veneer", "face_large", "face_small") and not dedge_s.strip():
                missing_edge.append(nm_s)
            if kind in ("face_large", "face_small", "veneer", "edge_band") and not img_s.strip():
                missing_images.append(nm_s)

            if kind in ("mdf", "edge_band") or "خشب جام" in nm_s:
                dcaps = item_door_caps.get(nm_s, {})
                cvals = [v for v in (dcaps.get("small"), dcaps.get("large")) if v is not None]
                min_cap = min(cvals) if cvals else 0
                if core_bottleneck is None or min_cap < core_bottleneck[3]:
                    core_bottleneck = (nm_s, rem, u_s, min_cap)

        if depleted_items:
            d_names = " · ".join(f"{n} ({r:g} {u})" for n, r, u in depleted_items[:2])
            self.btn_alert_depleted.setText(f"🔴 مواد نافذة أو بالسالب: {len(depleted_items)}\n{d_names}")
            self.btn_alert_depleted.setStyleSheet(
                "text-align:right; background:#FFF1F2; border:1px solid #FECDD3; border-radius:8px; "
                "padding:7px 10px; font-weight:700; color:#9F1239; font-size:12px;"
            )
        else:
            self.btn_alert_depleted.setText("✅ مواد نافذة أو بالسالب: 0\nلا توجد مواد نافذة حالياً")
            self.btn_alert_depleted.setStyleSheet(
                "text-align:right; background:#F0FDF4; border:1px solid #BBF7D0; border-radius:8px; "
                "padding:7px 10px; font-weight:700; color:#166534; font-size:12px;"
            )

        if near_low_items:
            l_names = " · ".join(f"{n} ({r:g})" for n, r, _u in near_low_items[:2])
            self.btn_alert_low.setText(f"⚠️ قريبة من الحد الحرج: {len(near_low_items)}\n{l_names}")
            self.btn_alert_low.setStyleSheet(
                "text-align:right; background:#FFFBEB; border:1px solid #FDE68A; border-radius:8px; "
                "padding:7px 10px; font-weight:700; color:#92400E; font-size:12px;"
            )
        else:
            self.btn_alert_low.setText("📦 قريبة من الحد الحرج: 0\nجميع الأرصدة فوق الحد الحرج")
            self.btn_alert_low.setStyleSheet(
                "text-align:right; background:#F8FAFC; border:1px solid #E2E8F0; border-radius:8px; "
                "padding:7px 10px; font-weight:700; color:#334155; font-size:12px;"
            )

        setup_unique = set(unlinked_faces + missing_edge + unlinked_edges + missing_images)
        self._first_setup_issue_item = (unlinked_faces or missing_edge or unlinked_edges or missing_images or [""])[0]
        if unlinked_faces:
            s_sub = f"{len(unlinked_faces)} وجه جاهز بدون قشرة مرتبطة"
            s_bg, s_brd, s_fg = "#FFFBEB", "#FDE68A", "#92400E"
        elif missing_edge:
            s_sub = f"{len(missing_edge)} قشرة/وجه بدون شريط حافة مرتبط"
            s_bg, s_brd, s_fg = "#FFFBEB", "#FDE68A", "#92400E"
        elif unlinked_edges:
            s_sub = f"{len(unlinked_edges)} شريط حافة غير مربوط بقشرة"
            s_bg, s_brd, s_fg = "#F0F9FF", "#BAE6FD", "#075985"
        elif missing_images:
            s_sub = f"{len(missing_images)} صنف بدون صورة للفاتورة"
            s_bg, s_brd, s_fg = "#F0F9FF", "#BAE6FD", "#075985"
        else:
            s_sub = "جميع الروابط والصور مكتملة"
            s_bg, s_brd, s_fg = "#F0FDF4", "#BBF7D0", "#166534"
        self.btn_alert_links.setText(f"🔗 تهيئة الروابط والصور: {len(setup_unique)}\n{s_sub}")
        self.btn_alert_links.setStyleSheet(
            f"text-align:right; background:{s_bg}; border:1px solid {s_brd}; border-radius:8px; "
            f"padding:7px 10px; font-weight:700; color:{s_fg}; font-size:12px;"
        )

        last_mv = self.db.cur.execute(
            "SELECT move_date, move_type, item_name FROM warehouse_movements ORDER BY id DESC LIMIT 1"
        ).fetchone()
        mv_txt = f"آخر حركة: {last_mv[0]} ({last_mv[1]} · {last_mv[2]})" if last_mv else "لا توجد حركات مسجلة بعد"
        if core_bottleneck:
            bn_nm, bn_rem, bn_u, _ = core_bottleneck
            is_bn_bad = bn_rem <= 0
            c_bg, c_brd, c_fg = ("#FFF1F2", "#FECDD3", "#9F1239") if is_bn_bad else ("#F0FDFA", "#99F6E4", "#115E59")
            self.btn_alert_core_mov.setText(f"🧱 أقل مادة أساسية: {bn_nm} ({bn_rem:g} {bn_u})\n{mv_txt}")
        else:
            c_bg, c_brd, c_fg = "#F8FAFC", "#E2E8F0", "#334155"
            self.btn_alert_core_mov.setText(f"📋 حركات المخزن\n{mv_txt}")
        self.btn_alert_core_mov.setStyleSheet(
            f"text-align:right; background:{c_bg}; border:1px solid {c_brd}; border-radius:8px; "
            f"padding:7px 10px; font-weight:700; color:{c_fg}; font-size:12px;"
        )

        if low_items:
            self.crit_bar.setVisible(True)
            txt = " · ".join(f"{nm} ({rem:g} {u})" for nm, rem, u in low_items[:5])
            if len(low_items) > 5:
                txt += f" · +{len(low_items) - 5} أخرى"
            self.lbl_crit_banner.setText(f"⚠️ تنبيه مخزن حرج ({len(low_items)} مادة): {txt}")
        else:
            self.crit_bar.setVisible(False)
        if hasattr(self, "cnc_models_table"):
            self._reload_cnc_models()
        if hasattr(self, "trim_set_table"):
            self._reload_trim_bom_tab()

    def _choose_cnc_model_image(self) -> None:
        p, _ = QFileDialog.getOpenFileName(
            self, "اختر صورة باب موديل CNC", "", "صور (*.jpg *.jpeg *.png *.bmp *.webp);;كل الملفات (*.*)"
        )
        if not p:
            return
        try:
            cm_dir = IMAGES_DIR / "cnc_models"
            dest = compress_image_to_local_jpeg(p, cm_dir, prefix="cnc", max_dim=800, max_bytes=80 * 1024)
            self._set_cnc_model_image_preview(dest, cleared=False)
        except Exception as e:
            print(f"[cnc_models] image compress failed for {p}: {e}")
            self._set_cnc_model_image_preview(p, cleared=False)

    def _set_cnc_model_image_preview(self, path: str, cleared: bool = False) -> None:
        self._cnc_model_image_path = str(path or "").strip()
        self._cnc_model_clear_image = bool(cleared and not self._cnc_model_image_path)
        if self._cnc_model_image_path and os.path.exists(self._cnc_model_image_path):
            pix = QPixmap(self._cnc_model_image_path).scaled(
                54, 54, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
            self.cnc_m_img_preview.setPixmap(pix)
            self.cnc_m_img_status.setText(f"تم إرفاق: {os.path.basename(self._cnc_model_image_path)}")
            self.btn_cm_clr_img.setVisible(True)
        else:
            self.cnc_m_img_preview.setPixmap(QPixmap())
            self.cnc_m_img_preview.setText("لا توجد\nصورة")
            self.cnc_m_img_status.setText("اختياري: صورة الباب (تظهر تلقائياً في أسفل الفاتورة عند اختيار الموديل)")
            self.btn_cm_clr_img.setVisible(False)

    def _reload_cnc_models(self) -> None:
        cur_v = self.cnc_m_veneer.currentText().strip()
        self.cnc_m_veneer.blockSignals(True)
        self.cnc_m_veneer.clear()
        self.cnc_m_veneer.addItem("— اختر القشرة من المخزن —", "")
        for v_opt in self.db.get_veneer_color_options():
            self.cnc_m_veneer.addItem(v_opt, v_opt)
        if cur_v:
            idx_v = self.cnc_m_veneer.findData(cur_v)
            if idx_v >= 0:
                self.cnc_m_veneer.setCurrentIndex(idx_v)
        self.cnc_m_veneer.blockSignals(False)

        rows = self.db.get_cnc_models()
        self.tabs.setTabText(4, f"5) موديلات CNC ({len(rows)})")
        self.cnc_models_table.setRowCount(len(rows))
        for r_idx, (nm, br, dven, img_p, notes, _upd) in enumerate(rows):
            img_lbl = QLabel()
            img_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            if img_p and os.path.exists(str(img_p)):
                pix = QPixmap(str(img_p)).scaled(
                    42, 42, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
                )
                img_lbl.setPixmap(pix)
            else:
                img_lbl.setText("—")
                img_lbl.setStyleSheet("color:#94A3B8; font-size:11px;")
            self.cnc_models_table.setCellWidget(r_idx, 0, img_lbl)
            br_lbl = "عالي (216+)" if str(br) == "large" else "ناصي (≤215)"
            for c_idx, val in ((1, nm), (2, br_lbl), (3, dven), (4, notes)):
                it = QTableWidgetItem(str(val or ""))
                if c_idx == 2:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                    it.setForeground(QColor("#0369A1") if str(br) == "large" else QColor("#047857"))
                self.cnc_models_table.setItem(r_idx, c_idx, it)

    def _on_cnc_model_row_clicked(self, row: int, _col: int) -> None:
        it = self.cnc_models_table.item(row, 1)
        if not it:
            return
        nm = it.text().strip()
        found = self.db.cur.execute(
            "SELECT name, COALESCE(size_bracket,'large'), COALESCE(default_veneer,''), "
            "COALESCE(image_path,''), COALESCE(notes,'') FROM cnc_models WHERE name=?",
            (nm,),
        ).fetchone()
        if not found:
            return
        self._editing_cnc_model_name = str(found[0])
        self.cnc_m_name.setText(str(found[0]))
        idx_b = self.cnc_m_bracket.findData(str(found[1] or "large"))
        self.cnc_m_bracket.setCurrentIndex(idx_b if idx_b >= 0 else 0)
        idx_v = self.cnc_m_veneer.findData(str(found[2] or ""))
        self.cnc_m_veneer.setCurrentIndex(idx_v if idx_v >= 0 else 0)
        self.cnc_m_notes.setText(str(found[4] or ""))
        self._set_cnc_model_image_preview(str(found[3] or ""), cleared=False)

    def _reset_cnc_model_form(self) -> None:
        self._editing_cnc_model_name = ""
        self.cnc_m_name.clear()
        self.cnc_m_bracket.setCurrentIndex(0)
        self.cnc_m_veneer.setCurrentIndex(0)
        self.cnc_m_notes.clear()
        self._set_cnc_model_image_preview("", cleared=False)
        self.cnc_m_name.setFocus()

    def _save_cnc_model(self) -> None:
        nm = self.cnc_m_name.text().strip()
        br = str(self.cnc_m_bracket.currentData() or "")
        ven = str(self.cnc_m_veneer.currentData() or "")
        notes = self.cnc_m_notes.text().strip()
        try:
            saved_nm = self.db.save_cnc_model(
                name=nm,
                size_bracket=br,
                default_veneer=ven,
                image_path=self._cnc_model_image_path or None,
                notes=notes,
                old_name=self._editing_cnc_model_name,
                clear_image=self._cnc_model_clear_image,
            )
            self._reset_cnc_model_form()
            self._reload_cnc_models()
            QMessageBox.information(self, "تم", f"تم حفظ موديل CNC «{saved_nm}» بنجاح.")
        except ValueError as e:
            QMessageBox.warning(self, "تنبيه", str(e))
        except Exception as e:
            QMessageBox.critical(self, "خطأ", f"تعذر حفظ الموديل: {e}")

    def _delete_cnc_model(self) -> None:
        nm = self._editing_cnc_model_name or self.cnc_m_name.text().strip()
        if not nm:
            r = self.cnc_models_table.currentRow()
            it = self.cnc_models_table.item(r, 1) if r >= 0 else None
            nm = it.text().strip() if it else ""
        if not nm:
            QMessageBox.warning(self, "تنبيه", "اختر موديل CNC من الجدول أولاً.")
            return
        if QMessageBox.question(self, "حذف", f"حذف موديل CNC «{nm}»؟") == QMessageBox.StandardButton.Yes:
            self.db.delete_cnc_model(nm)
            self._reset_cnc_model_form()
            self._reload_cnc_models()

    def _update_trim_meter_example(self) -> None:
        if not hasattr(self, "lbl_trim_meter_ex"):
            return
        jr = self.trim_jar_meter_sp.value()
        kr = self.trim_cov_meter_sp.value()
        j_ex = round(100 * 3.0 * jr, 2)
        k_ex = round(100 * 3.0 * kr, 2)
        self.lbl_trim_meter_ex.setText(
            f"مثال توضيحي (طول 300 سم × 100 قطعة منفردة):  "
            f"الجرجوب = {j_ex:g} م² ({jr:g} م²/م)  |  الكفرات = {k_ex:g} م² ({kr:g} م²/م)"
        )

    def _reload_trim_bom_tab(self) -> None:
        all_rows = self.db.get_trim_bom_rules()
        set_rows = [r for r in all_rows if r[2] == "set"]
        self.trim_set_table.setRowCount(0)
        for rid, ttype, _cmode, mlen, vqty, _suid, _upd in set_rows:
            r_idx = self.trim_set_table.rowCount()
            self.trim_set_table.insertRow(r_idx)
            t_lbl = "جرجوب (2 قائم + رأس)" if ttype == "jarjooba" else "كفرات (4 قوائم + 2 رأس قصيرة)"
            l_lbl = "مفتوح (أكبر من آخر شريحة)" if mlen <= 0 else f"حتى {mlen:g} سم"
            self.trim_set_table.setItem(r_idx, 0, QTableWidgetItem(str(rid)))
            self.trim_set_table.setItem(r_idx, 1, QTableWidgetItem(t_lbl))
            self.trim_set_table.setItem(r_idx, 2, QTableWidgetItem(l_lbl))
            self.trim_set_table.setItem(r_idx, 3, QTableWidgetItem(f"{vqty:g} م²"))

        jr = self.db.lookup_trim_meter_rate("jarjooba")
        kr = self.db.lookup_trim_meter_rate("covers")
        self.trim_jar_meter_sp.blockSignals(True)
        self.trim_cov_meter_sp.blockSignals(True)
        self.trim_jar_meter_sp.setValue(jr)
        self.trim_cov_meter_sp.setValue(kr)
        self.trim_jar_meter_sp.blockSignals(False)
        self.trim_cov_meter_sp.blockSignals(False)
        self._update_trim_meter_example()

        # Sync Tab 4 summary label & Tab 6 jar/cov combo labels dynamically
        if hasattr(self, "lbl_acc_ref"):
            jar_s = " | ".join(
                f"{'أعلى من السابق' if r[3] <= 0 else f'{r[3]:g}'}←{r[4]:g}m²"
                for r in set_rows if r[1] == "jarjooba"
            )
            cov_s = " | ".join(
                f"{'أعلى من السابق' if r[3] <= 0 else f'{r[3]:g}'}←{r[4]:g}m²"
                for r in set_rows if r[1] == "covers"
            )
            self.lbl_acc_ref.setText(
                f"ملحقات PVC (من تبويب 7):  • الجراجيب (طقم مع الأبواب): {jar_s}   "
                f"• الكفرات (طقم مع الأبواب): {cov_s}   "
                f"• القطعة المنفردة (بالمتر): الجرجوب = الطول(م)×{jr:g}×العدد  |  الكفرات = الطول(م)×{kr:g}×العدد"
            )
        if hasattr(self, "calc_jar_len"):
            for i in range(self.calc_jar_len.count()):
                v_cm = _to_float(self.calc_jar_len.itemData(i) or 0)
                if v_cm > 0:
                    self.calc_jar_len.setItemText(i, f"{v_cm:g} ({self.db.lookup_trim_set_veneer('jarjooba', v_cm):g} م²)")
        if hasattr(self, "calc_cov_len"):
            for i in range(self.calc_cov_len.count()):
                v_cm = _to_float(self.calc_cov_len.itemData(i) or 0)
                if v_cm > 0:
                    self.calc_cov_len.setItemText(i, f"{v_cm:g} ({self.db.lookup_trim_set_veneer('covers', v_cm):g} م²)")

    def _on_trim_set_row_clicked(self, row: int, _col: int) -> None:
        id_it = self.trim_set_table.item(row, 0)
        if not id_it:
            return
        rid = _to_int(id_it.text())
        for r in self.db.get_trim_bom_rules(calc_mode="set"):
            if r[0] == rid:
                self._editing_trim_rule_id = rid
                idx = self.trim_set_type.findData(r[1])
                if idx >= 0:
                    self.trim_set_type.setCurrentIndex(idx)
                self.trim_set_maxlen.setValue(r[3])
                self.trim_set_qty.setValue(r[4])
                return

    def _reset_trim_set_form(self) -> None:
        self._editing_trim_rule_id = None
        self.trim_set_maxlen.setValue(0.0)
        self.trim_set_qty.setValue(2.0)

    def _save_trim_set_rule(self) -> None:
        try:
            ttype = str(self.trim_set_type.currentData() or "jarjooba")
            self.db.save_trim_bom_rule(
                trim_type=ttype,
                calc_mode="set",
                max_length_cm=self.trim_set_maxlen.value(),
                veneer_qty=self.trim_set_qty.value(),
                rule_id=self._editing_trim_rule_id,
            )
            self._reset_trim_set_form()
            self._reload_trim_bom_tab()
            self._update_preview_tab()
            QMessageBox.information(self, "تم", "تم حفظ شريحة الطقم بنجاح.")
        except Exception as e:
            QMessageBox.warning(self, "تنبيه", str(e))

    def _delete_trim_set_rule(self) -> None:
        r = self.trim_set_table.currentRow()
        it = self.trim_set_table.item(r, 0) if r >= 0 else None
        if not it:
            QMessageBox.warning(self, "تنبيه", "اختر شريحة من الجدول أولاً.")
            return
        rid = _to_int(it.text())
        if QMessageBox.question(self, "حذف", "حذف الشريحة المحددة؟") == QMessageBox.StandardButton.Yes:
            try:
                self.db.delete_trim_bom_rule(rid)
                self._reset_trim_set_form()
                self._reload_trim_bom_tab()
                self._update_preview_tab()
            except Exception as e:
                QMessageBox.warning(self, "تنبيه", str(e))

    def _save_trim_meter_rates(self) -> None:
        try:
            self.db.save_trim_bom_rule("jarjooba", "meter", 0.0, self.trim_jar_meter_sp.value())
            self.db.save_trim_bom_rule("covers", "meter", 0.0, self.trim_cov_meter_sp.value())
            self._reload_trim_bom_tab()
            QMessageBox.information(self, "تم", "تم حفظ معاملات المتر للقطع المنفردة بنجاح.")
        except Exception as e:
            QMessageBox.warning(self, "تنبيه", str(e))

    def _reset_trim_bom_defaults(self) -> None:
        if QMessageBox.question(self, "تأكيد", "إعادة جميع قواعد الجراجيب والكفرات إلى القيم الافتراضية؟") == QMessageBox.StandardButton.Yes:
            self.db.reset_trim_bom_rules()
            self._reset_trim_set_form()
            self._reload_trim_bom_tab()
            self._update_preview_tab()

    # ---------------- Tab 8: Lock Types Catalog Handlers ----------------
    def _set_lock_image_preview(self, img_src: str) -> None:
        s = str(img_src or "").strip()
        pix = QPixmap()
        if s.startswith("data:image/") and "," in s:
            try:
                raw = base64.b64decode(s.split(",", 1)[1])
                pix.loadFromData(raw)
            except Exception:
                pass
        elif s and os.path.exists(s):
            pix.load(s)
        if not pix.isNull():
            self.lock_img_preview.setPixmap(
                pix.scaled(108, 108, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            )
            self.lock_img_preview.setText("")
        else:
            self.lock_img_preview.clear()
            self.lock_img_preview.setText("لا توجد صورة")

    def _reload_lock_types_tab(self) -> None:
        if not hasattr(self, "lock_types_table"):
            return
        rows = self.db.get_lock_types()
        self._lock_rows_cache = rows
        self.lock_types_table.setRowCount(len(rows))
        for r_idx, (lid, name, qty, min_a, img_p, notes, _suid, _upd) in enumerate(rows):
            self.lock_types_table.setItem(r_idx, 0, QTableWidgetItem(str(lid)))
            thumb_lbl = QLabel()
            thumb_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            s_img = str(img_p or "").strip()
            pix = QPixmap()
            if s_img.startswith("data:image/") and "," in s_img:
                try:
                    pix.loadFromData(base64.b64decode(s_img.split(",", 1)[1]))
                except Exception:
                    pass
            elif s_img and os.path.exists(s_img):
                pix.load(s_img)
            if not pix.isNull():
                thumb_lbl.setPixmap(pix.scaled(46, 46, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
            else:
                thumb_lbl.setText("—")
                thumb_lbl.setStyleSheet("color:#94A3B8; font-size:12px;")
            self.lock_types_table.setCellWidget(r_idx, 1, thumb_lbl)

            it_name = QTableWidgetItem(str(name or ""))
            it_name.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            f_b = it_name.font()
            f_b.setBold(True)
            it_name.setFont(f_b)
            self.lock_types_table.setItem(r_idx, 2, it_name)

            q_f = _to_float(qty)
            m_f = _to_float(min_a)
            it_qty = QTableWidgetItem("—" if str(name).strip() == "بدون" else f"{q_f:g}")
            it_qty.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.lock_types_table.setItem(r_idx, 3, it_qty)

            if str(name).strip() == "بدون":
                st_txt, st_col = "افتراضي", "#64748B"
            elif m_f > 0 and q_f <= 0:
                st_txt, st_col = f"حد {m_f:g} · نفذ!", "#B91C1C"
            elif m_f > 0 and q_f <= m_f:
                st_txt, st_col = f"حد {m_f:g} · حرج ⚠️", "#B45309"
            elif q_f > 0:
                st_txt, st_col = (f"حد {m_f:g} · متوفر ✅" if m_f > 0 else "متوفر ✅"), "#047857"
            else:
                st_txt, st_col = "غير محدد", "#64748B"
            it_st = QTableWidgetItem(st_txt)
            it_st.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            it_st.setForeground(QColor(st_col))
            self.lock_types_table.setItem(r_idx, 4, it_st)

            it_nt = QTableWidgetItem(str(notes or ""))
            it_nt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.lock_types_table.setItem(r_idx, 5, it_nt)

    def _on_lock_row_clicked(self, row: int, _col: int) -> None:
        rows = getattr(self, "_lock_rows_cache", [])
        if not (0 <= row < len(rows)):
            return
        lid, name, qty, min_a, img_p, notes, _suid, _upd = rows[row]
        self._editing_lock_id = int(lid)
        self._lock_image_token = "__KEEP__"
        self.lock_name_inp.setText(str(name or ""))
        self.lock_qty_sp.setValue(_to_float(qty))
        self.lock_min_sp.setValue(_to_float(min_a))
        self.lock_notes_inp.setText(str(notes or ""))
        self._set_lock_image_preview(str(img_p or ""))

    def _choose_lock_image(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "اختيار صورة الكيلون", "", "Images (*.png *.jpg *.jpeg *.webp *.bmp)"
        )
        if not path:
            return
        data_url = image_path_to_data_url(path, max_bytes=60 * 1024)
        if not data_url:
            QMessageBox.warning(self, "تنبيه", "تعذّر قراءة الصورة المختارة.")
            return
        self._lock_image_token = data_url
        self._set_lock_image_preview(data_url)

    def _clear_lock_image(self) -> None:
        self._lock_image_token = ""
        self._set_lock_image_preview("")

    def _reset_lock_form(self) -> None:
        self._editing_lock_id = None
        self._lock_image_token = ""
        self.lock_name_inp.clear()
        self.lock_qty_sp.setValue(0)
        self.lock_min_sp.setValue(0)
        self.lock_notes_inp.clear()
        self._set_lock_image_preview("")
        self.lock_name_inp.setFocus()

    def _save_lock_type(self) -> None:
        try:
            self.db.save_lock_type(
                name=self.lock_name_inp.text().strip(),
                qty=self.lock_qty_sp.value(),
                min_alert=self.lock_min_sp.value(),
                image_path=self._lock_image_token,
                notes=self.lock_notes_inp.text().strip(),
                lock_id=self._editing_lock_id,
            )
            self._reset_lock_form()
            self._reload_lock_types_tab()
            QMessageBox.information(self, "تم", "تم حفظ بيانات الكيلون بنجاح وتحديث قائمة الطلبات.")
        except Exception as e:
            QMessageBox.warning(self, "تنبيه", str(e))

    def _delete_lock_type(self) -> None:
        row = self.lock_types_table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "تنبيه", "اختر نوع كيلون من الجدول أولاً.")
            return
        it_id = self.lock_types_table.item(row, 0)
        it_nm = self.lock_types_table.item(row, 2)
        if not it_id:
            return
        lid = _to_int(it_id.text())
        lnm = it_nm.text() if it_nm else ""
        if QMessageBox.question(self, "تأكيد الحذف", f"حذف نوع الكيلون «{lnm}»؟") != QMessageBox.StandardButton.Yes:
            return
        try:
            self.db.delete_lock_type(lid)
            self._reset_lock_form()
            self._reload_lock_types_tab()
        except Exception as e:
            QMessageBox.warning(self, "تنبيه", str(e))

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
            nm = matched_existing if matched_existing else format_veneer_item_name(raw_nm)
            cat = "cnc"
        elif kind == "edge_band":
            nm = matched_existing if matched_existing else format_edge_band_item_name(raw_nm)
            cat = "shared"
        elif kind == "face_large":
            nm = matched_existing if matched_existing else format_face_item_name(raw_nm, "large")
            cat = "imported"
        elif kind == "face_small":
            nm = matched_existing if matched_existing else format_face_item_name(raw_nm, "small")
            cat = "imported"
        elif kind == "mdf":
            nm = matched_existing if matched_existing else raw_nm
            cat = "cnc"
        else:
            nm = matched_existing if matched_existing else raw_nm
            cat = "shared"

        default_veneer = (
            self.in_default_veneer.currentText().strip()
            if kind in ("face_large", "face_small")
            else ""
        )
        default_edge = (
            self.in_default_edge.currentText().strip()
            if kind in ("face_large", "face_small", "veneer")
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
            "SELECT id, incoming_qty, min_alert, COALESCE(default_veneer,''), COALESCE(default_edge_band,''), "
            "COALESCE(image_path,''), COALESCE(item_code,'') FROM warehouse_items WHERE name=?",
            (nm,),
        ).fetchone()
        eff_dven = default_veneer if default_veneer else (str(ex[3] or "").strip() if ex else "")
        eff_dedge = default_edge if default_edge else (str(ex[4] or "").strip() if ex else "")

        if kind == "veneer":
            if not eff_dedge:
                QMessageBox.warning(
                    self,
                    "ربط إجباري",
                    "يجب اختيار الشريط المرتبط بهذه القشرة قبل الحفظ (أضف الشريط أولاً ثم اربطه من بطاقة القشرة).",
                )
                return
            if not self.db.find_edge_band_item(eff_dedge):
                QMessageBox.warning(
                    self,
                    "ربط إجباري",
                    f"الشريط «{eff_dedge}» غير موجود حالياً في المخزن. اختر شريطاً معرفاً من القائمة.",
                )
                return
        elif kind in ("face_large", "face_small"):
            if not eff_dven:
                QMessageBox.warning(
                    self,
                    "ربط إجباري",
                    "يجب اختيار القشرة المرتبطة بهذا الوجه الجاهز قبل الحفظ.",
                )
                return
            if not self.db.find_veneer_item_by_color(eff_dven):
                QMessageBox.warning(
                    self,
                    "ربط إجباري",
                    f"القشرة «{eff_dven}» غير موجودة حالياً في المخزن كنوع قشرة.",
                )
                return
            if not eff_dedge:
                QMessageBox.warning(
                    self,
                    "ربط إجباري",
                    "يجب اختيار الشريط المرتبط بهذا الوجه الجاهز قبل الحفظ.",
                )
                return
            if not self.db.find_edge_band_item(eff_dedge):
                QMessageBox.warning(
                    self,
                    "ربط إجباري",
                    f"الشريط «{eff_dedge}» غير موجود حالياً في المخزن. اختر شريطاً معرفاً من القائمة.",
                )
                return

        now_ts = now_iso_utc()
        self.db.clear_tombstone("warehouseItems", nm)
        if ex:
            new_min = min_a if min_a > 0 else _to_float(ex[2])
            new_dven = eff_dven if kind in ("face_large", "face_small") else ""
            new_dedge = eff_dedge if kind in ("face_large", "face_small", "veneer") else ""
            new_img = save_img if save_img else str(ex[5] or "")
            new_code = item_code if item_code else str(ex[6] or "")
            self.db.cur.execute(
                "UPDATE warehouse_items SET unit=?, incoming_qty=?, min_alert=?, category=?, item_kind=?, default_veneer=?, default_edge_band=?, image_path=?, item_code=?, updated_at=? WHERE id=?",
                (unit, _to_float(ex[1]) + max(0.0, qty), new_min, cat, kind, new_dven, new_dedge, new_img, new_code, now_ts, ex[0]),
            )
        else:
            self.db.cur.execute(
                "INSERT INTO warehouse_items (name, unit, incoming_qty, consumed_qty, min_alert, category, item_kind, default_veneer, default_edge_band, image_path, item_code, notes, updated_at) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (nm, unit, max(0.0, qty), 0.0, min_a, cat, kind, default_veneer, default_edge, save_img, item_code, notes, now_ts),
            )
        if qty > 0:
            suid_in = f"whm-in-{secrets.token_hex(5)}"
            self.db.cur.execute(
                "INSERT INTO warehouse_movements (item_name, move_type, qty, move_date, ref_order_no, category, notes, sync_uid) "
                "VALUES (?,?,?,?,?,?,?,?)",
                (nm, "وارد", qty, dt, "", cat, notes, suid_in),
            )
        self.db.conn.commit()
        self.in_qty.setValue(0)
        self.in_item_code.clear()
        self.in_notes.clear()
        self.in_default_veneer.setCurrentText("")
        self.in_default_edge.setCurrentText("")
        self.in_edge_veneer_ro.setText("غير مربوط")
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
                "UPDATE warehouse_items SET consumed_qty=?, updated_at=? WHERE id=?",
                (_to_float(ex[1]) + qty, now_iso_utc(), ex[0]),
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
        now_ts = now_iso_utc()
        ex = self.db.cur.execute(
            "SELECT id FROM bom_rules WHERE door_type=? AND size_bracket=? AND item_name=?",
            (dtype, bracket, nm),
        ).fetchone()
        if ex:
            self.db.cur.execute(
                "UPDATE bom_rules SET unit=?, qty_per_door=?, updated_at=? WHERE id=?",
                (unit, q_per, now_ts, ex[0]),
            )
        else:
            self.db.cur.execute(
                "INSERT INTO bom_rules (door_type, size_bracket, item_name, unit, qty_per_door, updated_at) VALUES (?,?,?,?,?,?)",
                (dtype, bracket, nm, unit, q_per, now_ts),
            )
        existing_wh = self.db.cur.execute(
            "SELECT id, COALESCE(category, '') FROM warehouse_items WHERE name=?", (nm,)
        ).fetchone()
        if existing_wh:
            cur_cat = str(existing_wh[1] or "").strip()
            if cur_cat in ("cnc", "imported") and cur_cat != dtype:
                self.db.cur.execute(
                    "UPDATE warehouse_items SET category='shared', updated_at=? WHERE id=?", (now_ts, existing_wh[0])
                )
        else:
            ikind = resolve_item_kind(nm, dtype)
            self.db.cur.execute(
                "INSERT INTO warehouse_items (name, unit, incoming_qty, consumed_qty, min_alert, category, item_kind, notes, updated_at) "
                "VALUES (?,?,0,0,0,?,?,?,?)",
                (nm, unit, dtype, ikind, "مضاف من التركيبة", now_ts),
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
        bid = _to_int(bid_it.text())
        srow = self.db.cur.execute("SELECT sync_uid FROM bom_rules WHERE id=?", (bid,)).fetchone()
        suid = str(srow[0] or "").strip() if srow else ""
        self.db.record_tombstone("bomRules", suid or f"bom-{bid}")
        self.db.cur.execute("DELETE FROM bom_rules WHERE id=?", (bid,))
        self.db.conn.commit()
        self._reload()

    def _reset_defaults(self) -> None:
        if QMessageBox.question(self, "تهيئة التركيبة", "إضافة المواد القياسية واستعادة قواعد الخصم الافتراضية؟") == QMessageBox.StandardButton.Yes:
            self.db.reset_default_bom_rules()
            self._reload()

    def _open_first_setup_issue(self) -> None:
        if self._first_setup_issue_item:
            self._open_quick_incoming(self._first_setup_issue_item)
        else:
            self.tabs.setCurrentIndex(1)

    def _delete_item(self) -> None:
        r = self.inv_table.currentRow()
        if r < 0:
            return
        it = self.inv_table.item(r, 1)
        if not it:
            return
        nm = it.text()
        if QMessageBox.question(self, "حذف", f"حذف المادة '{nm}' من المخزن؟") == QMessageBox.StandardButton.Yes:
            self.db.record_tombstone("warehouseItems", nm)
            self.db.cur.execute("DELETE FROM warehouse_items WHERE name=?", (nm,))
            self.db.conn.commit()
            self._reload()


class ProductionStockDialog(QDialog):
    """الانتاج المخزني: الفائض من الطلبات + إدخال مخزون جديد يدوي بدون طلب مسبق"""
    def __init__(self, db, parent=None):
        super().__init__(parent)
        self.db = db
        self.setWindowTitle("الانتاج المخزني — الفائض والإدخال المباشر")
        self.resize(900, 560)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        layout = QVBoxLayout(self)
        filt = QHBoxLayout()
        filt.addWidget(QLabel("فلتر النوع:"))
        self.cb_type = QComboBox()
        self.cb_type.addItems(["الكل", "باب", "جرجوبة", "كفرات"])
        self.cb_type.currentTextChanged.connect(self._reload)
        filt.addWidget(self.cb_type)
        filt.addWidget(QLabel("بحث:"))
        self.inp_search = QLineEdit()
        self.inp_search.setPlaceholderText("لون / موديل / قياس / مصدر...")
        self.inp_search.textChanged.connect(self._reload)
        filt.addWidget(self.inp_search, 1)
        add_btn = QPushButton("+ إدخال مخزون جديد")
        add_btn.setObjectName("PrimaryBtn")
        add_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        add_btn.clicked.connect(self._add_manual)
        filt.addWidget(add_btn)
        layout.addLayout(filt)
        self.table = QTableWidget(0, 9)
        self.table.setHorizontalHeaderLabels(["المعرف", "النوع", "القياس", "اللون", "الموديل", "العدد", "المصدر / الفاتورة", "تاريخ الدخول", "ملاحظات"])
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setColumnHidden(0, True)
        layout.addWidget(self.table, 1)
        self.lbl_totals = QLabel("")
        self.lbl_totals.setStyleSheet("font-size:12.5px; font-weight:700; color:#0F766E; padding:4px 2px;")
        layout.addWidget(self.lbl_totals)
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
        rows = self.db.get_production_stock_full()
        typ = self.cb_type.currentText().strip()
        q = self.inp_search.text().strip().lower()
        out = []
        for r in rows:
            if typ != "الكل" and str(r[1]) != typ:
                continue
            if q and q not in f"{r[3]} {r[4]} {r[6]} {r[2]} {r[8]}".lower():
                continue
            out.append(r)
        return out
    def _reload(self):
        rows = self._rows()
        self.table.setRowCount(len(rows))
        tot_d = tot_j = tot_k = 0
        for i, r in enumerate(rows):
            src_disp = str(r[6] or "إدخال يدوي").strip()
            vals = [r[0], r[1], r[2], r[3], r[4] or "-", r[5], src_disp, r[7], r[8] or "-"]
            if str(r[1]) == "باب":
                tot_d += _to_int(r[5])
            elif str(r[1]) == "جرجوبة":
                tot_j += _to_int(r[5])
            else:
                tot_k += _to_int(r[5])
            for c, v in enumerate(vals):
                it = QTableWidgetItem(str(v))
                if c in (2, 5, 6, 7):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(i, c, it)
        self.lbl_totals.setText(
            f"الإجمالي المعروض: {tot_d + tot_j + tot_k} قطعة  |  أبواب: {tot_d} · جراجيب: {tot_j} · كفرات: {tot_k}"
        )
    def _add_manual(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("إدخال مخزون جديد (بدون طلب مسبق)")
        dlg.resize(440, 380)
        dlg.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        fl = QFormLayout(dlg)
        fl.setContentsMargins(16, 16, 16, 16)
        fl.setSpacing(10)
        cb_t = QComboBox()
        cb_t.addItems(["باب", "جرجوبة", "كفرات"])
        inp_m = QLineEdit()
        inp_m.setPlaceholderText("مثال: 215×90")
        inp_c = QLineEdit()
        inp_c.setPlaceholderText("مثال: جوزي / أبيض")
        inp_md = QLineEdit()
        inp_md.setPlaceholderText("مثال: CNC-01 (للأبواب)")
        sp_q = QSpinBox()
        sp_q.setRange(1, 999999)
        sp_q.setValue(1)
        cb_src = QComboBox()
        cb_src.setEditable(True)
        cb_src.addItems(["رصيد أول المدة", "إنتاج مباشر للمخزن", "إدخال يدوي"])
        inp_dt = QLineEdit(str(date.today()))
        inp_nt = QLineEdit()
        inp_nt.setPlaceholderText("ملاحظات اختيارية...")
        fl.addRow("النوع:", cb_t)
        fl.addRow("القياس:", inp_m)
        fl.addRow("اللون:", inp_c)
        fl.addRow("الموديل:", inp_md)
        fl.addRow("العدد:", sp_q)
        fl.addRow("المصدر:", cb_src)
        fl.addRow("تاريخ الدخول:", inp_dt)
        fl.addRow("ملاحظات:", inp_nt)
        bb = QHBoxLayout()
        btn_ok = QPushButton("حفظ للمخزون")
        btn_ok.setObjectName("PrimaryBtn")
        btn_cn = QPushButton("إلغاء")
        btn_cn.clicked.connect(dlg.reject)
        btn_ok.clicked.connect(dlg.accept)
        bb.addStretch(1)
        bb.addWidget(btn_cn)
        bb.addWidget(btn_ok)
        fl.addRow(bb)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.db.add_manual_production_stock(
                item_type=cb_t.currentText().strip(),
                measure=inp_m.text().strip(),
                color=inp_c.text().strip(),
                model=inp_md.text().strip(),
                qty=sp_q.value(),
                source_label=cb_src.currentText().strip() or "إدخال يدوي",
                created_date=inp_dt.text().strip() or str(date.today()),
                notes=inp_nt.text().strip(),
            )
            self._reload()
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

class AdminSetupDialog(QDialog):
    """شاشة إنشاء حساب المدير الأول عند تشغيل البرنامج لأول مرة"""

    def __init__(self, db: LegacyDoorsDB, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.db = db
        self.created_user: Optional[dict] = None
        self.setWindowTitle("تهيئة حساب المدير الأول — عطاء الوارث")
        self.resize(440, 340)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(12)

        hdr = QLabel("مرحباً بك — إعداد حساب المدير الرئيسي")
        hdr.setStyleSheet("font-size:17px; font-weight:700; color:#0F172A;")
        sub = QLabel("أنشئ اسم المستخدم وكلمة المرور لحساب المدير لتفعيل الصلاحيات والتحكم بالحسابات:")
        sub.setWordWrap(True)
        sub.setObjectName("StatLabel")
        layout.addWidget(hdr)
        layout.addWidget(sub)

        form = QFormLayout()
        form.setSpacing(10)
        self.inp_name = QLineEdit("المدير العام")
        self.inp_user = QLineEdit("admin")
        self.inp_pass = QLineEdit()
        self.inp_pass.setEchoMode(QLineEdit.EchoMode.Password)
        self.inp_pass.setPlaceholderText("4 أحرف على الأقل...")
        self.inp_pass2 = QLineEdit()
        self.inp_pass2.setEchoMode(QLineEdit.EchoMode.Password)
        self.inp_pass2.setPlaceholderText("أعد كتابة كلمة المرور...")
        form.addRow("الاسم الكامل:", self.inp_name)
        form.addRow("اسم المستخدم:", self.inp_user)
        form.addRow("كلمة المرور:", self.inp_pass)
        form.addRow("تأكيد كلمة المرور:", self.inp_pass2)
        layout.addLayout(form)

        btn = QPushButton("إنشاء حساب المدير والدخول")
        btn.setObjectName("PrimaryBtn")
        btn.clicked.connect(self._submit)
        layout.addWidget(btn)

    def _submit(self) -> None:
        uname = self.inp_user.text().strip()
        fname = self.inp_name.text().strip() or uname
        pw = self.inp_pass.text()
        pw2 = self.inp_pass2.text()
        if not uname or len(pw) < 4:
            QMessageBox.warning(self, "تنبيه", "أدخل اسم المستخدم وكلمة مرور من 4 أحرف على الأقل.")
            return
        if pw != pw2:
            QMessageBox.warning(self, "تنبيه", "كلمتا المرور غير متطابقتين.")
            return
        ok, msg = self.db.create_user(
            username=uname,
            password=pw,
            full_name=fname,
            role="admin",
            permissions=default_perms_for_role("admin"),
            max_usage=0,
            is_active=True,
            bypass_limit=True,
        )
        if not ok:
            QMessageBox.warning(self, "خطأ", msg)
            return
        user_obj, err = self.db.authenticate_user(uname, pw)
        if not user_obj:
            QMessageBox.warning(self, "خطأ", err)
            return
        self.created_user = user_obj
        self.accept()


class LoginDialog(QDialog):
    """نافذة تسجيل الدخول حسب المستخدم والصلاحية"""

    def __init__(self, db: LegacyDoorsDB, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.db = db
        self.logged_in_user: Optional[dict] = None
        self.setWindowTitle("تسجيل الدخول — عطاء الوارث")
        self.resize(400, 270)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(12)

        hdr = QLabel("تسجيل الدخول إلى النظام")
        hdr.setStyleSheet("font-size:17px; font-weight:700; color:#0F172A;")
        layout.addWidget(hdr)

        form = QFormLayout()
        form.setSpacing(10)
        self.inp_user = QLineEdit()
        self.inp_user.setPlaceholderText("اسم المستخدم...")
        self.inp_pass = QLineEdit()
        self.inp_pass.setEchoMode(QLineEdit.EchoMode.Password)
        self.inp_pass.setPlaceholderText("كلمة المرور...")
        self.inp_pass.returnPressed.connect(self._do_login)
        form.addRow("اسم المستخدم:", self.inp_user)
        form.addRow("كلمة المرور:", self.inp_pass)
        layout.addLayout(form)

        self.lbl_err = QLabel("")
        self.lbl_err.setStyleSheet("color:#BE123C; font-weight:700; font-size:13px;")
        self.lbl_err.setVisible(False)
        layout.addWidget(self.lbl_err)

        btns = QHBoxLayout()
        btn_ok = QPushButton("دخول")
        btn_ok.setObjectName("PrimaryBtn")
        btn_ok.clicked.connect(self._do_login)
        btn_cancel = QPushButton("إلغاء")
        btn_cancel.clicked.connect(self.reject)
        btns.addWidget(btn_ok, 1)
        btns.addWidget(btn_cancel)
        layout.addLayout(btns)

    def _do_login(self) -> None:
        user_obj, err = self.db.authenticate_user(self.inp_user.text().strip(), self.inp_pass.text())
        if not user_obj:
            self.lbl_err.setText(err)
            self.lbl_err.setVisible(True)
            return
        self.logged_in_user = user_obj
        self.accept()


class UsersAdminDialog(QDialog):
    """إدارة حسابات المستخدمين والصلاحيات وحدود العدد والاستخدام (للمدير فقط)"""

    def __init__(self, db: LegacyDoorsDB, current_user_id: int, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.db = db
        self.current_user_id = current_user_id
        self.editing_user_id: Optional[int] = None
        self.updated_current_user: Optional[dict] = None
        self.setWindowTitle("إدارة المستخدمين والصلاحيات وحدود الاستخدام")
        self.resize(1120, 680)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        # Unified Top Header Bar (Max Accounts Limit + Primary Create/Stats Action)
        top = QHBoxLayout()
        top.setSpacing(8)
        top.addWidget(QLabel("حد الحسابات (0 = غير محدود):"))
        self.sp_max_users = QSpinBox()
        self.sp_max_users.setRange(0, 500)
        self.sp_max_users.setValue(self.db.get_max_users_limit())
        top.addWidget(self.sp_max_users)
        save_lim_btn = QPushButton("حفظ الحد")
        save_lim_btn.clicked.connect(self._save_limit)
        top.addWidget(save_lim_btn)
        top.addStretch(1)
        self.lbl_accounts_stat = QLabel("")
        self.lbl_accounts_stat.setObjectName("StatLabel")
        top.addWidget(self.lbl_accounts_stat)
        btn_new = QPushButton("+ حساب جديد")
        btn_new.setObjectName("PrimaryBtn")
        btn_new.clicked.connect(self._clear_editor)
        top.addWidget(btn_new)
        layout.addLayout(top)

        split = QHBoxLayout()
        split.setSpacing(14)

        # Right: Users Table
        left_col = QVBoxLayout()
        self.users_table = QTableWidget(0, 7)
        self.users_table.setHorizontalHeaderLabels(
            ["ID", "المستخدم", "الاسم", "الدور", "الاستخدام / الحد", "الحالة", "آخر دخول"]
        )
        self.users_table.setColumnHidden(0, True)
        self.users_table.verticalHeader().setVisible(False)
        self.users_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.users_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.users_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.users_table.cellClicked.connect(self._on_user_selected)
        left_col.addWidget(self.users_table, 1)

        t_btns = QHBoxLayout()
        btn_rst = QPushButton("تصفير العداد")
        btn_rst.clicked.connect(self._reset_usage)
        btn_rst_pw = QPushButton("🔑 إعادة تعيين كلمة المرور")
        btn_rst_pw.clicked.connect(self._reset_password)
        btn_del = QPushButton("حذف الحساب المحدد")
        btn_del.setObjectName("DeleteBtn")
        btn_del.clicked.connect(self._delete_user)
        t_btns.addWidget(btn_rst)
        t_btns.addWidget(btn_rst_pw)
        t_btns.addWidget(btn_del)
        t_btns.addStretch(1)
        left_col.addLayout(t_btns)
        split.addLayout(left_col, 3)

        # Left: Account & Granular Permissions Editor (No duplicate mode reset buttons)
        ed_frame = QFrame()
        ed_frame.setObjectName("Card")
        ef = QVBoxLayout(ed_frame)
        ef.setContentsMargins(12, 12, 12, 12)
        ef.setSpacing(8)

        hdr_row = QHBoxLayout()
        self.lbl_editor_title = QLabel("إضافة حساب مستخدم جديد")
        self.lbl_editor_title.setStyleSheet("font-size:15px; font-weight:700; color:#0F172A;")
        hdr_row.addWidget(self.lbl_editor_title)
        hdr_row.addStretch(1)
        ef.addLayout(hdr_row)

        fg = QGridLayout()
        fg.setSpacing(6)
        self.ed_username = QLineEdit()
        self.ed_username.setPlaceholderText("اسم الدخول (قابل للتعديل دائماً)")
        self.ed_fullname = QLineEdit()

        pw_row = QHBoxLayout()
        pw_row.setSpacing(4)
        self.ed_password = QLineEdit()
        self.ed_password.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_password.setPlaceholderText("كلمة المرور (أو اتركها فارغة عند التعديل)")
        self.chk_show_pw = QCheckBox("إظهار")
        self.chk_show_pw.toggled.connect(
            lambda checked: self.ed_password.setEchoMode(
                QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
            )
        )
        pw_row.addWidget(self.ed_password, 1)
        pw_row.addWidget(self.chk_show_pw)

        self.ed_role = QComboBox()
        self.ed_role.addItem(ROLE_LABELS["custom"], "custom")
        self.ed_role.addItem(ROLE_LABELS["admin"], "admin")
        self.ed_role.currentIndexChanged.connect(self._apply_role_preset)
        self.ed_max_usage = QSpinBox()
        self.ed_max_usage.setRange(0, 999999)
        self.chk_active = QCheckBox("حساب فعّال (يسمح بالدخول)")
        self.chk_active.setChecked(True)

        fg.addWidget(QLabel("اسم المستخدم:"), 0, 0)
        fg.addWidget(self.ed_username, 0, 1)
        fg.addWidget(QLabel("الاسم الكامل:"), 1, 0)
        fg.addWidget(self.ed_fullname, 1, 1)
        fg.addWidget(QLabel("كلمة المرور:"), 2, 0)
        fg.addLayout(pw_row, 2, 1)
        fg.addWidget(QLabel("نوع الحساب:"), 3, 0)
        fg.addWidget(self.ed_role, 3, 1)
        fg.addWidget(QLabel("حد مرات الاستخدام (0=لا محدود):"), 4, 0)
        fg.addWidget(self.ed_max_usage, 4, 1)
        fg.addWidget(self.chk_active, 5, 0, 1, 2)
        ef.addLayout(fg)

        p_hdr = QHBoxLayout()
        p_lbl = QLabel("الصلاحيات التفصيلية (يحددها المدير):")
        p_lbl.setStyleSheet("font-weight:700; color:#0F172A;")
        p_hdr.addWidget(p_lbl)
        p_hdr.addStretch(1)
        self.btn_tpl_delivery = QPushButton("قالب تسليم وإنتاج")
        self.btn_tpl_delivery.setStyleSheet("font-size:11.5px; padding:3px 8px;")
        self.btn_tpl_delivery.clicked.connect(lambda: self._fill_template_preset("delivery_prod"))
        self.btn_tpl_warehouse = QPushButton("قالب أمين مخزن")
        self.btn_tpl_warehouse.setStyleSheet("font-size:11.5px; padding:3px 8px;")
        self.btn_tpl_warehouse.clicked.connect(lambda: self._fill_template_preset("warehouse"))
        p_hdr.addWidget(self.btn_tpl_delivery)
        p_hdr.addWidget(self.btn_tpl_warehouse)
        ef.addLayout(p_hdr)

        scroll_p = QScrollArea()
        scroll_p.setWidgetResizable(True)
        p_box = QWidget()
        pg = QGridLayout(p_box)
        pg.setSpacing(4)
        self.perm_checks: dict[str, QCheckBox] = {}
        for idx, (pkey, plabel) in enumerate(PERM_ITEMS):
            cb = QCheckBox(plabel)
            cb.setStyleSheet("font-size:13px;")
            self.perm_checks[pkey] = cb
            pg.addWidget(cb, idx // 2, idx % 2)
        scroll_p.setWidget(p_box)
        ef.addWidget(scroll_p, 1)

        save_user_btn = QPushButton("حفظ بيانات الحساب والصلاحيات")
        save_user_btn.setObjectName("PrimaryBtn")
        save_user_btn.clicked.connect(self._save_user)
        ef.addWidget(save_user_btn)

        split.addWidget(ed_frame, 2)
        layout.addLayout(split, 1)

        self._users_cache: list[dict] = []
        self._clear_editor()
        self._reload()

    def _save_limit(self) -> None:
        self.db.set_max_users_limit(self.sp_max_users.value())
        self._reload()
        QMessageBox.information(self, "تم", "تم حفظ الحد الأقصى للحسابات.")

    def _apply_role_preset(self) -> None:
        role = str(self.ed_role.currentData() or "custom")
        is_adm = (role == "admin")
        self.btn_tpl_delivery.setEnabled(not is_adm)
        self.btn_tpl_warehouse.setEnabled(not is_adm)
        if is_adm:
            for pk, cb in self.perm_checks.items():
                cb.setChecked(True)
                cb.setEnabled(False)
        else:
            for pk, cb in self.perm_checks.items():
                cb.setEnabled(True)

    def _fill_template_preset(self, preset_name: str) -> None:
        idx = self.ed_role.findData("custom")
        if idx >= 0:
            self.ed_role.setCurrentIndex(idx)
        preset = default_perms_for_role(preset_name)
        for pk, cb in self.perm_checks.items():
            cb.setEnabled(True)
            cb.setChecked(bool(preset.get(pk, False)))

    def _reload(self) -> None:
        self._users_cache = self.db.list_users()
        lim = self.db.get_max_users_limit()
        lim_txt = str(lim) if lim > 0 else "غير محدود"
        self.lbl_accounts_stat.setText(f"الحسابات الحالية: {len(self._users_cache)} / {lim_txt}")
        self.users_table.setRowCount(len(self._users_cache))
        for r_i, u in enumerate(self._users_cache):
            mu = u["max_usage"]
            usage_str = f"{u['usage_count']} / {mu}" if mu > 0 else f"{u['usage_count']} / ∞"
            st_str = "فعّال ✅" if u["is_active"] else "موقوف ⛔"
            vals = [
                u["id"],
                u["username"],
                u["full_name"],
                ROLE_LABELS.get(u["role"], ROLE_LABELS["custom"]),
                usage_str,
                st_str,
                u["last_login"] or "—",
            ]
            for c_i, val in enumerate(vals):
                it = QTableWidgetItem(str(val))
                if c_i in (4, 5, 6):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.users_table.setItem(r_i, c_i, it)

    def _clear_editor(self) -> None:
        self.editing_user_id = None
        self.lbl_editor_title.setText("إضافة حساب مستخدم جديد")
        self.ed_username.setReadOnly(False)
        self.ed_username.clear()
        self.ed_fullname.clear()
        self.ed_password.clear()
        self.chk_show_pw.setChecked(False)
        self.ed_max_usage.setValue(0)
        self.chk_active.setChecked(True)
        idx = self.ed_role.findData("custom")
        if idx >= 0:
            self.ed_role.setCurrentIndex(idx)
        self._apply_role_preset()
        preset = default_perms_for_role("custom")
        for pk, cb in self.perm_checks.items():
            cb.setEnabled(True)
            cb.setChecked(bool(preset.get(pk, False)))

    def _on_user_selected(self, row: int, _col: int) -> None:
        if not (0 <= row < len(self._users_cache)):
            return
        u = self._users_cache[row]
        self.editing_user_id = u["id"]
        self.lbl_editor_title.setText(f"تعديل حساب: {u['username']}")
        self.ed_username.setReadOnly(False)
        self.ed_username.setText(u["username"])
        self.ed_fullname.setText(u["full_name"])
        self.ed_password.clear()
        self.ed_max_usage.setValue(u["max_usage"])
        self.chk_active.setChecked(bool(u["is_active"]))
        norm_role = "admin" if u["role"] == "admin" else "custom"
        self.ed_role.blockSignals(True)
        idx = self.ed_role.findData(norm_role)
        if idx >= 0:
            self.ed_role.setCurrentIndex(idx)
        self.ed_role.blockSignals(False)
        self.btn_tpl_delivery.setEnabled(norm_role != "admin")
        self.btn_tpl_warehouse.setEnabled(norm_role != "admin")
        perms = u["permissions"] or {}
        for pk, cb in self.perm_checks.items():
            if norm_role == "admin":
                cb.setChecked(True)
                cb.setEnabled(False)
            else:
                cb.setEnabled(True)
                cb.setChecked(bool(perms.get(pk, False)))

    def _save_user(self) -> None:
        role = str(self.ed_role.currentData() or "custom")
        perms = {pk: cb.isChecked() for pk, cb in self.perm_checks.items()}
        uname_val = self.ed_username.text().strip()
        if self.editing_user_id is None:
            ok, msg = self.db.create_user(
                username=uname_val,
                password=self.ed_password.text(),
                full_name=self.ed_fullname.text().strip(),
                role=role,
                permissions=perms,
                max_usage=self.ed_max_usage.value(),
                is_active=self.chk_active.isChecked(),
            )
        else:
            edited_id = self.editing_user_id
            ok, msg = self.db.update_user(
                user_id=edited_id,
                full_name=self.ed_fullname.text().strip(),
                role=role,
                permissions=perms,
                max_usage=self.ed_max_usage.value(),
                is_active=self.chk_active.isChecked(),
                new_password=self.ed_password.text(),
                new_username=uname_val,
            )
            if ok and edited_id == self.current_user_id:
                for u_item in self.db.list_users():
                    if u_item["id"] == edited_id:
                        self.updated_current_user = u_item
                        break
        if not ok:
            QMessageBox.warning(self, "تنبيه", msg)
            return
        QMessageBox.information(self, "تم", msg)
        self._clear_editor()
        self._reload()

    def _reset_usage(self) -> None:
        if not self.editing_user_id:
            return
        self.db.reset_user_usage(self.editing_user_id)
        self._reload()

    def _reset_password(self) -> None:
        if not self.editing_user_id:
            QMessageBox.warning(self, "تنبيه", "اختر حساباً من الجدول أولاً.")
            return
        new_pw, ok = QInputDialog.getText(
            self,
            "إعادة تعيين كلمة المرور",
            "أدخل كلمة المرور المؤقتة الجديدة (4 أحرف على الأقل):",
            QLineEdit.EchoMode.Password,
        )
        if not ok or not new_pw:
            return
        ok_r, msg = self.db.reset_user_password(self.editing_user_id, new_pw)
        if not ok_r:
            QMessageBox.warning(self, "تنبيه", msg)
            return
        QMessageBox.information(self, "تم", msg)
        self._reload()

    def _delete_user(self) -> None:
        if not self.editing_user_id:
            return
        if self.editing_user_id == self.current_user_id:
            QMessageBox.warning(self, "تنبيه", "لا يمكنك حذف الحساب الذي تستخدمه حالياً.")
            return
        if QMessageBox.question(self, "تأكيد", "هل أنت متأكد من حذف هذا الحساب؟") != QMessageBox.StandardButton.Yes:
            return
        ok, msg = self.db.delete_user(self.editing_user_id)
        if not ok:
            QMessageBox.warning(self, "تنبيه", msg)
            return
        self._clear_editor()
        self._reload()


def build_delta_payload(db: LegacyDoorsDB) -> dict:
    db.cur.execute(f"SELECT {ORDERS_SELECT_COLS}, COALESCE(updated_at,'') FROM orders ORDER BY id ASC")
    orders_out = []
    for raw_row in db.cur.fetchall():
        updated_at = str(raw_row[-1] or "")
        row = raw_row[:-1]
        d = dict(zip(DB_KEYS, list(row) + [""] * (len(DB_KEYS) - len(row))))
        ono = str(d["order_no"] or "")
        p_logs = [
            {
                "id": str(r[6] or "").strip() or f"prod-{r[0]}",
                "date": str(r[1] or ""),
                "doorsQty": _to_int(r[2]),
                "jarjoobaQty": _to_int(r[3]),
                "coversQty": _to_int(r[4]),
                "notes": str(r[5] or ""),
            }
            for r in db.cur.execute(
                "SELECT id, prod_date, doors_qty, jargouba_qty, kafarat_qty, notes, COALESCE(sync_uid,'') "
                "FROM production_logs WHERE order_no=? ORDER BY id DESC",
                (ono,),
            ).fetchall()
        ]
        d_logs = [
            {
                "id": str(r[7] or "").strip() or f"deliv-{r[0]}",
                "date": str(r[1] or ""),
                "receiverName": str(r[2] or ""),
                "doorsQty": _to_int(r[3]),
                "jarjoobaQty": _to_int(r[4]),
                "coversQty": _to_int(r[5]),
                "notes": str(r[6] or ""),
            }
            for r in db.cur.execute(
                "SELECT id, delivery_date, receiver_name, doors_qty, jargouba_qty, kafarat_qty, notes, COALESCE(sync_uid,'') "
                "FROM delivery_logs WHERE order_no=? ORDER BY id DESC",
                (ono,),
            ).fetchall()
        ]
        pay_logs = [
            {
                "id": str(r[7] or "").strip() or f"pay-{r[0]}",
                "date": str(r[1] or ""),
                "amount": _to_float(r[2]),
                "currency": "USD" if str(r[3] or "").strip() == "$" else "IQD",
                "exchangeRate": _to_float(r[4] or 1500),
                "amountUsd": _to_float(r[5]),
                "notes": str(r[6] or ""),
            }
            for r in db.cur.execute(
                "SELECT id, pay_date, amount, currency, exchange_rate, amount_usd, notes, COALESCE(sync_uid,'') "
                "FROM payment_logs WHERE order_no=? ORDER BY id DESC",
                (ono,),
            ).fetchall()
        ]
        dn, jn, kn = _to_int(d["doors_count"]), _to_int(d["jargouba_count"]), _to_int(d["kafarat_count"])
        dg, jg, kg = _to_int(d["doors_received"]), _to_int(d["jargouba_received"]), _to_int(d["kafarat_received"])
        if is_fully_received(dn, jn, kn, dg, jg, kg):
            dstat = "تم الاستلام"
        elif dg > 0 or jg > 0 or kg > 0:
            dstat = "مستلم جزئياً"
        else:
            dstat = "قيد التصنيع"
        pd_tot, pj_tot, pk_tot = db.get_produced_totals(ono)
        orders_out.append({
            "id": f"order-{ono}",
            "orderNumber": ono,
            "orderDate": str(d["order_date"] or ""),
            "customerName": str(d["customer"] or ""),
            "phone": str(d["phone"] or ""),
            "governorate": str(d["governorate"] or ""),
            "size": str(d["measure"] or ""),
            "model": str(d["model"] or ""),
            "color": str(d["color"] or ""),
            "doorsCount": dn,
            "doorPriceUsd": _to_float(d["price"]),
            "jarjoobaCount": jn,
            "jarjoobaPriceUsd": _to_float(d["jargouba_price"]),
            "coversCount": kn,
            "coversPriceUsd": _to_float(d["kafarat_price"]),
            "jarjoobaLength": str(d["jargouba_length"] or ""),
            "coversLength": str(d["kafarat_length"] or ""),
            "jarjoobaWidth": str(d["jargouba_width"] or ""),
            "lockType": str(d["lock_type"] or "نعم"),
            "lockCount": _to_int(d["maliya_count"]) if str(d["maliya"]).strip() != "لا" else 0,
            "lockPriceUsd": _to_float(d["maliya_price"]) if str(d["maliya"]).strip() != "لا" else 0.0,
            "currency": "USD" if str(d["paid_currency"] or "").strip() == "$" else "IQD",
            "exchangeRate": _to_float(d["exchange_rate"] or 1500) or 1500.0,
            "depositInput": _to_float(d["paid"]),
            "manufacturingDate": str(d["mfg_date"] or ""),
            "deliveryDate": str(d["delivery_date"] or ""),
            "deliveredDoors": dg,
            "deliveredJarjooba": jg,
            "deliveredCovers": kg,
            "producedDoors": pd_tot,
            "producedJarjooba": pj_tot,
            "producedCovers": pk_tot,
            "productionLogs": p_logs,
            "deliveryLogs": d_logs,
            "paymentLogs": pay_logs,
            "receiverName": str(d["receiver"] or ""),
            "notes": str(d["other_details"] or ""),
            "deliveryStatus": dstat,
            "doorImage": image_path_to_data_url(str(d["image_path"] or "")),
            "sirajSold": _to_int(d["siraj_sold"]) == 1,
            "sirajInvoiceNo": str(d["siraj_invoice_no"] or ""),
            "sirajSoldDate": str(d["siraj_sold_date"] or ""),
            "updatedAt": updated_at,
        })

    pstock_out = [
        {
            "id": str(r[8] or "").strip() or f"ps-{r[0]}",
            "itemType": "كفرات" if str(r[1] or "").strip() in ("كفر", "كفرات") else str(r[1] or "باب"),
            "measure": str(r[2] or ""),
            "color": str(r[3] or ""),
            "model": str(r[4] or ""),
            "qty": _to_int(r[5]),
            "sourceOrderNo": str(r[6] or ""),
            "createdDate": str(r[7] or ""),
            "notes": str(r[10] or ""),
            "updatedAt": str(r[9] or ""),
        }
        for r in db.cur.execute(
            "SELECT id, item_type, measure, color, model, qty, source_order_no, created_date, "
            "COALESCE(sync_uid,''), COALESCE(updated_at,''), COALESCE(notes,'') FROM production_stock WHERE qty>0"
        ).fetchall()
    ]
    ps_movs = [
        {
            "id": str(r[7] or "").strip() or f"psm-{r[0]}",
            "stockId": f"ps-{r[1]}",
            "moveType": str(r[2] or "تعديل جرد"),
            "qty": _to_int(r[3]),
            "moveDate": str(r[4] or ""),
            "refOrderNo": str(r[5] or ""),
            "notes": str(r[6] or ""),
        }
        for r in db.cur.execute(
            "SELECT id, stock_id, move_type, qty, move_date, ref_order_no, notes, COALESCE(sync_uid,'') FROM production_stock_movements"
        ).fetchall()
    ]
    wh_items = [
        {
            "id": f"wh-{r[0]}",
            "name": str(r[1] or ""),
            "unit": str(r[2] or "قطعة"),
            "incomingQty": _to_float(r[3]),
            "consumedQty": _to_float(r[4]),
            "minAlert": _to_float(r[5]),
            "category": str(r[6] or "shared"),
            "itemKind": str(r[7] or "shared"),
            "defaultVeneer": str(r[8] or ""),
            "defaultEdgeBand": str(r[9] or ""),
            "itemCode": str(r[10] or ""),
            "imageData": image_path_to_data_url(str(r[11] or "")),
            "updatedAt": str(r[12] or ""),
        }
        for r in db.cur.execute(
            "SELECT id, name, unit, incoming_qty, consumed_qty, min_alert, COALESCE(category,'shared'), "
            "COALESCE(item_kind,''), COALESCE(default_veneer,''), COALESCE(default_edge_band,''), "
            "COALESCE(item_code,''), COALESCE(image_path,''), COALESCE(updated_at,'') FROM warehouse_items"
        ).fetchall()
    ]
    wh_movs = [
        {
            "id": str(r[8] or "").strip() or f"whm-{r[0]}",
            "itemName": str(r[1] or ""),
            "type": str(r[2] or "وارد"),
            "qty": _to_float(r[3]),
            "date": str(r[4] or ""),
            "orderNumber": str(r[5] or ""),
            "category": str(r[6] or "shared"),
            "notes": str(r[7] or ""),
        }
        for r in db.cur.execute(
            "SELECT id, item_name, move_type, qty, move_date, ref_order_no, COALESCE(category,''), COALESCE(notes,''), COALESCE(sync_uid,'') "
            "FROM warehouse_movements ORDER BY id ASC"
        ).fetchall()
    ]
    bom_out = [
        {
            "id": str(r[6] or "").strip() or f"bom-{r[0]}",
            "doorType": str(r[1] or "cnc"),
            "sizeBracket": str(r[2] or "small"),
            "itemName": str(r[3] or ""),
            "unit": str(r[4] or "قطعة"),
            "qtyPerDoor": _to_float(r[5]),
            "updatedAt": str(r[7] or ""),
        }
        for r in db.cur.execute(
            "SELECT id, door_type, size_bracket, item_name, unit, qty_per_door, COALESCE(sync_uid,''), COALESCE(updated_at,'') FROM bom_rules"
        ).fetchall()
    ]
    users_out = []
    for row in db.cur.execute(
        "SELECT id, username, full_name, password_hash, password_salt, role, permissions_json, "
        "max_usage, usage_count, is_active, last_login, created_at, COALESCE(updated_at,'') FROM users ORDER BY id ASC"
    ).fetchall():
        uid, uname, fname, ph, ps, role, pjson, max_u, u_cnt, active, llogin, cat, u_upd = row
        try:
            perms = json.loads(pjson or "{}")
            if not isinstance(perms, dict):
                perms = default_perms_for_role(str(role))
        except Exception as e:
            print(f"[sync] invalid permissions_json for user {uname}: {e}")
            perms = default_perms_for_role(str(role))
        users_out.append({
            "id": _to_int(uid),
            "username": str(uname or ""),
            "fullName": str(fname or uname or ""),
            "passwordHash": str(ph or ""),
            "passwordSalt": str(ps or ""),
            "role": "admin" if str(role or "").strip() == "admin" else "custom",
            "permissions": perms,
            "maxUsage": _to_int(max_u),
            "usageCount": _to_int(u_cnt),
            "isActive": bool(_to_int(active)),
            "lastLogin": str(llogin or ""),
            "createdAt": str(cat or ""),
            "updatedAt": str(u_upd or ""),
            "permissionsUpdatedAt": str(u_upd or ""),
        })

    cnc_models_out = [
        {
            "name": str(r[0] or ""),
            "sizeBracket": str(r[1] or "large"),
            "defaultVeneer": str(r[2] or ""),
            "imageData": image_path_to_data_url(str(r[3] or "")),
            "notes": str(r[4] or ""),
            "updatedAt": str(r[5] or ""),
        }
        for r in db.cur.execute(
            "SELECT name, COALESCE(size_bracket,'large'), COALESCE(default_veneer,''), "
            "COALESCE(image_path,''), COALESCE(notes,''), COALESCE(updated_at,'') FROM cnc_models ORDER BY name"
        ).fetchall()
    ]

    trim_bom_out = [
        {
            "id": str(r[5] or "").strip() or f"trim-row-{r[0]}",
            "trimType": str(r[1] or "jarjooba"),
            "calcMode": str(r[2] or "set"),
            "maxLengthCm": _to_float(r[3]),
            "veneerQty": _to_float(r[4]),
            "updatedAt": str(r[6] or ""),
        }
        for r in db.get_trim_bom_rules()
    ]

    return {
        "orders": orders_out,
        "productionStock": pstock_out,
        "productionStockMovements": ps_movs,
        "warehouseItems": wh_items,
        "warehouseMovements": wh_movs,
        "cncModels": cnc_models_out,
        "bomRules": bom_out,
        "trimBomRules": trim_bom_out,
        "lockTypeItems": [
            {
                "id": str(r[6] or "").strip() or f"lock-row-{r[0]}",
                "name": str(r[1] or ""),
                "qty": _to_float(r[2]),
                "minAlert": _to_float(r[3]),
                "imageData": image_path_to_data_url(str(r[4] or "")),
                "notes": str(r[5] or ""),
                "updatedAt": str(r[7] or ""),
            }
            for r in db.get_lock_types()
        ],
        "users": users_out,
        "lists": {
            "sizes": db.get_opts("measure") or ["90×215", "90×233", "210×90", "220×90"],
            "models": db.get_opts("model"),
            "colors": db.get_opts("color"),
            "lockTypes": db.get_opts("lock_type"),
            "governorates": db.get_opts("governorate") or ["كربلاء المقدسة", "بغداد"],
        },
        "listsUpdatedAt": db.get_setting("lists_updated_at", ""),
        "settings": {"maxUsersLimit": db.get_max_users_limit()},
        "tombstones": db.get_tombstones(),
    }


def _rec_sha256(obj) -> str:
    raw = json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:24]


_SYNC_COLLECTION_KEYS: list[tuple[str, str]] = [
    ("orders", "orderNumber"),
    ("productionStock", "id"),
    ("productionStockMovements", "id"),
    ("warehouseItems", "name"),
    ("warehouseMovements", "id"),
    ("cncModels", "id"),
    ("bomRules", "id"),
    ("trimBomRules", "id"),
    ("lockTypeItems", "id"),
    ("users", "username"),
]


def compute_payload_record_hashes(payload: dict) -> dict:
    hashes: dict = {}
    for col, key_field in _SYNC_COLLECTION_KEYS:
        m: dict[str, str] = {}
        for item in payload.get(col) or []:
            if not isinstance(item, dict):
                continue
            rk = str(item.get(key_field) or "").strip()
            if col == "users":
                rk = rk.lower()
            if rk:
                m[rk] = _rec_sha256(item)
        hashes[col] = m
    hashes["lists"] = _rec_sha256(
        {"lists": payload.get("lists"), "listsUpdatedAt": payload.get("listsUpdatedAt", "")}
    )
    hashes["settings"] = _rec_sha256(payload.get("settings") or {})
    hashes["tombstones"] = _rec_sha256(payload.get("tombstones") or {})
    return hashes


def build_incremental_delta_payload(full_payload: dict, prev_hashes: dict) -> tuple[dict, dict, int]:
    """Return (payload_to_send, new_hashes, changed_records_count).
    First sync (empty prev_hashes) sends the full payload once; subsequent syncs send ONLY changed records.
    """
    new_hashes = compute_payload_record_hashes(full_payload)
    if not isinstance(prev_hashes, dict) or not prev_hashes:
        full_copy = dict(full_payload)
        full_copy["incremental"] = False
        return full_copy, new_hashes, -1

    diff: dict = {"incremental": True}
    changed = 0
    for col, key_field in _SYNC_COLLECTION_KEYS:
        prev_map = prev_hashes.get(col) if isinstance(prev_hashes.get(col), dict) else {}
        cur_map = new_hashes.get(col) or {}
        col_diff = []
        for item in full_payload.get(col) or []:
            if not isinstance(item, dict):
                continue
            rk = str(item.get(key_field) or "").strip()
            if col == "users":
                rk = rk.lower()
            if rk and prev_map.get(rk) != cur_map.get(rk):
                col_diff.append(item)
        diff[col] = col_diff
        changed += len(col_diff)

    if prev_hashes.get("lists") != new_hashes.get("lists"):
        diff["lists"] = full_payload.get("lists")
        diff["listsUpdatedAt"] = full_payload.get("listsUpdatedAt", "")
        changed += 1
    if prev_hashes.get("settings") != new_hashes.get("settings"):
        diff["settings"] = full_payload.get("settings")
        changed += 1
    if prev_hashes.get("tombstones") != new_hashes.get("tombstones"):
        diff["tombstones"] = full_payload.get("tombstones")
        changed += 1

    return diff, new_hashes, changed


def _load_pushed_hashes(db: LegacyDoorsDB) -> dict:
    raw = db.get_setting("cloud_sync_pushed_hashes", "")
    if not raw:
        return {}
    try:
        obj = json.loads(raw)
        return obj if isinstance(obj, dict) else {}
    except Exception:
        return {}


def _save_pushed_hashes(db: LegacyDoorsDB, hashes: dict) -> None:
    try:
        db.set_setting("cloud_sync_pushed_hashes", json.dumps(hashes, ensure_ascii=False))
    except Exception:
        pass


def apply_delta_response(db: LegacyDoorsDB, snap: dict) -> int:
    remote_orders = snap.get("orders") or []
    if not isinstance(remote_orders, list):
        raise RuntimeError("تنسيق بيانات غير صالح من السيرفر.")
    imported_cnt = 0
    seen_order_nos: set[str] = set()

    for o in remote_orders:
        ono = str(o.get("orderNumber") or "").strip()
        if not ono:
            continue
        seen_order_nos.add(ono)
        curr_ar = "$" if o.get("currency") == "USD" else "د.ع"
        mal_flag = "لا" if (o.get("lockType") in ("لا", "بدون")) else "نعم"
        p_logs = o.get("productionLogs") or []
        d_logs = o.get("deliveryLogs") or []
        pay_logs = o.get("paymentLogs") or []
        tot_usd = (
            _to_float(o.get("doorsCount")) * _to_float(o.get("doorPriceUsd"))
            + _to_float(o.get("jarjoobaCount")) * _to_float(o.get("jarjoobaPriceUsd"))
            + _to_float(o.get("coversCount")) * _to_float(o.get("coversPriceUsd"))
            + (0.0 if mal_flag == "لا" else _to_float(o.get("lockCount")) * _to_float(o.get("lockPriceUsd")))
        )
        rt = _to_float(o.get("exchangeRate") or 1500) or 1500.0
        paid_in = _to_float(o.get("depositInput"))
        paid_usd = paid_in if curr_ar == "$" else paid_in / rt
        rem_usd = max(0.0, tot_usd - paid_usd)
        ex = db.cur.execute(
            "SELECT id, COALESCE(image_path,''), COALESCE(updated_at,'') FROM orders WHERE order_no=?",
            (ono,),
        ).fetchone()
        existing_img = str(ex[1] or "") if ex else ""
        if (not existing_img or not os.path.exists(existing_img)) and str(o.get("doorImage") or "").startswith("data:image/"):
            existing_img = data_url_to_local_file(str(o.get("doorImage")), IMAGES_DIR, f"order_{ono}")
        o_upd = str(o.get("updatedAt") or "")
        loc_o_upd = str(ex[2] or "") if ex else ""
        remote_is_newer = (not ex) or (not loc_o_upd) or (bool(o_upd) and o_upd >= loc_o_upd)

        vals = (
            str(o.get("customerName") or ""),
            str(o.get("phone") or ""),
            str(o.get("governorate") or ""),
            str(_to_int(o.get("doorsCount"))),
            str(o.get("size") or ""),
            str(o.get("model") or ""),
            str(o.get("color") or ""),
            str(o.get("jarjoobaLength") or ""),
            str(_to_int(o.get("jarjoobaCount"))),
            str(o.get("coversLength") or ""),
            str(_to_int(o.get("coversCount"))),
            str(o.get("jarjoobaWidth") or ""),
            str(o.get("lockType") or ""),
            mal_flag,
            str(_to_int(o.get("lockCount"))),
            _to_float(o.get("lockPriceUsd")),
            _to_float(o.get("doorPriceUsd")),
            paid_in,
            curr_ar,
            rt,
            str(o.get("manufacturingDate") or ""),
            str(o.get("deliveryDate") or ""),
            str(o.get("receiverName") or ""),
            str(o.get("notes") or ""),
            rem_usd,
            str(o.get("orderDate") or str(date.today())),
            str(_to_int(o.get("deliveredDoors"))),
            str(_to_int(o.get("deliveredJarjooba"))),
            str(_to_int(o.get("deliveredCovers"))),
            _to_float(o.get("jarjoobaPriceUsd")),
            _to_float(o.get("coversPriceUsd")),
            "1" if o.get("sirajSold") else "0",
            str(o.get("sirajInvoiceNo") or ""),
            str(o.get("sirajSoldDate") or ""),
            o_upd or loc_o_upd or now_iso_utc(),
        )
        if ex:
            if remote_is_newer:
                db.cur.execute(
                    "UPDATE orders SET customer=?,phone=?,governorate=?,doors_count=?,measure=?,model=?,color=?,"
                    "jargouba_length=?,jargouba_count=?,kafarat_length=?,kafarat_count=?,jargouba_width=?,lock_type=?,"
                    "maliya=?,maliya_count=?,maliya_price=?,price=?,paid=?,paid_currency=?,exchange_rate=?,"
                    "mfg_date=?,delivery_date=?,receiver=?,other_details=?,remaining=?,order_date=?,"
                    "doors_received=?,jargouba_received=?,kafarat_received=?,jargouba_price=?,kafarat_price=?,"
                    "siraj_sold=?,siraj_invoice_no=?,siraj_sold_date=?,updated_at=?,image_path=? WHERE order_no=?",
                    vals + (existing_img, ono),
                )
        else:
            db.cur.execute(
                "INSERT INTO orders (order_no,customer,phone,governorate,doors_count,measure,model,color,"
                "jargouba_length,jargouba_count,kafarat_length,kafarat_count,jargouba_width,lock_type,"
                "maliya,maliya_count,maliya_price,price,paid,paid_currency,exchange_rate,mfg_date,"
                "delivery_date,receiver,other_details,remaining,image_path,order_date,doors_received,"
                "jargouba_received,kafarat_received,jargouba_price,kafarat_price,siraj_sold,siraj_invoice_no,siraj_sold_date,updated_at) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (ono,) + vals[:25] + (existing_img,) + vals[25:],
            )

        # Merge sub-logs by sync_uid (never wipe local unsynced rows)
        ex_pl_uids = {
            str(r[0]) for r in db.cur.execute(
                "SELECT COALESCE(sync_uid,'') FROM production_logs WHERE order_no=? AND COALESCE(sync_uid,'')!=''", (ono,)
            ).fetchall()
        }
        ex_pl_sigs = {
            (str(r[0] or ""), _to_int(r[1]), _to_int(r[2]), _to_int(r[3]), str(r[4] or ""))
            for r in db.cur.execute(
                "SELECT prod_date, doors_qty, jargouba_qty, kafarat_qty, notes FROM production_logs WHERE order_no=?", (ono,)
            ).fetchall()
        }
        for pl in p_logs:
            puid = str(pl.get("id") or "").strip()
            pdate = str(pl.get("date") or str(date.today()))
            pdq, pjq, pkq = _to_int(pl.get("doorsQty")), _to_int(pl.get("jarjoobaQty")), _to_int(pl.get("coversQty"))
            pnotes = str(pl.get("notes") or "")
            if puid and puid in ex_pl_uids:
                db.cur.execute(
                    "UPDATE production_logs SET prod_date=?, doors_qty=?, jargouba_qty=?, kafarat_qty=?, notes=? "
                    "WHERE order_no=? AND sync_uid=?",
                    (pdate, pdq, pjq, pkq, pnotes, ono, puid),
                )
            elif (pdate, pdq, pjq, pkq, pnotes) not in ex_pl_sigs:
                db.cur.execute(
                    "INSERT INTO production_logs (order_no, prod_date, doors_qty, jargouba_qty, kafarat_qty, notes, sync_uid) VALUES (?,?,?,?,?,?,?)",
                    (ono, pdate, pdq, pjq, pkq, pnotes, puid),
                )
                if puid:
                    ex_pl_uids.add(puid)
                ex_pl_sigs.add((pdate, pdq, pjq, pkq, pnotes))

        ex_dl_uids = {
            str(r[0]) for r in db.cur.execute(
                "SELECT COALESCE(sync_uid,'') FROM delivery_logs WHERE order_no=? AND COALESCE(sync_uid,'')!=''", (ono,)
            ).fetchall()
        }
        ex_dl_sigs = {
            (str(r[0] or ""), _to_int(r[1]), _to_int(r[2]), _to_int(r[3]), str(r[4] or ""), str(r[5] or ""))
            for r in db.cur.execute(
                "SELECT delivery_date, doors_qty, jargouba_qty, kafarat_qty, receiver_name, notes FROM delivery_logs WHERE order_no=?", (ono,)
            ).fetchall()
        }
        for dl in d_logs:
            duid = str(dl.get("id") or "").strip()
            ddate = str(dl.get("date") or str(date.today()))
            ddq, djq, dkq = _to_int(dl.get("doorsQty")), _to_int(dl.get("jarjoobaQty")), _to_int(dl.get("coversQty"))
            drecv = str(dl.get("receiverName") or "")
            dnotes = str(dl.get("notes") or "")
            if duid and duid in ex_dl_uids:
                db.cur.execute(
                    "UPDATE delivery_logs SET delivery_date=?, doors_qty=?, jargouba_qty=?, kafarat_qty=?, receiver_name=?, notes=? "
                    "WHERE order_no=? AND sync_uid=?",
                    (ddate, ddq, djq, dkq, drecv, dnotes, ono, duid),
                )
            elif (ddate, ddq, djq, dkq, drecv, dnotes) not in ex_dl_sigs:
                db.cur.execute(
                    "INSERT INTO delivery_logs (order_no, delivery_date, doors_qty, jargouba_qty, kafarat_qty, receiver_name, notes, sync_uid) VALUES (?,?,?,?,?,?,?,?)",
                    (ono, ddate, ddq, djq, dkq, drecv, dnotes, duid),
                )
                if duid:
                    ex_dl_uids.add(duid)
                ex_dl_sigs.add((ddate, ddq, djq, dkq, drecv, dnotes))

        ex_py_uids = {
            str(r[0]) for r in db.cur.execute(
                "SELECT COALESCE(sync_uid,'') FROM payment_logs WHERE order_no=? AND COALESCE(sync_uid,'')!=''", (ono,)
            ).fetchall()
        }
        ex_py_sigs = {
            (str(r[0] or ""), _to_float(r[1]), str(r[2] or ""), str(r[3] or ""))
            for r in db.cur.execute(
                "SELECT pay_date, amount, currency, notes FROM payment_logs WHERE order_no=?", (ono,)
            ).fetchall()
        }
        for py in pay_logs:
            yuid = str(py.get("id") or "").strip()
            ydate = str(py.get("date") or str(date.today()))
            yamt = _to_float(py.get("amount"))
            p_curr = "$" if py.get("currency") == "USD" else "د.ع"
            yrate = _to_float(py.get("exchangeRate") or rt)
            yusd = _to_float(py.get("amountUsd"))
            ynotes = str(py.get("notes") or "")
            if yuid and yuid in ex_py_uids:
                db.cur.execute(
                    "UPDATE payment_logs SET pay_date=?, amount=?, currency=?, exchange_rate=?, amount_usd=?, notes=? "
                    "WHERE order_no=? AND sync_uid=?",
                    (ydate, yamt, p_curr, yrate, yusd, ynotes, ono, yuid),
                )
            elif (ydate, yamt, p_curr, ynotes) not in ex_py_sigs:
                db.cur.execute(
                    "INSERT INTO payment_logs (order_no, pay_date, amount, currency, exchange_rate, amount_usd, notes, sync_uid) VALUES (?,?,?,?,?,?,?,?)",
                    (ono, ydate, yamt, p_curr, yrate, yusd, ynotes, yuid),
                )
                if yuid:
                    ex_py_uids.add(yuid)
                ex_py_sigs.add((ydate, yamt, p_curr, ynotes))
        imported_cnt += 1

    # Sync Warehouse Items (safe merge — never delete absent rows; compare updated_at; preserve local image/code)
    if isinstance(snap.get("warehouseItems"), list):
        mat_dir = IMAGES_DIR / "materials"
        for w in snap.get("warehouseItems") or []:
            wnm = str(w.get("name") or "").strip()
            if not wnm:
                continue
            ex_w = db.cur.execute(
                "SELECT id, COALESCE(image_path,''), COALESCE(item_code,''), COALESCE(updated_at,'') "
                "FROM warehouse_items WHERE name=?",
                (wnm,),
            ).fetchone()
            w_img = str(ex_w[1] or "") if ex_w else ""
            if (not w_img or not os.path.exists(w_img)) and str(w.get("imageData") or "").startswith("data:image/"):
                w_img = data_url_to_local_file(str(w.get("imageData")), mat_dir, f"mat_{wnm}")
            w_upd = str(w.get("updatedAt") or "")
            loc_w_upd = str(ex_w[3] or "") if ex_w else ""
            w_code_rem = str(w.get("itemCode") or "").strip()
            w_code_final = w_code_rem if w_code_rem else (str(ex_w[2] or "") if ex_w else "")
            if ex_w:
                if (not loc_w_upd) or (bool(w_upd) and w_upd >= loc_w_upd):
                    db.cur.execute(
                        "UPDATE warehouse_items SET unit=?, incoming_qty=?, consumed_qty=?, min_alert=?, category=?, item_kind=?, "
                        "default_veneer=?, default_edge_band=?, item_code=?, image_path=?, updated_at=? WHERE id=?",
                        (
                            str(w.get("unit") or "قطعة"),
                            _to_float(w.get("incomingQty")),
                            _to_float(w.get("consumedQty")),
                            _to_float(w.get("minAlert")),
                            str(w.get("category") or "shared"),
                            str(w.get("itemKind") or "shared"),
                            str(w.get("defaultVeneer") or ""),
                            str(w.get("defaultEdgeBand") or ""),
                            w_code_final,
                            w_img,
                            w_upd or loc_w_upd or now_iso_utc(),
                            ex_w[0],
                        ),
                    )
                elif (w_img and not str(ex_w[1] or "")) or (w_code_final and not str(ex_w[2] or "")):
                    db.cur.execute(
                        "UPDATE warehouse_items SET image_path=?, item_code=? WHERE id=?",
                        (w_img or str(ex_w[1] or ""), w_code_final, ex_w[0]),
                    )
            else:
                db.cur.execute(
                    "INSERT INTO warehouse_items (name, unit, incoming_qty, consumed_qty, min_alert, category, item_kind, default_veneer, default_edge_band, image_path, item_code, notes, updated_at) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (
                        wnm,
                        str(w.get("unit") or "قطعة"),
                        _to_float(w.get("incomingQty")),
                        _to_float(w.get("consumedQty")),
                        _to_float(w.get("minAlert")),
                        str(w.get("category") or "shared"),
                        str(w.get("itemKind") or "shared"),
                        str(w.get("defaultVeneer") or ""),
                        str(w.get("defaultEdgeBand") or ""),
                        w_img,
                        w_code_rem,
                        "",
                        w_upd or now_iso_utc(),
                    ),
                )

    # Sync CNC Models (safe merge — never delete absent rows; compare updated_at; preserve local image)
    if isinstance(snap.get("cncModels"), list):
        cm_dir = IMAGES_DIR / "cnc_models"
        for cm in snap.get("cncModels") or []:
            cm_nm = str(cm.get("name") or "").strip()
            if not cm_nm:
                continue
            cm_br = "large" if str(cm.get("sizeBracket") or "large") == "large" else "small"
            cm_ven = str(cm.get("defaultVeneer") or "").strip()
            cm_notes = str(cm.get("notes") or "")
            cm_upd = str(cm.get("updatedAt") or "")
            ex_cm = db.cur.execute(
                "SELECT id, COALESCE(image_path,''), COALESCE(updated_at,'') FROM cnc_models WHERE name=?",
                (cm_nm,),
            ).fetchone()
            cm_img = str(ex_cm[1] or "") if ex_cm else ""
            if (not cm_img or not os.path.exists(cm_img)) and str(cm.get("imageData") or "").startswith("data:image/"):
                cm_img = data_url_to_local_file(str(cm.get("imageData")), cm_dir, f"cnc_{cm_nm}")
            if ex_cm:
                loc_cm_upd = str(ex_cm[2] or "")
                if (not loc_cm_upd) or (bool(cm_upd) and cm_upd >= loc_cm_upd):
                    db.cur.execute(
                        "UPDATE cnc_models SET size_bracket=?, default_veneer=?, image_path=?, notes=?, updated_at=? WHERE id=?",
                        (cm_br, cm_ven, cm_img or str(ex_cm[1] or ""), cm_notes, cm_upd or loc_cm_upd or now_iso_utc(), ex_cm[0]),
                    )
                elif cm_img and not str(ex_cm[1] or ""):
                    db.cur.execute("UPDATE cnc_models SET image_path=? WHERE id=?", (cm_img, ex_cm[0]))
            else:
                db.cur.execute(
                    "INSERT INTO cnc_models (name, size_bracket, default_veneer, image_path, notes, updated_at) VALUES (?,?,?,?,?,?)",
                    (cm_nm, cm_br, cm_ven, cm_img, cm_notes, cm_upd or now_iso_utc()),
                )

    # Merge warehouse movements (never wipe existing rows; honor subLogs tombstones)
    if isinstance(snap.get("warehouseMovements"), list):
        sub_tombs_whm = dict((snap.get("tombstones") or {}).get("subLogs") or {})
        sub_tombs_whm.update((db.get_tombstones().get("subLogs") or {}))
        ex_whm_uids = {
            str(r[0]) for r in db.cur.execute(
                "SELECT COALESCE(sync_uid,'') FROM warehouse_movements WHERE COALESCE(sync_uid,'')!=''"
            ).fetchall()
        }
        ex_whm_sigs = {
            (str(r[0] or ""), str(r[1] or ""), _to_float(r[2]), str(r[3] or ""), str(r[4] or ""), str(r[5] or ""))
            for r in db.cur.execute(
                "SELECT item_name, move_type, qty, move_date, ref_order_no, COALESCE(notes,'') FROM warehouse_movements"
            ).fetchall()
        }
        for m in snap.get("warehouseMovements") or []:
            muid = str(m.get("id") or "").strip()
            if muid and muid in sub_tombs_whm:
                continue
            inm_m = str(m.get("itemName") or "")
            mtp_m = str(m.get("type") or "وارد")
            qty_m = _to_float(m.get("qty"))
            dt_m = str(m.get("date") or str(date.today()))
            ref_m = str(m.get("orderNumber") or m.get("refOrderNo") or "")
            cat_m = str(m.get("category") or "shared")
            note_m = str(m.get("notes") or "")
            if muid and muid in ex_whm_uids:
                continue
            if not muid and (inm_m, mtp_m, qty_m, dt_m, ref_m, note_m) in ex_whm_sigs:
                continue
            db.cur.execute(
                "INSERT INTO warehouse_movements (item_name, move_type, qty, move_date, ref_order_no, category, notes, sync_uid) VALUES (?,?,?,?,?,?,?,?)",
                (inm_m, mtp_m, qty_m, dt_m, ref_m, cat_m, note_m, muid),
            )
            if muid:
                ex_whm_uids.add(muid)
            ex_whm_sigs.add((inm_m, mtp_m, qty_m, dt_m, ref_m, note_m))

    # Merge users (never delete absent users; compare permissionsUpdatedAt/updatedAt)
    if isinstance(snap.get("users"), list) and len(snap.get("users") or []) > 0:
        for u in snap.get("users") or []:
            uname = str(u.get("username") or "").strip()
            if not uname:
                continue
            perms_j = json.dumps(u.get("permissions") or {}, ensure_ascii=False)
            ex_u = db.cur.execute(
                "SELECT id, COALESCE(usage_count,0), COALESCE(updated_at,'') FROM users WHERE LOWER(username)=LOWER(?)",
                (uname,),
            ).fetchone()
            ph = str(u.get("passwordHash") or "")
            ps = str(u.get("passwordSalt") or "")
            u_upd = max(str(u.get("permissionsUpdatedAt") or ""), str(u.get("updatedAt") or ""))
            if ex_u:
                loc_u_upd = str(ex_u[2] or "")
                max_cnt = max(_to_int(ex_u[1]), _to_int(u.get("usageCount")))
                if (not loc_u_upd) or (bool(u_upd) and u_upd >= loc_u_upd):
                    if ph and ps:
                        db.cur.execute(
                            "UPDATE users SET username=?, full_name=?, password_hash=?, password_salt=?, role=?, permissions_json=?, "
                            "max_usage=?, usage_count=?, is_active=?, last_login=?, updated_at=? WHERE id=?",
                            (
                                uname,
                                str(u.get("fullName") or uname),
                                ph,
                                ps,
                                str(u.get("role") or "custom"),
                                perms_j,
                                _to_int(u.get("maxUsage")),
                                max_cnt,
                                1 if u.get("isActive", True) else 0,
                                str(u.get("lastLogin") or ""),
                                u_upd or loc_u_upd or now_iso_utc(),
                                ex_u[0],
                            ),
                        )
                    else:
                        db.cur.execute(
                            "UPDATE users SET username=?, full_name=?, role=?, permissions_json=?, "
                            "max_usage=?, usage_count=?, is_active=?, last_login=?, updated_at=? WHERE id=?",
                            (
                                uname,
                                str(u.get("fullName") or uname),
                                str(u.get("role") or "custom"),
                                perms_j,
                                _to_int(u.get("maxUsage")),
                                max_cnt,
                                1 if u.get("isActive", True) else 0,
                                str(u.get("lastLogin") or ""),
                                u_upd or loc_u_upd or now_iso_utc(),
                                ex_u[0],
                            ),
                        )
                elif max_cnt > _to_int(ex_u[1]):
                    db.cur.execute("UPDATE users SET usage_count=? WHERE id=?", (max_cnt, ex_u[0]))
            elif ph and ps:
                db.cur.execute(
                    "INSERT INTO users (username, full_name, password_hash, password_salt, role, permissions_json, max_usage, usage_count, is_active, last_login, created_at, updated_at) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                    (
                        uname,
                        str(u.get("fullName") or uname),
                        ph,
                        ps,
                        str(u.get("role") or "custom"),
                        perms_j,
                        _to_int(u.get("maxUsage")),
                        _to_int(u.get("usageCount")),
                        1 if u.get("isActive", True) else 0,
                        str(u.get("lastLogin") or ""),
                        str(u.get("createdAt") or str(date.today())),
                        u_upd or now_iso_utc(),
                    ),
                )

    # Merge BOM rules (never wipe existing rows)
    if isinstance(snap.get("bomRules"), list) and len(snap.get("bomRules") or []) > 0:
        for b in snap.get("bomRules") or []:
            bid = str(b.get("id") or "").strip()
            inm = str(b.get("itemName") or "").strip()
            dtype_b = str(b.get("doorType") or "cnc")
            bracket_b = str(b.get("sizeBracket") or "small")
            unit_b = str(b.get("unit") or "قطعة")
            qpd_b = _to_float(b.get("qtyPerDoor"))
            b_upd = str(b.get("updatedAt") or "")
            if not inm:
                continue
            ex_b = None
            if bid:
                ex_b = db.cur.execute(
                    "SELECT id, COALESCE(updated_at,'') FROM bom_rules WHERE sync_uid=?", (bid,)
                ).fetchone()
            if not ex_b:
                ex_b = db.cur.execute(
                    "SELECT id, COALESCE(updated_at,'') FROM bom_rules WHERE door_type=? AND size_bracket=? AND item_name=?",
                    (dtype_b, bracket_b, inm),
                ).fetchone()
            if ex_b:
                loc_b_upd = str(ex_b[1] or "")
                if (not loc_b_upd) or (bool(b_upd) and b_upd >= loc_b_upd):
                    db.cur.execute(
                        "UPDATE bom_rules SET door_type=?, size_bracket=?, item_name=?, unit=?, qty_per_door=?, sync_uid=?, updated_at=? WHERE id=?",
                        (dtype_b, bracket_b, inm, unit_b, qpd_b, bid, b_upd or loc_b_upd or now_iso_utc(), ex_b[0]),
                    )
            else:
                db.cur.execute(
                    "INSERT INTO bom_rules (door_type, size_bracket, item_name, unit, qty_per_door, sync_uid, updated_at) VALUES (?,?,?,?,?,?,?)",
                    (dtype_b, bracket_b, inm, unit_b, qpd_b, bid, b_upd or now_iso_utc()),
                )

    # Merge trim BOM rules (jarjooba & covers set/meter — LWW, never wipe existing rows)
    if isinstance(snap.get("lockTypeItems"), list) and len(snap.get("lockTypeItems") or []) > 0:
        for lt in snap.get("lockTypeItems") or []:
            if not isinstance(lt, dict):
                continue
            lid_s = str(lt.get("id") or "").strip()
            lnm = str(lt.get("name") or "").strip()
            if not lnm:
                continue
            if not lid_s:
                lid_s = f"lock-{secrets.token_hex(4)}"
            l_upd = str(lt.get("updatedAt") or "")
            ex_l = db.cur.execute(
                "SELECT id, COALESCE(updated_at,''), COALESCE(image_path,'') FROM lock_types WHERE sync_uid=? OR LOWER(TRIM(name))=LOWER(TRIM(?)) LIMIT 1",
                (lid_s, lnm),
            ).fetchone()
            l_img = str(lt.get("imageData") or "")
            l_qty = max(0.0, _to_float(lt.get("qty")))
            l_min = max(0.0, _to_float(lt.get("minAlert")))
            l_nt = str(lt.get("notes") or "")
            if ex_l:
                loc_l_upd = str(ex_l[1] or "")
                if (not loc_l_upd) or (bool(l_upd) and l_upd >= loc_l_upd):
                    db.cur.execute(
                        "UPDATE lock_types SET name=?, qty=?, min_alert=?, image_path=?, notes=?, sync_uid=?, updated_at=? WHERE id=?",
                        (lnm, l_qty, l_min, l_img or str(ex_l[2] or ""), l_nt, lid_s, l_upd or loc_l_upd or now_iso_utc(), ex_l[0]),
                    )
            else:
                db.cur.execute(
                    "INSERT INTO lock_types (name, qty, min_alert, image_path, notes, sync_uid, updated_at) VALUES (?,?,?,?,?,?,?)",
                    (lnm, l_qty, l_min, l_img, l_nt, lid_s, l_upd or now_iso_utc()),
                )
        db._sync_lock_dropdown_from_catalog()

    if isinstance(snap.get("trimBomRules"), list) and len(snap.get("trimBomRules") or []) > 0:
        for tr in snap.get("trimBomRules") or []:
            if not isinstance(tr, dict):
                continue
            tid = str(tr.get("id") or "").strip()
            ttype_t = "covers" if str(tr.get("trimType") or "") == "covers" else "jarjooba"
            cmode_t = "meter" if str(tr.get("calcMode") or "") == "meter" else "set"
            mlen_t = 0.0 if cmode_t == "meter" else max(0.0, _to_float(tr.get("maxLengthCm")))
            vqty_t = _to_float(tr.get("veneerQty"))
            t_upd = str(tr.get("updatedAt") or "")
            if vqty_t <= 0:
                continue
            ex_t = None
            if tid:
                ex_t = db.cur.execute(
                    "SELECT id, COALESCE(updated_at,'') FROM trim_bom_rules WHERE sync_uid=?", (tid,)
                ).fetchone()
            if not ex_t and cmode_t == "meter":
                ex_t = db.cur.execute(
                    "SELECT id, COALESCE(updated_at,'') FROM trim_bom_rules WHERE trim_type=? AND calc_mode='meter' ORDER BY id ASC LIMIT 1",
                    (ttype_t,),
                ).fetchone()
            if not ex_t and cmode_t == "set":
                ex_t = db.cur.execute(
                    "SELECT id, COALESCE(updated_at,'') FROM trim_bom_rules WHERE trim_type=? AND calc_mode='set' AND ABS(COALESCE(max_length_cm,0)-?)<0.001 LIMIT 1",
                    (ttype_t, mlen_t),
                ).fetchone()
            if ex_t:
                loc_t_upd = str(ex_t[1] or "")
                if (not loc_t_upd) or (bool(t_upd) and t_upd >= loc_t_upd):
                    db.cur.execute(
                        "UPDATE trim_bom_rules SET trim_type=?, calc_mode=?, max_length_cm=?, veneer_qty=?, sync_uid=?, updated_at=? WHERE id=?",
                        (ttype_t, cmode_t, mlen_t, vqty_t, tid, t_upd or loc_t_upd or now_iso_utc(), ex_t[0]),
                    )
            else:
                db.cur.execute(
                    "INSERT INTO trim_bom_rules (trim_type, calc_mode, max_length_cm, veneer_qty, sync_uid, updated_at) VALUES (?,?,?,?,?,?)",
                    (ttype_t, cmode_t, mlen_t, vqty_t, tid, t_upd or now_iso_utc()),
                )

    # Merge production stock (never wipe existing rows)
    if isinstance(snap.get("productionStock"), list):
        for ps in snap.get("productionStock") or []:
            pid = str(ps.get("id") or "").strip()
            qty_ps = _to_int(ps.get("qty"))
            if qty_ps <= 0:
                continue
            ps_upd = str(ps.get("updatedAt") or "")
            ex_ps = None
            if pid:
                ex_ps = db.cur.execute(
                    "SELECT id, COALESCE(updated_at,'') FROM production_stock WHERE sync_uid=?", (pid,)
                ).fetchone()
            if ex_ps:
                loc_ps_upd = str(ex_ps[1] or "")
                if (not loc_ps_upd) or (bool(ps_upd) and ps_upd >= loc_ps_upd):
                    db.cur.execute(
                        "UPDATE production_stock SET item_type=?, measure=?, color=?, model=?, qty=?, source_order_no=?, created_date=?, notes=?, updated_at=? WHERE id=?",
                        (
                            str(ps.get("itemType") or "باب"),
                            str(ps.get("measure") or ""),
                            str(ps.get("color") or ""),
                            str(ps.get("model") or ""),
                            qty_ps,
                            str(ps.get("sourceOrderNo") or ""),
                            str(ps.get("createdDate") or str(date.today())),
                            str(ps.get("notes") or ""),
                            ps_upd or loc_ps_upd or now_iso_utc(),
                            ex_ps[0],
                        ),
                    )
            else:
                db.cur.execute(
                    "INSERT INTO production_stock (item_type, measure, color, model, qty, source_order_no, created_date, notes, sync_uid, updated_at) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (
                        str(ps.get("itemType") or "باب"),
                        str(ps.get("measure") or ""),
                        str(ps.get("color") or ""),
                        str(ps.get("model") or ""),
                        qty_ps,
                        str(ps.get("sourceOrderNo") or ""),
                        str(ps.get("createdDate") or str(date.today())),
                        str(ps.get("notes") or ""),
                        pid,
                        ps_upd or now_iso_utc(),
                    ),
                )

    # Merge production stock movements (never wipe existing rows)
    if isinstance(snap.get("productionStockMovements"), list):
        ex_pm_uids = {
            str(r[0]) for r in db.cur.execute(
                "SELECT COALESCE(sync_uid,'') FROM production_stock_movements WHERE COALESCE(sync_uid,'')!=''"
            ).fetchall()
        }
        for pm in snap.get("productionStockMovements") or []:
            pm_uid = str(pm.get("id") or "").strip()
            if pm_uid and pm_uid in ex_pm_uids:
                continue
            sid_raw = str(pm.get("stockId") or "").replace("ps-", "")
            sid_num = _to_int(sid_raw) if sid_raw.isdigit() else 0
            db.cur.execute(
                "INSERT INTO production_stock_movements (stock_id, move_type, qty, move_date, ref_order_no, notes, sync_uid) VALUES (?,?,?,?,?,?,?)",
                (
                    sid_num,
                    str(pm.get("moveType") or pm.get("type") or "تعديل جرد"),
                    _to_int(pm.get("qty")),
                    str(pm.get("moveDate") or pm.get("date") or str(date.today())),
                    str(pm.get("refOrderNo") or ""),
                    str(pm.get("notes") or ""),
                    pm_uid,
                ),
            )
            if pm_uid:
                ex_pm_uids.add(pm_uid)

    # Merge dropdown lists safely by listsUpdatedAt
    if isinstance(snap.get("lists"), dict):
        rem_lists_ts = str(snap.get("listsUpdatedAt") or "")
        loc_lists_ts = db.get_setting("lists_updated_at", "")
        if (not loc_lists_ts) or (bool(rem_lists_ts) and rem_lists_ts >= loc_lists_ts):
            lst = snap["lists"]
            cat_map = [
                ("measure", lst.get("sizes")),
                ("model", lst.get("models")),
                ("color", lst.get("colors")),
                ("lock_type", lst.get("lockTypes")),
                ("governorate", lst.get("governorates")),
            ]
            for cat_k, arr in cat_map:
                if isinstance(arr, list) and arr:
                    existing_vals = {str(r[0] or "").strip() for r in db.cur.execute("SELECT val FROM dropdown_options WHERE cat=?", (cat_k,)).fetchall()}
                    for val_item in arr:
                        vs = str(val_item or "").strip()
                        if vs and vs not in existing_vals:
                            db.cur.execute("INSERT INTO dropdown_options (cat, val) VALUES (?,?)", (cat_k, vs))
                            existing_vals.add(vs)
            if rem_lists_ts:
                db.set_setting("lists_updated_at", rem_lists_ts)

    # Apply tombstones strictly after merging, ONLY when del_ts > local updated_at
    tombs = snap.get("tombstones") or {}
    if isinstance(tombs, dict):
        for tk, map_dict in tombs.items():
            if isinstance(map_dict, dict):
                for key_s, del_ts in map_dict.items():
                    db.record_tombstone(str(tk), str(key_s), str(del_ts or now_iso_utc()))
        merged_t = db.get_tombstones()

        for del_ono, del_ts in (merged_t.get("orders") or {}).items():
            row_o = db.cur.execute("SELECT COALESCE(updated_at,'') FROM orders WHERE order_no=?", (str(del_ono),)).fetchone()
            if row_o:
                if str(del_ts or "") > str(row_o[0] or ""):
                    db.cur.execute("DELETE FROM production_logs WHERE order_no=?", (str(del_ono),))
                    db.cur.execute("DELETE FROM delivery_logs WHERE order_no=?", (str(del_ono),))
                    db.cur.execute("DELETE FROM payment_logs WHERE order_no=?", (str(del_ono),))
                    db.cur.execute("DELETE FROM orders WHERE order_no=?", (str(del_ono),))
                else:
                    db.clear_tombstone("orders", str(del_ono))

        for del_wnm, del_ts in (merged_t.get("warehouseItems") or {}).items():
            row_w = db.cur.execute("SELECT id, COALESCE(updated_at,'') FROM warehouse_items WHERE name=?", (str(del_wnm),)).fetchone()
            if row_w:
                if str(del_ts or "") > str(row_w[1] or ""):
                    db.cur.execute("DELETE FROM warehouse_items WHERE id=?", (row_w[0],))
                else:
                    db.clear_tombstone("warehouseItems", str(del_wnm))

        for del_cn, del_ts in (merged_t.get("cncModels") or {}).items():
            row_c = db.cur.execute("SELECT id, COALESCE(updated_at,'') FROM cnc_models WHERE name=?", (str(del_cn),)).fetchone()
            if row_c:
                if str(del_ts or "") > str(row_c[1] or ""):
                    db.cur.execute("DELETE FROM cnc_models WHERE id=?", (row_c[0],))
                else:
                    db.clear_tombstone("cncModels", str(del_cn))

        for del_uname, del_ts in (merged_t.get("users") or {}).items():
            row_u = db.cur.execute("SELECT id, COALESCE(updated_at,'') FROM users WHERE LOWER(username)=LOWER(?)", (str(del_uname),)).fetchone()
            if row_u and str(del_ts or "") > str(row_u[1] or ""):
                db.cur.execute("DELETE FROM users WHERE id=?", (row_u[0],))

        for del_bid, del_ts in (merged_t.get("bomRules") or {}).items():
            row_b = db.cur.execute(
                "SELECT id, COALESCE(updated_at,'') FROM bom_rules WHERE sync_uid=? OR ('bom-' || id)=?",
                (str(del_bid), str(del_bid)),
            ).fetchone()
            if row_b and str(del_ts or "") > str(row_b[1] or ""):
                db.cur.execute("DELETE FROM bom_rules WHERE id=?", (row_b[0],))

        for del_ps, del_ts in (merged_t.get("productionStock") or {}).items():
            row_p = db.cur.execute(
                "SELECT id, COALESCE(updated_at,'') FROM production_stock WHERE sync_uid=? OR ('ps-' || id)=?",
                (str(del_ps), str(del_ps)),
            ).fetchone()
            if row_p and str(del_ts or "") > str(row_p[1] or ""):
                db.cur.execute("DELETE FROM production_stock WHERE id=?", (row_p[0],))

        for del_lid, del_ts in (merged_t.get("lockTypeItems") or {}).items():
            row_l = db.cur.execute(
                "SELECT id, name, COALESCE(updated_at,'') FROM lock_types WHERE sync_uid=? OR ('lock-row-' || id)=?",
                (str(del_lid), str(del_lid)),
            ).fetchone()
            if row_l and str(row_l[1] or "").strip() != "بدون":
                if str(del_ts or "") > str(row_l[2] or ""):
                    db.cur.execute("DELETE FROM lock_types WHERE id=?", (row_l[0],))
                    db._sync_lock_dropdown_from_catalog()
                else:
                    db.clear_tombstone("lockTypeItems", str(del_lid))

        for del_tid, del_ts in (merged_t.get("trimBomRules") or {}).items():
            row_t = db.cur.execute(
                "SELECT id, COALESCE(updated_at,'') FROM trim_bom_rules WHERE sync_uid=? OR ('trim-row-' || id)=?",
                (str(del_tid), str(del_tid)),
            ).fetchone()
            if row_t:
                if str(del_ts or "") > str(row_t[1] or ""):
                    db.cur.execute("DELETE FROM trim_bom_rules WHERE id=?", (row_t[0],))
                else:
                    db.clear_tombstone("trimBomRules", str(del_tid))

        for del_sub in (merged_t.get("subLogs") or {}).keys():
            db.cur.execute("DELETE FROM production_logs WHERE sync_uid=?", (str(del_sub),))
            db.cur.execute("DELETE FROM delivery_logs WHERE sync_uid=?", (str(del_sub),))
            db.cur.execute("DELETE FROM payment_logs WHERE sync_uid=?", (str(del_sub),))
            db.cur.execute(
                "DELETE FROM warehouse_movements WHERE sync_uid=? OR (COALESCE(sync_uid,'')='' AND ('whm-' || id)=?)",
                (str(del_sub), str(del_sub)),
            )

    db.conn.commit()
    return imported_cnt


def _supabase_headers(token: str, minimal: bool = False) -> dict[str, str]:
    return {
        "Content-Type": "application/json",
        "apikey": token,
        "Authorization": f"Bearer {token}",
        "Accept-Encoding": "gzip",
        "Prefer": "return=minimal" if minimal else "return=representation",
    }


def _supabase_read_resp(resp) -> bytes:
    raw = resp.read()
    if str(resp.headers.get("Content-Encoding", "") or "").lower().strip() == "gzip":
        return gzip.decompress(raw)
    return raw


def _payload_hash(snap: dict) -> str:
    try:
        cleaned = {
            k: v
            for k, v in (snap or {}).items()
            if k not in ("lastUpdatedAt", "hasCloudSyncSeed", "storageBackend")
            and not str(k).startswith("_")
        }
        raw = json.dumps(cleaned, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()
    except Exception as e:
        print(f"[sync] _payload_hash failed: {e}")
        return ""


def _supabase_get_meta(base: str, token: str) -> str:
    url = f"{base}/rest/v1/app_store?id=eq.main&select=updated_at"
    req = urllib.request.Request(url, headers=_supabase_headers(token, minimal=True), method="GET")
    with urllib.request.urlopen(req, timeout=12) as resp:
        arr = json.loads(_supabase_read_resp(resp).decode("utf-8") or "[]")
    if not arr:
        return ""
    return str((arr[0] or {}).get("updated_at") or "")


def _supabase_get_snapshot(base: str, token: str) -> dict:
    url = f"{base}/rest/v1/app_store?id=eq.main&select=payload"
    req = urllib.request.Request(url, headers=_supabase_headers(token), method="GET")
    with urllib.request.urlopen(req, timeout=22) as resp:
        arr = json.loads(_supabase_read_resp(resp).decode("utf-8") or "[]")
    if not arr:
        return {}
    pay = (arr[0] or {}).get("payload") or {}
    if isinstance(pay, str):
        try:
            pay = json.loads(pay)
        except Exception as e:
            print(f"[sync] invalid JSON payload from Supabase: {e}")
            return {}
    return pay if isinstance(pay, dict) else {}


def _supabase_put_snapshot(base: str, token: str, snap: dict) -> str:
    import datetime as _dt

    now_ts = _dt.datetime.now(_dt.timezone.utc).isoformat()
    clean_snap = {k: v for k, v in (snap or {}).items() if not str(k).startswith("_")}
    body = json.dumps(
        {
            "id": "main",
            "payload": clean_snap,
            "updated_at": now_ts,
        },
        ensure_ascii=False,
    ).encode("utf-8")
    # Single upsert round-trip requesting ONLY updated_at (~45 bytes instead of multi-MB echo)
    url = f"{base}/rest/v1/app_store?on_conflict=id&select=updated_at"
    hdrs = dict(
        _supabase_headers(token, minimal=True),
        **{"Prefer": "resolution=merge-duplicates,return=representation"},
    )
    try:
        req = urllib.request.Request(url, data=body, headers=hdrs, method="POST")
        with urllib.request.urlopen(req, timeout=22) as resp:
            raw = _supabase_read_resp(resp).decode("utf-8", errors="ignore") or "[]"
        arr = json.loads(raw)
        if isinstance(arr, list) and arr:
            return str((arr[0] or {}).get("updated_at") or now_ts)
    except Exception as e:
        print(f"[sync] Supabase upsert fallback to PATCH: {e}")
    url2 = f"{base}/rest/v1/app_store?id=eq.main"
    req2 = urllib.request.Request(url2, data=body, headers=_supabase_headers(token, minimal=True), method="PATCH")
    with urllib.request.urlopen(req2, timeout=22) as resp:
        resp.read()
    return _supabase_get_meta(base, token) or now_ts


def _merge_sublogs(a_list: list, b_list: list, sub_tombs: Optional[dict] = None) -> list:
    tombs = sub_tombs or {}
    by_id: dict[str, dict] = {}
    for item in (a_list or []):
        if isinstance(item, dict) and item.get("id"):
            lid = str(item["id"])
            if lid not in tombs:
                by_id[lid] = item
    for item in (b_list or []):
        if isinstance(item, dict) and item.get("id"):
            lid = str(item["id"])
            if lid not in tombs:
                by_id.setdefault(lid, item)
    return list(by_id.values())


def _merge_snapshots(local: dict, remote: dict) -> dict:
    """دمج آمن بالطرفين يحافظ على تعديلات الموبايل والحاسبة (الطلبات + المخزن + الفائض + الحسابات + المحذوفات)"""
    if not isinstance(remote, dict) or not remote:
        return local if isinstance(local, dict) else {}
    if not isinstance(local, dict) or not local:
        return remote

    out = dict(remote)

    # 1. Merge tombstones (latest deletion timestamp wins per entity & key)
    merged_tombs: dict[str, dict[str, str]] = {}
    for src in (remote.get("tombstones") or {}, local.get("tombstones") or {}):
        if not isinstance(src, dict):
            continue
        for cat, m in src.items():
            if not isinstance(m, dict):
                continue
            bucket = merged_tombs.setdefault(str(cat), {})
            for k, ts in m.items():
                ks = str(k)
                tss = str(ts or "")
                if ks not in bucket or tss > bucket[ks]:
                    bucket[ks] = tss
    out["tombstones"] = merged_tombs

    # 2. Merge orders by orderNumber/id + updatedAt + union of sub-logs + tombstones
    def _okey(o: dict) -> str:
        return str(o.get("orderNumber") or o.get("order_no") or o.get("id") or "")

    def _ts(obj: dict) -> str:
        return str(obj.get("updatedAt") or obj.get("updated_at") or "")

    sub_tombs = merged_tombs.get("subLogs") or {}
    order_tombs = merged_tombs.get("orders") or {}
    merged_orders: dict[str, dict] = {}
    for o in (remote.get("orders") or []):
        if isinstance(o, dict) and _okey(o):
            merged_orders[_okey(o)] = dict(o)

    for o in (local.get("orders") or []):
        if not isinstance(o, dict):
            continue
        k = _okey(o)
        if not k:
            continue
        if k not in merged_orders:
            merged_orders[k] = dict(o)
        else:
            rem_o = merged_orders[k]
            newer, older = (o, rem_o) if _ts(o) >= _ts(rem_o) else (rem_o, o)
            combined = dict(newer)
            combined["productionLogs"] = _merge_sublogs(newer.get("productionLogs") or [], older.get("productionLogs") or [], sub_tombs)
            combined["deliveryLogs"] = _merge_sublogs(newer.get("deliveryLogs") or [], older.get("deliveryLogs") or [], sub_tombs)
            combined["paymentLogs"] = _merge_sublogs(newer.get("paymentLogs") or [], older.get("paymentLogs") or [], sub_tombs)
            if combined["productionLogs"]:
                combined["producedDoors"] = sum(_to_int(x.get("doorsQty")) for x in combined["productionLogs"])
                combined["producedJarjooba"] = sum(_to_int(x.get("jarjoobaQty")) for x in combined["productionLogs"])
                combined["producedCovers"] = sum(_to_int(x.get("coversQty")) for x in combined["productionLogs"])
            if combined["deliveryLogs"]:
                combined["deliveredDoors"] = sum(_to_int(x.get("doorsQty")) for x in combined["deliveryLogs"])
                combined["deliveredJarjooba"] = sum(_to_int(x.get("jarjoobaQty")) for x in combined["deliveryLogs"])
                combined["deliveredCovers"] = sum(_to_int(x.get("coversQty")) for x in combined["deliveryLogs"])
            merged_orders[k] = combined

    out["orders"] = [
        o for k, o in merged_orders.items()
        if not (k in order_tombs and order_tombs[k] > _ts(o))
    ]

    # 3. Merge warehouse movements (dedup union by id; honor subLogs tombstones)
    sub_tombs_m = merged_tombs.get("subLogs") or {}
    local_mov_ids = {str(m.get("id")) for m in (local.get("warehouseMovements") or []) if isinstance(m, dict) and m.get("id")}
    mov_map: dict[str, dict] = {}
    for m in (remote.get("warehouseMovements") or []):
        if isinstance(m, dict) and m.get("id"):
            mid_s = str(m["id"])
            if mid_s not in sub_tombs_m:
                mov_map[mid_s] = m
    for m in (local.get("warehouseMovements") or []):
        if isinstance(m, dict) and m.get("id"):
            mid_s = str(m["id"])
            if mid_s not in sub_tombs_m:
                mov_map.setdefault(mid_s, m)
    out["warehouseMovements"] = sorted(
        mov_map.values(),
        key=lambda x: str(x.get("date") or ""),
        reverse=True,
    )

    # 4. Merge warehouse items (LWW + preserve image/code + additive delta from remote movements missing in local)
    wh_tombs = merged_tombs.get("warehouseItems") or {}
    wh_map: dict[str, dict] = {}
    for w in (remote.get("warehouseItems") or []):
        if isinstance(w, dict) and w.get("name"):
            wh_map[str(w["name"]).strip().lower()] = dict(w)
    for w in (local.get("warehouseItems") or []):
        if not isinstance(w, dict) or not w.get("name"):
            continue
        wk = str(w["name"]).strip().lower()
        if wk not in wh_map:
            wh_map[wk] = dict(w)
        else:
            rw = wh_map[wk]
            newer_w, older_w = (w, rw) if _ts(w) >= _ts(rw) else (rw, w)
            merged_w = dict(newer_w)
            if not str(merged_w.get("imageData") or "").strip() and str(older_w.get("imageData") or "").strip():
                merged_w["imageData"] = older_w["imageData"]
            if not str(merged_w.get("itemCode") or "").strip() and str(older_w.get("itemCode") or "").strip():
                merged_w["itemCode"] = older_w["itemCode"]
            wh_map[wk] = merged_w
    # Add delta of remote movements that were not present in local snapshot
    for m in (remote.get("warehouseMovements") or []):
        if not isinstance(m, dict):
            continue
        mid = str(m.get("id") or "")
        if not mid or mid in local_mov_ids or mid in sub_tombs_m:
            continue
        iname = str(m.get("itemName") or "").strip().lower()
        if not iname or iname not in wh_map:
            continue
        w_item = wh_map[iname]
        if _ts(w_item) and str(m.get("date") or "") < _ts(w_item)[:10]:
            continue
        mtype = str(m.get("type") or "")
        qty = _to_float(m.get("qty"))
        if mtype == "وارد":
            w_item["incomingQty"] = round(_to_float(w_item.get("incomingQty")) + qty, 3)
        elif mtype in ("صرف", "مستهلك"):
            w_item["consumedQty"] = round(_to_float(w_item.get("consumedQty")) + qty, 3)

    out_wh_items: list[dict] = []
    for _k, w in wh_map.items():
        wnm_s = str(w.get("name") or "").strip()
        del_ts = wh_tombs.get(wnm_s, "")
        w_ts = _ts(w)
        if del_ts and del_ts > w_ts:
            continue
        if del_ts and w_ts >= del_ts:
            wh_tombs.pop(wnm_s, None)
        out_wh_items.append(w)
    out["warehouseItems"] = out_wh_items

    # 4b. Merge CNC models (LWW + preserve imageData + tombstones; never drop absent rows)
    cm_tombs = merged_tombs.get("cncModels") or {}
    cm_map: dict[str, dict] = {}
    for cm in (remote.get("cncModels") or []):
        if isinstance(cm, dict) and cm.get("name"):
            cm_map[str(cm["name"]).strip().lower()] = dict(cm)
    for cm in (local.get("cncModels") or []):
        if not isinstance(cm, dict) or not cm.get("name"):
            continue
        ck = str(cm["name"]).strip().lower()
        if ck not in cm_map:
            cm_map[ck] = dict(cm)
        else:
            rc = cm_map[ck]
            newer_c, older_c = (cm, rc) if _ts(cm) >= _ts(rc) else (rc, cm)
            merged_c = dict(newer_c)
            if not str(merged_c.get("imageData") or "").strip() and str(older_c.get("imageData") or "").strip():
                merged_c["imageData"] = older_c["imageData"]
            cm_map[ck] = merged_c
    out_cm_items: list[dict] = []
    for _ck, cm in cm_map.items():
        cnm_s = str(cm.get("name") or "").strip()
        del_ts = cm_tombs.get(cnm_s, "")
        c_ts = _ts(cm)
        if del_ts and del_ts > c_ts:
            continue
        if del_ts and c_ts >= del_ts:
            cm_tombs.pop(cnm_s, None)
        out_cm_items.append(cm)
    out["cncModels"] = out_cm_items

    # 5. Merge production stock & movements
    ps_tombs = merged_tombs.get("productionStock") or {}
    ps_map: dict[str, dict] = {}
    for src_ps in (remote.get("productionStock") or [], local.get("productionStock") or []):
        for s in src_ps:
            if not isinstance(s, dict) or not s.get("id"):
                continue
            sid = str(s["id"])
            if sid not in ps_map or _ts(s) >= _ts(ps_map[sid]):
                ps_map[sid] = dict(s)
    out["productionStock"] = [
        s for sid, s in ps_map.items()
        if _to_int(s.get("qty")) > 0 and not (sid in ps_tombs and ps_tombs[sid] > _ts(s))
    ]

    pm_map: dict[str, dict] = {}
    for src_pm in (remote.get("productionStockMovements") or [], local.get("productionStockMovements") or []):
        for pm in src_pm:
            if isinstance(pm, dict) and pm.get("id"):
                pm_map.setdefault(str(pm["id"]), pm)
    out["productionStockMovements"] = list(pm_map.values())

    # 6. Merge BOM rules
    bom_tombs = merged_tombs.get("bomRules") or {}
    bom_map: dict[str, dict] = {}
    for src_b in (remote.get("bomRules") or [], local.get("bomRules") or []):
        for b in src_b:
            if not isinstance(b, dict) or not b.get("id"):
                continue
            bid = str(b["id"])
            if bid not in bom_map or _ts(b) >= _ts(bom_map[bid]):
                bom_map[bid] = dict(b)
    out["bomRules"] = [
        b for bid, b in bom_map.items()
        if not (bid in bom_tombs and bom_tombs[bid] > _ts(b))
    ]

    # 6b. Merge Trim BOM rules (jarjooba & covers)
    trim_tombs = merged_tombs.get("trimBomRules") or {}
    trim_map: dict[str, dict] = {}
    for src_t in (remote.get("trimBomRules") or [], local.get("trimBomRules") or []):
        for t in src_t:
            if not isinstance(t, dict) or not t.get("id"):
                continue
            tid = str(t["id"])
            if tid not in trim_map or _ts(t) >= _ts(trim_map[tid]):
                trim_map[tid] = dict(t)
    out_trim: list[dict] = []
    for tid, t in trim_map.items():
        del_ts = trim_tombs.get(tid, "")
        t_ts = _ts(t)
        if del_ts and del_ts > t_ts:
            continue
        if del_ts and t_ts >= del_ts:
            trim_tombs.pop(tid, None)
        out_trim.append(t)
    out["trimBomRules"] = out_trim

    # 6c. Merge Lock Types catalog (Tab 8)
    lock_tombs = merged_tombs.get("lockTypeItems") or {}
    lock_map: dict[str, dict] = {}
    for src_l in (remote.get("lockTypeItems") or [], local.get("lockTypeItems") or []):
        for lt in src_l:
            if not isinstance(lt, dict) or not lt.get("id"):
                continue
            lid_s = str(lt["id"])
            if lid_s not in lock_map or _ts(lt) >= _ts(lock_map[lid_s]):
                lock_map[lid_s] = dict(lt)
    out_locks: list[dict] = []
    for lid_s, lt in lock_map.items():
        del_ts = lock_tombs.get(lid_s, "")
        l_ts = _ts(lt)
        if del_ts and del_ts > l_ts and str(lt.get("name") or "").strip() != "بدون":
            continue
        if del_ts and l_ts >= del_ts:
            lock_tombs.pop(lid_s, None)
        out_locks.append(lt)
    out["lockTypeItems"] = out_locks

    # 7. Merge dropdown lists by listsUpdatedAt
    loc_lists_ts = str(local.get("listsUpdatedAt") or "")
    rem_lists_ts = str(remote.get("listsUpdatedAt") or "")
    if isinstance(local.get("lists"), dict) and loc_lists_ts >= rem_lists_ts:
        out["lists"] = local["lists"]
        out["listsUpdatedAt"] = loc_lists_ts

    # 8. Merge users cleanly (permissionsUpdatedAt/updatedAt wins, preserve passwordHash/max usageCount & tombstones)
    def _u_perm_ts(obj: dict) -> str:
        return max(str(obj.get("permissionsUpdatedAt") or ""), str(obj.get("updatedAt") or ""))

    user_tombs = merged_tombs.get("users") or {}
    user_map: dict[str, dict] = {}
    for u in (remote.get("users") or []):
        if isinstance(u, dict) and u.get("username"):
            user_map[str(u["username"]).strip().lower()] = dict(u)
    for u in (local.get("users") or []):
        if not isinstance(u, dict) or not u.get("username"):
            continue
        uk = str(u["username"]).strip().lower()
        if uk not in user_map:
            user_map[uk] = dict(u)
        else:
            ru = user_map[uk]
            newer_u, older_u = (u, ru) if _u_perm_ts(u) >= _u_perm_ts(ru) else (ru, u)
            merged_u = dict(newer_u)
            if not merged_u.get("passwordHash") and older_u.get("passwordHash"):
                merged_u["passwordHash"] = older_u["passwordHash"]
            if not merged_u.get("passwordSalt") and older_u.get("passwordSalt"):
                merged_u["passwordSalt"] = older_u["passwordSalt"]
            merged_u["usageCount"] = max(_to_int(newer_u.get("usageCount")), _to_int(older_u.get("usageCount")))
            merged_u["lastLogin"] = max(str(newer_u.get("lastLogin") or ""), str(older_u.get("lastLogin") or ""))
            perm_ts = max(_u_perm_ts(newer_u), _u_perm_ts(older_u))
            if perm_ts:
                merged_u["updatedAt"] = perm_ts
                merged_u["permissionsUpdatedAt"] = perm_ts
            merged_u["role"] = "admin" if str(merged_u.get("role") or "").strip() == "admin" else "custom"
            user_map[uk] = merged_u
    out["users"] = [
        mu for uk, mu in user_map.items()
        if not (uk in user_tombs and user_tombs[uk] > _u_perm_ts(mu))
    ]

    if local.get("machineLimit") is not None and (not remote.get("machineLimit") or loc_lists_ts >= rem_lists_ts):
        out["machineLimit"] = local["machineLimit"]
    out["storageBackend"] = "supabase"
    return out


class CloudAutoSyncWorker(QThread):
    """خيط خلفي غير معطّل للواجهة للمزامنة الذكية مع السيرفر وSupabase"""

    sync_finished = pyqtSignal(bool, dict, str)

    def __init__(
        self,
        base_url: str,
        token: str,
        payload: dict,
        parent: Optional[QWidget] = None,
        last_remote_ts: str = "",
        last_local_hash: str = "",
    ) -> None:
        super().__init__(parent)
        self.base_url = str(base_url or "").strip().rstrip("/")
        self.token = str(token or "").strip()
        self.payload = payload
        self.last_remote_ts = str(last_remote_ts or "").strip()
        self.last_local_hash = str(last_local_hash or "").strip()

    def run(self) -> None:
        try:
            base = self.base_url
            if "supabase.co" in base:
                remote_ts = _supabase_get_meta(base, self.token)
                local_hash = _payload_hash(self.payload or {})
                # Case A: Neither Supabase nor local SQLite changed -> skip payload download & upload completely
                if remote_ts and self.last_remote_ts and remote_ts == self.last_remote_ts and local_hash and local_hash == self.last_local_hash:
                    self.sync_finished.emit(
                        True,
                        {
                            "_noChange": True,
                            "_remoteTs": remote_ts,
                            "_localHash": local_hash,
                            "storageBackend": "supabase",
                        },
                        "",
                    )
                    return
                # Case B: Only local desktop changed since last sync -> push directly without re-downloading payload
                if remote_ts and self.last_remote_ts and remote_ts == self.last_remote_ts and local_hash != self.last_local_hash:
                    new_ts = _supabase_put_snapshot(base, self.token, self.payload or {})
                    self.sync_finished.emit(
                        True,
                        {
                            "_pushedOnly": True,
                            "_remoteTs": new_ts,
                            "_localHash": local_hash,
                            "storageBackend": "supabase",
                        },
                        "",
                    )
                    return
                # Case C: Remote changed or first sync -> pull once, merge, push only if remote lacks local changes
                remote = _supabase_get_snapshot(base, self.token)
                rem_hash = _payload_hash(remote)
                merged = _merge_snapshots(self.payload or {}, remote)
                merged_hash = _payload_hash(merged)
                if not remote_ts or merged_hash != rem_hash:
                    new_ts = _supabase_put_snapshot(base, self.token, merged)
                else:
                    new_ts = remote_ts
                res_out = dict(merged)
                res_out["_remoteTs"] = new_ts
                res_out["_remoteChanged"] = (merged_hash != local_hash)
                res_out["_mergedHash"] = merged_hash
                self.sync_finished.emit(True, res_out, "")
                return
            url = f"{base}/api/sync/delta"
            data_bytes = json.dumps(self.payload, ensure_ascii=False).encode("utf-8")
            req = urllib.request.Request(
                url,
                data=data_bytes,
                headers={
                    "Content-Type": "application/json",
                    "Authorization": f"Bearer {self.token}",
                },
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=18) as resp:
                body = json.loads(resp.read().decode("utf-8") or "{}")
            self.sync_finished.emit(True, body if isinstance(body, dict) else {}, "")
        except urllib.error.HTTPError as e:
            raw = e.read().decode("utf-8", errors="ignore")
            try:
                err_msg = json.loads(raw).get("error") or f"HTTP {e.code}"
            except Exception:
                err_msg = f"HTTP {e.code}"
            self.sync_finished.emit(False, {}, str(err_msg))
        except Exception as e:
            self.sync_finished.emit(False, {}, str(e))


class CloudSyncDialog(QDialog):
    """المزامنة الذكية (Delta Sync) مع السيرفر المجاني وSupabase والموبايل"""

    def __init__(self, db: LegacyDoorsDB, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.db = db
        self.did_pull = False
        self.setWindowTitle("إعدادات المزامنة السحابية")
        self.resize(650, 460)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 18, 18, 18)
        layout.setSpacing(12)

        hdr = QLabel("إعدادات المزامنة التلقائية (أونلاين / أوفلاين)")
        hdr.setStyleSheet("font-size:16px; font-weight:700; color:#0F172A;")
        desc = QLabel(
            "يربط حاسبة المدير بخدمة المزامنة السحابية وتطبيق الموبايل. عند انقطاع الإنترنت يعمل البرنامج محلياً "
            "بشكل طبيعي وتتم مزامنة التغييرات بالطرفين تلقائياً فور عودة الاتصال."
        )
        desc.setWordWrap(True)
        desc.setObjectName("StatLabel")
        layout.addWidget(hdr)
        layout.addWidget(desc)

        form = QFormLayout()
        form.setSpacing(8)
        self.inp_url = QLineEdit(
            self.db.get_setting("cloud_sync_url", "")
        )
        self.inp_url.setPlaceholderText("https://xxxx.supabase.co")
        self.inp_user = QLineEdit(self.db.get_setting("cloud_sync_user", "admin"))
        self.inp_pass = QLineEdit()
        self.inp_pass.setEchoMode(QLineEdit.EchoMode.Password)
        saved_tok = self.db.get_setting("cloud_sync_token", "")
        self.inp_pass.setPlaceholderText("محفوظ مسبقاً — اتركه فارغاً أو أدخل مفتاح sb_secret_ الجديد" if saved_tok else "أدخل مفتاح Supabase السري (sb_secret_...)")
        self.chk_auto_sync = QCheckBox("تفعيل المزامنة التلقائية بالخلفية كل 25 ثانية عند توفر الجلسة")
        self.chk_auto_sync.setChecked(self.db.get_setting("cloud_sync_auto", "1") == "1")
        self.chk_auto_sync.toggled.connect(
            lambda chk: self.db.set_setting("cloud_sync_auto", "1" if chk else "0")
        )

        form.addRow("رابط مشروع Supabase:", self.inp_url)
        form.addRow("اسم مستخدم المدير:", self.inp_user)
        form.addRow("المفتاح السري (sb_secret_):", self.inp_pass)
        form.addRow("", self.chk_auto_sync)
        layout.addLayout(form)

        self.lbl_status = QLabel("جلسة محفوظة جاهزة للمزامنة ✅" if saved_tok else "جاهز — أدخل رابط الخادم السحابي والمفتاح السري ثم اضغط مزامنة ذكية")
        self.lbl_status.setWordWrap(True)
        self.lbl_status.setStyleSheet(
            "background:#F8FAFC; border:1px solid #CBD5E1; border-radius:8px; padding:10px; font-size:13px; color:#334155;"
        )
        layout.addWidget(self.lbl_status)

        btns = QHBoxLayout()
        btn_delta = QPushButton("🔄 مزامنة ذكية بالطرفين (Delta)")
        btn_delta.setObjectName("PrimaryBtn")
        btn_delta.clicked.connect(self._delta_sync_cloud)
        btn_push = QPushButton("رفع كلي (Push)")
        btn_push.clicked.connect(self._push_to_cloud)
        btn_pull = QPushButton("جلب كلي (Pull)")
        btn_pull.setObjectName("UpdateBtn")
        btn_pull.clicked.connect(self._pull_from_cloud)
        btn_open = QPushButton("فتح الرابط")
        btn_open.clicked.connect(lambda: webbrowser.open(self.inp_url.text().strip()))
        btn_close = QPushButton("إغلاق")
        btn_close.clicked.connect(self.accept)

        btns.addWidget(btn_delta)
        btns.addWidget(btn_push)
        btns.addWidget(btn_pull)
        btns.addWidget(btn_open)
        btns.addStretch(1)
        btns.addWidget(btn_close)
        layout.addLayout(btns)

    def _api_request(self, path: str, method: str = "GET", payload: Optional[dict] = None, token: str = "") -> dict:
        base = self.inp_url.text().strip().rstrip("/")
        if not base.startswith("http"):
            raise ValueError("يرجى إدخال رابط سيرفر أو Supabase صحيح يبدأ بـ https://")
        if "supabase.co" in base:
            if path == "/api/auth/login":
                return {"token": str((payload or {}).get("password") or token or "")}
            if path == "/api/sync/delta":
                remote = _supabase_get_snapshot(base, token)
                merged = _merge_snapshots(payload or {}, remote)
                _supabase_put_snapshot(base, token, merged)
                return merged
            if path == "/api/sync/import":
                _supabase_put_snapshot(base, token, payload or {})
                return {"storageBackend": "supabase", "ordersCount": len((payload or {}).get("orders") or [])}
            if path == "/api/sync/export":
                remote = _supabase_get_snapshot(base, token)
                remote["storageBackend"] = "supabase"
                return remote
            raise RuntimeError(f"مسار غير معروف: {path}")
        url = f"{base}{path}"
        headers = {"Content-Type": "application/json"}
        if token:
            headers["Authorization"] = f"Bearer {token}"
        data_bytes = json.dumps(payload, ensure_ascii=False).encode("utf-8") if payload is not None else None
        req = urllib.request.Request(url, data=data_bytes, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=22) as resp:
                return json.loads(resp.read().decode("utf-8") or "{}")
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", errors="ignore")
            try:
                err_j = json.loads(body)
                raise RuntimeError(err_j.get("error") or f"HTTP {e.code}")
            except json.JSONDecodeError:
                raise RuntimeError(f"HTTP {e.code}: {body[:160]}")

    def _ensure_token(self) -> str:
        base = self.inp_url.text().strip().rstrip("/")
        uname = self.inp_user.text().strip()
        pw = self.inp_pass.text()
        self.db.set_setting("cloud_sync_url", base)
        self.db.set_setting("cloud_sync_user", uname)
        if pw:
            self.db.set_setting("cloud_sync_pass", pw)
        if not pw:
            cached = self.db.get_setting("cloud_sync_token", "")
            if cached:
                return cached
            raise ValueError("أدخل مفتاح Supabase السري (sb_secret_...) أو كلمة مرور السيرفر.")
        if not uname:
            raise ValueError("أدخل اسم مستخدم المدير.")
        res = self._api_request("/api/auth/login", "POST", {"username": uname, "password": pw})
        token = str(res.get("token") or "")
        if not token:
            raise RuntimeError("لم يتم استلام رمز دخول صالح من السيرفر.")
        self.db.set_setting("cloud_sync_token", token)
        return token

    def _delta_sync_cloud(self) -> None:
        try:
            token = self._ensure_token()
            full_payload = build_delta_payload(self.db)
            base_url = self.db.get_setting("cloud_sync_url", "").strip()
            if "supabase.co" in base_url:
                send_payload = full_payload
                changed_cnt = -1
            else:
                prev_hashes = _load_pushed_hashes(self.db)
                send_payload, _, changed_cnt = build_incremental_delta_payload(full_payload, prev_hashes)
            res = self._api_request("/api/sync/delta", "POST", send_payload, token=token)
            cnt = apply_delta_response(self.db, res)
            _save_pushed_hashes(self.db, compute_payload_record_hashes(build_delta_payload(self.db)))
            self.db.set_setting("cloud_sync_last_hash", "")
            self.db.set_setting("cloud_sync_remote_ts", "")
            self.did_pull = True
            mode_txt = "رفع شامل أول مرة" if changed_cnt < 0 else f"رفع المتغيّر فقط: {changed_cnt} سجل"
            self.lbl_status.setText(f"✅ تمت المزامنة الذكية بنجاح ({cnt} طلب · {mode_txt}).")
            self.lbl_status.setStyleSheet(
                "background:#ECFDF5; border:1px solid #A7F3D0; border-radius:8px; padding:10px; font-weight:700; color:#065F46;"
            )
        except Exception as e:
            if "401" in str(e) or "انتهت صلاحية الجلسة" in str(e):
                self.db.set_setting("cloud_sync_token", "")
            self.lbl_status.setText(f"❌ تعذرت المزامنة (البيانات محفوظة محلياً): {e}")
            self.lbl_status.setStyleSheet(
                "background:#FFF1F2; border:1px solid #FECDD3; border-radius:8px; padding:10px; font-weight:700; color:#9F1239;"
            )

    def _push_to_cloud(self) -> None:
        try:
            token = self._ensure_token()
            snap = build_delta_payload(self.db)
            res = self._api_request("/api/sync/import", "POST", snap, token=token)
            _save_pushed_hashes(self.db, compute_payload_record_hashes(snap))
            self.db.set_setting("cloud_sync_last_hash", "")
            self.db.set_setting("cloud_sync_remote_ts", "")
            self.lbl_status.setText(
                f"✅ تم الرفع الشامل: {res.get('ordersCount', len(snap['orders']))} طلب و {len(snap['productionStock'])} صنف مخزني بنجاح."
            )
            self.lbl_status.setStyleSheet(
                "background:#ECFDF5; border:1px solid #A7F3D0; border-radius:8px; padding:10px; font-weight:700; color:#065F46;"
            )
        except Exception as e:
            self.lbl_status.setText(f"❌ فشل الرفع: {e}")
            self.lbl_status.setStyleSheet(
                "background:#FFF1F2; border:1px solid #FECDD3; border-radius:8px; padding:10px; font-weight:700; color:#9F1239;"
            )

    def _pull_from_cloud(self) -> None:
        try:
            token = self._ensure_token()
            snap = self._api_request("/api/sync/export", "GET", token=token)
            imported_cnt = apply_delta_response(self.db, snap)
            _save_pushed_hashes(self.db, compute_payload_record_hashes(build_delta_payload(self.db)))
            self.db.set_setting("cloud_sync_last_hash", "")
            self.db.set_setting("cloud_sync_remote_ts", "")
            self.did_pull = True
            self.lbl_status.setText(f"✅ تم جلب وتحديث {imported_cnt} طلب بنجاح.")
            self.lbl_status.setStyleSheet(
                "background:#ECFDF5; border:1px solid #A7F3D0; border-radius:8px; padding:10px; font-weight:700; color:#065F46;"
            )
        except Exception as e:
            self.lbl_status.setText(f"❌ فشل الجلب: {e}")
            self.lbl_status.setStyleSheet(
                "background:#FFF1F2; border:1px solid #FECDD3; border-radius:8px; padding:10px; font-weight:700; color:#9F1239;"
            )


class OrderEditorDialog(QDialog):
    """نافذة مستقلة لتسجيل طلب جديد أو تعديل طلب محدد"""

    def __init__(
        self,
        db: LegacyDoorsDB,
        main_win: "MainWindow",
        edit_row: Optional[tuple] = None,
    ) -> None:
        super().__init__(main_win)
        self.db = db
        self.main_win = main_win
        self.edit_row = edit_row
        self.fields: dict[str, QWidget] = {}
        self.combos: dict[str, QComboBox] = {}
        self.current_image_path = ""
        self._last_auto_image_path = ""
        self.doors_received = 0
        self.jargouba_received = 0
        self.kafarat_received = 0
        self._suppress_wh_hooks = False
        self.saved_order_no: Optional[str] = None

        self.setWindowTitle("تعديل الطلب" if edit_row else "تسجيل طلب جديد")
        self.resize(920, 820)
        self.setMinimumSize(780, 640)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        self.setStyleSheet(MODERN_QSS)

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        f_head = QFrame()
        f_head.setObjectName("FormHeader")
        fh = QHBoxLayout(f_head)
        fh.setContentsMargins(16, 10, 16, 10)
        self.form_title_lbl = QLabel("تسجيل طلب جديد")
        self.form_title_lbl.setStyleSheet("font-size: 16px; font-weight: 700; color: #0F172A;")
        fh.addWidget(self.form_title_lbl)
        fh.addStretch(1)
        self.btn_clear = QPushButton("تفريغ / طلب جديد")
        self.btn_clear.clicked.connect(self.clear_form)
        fh.addWidget(self.btn_clear)
        outer.addWidget(f_head)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        body = QWidget()
        bl = QVBoxLayout(body)
        bl.setContentsMargins(16, 14, 16, 14)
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
        s2_hdr = QHBoxLayout()
        s2 = QLabel("02. المواصفات والكميات والتسعير ($)")
        s2.setObjectName("SectionTitle")
        s2_hdr.addWidget(s2)
        s2_hdr.addStretch(1)
        s2_hdr.addWidget(QLabel("القطع المشمولة:"))
        self.chk_doors = QCheckBox("أبواب")
        self.chk_doors.setChecked(True)
        self.chk_doors.toggled.connect(self._toggle_item)
        s2_hdr.addWidget(self.chk_doors)
        self.chk_jargouba = QCheckBox("جرجوبة")
        self.chk_jargouba.setChecked(True)
        self.chk_jargouba.toggled.connect(self._toggle_item)
        s2_hdr.addWidget(self.chk_jargouba)
        self.chk_kafarat = QCheckBox("كفرات")
        self.chk_kafarat.setChecked(True)
        self.chk_kafarat.toggled.connect(self._toggle_item)
        s2_hdr.addWidget(self.chk_kafarat)
        bl.addLayout(s2_hdr)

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

        self.lbl_jar_row_title = QLabel("الجراجيب")
        self.lbl_kaf_row_title = QLabel("الكفرات")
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
                row_lbl = self.lbl_jar_row_title if k_cnt == "jargouba_count" else self.lbl_kaf_row_title
                row_lbl.setText(title)
                row_lbl.setStyleSheet("font-size: 14px; font-weight: 700; color: #0F172A;")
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
        lock_row_w = QHBoxLayout()
        lock_row_w.setSpacing(6)
        lock_row_w.addWidget(self.fields["lock_type"], 1)
        self.lbl_lock_thumb = QLabel("")
        self.lbl_lock_thumb.setFixedSize(34, 34)
        self.lbl_lock_thumb.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_lock_thumb.setStyleSheet("background:#F8FAFC; border:1px solid #CBD5E1; border-radius:6px; font-size:10px; color:#64748B;")
        self.lbl_lock_qty_badge = QLabel("")
        self.lbl_lock_qty_badge.setStyleSheet("background:#F1F5F9; border:1px solid #CBD5E1; border-radius:6px; padding:4px 8px; font-size:11.5px; font-weight:700; color:#334155;")
        lock_row_w.addWidget(self.lbl_lock_thumb)
        lock_row_w.addWidget(self.lbl_lock_qty_badge)
        g2d.addLayout(lock_row_w, 3, 0, 1, 2)
        g2d.addWidget(self._fl("المالية"), 2, 2)
        g2d.addWidget(self.fields["maliya"], 3, 2)
        bl.addLayout(g2d)

        def _update_lock_preview(txt: str) -> None:
            rec = self.db.find_lock_type_by_name(txt)
            if not rec or str(rec[1] or "").strip() == "بدون":
                self.lbl_lock_thumb.clear()
                self.lbl_lock_thumb.setText("—")
                self.lbl_lock_qty_badge.setText("بدون كيلون" if str(txt or "").strip() == "بدون" else "غير مسجل بالمخزن")
                self.lbl_lock_qty_badge.setStyleSheet("background:#F1F5F9; border:1px solid #CBD5E1; border-radius:6px; padding:4px 8px; font-size:11.5px; font-weight:700; color:#64748B;")
                return
            _lid, _nm, l_qty, l_min, l_img, _nt, _su, _up = rec
            pix = QPixmap()
            s_img = str(l_img or "").strip()
            if s_img.startswith("data:image/") and "," in s_img:
                try:
                    pix.loadFromData(base64.b64decode(s_img.split(",", 1)[1]))
                except Exception:
                    pass
            elif s_img and os.path.exists(s_img):
                pix.load(s_img)
            if not pix.isNull():
                self.lbl_lock_thumb.setPixmap(pix.scaled(30, 30, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
                self.lbl_lock_thumb.setText("")
            else:
                self.lbl_lock_thumb.clear()
                self.lbl_lock_thumb.setText("🔑")
            qf = _to_float(l_qty)
            mf = _to_float(l_min)
            if mf > 0 and qf <= mf:
                self.lbl_lock_qty_badge.setText(f"متوفر: {qf:g} ⚠️")
                self.lbl_lock_qty_badge.setStyleSheet("background:#FEF3C7; border:1px solid #F59E0B; border-radius:6px; padding:4px 8px; font-size:11.5px; font-weight:700; color:#92400E;")
            else:
                self.lbl_lock_qty_badge.setText(f"متوفر: {qf:g}")
                self.lbl_lock_qty_badge.setStyleSheet("background:#ECFDF5; border:1px solid #6EE7B7; border-radius:6px; padding:4px 8px; font-size:11.5px; font-weight:700; color:#065F46;")

        self.combos["lock_type"].currentTextChanged.connect(_update_lock_preview)
        QTimer.singleShot(0, lambda: _update_lock_preview(self.combos["lock_type"].currentText()))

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
        self.fin_section_box = QFrame()
        fin_v = QVBoxLayout(self.fin_section_box)
        fin_v.setContentsMargins(0, 0, 0, 0)
        fin_v.setSpacing(8)

        s3_row = QHBoxLayout()
        s3 = QLabel("03. المالية والدفعات")
        s3.setObjectName("SectionTitle")
        self.btn_payments = QPushButton("تسليم دفعات")
        self.btn_payments.clicked.connect(self._open_current_payments)
        s3_row.addWidget(s3)
        s3_row.addStretch(1)
        s3_row.addWidget(self.btn_payments)
        fin_v.addLayout(s3_row)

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
        fin_v.addLayout(g3)

        self.lbl_pay_logs_hint = QLabel("")
        self.lbl_pay_logs_hint.setStyleSheet("font-size: 12px; color: #047857; font-weight: 600;")
        self.lbl_pay_logs_hint.setVisible(False)
        fin_v.addWidget(self.lbl_pay_logs_hint)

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

        for idx, (cap, w) in enumerate([
            ("المبلغ الكلي ($)", self.out_total_usd),
            ("العربون ($)", self.out_paid_usd),
            ("الباقي ($)", self.out_rem_usd),
        ]):
            t = QLabel(cap)
            t.setObjectName("StatLabel")
            sb.addWidget(t, 0, idx)
            sb.addWidget(w, 1, idx)
        fin_v.addWidget(sum_box)
        fin_v.addWidget(self._divider())
        bl.addWidget(self.fin_section_box)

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
        ff.setContentsMargins(16, 10, 16, 10)
        ff.setSpacing(8)

        self.btn_save = QPushButton("حفظ الطلب الجديد")
        self.btn_save.setObjectName("PrimaryBtn")
        self.btn_save.clicked.connect(self.save)

        self.btn_update = QPushButton("حفظ التعديلات")
        self.btn_update.setObjectName("UpdateBtn")
        self.btn_update.clicked.connect(self.update_order)

        self.btn_delete = QPushButton("حذف الطلب")
        self.btn_delete.setObjectName("DeleteBtn")
        self.btn_delete.clicked.connect(self.delete_order)

        self.btn_close = QPushButton("إغلاق")
        self.btn_close.clicked.connect(self.reject)

        ff.addWidget(self.btn_save)
        ff.addWidget(self.btn_update)
        ff.addStretch(1)
        ff.addWidget(self.btn_delete)
        ff.addWidget(self.btn_close)
        outer.addWidget(f_foot)

        self._apply_permissions()
        if edit_row is not None:
            self.fill_fields(edit_row)
        else:
            self.clear_form()

    def _apply_permissions(self) -> None:
        can_edit = self.main_win.has_perm("orders_edit")
        can_del = self.main_win.has_perm("orders_delete")
        can_fin = self.main_win.has_perm("finance_view")
        is_edit = self.edit_row is not None

        self.btn_save.setVisible(can_edit and not is_edit)
        self.btn_update.setVisible(can_edit and is_edit)
        self.btn_clear.setVisible(can_edit)
        self.btn_delete.setVisible(can_del and is_edit)

        self.fin_section_box.setVisible(can_fin)
        self.btn_payments.setVisible(self.main_win.has_perm("payments") and can_fin)
        self.btn_siraj_form.setVisible(self.main_win.has_perm("siraj"))
        for pk in ("price", "jargouba_price", "kafarat_price", "maliya_price"):
            w = self.fields.get(pk)
            if w is not None:
                w.setVisible(can_fin)
        for lbl_s in (self.lbl_doors_sub, self.lbl_jar_sub, self.lbl_kaf_sub, self.lbl_mal_sub):
            lbl_s.setVisible(can_fin)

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
        cb_mod = self.combos.get("model")
        if cb_mod:
            cur_m = cb_mod.currentText()
            opts = []
            for v in self.db.get_cnc_model_names_for_bracket(bracket):
                vs = str(v or "").strip()
                if vs and vs not in opts:
                    opts.append(vs)
            for v in self.db.get_face_models_for_bracket(bracket):
                vs = str(v or "").strip()
                if vs and vs not in opts:
                    opts.append(vs)
            cb_mod.blockSignals(True)
            cb_mod.clear()
            cb_mod.addItems(opts)
            cb_mod.setCurrentText(cur_m)
            cb_mod.blockSignals(False)

        cb_col = self.combos.get("color")
        if cb_col:
            cur_c = cb_col.currentText()
            opts_c = [v for v in self.db.get_veneer_color_options() if v]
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
            self._sync_warehouse_dropdowns()
            model = self._get("model").strip()
            bracket = door_size_bracket(self._get("measure"))
            if model:
                cnc_found = self.db.find_cnc_model(model, bracket)
                if cnc_found and cnc_found[2]:
                    self._set("color", cnc_found[2])
                elif not self.db.is_cnc_order_model(model):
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
        cnc = self.db.is_cnc_order_model(model)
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

        jar_inc, jar_as_set, cov_inc, cov_as_set = self._trim_flags(
            has_d,
            _to_int(self._get("jargouba_count")),
            _to_int(self._get("kafarat_count")),
        )
        if hasattr(self, "lbl_jar_row_title"):
            self.lbl_jar_row_title.setText(
                "الجراجيب (طقم: 2 قائم + رأس)" if jar_as_set else "الجراجيب (قطعة منفردة)"
            )
        if hasattr(self, "lbl_kaf_row_title"):
            self.lbl_kaf_row_title.setText(
                "الكفرات (طقم: 4 قوائم + 2 رأس قصيرة)" if cov_as_set else "الكفرات (قطعة منفردة)"
            )

        existing_ono = self._get("order_no").strip() if self.edit_row else ""
        check = self.db.check_order_stock_availability(
            model=model,
            measure=measure,
            color=color,
            doors_count=dn,
            has_doors=has_d,
            jarjooba_included=jar_inc,
            jarjooba_count=_to_int(self._get("jargouba_count")),
            jarjooba_length=self._get("jargouba_length"),
            covers_included=cov_inc,
            covers_count=_to_int(self._get("kafarat_count")),
            covers_length=self._get("kafarat_length"),
            jarjooba_as_set=jar_as_set,
            covers_as_set=cov_as_set,
            existing_order_no=existing_ono,
        )
        plan = check["plan"]
        if plan["lines"]:
            parts = []
            for ln in plan["lines"]:
                st = ln.get("status", "ok")
                if st == "missing":
                    st_txt = "غير موجود بالمخزن ❌"
                elif st == "shortage":
                    st_txt = f"متوفر {ln['available']:g} | نقص {ln['qty'] - ln['available']:g} ❌"
                elif st == "critical":
                    st_txt = f"متوفر {ln['available']:g} | متبقي {ln['after']:g} (حرج ⚠️)"
                else:
                    st_txt = f"متوفر {ln['available']:g} | متبقي {ln['after']:g} ✅"
                parts.append(f"• {ln['item_name']} [{ln['detail']}]: مطلوب {ln['qty']:g} {ln['unit']} — {st_txt}")
            self.lbl_wh_preview.setText("مراجعة خصم المخزن قبل الحفظ:\n" + "\n".join(parts))
            if check["missing_items"] or check["shortages"]:
                self.lbl_wh_preview.setStyleSheet(
                    "background:#FEF2F2; border:1px solid #FECACA; border-radius:6px; padding:7px 10px; color:#991B1B; font-size:12px; font-weight:600;"
                )
            elif check["critical"]:
                self.lbl_wh_preview.setStyleSheet(
                    "background:#FFFBEB; border:1px solid #FDE68A; border-radius:6px; padding:7px 10px; color:#92400E; font-size:12px; font-weight:600;"
                )
            else:
                self.lbl_wh_preview.setStyleSheet(
                    "background:#F0FDF4; border:1px solid #BBF7D0; border-radius:6px; padding:7px 10px; color:#166534; font-size:12px; font-weight:600;"
                )
        else:
            self.lbl_wh_preview.setText("الخصم المتوقع من المخزن عند الحفظ: لا توجد مواد محسوبة بعد (أدخل عدد الأبواب أو طول وعدد الجرجوب/الكفرات).")
            self.lbl_wh_preview.setStyleSheet(
                "background:#F8FAFC; border:1px solid #CBD5E1; border-radius:6px; padding:7px 10px; color:#334155; font-size:12px;"
            )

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
                paid_iqd = 0.0
                rate = 1.0
            else:
                paid_usd = paid_in / rate
                paid_iqd = paid_in

            rem_usd = max(0.0, tot_usd - paid_usd)
            rem_iqd = 0.0

            self.lbl_doors_sub.setText(f"${d_sub:,.2f}")
            self.lbl_jar_sub.setText(f"${j_sub:,.2f}")
            self.lbl_kaf_sub.setText(f"${k_sub:,.2f}")
            self.lbl_mal_sub.setText(f"${m_sub:,.2f}")

            self.out_total_usd.setText(f"{tot_usd:,.2f}")
            self.out_paid_usd.setText(f"{paid_usd:,.2f}")
            self.out_rem_usd.setText(f"{rem_usd:,.2f}")
            self.update_status_badge()
            return tot_usd, paid_iqd, paid_usd, rem_usd, rem_iqd, rate
        except Exception:
            return 0.0, 0.0, 0.0, 0.0, 0.0, 1500.0

    def calc(self) -> None:
        self.calc_total()
        rate_txt = self._get("exchange_rate").strip()
        if rate_txt:
            self.db.set_setting("exchange_rate", rate_txt)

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
        if not ono or not self.main_win._fetch_order_row(ono):
            QMessageBox.warning(self, "تنبيه", "يرجى حفظ الطلب أولاً لفتح سجل الدفعات.")
            return
        self.main_win.open_payments_for_order(ono)
        updated = self.main_win._fetch_order_row(ono)
        if updated:
            self.fill_fields(updated)

    def _open_current_siraj(self) -> None:
        ono = self._get("order_no").strip()
        if not ono or not self.main_win._fetch_order_row(ono):
            QMessageBox.warning(self, "تنبيه", "يرجى حفظ الطلب أولاً لتحديث حالة السراج.")
            return
        self.main_win.open_siraj_for_order(ono)
        updated = self.main_win._fetch_order_row(ono)
        if updated:
            self.fill_fields(updated)

    def fill_fields(self, row: tuple) -> None:
        self.edit_row = row
        row_list = list(row) + [""] * (len(DB_KEYS) - len(row))
        d = dict(zip(DB_KEYS, row_list))
        self.form_title_lbl.setText(f"تعديل الطلب #{d['order_no']} · {d['customer']}")
        self.setWindowTitle(f"تعديل الطلب #{d['order_no']} · {d['customer']}")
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
        self._apply_permissions()
        self._refresh_warehouse_preview()

    def clear_form(self) -> None:
        self.edit_row = None
        self.form_title_lbl.setText("تسجيل طلب جديد")
        self.setWindowTitle("تسجيل طلب جديد")
        try:
            self.fields["order_no"].setReadOnly(False)
        except Exception:
            pass
        self._suppress_wh_hooks = True
        try:
            for k in self.fields:
                self._set(k, "")
            # اقتراح رقم طلب تلقائي أكبر من أعلى رقم حالي
            next_num = 1
            for (ono_raw,) in self.db.cur.execute("SELECT order_no FROM orders").fetchall():
                s = str(ono_raw or "").strip()
                if s.isdigit():
                    next_num = max(next_num, int(s) + 1)
            self._set("order_no", str(next_num))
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
        self._apply_permissions()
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

    def _trim_flags(self, has_d: bool, j_cnt: int, k_cnt: int) -> tuple[bool, bool, bool, bool]:
        jar_as_set = bool(has_d and self.chk_jargouba.isChecked() and self.chk_jar_with_doors.isChecked())
        jar_inc = bool(self.chk_jargouba.isChecked() and (jar_as_set or j_cnt > 0))
        cov_as_set = bool(has_d and self.chk_kafarat.isChecked() and self.chk_kaf_with_doors.isChecked())
        cov_inc = bool(self.chk_kafarat.isChecked() and (cov_as_set or k_cnt > 0))
        return jar_inc, jar_as_set, cov_inc, cov_as_set

    def _validate_pre_save_stock(self, v: dict[str, str], existing_order_no: str = "") -> bool:
        has_d = self.chk_doors.isChecked()
        dn = _to_int(v["doors_count"])
        jn = _to_int(v["jargouba_count"])
        kn = _to_int(v["kafarat_count"])
        jar_inc, jar_as_set, cov_inc, cov_as_set = self._trim_flags(has_d, jn, kn)

        if jar_inc and not jar_as_set and jn > 0 and parse_length_cm(v["jargouba_length"]) <= 0:
            QMessageBox.warning(self, "تنبيه", "أدخل طول الجرجوبة (سم) لحساب استهلاك القشرة للقطع المنفردة قبل حفظ الفاتورة.")
            return False
        if cov_inc and not cov_as_set and kn > 0 and parse_length_cm(v["kafarat_length"]) <= 0:
            QMessageBox.warning(self, "تنبيه", "أدخل طول الكفرات (سم) لحساب استهلاك القشرة للقطع المنفردة قبل حفظ الفاتورة.")
            return False

        check = self.db.check_order_stock_availability(
            model=v["model"],
            measure=v["measure"],
            color=v["color"],
            doors_count=dn,
            has_doors=has_d,
            jarjooba_included=jar_inc,
            jarjooba_count=jn,
            jarjooba_length=v["jargouba_length"],
            covers_included=cov_inc,
            covers_count=kn,
            covers_length=v["kafarat_length"],
            jarjooba_as_set=jar_as_set,
            covers_as_set=cov_as_set,
            existing_order_no=existing_order_no,
        )
        plan = check["plan"]
        needs_edge = any(ln.get("item_kind") == "edge_band" for ln in plan["lines"])
        if needs_edge and not plan.get("edge_band_linked"):
            QMessageBox.warning(
                self,
                "ربط الشريط إجباري",
                f"القشرة «{v['color'].strip()}» غير مربوطة بشريط حافة في المخزن.\n"
                "اربط الشريط من بطاقة القشرة في المخزن أولاً قبل حفظ الفاتورة.",
            )
            return False

        if check["missing_items"] or check["shortages"]:
            lines_err: list[str] = ["لا يمكن حفظ الفاتورة بسبب نقص في رصيد المخزن:\n"]
            for m in check["missing_items"]:
                lines_err.append(f"• {m['item_name']}: غير موجود في المخزن (مطلوب {m['required']:g} {m['unit']})")
            for s in check["shortages"]:
                lines_err.append(
                    f"• {s['item_name']}: مطلوب {s['required']:g} {s['unit']} | متوفر {s['available']:g} | نقص {s['shortage']:g}"
                )
            QMessageBox.warning(self, "إيقاف الحفظ — رصيد غير كافٍ", "\n".join(lines_err))
            return False

        if check["critical"]:
            lines_warn = ["⚠️ تحذير: المواد التالية ستصل إلى الحد الحرج بعد حفظ الفاتورة:\n"]
            for c in check["critical"]:
                lines_warn.append(
                    f"• {c['item_name']}: المتبقي بعد الطلب {c['after']:g} {c['unit']} (الحد الحرج {c['min_alert']:g})"
                )
            lines_warn.append("\nهل تريد متابعة الحفظ؟")
            ans = QMessageBox.question(
                self,
                "تحذير مخزن حرج",
                "\n".join(lines_warn),
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes,
            )
            if ans != QMessageBox.StandardButton.Yes:
                return False
        return True

    def _sync_order_wh(self, v: dict[str, str]) -> list[tuple[str, float, str, float]]:
        has_d = self.chk_doors.isChecked()
        jn = _to_int(v["jargouba_count"])
        kn = _to_int(v["kafarat_count"])
        jar_inc, jar_as_set, cov_inc, cov_as_set = self._trim_flags(has_d, jn, kn)
        return self.db.sync_order_warehouse_deduction(
            order_no=v["order_no"].strip(),
            model=v["model"],
            measure=v["measure"],
            color=v["color"],
            doors_count=_to_int(v["doors_count"]),
            order_date=v["order_date"],
            has_doors=has_d,
            jarjooba_included=jar_inc,
            jarjooba_count=jn,
            jarjooba_length=v["jargouba_length"],
            covers_included=cov_inc,
            covers_count=kn,
            covers_length=v["kafarat_length"],
            jarjooba_as_set=jar_as_set,
            covers_as_set=cov_as_set,
        )

    def choose_image(self) -> None:
        p, _ = QFileDialog.getOpenFileName(
            self, "اختر صورة الباب", "", "صور (*.jpg *.jpeg *.png *.bmp *.webp);;كل الملفات (*.*)"
        )
        if p:
            self._last_auto_image_path = ""
            try:
                compressed = compress_image_to_local_jpeg(p, IMAGES_DIR, prefix="door", max_dim=800, max_bytes=80 * 1024)
                self._set_image_preview(compressed)
            except Exception:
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

    def save(self) -> None:
        v = self._collect_vals()
        v["order_date"] = parse_excel_date(v.get("order_date")) or str(date.today())
        v["delivery_date"] = parse_excel_date(v.get("delivery_date"))
        v["mfg_date"] = parse_excel_date(v.get("mfg_date"))
 
        try:
            validate_all_deliveries(v)
        except ValueError as e:
            QMessageBox.warning(self, "تنبيه", str(e))
            return
        if not v["order_no"].strip() or not v["customer"].strip():
            QMessageBox.warning(self, "تنبيه", "رقم الطلب واسم العميل مطلوبين")
            return
        color_val = v["color"].strip()
        if not color_val:
            QMessageBox.warning(self, "تنبيه", "القشرة (اللون) إجبارية! اختر قشرة موجودة في المخزن قبل حفظ الفاتورة.")
            return
        if not self.db.find_veneer_item_by_color(color_val):
            QMessageBox.warning(
                self,
                "تنبيه",
                f"القشرة «{color_val}» غير موجودة في المخزن كنوع قشرة (veneer). اختر قشرة من القائمة قبل الحفظ.",
            )
            return
        if not self._validate_pre_save_stock(v, existing_order_no=""):
            return
        if v["paid_currency"].strip() != "$" and _to_float(v["paid"]) > 0 and _to_float(v["exchange_rate"]) <= 0:
            QMessageBox.warning(self, "تنبيه", "أدخل سعر الصرف لتحويل العربون من الدينار إلى الدولار.")
            return
        try:
            tot_usd, paid_iqd, paid_usd, rem_usd, rem_iqd, rate = self.calc_total()
            price = _to_float(v["price"])
            mc_val = "0" if v["maliya"].strip() == "لا" else v["maliya_count"]
            mp_val = 0.0 if v["maliya"].strip() == "لا" else _to_float(v["maliya_price"])

            ono_saved = v["order_no"].strip()
            self.db.cur.execute(
                "INSERT INTO orders (order_no,customer,phone,governorate,doors_count,measure,model,color,"
                "jargouba_length,jargouba_count,kafarat_length,kafarat_count,jargouba_width,lock_type,"
                "maliya,maliya_count,maliya_price,price,paid,paid_currency,exchange_rate,mfg_date,"
                "delivery_date,receiver,other_details,remaining,image_path,order_date,doors_received,"
                "jargouba_received,kafarat_received,jargouba_price,kafarat_price,updated_at) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (
                    ono_saved, v["customer"].strip(), v["phone"], v["governorate"],
                    v["doors_count"], v["measure"], v["model"], v["color"],
                    v["jargouba_length"], v["jargouba_count"], v["kafarat_length"], v["kafarat_count"],
                    v["jargouba_width"], v["lock_type"], v["maliya"], mc_val, mp_val, price,
                    _to_float(v["paid"]), v["paid_currency"], rate, v["mfg_date"], v["delivery_date"],
                    v["receiver"], v["other_details"], rem_usd, v["image_path"], v["order_date"],
                    v["doors_received"], v["jargouba_received"], v["kafarat_received"],
                    _to_float(v["jargouba_price"]), _to_float(v["kafarat_price"]), now_iso_utc(),
                ),
            )
            self.db.clear_tombstone("orders", ono_saved)
            self.db.conn.commit()
            try:
                self.db.sync_deposit(ono_saved, _to_float(v["paid"]), v["paid_currency"], rate, v["order_date"])
            except Exception as e:
                print(f"[order] sync_deposit failed for {ono_saved}: {e}")
            crit = self._sync_order_wh(v)
            missing_wh = list(getattr(self.db, "last_missing_warehouse_items", []) or [])
            self.saved_order_no = ono_saved
            self.main_win.refresh_warehouse_badge()
            msg = "تم حفظ الطلب وطرح مواده من المخزن بنجاح."
            if missing_wh:
                msg += "\n\n⚠️ مواد غير معرفة في المخزن (لم يتم إنشاؤها تلقائياً ولم تُخصم):\n" + "\n".join(f"• {m}" for m in missing_wh)
            if crit:
                crit_lines = "\n".join(
                    f"• {nm}: المتبقي {rem:g} {u} (الحد الحرج {ma:g})" for nm, rem, u, ma in crit
                )
                msg += f"\n\n⚠️ تنبيه مخزن حرج:\n{crit_lines}"
            if missing_wh or crit:
                QMessageBox.warning(self, "تم الحفظ · تنبيه مخزن", msg)
            else:
                QMessageBox.information(self, "تم", msg)
            self.main_win.refresh(select_order_no=ono_saved)
            self.main_win._schedule_auto_sync()
            self.accept()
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
        color_val = v["color"].strip()
        if not color_val:
            QMessageBox.warning(self, "تنبيه", "القشرة (اللون) إجبارية! اختر قشرة موجودة في المخزن قبل حفظ الفاتورة.")
            return
        if not self.db.find_veneer_item_by_color(color_val):
            QMessageBox.warning(
                self,
                "تنبيه",
                f"القشرة «{color_val}» غير موجودة في المخزن كنوع قشرة (veneer). اختر قشرة من القائمة قبل الحفظ.",
            )
            return
        if not self._validate_pre_save_stock(v, existing_order_no=v["order_no"].strip()):
            return
        if v["paid_currency"].strip() != "$" and _to_float(v["paid"]) > 0 and _to_float(v["exchange_rate"]) <= 0:
            QMessageBox.warning(self, "تنبيه", "أدخل سعر الصرف لتحويل العربون من الدينار إلى الدولار.")
            return
        v["order_date"] = parse_excel_date(v.get("order_date")) or str(date.today())
        v["delivery_date"] = parse_excel_date(v.get("delivery_date"))
        v["mfg_date"] = parse_excel_date(v.get("mfg_date"))
        tot_usd, paid_iqd, paid_usd, rem_usd, rem_iqd, rate = self.calc_total()
        price = _to_float(v["price"])
        mc_val = "0" if v["maliya"].strip() == "لا" else v["maliya_count"]
        mp_val = 0.0 if v["maliya"].strip() == "لا" else _to_float(v["maliya_price"])
        ono_upd = v["order_no"].strip()

        self.db.cur.execute(
            "UPDATE orders SET customer=?,phone=?,governorate=?,doors_count=?,measure=?,model=?,color=?,"
            "jargouba_length=?,jargouba_count=?,kafarat_length=?,kafarat_count=?,jargouba_width=?,lock_type=?,"
            "maliya=?,maliya_count=?,maliya_price=?,price=?,paid=?,paid_currency=?,exchange_rate=?,"
            "mfg_date=?,delivery_date=?,receiver=?,other_details=?,remaining=?,image_path=?,order_date=?,"
            "doors_received=?,jargouba_received=?,kafarat_received=?,jargouba_price=?,kafarat_price=?,updated_at=? "
            "WHERE order_no=?",
            (
                v["customer"].strip(), v["phone"], v["governorate"], v["doors_count"],
                v["measure"], v["model"], v["color"], v["jargouba_length"], v["jargouba_count"],
                v["kafarat_length"], v["kafarat_count"], v["jargouba_width"], v["lock_type"],
                v["maliya"], mc_val, mp_val, price, _to_float(v["paid"]), v["paid_currency"], rate,
                v["mfg_date"], v["delivery_date"], v["receiver"], v["other_details"], rem_usd,
                v["image_path"], v["order_date"], v["doors_received"], v["jargouba_received"],
                v["kafarat_received"], _to_float(v["jargouba_price"]), _to_float(v["kafarat_price"]),
                now_iso_utc(), ono_upd,
            ),
        )
        self.db.clear_tombstone("orders", ono_upd)
        self.db.conn.commit()
        try:
            self.db.sync_deposit(ono_upd, _to_float(v["paid"]), v["paid_currency"], rate, v["order_date"])
        except Exception as e:
            print(f"[order] sync_deposit failed for {ono_upd}: {e}")
        crit = self._sync_order_wh(v)
        missing_wh = list(getattr(self.db, "last_missing_warehouse_items", []) or [])
        self.saved_order_no = ono_upd
        self.main_win.refresh_warehouse_badge()
        msg_u = "تم التحديث وتحديث خصم المخزن."
        if missing_wh:
            msg_u += "\n\n⚠️ مواد غير معرفة في المخزن (لم يتم إنشاؤها تلقائياً ولم تُخصم):\n" + "\n".join(f"• {m}" for m in missing_wh)
        if crit:
            crit_lines = "\n".join(
                f"• {nm}: المتبقي {rem:g} {u} (الحد الحرج {ma:g})" for nm, rem, u, ma in crit
            )
            msg_u += f"\n\n⚠️ مواد وصلت للحد الحرج:\n{crit_lines}"
        if missing_wh or crit:
            QMessageBox.warning(self, "تم التحديث · تنبيه مخزن", msg_u)
        else:
            QMessageBox.information(self, "تم", msg_u)
        self.main_win.refresh(select_order_no=ono_upd)
        self.main_win._schedule_auto_sync()
        self.accept()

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
            for ps_r in self.db.cur.execute("SELECT id, COALESCE(sync_uid,'') FROM production_stock WHERE source_order_no=?", (no,)).fetchall():
                self.db.record_tombstone("productionStock", str(ps_r[1] or "").strip() or f"ps-{ps_r[0]}")
            self.db.record_tombstone("orders", no)
            self.db.cur.execute("DELETE FROM production_stock WHERE source_order_no=?", (no,))
            self.db.cur.execute("DELETE FROM payment_logs WHERE order_no=?", (no,))
            self.db.cur.execute("DELETE FROM delivery_logs WHERE order_no=?", (no,))
            self.db.cur.execute("DELETE FROM production_logs WHERE order_no=?", (no,))
            self.db.cur.execute("DELETE FROM orders WHERE order_no=?", (no,))
            self.db.conn.commit()
            self.main_win.refresh_warehouse_badge()
            self.main_win.refresh()
            self.main_win._schedule_auto_sync()
            self.accept()


ORDERS_TABLE_COLUMNS: list[tuple[str, str, int, bool]] = [
    # (key, header_label, default_width, locked_visible)
    ("order_no", "رقم الطلب", 76, True),
    ("customer", "العميل\nوالمحافظة", 180, False),
    ("phone", "رقم الهاتف", 112, False),
    ("specs", "المواصفات\n(قياس · موديل · لون)", 170, False),
    # Stage group 1: الطلب
    ("req_doors", "الطلب\nأبواب", 58, False),
    ("req_jarjooba", "الطلب\nجراجيب", 60, False),
    ("req_covers", "الطلب\nكفرات", 58, False),
    # Stage group 2: التصنيع
    ("prod_doors", "التصنيع\nأبواب", 58, False),
    ("prod_jarjooba", "التصنيع\nجراجيب", 60, False),
    ("prod_covers", "التصنيع\nكفرات", 58, False),
    # Stage group 3: التسليم
    ("deliv_doors", "التسليم\nأبواب", 58, False),
    ("deliv_jarjooba", "التسليم\nجراجيب", 60, False),
    ("deliv_covers", "التسليم\nكفرات", 58, False),
    ("dates", "التواريخ\nالطلب ← التسليم", 118, False),
    ("status", "الحالة\nوالسراج", 148, False),
    ("remaining", "المتبقي ($)", 102, False),
]

ORDERS_STATUS_COL_IDX = 14
ORDERS_REM_COL_IDX = 15

ORDERS_COL_GROUP_STYLE: dict[str, tuple[str, str, str, str]] = {
    # col_key -> (header_bg, header_fg, header_border_bottom, cell_tint)
    "req_doors": ("#EFF6FF", "#1E40AF", "#93C5FD", "#F8FBFF"),
    "req_jarjooba": ("#EFF6FF", "#1E40AF", "#93C5FD", "#F8FBFF"),
    "req_covers": ("#EFF6FF", "#1E40AF", "#93C5FD", "#F8FBFF"),
    "prod_doors": ("#FFFBEB", "#92400E", "#FCD34D", "#FFFCF2"),
    "prod_jarjooba": ("#FFFBEB", "#92400E", "#FCD34D", "#FFFCF2"),
    "prod_covers": ("#FFFBEB", "#92400E", "#FCD34D", "#FFFCF2"),
    "deliv_doors": ("#ECFDF5", "#065F46", "#6EE7B7", "#F4FDF8"),
    "deliv_jarjooba": ("#ECFDF5", "#065F46", "#6EE7B7", "#F4FDF8"),
    "deliv_covers": ("#ECFDF5", "#065F46", "#6EE7B7", "#F4FDF8"),
}

ORDERS_GROUP_DIVIDER_KEYS = {"req_doors", "prod_doors", "deliv_doors"}


def _local_avatar_path(username: str) -> Path:
    safe = re.sub(r"[^a-zA-Z0-9_-]", "_", str(username or "user").strip().lower()) or "user"
    folder = BASE_DIR / "local_avatars"
    folder.mkdir(parents=True, exist_ok=True)
    return folder / f"{safe}.png"


def _make_circular_pixmap(pix: QPixmap, size: int) -> QPixmap:
    out = QPixmap(size, size)
    out.fill(Qt.GlobalColor.transparent)
    p = QPainter(out)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    from PyQt6.QtGui import QPainterPath
    path = QPainterPath()
    path.addEllipse(0.0, 0.0, float(size), float(size))
    p.setClipPath(path)
    scaled = pix.scaled(size, size, Qt.AspectRatioMode.KeepAspectRatioByExpanding, Qt.TransformationMode.SmoothTransformation)
    x_off = (size - scaled.width()) // 2
    y_off = (size - scaled.height()) // 2
    p.drawPixmap(x_off, y_off, scaled)
    p.end()
    return out


def _load_local_avatar_pixmap(username: str, display_name: str, size: int = 34) -> QPixmap:
    p_file = _local_avatar_path(username)
    if p_file.exists():
        pix = QPixmap(str(p_file))
        if not pix.isNull():
            return _make_circular_pixmap(pix, size)
    out = QPixmap(size, size)
    out.fill(Qt.GlobalColor.transparent)
    p = QPainter(out)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor("#0F766E"))
    p.drawEllipse(0, 0, size, size)
    initial = (str(display_name or username or "م").strip()[:1] or "م").upper()
    f = p.font()
    f.setBold(True)
    f.setPixelSize(max(12, int(size * 0.45)))
    p.setFont(f)
    p.setPen(QColor("#FFFFFF"))
    p.drawText(QRect(0, 0, size, size), Qt.AlignmentFlag.AlignCenter, initial)
    p.end()
    return out


class _AvatarBadgeButton(QPushButton):
    """Circular local user avatar with compact display name underneath."""

    def __init__(self, parent=None) -> None:
        super().__init__("", parent)
        self._pix = QPixmap()
        self._name = ""
        self._hovered = False
        self.setFixedSize(82, 52)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setStyleSheet("background:transparent; border:none;")

    def set_user(self, username: str, display_name: str) -> None:
        self._name = str(display_name or username or "").strip()
        self._pix = _load_local_avatar_pixmap(username, self._name, 30)
        self.update()

    def enterEvent(self, event) -> None:
        self._hovered = True
        self.update()
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._hovered = False
        self.update()
        super().leaveEvent(event)

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        if self._hovered:
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor("#F1F5F9"))
            painter.drawRoundedRect(self.rect().adjusted(2, 2, -2, -2), 8, 8)
        cx = (self.width() - 30) // 2
        if not self._pix.isNull():
            painter.drawPixmap(cx, 3, self._pix)
        painter.setPen(QColor("#0F172A"))
        f = painter.font()
        f.setBold(True)
        f.setPixelSize(11)
        painter.setFont(f)
        lbl = self._name if len(self._name) <= 12 else self._name[:11] + "…"
        painter.drawText(QRect(2, 34, self.width() - 4, 16), Qt.AlignmentFlag.AlignCenter, lbl)
        painter.end()


class _CompactDateFilterButton(QPushButton):
    """Modern compact Arabic date picker popup with Days / Months / Years views and high-contrast controls."""

    filterChanged = pyqtSignal()

    _AR_MONTHS = (
        "يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو",
        "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر",
    )
    _AR_DAYS = ("سبت", "أحد", "إثن", "ثلا", "أرب", "خمي", "جمع")

    def __init__(self, parent=None, placeholder: str = "التاريخ") -> None:
        super().__init__(parent)
        self._placeholder = placeholder
        self._mode = ""  # "", "day", "month", "year"
        self._value = ""
        today = QDate.currentDate()
        self._view_year = today.year()
        self._view_month = today.month()
        self._year_page_start = (today.year() // 12) * 12
        self._active_view = "day"  # "day" | "month" | "year"
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setMinimumWidth(122)
        self.setStyleSheet(
            "QPushButton { background:#FFFFFF; border:1px solid #CBD5E1; border-radius:6px; padding:5px 10px; font-size:12.5px; font-weight:700; color:#0F172A; }"
            "QPushButton:hover { border-color:#0F766E; color:#0F766E; }"
        )
        self._build_menu()
        self._refresh_label()

    def _build_menu(self) -> None:
        self._menu = QMenu(self)
        self._menu.setStyleSheet("QMenu { background:#FFFFFF; border:1px solid #CBD5E1; border-radius:10px; padding:0px; }")
        box = QFrame()
        box.setFixedWidth(320)
        box.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        box.setStyleSheet("QFrame { background:#FFFFFF; border:none; border-radius:10px; }")
        v = QVBoxLayout(box)
        v.setContentsMargins(10, 10, 10, 10)
        v.setSpacing(8)

        # Top mode tabs: يوم | شهر | سنة | مسح
        mode_row = QHBoxLayout()
        mode_row.setSpacing(4)
        self._btn_day = QPushButton("يوم")
        self._btn_month = QPushButton("شهر")
        self._btn_year = QPushButton("سنة")
        self._btn_clr = QPushButton("مسح")
        for b in (self._btn_day, self._btn_month, self._btn_year, self._btn_clr):
            b.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_clr.setStyleSheet(
            "QPushButton { background:#FFF1F2; color:#BE123C; border:1px solid #FECDD3; border-radius:6px; padding:4px 10px; font-size:12px; font-weight:700; }"
            "QPushButton:hover { background:#FFE4E6; }"
        )
        self._btn_day.clicked.connect(lambda: self._switch_view("day"))
        self._btn_month.clicked.connect(lambda: self._switch_view("month"))
        self._btn_year.clicked.connect(lambda: self._switch_view("year"))
        self._btn_clr.clicked.connect(self.clear_filter_and_close)
        mode_row.addWidget(self._btn_day)
        mode_row.addWidget(self._btn_month)
        mode_row.addWidget(self._btn_year)
        mode_row.addStretch(1)
        mode_row.addWidget(self._btn_clr)
        v.addLayout(mode_row)

        # High-contrast Navigation Header (white/slate surface, crisp dark #0F172A text — always visible)
        nav_frame = QFrame()
        nav_frame.setStyleSheet("QFrame { background:#F8FAFC; border:1px solid #E2E8F0; border-radius:8px; }")
        nav = QHBoxLayout(nav_frame)
        nav.setContentsMargins(6, 5, 6, 5)
        nav.setSpacing(4)

        nav_btn_css = (
            "QPushButton { background:#FFFFFF; color:#0F172A; border:1px solid #CBD5E1; border-radius:6px; font-size:15px; font-weight:800; padding:0px; }"
            "QPushButton:hover { background:#CCFBF1; color:#0F766E; border-color:#5EEAD4; }"
        )
        self._btn_prev = QPushButton("›")
        self._btn_prev.setFixedSize(28, 28)
        self._btn_prev.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_prev.setStyleSheet(nav_btn_css)
        self._btn_prev.clicked.connect(self._go_prev)

        self._btn_next = QPushButton("‹")
        self._btn_next.setFixedSize(28, 28)
        self._btn_next.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_next.setStyleSheet(nav_btn_css)
        self._btn_next.clicked.connect(self._go_next)

        self._btn_hdr_month = QPushButton()
        self._btn_hdr_month.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_hdr_month.setMinimumHeight(28)
        self._btn_hdr_month.setStyleSheet(
            "QPushButton { background:#FFFFFF; color:#0F172A; border:1px solid #CBD5E1; border-radius:6px; padding:2px 10px; font-size:13px; font-weight:800; }"
            "QPushButton:hover { background:#F0FDFA; color:#0F766E; border-color:#5EEAD4; }"
        )
        self._btn_hdr_month.clicked.connect(lambda: self._switch_view("month"))

        year_box = QHBoxLayout()
        year_box.setSpacing(2)
        self._btn_hdr_year = QPushButton()
        self._btn_hdr_year.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_hdr_year.setMinimumHeight(28)
        self._btn_hdr_year.setMinimumWidth(64)
        self._btn_hdr_year.setStyleSheet(
            "QPushButton { background:#FFFFFF; color:#0F172A; border:1px solid #CBD5E1; border-radius:6px; padding:2px 8px; font-size:13px; font-weight:800; }"
            "QPushButton:hover { background:#F0FDFA; color:#0F766E; border-color:#5EEAD4; }"
        )
        self._btn_hdr_year.clicked.connect(lambda: self._switch_view("year"))

        yr_arrows = QVBoxLayout()
        yr_arrows.setSpacing(1)
        yr_arrow_css = (
            "QPushButton { background:#FFFFFF; color:#0F172A; border:1px solid #CBD5E1; border-radius:3px; font-size:8px; font-weight:800; padding:0px; }"
            "QPushButton:hover { background:#CCFBF1; color:#0F766E; border-color:#5EEAD4; }"
        )
        self._btn_yr_up = QPushButton("▲")
        self._btn_yr_up.setFixedSize(18, 13)
        self._btn_yr_up.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_yr_up.setStyleSheet(yr_arrow_css)
        self._btn_yr_up.setToolTip("السنة التالية")
        self._btn_yr_up.clicked.connect(lambda: self._step_year(1))

        self._btn_yr_dn = QPushButton("▼")
        self._btn_yr_dn.setFixedSize(18, 13)
        self._btn_yr_dn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_yr_dn.setStyleSheet(yr_arrow_css)
        self._btn_yr_dn.setToolTip("السنة السابقة")
        self._btn_yr_dn.clicked.connect(lambda: self._step_year(-1))
        yr_arrows.addWidget(self._btn_yr_up)
        yr_arrows.addWidget(self._btn_yr_dn)

        year_box.addWidget(self._btn_hdr_year)
        year_box.addLayout(yr_arrows)

        nav.addWidget(self._btn_prev)
        nav.addStretch(1)
        nav.addWidget(self._btn_hdr_month)
        nav.addLayout(year_box)
        nav.addStretch(1)
        nav.addWidget(self._btn_next)
        v.addWidget(nav_frame)

        # Panel 1: Days Grid (7 columns x 6 rows + full Arabic weekday headers)
        self._days_panel = QFrame()
        self._days_panel.setStyleSheet("QFrame { background:#FFFFFF; border:none; }")
        dg = QGridLayout(self._days_panel)
        dg.setContentsMargins(0, 2, 0, 2)
        dg.setSpacing(3)
        for ci, dname in enumerate(self._AR_DAYS):
            dl = QLabel(dname)
            dl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            dl.setFixedHeight(22)
            dl.setStyleSheet(
                "QLabel { color:#475569; background:#F1F5F9; border-radius:4px; font-size:11.5px; font-weight:700; }"
                if ci == 6
                else "QLabel { color:#334155; background:transparent; font-size:11.5px; font-weight:700; }"
            )
            dg.addWidget(dl, 0, ci)
        self._day_btns: list[QPushButton] = []
        for idx in range(42):
            dbtn = QPushButton("")
            dbtn.setFixedSize(38, 30)
            dbtn.setCursor(Qt.CursorShape.PointingHandCursor)
            dbtn.clicked.connect(lambda _=False, i=idx: self._on_day_cell_clicked(i))
            self._day_btns.append(dbtn)
            dg.addWidget(dbtn, 1 + idx // 7, idx % 7)
        self._day_dates: list[QDate] = [QDate.currentDate()] * 42
        v.addWidget(self._days_panel)

        # Panel 2: Months Grid (3 columns x 4 rows)
        self._months_panel = QFrame()
        self._months_panel.setStyleSheet("QFrame { background:#FFFFFF; border:none; }")
        mg = QGridLayout(self._months_panel)
        mg.setContentsMargins(2, 6, 2, 6)
        mg.setSpacing(6)
        self._month_btns: list[QPushButton] = []
        for m in range(1, 13):
            mb = QPushButton(f"{self._AR_MONTHS[m - 1]} ({m})")
            mb.setFixedHeight(40)
            mb.setCursor(Qt.CursorShape.PointingHandCursor)
            mb.clicked.connect(lambda _=False, mm=m: self._on_month_picked(mm))
            self._month_btns.append(mb)
            mg.addWidget(mb, (m - 1) // 3, (m - 1) % 3)
        v.addWidget(self._months_panel)

        # Panel 3: Years Grid (3 columns x 4 rows)
        self._years_panel = QFrame()
        self._years_panel.setStyleSheet("QFrame { background:#FFFFFF; border:none; }")
        yg = QGridLayout(self._years_panel)
        yg.setContentsMargins(2, 6, 2, 6)
        yg.setSpacing(6)
        self._year_btns: list[QPushButton] = []
        for yi in range(12):
            yb = QPushButton("")
            yb.setFixedHeight(40)
            yb.setCursor(Qt.CursorShape.PointingHandCursor)
            yb.clicked.connect(lambda _=False, idx=yi: self._on_year_picked(idx))
            self._year_btns.append(yb)
            yg.addWidget(yb, yi // 3, yi % 3)
        v.addWidget(self._years_panel)

        # Footer quick buttons
        foot = QHBoxLayout()
        foot.setSpacing(6)
        btn_today = QPushButton("اليوم")
        btn_today.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_today.setStyleSheet(
            "QPushButton { background:#F0FDFA; color:#0F766E; border:1px solid #99F6E4; border-radius:6px; padding:4px 12px; font-size:12px; font-weight:700; }"
            "QPushButton:hover { background:#CCFBF1; }"
        )
        btn_today.clicked.connect(self._pick_today)
        btn_this_mo = QPushButton("هذا الشهر")
        btn_this_mo.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_this_mo.setStyleSheet(
            "QPushButton { background:#F8FAFC; color:#0F172A; border:1px solid #CBD5E1; border-radius:6px; padding:4px 12px; font-size:12px; font-weight:700; }"
            "QPushButton:hover { background:#E2E8F0; }"
        )
        btn_this_mo.clicked.connect(self._pick_current_month)
        btn_this_yr = QPushButton("هذه السنة")
        btn_this_yr.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_this_yr.setStyleSheet(
            "QPushButton { background:#F8FAFC; color:#0F172A; border:1px solid #CBD5E1; border-radius:6px; padding:4px 12px; font-size:12px; font-weight:700; }"
            "QPushButton:hover { background:#E2E8F0; }"
        )
        btn_this_yr.clicked.connect(self._pick_current_year)
        foot.addWidget(btn_today)
        foot.addWidget(btn_this_mo)
        foot.addWidget(btn_this_yr)
        v.addLayout(foot)

        wa = QWidgetAction(self._menu)
        wa.setDefaultWidget(box)
        self._menu.addAction(wa)
        self._menu.aboutToShow.connect(self._sync_view_from_value)
        self.setMenu(self._menu)
        self._render_calendar()

    def _sync_view_from_value(self) -> None:
        today = QDate.currentDate()
        if self._mode == "day" and len(self._value) >= 10:
            qd = QDate.fromString(self._value[:10], "yyyy-MM-dd")
            if qd.isValid():
                self._view_year, self._view_month = qd.year(), qd.month()
        elif self._mode == "month" and len(self._value) >= 7:
            parts = self._value.split("-")
            if len(parts) >= 2 and parts[0].isdigit() and parts[1].isdigit():
                self._view_year, self._view_month = int(parts[0]), max(1, min(12, int(parts[1])))
        elif self._mode == "year" and self._value.isdigit():
            self._view_year = int(self._value)
        else:
            self._view_year, self._view_month = today.year(), today.month()
        self._year_page_start = (self._view_year // 12) * 12
        self._switch_view("day")

    def _switch_view(self, view: str) -> None:
        self._active_view = view
        self._days_panel.setVisible(view == "day")
        self._months_panel.setVisible(view == "month")
        self._years_panel.setVisible(view == "year")
        active_css = (
            "QPushButton { background:#0F766E; color:#FFFFFF; border:1px solid #0F766E; border-radius:6px; padding:4px 12px; font-size:12px; font-weight:700; }"
        )
        idle_css = (
            "QPushButton { background:#F8FAFC; color:#0F172A; border:1px solid #CBD5E1; border-radius:6px; padding:4px 12px; font-size:12px; font-weight:700; }"
            "QPushButton:hover { background:#E2E8F0; }"
        )
        self._btn_day.setStyleSheet(active_css if view == "day" else idle_css)
        self._btn_month.setStyleSheet(active_css if view == "month" else idle_css)
        self._btn_year.setStyleSheet(active_css if view == "year" else idle_css)
        self._render_calendar()

    def _step_year(self, delta: int) -> None:
        self._view_year = max(1990, min(2100, self._view_year + delta))
        self._year_page_start = (self._view_year // 12) * 12
        self._render_calendar()

    def _go_prev(self) -> None:
        if self._active_view == "day":
            self._view_month -= 1
            if self._view_month < 1:
                self._view_month = 12
                self._view_year = max(1990, self._view_year - 1)
        elif self._active_view == "month":
            self._view_year = max(1990, self._view_year - 1)
        else:
            self._year_page_start = max(1990, self._year_page_start - 12)
        self._render_calendar()

    def _go_next(self) -> None:
        if self._active_view == "day":
            self._view_month += 1
            if self._view_month > 12:
                self._view_month = 1
                self._view_year = min(2100, self._view_year + 1)
        elif self._active_view == "month":
            self._view_year = min(2100, self._view_year + 1)
        else:
            self._year_page_start = min(2088, self._year_page_start + 12)
        self._render_calendar()

    def _render_calendar(self) -> None:
        self._btn_hdr_month.setText(f"{self._AR_MONTHS[self._view_month - 1]} ▾")
        self._btn_hdr_year.setText(f"{self._view_year}")
        self._btn_hdr_month.setVisible(self._active_view == "day")

        today = QDate.currentDate()
        selected_str = self._value if self._mode == "day" else ""

        if self._active_view == "day":
            first = QDate(self._view_year, self._view_month, 1)
            # Saturday=0 ... Friday=6 (Qt: Mon=1..Sat=6, Sun=7)
            offset = (first.dayOfWeek() + 1) % 7
            start_qd = first.addDays(-offset)
            for i in range(42):
                qd = start_qd.addDays(i)
                self._day_dates[i] = qd
                btn = self._day_btns[i]
                btn.setText(str(qd.day()))
                in_mo = qd.month() == self._view_month
                is_sel = selected_str and qd.toString("yyyy-MM-dd") == selected_str
                is_today = qd == today
                if is_sel:
                    btn.setStyleSheet(
                        "QPushButton { background:#0F766E; color:#FFFFFF; border:1px solid #0F766E; border-radius:6px; font-size:12.5px; font-weight:800; }"
                    )
                elif is_today:
                    btn.setStyleSheet(
                        "QPushButton { background:#CCFBF1; color:#0F766E; border:1px solid #14B8A6; border-radius:6px; font-size:12.5px; font-weight:800; }"
                        "QPushButton:hover { background:#99F6E4; }"
                    )
                elif in_mo:
                    btn.setStyleSheet(
                        "QPushButton { background:#FFFFFF; color:#0F172A; border:1px solid transparent; border-radius:6px; font-size:12.5px; font-weight:700; }"
                        "QPushButton:hover { background:#F1F5F9; border-color:#CBD5E1; }"
                    )
                else:
                    btn.setStyleSheet(
                        "QPushButton { background:#FFFFFF; color:#94A3B8; border:1px solid transparent; border-radius:6px; font-size:11.5px; font-weight:600; }"
                        "QPushButton:hover { background:#F8FAFC; color:#475569; }"
                    )
        elif self._active_view == "month":
            sel_mo = f"{self._view_year:04d}-"
            for m in range(1, 13):
                mb = self._month_btns[m - 1]
                is_sel = self._mode == "month" and self._value == f"{sel_mo}{m:02d}"
                is_cur = self._view_year == today.year() and m == today.month()
                if is_sel:
                    mb.setStyleSheet(
                        "QPushButton { background:#0F766E; color:#FFFFFF; border:1px solid #0F766E; border-radius:8px; font-size:12.5px; font-weight:800; }"
                    )
                elif is_cur:
                    mb.setStyleSheet(
                        "QPushButton { background:#CCFBF1; color:#0F766E; border:1px solid #14B8A6; border-radius:8px; font-size:12.5px; font-weight:800; }"
                        "QPushButton:hover { background:#99F6E4; }"
                    )
                else:
                    mb.setStyleSheet(
                        "QPushButton { background:#F8FAFC; color:#0F172A; border:1px solid #E2E8F0; border-radius:8px; font-size:12.5px; font-weight:700; }"
                        "QPushButton:hover { background:#F0FDFA; color:#0F766E; border-color:#5EEAD4; }"
                    )
        else:
            for yi in range(12):
                yr = self._year_page_start + yi
                yb = self._year_btns[yi]
                yb.setText(str(yr))
                is_sel = self._mode == "year" and self._value == str(yr)
                is_cur = yr == today.year()
                if is_sel:
                    yb.setStyleSheet(
                        "QPushButton { background:#0F766E; color:#FFFFFF; border:1px solid #0F766E; border-radius:8px; font-size:13.5px; font-weight:800; }"
                    )
                elif is_cur:
                    yb.setStyleSheet(
                        "QPushButton { background:#CCFBF1; color:#0F766E; border:1px solid #14B8A6; border-radius:8px; font-size:13.5px; font-weight:800; }"
                        "QPushButton:hover { background:#99F6E4; }"
                    )
                else:
                    yb.setStyleSheet(
                        "QPushButton { background:#F8FAFC; color:#0F172A; border:1px solid #E2E8F0; border-radius:8px; font-size:13.5px; font-weight:700; }"
                        "QPushButton:hover { background:#F0FDFA; color:#0F766E; border-color:#5EEAD4; }"
                    )

    def _on_day_cell_clicked(self, idx: int) -> None:
        qd = self._day_dates[idx]
        self._mode = "day"
        self._value = qd.toString("yyyy-MM-dd")
        self._view_year, self._view_month = qd.year(), qd.month()
        self._refresh_label()
        self._menu.close()
        self.filterChanged.emit()

    def _on_month_picked(self, m: int) -> None:
        self._view_month = m
        self._mode = "month"
        self._value = f"{self._view_year:04d}-{m:02d}"
        self._refresh_label()
        self._menu.close()
        self.filterChanged.emit()

    def _on_year_picked(self, idx: int) -> None:
        yr = self._year_page_start + idx
        self._view_year = yr
        self._mode = "year"
        self._value = f"{yr:04d}"
        self._refresh_label()
        self._menu.close()
        self.filterChanged.emit()

    def _pick_today(self) -> None:
        qd = QDate.currentDate()
        self._mode = "day"
        self._value = qd.toString("yyyy-MM-dd")
        self._view_year, self._view_month = qd.year(), qd.month()
        self._refresh_label()
        self._menu.close()
        self.filterChanged.emit()

    def _pick_current_month(self) -> None:
        qd = QDate.currentDate()
        self._mode = "month"
        self._value = f"{qd.year():04d}-{qd.month():02d}"
        self._view_year, self._view_month = qd.year(), qd.month()
        self._refresh_label()
        self._menu.close()
        self.filterChanged.emit()

    def _pick_current_year(self) -> None:
        qd = QDate.currentDate()
        self._mode = "year"
        self._value = f"{qd.year():04d}"
        self._view_year = qd.year()
        self._refresh_label()
        self._menu.close()
        self.filterChanged.emit()

    def set_filter(self, mode: str, value: str) -> None:
        self._mode = str(mode or "")
        self._value = str(value or "").strip()
        self._refresh_label()
        self.filterChanged.emit()

    def clear_filter(self) -> None:
        self._mode = ""
        self._value = ""
        self._refresh_label()

    def clear_filter_and_close(self) -> None:
        self.clear_filter()
        self._menu.close()
        self.filterChanged.emit()

    def get_parts(self) -> tuple[str, str, str]:
        if self._mode == "day":
            return (self._value, "", "")
        if self._mode == "month":
            return ("", self._value, "")
        if self._mode == "year":
            return ("", "", self._value)
        return ("", "", "")

    def _refresh_label(self) -> None:
        if self._value:
            self.setText(f"📅 {self._value} ▾")
            self.setStyleSheet(
                "QPushButton { background:#F0FDFA; border:1px solid #5EEAD4; border-radius:6px; padding:5px 10px; font-size:12.5px; font-weight:800; color:#0F766E; }"
                "QPushButton:hover { border-color:#0F766E; }"
            )
        else:
            self.setText(f"📅 {self._placeholder} ▾")
            self.setStyleSheet(
                "QPushButton { background:#FFFFFF; border:1px solid #CBD5E1; border-radius:6px; padding:5px 10px; font-size:12.5px; font-weight:700; color:#0F172A; }"
                "QPushButton:hover { border-color:#0F766E; color:#0F766E; }"
            )


class _UserProfileDialog(QDialog):
    """Self-service profile dialog: local-only avatar, editable display name, read-only username, password change."""

    def __init__(self, db: LegacyDoorsDB, current_user: dict, parent=None) -> None:
        super().__init__(parent)
        self.db = db
        self.current_user = dict(current_user)
        self.saved = False
        self.setWindowTitle("حسابي — تعديل الاسم والصورة وكلمة المرور")
        self.resize(440, 440)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        v = QVBoxLayout(self)
        v.setContentsMargins(18, 18, 18, 18)
        v.setSpacing(12)

        av_row = QHBoxLayout()
        av_row.setSpacing(12)
        self.lbl_av = QLabel()
        self.lbl_av.setFixedSize(64, 64)
        self.lbl_av.setAlignment(Qt.AlignmentFlag.AlignCenter)
        av_row.addWidget(self.lbl_av)

        av_btns = QVBoxLayout()
        av_btns.setSpacing(6)
        btn_pick = QPushButton("اختيار صورة (محلية على هذا الجهاز)")
        btn_pick.clicked.connect(self._pick_avatar)
        btn_rm = QPushButton("إزالة الصورة")
        btn_rm.clicked.connect(self._remove_avatar)
        av_btns.addWidget(btn_pick)
        av_btns.addWidget(btn_rm)
        av_row.addLayout(av_btns, 1)
        v.addLayout(av_row)

        fl = QFormLayout()
        fl.setSpacing(10)
        self.ed_user = QLineEdit(str(self.current_user.get("username") or ""))
        self.ed_user.setReadOnly(True)
        self.ed_user.setStyleSheet("background:#F1F5F9; color:#475569;")
        self.ed_full = QLineEdit(str(self.current_user.get("full_name") or ""))
        self.ed_cur_pw = QLineEdit()
        self.ed_cur_pw.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_cur_pw.setPlaceholderText("مطلوبة فقط عند تغيير كلمة المرور")
        self.ed_new_pw = QLineEdit()
        self.ed_new_pw.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_new_pw.setPlaceholderText("4 أحرف على الأقل (اختياري)")
        self.ed_new_pw2 = QLineEdit()
        self.ed_new_pw2.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_new_pw2.setPlaceholderText("تأكيد كلمة المرور الجديدة")
        fl.addRow("اسم الدخول (للمدير فقط):", self.ed_user)
        fl.addRow("الاسم الظاهر:", self.ed_full)
        fl.addRow("كلمة المرور الحالية:", self.ed_cur_pw)
        fl.addRow("كلمة المرور الجديدة:", self.ed_new_pw)
        fl.addRow("تأكيد الجديدة:", self.ed_new_pw2)
        v.addLayout(fl)

        note = QLabel("ملاحظة: الصورة تُحفظ على هذا الجهاز فقط ولا تُرفع للسيرفر.")
        note.setStyleSheet("font-size:11.5px; color:#64748B;")
        v.addWidget(note)

        btns = QHBoxLayout()
        btn_save = QPushButton("حفظ التعديلات")
        btn_save.setObjectName("PrimaryBtn")
        btn_save.clicked.connect(self._save)
        btn_cancel = QPushButton("إلغاء")
        btn_cancel.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(btn_cancel)
        btns.addWidget(btn_save)
        v.addLayout(btns)
        self._refresh_avatar()

    def _refresh_avatar(self) -> None:
        pix = _load_local_avatar_pixmap(
            str(self.current_user.get("username") or ""),
            self.ed_full.text().strip() or str(self.current_user.get("username") or ""),
            62,
        )
        self.lbl_av.setPixmap(pix)

    def _pick_avatar(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(
            self, "اختيار صورة المستخدم", "", "Images (*.png *.jpg *.jpeg *.webp *.bmp)"
        )
        if not fp:
            return
        pix = QPixmap(fp)
        if pix.isNull():
            QMessageBox.warning(self, "صورة", "تعذّر فتح ملف الصورة المختار.")
            return
        circ = _make_circular_pixmap(pix, 128)
        circ.save(str(_local_avatar_path(str(self.current_user.get("username") or ""))), "PNG")
        self._refresh_avatar()

    def _remove_avatar(self) -> None:
        p = _local_avatar_path(str(self.current_user.get("username") or ""))
        if p.exists():
            try:
                p.unlink()
            except Exception:
                pass
        self._refresh_avatar()

    def _save(self) -> None:
        npw = self.ed_new_pw.text()
        npw2 = self.ed_new_pw2.text()
        if npw and npw != npw2:
            QMessageBox.warning(self, "تنبيه", "كلمتا المرور الجديدتان غير متطابقتين.")
            return
        uid = _to_int(self.current_user.get("id"))
        new_fn = self.ed_full.text().strip() or str(self.current_user.get("username") or "")
        ok, msg = self.db.update_own_profile(uid, new_fn, self.ed_cur_pw.text(), npw)
        if not ok:
            QMessageBox.warning(self, "تنبيه", msg)
            return
        self.current_user["full_name"] = new_fn
        self.saved = True
        QMessageBox.information(self, "تم", msg)
        self.accept()


class _StageHeaderView(QHeaderView):
    """Paints stage-tinted column headers (الطلب blue, التصنيع amber, التسليم emerald)."""

    def __init__(self, orientation, parent=None) -> None:
        super().__init__(orientation, parent)

    def paintSection(self, painter: QPainter, rect: QRect, logical_index: int) -> None:
        if not (0 <= logical_index < len(ORDERS_TABLE_COLUMNS)):
            super().paintSection(painter, rect, logical_index)
            return
        ck, label, _dw, _lk = ORDERS_TABLE_COLUMNS[logical_index]
        g_style = ORDERS_COL_GROUP_STYLE.get(ck)
        painter.save()
        if g_style:
            hbg, hfg, hbd, _ct = g_style
            painter.fillRect(rect, QColor(hbg))
            painter.setPen(QPen(QColor("#E2E8F0"), 1))
            painter.drawLine(rect.left(), rect.top(), rect.left(), rect.bottom())
            if ck in ORDERS_GROUP_DIVIDER_KEYS:
                painter.setPen(QPen(QColor(hbd), 2))
                painter.drawLine(rect.right(), rect.top(), rect.right(), rect.bottom())
            painter.setPen(QPen(QColor(hbd), 2))
            painter.drawLine(rect.left(), rect.bottom() - 1, rect.right(), rect.bottom() - 1)
            parts = label.split("\n")
            if len(parts) == 2:
                f_top = painter.font()
                f_top.setPixelSize(11)
                f_top.setBold(True)
                painter.setFont(f_top)
                painter.setPen(QColor(hfg))
                painter.drawText(QRect(rect.left() + 2, rect.top() + 3, rect.width() - 4, 18), Qt.AlignmentFlag.AlignCenter, parts[0])
                f_sub = painter.font()
                f_sub.setPixelSize(12)
                f_sub.setBold(True)
                painter.setFont(f_sub)
                painter.setPen(QColor("#0F172A"))
                painter.drawText(QRect(rect.left() + 2, rect.top() + 21, rect.width() - 4, rect.height() - 24), Qt.AlignmentFlag.AlignCenter, parts[1])
            else:
                painter.setPen(QColor(hfg))
                painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, label)
        else:
            painter.fillRect(rect, QColor("#F1F5F9"))
            painter.setPen(QPen(QColor("#E2E8F0"), 1))
            painter.drawLine(rect.left(), rect.top(), rect.left(), rect.bottom())
            painter.setPen(QPen(QColor("#CBD5E1"), 1))
            painter.drawLine(rect.left(), rect.bottom(), rect.right(), rect.bottom())
            f_h = painter.font()
            f_h.setPixelSize(12)
            f_h.setBold(True)
            painter.setFont(f_h)
            painter.setPen(QColor("#0F172A"))
            painter.drawText(rect.adjusted(4, 2, -4, -2), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, label)
        painter.restore()


class _DonutGaugeWidget(QWidget):
    """Lightweight anti-aliased donut progress ring with centered numeric readout."""

    def __init__(self, parent=None, size: int = 52) -> None:
        super().__init__(parent)
        self.setFixedSize(size, size)
        self._ratio = 0.0
        self._value_text = "0"
        self._accent = QColor("#0F766E")
        self._track = QColor("#E2E8F0")

    def set_data(self, ratio: float, value_text: str, accent_hex: str, track_hex: str = "#E2E8F0") -> None:
        self._ratio = max(0.0, min(1.0, float(ratio or 0.0)))
        self._value_text = str(value_text or "0")
        self._accent = QColor(accent_hex)
        self._track = QColor(track_hex)
        self.update()

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        stroke = 5.5
        pad = stroke / 2.0 + 1.5
        rf = QRectF(pad, pad, self.width() - pad * 2, self.height() - pad * 2)

        track_pen = QPen(self._track, stroke)
        track_pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        painter.setPen(track_pen)
        painter.drawEllipse(rf)

        if self._ratio > 0.001:
            arc_pen = QPen(self._accent, stroke)
            arc_pen.setCapStyle(Qt.PenCapStyle.RoundCap)
            painter.setPen(arc_pen)
            span_angle = int(round(-self._ratio * 360.0 * 16.0))
            painter.drawArc(rf, 90 * 16, span_angle)

        f_val = painter.font()
        f_val.setBold(True)
        txt_len = len(self._value_text)
        f_val.setPixelSize(14 if txt_len <= 3 else (12 if txt_len <= 4 else 11))
        painter.setFont(f_val)
        painter.setPen(self._accent if self._ratio >= 0.01 else QColor("#334155"))
        painter.drawText(self.rect(), Qt.AlignmentFlag.AlignCenter, self._value_text)
        painter.end()


class _DonutKpiCard(QFrame):
    """Compact clickable KPI card pairing a donut gauge on the right with clear labels."""

    clicked = pyqtSignal()

    def __init__(self, title: str, accent: str, track: str = "#E2E8F0", show_big_value: bool = False, parent=None) -> None:
        super().__init__(parent)
        self.setObjectName("KpiCard")
        self.setFixedHeight(68)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self._accent = accent
        self._track = track

        lay = QHBoxLayout(self)
        lay.setContentsMargins(10, 6, 12, 6)
        lay.setSpacing(10)

        self.gauge = _DonutGaugeWidget(self, size=52)
        lay.addWidget(self.gauge, 0, Qt.AlignmentFlag.AlignVCenter)

        text_col = QVBoxLayout()
        text_col.setSpacing(1)
        text_col.setContentsMargins(0, 0, 0, 0)

        self.lbl_title = QLabel(title)
        self.lbl_title.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignAbsolute | Qt.AlignmentFlag.AlignVCenter)
        self.lbl_title.setStyleSheet("font-size:12.5px; color:#0F172A; font-weight:800; background:transparent; border:none;")
        text_col.addWidget(self.lbl_title)

        self.lbl_big: Optional[QLabel] = None
        if show_big_value:
            self.lbl_big = QLabel("$0.00")
            self.lbl_big.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
            self.lbl_big.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignAbsolute | Qt.AlignmentFlag.AlignVCenter)
            self.lbl_big.setStyleSheet("font-size:14.5px; color:#0F172A; font-weight:800; background:transparent; border:none;")
            text_col.addWidget(self.lbl_big)

        self.lbl_sub = QLabel("")
        self.lbl_sub.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignAbsolute | Qt.AlignmentFlag.AlignVCenter)
        self.lbl_sub.setStyleSheet("font-size:11px; color:#64748B; font-weight:600; background:transparent; border:none;")
        text_col.addWidget(self.lbl_sub)

        lay.addLayout(text_col, 1)

    def set_metrics(self, ratio: float, ring_text: str, sub_text: str, big_text: str = "") -> None:
        self.gauge.set_data(ratio, ring_text, self._accent, self._track)
        self.lbl_sub.setText(sub_text)
        if self.lbl_big is not None and big_text:
            self.lbl_big.setText(big_text)

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()
        super().mouseReleaseEvent(event)


class _RotatedDrawerHandle(QPushButton):
    """AutoCAD-style vertical drawer tab with properly joined, rotated Arabic text."""

    def __init__(self, label: str = "التنقل السريع", parent=None) -> None:
        super().__init__("", parent)
        self._label = label
        self._hovered = False
        self.setObjectName("AutoDrawerHandle")
        self.setFixedSize(32, 162)
        self.setCursor(Qt.CursorShape.PointingHandCursor)

    def enterEvent(self, event) -> None:
        self._hovered = True
        self.update()
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._hovered = False
        self.update()
        super().leaveEvent(event)

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        bg = QColor("#115E59") if self._hovered else QColor("#0F766E")
        w, h = self.width(), self.height()
        r = 10
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(bg)
        # Rounded right side, flat left edge flush against the window border
        painter.drawRoundedRect(QRect(-r, 0, w + r, h), r, r)

        # Draw hamburger icon near the bottom
        bar_pen = QPen(QColor("#FFFFFF"), 2.0)
        bar_pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        painter.setPen(bar_pen)
        ix_l, ix_r = 9, w - 9
        iy_base = h - 24
        for dy in (0, 5, 10):
            painter.drawLine(ix_l, iy_base + dy, ix_r, iy_base + dy)

        # Draw rotated connected Arabic text in the upper area
        painter.save()
        text_center_y = (h - 32) / 2.0
        painter.translate(w / 2.0, text_center_y)
        painter.rotate(-90)
        f = painter.font()
        f.setBold(True)
        f.setPixelSize(13)
        painter.setFont(f)
        painter.setPen(QColor("#FFFFFF"))
        painter.drawText(QRectF(-text_center_y + 4, -w / 2.0, (text_center_y - 4) * 2.0, w), Qt.AlignmentFlag.AlignCenter, self._label)
        painter.restore()
        painter.end()


class _OrderTableDelegate(QStyledItemDelegate):
    """Draws a crisp 3-color leading edge stripe, subtle stage column tints, and stage dividers."""

    ROLE_STRIPE = int(Qt.ItemDataRole.UserRole) + 1
    ROLE_PROG = int(Qt.ItemDataRole.UserRole) + 2
    ROLE_BG = int(Qt.ItemDataRole.UserRole) + 3

    def paint(self, painter: QPainter, option, index) -> None:
        opt = QStyleOptionViewItem(option)
        opt.state &= ~QStyle.StateFlag.State_HasFocus
        is_sel = bool(opt.state & QStyle.StateFlag.State_Selected)
        bg_hex = index.data(self.ROLE_BG)
        if is_sel:
            painter.save()
            painter.fillRect(opt.rect, QColor("#CCFBF1"))
            painter.restore()
        elif bg_hex:
            painter.save()
            painter.fillRect(opt.rect, QColor(str(bg_hex)))
            painter.restore()
        super().paint(painter, opt, index)
        view = self.parent()
        stripe_hex = index.data(self.ROLE_STRIPE)

        painter.save()
        rect = opt.rect

        # Stage group vertical divider between الطلب | التصنيع | التسليم
        col_idx = index.column()
        if 0 <= col_idx < len(ORDERS_TABLE_COLUMNS):
            ck = ORDERS_TABLE_COLUMNS[col_idx][0]
            if ck in ORDERS_GROUP_DIVIDER_KEYS:
                g_style = ORDERS_COL_GROUP_STYLE.get(ck)
                div_col = QColor(g_style[2]) if g_style else QColor("#CBD5E1")
                painter.setPen(QPen(div_col, 2))
                painter.drawLine(rect.right(), rect.top(), rect.right(), rect.bottom())

        # Draw 4px status stripe on the leading (right in RTL) visible column
        if stripe_hex and view is not None and hasattr(view, "horizontalHeader"):
            hdr = view.horizontalHeader()
            first_vis = None
            for v_pos in range(hdr.count()):
                l_idx = hdr.logicalIndex(v_pos)
                if not hdr.isSectionHidden(l_idx):
                    first_vis = l_idx
                    break
            if first_vis is not None and col_idx == first_vis:
                painter.fillRect(
                    QRect(rect.right() - 4, rect.top() + 2, 4, max(0, rect.height() - 4)),
                    QColor(str(stripe_hex)),
                )
        painter.restore()


class MainWindow(QMainWindow):
    def __init__(self, db: Optional[LegacyDoorsDB] = None, current_user: Optional[dict] = None) -> None:
        super().__init__()
        self.db = db if db is not None else LegacyDoorsDB()
        self.current_user: dict = current_user or {
            "id": 0,
            "username": "admin",
            "full_name": "المدير",
            "role": "admin",
            "permissions": default_perms_for_role("admin"),
        }
        self.current_status_filter = "all"
        self.visible_order_nos: list[str] = []
        self._sync_worker: Optional[CloudAutoSyncWorker] = None

        self.setWindowTitle("مجموعة مصانع عطاء الوارث- مصنع الابواب - برنامج الفواتير")
        self.resize(1460, 880)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        self.setStyleSheet(MODERN_QSS)

        self._build_ui()
        self._apply_permissions()
        self.refresh()
        self.check_alerts(show_popup=False)
        self.refresh_warehouse_badge()

        # Background Online/Offline Auto-Sync Timer (every 25 seconds)
        self._sync_timer = QTimer(self)
        self._sync_timer.setInterval(25_000)
        self._sync_timer.timeout.connect(lambda: self.trigger_delta_sync(silent=True))
        self._sync_debounce_timer = QTimer(self)
        self._sync_debounce_timer.setSingleShot(True)
        self._sync_debounce_timer.setInterval(1500)
        self._sync_debounce_timer.timeout.connect(lambda: self.trigger_delta_sync(silent=True))

        if self.db.get_setting("cloud_sync_token", "") and self.db.get_setting("cloud_sync_auto", "1") == "1":
            self._sync_timer.start()
            QTimer.singleShot(1200, lambda: self.trigger_delta_sync(silent=True))
        else:
            self._update_sync_badge("offline", "أوفلاين ⏸")

        # دعم جسر addons.py إن وُجد
        try:
            import addons
            addons.load_addons(self, self.refresh)
        except Exception:
            pass

    def _update_sync_badge(self, state: str, label: str) -> None:
        if not hasattr(self, "lbl_sync_status"):
            return
        self.lbl_sync_status.setText("")
        self.lbl_sync_status.setFixedSize(12, 12)
        if state == "online":
            self.lbl_sync_status.setStyleSheet("background:#10B981; border:2px solid #A7F3D0; border-radius:6px;")
            self.lbl_sync_status.setToolTip("متصل ومتزامن")
        elif state == "syncing":
            self.lbl_sync_status.setStyleSheet("background:#3B82F6; border:2px solid #BFDBFE; border-radius:6px;")
            self.lbl_sync_status.setToolTip("جاري المزامنة...")
        else:
            self.lbl_sync_status.setStyleSheet("background:#94A3B8; border:2px solid #E2E8F0; border-radius:6px;")
            self.lbl_sync_status.setToolTip(label or "غير متصل / أوفلاين")

    def _schedule_auto_sync(self) -> None:
        if self.db.get_setting("cloud_sync_token", "") and self.db.get_setting("cloud_sync_auto", "1") == "1":
            self._sync_debounce_timer.start()

    def trigger_delta_sync(self, silent: bool = False) -> None:
        if self._sync_worker is not None and self._sync_worker.isRunning():
            return
        url = self.db.get_setting("cloud_sync_url", "").strip()
        tok = self.db.get_setting("cloud_sync_token", "").strip()
        if not url or not tok:
            self._update_sync_badge("offline", "أوفلاين ⏸")
            if not silent:
                self.open_cloud_sync()
            return
        self._update_sync_badge("syncing", "جاري المزامنة...")
        try:
            full_payload = build_delta_payload(self.db)
        except Exception:
            self._update_sync_badge("offline", "أوفلاين ⏸")
            return
        changed_cnt = -1
        if "supabase.co" in url:
            send_payload = full_payload
        else:
            prev_hashes = _load_pushed_hashes(self.db)
            send_payload, _, changed_cnt = build_incremental_delta_payload(full_payload, prev_hashes)
        last_remote_ts = self.db.get_setting("cloud_sync_remote_ts", "")
        last_local_hash = self.db.get_setting("cloud_sync_last_hash", "")
        self._sync_worker = CloudAutoSyncWorker(
            url,
            tok,
            send_payload,
            self,
            last_remote_ts=last_remote_ts,
            last_local_hash=last_local_hash,
        )
        self._sync_worker.sync_finished.connect(
            lambda ok, body, err: self._on_delta_sync_done(ok, body, err, silent, changed_cnt)
        )
        self._sync_worker.start()

    def _on_delta_sync_done(
        self, ok: bool, body: dict, err: str, silent: bool, changed_cnt: int = -1
    ) -> None:
        if ok:
            try:
                rem_ts = str(body.get("_remoteTs") or "")
                if rem_ts:
                    self.db.set_setting("cloud_sync_remote_ts", rem_ts)
                changed = False
                if body.get("_noChange"):
                    if body.get("_localHash"):
                        self.db.set_setting("cloud_sync_last_hash", str(body.get("_localHash")))
                elif body.get("_pushedOnly"):
                    if body.get("_localHash"):
                        self.db.set_setting("cloud_sync_last_hash", str(body.get("_localHash")))
                elif body.get("_remoteChanged", True):
                    apply_delta_response(self.db, body)
                    rebuilt = build_delta_payload(self.db)
                    self.db.set_setting("cloud_sync_last_hash", _payload_hash(rebuilt))
                    _save_pushed_hashes(self.db, compute_payload_record_hashes(rebuilt))
                    changed = True
                else:
                    if body.get("_mergedHash"):
                        self.db.set_setting("cloud_sync_last_hash", str(body.get("_mergedHash")))
                if changed or not silent:
                    self.refresh()
                    self.refresh_warehouse_badge()
                self._update_sync_badge("online", "متصل ومتزامن")
                if not silent:
                    mode_lbl = (
                        "رفع شامل أول مرة"
                        if changed_cnt < 0
                        else f"تم رفع المتغيّر فقط ({changed_cnt} سجل)"
                    )
                    QMessageBox.information(self, "المزامنة", f"تمت المزامنة الذكية بنجاح.\n{mode_lbl}")
            except Exception as e:
                self._update_sync_badge("offline", "أوفلاين ⏸")
                if not silent:
                    QMessageBox.warning(self, "تنبيه مزامنة", str(e))
        else:
            if "401" in err or "انتهت صلاحية الجلسة" in err:
                self.db.set_setting("cloud_sync_token", "")
                self._update_sync_badge("offline", "جلسة منتهية ⏸")
            else:
                self._update_sync_badge("offline", "أوفلاين ⏸")
            if not silent:
                QMessageBox.warning(self, "أوفلاين", f"تعذر الاتصال بالسيرفر (العمل مستمر محلياً):\n{err}")

    def has_perm(self, key: str) -> bool:
        if not self.current_user:
            return False
        if self.current_user.get("role") == "admin":
            return True
        return bool((self.current_user.get("permissions") or {}).get(key, False))

    def _build_ui(self) -> None:
        central = QWidget()
        self._central_widget = central
        self.setCentralWidget(central)
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        # 1. Slim Modern Top Header Bar (keeps table at maximum width & height)
        header = QFrame()
        header.setObjectName("HeaderBar")
        header.setFixedHeight(58)
        hl = QHBoxLayout(header)
        hl.setContentsMargins(16, 0, 16, 0)
        hl.setSpacing(10)

        logo_file = find_app_logo()
        if logo_file is not None:
            logo_lbl = QLabel()
            logo_pix = QPixmap(str(logo_file)).scaled(
                34,
                34,
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation,
            )
            if not logo_pix.isNull():
                logo_lbl.setPixmap(logo_pix)
                logo_lbl.setFixedSize(36, 36)
                logo_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
                hl.addWidget(logo_lbl)

        title_lbl = QLabel("إدارة طلبات الأبواب")
        title_lbl.setStyleSheet("font-size: 16px; font-weight: 800; color: #0F172A;")
        hl.addWidget(title_lbl)

        self.btn_new_order_top = QPushButton("+ طلب جديد")
        self.btn_new_order_top.setObjectName("PrimaryBtn")
        self.btn_new_order_top.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_new_order_top.clicked.connect(self.open_new_order_dialog)
        hl.addWidget(self.btn_new_order_top)

        hl.addSpacing(8)
        self.search_entry = QLineEdit()
        self.search_entry.setPlaceholderText("بحث سريع بالعميل أو رقم الطلب أو الهاتف...")
        self.search_entry.setMinimumWidth(240)
        self.search_entry.setMaximumWidth(360)
        self.search_entry.returnPressed.connect(self.search_invoice)
        self.search_entry.textChanged.connect(lambda _t: self.refresh())
        hl.addWidget(self.search_entry, 1)

        self.date_filter_btn = _CompactDateFilterButton(self, placeholder="التاريخ")
        self.date_filter_btn.filterChanged.connect(self.refresh)
        hl.addWidget(self.date_filter_btn)

        clr_btn = QPushButton("مسح")
        clr_btn.setToolTip("مسح البحث وإظهار جميع الطلبات")
        clr_btn.clicked.connect(self.clear_search)
        hl.addWidget(clr_btn)

        hl.addStretch(1)

        self.lbl_sync_status = QLabel("")
        self.lbl_sync_status.setFixedSize(12, 12)
        self.lbl_sync_status.setStyleSheet("background:#94A3B8; border:2px solid #E2E8F0; border-radius:6px;")
        hl.addWidget(self.lbl_sync_status)
        self.btn_sync_now = QPushButton("↻")
        self.btn_sync_now.setFixedSize(30, 30)
        self.btn_sync_now.setToolTip("مزامنة الآن")
        self.btn_sync_now.setStyleSheet("padding:0px; font-size:15px; font-weight:800; color:#0F766E;")
        self.btn_sync_now.clicked.connect(lambda: self.trigger_delta_sync(silent=False))
        hl.addWidget(self.btn_sync_now)

        self.btn_excel_menu = QPushButton("بيانات ▾")
        self.btn_excel_menu.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_excel_menu.setToolTip("استيراد/تصدير Excel والنسخ الاحتياطي")
        self.btn_excel_menu.setStyleSheet("padding:6px 12px; font-size:13px; font-weight:700; color:#0F766E; border:1px solid #99F6E4; background:#F0FDFA; border-radius:6px;")
        self._excel_menu = QMenu(self)
        self._act_export_excel = QAction("تصدير Excel", self)
        self._act_export_excel.triggered.connect(self.export_to_excel)
        self._act_import_excel = QAction("استيراد Excel", self)
        self._act_import_excel.triggered.connect(self.import_from_excel)
        self._act_backup_db = QAction("نسخ احتياطي", self)
        self._act_backup_db.triggered.connect(self.backup_database)
        self._act_restore_db = QAction("استعادة نسخة", self)
        self._act_restore_db.triggered.connect(self.restore_database)
        self._excel_menu.addAction(self._act_export_excel)
        self._excel_menu.addAction(self._act_import_excel)
        self._excel_menu.addSeparator()
        self._excel_menu.addAction(self._act_backup_db)
        self._excel_menu.addAction(self._act_restore_db)
        self.btn_excel_menu.setMenu(self._excel_menu)
        hl.addWidget(self.btn_excel_menu)

        self.user_avatar_btn = _AvatarBadgeButton(self)
        self.user_avatar_btn.clicked.connect(self._open_user_menu)
        hl.addWidget(self.user_avatar_btn)

        root_layout.addWidget(header)

        # 2. Full-Width Workspace (KPI Strip + Orders Table)
        ws = QWidget()
        wl = QVBoxLayout(ws)
        wl.setContentsMargins(16, 10, 26, 12)
        wl.setSpacing(10)

        # Visual Donut Ring KPI Summary Strip (clickable filters + optional collapse)
        self._kpi_strip = QFrame()
        self._kpi_strip.setStyleSheet("background:transparent; border:none;")
        kpi_row = QHBoxLayout(self._kpi_strip)
        kpi_row.setContentsMargins(0, 0, 0, 0)
        kpi_row.setSpacing(10)

        self.kpi_total_card = _DonutKpiCard("إجمالي الطلبات", "#0F766E", "#CCFBF1")
        self.kpi_total_card.clicked.connect(lambda: self.set_status_filter("all"))
        self.kpi_active_card = _DonutKpiCard("قيد التصنيع", "#D97706", "#FEF3C7")
        self.kpi_active_card.clicked.connect(lambda: self.set_status_filter("in_progress"))
        self.kpi_fp_card = _DonutKpiCard("الإنتاج التام", "#059669", "#D1FAE5")
        self.kpi_fp_card.clicked.connect(lambda: self.set_status_filter("finished_prod"))
        self.kpi_overdue_card = _DonutKpiCard("متأخرة", "#DC2626", "#FEE2E2")
        self.kpi_overdue_card.clicked.connect(lambda: self.set_status_filter("overdue"))
        self.kpi_rem_card = _DonutKpiCard("المتبقي الكلي ($)", "#059669", "#E2E8F0", show_big_value=True)

        for kw in (self.kpi_total_card, self.kpi_active_card, self.kpi_fp_card, self.kpi_overdue_card, self.kpi_rem_card):
            kpi_row.addWidget(kw, 1)

        kpi_hidden_saved = self.db.get_setting("kpi_strip_hidden", "0") == "1"
        self._kpi_strip.setVisible(not kpi_hidden_saved)
        wl.addWidget(self._kpi_strip)

        # Compact Order Actions Strip (attached directly above table card)
        act_bar = QHBoxLayout()
        act_bar.setSpacing(8)
        self.btn_edit_order = QPushButton("تعديل الطلب المحدد")
        self.btn_edit_order.setObjectName("UpdateBtn")
        self.btn_edit_order.clicked.connect(lambda: self.open_edit_order_dialog())
        act_bar.addWidget(self.btn_edit_order)

        self.btn_print_client = QPushButton("طباعة للعميل")
        self.btn_print_client.clicked.connect(lambda: self.show_invoice(mode="client"))
        act_bar.addWidget(self.btn_print_client)

        self.btn_print_prod = QPushButton("طباعة للإنتاج")
        self.btn_print_prod.clicked.connect(lambda: self.show_invoice(mode="production"))
        act_bar.addWidget(self.btn_print_prod)

        act_bar.addStretch(1)

        self.btn_toggle_kpi = QPushButton("إظهار الدوائر" if kpi_hidden_saved else "إخفاء الدوائر")
        self.btn_toggle_kpi.setToolTip("إخفاء أو إظهار شريط المخططات الدائرية لتوسيع الجدول")
        self.btn_toggle_kpi.setStyleSheet("padding:5px 10px; font-size:12px; color:#475569;")
        self.btn_toggle_kpi.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_toggle_kpi.clicked.connect(self._toggle_kpi_strip)
        act_bar.addWidget(self.btn_toggle_kpi)

        btn_menu_hint = QPushButton("☰ التنقل السريع")
        btn_menu_hint.setStyleSheet("padding:6px 12px; font-size:12.5px; font-weight:700; color:#0F766E; border:1px solid #99F6E4; background:#F0FDFA;")
        btn_menu_hint.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_menu_hint.clicked.connect(lambda: self._toggle_auto_drawer())
        act_bar.addWidget(btn_menu_hint)
        wl.addLayout(act_bar)

        wl.addWidget(self._build_table_card(), 1)
        root_layout.addWidget(ws, 1)

        # 3. AutoCAD-2023-style Auto-Hide Side Navigation Drawer (left edge overlay)
        self._drawer_open = False
        self._drawer_pinned = False
        self._drawer_close_timer = QTimer(self)
        self._drawer_close_timer.setSingleShot(True)
        self._drawer_close_timer.setInterval(260)
        self._drawer_close_timer.timeout.connect(self._auto_close_drawer_if_outside)

        self._drawer_handle = _RotatedDrawerHandle("التنقل السريع", central)
        self._drawer_handle.setToolTip("مرّر الماوس أو اضغط لفتح القائمة الجانبية")
        self._drawer_handle.clicked.connect(self._toggle_auto_drawer)
        self._drawer_handle.installEventFilter(self)

        self._drawer_panel = QFrame(central)
        self._drawer_panel.setObjectName("AutoDrawerPanel")
        self._drawer_panel.setFixedWidth(248)
        self._drawer_panel.hide()
        self._drawer_panel.installEventFilter(self)

        dp_lay = QVBoxLayout(self._drawer_panel)
        dp_lay.setContentsMargins(12, 12, 12, 12)
        dp_lay.setSpacing(6)

        dp_hdr = QHBoxLayout()
        dp_title = QLabel("التنقل السريع")
        dp_title.setStyleSheet("font-size:15px; font-weight:800; color:#0F172A;")
        self._btn_drawer_pin = QPushButton("📌")
        self._btn_drawer_pin.setFixedSize(30, 30)
        self._btn_drawer_pin.setCheckable(True)
        self._btn_drawer_pin.setToolTip("تثبيت القائمة / إخفاء تلقائي")
        self._btn_drawer_pin.setStyleSheet("padding:2px; font-size:13px;")
        self._btn_drawer_pin.toggled.connect(self._on_drawer_pin_toggled)
        btn_dp_close = QPushButton("×")
        btn_dp_close.setFixedSize(30, 30)
        btn_dp_close.setStyleSheet("padding:0px; font-size:16px; font-weight:700;")
        btn_dp_close.clicked.connect(self._close_auto_drawer)
        dp_hdr.addWidget(dp_title)
        dp_hdr.addStretch(1)
        dp_hdr.addWidget(self._btn_drawer_pin)
        dp_hdr.addWidget(btn_dp_close)
        dp_lay.addLayout(dp_hdr)

        sep_dp = QFrame()
        sep_dp.setFrameShape(QFrame.Shape.HLine)
        sep_dp.setStyleSheet("color:#E2E8F0;")
        dp_lay.addWidget(sep_dp)

        self.nav_btns: dict[str, QPushButton] = {}
        self.nav_warehouse_btn: Optional[QPushButton] = None
        self.nav_production_stock_btn: Optional[QPushButton] = None
        for key_id, txt, slot in [
            ("all", "🏠  عرض جميع الطلبات", self.clear_search),
            ("alerts", "🔔  فحص التنبيهات", lambda: self.check_alerts(show_popup=True)),
            ("warehouse", "📦  المخزن والتركيبات", self.open_warehouse),
            ("production_stock", "🏭  الإنتاج المخزني", self.open_production_stock),
            ("stats", "📊  التقارير والإحصائيات", self.open_stats),
            ("users_admin", "👥  الحسابات والصلاحيات", self.open_users_admin),
            ("cloud_sync", "☁️  إعدادات المزامنة", self.open_cloud_sync),
        ]:
            b = QPushButton(txt)
            b.setObjectName("DrawerNavBtn")
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            def _make_cb(fn=slot):
                def _cb() -> None:
                    if not self._drawer_pinned:
                        self._close_auto_drawer()
                    fn()
                return _cb
            b.clicked.connect(_make_cb())
            self.nav_btns[key_id] = b
            if key_id == "warehouse":
                self.nav_warehouse_btn = b
            if key_id == "production_stock":
                self.nav_production_stock_btn = b
            dp_lay.addWidget(b)

        dp_lay.addStretch(1)

        btn_switch_d = QPushButton("🔄  تبديل المستخدم")
        btn_switch_d.setObjectName("DrawerNavBtn")
        btn_switch_d.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_switch_d.clicked.connect(lambda: (self._close_auto_drawer(), self.switch_user()))
        dp_lay.addWidget(btn_switch_d)

        dp_tip = QLabel("تقفل تلقائياً عند إبعاد الماوس")
        dp_tip.setAlignment(Qt.AlignmentFlag.AlignCenter)
        dp_tip.setStyleSheet("font-size:11px; color:#94A3B8; padding-top:4px;")
        dp_lay.addWidget(dp_tip)

        QTimer.singleShot(0, self._reposition_auto_drawer)

    def _reposition_auto_drawer(self) -> None:
        if not hasattr(self, "_central_widget") or not hasattr(self, "_drawer_handle"):
            return
        ch = self._central_widget.height()
        top_y = 62
        avail_h = max(240, ch - top_y - 12)
        hy = top_y + max(10, (avail_h - self._drawer_handle.height()) // 3)
        self._drawer_handle.move(0, hy)
        self._drawer_handle.raise_()
        self._drawer_panel.setGeometry(0, top_y, 248, avail_h)
        if self._drawer_open:
            self._drawer_panel.raise_()

    def _open_auto_drawer(self) -> None:
        self._drawer_close_timer.stop()
        self._drawer_open = True
        self._reposition_auto_drawer()
        self._drawer_panel.show()
        self._drawer_panel.raise_()

    def _close_auto_drawer(self) -> None:
        self._drawer_close_timer.stop()
        if self._drawer_pinned:
            return
        self._drawer_open = False
        self._drawer_panel.hide()
        self._drawer_handle.raise_()

    def _toggle_auto_drawer(self) -> None:
        if self._drawer_open and not self._drawer_pinned:
            self._close_auto_drawer()
        else:
            self._open_auto_drawer()

    def _toggle_kpi_strip(self) -> None:
        if not hasattr(self, "_kpi_strip"):
            return
        next_vis = not self._kpi_strip.isVisible()
        self._kpi_strip.setVisible(next_vis)
        self.db.set_setting("kpi_strip_hidden", "0" if next_vis else "1")
        if hasattr(self, "btn_toggle_kpi"):
            self.btn_toggle_kpi.setText("إخفاء الدوائر" if next_vis else "إظهار الدوائر")

    def _on_drawer_pin_toggled(self, checked: bool) -> None:
        self._drawer_pinned = checked
        self._btn_drawer_pin.setStyleSheet(
            "padding:2px; font-size:13px; background:#CCFBF1; border:1px solid #0F766E; border-radius:4px;"
            if checked
            else "padding:2px; font-size:13px;"
        )
        if checked:
            self._open_auto_drawer()

    def _auto_close_drawer_if_outside(self) -> None:
        if self._drawer_pinned or not self._drawer_open:
            return
        if not self._drawer_panel.underMouse() and not self._drawer_handle.underMouse():
            self._close_auto_drawer()

    def eventFilter(self, obj, event) -> bool:
        if hasattr(self, "_drawer_handle") and obj in (self._drawer_handle, self._drawer_panel):
            if event.type() == QEvent.Type.Enter:
                self._drawer_close_timer.stop()
                if not self._drawer_open:
                    self._open_auto_drawer()
            elif event.type() == QEvent.Type.Leave:
                if not self._drawer_pinned:
                    self._drawer_close_timer.start()
        return super().eventFilter(obj, event)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._reposition_auto_drawer()

    def _build_table_card(self) -> QFrame:
        card = QFrame()
        card.setObjectName("Card")
        v = QVBoxLayout(card)
        v.setContentsMargins(12, 12, 12, 12)
        v.setSpacing(10)

        top = QHBoxLayout()
        top.setSpacing(6)
        self._current_sort_mode = "order_no_desc"
        self._status_counts_cache: dict[str, int] = {}

        self.btn_status_filter = QPushButton("الحالة: الكل ▾")
        self.btn_status_filter.setObjectName("FilterTab")
        self.btn_status_filter.setProperty("active", True)
        self.btn_status_filter.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_status_filter.clicked.connect(self._open_status_menu)
        top.addWidget(self.btn_status_filter)

        self.btn_sort_menu = QPushButton("⇅")
        self.btn_sort_menu.setObjectName("FilterTab")
        self.btn_sort_menu.setFixedWidth(36)
        self.btn_sort_menu.setToolTip("ترتيب الطلبات")
        self.btn_sort_menu.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_sort_menu.clicked.connect(self._open_sort_menu)
        top.addWidget(self.btn_sort_menu)

        self.btn_columns = QPushButton("الأعمدة ▾")
        self.btn_columns.setObjectName("FilterTab")
        self.btn_columns.setToolTip("إظهار أو إخفاء الأعمدة وإعادة الترتيب الافتراضي (يمكنك أيضاً سحب الأعمدة بالماوس)")
        self.btn_columns.clicked.connect(self._open_columns_menu)
        top.addWidget(self.btn_columns)

        top.addStretch(1)
        self.alert_banner = QPushButton("لا توجد تنبيهات - كلشي تمام")
        self.alert_banner.setObjectName("AlertBanner")
        self.alert_banner.setProperty("ok", True)
        self.alert_banner.clicked.connect(lambda: self.check_alerts(show_popup=True))
        top.addWidget(self.alert_banner)
        v.addLayout(top)

        self._orders_col_hidden: set[str] = set()
        self._suppress_col_save = False

        self.table = QTableWidget(0, len(ORDERS_TABLE_COLUMNS))
        self.table.setHorizontalHeaderLabels([c[1] for c in ORDERS_TABLE_COLUMNS])
        self.table.setItemDelegate(_OrderTableDelegate(self.table))
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setDragEnabled(False)
        self.table.setDragDropMode(QAbstractItemView.DragDropMode.NoDragDrop)
        self.table.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(46)
        self.table.setAlternatingRowColors(False)
        hdr = _StageHeaderView(Qt.Orientation.Horizontal, self.table)
        self.table.setHorizontalHeader(hdr)
        hdr.setFixedHeight(48)
        hdr.setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        hdr.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        hdr.setSectionsMovable(True)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        for c_i, (_ck, _clbl, c_w, _locked) in enumerate(ORDERS_TABLE_COLUMNS):
            if c_i != 1:
                self.table.setColumnWidth(c_i, c_w)
        self._load_orders_table_prefs()
        hdr.sectionMoved.connect(self._on_orders_col_moved)
        hdr.sectionResized.connect(self._on_orders_col_resized)

        self.table.cellPressed.connect(self.on_row_clicked)
        self.table.cellClicked.connect(self.on_row_clicked)
        self.table.cellDoubleClicked.connect(self.on_row_double_clicked)
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.on_table_context_menu)
        v.addWidget(self.table, 1)

        self.table_footer_lbl = QLabel("نقرتين للتفاصيل · كليك يمين للإجراءات · اسحب عناوين الأعمدة لتغيير ترتيبها أو استخدم زر «الأعمدة»")
        self.table_footer_lbl.setObjectName("StatLabel")
        v.addWidget(self.table_footer_lbl)
        return card

    def _load_orders_table_prefs(self) -> None:
        self._suppress_col_save = True
        try:
            col_keys = [c[0] for c in ORDERS_TABLE_COLUMNS]
            locked_keys = {c[0] for c in ORDERS_TABLE_COLUMNS if c[3]}
            raw_hidden = self.db.get_setting("orders_col_hidden_v2", "")
            self._orders_col_hidden = set()
            if raw_hidden:
                try:
                    arr_h = json.loads(raw_hidden)
                    if isinstance(arr_h, list):
                        self._orders_col_hidden = {str(x) for x in arr_h if str(x) in col_keys and str(x) not in locked_keys}
                except Exception:
                    pass
            raw_widths = self.db.get_setting("orders_col_widths_v2", "")
            if raw_widths:
                try:
                    w_map = json.loads(raw_widths)
                    if isinstance(w_map, dict):
                        for idx, (ck, _lbl, _dw, _lk) in enumerate(ORDERS_TABLE_COLUMNS):
                            if idx != 1 and ck in w_map:
                                wv = _to_int(w_map[ck])
                                if 42 <= wv <= 600:
                                    self.table.setColumnWidth(idx, wv)
                except Exception:
                    pass
            raw_order = self.db.get_setting("orders_col_order_v2", "")
            hdr = self.table.horizontalHeader()
            if raw_order:
                try:
                    arr_o = json.loads(raw_order)
                    if isinstance(arr_o, list):
                        desired = [str(k) for k in arr_o if str(k) in col_keys]
                        for k in col_keys:
                            if k not in desired:
                                desired.append(k)
                        for target_vis, k in enumerate(desired):
                            logical_idx = col_keys.index(k)
                            cur_vis = hdr.visualIndex(logical_idx)
                            if cur_vis != target_vis:
                                hdr.moveSection(cur_vis, target_vis)
                except Exception:
                    pass
            for idx, (ck, _lbl, _dw, locked) in enumerate(ORDERS_TABLE_COLUMNS):
                if ck == "remaining":
                    continue
                self.table.setColumnHidden(idx, (not locked) and (ck in self._orders_col_hidden))
        finally:
            self._suppress_col_save = False

    def _save_orders_table_prefs(self) -> None:
        if self._suppress_col_save:
            return
        hdr = self.table.horizontalHeader()
        col_keys = [c[0] for c in ORDERS_TABLE_COLUMNS]
        order = [col_keys[hdr.logicalIndex(v)] for v in range(hdr.count())]
        widths = {
            ck: self.table.columnWidth(idx)
            for idx, (ck, _lbl, _dw, _lk) in enumerate(ORDERS_TABLE_COLUMNS)
            if idx != 1
        }
        self.db.set_setting("orders_col_order_v2", json.dumps(order, ensure_ascii=False))
        self.db.set_setting("orders_col_hidden_v2", json.dumps(sorted(self._orders_col_hidden), ensure_ascii=False))
        self.db.set_setting("orders_col_widths_v2", json.dumps(widths, ensure_ascii=False))

    def _on_orders_col_moved(self, _logical: int, _old_v: int, _new_v: int) -> None:
        self._save_orders_table_prefs()
        self.table.viewport().update()

    def _on_orders_col_resized(self, _logical: int, _old_s: int, _new_s: int) -> None:
        self._save_orders_table_prefs()

    def _open_columns_menu(self) -> None:
        menu = QMenu(self)
        show_fin = self.has_perm("finance_view")
        for idx, (ck, lbl, _dw, locked) in enumerate(ORDERS_TABLE_COLUMNS):
            clean_lbl = lbl.replace("\n", " ")
            act = menu.addAction(clean_lbl)
            act.setCheckable(True)
            is_vis = (not self.table.isColumnHidden(idx))
            act.setChecked(is_vis)
            if locked or (ck == "remaining" and not show_fin):
                act.setEnabled(False)
            else:
                act.triggered.connect(lambda checked, c_key=ck, c_idx=idx: self._toggle_orders_column(c_key, c_idx, checked))
        menu.addSeparator()
        act_reset = menu.addAction("إظهار الكل وإعادة الترتيب الافتراضي")
        act_reset.triggered.connect(self._reset_orders_columns)
        menu.exec(self.btn_columns.mapToGlobal(QPoint(0, self.btn_columns.height())))

    def _toggle_orders_column(self, col_key: str, col_idx: int, visible: bool) -> None:
        if visible:
            self._orders_col_hidden.discard(col_key)
        else:
            self._orders_col_hidden.add(col_key)
        self.table.setColumnHidden(col_idx, not visible)
        self._save_orders_table_prefs()
        self.table.viewport().update()

    def _reset_orders_columns(self) -> None:
        self._suppress_col_save = True
        try:
            self._orders_col_hidden.clear()
            hdr = self.table.horizontalHeader()
            for idx, (ck, _lbl, c_w, _lk) in enumerate(ORDERS_TABLE_COLUMNS):
                cur_vis = hdr.visualIndex(idx)
                if cur_vis != idx:
                    hdr.moveSection(cur_vis, idx)
                if idx != 1:
                    self.table.setColumnWidth(idx, c_w)
                if ck == "remaining":
                    self.table.setColumnHidden(idx, not self.has_perm("finance_view"))
                else:
                    self.table.setColumnHidden(idx, False)
        finally:
            self._suppress_col_save = False
        self._save_orders_table_prefs()
        self.table.viewport().update()

    def check_alerts(self, show_popup: bool = False) -> dict[str, tuple[str, str]]:
        today = date.today()
        self.db.cur.execute(
            "SELECT order_no,customer,delivery_date,doors_count,jargouba_count,kafarat_count,"
            "doors_received,jargouba_received,kafarat_received,siraj_sold,price,jargouba_price,kafarat_price,"
            "maliya,maliya_count,maliya_price,paid,paid_currency,exchange_rate FROM orders"
        )
        soon_rows: list[dict] = []
        late_rows: list[dict] = []
        siraj_rows: list[dict] = []
        amap: dict[str, tuple[str, str]] = {}

        for (
            ono, cust, dele, dc, jc, kc, dg, jg, kg, ssold,
            prc, jprc, kprc, mal, mc, mp, paid_v, pcurr, prate
        ) in self.db.cur.fetchall():
            dn, jn, kn = _to_int(dc), _to_int(jc), _to_int(kc)
            dgot, jgot, kgot = _to_int(dg), _to_int(jg), _to_int(kg)
            rem_pieces = max(0, (dn - dgot) + (jn - jgot) + (kn - kgot))
            if is_fully_received(dn, jn, kn, dgot, jgot, kgot):
                if _to_int(ssold) == 0:
                    mal_sub = 0.0 if str(mal).strip() == "لا" else _to_float(mp) * _to_float(mc)
                    tot_usd = _to_float(prc) * dn + _to_float(jprc) * jn + _to_float(kprc) * kn + mal_sub
                    rt = _to_float(prate or 1500) or 1500.0
                    paid_usd = _to_float(paid_v) if str(pcurr or "").strip() == "$" else (_to_float(paid_v) / rt)
                    siraj_rows.append({
                        "order_no": str(ono),
                        "customer": str(cust or ""),
                        "total_usd": tot_usd,
                        "paid_usd": paid_usd,
                    })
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
                soon_rows.append({
                    "order_no": str(ono),
                    "customer": str(cust or ""),
                    "delivery_date": str(dele or ""),
                    "rem_pieces": rem_pieces,
                    "alert_txt": txt,
                })
                amap[str(ono)] = (txt, "yellow")
            elif diff <= -2:
                txt = f"متأخر {-diff} أيام!"
                late_rows.append({
                    "order_no": str(ono),
                    "customer": str(cust or ""),
                    "delivery_date": str(dele or ""),
                    "rem_pieces": rem_pieces,
                    "alert_txt": txt,
                })
                amap[str(ono)] = (txt, "red")
            elif diff == -1:
                txt = "متأخر يوم واحد"
                soon_rows.append({
                    "order_no": str(ono),
                    "customer": str(cust or ""),
                    "delivery_date": str(dele or ""),
                    "rem_pieces": rem_pieces,
                    "alert_txt": txt,
                })
                amap[str(ono)] = (txt, "yellow")

        wh_crit = self.db.get_critical_warehouse_items()
        self._siraj_count_cache = len(siraj_rows)

        if siraj_rows or late_rows:
            parts: list[str] = []
            if siraj_rows:
                parts.append(f"{len(siraj_rows)} للسراج")
            if late_rows:
                parts.append(f"{len(late_rows)} متأخر")
            if soon_rows:
                parts.append(f"{len(soon_rows)} قريب")
            self.alert_banner.setText("تنبيه: " + " · ".join(parts))
            self.alert_banner.setProperty("ok", False)
            self.alert_banner.setProperty("warn", False)
        elif soon_rows or wh_crit:
            parts2 = []
            if soon_rows:
                parts2.append(f"{len(soon_rows)} قريب التسليم")
            if wh_crit:
                parts2.append(f"{len(wh_crit)} مخزن حرج")
            self.alert_banner.setText("تنبيه: " + " · ".join(parts2))
            self.alert_banner.setProperty("ok", False)
            self.alert_banner.setProperty("warn", True)
        else:
            self.alert_banner.setText("لا توجد تنبيهات - كلشي تمام")
            self.alert_banner.setProperty("ok", True)
            self.alert_banner.setProperty("warn", False)

        self.alert_banner.style().unpolish(self.alert_banner)
        self.alert_banner.style().polish(self.alert_banner)

        if show_popup:
            if not self.has_perm("alerts"):
                QMessageBox.warning(self, "صلاحيات", "ليس لديك صلاحية فتح مركز التنبيهات.")
                return amap
            AlertsDialog(late_rows, soon_rows, siraj_rows, wh_crit, self).exec()
        return amap

    def _status_menu_items(self) -> list[tuple[str, str]]:
        return [
            ("all", "الكل"),
            ("not_started", "جديد (لم يبدأ)"),
            ("in_progress", "قيد التصنيع (جزئي)"),
            ("finished_prod", "الإنتاج التام (مخزن مؤقت)"),
            ("partial_deliv", "تسليم جزئي"),
            ("completed", "مستلم بالكامل"),
            ("overdue", "متأخرة"),
            ("upcoming", "قريبة التسليم"),
            ("siraj_pending", "بانتظار السراج"),
        ]

    def _update_status_button_label(self) -> None:
        if not hasattr(self, "btn_status_filter"):
            return
        labels = dict(self._status_menu_items())
        lbl = labels.get(self.current_status_filter, "الكل")
        cnt = self._status_counts_cache.get(self.current_status_filter, 0)
        self.btn_status_filter.setText(f"الحالة: {lbl} ({cnt}) ▾")

    def _open_status_menu(self) -> None:
        menu = QMenu(self)
        for k, lbl in self._status_menu_items():
            cnt = self._status_counts_cache.get(k, 0)
            act = QAction(f"{lbl} ({cnt})", self)
            act.setCheckable(True)
            act.setChecked(self.current_status_filter == k)
            act.triggered.connect(lambda _=False, key=k: self.set_status_filter(key))
            menu.addAction(act)
        menu.exec(self.btn_status_filter.mapToGlobal(QPoint(0, self.btn_status_filter.height())))

    def _open_sort_menu(self) -> None:
        menu = QMenu(self)
        for mode, lbl in [
            ("order_no_desc", "رقم الطلب (الأحدث أولاً)"),
            ("order_no_asc", "رقم الطلب (الأقدم أولاً)"),
            ("order_date_desc", "تاريخ الطلب (الأحدث أولاً)"),
            ("updated_at_desc", "آخر تحديث (الأحدث تعديلاً)"),
            ("delivery_date_asc", "موعد التسليم (الأقرب أولاً)"),
        ]:
            act = QAction(lbl, self)
            act.setCheckable(True)
            act.setChecked(getattr(self, "_current_sort_mode", "order_no_desc") == mode)
            act.triggered.connect(lambda _=False, m_id=mode: self._set_sort_mode(m_id))
            menu.addAction(act)
        menu.exec(self.btn_sort_menu.mapToGlobal(QPoint(0, self.btn_sort_menu.height())))

    def _set_sort_mode(self, mode: str) -> None:
        self._current_sort_mode = mode
        self.refresh()

    def _open_user_menu(self) -> None:
        role = str(self.current_user.get("role") or "custom")
        rlabel = ROLE_LABELS.get(role, role).split("(")[0].strip()
        menu = QMenu(self)
        info = QAction(f"{self.current_user.get('full_name') or self.current_user.get('username')} · {rlabel}", self)
        info.setEnabled(False)
        menu.addAction(info)
        menu.addSeparator()
        act_prof = QAction("👤  حسابي (الاسم / الصورة / كلمة المرور)", self)
        act_prof.triggered.connect(self.open_own_profile)
        act_sw = QAction("🔄  تبديل المستخدم", self)
        act_sw.triggered.connect(self.switch_user)
        menu.addAction(act_prof)
        menu.addAction(act_sw)
        menu.exec(self.user_avatar_btn.mapToGlobal(QPoint(0, self.user_avatar_btn.height())))

    def open_own_profile(self) -> None:
        dlg = _UserProfileDialog(self.db, self.current_user, self)
        if dlg.exec() == QDialog.DialogCode.Accepted and dlg.saved:
            self.current_user.update(dlg.current_user)
            self._apply_permissions()
            self._schedule_auto_sync()
        else:
            # Even if canceled after changing local avatar, refresh badge immediately
            self._apply_permissions()

    def set_status_filter(self, key: str) -> None:
        self.current_status_filter = key
        self._update_status_button_label()
        self.refresh()

    def clear_search(self) -> None:
        self.search_entry.clear()
        self.date_filter_btn.clear_filter()
        self.set_status_filter("all")

    def _build_filter(self) -> tuple[str, list[str]]:
        search = self.search_entry.text().strip()
        exact_d, month, year = self.date_filter_btn.get_parts()
        conds: list[str] = []
        params: list[str] = []
        if search:
            conds.append("(order_no = ? OR customer LIKE ? OR phone LIKE ?)")
            params += [search, f"%{search}%", f"%{search}%"]
        if exact_d:
            conds.append("(order_date LIKE ? OR mfg_date LIKE ?)")
            params += [f"{exact_d}%", f"{exact_d}%"]
        elif month:
            conds.append("(order_date LIKE ? OR mfg_date LIKE ?)")
            params += [f"{month}%", f"{month}%"]
        elif year:
            conds.append("(order_date LIKE ? OR mfg_date LIKE ?)")
            params += [f"{year}%", f"{year}%"]
        where = " WHERE " + " AND ".join(conds) if conds else ""
        return where, params

    def _selected_order_no(self) -> str:
        row = self.table.currentRow()
        if not (0 <= row < len(self.visible_order_nos)):
            sel_model = self.table.selectionModel()
            if sel_model is not None:
                sel_rows = sel_model.selectedRows()
                if sel_rows:
                    row = sel_rows[0].row()
        if 0 <= row < len(self.visible_order_nos):
            return self.visible_order_nos[row]
        return ""

    def refresh(self, select_order_no: Optional[str] = None) -> None:
        prev_ono = select_order_no if select_order_no is not None else self._selected_order_no()
        scroll_val = self.table.verticalScrollBar().value()

        alerts = self.check_alerts(show_popup=False)
        where, params = self._build_filter()

        prod_map: dict[str, tuple[int, int, int]] = {}
        for p_ono, p_d, p_j, p_k in self.db.cur.execute(
            "SELECT order_no, COALESCE(SUM(doors_qty),0), COALESCE(SUM(jargouba_qty),0), COALESCE(SUM(kafarat_qty),0) "
            "FROM production_logs GROUP BY order_no"
        ).fetchall():
            prod_map[str(p_ono)] = (_to_int(p_d), _to_int(p_j), _to_int(p_k))

        q = (
            "SELECT id,order_no,customer,phone,governorate,measure,model,color,"
            "doors_count,jargouba_count,kafarat_count,"
            "doors_received,jargouba_received,kafarat_received,order_date,delivery_date,receiver,"
            "remaining,siraj_sold,siraj_invoice_no,updated_at,"
            "price,jargouba_price,kafarat_price,maliya,maliya_count,maliya_price "
            f"FROM orders{where}"
        )
        self.db.cur.execute(q, params)
        rows = self.db.cur.fetchall()

        sort_mode = getattr(self, "_current_sort_mode", "order_no_desc")

        def _ono_key(row_t: tuple) -> tuple[int, int, str, int]:
            oid_v = _to_int(row_t[0])
            s_v = str(row_t[1] or "").strip()
            if s_v.isdigit():
                return (1, int(s_v), s_v, oid_v)
            return (0, 0, s_v, oid_v)

        if sort_mode == "order_no_asc":
            rows.sort(key=_ono_key)
        elif sort_mode == "order_date_desc":
            rows.sort(key=lambda r: (str(r[14] or ""), _ono_key(r)), reverse=True)
        elif sort_mode == "updated_at_desc":
            rows.sort(key=lambda r: (str(r[20] or r[14] or ""), _ono_key(r)), reverse=True)
        elif sort_mode == "delivery_date_asc":
            rows.sort(key=lambda r: (str(r[15] or "9999-99-99"), str(r[14] or ""), str(r[1] or "")))
        else:
            # order_no_desc (افتراضي — يضمن بقاء الطلبات الجديدة في الأعلى وثبات الترتيب عند تعديل الإنتاج)
            rows.sort(key=_ono_key, reverse=True)

        show_fin = self.has_perm("finance_view")
        rem_hidden = (not show_fin) or ("remaining" in getattr(self, "_orders_col_hidden", set()))
        self.table.setColumnHidden(ORDERS_REM_COL_IDX, rem_hidden)

        # Compute exact international ERP counts for status dropdown + Donut KPIs
        st_counts = {
            "all": len(rows),
            "not_started": 0,
            "in_progress": 0,
            "finished_prod": 0,
            "partial_deliv": 0,
            "completed": 0,
            "overdue": 0,
            "upcoming": 0,
            "siraj_pending": 0,
        }
        for row_c in rows:
            ono_c = str(row_c[1])
            dn_c, jn_c, kn_c = _to_int(row_c[8]), _to_int(row_c[9]), _to_int(row_c[10])
            dg_c, jg_c, kg_c = _to_int(row_c[11]), _to_int(row_c[12]), _to_int(row_c[13])
            ssold_c = _to_int(row_c[18]) == 1
            dp_c, jp_c, kp_c = prod_map.get(ono_c, (0, 0, 0))
            has_p_c = (dp_c > 0 or jp_c > 0 or kp_c > 0)
            all_p_c = (dn_c > 0 or jn_c > 0 or kn_c > 0) and dp_c >= dn_c and jp_c >= jn_c and kp_c >= kn_c
            f_rec_c = is_fully_received(dn_c, jn_c, kn_c, dg_c, jg_c, kg_c)
            has_d_c = (dg_c > 0 or jg_c > 0 or kg_c > 0)
            if not has_p_c and not f_rec_c:
                st_counts["not_started"] += 1
            if has_p_c and not all_p_c and not f_rec_c:
                st_counts["in_progress"] += 1
            if all_p_c and not f_rec_c:
                st_counts["finished_prod"] += 1
            if has_d_c and not f_rec_c:
                st_counts["partial_deliv"] += 1
            if f_rec_c:
                st_counts["completed"] += 1
                if not ssold_c:
                    st_counts["siraj_pending"] += 1
            else:
                _, tg_c = alerts.get(ono_c, ("-", "ok"))
                if tg_c == "red":
                    st_counts["overdue"] += 1
                elif tg_c == "yellow":
                    st_counts["upcoming"] += 1
        self._status_counts_cache = st_counts
        self._update_status_button_label()

        # 3 calm status colors for the mobile-style leading stripe
        stripe_palette = {
            "green": "#059669",   # مكتمل / مستلم / إنتاج تام مكتمل
            "red": "#DC2626",     # متأخر عن موعد التسليم
            "yellow": "#D97706",  # قيد التصنيع / قريب التسليم
            "siraj": "#D97706",   # بانتظار البيع بالسراج
        }

        filtered: list[tuple[tuple, str, str, float]] = []
        tot_prod_d = 0
        tot_prod_j = 0
        tot_prod_k = 0
        tot_rem_usd = 0.0

        for row in rows:
            (
                _oid, ono, cust, phone, gov, meas, mod, col,
                dc, jc, kc, dg, jg, kg, odate, dele, recv,
                rem_usd, ssold, sinv, _upd,
                _prc, _jprc, _kprc, _mal, _mc, _mp,
            ) = row
            dn, jn, kn = _to_int(dc), _to_int(jc), _to_int(kc)
            dgot, jgot, kgot = _to_int(dg), _to_int(jg), _to_int(kg)
            dp, jp_cnt, kp_cnt = prod_map.get(str(ono), (0, 0, 0))
            has_prod = (dp > 0 or jp_cnt > 0 or kp_cnt > 0)
            all_prod_done = (
                (dn > 0 or jn > 0 or kn > 0)
                and dp >= dn and jp_cnt >= jn and kp_cnt >= kn
            )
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

            has_deliv = (dgot > 0 or jgot > 0 or kgot > 0)
            if self.current_status_filter == "not_started" and (has_prod or fully_rec):
                continue
            if self.current_status_filter == "in_progress" and not (has_prod and not all_prod_done and not fully_rec):
                continue
            if self.current_status_filter == "finished_prod" and not (all_prod_done and not fully_rec):
                continue
            if self.current_status_filter == "partial_deliv" and not (has_deliv and not fully_rec):
                continue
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
            if str(gov or "").strip():
                cust_disp += f" · {str(gov).strip()}"
            phone_disp = str(phone or "").strip() or "-"

            spec_parts = [p for p in [str(meas or "").strip(), str(mod or "").strip(), str(col or "").strip()] if p]
            spec_disp = " · ".join(spec_parts) or "-"

            def _fmt_n(v: int) -> str:
                return str(v) if v > 0 else "—"

            dates_cell = f"{str(odate or '-')}\n← {str(dele or '-')}"

            # Two-track ERP status display: Production line + Delivery line
            prod_line = "إنتاج تام ✅" if all_prod_done else ("قيد التصنيع" if has_prod else "لم يبدأ")
            if is_siraj_sold:
                inv_part = f" #{sinv}" if str(sinv or "").strip() else ""
                status_cell = f"مستلم بالكامل ✅\nمباع بالسراج{inv_part}"
            elif fully_rec:
                status_cell = f"مستلم بالكامل ✅\nيجب البيع بالسراج ⚠️"
            elif has_deliv:
                deliv_line = f"تسليم جزئي · {atxt}" if tag == "red" else "تسليم جزئي"
                status_cell = f"{prod_line}\n{deliv_line}"
            else:
                status_cell = f"{prod_line}\n{atxt}" if atxt not in ("-", "قيد التصنيع") else f"{prod_line}\nلم يُسلّم"

            rem_f = _to_float(rem_usd)
            rem_cell = f"${rem_f:,.2f}" if show_fin else "-"
            tot_prod_d += dp
            tot_prod_j += jp_cnt
            tot_prod_k += kp_cnt
            tot_rem_usd += rem_f

            row_stripe_tag = "green" if (self.current_status_filter == "finished_prod" and all_prod_done) else tag
            filtered.append((
                (
                    ono, cust_disp, phone_disp, spec_disp,
                    _fmt_n(dn), _fmt_n(jn), _fmt_n(kn),
                    _fmt_n(dp), _fmt_n(jp_cnt), _fmt_n(kp_cnt),
                    _fmt_n(dgot), _fmt_n(jgot), _fmt_n(kgot),
                    dates_cell, status_cell, rem_cell,
                ),
                row_stripe_tag,
                str(ono),
                rem_f,
            ))

        self.table.setRowCount(len(filtered))
        self.visible_order_nos = []
        restore_row = -1
        for r_idx, (vals, tag, ono_str, rem_f) in enumerate(filtered):
            self.visible_order_nos.append(ono_str)
            if prev_ono and ono_str == prev_ono:
                restore_row = r_idx

            if tag == "red":
                base_bg = "#FFF5F5"
            elif tag == "green":
                base_bg = "#F7FEF9"
            else:
                base_bg = "#FFFFFF" if (r_idx % 2 == 0) else "#F8FAFC"

            stripe_hex = stripe_palette.get(tag, "#D97706")
            for c_idx, val in enumerate(vals):
                item = QTableWidgetItem(str(val or ""))
                ck = ORDERS_TABLE_COLUMNS[c_idx][0]
                g_style = ORDERS_COL_GROUP_STYLE.get(ck)
                if g_style and tag not in ("red", "green"):
                    cell_bg = g_style[3]
                else:
                    cell_bg = base_bg
                item.setData(_OrderTableDelegate.ROLE_BG, cell_bg)
                item.setData(_OrderTableDelegate.ROLE_STRIPE, stripe_hex)
                if c_idx != 1:
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if g_style:
                    val_str = str(val or "")
                    if val_str == "—":
                        item.setForeground(QColor("#CBD5E1"))
                    elif ck.startswith("prod_"):
                        item.setForeground(QColor("#92400E") if self.current_status_filter != "finished_prod" else QColor("#047857"))
                        f_p = item.font()
                        f_p.setBold(True)
                        item.setFont(f_p)
                    elif ck.startswith("deliv_"):
                        item.setForeground(QColor("#065F46"))
                        f_d = item.font()
                        f_d.setBold(True)
                        item.setFont(f_d)
                    else:
                        item.setForeground(QColor("#1E3A8A"))
                        f_q = item.font()
                        f_q.setBold(True)
                        item.setFont(f_q)
                if c_idx == ORDERS_REM_COL_IDX and show_fin:
                    item.setForeground(QColor("#B91C1C") if rem_f > 0.01 else QColor("#047857"))
                    f_bold = item.font()
                    f_bold.setBold(True)
                    item.setFont(f_bold)
                if c_idx == ORDERS_STATUS_COL_IDX:
                    item.setForeground(QColor("#991B1B") if tag == "red" else (QColor("#065F46") if tag == "green" else QColor("#92400E")))
                self.table.setItem(r_idx, c_idx, item)

        if restore_row >= 0:
            self.table.selectRow(restore_row)
        self.table.verticalScrollBar().setValue(scroll_val)

        fin_summary = f"  |  المتبقي الكلي: ${tot_rem_usd:,.2f}" if show_fin else ""
        self.table_footer_lbl.setText(
            f"المعروض: {len(filtered)} طلب  |  إجمالي المصنّع: {tot_prod_d} باب · {tot_prod_j} جرجوبة · {tot_prod_k} كفر{fin_summary}"
            "   ·   الأزرق: الطلب · الكهرماني: التصنيع · الأخضر: التسليم"
        )

        # Update top Donut Ring KPI summary cards
        if hasattr(self, "kpi_total_card"):
            total_n = len(rows)
            denom = float(max(1, total_n))
            kpi_act = 0
            kpi_late = 0
            kpi_full_prod = 0
            kpi_rem_all = 0.0
            kpi_tot_usd_all = 0.0
            for r_k in rows:
                ono_k = str(r_k[1])
                dn_k, jn_k, kn_k = _to_int(r_k[8]), _to_int(r_k[9]), _to_int(r_k[10])
                dg_k, jg_k, kg_k = _to_int(r_k[11]), _to_int(r_k[12]), _to_int(r_k[13])
                dp_k, jp_k, kp_k = prod_map.get(ono_k, (0, 0, 0))
                if (dn_k > 0 or jn_k > 0 or kn_k > 0) and dp_k >= dn_k and jp_k >= jn_k and kp_k >= kn_k:
                    kpi_full_prod += 1
                if not is_fully_received(dn_k, jn_k, kn_k, dg_k, jg_k, kg_k):
                    kpi_act += 1
                    _, tg_k = alerts.get(ono_k, ("-", "ok"))
                    if tg_k == "red":
                        kpi_late += 1
                rem_k = max(0.0, _to_float(r_k[17]))
                kpi_rem_all += rem_k
                prc_k, jprc_k, kprc_k = _to_float(r_k[21]), _to_float(r_k[22]), _to_float(r_k[23])
                mal_k, mc_k, mp_k = str(r_k[24] or "").strip(), _to_float(r_k[25]), _to_float(r_k[26])
                mal_sub_k = 0.0 if mal_k == "لا" else mp_k * mc_k
                tot_k = prc_k * dn_k + jprc_k * jn_k + kprc_k * kn_k + mal_sub_k
                kpi_tot_usd_all += max(tot_k, rem_k)

            kpi_act = st_counts["in_progress"]
            kpi_full_prod = st_counts["finished_prod"]
            kpi_late = st_counts["overdue"]
            self.kpi_total_card.set_metrics(1.0 if total_n > 0 else 0.0, str(total_n), "المعروض حالياً")
            act_pct = int(round((kpi_act / denom) * 100)) if total_n > 0 else 0
            self.kpi_active_card.set_metrics(kpi_act / denom if total_n > 0 else 0.0, str(kpi_act), f"{act_pct}% جزئي")
            fp_pct = int(round((kpi_full_prod / denom) * 100)) if total_n > 0 else 0
            self.kpi_fp_card.set_metrics(kpi_full_prod / denom if total_n > 0 else 0.0, str(kpi_full_prod), f"{fp_pct}% مخزن مؤقت")
            late_pct = int(round((kpi_late / denom) * 100)) if total_n > 0 else 0
            self.kpi_overdue_card.set_metrics(kpi_late / denom if total_n > 0 else 0.0, str(kpi_late), f"{late_pct}% تحتاج متابعة")
            if show_fin:
                paid_all = max(0.0, kpi_tot_usd_all - kpi_rem_all)
                coll_ratio = (paid_all / kpi_tot_usd_all) if kpi_tot_usd_all > 0.01 else 0.0
                coll_pct = int(round(coll_ratio * 100))
                self.kpi_rem_card.set_metrics(coll_ratio, f"{coll_pct}%", "نسبة التحصيل", f"${kpi_rem_all:,.2f}")
            else:
                self.kpi_rem_card.set_metrics(0.0, "—", "مخفي", "—")

    def _fetch_order_row(self, ono: str) -> Optional[tuple]:
        self.db.cur.execute(f"SELECT {ORDERS_SELECT_COLS} FROM orders WHERE order_no=?", (ono,))
        return self.db.cur.fetchone()

    def open_new_order_dialog(self) -> None:
        if not self.has_perm("orders_edit"):
            QMessageBox.warning(self, "صلاحيات", "ليس لديك صلاحية إضافة طلب جديد.")
            return
        OrderEditorDialog(self.db, self, edit_row=None).exec()

    def open_edit_order_dialog(self, ono: Optional[str] = None) -> None:
        if not self.has_perm("orders_edit"):
            QMessageBox.warning(self, "صلاحيات", "ليس لديك صلاحية تعديل الطلبات.")
            return
        target_ono = (ono or self._selected_order_no()).strip()
        if not target_ono:
            QMessageBox.warning(self, "تنبيه", "يرجى اختيار طلب من الجدول أولاً.")
            return
        db_row = self._fetch_order_row(target_ono)
        if not db_row:
            QMessageBox.warning(self, "تنبيه", "لم يتم العثور على بيانات الطلب.")
            return
        OrderEditorDialog(self.db, self, edit_row=db_row).exec()

    def on_row_clicked(self, row: int, _col: int) -> None:
        if 0 <= row < len(self.visible_order_nos):
            sel_model = self.table.selectionModel()
            if sel_model is None or not sel_model.isRowSelected(row, self.table.rootIndex()):
                self.table.selectRow(row)
            if self.table.currentRow() != row:
                self.table.setCurrentCell(row, _col)

    def on_row_double_clicked(self, row: int, _col: int) -> None:
        if not (0 <= row < len(self.visible_order_nos)):
            return
        db_row = self._fetch_order_row(self.visible_order_nos[row])
        if not db_row:
            return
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
            d_ctx = dict(zip(DB_KEYS, list(db_row) + [""] * (len(DB_KEYS) - len(db_row))))
            is_sold = _to_int(d_ctx.get("siraj_sold")) == 1

        menu = QMenu(self)
        menu.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        act_delivery = menu.addAction("قائمة الاستلام") if self.has_perm("delivery") else None
        act_payments = menu.addAction("تسليم دفعات (سجل الدفعات)") if (self.has_perm("payments") and self.has_perm("finance_view")) else None
        act_production = menu.addAction("كمية الإنتاج من هذا الطلب") if self.has_perm("production") else None
        act_siraj = (
            menu.addAction("✅ مباع في برنامج السراج (تعديل)" if is_sold else "تأكيد البيع في برنامج السراج")
            if self.has_perm("siraj")
            else None
        )
        menu.addSeparator()
        act_edit = menu.addAction("تعديل بيانات الطلب") if self.has_perm("orders_edit") else None
        act_print_c = menu.addAction("طباعة للعميل") if (self.has_perm("print_client") and self.has_perm("finance_view")) else None
        act_print_p = menu.addAction("طباعة للإنتاج") if self.has_perm("print_prod") else None
        act_details = menu.addAction("عرض الطلب كامل مع التفاصيل")

        chosen = menu.exec(self.table.viewport().mapToGlobal(pos))
        if chosen is None:
            return
        if act_delivery is not None and chosen == act_delivery:
            self.open_delivery_for_order(ono)
        elif act_payments is not None and chosen == act_payments:
            self.open_payments_for_order(ono)
        elif act_production is not None and chosen == act_production:
            self.open_production_for_order(ono)
        elif act_siraj is not None and chosen == act_siraj:
            self.open_siraj_for_order(ono)
        elif act_edit is not None and chosen == act_edit:
            self.open_edit_order_dialog(ono)
        elif act_print_c is not None and chosen == act_print_c and db_row:
            self.show_invoice(db_row, mode="client")
        elif act_print_p is not None and chosen == act_print_p and db_row:
            self.show_invoice(db_row, mode="production")
        elif chosen == act_details and db_row:
            OrderDetailsDialog(self.db, db_row, self).exec()

    def open_payments_for_order(self, ono: str) -> None:
        db_row = self._fetch_order_row(ono)
        if not db_row:
            return
        PaymentDialog(self.db, ono, self).exec()
        self.refresh(select_order_no=ono)
        self._schedule_auto_sync()

    def open_siraj_for_order(self, ono: str) -> None:
        db_row = self._fetch_order_row(ono)
        if not db_row:
            return
        SirajSaleDialog(self.db, ono, self).exec()
        self.refresh(select_order_no=ono)
        self._schedule_auto_sync()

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
        self.refresh(select_order_no=ono)
        self._schedule_auto_sync()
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
        self.refresh(select_order_no=ono)
        self._schedule_auto_sync()

    def search_invoice(self) -> None:
        q = self.search_entry.text().strip()
        d, m, y = self.date_filter_btn.get_parts()
        if not q and not d and not m and not y:
            QMessageBox.warning(self, "بحث", "اكتب اسم العميل او رقم الفاتورة، او حدد التاريخ")
            return
        if q:
            self.db.cur.execute(f"SELECT {ORDERS_SELECT_COLS} FROM orders WHERE order_no=?", (q,))
            row_exact = self.db.cur.fetchone()
            if row_exact:
                self.refresh(select_order_no=q)
                OrderDetailsDialog(self.db, row_exact, self).exec()
                return
        self.refresh()

    def _apply_permissions(self) -> None:
        uname_disp = str(self.current_user.get("username") or "")
        fname_disp = str(self.current_user.get("full_name") or uname_disp)
        if hasattr(self, "user_avatar_btn"):
            self.user_avatar_btn.set_user(uname_disp, fname_disp)

        perm_map = {
            "alerts": self.has_perm("alerts"),
            "lists": self.has_perm("lists"),
            "stats": self.has_perm("stats"),
            "warehouse": self.has_perm("warehouse"),
            "production_stock": self.has_perm("production_stock"),
            "users_admin": self.has_perm("users_admin"),
            "cloud_sync": self.has_perm("users_admin"),
        }
        for k, vis in perm_map.items():
            if k in self.nav_btns:
                self.nav_btns[k].setVisible(vis)

        can_edit_orders = self.has_perm("orders_edit")
        can_finance = self.has_perm("finance_view")
        can_excel = self.has_perm("export_excel")
        can_admin = self.has_perm("users_admin")

        self.btn_new_order_top.setVisible(can_edit_orders)
        self.btn_edit_order.setVisible(can_edit_orders)
        if hasattr(self, "btn_excel_menu"):
            self.btn_excel_menu.setVisible(can_excel or can_admin)
            self._act_export_excel.setVisible(can_excel)
            self._act_import_excel.setVisible(can_excel and can_edit_orders)
            if hasattr(self, "_act_backup_db"):
                self._act_backup_db.setVisible(can_admin)
            if hasattr(self, "_act_restore_db"):
                self._act_restore_db.setVisible(can_admin)
        self.btn_print_client.setVisible(self.has_perm("print_client") and can_finance)
        self.btn_print_prod.setVisible(self.has_perm("print_prod"))
        if hasattr(self, "kpi_rem_card"):
            self.kpi_rem_card.setVisible(can_finance)
        if hasattr(self, "table"):
            self.table.setColumnHidden(ORDERS_REM_COL_IDX, (not can_finance) or ("remaining" in getattr(self, "_orders_col_hidden", set())))

    def backup_database(self) -> None:
        if not self.has_perm("users_admin"):
            QMessageBox.warning(self, "صلاحيات", "هذه الميزة مخصصة للمدير فقط.")
            return
        default_name = f"doors_backup_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.db"
        fp, _ = QFileDialog.getSaveFileName(
            self,
            "حفظ نسخة احتياطية من قاعدة البيانات",
            str(BASE_DIR / default_name),
            "SQLite Database (*.db);;All Files (*)",
        )
        if not fp:
            return
        try:
            sz = self.db.backup_to(Path(fp))
            kb = max(1, round(sz / 1024))
            QMessageBox.information(
                self,
                "نسخ احتياطي",
                f"تم حفظ النسخة الاحتياطية بنجاح ✅\nالحجم: {kb:,} كيلوبايت\nالمسار:\n{fp}",
            )
        except Exception as e:
            QMessageBox.critical(self, "خطأ", f"تعذّر حفظ النسخة الاحتياطية:\n{e}")

    def restore_database(self) -> None:
        if not self.has_perm("users_admin"):
            QMessageBox.warning(self, "صلاحيات", "هذه الميزة مخصصة للمدير فقط.")
            return
        ans = QMessageBox.warning(
            self,
            "استعادة نسخة احتياطية",
            "سيتم استبدال قاعدة البيانات الحالية بالنسخة التي ستختارها.\n(سيتم حفظ نسخة أمان تلقائية من البيانات الحالية قبل الاستعادة).\nهل تريد المتابعة؟",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return
        fp, _ = QFileDialog.getOpenFileName(
            self,
            "اختيار ملف النسخة الاحتياطية",
            str(BASE_DIR),
            "SQLite Database (*.db *.sqlite *.sqlite3);;All Files (*)",
        )
        if not fp:
            return
        ok, msg = self.db.restore_from(Path(fp))
        if not ok:
            QMessageBox.warning(self, "استعادة النسخة", msg)
            return
        self.refresh()
        self.refresh_warehouse_badge()
        QMessageBox.information(self, "استعادة النسخة", msg)

    def switch_user(self) -> None:
        dlg = LoginDialog(self.db, self)
        if dlg.exec() == QDialog.DialogCode.Accepted and dlg.logged_in_user:
            self.current_user = dlg.logged_in_user
            self._apply_permissions()
            self.refresh()
            self.refresh_warehouse_badge()

    def open_users_admin(self) -> None:
        if not self.has_perm("users_admin"):
            QMessageBox.warning(self, "صلاحيات", "هذه الشاشة مخصصة للمدير فقط.")
            return
        dlg = UsersAdminDialog(self.db, _to_int(self.current_user.get("id")), self)
        dlg.exec()
        if dlg.updated_current_user:
            self.current_user.update(dlg.updated_current_user)
            self._apply_permissions()
        self._schedule_auto_sync()

    def open_cloud_sync(self) -> None:
        if not self.has_perm("users_admin"):
            QMessageBox.warning(self, "صلاحيات", "إعدادات المزامنة مخصصة للمدير فقط.")
            return
        dlg = CloudSyncDialog(self.db, self)
        dlg.exec()
        if dlg.did_pull:
            self.refresh()
            self.refresh_warehouse_badge()
        if self.db.get_setting("cloud_sync_token", "") and self.db.get_setting("cloud_sync_auto", "1") == "1":
            if not self._sync_timer.isActive():
                self._sync_timer.start()
            self._update_sync_badge("online", "متصل ✅")
        elif not self.db.get_setting("cloud_sync_token", ""):
            self._sync_timer.stop()
            self._update_sync_badge("offline", "أوفلاين ⏸")
        else:
            self._sync_timer.stop()

    def open_options_editor(self) -> None:
        if not self.has_perm("lists"):
            QMessageBox.warning(self, "صلاحيات", "ليس لديك صلاحية تعديل القوائم.")
            return
        OptionsEditorDialog(self.db, self).exec()
        self._schedule_auto_sync()

    def open_stats(self) -> None:
        if not self.has_perm("stats"):
            QMessageBox.warning(self, "صلاحيات", "ليس لديك صلاحية عرض التقارير.")
            return
        StatsDialog(self.db, self, can_view_finance=self.has_perm("finance_view")).exec()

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
        if not self.has_perm("warehouse"):
            QMessageBox.warning(self, "صلاحيات", "ليس لديك صلاحية إدارة المخزن.")
            return
        WarehouseDialog(self.db, self).exec()
        self.refresh_warehouse_badge()
        self._schedule_auto_sync()

    def open_production_stock(self) -> None:
        if not self.has_perm("production_stock"):
            QMessageBox.warning(self, "صلاحيات", "ليس لديك صلاحية إدارة الإنتاج المخزني.")
            return
        ProductionStockDialog(self.db, self).exec()
        self.refresh_warehouse_badge()
        self._schedule_auto_sync()

    def show_invoice(self, row: Optional[tuple] = None, mode: str = "client") -> None:
        if mode == "client" and (not self.has_perm("print_client") or not self.has_perm("finance_view")):
            QMessageBox.warning(self, "صلاحيات", "طباعة فاتورة العميل محجوبة لحسابك.")
            return
        if row is None:
            ono_sel = self._selected_order_no()
            if not ono_sel:
                QMessageBox.warning(self, "فاتورة", "اختر طلباً من الجدول أولاً")
                return
            row = self._fetch_order_row(ono_sel)
            if not row:
                QMessageBox.warning(self, "فاتورة", "تعذّر جلب بيانات الطلب المحدد")
                return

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
                paid_iqd = 0.0
            else:
                paid_iqd = _to_float(paid_in)
                paid_usd = paid_iqd / rt
        except Exception:
            tot_usd = _to_float(price)
            paid_usd = 0.0
            paid_iqd = _to_float(paid_in)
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
                    is_p_usd = str(pcurr).strip() == "$"
                    amt_s = f"{_to_float(pamt):,.2f}" if is_p_usd else f"{_to_float(pamt):,.0f}"
                    rt_s = "-" if is_p_usd else f"{_to_float(prate):,.0f}"
                    pay_rows_html.append(
                        f"<tr><td>{idx_p}</td><td>{pdate or '-'}</td><td>{amt_s} {pcurr or ''}</td>"
                        f"<td>{rt_s}</td><td>${_to_float(pusd):,.2f}</td><td>{pnotes or '-'}</td></tr>"
                    )
                pay_tot_usd = sum(_to_float(p[5]) for p in pay_logs)
                sec_blocks.append(
                    f'<div class="batches-head"><div>سجل الدفعات المالية — طلب رقم: {ono}</div>'
                    f'<div>إجمالي المدفوع: ${pay_tot_usd:,.2f} &nbsp; | &nbsp; المتبقي: {_to_float(rem_usd):,.2f}$</div></div>'
                    '<table class="batches">'
                    '<tr><th>#</th><th>التاريخ</th><th>المبلغ المدفوع</th><th>الصرف</th><th>المعادل ($)</th><th>ملاحظات</th></tr>'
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
            is_dep_usd = str(curr).strip() == "$"
            dep_line_html = (
                f'العربون: {paid_usd:,.2f}$ &nbsp; | &nbsp; الباقي: {_to_float(rem_usd):,.2f}$'
                if is_dep_usd
                else f'العربون: {paid_iqd:,.0f} د.ع = {paid_usd:,.2f}$ (صرف {rt:,.0f}) &nbsp; | &nbsp; الباقي: {_to_float(rem_usd):,.2f}$'
            )
            finance = (
                f'<div class="finance">'
                f'<div>سعر الباب: {price}$ &nbsp; | &nbsp; سعر الجرجوبة: {jp}$ &nbsp; | &nbsp; '
                f'سعر الكفرات: {kp}$ &nbsp; | &nbsp; المالية: {mcount} × {mprice}$ = {_to_float(mcount)*_to_float(mprice):.2f}$ &nbsp; | &nbsp; '
                f'المبلغ الكلي: {tot_usd:,.2f}$</div>'
                f'<div>{dep_line_html}</div>'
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
                rem = max(0.0, tot - paid_usd)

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
                rem_usd = max(0.0, tot_usd - paid_usd)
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
    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("ataa.alwareth.doors.app")
        except Exception:
            pass

    app = QApplication(sys.argv)
    app.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
    app.setFont(QFont("Segoe UI", 12))
    app.setStyleSheet(MODERN_QSS)
    tip_pal = app.palette()
    tip_pal.setColor(QPalette.ColorRole.ToolTipBase, QColor("#0F172A"))
    tip_pal.setColor(QPalette.ColorRole.ToolTipText, QColor("#FFFFFF"))
    QToolTip.setPalette(tip_pal)
    QToolTip.setFont(QFont("Segoe UI", 10, QFont.Weight.DemiBold))

    logo_file = find_app_logo()
    if logo_file is not None:
        app.setWindowIcon(QIcon(str(logo_file)))

    db = LegacyDoorsDB()
    if db.get_users_count() == 0:
        setup_dlg = AdminSetupDialog(db)
        if setup_dlg.exec() != QDialog.DialogCode.Accepted or not setup_dlg.created_user:
            sys.exit(0)
        current_user = setup_dlg.created_user
    else:
        login_dlg = LoginDialog(db)
        if login_dlg.exec() != QDialog.DialogCode.Accepted or not login_dlg.logged_in_user:
            sys.exit(0)
        current_user = login_dlg.logged_in_user

    window = MainWindow(db=db, current_user=current_user)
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
