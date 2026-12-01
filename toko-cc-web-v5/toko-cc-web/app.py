"""Sistem Pencatatan Stok dan Penjualan Toko CC (situs lokal), versi 4.

Perintah:
    python app.py init                buat database dan akun awal (sekali saja)
    python app.py demo                isi data contoh untuk mencoba (opsional)
    python app.py                     jalankan situs
    python app.py atur-sandi NAMA     ganti kata sandi pengguna dari terminal
    python app.py cadangkan           salin database ke folder cadangan
    python app.py pulihkan [BERKAS]   kembalikan database dari cadangan
"""
from __future__ import annotations

import argparse
import csv
import getpass
import hashlib
import hmac
import io
import ipaddress
import os
import random
import re
import secrets
import shutil
import sqlite3
import sys
import time
from datetime import date, datetime, timedelta
from functools import wraps
from pathlib import Path

from flask import (Flask, Response, abort, flash, g, redirect, render_template,
                   request, send_from_directory, session, url_for)
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from werkzeug.exceptions import HTTPException
from werkzeug.security import check_password_hash, generate_password_hash

# ---------------------------------------------------------------- pengaturan
BASE_DIR = Path(__file__).resolve().parent


def _read_settings_file() -> dict:
    """Baca pengaturan.txt (baris KUNCI=NILAI) agar pengaturan tidak perlu variabel lingkungan."""
    cfg = {}
    path = BASE_DIR / "pengaturan.txt"
    if path.exists():
        for line in path.read_text(encoding="utf-8-sig").splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                key, value = line.split("=", 1)
                cfg[key.strip()] = value.strip()
    return cfg


_CFG = _read_settings_file()


def setting(key: str, default: str = "") -> str:
    return os.environ.get(key, _CFG.get(key, default))


DATA_DIR = Path(setting("TOKO_DATA_DIR", str(BASE_DIR / "data")))
BACKUP_DIR = Path(setting("TOKO_BACKUP_DIR", str(BASE_DIR / "cadangan")))
BACKUP_DIR2 = Path(setting("TOKO_CADANGAN_KE")) if setting("TOKO_CADANGAN_KE") else None
DB_PATH = DATA_DIR / "toko.db"
STORE_NAME = setting("TOKO_NAMA", "Toko CC")
HOST = setting("TOKO_HOST", "127.0.0.1")
PORT = int(setting("TOKO_PORT", "5000"))
# Jumlah stok baru dihitung setelah stok awal diinput (BR-19). Ubah ke 1 bila sudah siap.
SHOW_STOCK_QTY = setting("TOKO_HITUNG_SISA_STOK", "0") == "1"
PER_PAGE = 40
BACKUP_KEEP = 60
SCHEMA_VERSION = 4

# Kata sandi awal saat database pertama kali dibuat. Ganti lewat menu Akun saya setelah masuk.
DEFAULT_PW_PEMILIK = "centralcompucell"
DEFAULT_PW_MANAJER = "compucellmanajer"

try:
    ALLOWED_NETS = [
        ipaddress.ip_network(p.strip(), strict=False)
        for p in setting("TOKO_IZIN_IP", "127.0.0.1,::1").split(",")
        if p.strip()
    ]
except ValueError as exc:
    sys.exit(f"TOKO_IZIN_IP tidak valid: {exc}")

METODE = ["Tunai", "QRIS", "Transfer"]
ROLE_LABEL = {"pemilik": "Pemilik usaha", "manajer": "Manajer"}
DEFAULT_CATEGORIES = [
    "Aksesoris Komputer", "Aksesoris HP", "Video Game", "Kursi Gaming",
    "Meja Elektrik", "Keyboard", "Mouse", "TWS",
]
BULAN = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
HARI = ["Sen", "Sel", "Rab", "Kam", "Jum", "Sab", "Min"]
KODE_RE = re.compile(r"[\w.\-/]{1,40}")
BACKUP_RE = re.compile(r"toko-\d{8}-\d{6}\.db")
# Barang tanpa merek memakai satu merek bernama ini, karena items.brand_id wajib terisi.
NO_BRAND = "Tanpa merek"
NO_BRAND_ALIAS = {"tanpa merek", "no brand", "no-brand", "nobrand"}
# Peran yang boleh mengubah data harian. Hak pengelolaan (perangkat, akun, pemulihan, audit) hanya pemilik.
WRITE_ROLES = ("manajer", "pemilik")
AUDIT_AKSI = {
    "masuk": "Masuk", "masuk_gagal": "Gagal masuk",
    "barang_tambah": "Tambah barang", "barang_ubah": "Ubah barang",
    "barang_aktif": "Aktifkan barang", "barang_nonaktif": "Nonaktifkan barang",
    "impor": "Impor barang", "mutasi": "Barang masuk atau keluar",
    "penjualan": "Catat penjualan", "penjualan_batal": "Batalkan penjualan",
    "izin_perangkat": "Izinkan perangkat", "cabut_perangkat": "Cabut izin perangkat",
    "ganti_sandi": "Ganti kata sandi sendiri", "reset_sandi": "Reset kata sandi akun",
    "cadangan": "Cadangan manual", "pulihkan": "Pulihkan database",
}


def load_secret_key() -> str:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    path = DATA_DIR / "secret.key"
    if not path.exists():
        path.write_text(secrets.token_hex(32))
        try:
            os.chmod(path, 0o600)
        except OSError:
            pass
    return path.read_text().strip()


app = Flask(__name__)
app.config.update(
    SECRET_KEY=load_secret_key(),
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    PERMANENT_SESSION_LIFETIME=timedelta(hours=12),  # satu shift toko: 09.00-21.00
    MAX_CONTENT_LENGTH=2 * 1024 * 1024,
)

# ------------------------------------------------------------------ database
ITEMS_DDL = """
CREATE TABLE {name} (
    id INTEGER PRIMARY KEY,
    kode TEXT COLLATE NOCASE,
    nama TEXT NOT NULL,
    brand_id INTEGER NOT NULL REFERENCES brands(id),
    category_id INTEGER NOT NULL REFERENCES categories(id),
    harga INTEGER NOT NULL CHECK (harga >= 0),
    stok_minimum INTEGER NOT NULL DEFAULT 0 CHECK (stok_minimum >= 0),
    aktif INTEGER NOT NULL DEFAULT 1,
    dibuat TEXT NOT NULL
)"""

MOVEMENTS_DDL = """
CREATE TABLE {name} (
    id INTEGER PRIMARY KEY,
    waktu TEXT NOT NULL,
    item_id INTEGER NOT NULL REFERENCES items(id),
    jenis TEXT NOT NULL CHECK (jenis IN ('masuk', 'keluar')),
    jumlah INTEGER NOT NULL CHECK (jumlah > 0),
    keterangan TEXT,
    sale_id INTEGER REFERENCES sales(id),
    dicatat_oleh INTEGER NOT NULL REFERENCES users(id)
)"""

BASE_TABLES = [
    """CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY,
        username TEXT NOT NULL UNIQUE,
        nama TEXT NOT NULL,
        role TEXT NOT NULL CHECK (role IN ('pemilik', 'manajer')),
        password_hash TEXT NOT NULL)""",
    """CREATE TABLE IF NOT EXISTS categories (
        id INTEGER PRIMARY KEY,
        nama TEXT NOT NULL UNIQUE COLLATE NOCASE)""",
    """CREATE TABLE IF NOT EXISTS brands (
        id INTEGER PRIMARY KEY,
        nama TEXT NOT NULL UNIQUE COLLATE NOCASE)""",
    """CREATE TABLE IF NOT EXISTS computers (
        id INTEGER PRIMARY KEY,
        nama TEXT NOT NULL,
        alamat TEXT NOT NULL UNIQUE,
        dibuat TEXT NOT NULL)""",
    """CREATE TABLE IF NOT EXISTS sales (
        id INTEGER PRIMARY KEY,
        waktu TEXT NOT NULL,
        metode TEXT NOT NULL CHECK (metode IN ('Tunai', 'QRIS', 'Transfer')),
        total INTEGER NOT NULL,
        catatan TEXT,
        dicatat_oleh INTEGER NOT NULL REFERENCES users(id),
        status TEXT NOT NULL DEFAULT 'selesai' CHECK (status IN ('selesai', 'batal')),
        dibatalkan_waktu TEXT,
        dibatalkan_oleh INTEGER REFERENCES users(id),
        alasan_batal TEXT)""",
    """CREATE TABLE IF NOT EXISTS sale_items (
        id INTEGER PRIMARY KEY,
        sale_id INTEGER NOT NULL REFERENCES sales(id),
        item_id INTEGER NOT NULL REFERENCES items(id),
        jumlah INTEGER NOT NULL CHECK (jumlah > 0),
        harga INTEGER NOT NULL CHECK (harga >= 0))""",
    """CREATE TABLE IF NOT EXISTS price_log (
        id INTEGER PRIMARY KEY,
        item_id INTEGER NOT NULL REFERENCES items(id),
        harga_lama INTEGER NOT NULL,
        harga_baru INTEGER NOT NULL,
        waktu TEXT NOT NULL,
        diubah_oleh INTEGER NOT NULL REFERENCES users(id))""",
    """CREATE TABLE IF NOT EXISTS audit_log (
        id INTEGER PRIMARY KEY,
        waktu TEXT NOT NULL,
        user_id INTEGER REFERENCES users(id),
        aksi TEXT NOT NULL,
        rincian TEXT NOT NULL,
        ip TEXT)""",
]

INDEXES = [
    "CREATE UNIQUE INDEX IF NOT EXISTS ix_items_unik ON items(lower(nama), brand_id)",
    "CREATE UNIQUE INDEX IF NOT EXISTS ix_items_kode ON items(kode) WHERE kode IS NOT NULL",
    "CREATE INDEX IF NOT EXISTS ix_items_kategori ON items(category_id)",
    "CREATE INDEX IF NOT EXISTS ix_sales_waktu ON sales(waktu)",
    "CREATE INDEX IF NOT EXISTS ix_sale_items_sale ON sale_items(sale_id)",
    "CREATE INDEX IF NOT EXISTS ix_mov_item ON movements(item_id)",
    "CREATE INDEX IF NOT EXISTS ix_mov_waktu ON movements(waktu)",
    "CREATE INDEX IF NOT EXISTS ix_price_item ON price_log(item_id)",
    "CREATE INDEX IF NOT EXISTS ix_audit_waktu ON audit_log(waktu)",
]


def connect(path=None) -> sqlite3.Connection:
    conn = sqlite3.connect(path or DB_PATH, timeout=10)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA journal_mode = WAL")  # baca dan tulis tidak saling menunggu
    return conn


def migrate_v1_to_v2(conn: sqlite3.Connection) -> None:
    """Ubah database versi 1 (kategori, merek, sumber berupa teks) ke skema versi 2."""
    safety = DB_PATH.with_name("toko-sebelum-v2.db")  # salinan pengaman, di luar folder cadangan
    dst = sqlite3.connect(safety)
    try:
        conn.backup(dst)
    finally:
        dst.close()
    conn.commit()
    conn.isolation_level = None
    conn.execute("PRAGMA foreign_keys = OFF")
    conn.execute("BEGIN")
    try:
        for stmt in BASE_TABLES:
            conn.execute(stmt)
        conn.execute("INSERT OR IGNORE INTO categories(nama) SELECT DISTINCT kategori FROM items")
        conn.execute("INSERT OR IGNORE INTO brands(nama) SELECT DISTINCT merek FROM items")
        conn.execute(ITEMS_DDL.format(name="items_baru"))
        conn.execute(
            "INSERT INTO items_baru(id, nama, brand_id, category_id, harga, aktif, dibuat) "
            "SELECT i.id, i.nama, (SELECT id FROM brands WHERE nama = i.merek), "
            "(SELECT id FROM categories WHERE nama = i.kategori), i.harga, i.aktif, i.dibuat FROM items i")
        conn.execute(MOVEMENTS_DDL.format(name="movements_baru"))
        conn.execute(
            "INSERT INTO movements_baru(id, waktu, item_id, jenis, jumlah, keterangan, sale_id, dicatat_oleh) "
            "SELECT m.id, m.waktu, m.item_id, m.jenis, m.jumlah, "
            "CASE WHEN m.keterangan IS NULL AND lower(COALESCE(m.sumber, '')) = 'stok awal' THEN 'Stok awal' "
            "WHEN m.keterangan IS NULL AND trim(COALESCE(m.sumber, '')) <> '' THEN 'Sumber: ' || m.sumber "
            "ELSE m.keterangan END, m.sale_id, m.dicatat_oleh FROM movements m")
        conn.execute("DROP TABLE movements")
        conn.execute("DROP TABLE items")
        conn.execute("ALTER TABLE items_baru RENAME TO items")
        conn.execute("ALTER TABLE movements_baru RENAME TO movements")
        cols = {r[1] for r in conn.execute("PRAGMA table_info(sales)")}
        for col, ddl in (
                ("status", "status TEXT NOT NULL DEFAULT 'selesai' CHECK (status IN ('selesai', 'batal'))"),
                ("dibatalkan_waktu", "dibatalkan_waktu TEXT"),
                ("dibatalkan_oleh", "dibatalkan_oleh INTEGER REFERENCES users(id)"),
                ("alasan_batal", "alasan_batal TEXT")):
            if col not in cols:
                conn.execute(f"ALTER TABLE sales ADD COLUMN {ddl}")
        for stmt in INDEXES:
            conn.execute(stmt)
        if conn.execute("PRAGMA foreign_key_check").fetchall():
            raise sqlite3.IntegrityError("Pemeriksaan relasi gagal saat migrasi.")
        conn.execute("COMMIT")
    except Exception:
        conn.execute("ROLLBACK")
        raise
    finally:
        conn.execute("PRAGMA foreign_keys = ON")
        conn.isolation_level = ""


def migrate_v2_to_v3(conn: sqlite3.Connection) -> None:
    """Buang fitur supplier: kolom movements.supplier_id dan tabel suppliers.
    Nama supplier lama dipindah ke kolom keterangan supaya riwayat tidak hilang."""
    safety = DB_PATH.with_name("toko-sebelum-v3.db")  # salinan pengaman, di luar folder cadangan
    dst = sqlite3.connect(safety)
    try:
        conn.backup(dst)
    finally:
        dst.close()
    conn.commit()
    conn.isolation_level = None
    conn.execute("PRAGMA foreign_keys = OFF")
    conn.execute("BEGIN")
    try:
        conn.execute(MOVEMENTS_DDL.format(name="movements_baru"))
        conn.execute(
            "INSERT INTO movements_baru(id, waktu, item_id, jenis, jumlah, keterangan, sale_id, dicatat_oleh) "
            "SELECT m.id, m.waktu, m.item_id, m.jenis, m.jumlah, "
            "CASE WHEN sp.nama IS NULL THEN m.keterangan "
            "WHEN m.keterangan IS NULL OR trim(m.keterangan) = '' THEN 'Supplier: ' || sp.nama "
            "ELSE m.keterangan || ' (Supplier: ' || sp.nama || ')' END, "
            "m.sale_id, m.dicatat_oleh FROM movements m LEFT JOIN suppliers sp ON sp.id = m.supplier_id")
        conn.execute("DROP TABLE movements")
        conn.execute("ALTER TABLE movements_baru RENAME TO movements")
        conn.execute("DROP TABLE IF EXISTS suppliers")
        for stmt in INDEXES:
            conn.execute(stmt)
        if conn.execute("PRAGMA foreign_key_check").fetchall():
            raise sqlite3.IntegrityError("Pemeriksaan relasi gagal saat migrasi.")
        conn.execute("COMMIT")
    except Exception:
        conn.execute("ROLLBACK")
        raise
    finally:
        conn.execute("PRAGMA foreign_keys = ON")
        conn.isolation_level = ""


def init_schema(conn: sqlite3.Connection) -> None:
    has_items = conn.execute("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'items'").fetchone()
    legacy = bool(has_items) and "category_id" not in [r[1] for r in conn.execute("PRAGMA table_info(items)")]
    if legacy:
        migrate_v1_to_v2(conn)
    if has_items:
        mcols = [r[1] for r in conn.execute("PRAGMA table_info(movements)")]
        if "supplier_id" in mcols:
            migrate_v2_to_v3(conn)
    if not legacy:
        for stmt in BASE_TABLES:
            conn.execute(stmt)
        conn.execute(ITEMS_DDL.format(name="IF NOT EXISTS items"))
        conn.execute(MOVEMENTS_DDL.format(name="IF NOT EXISTS movements"))
        for stmt in INDEXES:
            conn.execute(stmt)
    conn.execute("DROP TABLE IF EXISTS suppliers")
    conn.executemany("INSERT OR IGNORE INTO categories(nama) VALUES (?)", [(c,) for c in DEFAULT_CATEGORIES])
    conn.execute("INSERT OR IGNORE INTO brands(nama) VALUES (?)", (NO_BRAND,))
    conn.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")
    conn.commit()


def get_db() -> sqlite3.Connection:
    if "db" not in g:
        g.db = connect()
    return g.db


@app.teardown_appcontext
def close_db(_exc):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def q_all(sql, params=()):
    return get_db().execute(sql, params).fetchall()


def q_one(sql, params=()):
    return get_db().execute(sql, params).fetchone()


# Potongan SQL yang dipakai berulang.
FROM_ITEMS = "FROM items i JOIN brands b ON b.id = i.brand_id JOIN categories c ON c.id = i.category_id"
ITEM_COLS = ("i.id, i.kode, i.nama, i.harga, i.stok_minimum, i.aktif, i.dibuat, "
             "b.nama AS merek, c.nama AS kategori")
SISA = ("COALESCE((SELECT SUM(CASE x.jenis WHEN 'masuk' THEN x.jumlah ELSE -x.jumlah END) "
        "FROM movements x WHERE x.item_id = i.id), 0)")
MUT_FROM = ("FROM movements m JOIN items i ON i.id = m.item_id JOIN brands b ON b.id = i.brand_id "
            "JOIN users u ON u.id = m.dicatat_oleh")


def ref_id(db, table: str, nama: str) -> int:
    """Ambil id kategori atau merek berdasarkan nama (tanpa beda huruf); buat jika belum ada."""
    assert table in ("categories", "brands")
    row = db.execute(f"SELECT id FROM {table} WHERE nama = ?", (nama,)).fetchone()
    if row:
        return row["id"]
    return db.execute(f"INSERT INTO {table}(nama) VALUES (?)", (nama,)).lastrowid


def stock_of(item_id: int) -> int:
    row = q_one("SELECT SUM(CASE jenis WHEN 'masuk' THEN jumlah ELSE -jumlah END) AS s "
                "FROM movements WHERE item_id = ?", (item_id,))
    return row["s"] or 0


def check_stock(lines) -> list[str]:
    """Saat penghitungan stok aktif, tolak transaksi yang melebihi sisa stok."""
    if not SHOW_STOCK_QTY:
        return []
    need, names = {}, {}
    for l in lines:
        need[l["id"]] = need.get(l["id"], 0) + l["jumlah"]
        names[l["id"]] = l["nama"]
    out = []
    for item_id, qty in need.items():
        sisa = stock_of(item_id)
        if qty > sisa:
            out.append(f"Stok {names[item_id]} tidak cukup: sisa {sisa}, diminta {qty}.")
    return out


# ------------------------------------------------------------------ cadangan
def prune_backups(folder: Path) -> None:
    for old in sorted(folder.glob("toko-*.db"))[:-BACKUP_KEEP]:
        old.unlink(missing_ok=True)


def make_backup():
    """Buat cadangan. Mengembalikan (berkas, hasil_salinan_kedua): None bila tidak diatur."""
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    target = BACKUP_DIR / f"toko-{datetime.now():%Y%m%d-%H%M%S}.db"
    src, dst = sqlite3.connect(DB_PATH), sqlite3.connect(target)
    try:
        src.backup(dst)
    finally:
        dst.close()
        src.close()
    prune_backups(BACKUP_DIR)
    copied = None
    if BACKUP_DIR2:
        try:
            BACKUP_DIR2.mkdir(parents=True, exist_ok=True)
            shutil.copy2(target, BACKUP_DIR2 / target.name)
            prune_backups(BACKUP_DIR2)
            copied = True
        except OSError:
            copied = False
    return target, copied


def list_backups():
    if not BACKUP_DIR.exists():
        return []
    out = []
    for p in sorted(BACKUP_DIR.glob("toko-*.db"), reverse=True):
        if BACKUP_RE.fullmatch(p.name):
            st = p.stat()
            out.append({"nama": p.name, "ukuran": st.st_size, "waktu": datetime.fromtimestamp(st.st_mtime)})
    return out


def latest_backup():
    files = list_backups()
    return files[0]["waktu"] if files else None


def ensure_daily_backup():
    last = latest_backup()
    if last is None or last.date() != datetime.now().date():
        try:
            make_backup()
        except (OSError, sqlite3.Error):
            pass  # cadangan harian tidak boleh menggagalkan login


# ------------------------------------------------------------------ pembantu
def clean(value, maxlen):
    return re.sub(r"\s+", " ", value or "").strip()[:maxlen]


def parse_rupiah(raw):
    s = re.sub(r"(?i)rp|\s|\.", "", raw or "")
    if not re.fullmatch(r"[0-9]{1,12}", s):
        raise ValueError("rupiah")
    return int(s)


def parse_int(raw, lo, hi):
    if not re.fullmatch(r"[0-9]{1,9}", (raw or "").strip()):
        raise ValueError("angka")
    n = int(raw)
    if not lo <= n <= hi:
        raise ValueError("rentang")
    return n


def parse_waktu(raw, errors):
    d = None
    for fmt in ("%Y-%m-%dT%H:%M", "%Y-%m-%dT%H:%M:%S"):
        try:
            d = datetime.strptime(raw or "", fmt)
            break
        except ValueError:
            d = None
    if d is None:
        errors.append("Waktu tidak valid.")
        return None
    if d > datetime.now() + timedelta(hours=1):
        errors.append("Waktu tidak boleh di masa depan.")
        return None
    return d.strftime("%Y-%m-%d %H:%M")


def now_input():
    return datetime.now().strftime("%Y-%m-%dT%H:%M")


def now_db():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def now_detik():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def audit(db, aksi, rincian, uid=False):
    """Catat satu aksi ke jejak audit, di transaksi yang sama dengan aksinya.
    uid=False berarti pengguna yang sedang masuk; None berarti belum ada pengguna (masuk gagal)."""
    if uid is False:
        uid = g.user["id"] if g.get("user") else None
    db.execute("INSERT INTO audit_log(waktu, user_id, aksi, rincian, ip) VALUES (?,?,?,?,?)",
               (now_detik(), uid, aksi, rincian[:500], request.remote_addr))


def valid_date(s):
    try:
        datetime.strptime(s or "", "%Y-%m-%d")
        return s
    except ValueError:
        return ""


def like(q):
    return "%" + q.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_") + "%"


def safe_next(target):
    if target and target.startswith("/") and not target.startswith("//"):
        return target
    return url_for("beranda")


def paged(select_sql, count_sql, params, order_sql):
    total = q_one(count_sql, params)[0]
    pages = max((total + PER_PAGE - 1) // PER_PAGE, 1)
    page = min(max(request.args.get("page", 1, type=int) or 1, 1), pages)
    rows = q_all(f"{select_sql} {order_sql} LIMIT ? OFFSET ?",
                 [*params, PER_PAGE, (page - 1) * PER_PAGE])
    return rows, {"page": page, "pages": pages, "total": total}


def date_filters(col, where, params):
    dari = valid_date(request.args.get("dari"))
    sampai = valid_date(request.args.get("sampai"))
    if dari:
        where.append(f"date({col}) >= ?")
        params.append(dari)
    if sampai:
        where.append(f"date({col}) <= ?")
        params.append(sampai)
    return dari, sampai


def categories():
    return [r["nama"] for r in q_all("SELECT nama FROM categories ORDER BY nama")]


def brand_names():
    return [r["nama"] for r in q_all("SELECT nama FROM brands ORDER BY nama")]


def item_filters():
    q = request.args.get("q", "").strip()
    kat = request.args.get("kategori", "").strip()
    where, params = ["1=1"], []
    if q:
        where.append("(i.nama LIKE ? ESCAPE '\\' OR b.nama LIKE ? ESCAPE '\\' OR i.kode LIKE ? ESCAPE '\\')")
        params += [like(q)] * 3
    if kat:
        where.append("c.nama = ?")
        params.append(kat)
    return q, kat, where, params


def catalog():
    sisa = f", {SISA} AS sisa" if SHOW_STOCK_QTY else ", NULL AS sisa"
    rows = q_all(f"SELECT i.id, i.kode, i.nama, b.nama AS merek, c.nama AS kategori, i.harga{sisa} "
                 f"{FROM_ITEMS} WHERE i.aktif = 1 ORDER BY i.nama")
    return [dict(r) for r in rows]


def new_form_token():
    tokens = session.get("ft", [])
    token = secrets.token_hex(8)
    session["ft"] = (tokens + [token])[-20:]
    return token


def consume_form_token(token):
    tokens = session.get("ft", [])
    if token and token in tokens:
        tokens.remove(token)
        session["ft"] = tokens
        return True
    return False


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
XL_FONT = "Arial"
XL_HEAD_FILL = PatternFill("solid", fgColor="0F7C7A")
XL_FORMAT = {"teks": "@", "angka": "0", "rupiah": "#,##0", "waktu": "yyyy-mm-dd hh:mm"}


def xl_waktu(v):
    """Ubah teks waktu database menjadi tanggal sungguhan supaya bisa diurutkan dan difilter di Excel."""
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(v, fmt)
        except (ValueError, TypeError):
            continue
    return v


def xl_style_header(ws, fills=None):
    for i, cell in enumerate(ws[1], start=1):
        cell.font = Font(name=XL_FONT, bold=True, color="FFFFFF", size=10)
        cell.fill = (fills or {}).get(i, XL_HEAD_FILL)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 24


def xlsx_response(filename, sheet, columns, rows):
    """Kirim berkas Excel (.xlsx) dengan satu nilai per kolom.

    columns: daftar (judul, lebar, jenis) dengan jenis teks, angka, rupiah, atau waktu.
    Teks selalu disimpan sebagai teks, jadi isi yang diawali = + - @ tidak pernah dijalankan sebagai rumus
    dan kode barang (barcode) tidak berubah menjadi bilangan ilmiah.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append([c[0] for c in columns])
    xl_style_header(ws)
    for r, row in enumerate(rows, start=2):
        for c, ((_judul, _lebar, jenis), v) in enumerate(zip(columns, row), start=1):
            if jenis == "waktu":
                v = xl_waktu(v)
            cell = ws.cell(row=r, column=c, value=v)
            if isinstance(v, str):
                cell.data_type = "s"
            cell.font = Font(name=XL_FONT, size=10)
            cell.number_format = XL_FORMAT[jenis]
    for c, (_judul, lebar, _jenis) in enumerate(columns, start=1):
        ws.column_dimensions[ws.cell(row=1, column=c).column_letter].width = lebar
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    buf = io.BytesIO()
    wb.save(buf)
    return Response(buf.getvalue(), mimetype=XLSX_MIME,
                    headers={"Content-Disposition": f'attachment; filename="{filename}"'})


FAILS: dict[str, list[float]] = {}


def throttled(key: str) -> bool:
    now = time.time()
    FAILS[key] = [t for t in FAILS.get(key, []) if now - t < 300]
    return len(FAILS[key]) >= 5


# ------------------------------------------------------- tampilan (filter Jinja)
@app.template_filter("rupiah")
def rupiah(value):
    return "Rp " + f"{int(value or 0):,}".replace(",", ".")


@app.template_filter("tgl")
def tgl(value):
    try:
        d = datetime.strptime((value or "")[:16], "%Y-%m-%d %H:%M")
    except ValueError:
        return value or "-"
    return f"{d.day} {BULAN[d.month - 1]} {d.year}, {d:%H.%M}"


@app.template_filter("tgl_pendek")
def tgl_pendek(value):
    try:
        d = datetime.strptime((value or "")[:10], "%Y-%m-%d")
    except ValueError:
        return value or "-"
    return f"{HARI[d.weekday()]}, {d.day} {BULAN[d.month - 1]} {d.year}"


@app.template_filter("rp_singkat")
def rp_singkat(value):
    n = int(value or 0)
    if n >= 1_000_000:
        return f"{n / 1_000_000:.1f}".replace(".", ",").replace(",0", "") + " jt"
    if n >= 1000:
        return f"{n // 1000} rb"
    return str(n)


@app.template_filter("ukuran")
def ukuran(n):
    return f"{n / 1024:.0f} KB" if n < 1024 * 1024 else f"{n / 1024 / 1024:.1f} MB"


@app.context_processor
def inject():
    def csrf_token():
        if "csrf" not in session:
            session["csrf"] = secrets.token_hex(16)
        return session["csrf"]

    def page_url(n):
        args = {**(request.view_args or {}), **request.args.to_dict(), "page": n}
        return url_for(request.endpoint, **args)

    user = g.get("user")
    return dict(csrf_token=csrf_token, page_url=page_url, store_name=STORE_NAME,
                role_label=ROLE_LABEL, show_stock_qty=SHOW_STOCK_QTY,
                bisa_tulis=bool(user and user["role"] in WRITE_ROLES),
                adalah_pemilik=bool(user and user["role"] == "pemilik"), no_brand=NO_BRAND)


# --------------------------------------------------------- akses dan keamanan
def client_ip():
    try:
        ip = ipaddress.ip_address(request.remote_addr or "")
    except ValueError:
        return None
    if isinstance(ip, ipaddress.IPv6Address) and ip.ipv4_mapped:
        ip = ip.ipv4_mapped
    return ip


def net_contains(nets, ip) -> bool:
    return any(ip.version == n.version and ip in n for n in nets)


def client_allowed() -> bool:
    ip = client_ip()
    if ip is None:
        return False
    if net_contains(ALLOWED_NETS, ip):
        return True
    try:  # komputer yang didaftarkan pemilik lewat halaman Perangkat berizin
        nets = [ipaddress.ip_network(r["alamat"], strict=False) for r in q_all("SELECT alamat FROM computers")]
    except (sqlite3.Error, ValueError):
        return False
    return net_contains(nets, ip)


def parse_alamat(raw: str) -> str:
    """Terima satu alamat IP atau rentang jaringan lokal; tolak alamat publik (BR-14)."""
    try:
        net = ipaddress.ip_network((raw or "").strip(), strict=False)
    except ValueError:
        raise ValueError("Alamat tidak valid. Contoh: 192.168.1.20 atau 192.168.1.0/24.") from None
    if not (net.is_private or net.is_loopback):
        raise ValueError("Hanya alamat jaringan lokal yang boleh diizinkan, agar situs tidak terbuka dari internet (BR-14).")
    if net.prefixlen < (16 if net.version == 4 else 64):
        raise ValueError("Rentang terlalu luas. Gunakan rentang sekecil mungkin, misalnya 192.168.1.0/24.")
    return str(net)


def pv_of(password_hash: str) -> str:
    """Penanda kata sandi di dalam sesi. Bila kata sandi berubah (direset atau pemulihan), sesi lama tidak berlaku."""
    return hmac.new(app.secret_key.encode(), password_hash.encode(), hashlib.sha256).hexdigest()[:16]


@app.before_request
def guard():
    g.user = None
    if request.endpoint == "static":
        return None
    if not client_allowed():  # BR-13, BR-14: hanya komputer yang diberi izin
        return render_template("ditolak.html", ip=request.remote_addr), 403
    uid = session.get("uid")
    if uid:
        g.user = q_one("SELECT id, username, nama, role, password_hash FROM users WHERE id = ?", (uid,))
        if g.user is None or session.get("pv") != pv_of(g.user["password_hash"]):
            session.clear()
            g.user = None
    if request.method == "POST":
        sent = (request.form.get("csrf") or "").encode()
        expected = session.get("csrf", "").encode()
        if not expected or not secrets.compare_digest(sent, expected):
            abort(400)
    if g.user is None and request.endpoint != "login":
        return redirect(url_for("login", next=request.full_path.rstrip("?")))
    return None


@app.after_request
def secure_headers(resp):
    resp.headers["X-Frame-Options"] = "DENY"
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["Referrer-Policy"] = "same-origin"
    resp.headers["Content-Security-Policy"] = (
        "default-src 'self'; img-src 'self' data:; frame-ancestors 'none'")
    if request.endpoint != "static":
        resp.headers["Cache-Control"] = "no-store"  # data stok tidak boleh tersimpan di cache
    return resp


def role_required(*roles):
    def decorator(view):
        @wraps(view)
        def wrapper(*args, **kwargs):
            if g.user["role"] not in roles:
                abort(403)
            return view(*args, **kwargs)
        return wrapper
    return decorator


tulis_only = role_required(*WRITE_ROLES)      # pemilik dan manajer: pekerjaan harian
pemilik_only = role_required("pemilik")       # pengelolaan: perangkat, akun, cadangan manual, pemulihan, audit


@app.errorhandler(HTTPException)
def on_error(err):
    pesan = {
        400: "Sesi formulir tidak valid atau sudah kedaluwarsa. Muat ulang halaman, lalu coba lagi.",
        403: "Peran Anda tidak memiliki izin untuk melakukan tindakan ini.",
        404: "Halaman tidak ditemukan.",
        405: "Tindakan ini tidak diizinkan.",
        413: "Berkas terlalu besar. Batas ukuran 2 MB.",
    }.get(err.code, "Terjadi kesalahan.")
    return render_template("kesalahan.html", kode=err.code, pesan=pesan), err.code


# ----------------------------------------------------------------- masuk/keluar
@app.route("/masuk", methods=["GET", "POST"], endpoint="login")
def login():
    if g.user:
        return redirect(url_for("beranda"))
    if request.method == "POST":
        ip = request.remote_addr or "?"
        if throttled(ip):
            flash("Terlalu banyak percobaan masuk. Tunggu 5 menit, lalu coba lagi.", "error")
        else:
            tried = request.form.get("username", "").strip().lower()
            user = q_one("SELECT * FROM users WHERE username = ?", (tried,))
            if user and check_password_hash(user["password_hash"], request.form.get("password", "")):
                session.clear()
                session.permanent = True
                session["uid"] = user["id"]
                session["pv"] = pv_of(user["password_hash"])
                FAILS.pop(ip, None)
                with get_db() as db:
                    audit(db, "masuk", f"{user['username']} masuk", uid=user["id"])
                ensure_daily_backup()  # cadangan harian dibuat saat pengguna pertama masuk
                return redirect(safe_next(request.args.get("next")))
            FAILS[ip].append(time.time())
            with get_db() as db:
                audit(db, "masuk_gagal", f"Nama pengguna dicoba: {clean(tried, 40) or '(kosong)'}", uid=None)
            flash("Nama pengguna atau kata sandi salah.", "error")
    return render_template("masuk.html")


@app.post("/keluar")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/akun", methods=["GET", "POST"])
def akun():
    if request.method == "POST":
        key = f"akun:{g.user['id']}"
        user = q_one("SELECT * FROM users WHERE id = ?", (g.user["id"],))
        lama = request.form.get("lama", "")
        baru = request.form.get("baru", "")
        ulang = request.form.get("ulang", "")
        if throttled(key):
            flash("Terlalu banyak percobaan. Tunggu 5 menit, lalu coba lagi.", "error")
        elif not check_password_hash(user["password_hash"], lama):
            FAILS[key].append(time.time())
            flash("Kata sandi lama salah.", "error")
        elif len(baru) < 8:
            flash("Kata sandi baru minimal 8 karakter.", "error")
        elif baru != ulang:
            flash("Pengulangan kata sandi tidak sama.", "error")
        elif baru == lama:
            flash("Kata sandi baru harus berbeda dari yang lama.", "error")
        else:
            hashed = generate_password_hash(baru)
            with get_db() as db:
                db.execute("UPDATE users SET password_hash = ? WHERE id = ?", (hashed, user["id"]))
                audit(db, "ganti_sandi", "Mengganti kata sandi sendiri")
            session["pv"] = pv_of(hashed)
            FAILS.pop(key, None)
            flash("Kata sandi diperbarui.", "ok")
            return redirect(url_for("akun"))
    return render_template("akun.html")


# ---------------------------------------------------------------------- beranda
def chart_7_hari():
    today = date.today()
    days = [today - timedelta(days=n) for n in range(6, -1, -1)]
    rows = {r["d"]: r["t"] for r in q_all(
        "SELECT date(waktu) AS d, SUM(total) AS t FROM sales "
        "WHERE status = 'selesai' AND date(waktu) >= ? GROUP BY d", (days[0].isoformat(),))}
    peak = max(rows.values(), default=0)
    out = []
    for d in days:
        t = rows.get(d.isoformat(), 0)
        pct = round(t / peak * 100) if peak else 0
        out.append({"hari": HARI[d.weekday()], "tgl": f"{d.day} {BULAN[d.month - 1]}", "total": t,
                    "pct": max(pct, 3) if t else 0})
    return out


@app.route("/")
def beranda():
    today = datetime.now().strftime("%Y-%m-%d")
    stats = {
        "barang": q_one("SELECT COUNT(*) AS n FROM items WHERE aktif = 1")["n"],
        "hari": q_one("SELECT COUNT(*) AS n, COALESCE(SUM(total), 0) AS t FROM sales "
                      "WHERE status = 'selesai' AND date(waktu) = ?", (today,)),
        "bulan": q_one("SELECT COUNT(*) AS n, COALESCE(SUM(total), 0) AS t FROM sales "
                       "WHERE status = 'selesai' AND strftime('%Y-%m', waktu) = ?", (today[:7],)),
    }
    penjualan = q_all(
        "SELECT s.id, s.waktu, s.metode, s.total, s.status FROM sales s ORDER BY s.waktu DESC, s.id DESC LIMIT 6")
    mutasi = q_all(
        "SELECT m.waktu, m.jenis, m.jumlah, i.nama, b.nama AS merek FROM movements m "
        "JOIN items i ON i.id = m.item_id JOIN brands b ON b.id = i.brand_id "
        "ORDER BY m.waktu DESC, m.id DESC LIMIT 8")
    menipis = []
    if SHOW_STOCK_QTY:
        menipis = q_all(f"SELECT i.id, i.nama, b.nama AS merek, i.stok_minimum, {SISA} AS sisa {FROM_ITEMS} "
                        f"WHERE i.aktif = 1 AND {SISA} <= i.stok_minimum ORDER BY sisa, i.nama LIMIT 8")
    cadangan = latest_backup()
    cadangan_lama = cadangan is None or (datetime.now() - cadangan) > timedelta(days=3)
    return render_template("beranda.html", stats=stats, penjualan=penjualan, mutasi=mutasi,
                           grafik=chart_7_hari(), menipis=menipis,
                           cadangan=cadangan, cadangan_lama=cadangan_lama)


# ------------------------------------------------------------------------ barang
@app.route("/barang")
def barang():
    q, kat, where, params = item_filters()
    status = request.args.get("status", "aktif")
    if status == "aktif":
        where.append("i.aktif = 1")
    elif status == "nonaktif":
        where.append("i.aktif = 0")
    w = " AND ".join(where)
    rows, pager = paged(f"SELECT {ITEM_COLS} {FROM_ITEMS} WHERE {w}",
                        f"SELECT COUNT(*) {FROM_ITEMS} WHERE {w}", params, "ORDER BY c.nama, i.nama")
    return render_template("barang.html", rows=rows, pager=pager, q=q, kat=kat,
                           status=status, kategori=categories())


def read_item_form(item_id=0):
    f = request.form
    merek = NO_BRAND if f.get("tanpa_merek") == "1" else clean(f.get("merek"), 60)
    if merek.lower() in NO_BRAND_ALIAS:
        merek = NO_BRAND
    data = {"nama": clean(f.get("nama"), 120), "merek": merek,
            "kategori": clean(f.get("kategori"), 60), "kode": clean(f.get("kode"), 40),
            "harga": f.get("harga", "").strip(),
            "stok_minimum": (f.get("stok_minimum", "") or "0").strip()}
    errors = []
    for key, label in (("nama", "Nama barang"), ("merek", "Merek"), ("kategori", "Kategori")):
        if not data[key]:
            errors.append(f"{label} wajib diisi." if key != "merek"
                          else "Merek wajib diisi, atau centang Barang ini tidak bermerek.")
    try:
        data["harga_int"] = parse_rupiah(data["harga"])
    except ValueError:
        errors.append("Harga harus berupa angka rupiah, misalnya 245000.")
    try:
        data["stok_min_int"] = parse_int(data["stok_minimum"], 0, 1_000_000)
    except ValueError:
        errors.append("Stok minimum harus berupa bilangan bulat, boleh 0.")
    if data["kode"]:
        if not KODE_RE.fullmatch(data["kode"]):
            errors.append("Kode barang hanya boleh huruf, angka, titik, garis, dan garis miring (tanpa spasi).")
        elif q_one("SELECT id FROM items WHERE kode = ? AND id <> ?", (data["kode"], item_id)):
            errors.append("Kode barang sudah dipakai barang lain.")
    if not errors and q_one(
            "SELECT i.id FROM items i JOIN brands b ON b.id = i.brand_id "
            "WHERE lower(i.nama) = lower(?) AND b.nama = ? AND i.id <> ?",
            (data["nama"], data["merek"], item_id)):
        errors.append("Barang dengan nama dan merek yang sama sudah ada.")
    return data, errors


def item_diff(item, data):
    out = []
    for label, old, new in (("nama", item["nama"], data["nama"]), ("merek", item["merek"], data["merek"]),
                            ("kategori", item["kategori"], data["kategori"]),
                            ("kode", item["kode"] or "-", data["kode"] or "-"),
                            ("harga", rupiah(item["harga"]), rupiah(data["harga_int"])),
                            ("stok minimum", str(item["stok_minimum"]), str(data["stok_min_int"]))):
        if old != new:
            out.append(f"{label} {old} menjadi {new}")
    return "; ".join(out) or "tidak ada perubahan"


BLANK_ITEM = {"nama": "", "merek": "", "kategori": "", "kode": "", "harga": "", "stok_minimum": "0"}


@app.route("/barang/baru", methods=["GET", "POST"])
@tulis_only
def barang_baru():
    data = dict(BLANK_ITEM)
    if request.method == "POST":
        data, errors = read_item_form()
        if not errors:
            db = get_db()
            with db:
                db.execute(
                    "INSERT INTO items(kode, nama, brand_id, category_id, harga, stok_minimum, aktif, dibuat) "
                    "VALUES (?,?,?,?,?,?,1,?)",
                    (data["kode"] or None, data["nama"], ref_id(db, "brands", data["merek"]),
                     ref_id(db, "categories", data["kategori"]), data["harga_int"], data["stok_min_int"], now_db()))
                audit(db, "barang_tambah", f"{data['nama']} ({data['merek']}), harga {rupiah(data['harga_int'])}")
            flash(f"Barang {data['nama']} disimpan.", "ok")
            return redirect(url_for("barang_baru" if request.form.get("lagi") else "barang"))
        for e in errors:
            flash(e, "error")
    return render_template("barang_form.html", data=data, item=None, riwayat=[],
                           kategori=categories(), merek_list=brand_names())


@app.route("/barang/<int:item_id>/ubah", methods=["GET", "POST"])
@tulis_only
def barang_ubah(item_id):
    item = q_one(f"SELECT {ITEM_COLS} {FROM_ITEMS} WHERE i.id = ?", (item_id,)) or abort(404)
    data = {"nama": item["nama"], "merek": item["merek"], "kategori": item["kategori"],
            "kode": item["kode"] or "", "harga": str(item["harga"]), "stok_minimum": str(item["stok_minimum"])}
    if request.method == "POST":
        data, errors = read_item_form(item_id)
        if not errors:
            db = get_db()
            with db:
                db.execute(
                    "UPDATE items SET kode=?, nama=?, brand_id=?, category_id=?, harga=?, stok_minimum=? WHERE id=?",
                    (data["kode"] or None, data["nama"], ref_id(db, "brands", data["merek"]),
                     ref_id(db, "categories", data["kategori"]), data["harga_int"], data["stok_min_int"], item_id))
                if data["harga_int"] != item["harga"]:  # setiap perubahan harga dicatat
                    db.execute("INSERT INTO price_log(item_id, harga_lama, harga_baru, waktu, diubah_oleh) "
                               "VALUES (?,?,?,?,?)", (item_id, item["harga"], data["harga_int"], now_db(), g.user["id"]))
                audit(db, "barang_ubah", f"{item['nama']} ({item['merek']}): {item_diff(item, data)}")
            flash(f"Barang {data['nama']} diperbarui.", "ok")
            return redirect(url_for("barang"))
        for e in errors:
            flash(e, "error")
    riwayat = q_all("SELECT p.*, u.nama AS pengubah FROM price_log p JOIN users u ON u.id = p.diubah_oleh "
                    "WHERE p.item_id = ? ORDER BY p.id DESC LIMIT 10", (item_id,))
    return render_template("barang_form.html", data=data, item=item, riwayat=riwayat,
                           kategori=categories(), merek_list=brand_names())


@app.post("/barang/<int:item_id>/aktif")
@tulis_only
def barang_aktif(item_id):
    item = q_one("SELECT * FROM items WHERE id = ?", (item_id,)) or abort(404)
    with get_db() as db:
        db.execute("UPDATE items SET aktif = ? WHERE id = ?", (0 if item["aktif"] else 1, item_id))
        audit(db, "barang_nonaktif" if item["aktif"] else "barang_aktif", item["nama"])
    flash(f"Barang {item['nama']} {'dinonaktifkan' if item['aktif'] else 'diaktifkan kembali'}.", "ok")
    return redirect(request.referrer or url_for("barang"))


# ----------------------------------------------------------------- impor barang
IMPOR_ALIAS = {
    "nama": "nama", "nama barang": "nama", "merek": "merek", "brand": "merek",
    "kategori": "kategori", "harga": "harga", "harga jual": "harga",
    "kode": "kode", "kode barang": "kode", "sku": "kode", "barcode": "kode",
    "stok awal": "stok_awal", "stok_awal": "stok_awal", "stok": "stok_awal",
    "stok minimum": "stok_minimum", "stok_minimum": "stok_minimum", "minimum": "stok_minimum",
}


IMPOR_MAX_BARIS = 5000
IMPOR_MAX_KOLOM = 40
IMPOR_SHEET = "Barang"


def cell_text(v):
    """Ubah isi sel Excel menjadi teks. Angka bulat tidak boleh menjadi '12.0', dan barcode tidak boleh 8.9E+12."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else str(v)
    if isinstance(v, (datetime, date)):
        return v.isoformat(sep=" ") if isinstance(v, datetime) else v.isoformat()
    return str(v).strip()


def rows_from_xlsx(raw):
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:
        raise ValueError("Berkas Excel tidak dapat dibaca. Pastikan formatnya .xlsx (bukan .xls lama).") from None
    try:
        ws = wb[IMPOR_SHEET] if IMPOR_SHEET in wb.sheetnames else wb.worksheets[0]
        lines = []
        for idx, row in enumerate(ws.iter_rows(min_row=1, values_only=True), start=1):
            if idx > 50_000:  # jaga-jaga untuk lembar dengan jutaan baris kosong
                break
            cells = [cell_text(c) for c in row[:IMPOR_MAX_KOLOM]]
            if any(cells):
                lines.append((idx, cells))
    except Exception:
        raise ValueError("Isi berkas Excel tidak dapat dibaca.") from None
    finally:
        wb.close()
    return lines


def rows_from_csv(raw):
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp1252", errors="replace")
    head = text.splitlines()[0]
    delim = max((";", ",", "\t"), key=head.count)
    return [(n, [c.strip() for c in row]) for n, row in enumerate(csv.reader(io.StringIO(text), delimiter=delim), start=1)
            if any(c.strip() for c in row)]


def read_upload_rows(upload):
    raw = upload.read()
    if not raw.strip():
        raise ValueError("Berkas kosong.")
    lines = rows_from_xlsx(raw) if raw[:2] == b"PK" else rows_from_csv(raw)  # .xlsx adalah arsip ZIP
    if not lines:
        raise ValueError("Berkas kosong.")
    (_n, head), body = lines[0], lines[1:]
    header = [IMPOR_ALIAS.get(h.strip().lower()) for h in head]
    missing = {"nama", "merek", "kategori", "harga"} - set(header)
    if missing:
        raise ValueError("Kolom wajib tidak ditemukan di baris judul: " + ", ".join(sorted(missing))
                         + ". Gunakan template dari tombol Unduh template Excel.")
    rows = [(n, {h: (cells[i] if i < len(cells) else "") for i, h in enumerate(header) if h}) for n, cells in body]
    if len(rows) > IMPOR_MAX_BARIS:
        raise ValueError("Maksimal 5.000 baris per impor.")
    if not rows:
        raise ValueError("Tidak ada baris data di bawah judul kolom.")
    return rows


def validate_import(rows):
    errors, parsed, seen, seen_kode = [], [], set(), set()
    for n, r in rows:
        nama, merek, kat = clean(r.get("nama"), 120), clean(r.get("merek"), 60), clean(r.get("kategori"), 60)
        kode = clean(r.get("kode"), 40)
        if merek.lower() in NO_BRAND_ALIAS:
            merek = NO_BRAND
        e, harga, stok_awal, stok_min = [], 0, None, None
        for label, val in (("nama", nama), ("merek", merek), ("kategori", kat)):
            if not val:
                e.append(f"{label} kosong" if label != "merek"
                         else f"merek kosong (tulis {NO_BRAND} bila barang tidak bermerek)")
        try:
            harga = parse_rupiah(r.get("harga", ""))
        except ValueError:
            e.append("harga bukan angka rupiah")
        for key, label in (("stok_awal", "stok awal"), ("stok_minimum", "stok minimum")):
            if r.get(key):
                try:
                    val = parse_int(r[key], 0, 1_000_000)
                    if key == "stok_awal":
                        stok_awal = val
                    else:
                        stok_min = val
                except ValueError:
                    e.append(f"{label} bukan bilangan bulat")
        if kode and not KODE_RE.fullmatch(kode):
            e.append("kode mengandung karakter yang tidak diizinkan")
        if nama and merek:
            key = (nama.lower(), merek.lower())
            if key in seen:
                e.append("barang kembar dengan baris sebelumnya")
            seen.add(key)
        if kode:
            if kode.lower() in seen_kode:
                e.append("kode kembar di dalam berkas")
            seen_kode.add(kode.lower())
            owner = q_one("SELECT i.nama, b.nama AS merek FROM items i JOIN brands b ON b.id = i.brand_id "
                          "WHERE i.kode = ?", (kode,))
            if owner and (owner["nama"].lower(), owner["merek"].lower()) != (nama.lower(), merek.lower()):
                e.append(f"kode sudah dipakai {owner['nama']} ({owner['merek']})")
        if e:
            errors.append(f"Baris {n}: " + "; ".join(e) + ".")
        else:
            parsed.append({"nama": nama, "merek": merek, "kategori": kat, "kode": kode, "harga": harga,
                           "stok_awal": stok_awal, "stok_min": stok_min})
    return parsed, errors


@app.route("/impor", methods=["GET", "POST"])
@tulis_only
def impor():
    errors = []
    if request.method == "POST":
        upload = request.files.get("berkas")
        if not upload or not upload.filename:
            errors.append("Pilih berkas Excel (.xlsx) terlebih dahulu.")
        else:
            try:
                parsed, errors = validate_import(read_upload_rows(upload))
            except (ValueError, csv.Error, StopIteration) as exc:
                parsed, errors = [], [str(exc) if str(exc) else "Berkas tidak dapat dibaca."]
            if not errors:
                db = get_db()
                baru = ubah = stok_n = lewat = 0
                with db:
                    for p in parsed:
                        brand, cat = ref_id(db, "brands", p["merek"]), ref_id(db, "categories", p["kategori"])
                        item = db.execute("SELECT id, harga FROM items WHERE lower(nama) = lower(?) AND brand_id = ?",
                                          (p["nama"], brand)).fetchone()
                        if item:
                            item_id = item["id"]
                            db.execute("UPDATE items SET category_id = ?, harga = ?, "
                                       "kode = COALESCE(?, kode), stok_minimum = COALESCE(?, stok_minimum) WHERE id = ?",
                                       (cat, p["harga"], p["kode"] or None, p["stok_min"], item_id))
                            if p["harga"] != item["harga"]:
                                db.execute("INSERT INTO price_log(item_id, harga_lama, harga_baru, waktu, diubah_oleh) "
                                           "VALUES (?,?,?,?,?)", (item_id, item["harga"], p["harga"], now_db(), g.user["id"]))
                            ubah += 1
                        else:
                            item_id = db.execute(
                                "INSERT INTO items(kode, nama, brand_id, category_id, harga, stok_minimum, aktif, dibuat) "
                                "VALUES (?,?,?,?,?,?,1,?)",
                                (p["kode"] or None, p["nama"], brand, cat, p["harga"], p["stok_min"] or 0, now_db())).lastrowid
                            baru += 1
                        if p["stok_awal"]:
                            if db.execute("SELECT 1 FROM movements WHERE item_id = ? AND keterangan = 'Stok awal'",
                                          (item_id,)).fetchone():
                                lewat += 1
                            else:
                                db.execute("INSERT INTO movements(waktu, item_id, jenis, jumlah, keterangan, dicatat_oleh) "
                                           "VALUES (?,?,'masuk',?,'Stok awal',?)",
                                           (now_db(), item_id, p["stok_awal"], g.user["id"]))
                                stok_n += 1
                msg = f"Impor selesai: {baru} barang baru, {ubah} barang diperbarui, {stok_n} stok awal dicatat."
                if lewat:
                    msg += f" {lewat} stok awal dilewati karena barang itu sudah punya stok awal."
                with db:
                    audit(db, "impor", msg)
                flash(msg, "ok")
                return redirect(url_for("barang"))
    return render_template("impor.html", errors=errors[:40], total_errors=len(errors))


@app.route("/impor/template.xlsx")
def impor_template():
    wb = Workbook()
    ws = wb.active
    ws.title = IMPOR_SHEET
    ws.append(["Nama barang", "Merek", "Kategori", "Harga", "Kode", "Stok awal", "Stok minimum"])
    opsional = PatternFill("solid", fgColor="566474")
    xl_style_header(ws, {i: opsional for i in (5, 6, 7)})  # kolom wajib hijau, kolom opsional abu-abu
    for r in range(2, IMPOR_MAX_BARIS + 2):
        for col in "ABCDEFG":
            ws[f"{col}{r}"].font = Font(name=XL_FONT, size=10)
    for col, lebar, fmt in (("A", 34, "@"), ("B", 18, "@"), ("C", 22, "@"), ("D", 14, "#,##0"), ("E", 18, "@"),
                            ("F", 12, "0"), ("G", 14, "0")):
        ws.column_dimensions[col].width = lebar
        for r in range(2, IMPOR_MAX_BARIS + 2):
            ws[f"{col}{r}"].number_format = fmt  # kode tetap teks supaya barcode tidak berubah bentuk
    angka = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                           showErrorMessage=True, errorTitle="Angka tidak valid",
                           error="Isi dengan bilangan bulat 0 atau lebih, tanpa titik atau huruf.")
    ws.add_data_validation(angka)
    angka.add(f"D2:D{IMPOR_MAX_BARIS + 1}")
    angka.add(f"F2:G{IMPOR_MAX_BARIS + 1}")
    ws.freeze_panes = "A2"

    info = wb.create_sheet("Petunjuk")
    info.column_dimensions["A"].width = 18
    info.column_dimensions["B"].width = 10
    info.column_dimensions["C"].width = 90
    info.append(["Cara mengisi lembar Barang"])
    info["A1"].font = Font(name=XL_FONT, bold=True, size=13)
    info.append([])
    info.append(["Kolom", "Wajib", "Keterangan"])
    xl_style_header_row = 3
    for cell in info[xl_style_header_row]:
        cell.font = Font(name=XL_FONT, bold=True, color="FFFFFF", size=10)
        cell.fill = XL_HEAD_FILL
    for baris in (
        ("Nama barang", "Ya", "Satu barang per baris, satu kolom hanya berisi nama barang."),
        ("Merek", "Ya", "Merek baru ditambahkan otomatis. Untuk barang tanpa merek tulis: Tanpa merek."),
        ("Kategori", "Ya", "Kategori baru ditambahkan otomatis. Huruf besar atau kecil dianggap sama."),
        ("Harga", "Ya", "Harga jual dalam rupiah, angka saja, misalnya 245000."),
        ("Kode", "Tidak", "Kode internal atau barcode. Tidak boleh sama dengan barang lain."),
        ("Stok awal", "Tidak", "Jumlah barang yang ada sekarang. Dicatat sebagai barang masuk 'Stok awal', hanya sekali per barang."),
        ("Stok minimum", "Tidak", "Batas peringatan stok menipis."),
    ):
        info.append(list(baris))
    info.append([])
    info.append(["Contoh pengisian (hanya contoh, tidak ikut diimpor)"])
    info.cell(row=info.max_row, column=1).font = Font(name=XL_FONT, bold=True, size=10)
    info.append(["Baris 2", "", "Mouse Gaming G102 | Logitech | Mouse | 245000 | 8901234567890 | 12 | 3"])
    info.append(["Baris 3", "", "Kabel Charger Type-C 1 m | Anker | Aksesoris HP | 89000 | (kosong) | 20 | 5"])
    info.append([])
    for teks in (
        "Mulai mengisi dari baris 2 pada lembar Barang. Baris 1 adalah judul kolom.",
        "Barang yang nama dan mereknya sudah ada akan diperbarui (kategori, harga, kode, stok minimum), bukan dibuat ganda.",
        "Barang baru otomatis ditambahkan ke daftar barang. Jika ada satu baris yang salah, tidak ada yang disimpan.",
        "Maksimal 5.000 baris per berkas. Judul kolom pada baris 1 jangan diubah.",
    ):
        info.append([teks])
    for row in info.iter_rows(min_row=4):
        for cell in row:
            if cell.font == Font() or cell.font.name != XL_FONT:
                cell.font = Font(name=XL_FONT, size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=(cell.column == 3))
    for r in range(1, info.max_row + 1):  # judul dan catatan satu kalimat dibentangkan di tiga kolom agar tidak terpotong
        if info.cell(row=r, column=1).value and not info.cell(row=r, column=2).value and not info.cell(row=r, column=3).value:
            info.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    for lembar in (ws, info):  # cetak muat satu halaman lebarnya
        lembar.page_setup.orientation = "landscape"
        lembar.page_setup.fitToWidth = 1
        lembar.page_setup.fitToHeight = 0
        lembar.sheet_properties.pageSetUpPr.fitToPage = True
    buf = io.BytesIO()
    wb.save(buf)
    return Response(buf.getvalue(), mimetype=XLSX_MIME,
                    headers={"Content-Disposition": 'attachment; filename="template-impor-barang.xlsx"'})


# -------------------------------------------------------------------------- stok
def stok_query(paging=True):
    q, kat, where, params = item_filters()
    where.append("i.aktif = 1")
    tampil = request.args.get("tampil", "") if SHOW_STOCK_QTY else ""
    if tampil == "menipis":
        where.append(f"{SISA} <= i.stok_minimum")
    else:
        tampil = ""
    w = " AND ".join(where)
    select = (
        f"SELECT {ITEM_COLS}, "
        "COALESCE((SELECT SUM(x.jumlah) FROM movements x WHERE x.item_id = i.id AND x.jenis = 'masuk'), 0) AS masuk, "
        "COALESCE((SELECT SUM(x.jumlah) FROM movements x WHERE x.item_id = i.id AND x.jenis = 'keluar'), 0) AS keluar, "
        "(SELECT MAX(x.waktu) FROM movements x WHERE x.item_id = i.id) AS terakhir, "
        f"{SISA} AS sisa {FROM_ITEMS} WHERE {w}")
    return q, kat, tampil, select, f"SELECT COUNT(*) {FROM_ITEMS} WHERE {w}", params


@app.route("/stok")
def stok():
    q, kat, tampil, select, count, params = stok_query()
    rows, pager = paged(select, count, params, "ORDER BY c.nama, i.nama")
    return render_template("stok.html", rows=rows, pager=pager, q=q, kat=kat, tampil=tampil,
                           kategori=categories())


@app.route("/stok.xlsx")
def stok_xlsx():
    _q, _kat, _tampil, select, _count, params = stok_query()
    rows = q_all(f"{select} ORDER BY c.nama, i.nama", params)
    cols = [("Kode", 16, "teks"), ("Nama", 34, "teks"), ("Merek", 16, "teks"), ("Kategori", 20, "teks"),
            ("Harga", 13, "rupiah"), ("Total masuk", 13, "angka"), ("Total keluar", 13, "angka")]
    if SHOW_STOCK_QTY:
        cols += [("Sisa stok", 11, "angka"), ("Stok minimum", 14, "angka")]
    out = []
    for r in rows:
        line = [r["kode"] or "", r["nama"], r["merek"], r["kategori"], r["harga"], r["masuk"], r["keluar"]]
        if SHOW_STOCK_QTY:
            line += [r["sisa"], r["stok_minimum"]]
        out.append(line)
    return xlsx_response(f"stok-{date.today()}.xlsx", "Stok", cols, out)


# ------------------------------------------------------- barang masuk dan keluar
def mutasi_filters():
    where, params = ["1=1"], []
    q = request.args.get("q", "").strip()
    jenis = request.args.get("jenis", "")
    if jenis in ("masuk", "keluar"):
        where.append("m.jenis = ?")
        params.append(jenis)
    else:
        jenis = ""
    if q:
        where.append("(i.nama LIKE ? ESCAPE '\\' OR b.nama LIKE ? ESCAPE '\\' OR i.kode LIKE ? ESCAPE '\\' "
                     "OR m.keterangan LIKE ? ESCAPE '\\')")
        params += [like(q)] * 4
    dari, sampai = date_filters("m.waktu", where, params)
    return " AND ".join(where), params, q, jenis, dari, sampai


@app.route("/mutasi")
def mutasi():
    w, params, q, jenis, dari, sampai = mutasi_filters()
    rows, pager = paged(
        "SELECT m.id, m.waktu, m.jenis, m.jumlah, m.keterangan, m.sale_id, i.nama, i.kode, "
        f"b.nama AS merek, u.nama AS pencatat {MUT_FROM} WHERE {w}",
        f"SELECT COUNT(*) {MUT_FROM} WHERE {w}", params, "ORDER BY m.waktu DESC, m.id DESC")
    return render_template("mutasi.html", rows=rows, pager=pager, q=q, jenis=jenis,
                           dari=dari, sampai=sampai)


@app.route("/mutasi.xlsx")
def mutasi_xlsx():
    w, params, *_ = mutasi_filters()
    rows = q_all("SELECT m.waktu, m.jenis, i.kode, i.nama, b.nama AS merek, m.jumlah, "
                 f"m.keterangan, u.nama AS pencatat {MUT_FROM} WHERE {w} ORDER BY m.waktu, m.id", params)
    cols = [("Waktu", 17, "waktu"), ("Jenis", 9, "teks"), ("Kode", 16, "teks"), ("Barang", 34, "teks"),
            ("Merek", 16, "teks"), ("Jumlah", 9, "angka"), ("Keterangan", 34, "teks"), ("Dicatat oleh", 16, "teks")]
    return xlsx_response(f"barang-masuk-keluar-{date.today()}.xlsx", "Barang masuk dan keluar", cols,
                         [[r["waktu"], r["jenis"], r["kode"] or "", r["nama"], r["merek"], r["jumlah"],
                           r["keterangan"] or "", r["pencatat"]] for r in rows])


@app.route("/mutasi/baru", methods=["GET", "POST"])
@tulis_only
def mutasi_baru():
    form = {"jenis": request.args.get("jenis", "masuk"), "item_id": request.args.get("item", ""),
            "jumlah": "", "waktu": now_input(), "keterangan": ""}
    if form["jenis"] not in ("masuk", "keluar"):
        form["jenis"] = "masuk"
    token = None
    if request.method == "POST":
        f = request.form
        form = {k: f.get(k, "").strip() for k in ("jenis", "item_id", "jumlah", "waktu", "keterangan")}
        token = f.get("form_token", "")
        errors = []
        if form["jenis"] not in ("masuk", "keluar"):
            errors.append("Pilih jenis: barang masuk atau barang keluar.")
        item = None
        try:
            item = q_one("SELECT id, nama FROM items WHERE id = ? AND aktif = 1",
                         (parse_int(form["item_id"], 1, 10**9),))
        except ValueError:
            pass
        if item is None:
            errors.append("Pilih barang terlebih dahulu.")
        try:
            jumlah = parse_int(form["jumlah"], 1, 1_000_000)
        except ValueError:
            jumlah = 0
            errors.append("Jumlah harus berupa bilangan bulat positif.")
        waktu = parse_waktu(form["waktu"], errors)
        ket = clean(form["keterangan"], 200)
        if form["jenis"] == "keluar" and not ket:
            errors.append("Barang keluar selain penjualan wajib diberi keterangan, misalnya rusak saat dipajang.")
        if not errors and form["jenis"] == "keluar":
            errors += check_stock([{"id": item["id"], "nama": item["nama"], "jumlah": jumlah}])
        if not errors:
            if not consume_form_token(token):
                flash("Catatan ini sudah tersimpan sebelumnya.", "info")
                return redirect(url_for("mutasi"))
            db = get_db()
            with db:
                db.execute(
                    "INSERT INTO movements(waktu, item_id, jenis, jumlah, keterangan, dicatat_oleh) "
                    "VALUES (?,?,?,?,?,?)",
                    (waktu, item["id"], form["jenis"], jumlah, ket or None, g.user["id"]))
                audit(db, "mutasi", f"Barang {form['jenis']}: {item['nama']}, {jumlah} unit" + (f" ({ket})" if ket else ""))
            flash(f"Barang {form['jenis']} dicatat: {item['nama']}, {jumlah} unit.", "ok")
            return redirect(url_for("mutasi"))
        for e in errors:
            flash(e, "error")
    return render_template("mutasi_form.html", form=form, katalog=catalog(),
                           form_token=token if token and token in session.get("ft", []) else new_form_token())


# ---------------------------------------------------------------------- penjualan
@app.route("/penjualan")
def penjualan():
    where, params = ["1=1"], []
    metode = request.args.get("metode", "")
    if metode in METODE:
        where.append("s.metode = ?")
        params.append(metode)
    else:
        metode = ""
    status = request.args.get("status", "")
    if status in ("selesai", "batal"):
        where.append("s.status = ?")
        params.append(status)
    else:
        status = ""
    dari, sampai = date_filters("s.waktu", where, params)
    w = " AND ".join(where)
    rows, pager = paged(
        "SELECT s.*, u.nama AS pencatat, "
        "(SELECT SUM(jumlah) FROM sale_items WHERE sale_id = s.id) AS qty "
        "FROM sales s JOIN users u ON u.id = s.dicatat_oleh WHERE " + w,
        "SELECT COUNT(*) FROM sales s WHERE " + w, params, "ORDER BY s.waktu DESC, s.id DESC")
    ringkas = q_one("SELECT COUNT(*) AS n, COALESCE(SUM(total), 0) AS t FROM sales s WHERE "
                    + w + " AND s.status = 'selesai'", params)
    return render_template("penjualan.html", rows=rows, pager=pager, metode=metode, status=status,
                           dari=dari, sampai=sampai, ringkas=ringkas, metode_list=METODE)


def read_sale_form():
    f = request.form
    errors, lines = [], []
    waktu = parse_waktu(f.get("waktu", ""), errors)
    metode = f.get("metode", "")
    if metode not in METODE:
        errors.append("Pilih metode pembayaran: tunai, QRIS, atau transfer.")
    ids, qtys, prices = f.getlist("item_id"), f.getlist("jumlah"), f.getlist("harga")
    if not (len(ids) == len(qtys) == len(prices)):
        errors.append("Data barang tidak lengkap.")
    else:
        for raw_id, raw_qty, raw_price in zip(ids, qtys, prices):
            try:
                item = q_one("SELECT i.id, i.nama, b.nama AS merek, i.aktif FROM items i "
                             "JOIN brands b ON b.id = i.brand_id WHERE i.id = ?",
                             (parse_int(raw_id, 1, 10**9),))
                jumlah = parse_int(raw_qty, 1, 100_000)
                harga = parse_rupiah(raw_price)
            except ValueError:
                errors.append("Ada baris barang dengan jumlah atau harga yang tidak valid.")
                break
            if item is None or not item["aktif"]:
                errors.append("Ada barang yang tidak ditemukan atau sudah nonaktif.")
                break
            lines.append({"id": item["id"], "nama": item["nama"], "merek": item["merek"],
                          "jumlah": jumlah, "harga": harga})
    if not lines and not errors:
        errors.append("Tambahkan minimal satu barang.")
    if not errors:
        errors += check_stock(lines)
    return {"waktu": f.get("waktu", ""), "metode": metode, "catatan": clean(f.get("catatan"), 200),
            "lines": lines, "waktu_db": waktu}, errors


@app.route("/penjualan/baru", methods=["GET", "POST"])
@tulis_only
def penjualan_baru():
    form = {"waktu": now_input(), "metode": "Tunai", "catatan": "", "lines": []}
    token = None
    if request.method == "POST":
        form, errors = read_sale_form()
        token = request.form.get("form_token", "")
        if not errors:
            if not consume_form_token(token):
                flash("Penjualan ini sudah tersimpan sebelumnya.", "info")
                return redirect(url_for("penjualan"))
            total = sum(l["jumlah"] * l["harga"] for l in form["lines"])
            db = get_db()
            with db:
                sale_id = db.execute(
                    "INSERT INTO sales(waktu, metode, total, catatan, dicatat_oleh) VALUES (?,?,?,?,?)",
                    (form["waktu_db"], form["metode"], total, form["catatan"] or None, g.user["id"])).lastrowid
                for l in form["lines"]:
                    db.execute("INSERT INTO sale_items(sale_id, item_id, jumlah, harga) VALUES (?,?,?,?)",
                               (sale_id, l["id"], l["jumlah"], l["harga"]))
                    # Setiap barang yang terjual tercatat sebagai barang keluar.
                    db.execute("INSERT INTO movements(waktu, item_id, jenis, jumlah, keterangan, sale_id, dicatat_oleh) "
                               "VALUES (?,?,'keluar',?,?,?,?)",
                               (form["waktu_db"], l["id"], l["jumlah"], f"Penjualan #{sale_id}", sale_id, g.user["id"]))
                audit(db, "penjualan", f"Penjualan #{sale_id}, {form['metode']}, total {rupiah(total)}, "
                                       f"{len(form['lines'])} jenis barang")
            flash(f"Penjualan #{sale_id} dicatat, total {rupiah(total)}.", "ok")
            return redirect(url_for("penjualan_detail", sale_id=sale_id))
        for e in errors:
            flash(e, "error")
    return render_template("penjualan_form.html", form=form, katalog=catalog(), metode_list=METODE,
                           form_token=token if token and token in session.get("ft", []) else new_form_token())


@app.route("/penjualan/<int:sale_id>")
def penjualan_detail(sale_id):
    sale = q_one("SELECT s.*, u.nama AS pencatat, ub.nama AS pembatal FROM sales s "
                 "JOIN users u ON u.id = s.dicatat_oleh LEFT JOIN users ub ON ub.id = s.dibatalkan_oleh "
                 "WHERE s.id = ?", (sale_id,)) or abort(404)
    lines = q_all("SELECT si.*, i.nama, i.kode, b.nama AS merek FROM sale_items si "
                  "JOIN items i ON i.id = si.item_id JOIN brands b ON b.id = i.brand_id "
                  "WHERE si.sale_id = ? ORDER BY si.id", (sale_id,))
    return render_template("penjualan_detail.html", sale=sale, lines=lines)


@app.post("/penjualan/<int:sale_id>/batal")
@tulis_only
def penjualan_batal(sale_id):
    sale = q_one("SELECT * FROM sales WHERE id = ?", (sale_id,)) or abort(404)
    alasan = clean(request.form.get("alasan"), 200)
    if sale["status"] == "batal":
        flash("Penjualan ini sudah dibatalkan sebelumnya.", "info")
    elif not alasan:
        flash("Alasan pembatalan wajib diisi.", "error")
    else:
        db = get_db()
        with db:
            changed = db.execute(
                "UPDATE sales SET status = 'batal', dibatalkan_waktu = ?, dibatalkan_oleh = ?, alasan_batal = ? "
                "WHERE id = ? AND status = 'selesai'", (now_db(), g.user["id"], alasan, sale_id)).rowcount
            if changed:  # barang dikembalikan ke stok lewat catatan barang masuk, riwayat tidak dihapus
                audit(db, "penjualan_batal", f"Penjualan #{sale_id} dibatalkan. Alasan: {alasan}")
                for l in db.execute("SELECT item_id, jumlah FROM sale_items WHERE sale_id = ?", (sale_id,)).fetchall():
                    db.execute("INSERT INTO movements(waktu, item_id, jenis, jumlah, keterangan, sale_id, dicatat_oleh) "
                               "VALUES (?,?,'masuk',?,?,?,?)",
                               (now_db(), l["item_id"], l["jumlah"], f"Pembatalan penjualan #{sale_id}", sale_id, g.user["id"]))
        flash(f"Penjualan #{sale_id} dibatalkan. Barangnya dikembalikan ke stok.", "ok")
    return redirect(url_for("penjualan_detail", sale_id=sale_id))


# ----------------------------------------------------------------------- laporan
def periode():
    today = date.today()
    dari = valid_date(request.args.get("dari")) or today.replace(day=1).isoformat()
    sampai = valid_date(request.args.get("sampai")) or today.isoformat()
    if dari > sampai:
        dari, sampai = sampai, dari
    return dari, sampai


@app.route("/laporan")
def laporan():
    dari, sampai = periode()
    p = (dari, sampai)
    sel = "s.status = 'selesai' AND date(s.waktu) BETWEEN ? AND ?"
    ringkas = q_one(f"SELECT COUNT(*) AS n, COALESCE(SUM(s.total), 0) AS t FROM sales s WHERE {sel}", p)
    qty = q_one("SELECT COALESCE(SUM(si.jumlah), 0) FROM sale_items si JOIN sales s ON s.id = si.sale_id "
                f"WHERE {sel}", p)[0]
    batal = q_one("SELECT COUNT(*) FROM sales s WHERE s.status = 'batal' AND date(s.waktu) BETWEEN ? AND ?", p)[0]
    metode = q_all(f"SELECT s.metode, COUNT(*) AS n, SUM(s.total) AS t FROM sales s WHERE {sel} "
                   "GROUP BY s.metode ORDER BY t DESC", p)
    terlaris = q_all(
        "SELECT i.nama, b.nama AS merek, SUM(si.jumlah) AS qty, SUM(si.jumlah * si.harga) AS omzet "
        "FROM sale_items si JOIN sales s ON s.id = si.sale_id JOIN items i ON i.id = si.item_id "
        f"JOIN brands b ON b.id = i.brand_id WHERE {sel} GROUP BY i.id ORDER BY qty DESC, omzet DESC LIMIT 10", p)
    kategori = q_all(
        "SELECT c.nama AS kategori, SUM(si.jumlah) AS qty, SUM(si.jumlah * si.harga) AS omzet "
        "FROM sale_items si JOIN sales s ON s.id = si.sale_id JOIN items i ON i.id = si.item_id "
        f"JOIN categories c ON c.id = i.category_id WHERE {sel} GROUP BY c.id ORDER BY omzet DESC", p)
    harian = q_all(f"SELECT date(s.waktu) AS tgl, COUNT(*) AS n, SUM(s.total) AS t FROM sales s WHERE {sel} "
                   "GROUP BY tgl ORDER BY tgl DESC", p)
    today = date.today()
    bulan_lalu_akhir = today.replace(day=1) - timedelta(days=1)
    cepat = [("Hari ini", today.isoformat(), today.isoformat()),
             ("7 hari terakhir", (today - timedelta(days=6)).isoformat(), today.isoformat()),
             ("Bulan ini", today.replace(day=1).isoformat(), today.isoformat()),
             ("Bulan lalu", bulan_lalu_akhir.replace(day=1).isoformat(), bulan_lalu_akhir.isoformat())]
    return render_template("laporan.html", dari=dari, sampai=sampai, ringkas=ringkas, qty=qty, batal=batal,
                           metode=metode, terlaris=terlaris, kategori=kategori, harian=harian, cepat=cepat)


@app.route("/laporan/penjualan.xlsx")
def laporan_xlsx():
    dari, sampai = periode()
    rows = q_all(
        "SELECT s.id, s.waktu, s.metode, s.status, i.kode, i.nama, b.nama AS merek, c.nama AS kategori, "
        "si.jumlah, si.harga, si.jumlah * si.harga AS subtotal, u.nama AS pencatat, s.catatan "
        "FROM sales s JOIN sale_items si ON si.sale_id = s.id JOIN items i ON i.id = si.item_id "
        "JOIN brands b ON b.id = i.brand_id JOIN categories c ON c.id = i.category_id "
        "JOIN users u ON u.id = s.dicatat_oleh WHERE date(s.waktu) BETWEEN ? AND ? "
        "ORDER BY s.waktu, s.id, si.id", (dari, sampai))
    cols = [("No. penjualan", 13, "angka"), ("Waktu", 17, "waktu"), ("Metode", 10, "teks"), ("Status", 9, "teks"),
            ("Kode", 16, "teks"), ("Barang", 34, "teks"), ("Merek", 16, "teks"), ("Kategori", 20, "teks"),
            ("Jumlah", 9, "angka"), ("Harga", 13, "rupiah"), ("Subtotal", 13, "rupiah"),
            ("Dicatat oleh", 16, "teks"), ("Catatan", 30, "teks")]
    return xlsx_response(f"penjualan-{dari}-sd-{sampai}.xlsx", "Penjualan", cols,
                         [[r["id"], r["waktu"], r["metode"], r["status"], r["kode"] or "", r["nama"], r["merek"],
                           r["kategori"], r["jumlah"], r["harga"], r["subtotal"], r["pencatat"], r["catatan"] or ""]
                          for r in rows])


# ------------------------------------------------------------ komputer berizin
@app.route("/komputer")
@pemilik_only
def komputer():
    rows = q_all("SELECT * FROM computers ORDER BY nama")
    return render_template("komputer.html", rows=rows, config_nets=[str(n) for n in ALLOWED_NETS],
                           ip_anda=request.remote_addr)


@app.post("/komputer/baru")
@pemilik_only
def komputer_baru():
    nama = clean(request.form.get("nama"), 60)
    if not nama:
        flash("Nama perangkat wajib diisi, misalnya HP Pak Joseph.", "error")
        return redirect(url_for("komputer"))
    try:
        alamat = parse_alamat(request.form.get("alamat", ""))
        with get_db() as db:
            db.execute("INSERT INTO computers(nama, alamat, dibuat) VALUES (?,?,?)", (nama, alamat, now_db()))
            audit(db, "izin_perangkat", f"{nama} ({alamat}) diizinkan")
        flash(f"{nama} ({alamat}) diizinkan mengakses situs.", "ok")
    except ValueError as exc:
        flash(str(exc), "error")
    except sqlite3.IntegrityError:
        flash("Alamat itu sudah terdaftar.", "error")
    return redirect(url_for("komputer"))


@app.post("/komputer/<int:cid>/hapus")
@pemilik_only
def komputer_hapus(cid):
    row = q_one("SELECT * FROM computers WHERE id = ?", (cid,)) or abort(404)
    with get_db() as db:
        db.execute("DELETE FROM computers WHERE id = ?", (cid,))
        audit(db, "cabut_perangkat", f"Izin {row['nama']} ({row['alamat']}) dicabut")
    flash(f"Izin untuk {row['nama']} ({row['alamat']}) dicabut.", "ok")
    return redirect(url_for("komputer"))


# ------------------------------------------------------------------------ cadangan
@app.route("/cadangan")
def cadangan():
    return render_template("cadangan.html", berkas=list_backups(), folder2=str(BACKUP_DIR2) if BACKUP_DIR2 else "")


@app.route("/cadangan/unduh/<nama>")
def cadangan_unduh(nama):
    if not BACKUP_RE.fullmatch(nama) or not (BACKUP_DIR / nama).is_file():
        abort(404)
    return send_from_directory(BACKUP_DIR, nama, as_attachment=True)


@app.post("/cadangkan")
@pemilik_only
def cadangkan():
    try:
        target, copied = make_backup()
        with get_db() as db:
            audit(db, "cadangan", f"Cadangan manual {target.name}")
        flash(f"Cadangan dibuat: {target.name}.", "ok")
        if copied is False:
            flash("Salinan ke lokasi kedua gagal. Periksa flashdisk atau folder tujuan.", "error")
    except (OSError, sqlite3.Error) as exc:
        flash(f"Cadangan gagal dibuat: {exc}", "error")
    return redirect(request.referrer or url_for("cadangan"))



@app.post("/cadangan/pulihkan")
@pemilik_only
def cadangan_pulihkan():
    """Pulihkan seluruh database dari satu berkas cadangan. Data saat ini disimpan dulu sebagai sebelum-pulih-*.db."""
    nama = request.form.get("berkas", "")
    key = f"pulih:{g.user['id']}"
    pemilik = q_one("SELECT password_hash FROM users WHERE id = ?", (g.user["id"],))
    if throttled(key):
        flash("Terlalu banyak percobaan. Tunggu 5 menit, lalu coba lagi.", "error")
        return redirect(url_for("cadangan"))
    if not check_password_hash(pemilik["password_hash"], request.form.get("sandi", "")):
        FAILS[key].append(time.time())
        flash("Kata sandi Anda salah. Pemulihan tidak dilakukan.", "error")
        return redirect(url_for("cadangan"))
    src_path = BACKUP_DIR / nama
    if not BACKUP_RE.fullmatch(nama) or not src_path.is_file():
        flash("Berkas cadangan tidak ditemukan.", "error")
        return redirect(url_for("cadangan"))
    FAILS.pop(key, None)
    pelaku, pelaku_id = g.user["username"], g.user["id"]
    ip = request.remote_addr
    safety = BACKUP_DIR / f"sebelum-pulih-{datetime.now():%Y%m%d-%H%M%S}.db"
    try:
        check = sqlite3.connect(src_path)
        try:
            ok = check.execute("PRAGMA integrity_check").fetchone()[0] == "ok"
        finally:
            check.close()
        if not ok:
            flash("Berkas cadangan ini rusak. Pilih cadangan lain. Data saat ini tidak diubah.", "error")
            return redirect(url_for("cadangan"))
        BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        s, d = sqlite3.connect(DB_PATH), sqlite3.connect(safety)
        try:
            s.backup(d)
        finally:
            d.close()
            s.close()
        src, dst = sqlite3.connect(src_path), sqlite3.connect(DB_PATH)
        try:
            src.backup(dst)
        finally:
            dst.close()
            src.close()
        conn = connect()
        try:
            init_schema(conn)  # cadangan lama otomatis dinaikkan ke skema terbaru
            masih = conn.execute("SELECT id FROM users WHERE id = ? AND username = ?", (pelaku_id, pelaku)).fetchone()
            conn.execute("INSERT INTO audit_log(waktu, user_id, aksi, rincian, ip) VALUES (?,?,?,?,?)",
                         (now_detik(), masih["id"] if masih else None, "pulihkan",
                          f"{pelaku} memulihkan database dari {nama}. Data sebelumnya disimpan sebagai {safety.name}", ip))
            conn.commit()
        finally:
            conn.close()
    except (OSError, sqlite3.Error) as exc:
        flash(f"Pemulihan gagal: {exc}. Data sebelumnya tersimpan di {safety.name} bila sempat dibuat.", "error")
        return redirect(url_for("cadangan"))
    session.clear()  # akun dan kata sandi ikut kembali ke kondisi cadangan, jadi semua orang masuk ulang
    flash(f"Database dipulihkan dari {nama}. Silakan masuk kembali.", "ok")
    return redirect(url_for("login"))


# ----------------------------------------------------------------- kelola akun
@app.route("/akun/kelola", methods=["GET", "POST"])
@pemilik_only
def akun_kelola():
    dipilih = request.form.get("user_id", "")
    if request.method == "POST":
        key = f"kelola:{g.user['id']}"
        pemilik = q_one("SELECT password_hash FROM users WHERE id = ?", (g.user["id"],))
        target = q_one("SELECT id, username, nama FROM users WHERE id = ?", (request.form.get("user_id", type=int) or 0,))
        baru, ulang = request.form.get("baru", ""), request.form.get("ulang", "")
        if throttled(key):
            flash("Terlalu banyak percobaan. Tunggu 5 menit, lalu coba lagi.", "error")
        elif target is None:
            flash("Pilih akun yang ingin direset.", "error")
        elif not check_password_hash(pemilik["password_hash"], request.form.get("sandi_anda", "")):
            FAILS[key].append(time.time())
            flash("Kata sandi Anda salah. Kata sandi akun tidak diubah.", "error")
        elif len(baru) < 8:
            flash("Kata sandi baru minimal 8 karakter.", "error")
        elif baru != ulang:
            flash("Pengulangan kata sandi tidak sama.", "error")
        else:
            hashed = generate_password_hash(baru)
            with get_db() as db:
                db.execute("UPDATE users SET password_hash = ? WHERE id = ?", (hashed, target["id"]))
                audit(db, "reset_sandi", f"Kata sandi akun {target['username']} ({target['nama']}) direset")
            FAILS.pop(key, None)
            if target["id"] == g.user["id"]:
                session["pv"] = pv_of(hashed)
            flash(f"Kata sandi akun {target['username']} diganti. Pengguna itu harus masuk lagi dengan kata sandi baru.", "ok")
            return redirect(url_for("akun_kelola"))
    akun_list = q_all("SELECT id, username, nama, role FROM users "
                      "ORDER BY CASE role WHEN 'pemilik' THEN 0 ELSE 1 END, username")
    return render_template("akun_kelola.html", akun_list=akun_list, dipilih=dipilih)


# ------------------------------------------------------------------ jejak audit
@app.route("/audit")
@pemilik_only
def audit_halaman():
    where, params = ["1=1"], []
    pengguna = request.args.get("pengguna", "")
    if pengguna == "tamu":
        where.append("a.user_id IS NULL")
    elif pengguna.isdigit():
        where.append("a.user_id = ?")
        params.append(int(pengguna))
    else:
        pengguna = ""
    aksi = request.args.get("aksi", "")
    if aksi in AUDIT_AKSI:
        where.append("a.aksi = ?")
        params.append(aksi)
    else:
        aksi = ""
    dari, sampai = date_filters("a.waktu", where, params)
    w = " AND ".join(where)
    rows, pager = paged(
        "SELECT a.*, u.nama AS pelaku, u.username AS pelaku_user FROM audit_log a "
        "LEFT JOIN users u ON u.id = a.user_id WHERE " + w,
        "SELECT COUNT(*) FROM audit_log a WHERE " + w, params, "ORDER BY a.id DESC")
    return render_template("audit.html", rows=rows, pager=pager, pengguna=pengguna, aksi=aksi, dari=dari,
                           sampai=sampai, akun_list=q_all("SELECT id, nama, username FROM users ORDER BY nama"),
                           aksi_list=AUDIT_AKSI)


# ----------------------------------------------------------------- perintah CLI
def cmd_init():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    conn = connect()
    init_schema(conn)
    if conn.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0:
        print("Akun dibuat dengan kata sandi awal berikut (segera ganti lewat menu Akun saya):")
        for username, nama, role, pw in (("pemilik", "Pak Joseph", "pemilik", DEFAULT_PW_PEMILIK),
                                         ("manajer", "Manajer", "manajer", DEFAULT_PW_MANAJER)):
            conn.execute("INSERT INTO users(username, nama, role, password_hash) VALUES (?,?,?,?)",
                         (username, nama, role, generate_password_hash(pw)))
            print(f"  {username:<8} ({ROLE_LABEL[role]})  kata sandi: {pw}")
        print("Kata sandi bisa diganti lewat menu Akun di situs, atau: python app.py atur-sandi NAMA_PENGGUNA")
    else:
        print("Database sudah ada dan memiliki akun. Tidak ada yang diubah.")
    conn.commit()
    conn.close()


def cmd_atur_sandi(username):
    conn = connect()
    user = conn.execute("SELECT id FROM users WHERE username = ?", (username.lower(),)).fetchone()
    if not user:
        sys.exit(f"Pengguna '{username}' tidak ditemukan.")
    pw = getpass.getpass("Kata sandi baru (minimal 8 karakter): ")
    if len(pw) < 8 or pw != getpass.getpass("Ulangi kata sandi: "):
        sys.exit("Kata sandi terlalu pendek atau tidak sama. Tidak ada yang diubah.")
    conn.execute("UPDATE users SET password_hash = ? WHERE id = ?", (generate_password_hash(pw), user["id"]))
    try:
        conn.execute("INSERT INTO audit_log(waktu, user_id, aksi, rincian, ip) VALUES (?,?,?,?,?)",
                     (now_detik(), None, "reset_sandi", f"Kata sandi akun {username.lower()} diatur lewat terminal",
                      "terminal"))
    except sqlite3.OperationalError:
        pass  # database lama belum punya jejak audit; tabelnya dibuat saat situs dijalankan
    conn.commit()
    print("Kata sandi diperbarui.")


def cmd_demo():
    conn = connect()
    init_schema(conn)
    manajer = conn.execute("SELECT id FROM users WHERE role = 'manajer'").fetchone()
    if not manajer:
        sys.exit("Jalankan dulu: python app.py init")
    if conn.execute("SELECT COUNT(*) FROM items").fetchone()[0]:
        sys.exit("Database sudah berisi barang. Data contoh tidak ditambahkan.")
    items = [
        ("Mouse Gaming G102", "Logitech", "Mouse", 245000, 3),
        ("Mouse Wireless M331", "Logitech", "Mouse", 189000, 3),
        ("Keyboard Mekanikal 87 Tombol", "Rexus", "Keyboard", 385000, 2),
        ("Keyboard Mekanikal K552", "Redragon", "Keyboard", 420000, 2),
        ("TWS Bluetooth 5.3", "Baseus", "TWS", 215000, 3),
        ("Kursi Gaming Ergonomis", "Rexus", "Kursi Gaming", 1850000, 1),
        ("Meja Elektrik 140 cm", "Fantech", "Meja Elektrik", 3250000, 1),
        ("Kabel Charger Type-C 1 m", "Anker", "Aksesoris HP", 89000, 5),
        ("Tempered Glass 6.7 inci", "Spigen", "Aksesoris HP", 75000, 5),
        ("Flashdisk 64 GB", "SanDisk", "Aksesoris Komputer", 85000, 4),
        ("Mousepad Gaming XL", "Rexus", "Aksesoris Komputer", 79000, 3),
        ("Stik Game Wireless", "Rexus", "Video Game", 275000, 2),
    ]
    rng = random.Random(7)
    now = datetime.now()
    mid = manajer["id"]
    for n, (nama, merek, kat, harga, minimum) in enumerate(items, start=1):
        item_id = conn.execute(
            "INSERT INTO items(kode, nama, brand_id, category_id, harga, stok_minimum, aktif, dibuat) "
            "VALUES (?,?,?,?,?,?,1,?)",
            (f"CC-{n:03d}", nama, ref_id(conn, "brands", merek), ref_id(conn, "categories", kat), harga, minimum,
             (now - timedelta(days=14)).strftime("%Y-%m-%d %H:%M"))).lastrowid
        conn.execute("INSERT INTO movements(waktu, item_id, jenis, jumlah, keterangan, dicatat_oleh) "
                     "VALUES (?,?,'masuk',?,'Stok awal',?)",
                     ((now - timedelta(days=12)).strftime("%Y-%m-%d 09:00"), item_id, rng.randint(10, 25), mid))
        if n % 2:
            conn.execute("INSERT INTO movements(waktu, item_id, jenis, jumlah, dicatat_oleh) "
                         "VALUES (?,?,'masuk',?,?)",
                         ((now - timedelta(days=9)).strftime("%Y-%m-%d 10:00"), item_id, rng.randint(5, 10), mid))
    for _ in range(14):
        waktu = (now - timedelta(days=rng.randint(0, 6))).replace(hour=rng.randint(9, 20), minute=rng.randint(0, 59))
        picks = rng.sample(range(1, len(items) + 1), rng.randint(1, 3))
        lines = [(i, rng.randint(1, 2), items[i - 1][3]) for i in picks]
        stamp = waktu.strftime("%Y-%m-%d %H:%M")
        sale_id = conn.execute("INSERT INTO sales(waktu, metode, total, dicatat_oleh) VALUES (?,?,?,?)",
                               (stamp, rng.choice(METODE), sum(q * p for _, q, p in lines), mid)).lastrowid
        for i, q, p in lines:
            conn.execute("INSERT INTO sale_items(sale_id, item_id, jumlah, harga) VALUES (?,?,?,?)", (sale_id, i, q, p))
            conn.execute("INSERT INTO movements(waktu, item_id, jenis, jumlah, keterangan, sale_id, dicatat_oleh) "
                         "VALUES (?,?,'keluar',?,?,?,?)", (stamp, i, q, f"Penjualan #{sale_id}", sale_id, mid))
    conn.commit()
    conn.close()
    print("Data contoh ditambahkan: 12 barang, stok awal, dan 14 penjualan.")


def cmd_pulihkan(nama):
    if not nama:
        files = list_backups()
        if not files:
            sys.exit("Belum ada cadangan di folder " + str(BACKUP_DIR))
        print("Cadangan yang tersedia (terbaru di atas):")
        for f in files[:20]:
            print(f"  {f['nama']}   {f['waktu']:%d-%m-%Y %H:%M}   {ukuran(f['ukuran'])}")
        print("\nPulihkan dengan: python app.py pulihkan NAMA_BERKAS")
        return
    src = BACKUP_DIR / nama
    if not BACKUP_RE.fullmatch(nama) or not src.is_file():
        sys.exit("Berkas cadangan tidak ditemukan. Jalankan 'python app.py pulihkan' untuk melihat daftar.")
    check = sqlite3.connect(src)
    try:
        ok = check.execute("PRAGMA integrity_check").fetchone()[0] == "ok"
    finally:
        check.close()
    if not ok:
        sys.exit("Berkas cadangan ini rusak. Pilih cadangan lain.")
    print("PERHATIAN: hentikan dulu situs (tutup jendela jalankan-toko) sebelum memulihkan.")
    print("Data saat ini akan diganti dengan isi", nama)
    if input("Ketik YA untuk melanjutkan: ").strip().upper() != "YA":
        sys.exit("Dibatalkan. Tidak ada yang diubah.")
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    if DB_PATH.exists():
        safety = BACKUP_DIR / f"sebelum-pulih-{datetime.now():%Y%m%d-%H%M%S}.db"
        s, d = sqlite3.connect(DB_PATH), sqlite3.connect(safety)
        try:
            s.backup(d)
        finally:
            d.close()
            s.close()
        print("Data sebelumnya disimpan di", safety)
    for suffix in ("-wal", "-shm"):
        Path(str(DB_PATH) + suffix).unlink(missing_ok=True)
    shutil.copy2(src, DB_PATH)
    print("Database dipulihkan dari", nama)


def cmd_jalankan():
    if not DB_PATH.exists():
        sys.exit("Database belum ada. Jalankan dulu: python app.py init")
    conn = connect()
    init_schema(conn)  # menaikkan database lama ke skema terbaru bila perlu
    conn.close()
    shown = "127.0.0.1" if HOST in ("0.0.0.0", "::") else HOST
    print(f"{STORE_NAME}: buka http://{shown}:{PORT}")
    print("Alamat yang diizinkan dari pengaturan:", ", ".join(str(n) for n in ALLOWED_NETS))
    for n in ALLOWED_NETS:
        if not (n.is_private or n.is_loopback):
            print(f"PERINGATAN: {n} bukan alamat jaringan lokal. Situs tidak boleh terbuka dari internet (BR-14).")
    try:
        from waitress import serve
    except ImportError:
        app.run(host=HOST, port=PORT)
    else:
        serve(app, host=HOST, port=PORT, threads=4)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="cmd")
    for name in ("jalankan", "init", "demo", "cadangkan"):
        sub.add_parser(name)
    sandi = sub.add_parser("atur-sandi")
    sandi.add_argument("username")
    pulih = sub.add_parser("pulihkan")
    pulih.add_argument("berkas", nargs="?")
    args = parser.parse_args()
    cmd = args.cmd or "jalankan"
    if cmd == "init":
        cmd_init()
    elif cmd == "demo":
        cmd_demo()
    elif cmd == "atur-sandi":
        cmd_atur_sandi(args.username)
    elif cmd == "pulihkan":
        cmd_pulihkan(args.berkas)
    elif cmd == "cadangkan":
        target, copied = make_backup()
        print("Cadangan dibuat:", target)
        if copied is False:
            print("Salinan ke lokasi kedua gagal.")
    else:
        cmd_jalankan()


if __name__ == "__main__":
    main()
