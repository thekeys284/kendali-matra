import io
import os
import re
import hmac
import json
import time
import base64
import shutil
import socket
import hashlib
import secrets
import sqlite3
import tempfile
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import quote_plus
from datetime import datetime, date, timedelta
from typing import List, Optional

import pandas as pd
import requests
try:
    import urllib3.util.connection as _urllib3_cn
    _urllib3_cn.allowed_gai_family = lambda: socket.AF_INET
except Exception:
    pass
from PIL import Image
from pypdf import PdfReader
from docx import Document
from docx.shared import Inches, Pt

from fastapi import FastAPI, Request, Form, UploadFile, File, HTTPException, Cookie
from fastapi.responses import HTMLResponse, JSONResponse, FileResponse, RedirectResponse, Response
from fastapi.templating import Jinja2Templates

app = FastAPI(title="Kendali Mitra — Matching PES SE2026")
templates = Jinja2Templates(directory="templates")
templates.env.filters["ribuan"] = lambda v: f"{int(v or 0):,}".replace(",", ".")

DATA_DIR = os.getenv("DATA_DIR", ".")
UPLOAD_DIR = os.getenv("UPLOAD_DIR", os.path.join(DATA_DIR, "uploads"))
GENERATED_DIR = os.getenv("GENERATED_DIR", os.path.join(DATA_DIR, "generated"))
DB_PATH = os.getenv("DB_PATH", os.path.join(DATA_DIR, "laporan_pes.db"))
TEMPLATE_DOCX = os.getenv("TEMPLATE_DOCX", "template_laporan.docx")

if os.path.dirname(DB_PATH):
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(GENERATED_DIR, exist_ok=True)

DEFAULT_GAS_URL = "https://script.google.com/macros/s/AKfycbyRxVg_mq0pZjXTHIeaLR2o28nSf4jGGkIYVIQskZf7ujbRwZDcbZ2PIEj8T5Widiz6/exec"
DEFAULT_DRIVE_FOLDER_URL = "https://drive.google.com/drive/folders/1jFE5PPJfP8F4jbm1xIbmSMsMjTxFVRbG"

SESSION_IDLE_MINUTES = int(os.getenv("SESSION_IDLE_MINUTES", "30"))
SESSION_MAX_HOURS = int(os.getenv("SESSION_MAX_HOURS", "12"))
SESSION_IDLE_SECONDS = SESSION_IDLE_MINUTES * 60
SESSION_MAX_SECONDS = SESSION_MAX_HOURS * 3600


def hash_password(password: str) -> str:
    return hashlib.sha256(password.strip().encode("utf-8")).hexdigest()


def verify_password(plain_password: str, stored_hash: str) -> bool:
    return hmac.compare_digest(hash_password(plain_password), stored_hash or "")


# ==========================================
# 1. INISIALISASI DATABASE SQLITE
# ==========================================
def init_db():
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.execute("PRAGMA journal_mode=WAL;")
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            nama_petugas TEXT NOT NULL,
            nik TEXT DEFAULT '',
            sobat_id TEXT DEFAULT '',
            sls_dikerjakan TEXT DEFAULT '',
            role TEXT DEFAULT 'petugas',
            provinsi TEXT DEFAULT 'Jawa Timur',
            kabupaten_kota TEXT DEFAULT 'Madiun',
            waktu_pelaksanaan TEXT DEFAULT '9 - 31 Desember 2026',
            tembusan TEXT DEFAULT 'Kepala BPS Kabupaten/Kota',
            active_session_id TEXT DEFAULT '',
            session_started_at INTEGER DEFAULT 0,
            session_last_seen INTEGER DEFAULT 0
        )
    """)

    # Migrasi otomatis jika tabel users lama belum punya kolom tambahan
    cols = [row[1] for row in c.execute("PRAGMA table_info(users)").fetchall()]
    if "password_hash" not in cols:
        c.execute("ALTER TABLE users ADD COLUMN password_hash TEXT DEFAULT ''")
        c.execute("UPDATE users SET password_hash = ? WHERE role = 'admin'", (hash_password("admin"),))
        c.execute("UPDATE users SET password_hash = ? WHERE role != 'admin'", (hash_password("user"),))
    for ucol, udef in [
        ("nik", "TEXT DEFAULT ''"),
        ("sobat_id", "TEXT DEFAULT ''"),
        ("sls_dikerjakan", "TEXT DEFAULT ''"),
        ("active_session_id", "TEXT DEFAULT ''"),
        ("session_started_at", "INTEGER DEFAULT 0"),
        ("session_last_seen", "INTEGER DEFAULT 0"),
    ]:
        if ucol not in cols:
            c.execute(f"ALTER TABLE users ADD COLUMN {ucol} {udef}")

    c.execute("""
        CREATE TABLE IF NOT EXISTS app_settings (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS daily_admin (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            report_date TEXT NOT NULL,
            presensi_status TEXT,
            presensi_jam TEXT,
            presensi_catatan TEXT,
            foto_local_path TEXT,
            foto_drive_url TEXT,
            foto_caption TEXT,
            usaha_json TEXT,
            usaha_drive_url TEXT,
            usaha_source TEXT,
            usaha_excel_confirmed INTEGER DEFAULT 0,
            individu_json TEXT,
            individu_drive_url TEXT,
            individu_source TEXT,
            individu_excel_confirmed INTEGER DEFAULT 0,
            keluarga_json TEXT,
            keluarga_drive_url TEXT,
            keluarga_source TEXT,
            keluarga_excel_confirmed INTEGER DEFAULT 0,
            issues_json TEXT,
            updated_at TEXT,
            UNIQUE(user_id, report_date)
        )
    """)

    # Migrasi otomatis kolom sumber file (pdf/excel) & konfirmasi isian Excel pada daily_admin
    daily_cols = [row[1] for row in c.execute("PRAGMA table_info(daily_admin)").fetchall()]
    for col_name, col_def in [
        ("usaha_source", "TEXT"),
        ("individu_source", "TEXT"),
        ("keluarga_source", "TEXT"),
        ("usaha_excel_confirmed", "INTEGER DEFAULT 0"),
        ("individu_excel_confirmed", "INTEGER DEFAULT 0"),
        ("keluarga_excel_confirmed", "INTEGER DEFAULT 0"),
    ]:
        if col_name not in daily_cols:
            c.execute(f"ALTER TABLE daily_admin ADD COLUMN {col_name} {col_def}")

    # Backfill label sumber untuk data lama yang sudah terupload sebelum migrasi
    for cat in ("usaha", "individu", "keluarga"):
        rows_missing = c.execute(
            f"SELECT id, {cat}_json FROM daily_admin WHERE {cat}_json IS NOT NULL AND {cat}_json != '' AND ({cat}_source IS NULL OR {cat}_source = '')"
        ).fetchall()
        for rid, raw_json in rows_missing:
            inferred = "excel" if '"source_format": "operator"' in (raw_json or "") else "pdf"
            c.execute(f"UPDATE daily_admin SET {cat}_source = ? WHERE id = ?", (inferred, rid))

    c.execute("""
        CREATE TABLE IF NOT EXISTS admin_activities (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            admin_id INTEGER NOT NULL,
            admin_name TEXT NOT NULL,
            admin_email TEXT NOT NULL,
            activity_date TEXT NOT NULL,
            activity_time TEXT NOT NULL,
            kategori TEXT NOT NULL,
            target_mitra TEXT DEFAULT '',
            uraian TEXT NOT NULL,
            tindak_lanjut TEXT DEFAULT '',
            foto_local_path TEXT,
            foto_drive_url TEXT,
            created_at TEXT NOT NULL
        )
    """)

    c.execute("""
        CREATE TABLE IF NOT EXISTS activity_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            actor_id INTEGER,
            actor_name TEXT,
            actor_email TEXT,
            actor_role TEXT,
            action TEXT NOT NULL,
            target TEXT DEFAULT '',
            detail TEXT DEFAULT '',
            created_at TEXT NOT NULL
        )
    """)

    # Seed akun default (Admin & User biasa) jika tabel users kosong
    if c.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0:
        c.executemany("""
            INSERT INTO users (email, password_hash, nama_petugas, role, provinsi, kabupaten_kota, waktu_pelaksanaan, tembusan)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, [
            ("admin@gmail.com", hash_password("admin"), "Administrator", "admin", "Jawa Timur", "Surabaya", "9 - 31 Desember 2026", "Kepala BPS Provinsi Jawa Timur"),
            ("user@gmail.com", hash_password("user"), "User Petugas", "petugas", "Jawa Timur", "Madiun", "9 - 31 Desember 2026", "Kepala BPS Kabupaten Madiun")
        ])

    c.execute("INSERT OR IGNORE INTO app_settings (key, value) VALUES ('gas_url', ?)", (DEFAULT_GAS_URL,))
    c.execute("INSERT OR IGNORE INTO app_settings (key, value) VALUES ('drive_folder_url', ?)", (DEFAULT_DRIVE_FOLDER_URL,))
    c.execute("INSERT OR IGNORE INTO app_settings (key, value) VALUES ('session_secret', ?)", (secrets.token_hex(32),))
    conn.commit()
    conn.close()

init_db()


def get_db():
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.execute("PRAGMA busy_timeout = 30000;")
    conn.row_factory = sqlite3.Row
    return conn


def log_admin_activity(actor: Optional[dict], action: str, target: str = "", detail: str = ""):
    if not actor:
        return
    try:
        conn = get_db()
        conn.execute("""
            INSERT INTO activity_logs (actor_id, actor_name, actor_email, actor_role, action, target, detail, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            actor.get("id"),
            actor.get("nama_petugas") or "",
            actor.get("email") or "",
            actor.get("role") or "",
            action,
            str(target or "")[:200],
            str(detail or "")[:500],
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ))
        conn.commit()
        conn.close()
    except Exception as e:
        print("Audit log error:", e)


def get_setting(key: str) -> str:
    conn = get_db()
    row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (key,)).fetchone()
    conn.close()
    return row["value"] if row else ""


def get_session_secret() -> str:
    secret = get_setting("session_secret")
    if not secret:
        secret = secrets.token_hex(32)
        conn = get_db()
        conn.execute("INSERT OR REPLACE INTO app_settings (key, value) VALUES ('session_secret', ?)", (secret,))
        conn.commit()
        conn.close()
    return secret


def create_session_token(email: str) -> str:
    email_clean = email.strip().lower()
    sid = secrets.token_hex(16)
    now_ts = int(time.time())
    conn = get_db()
    conn.execute(
        "UPDATE users SET active_session_id = ?, session_started_at = ?, session_last_seen = ? WHERE LOWER(email) = LOWER(?)",
        (sid, now_ts, now_ts, email_clean)
    )
    conn.commit()
    conn.close()
    raw = f"{email_clean}|{sid}"
    payload = base64.urlsafe_b64encode(raw.encode("utf-8")).decode("ascii")
    sig = hmac.new(get_session_secret().encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).hexdigest()
    return f"{payload}.{sig}"


def verify_session_token(token: Optional[str]) -> Optional[tuple[str, str]]:
    if not token or "." not in token:
        return None
    try:
        payload, sig = token.rsplit(".", 1)
        expected_sig = hmac.new(get_session_secret().encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expected_sig):
            return None
        decoded = base64.urlsafe_b64decode(payload.encode("ascii")).decode("utf-8")
        if "|" not in decoded:
            return None
        email, sid = decoded.rsplit("|", 1)
        if not email or not sid:
            return None
        return email, sid
    except Exception:
        return None


def clear_user_session(user_id: int):
    conn = get_db()
    conn.execute("UPDATE users SET active_session_id = '', session_started_at = 0, session_last_seen = 0 WHERE id = ?", (user_id,))
    conn.commit()
    conn.close()


def get_user_by_email(email: Optional[str]):
    if not email:
        return None
    conn = get_db()
    user = conn.execute("SELECT * FROM users WHERE LOWER(email) = LOWER(?)", (email.strip(),)).fetchone()
    conn.close()
    return dict(user) if user else None


def get_current_user_with_reason(session_token: Optional[str]) -> tuple[Optional[dict], Optional[str]]:
    if not session_token:
        return None, None
    parsed = verify_session_token(session_token)
    if not parsed:
        return None, "expired"
    email, sid = parsed
    user = get_user_by_email(email)
    if not user:
        return None, "expired"

    active_sid = user.get("active_session_id") or ""
    if not active_sid:
        return None, "expired"
    if not hmac.compare_digest(active_sid, sid):
        return None, "replaced"

    now_ts = int(time.time())
    started_at = int(user.get("session_started_at") or 0)
    last_seen = int(user.get("session_last_seen") or 0)

    if started_at and (now_ts - started_at) > SESSION_MAX_SECONDS:
        clear_user_session(user["id"])
        return None, "expired"
    if last_seen and (now_ts - last_seen) > SESSION_IDLE_SECONDS:
        clear_user_session(user["id"])
        return None, "idle"

    # Sliding idle timeout: perbarui session_last_seen setiap >= 30 detik aktivitas
    if (now_ts - last_seen) >= 30:
        conn = get_db()
        conn.execute("UPDATE users SET session_last_seen = ? WHERE id = ?", (now_ts, user["id"]))
        conn.commit()
        conn.close()
        user["session_last_seen"] = now_ts

    return user, None


def get_current_user(session_token: Optional[str]):
    user, _ = get_current_user_with_reason(session_token)
    return user


# ==========================================
# 2. KOMPRESI FOTO & PUSH KE GOOGLE DRIVE
# ==========================================
def compress_image(input_path: str, output_path: str, max_width: int = 1200, quality: int = 75):
    with Image.open(input_path) as img:
        if img.mode in ("RGBA", "P"):
            img = img.convert("RGB")
        if img.width > max_width:
            ratio = max_width / float(img.width)
            new_height = int(float(img.height) * ratio)
            img = img.resize((max_width, new_height), Image.Resampling.LANCZOS)
        img.save(output_path, "JPEG", optimize=True, quality=quality)


def push_file_to_drive(filepath: str, filename: str, mime_type: str, subfolder: str) -> str:
    gas_url = get_setting("gas_url")
    if not gas_url or "GANTI_DENGAN" in gas_url:
        return ""
    try:
        with open(filepath, "rb") as f:
            b64_content = base64.b64encode(f.read()).decode("utf-8")
        res = requests.post(gas_url, json={
            "filename": filename,
            "mime_type": mime_type,
            "subfolder": subfolder,
            "file_base64": b64_content
        }, timeout=(8, 25))
        data = res.json()
        if data.get("status") == "success":
            return data.get("file_url", "")
    except Exception as e:
        print("Drive upload error:", e)
    return ""


def _detect_category_from_text(*texts: str) -> str:
    combined = " ".join(str(t or "") for t in texts).lower()
    if "usaha" in combined:
        return "usaha"
    if "individu" in combined:
        return "individu"
    if "keluarga" in combined:
        return "keluarga"
    return ""


def _safe_int(val) -> int:
    if val is None or pd.isna(val):
        return 0
    try:
        return int(float(val))
    except Exception:
        return 0


def _fmt_pct(val) -> str:
    if val is None or pd.isna(val):
        return "0%"
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return "0%"
    return s if s.endswith("%") else f"{s}%"


def _parse_json_rows(raw_json: Optional[str]) -> list[dict]:
    if not raw_json:
        return []
    try:
        items = json.loads(raw_json)
        return items if isinstance(items, list) else []
    except Exception:
        return []


def extract_sls_codes(sls_text: Optional[str]) -> list[str]:
    """Ekstrak daftar kode 16 digit SubSLS unik (urutan terjaga) dari kolom SLS yang dikerjakan."""
    seen = set()
    codes = []
    for code in re.findall(r"\b\d{16}\b", str(sls_text or "")):
        if code not in seen:
            seen.add(code)
            codes.append(code)
    return codes


def extract_row_sls_code(wilayah: Optional[str]) -> str:
    m = re.search(r"\d{16}", str(wilayah or ""))
    return m.group(0) if m else ""


def filter_rows_for_user(rows: list[dict], user: dict) -> tuple[list[dict], int]:
    """Saring baris hasil upload agar hanya SLS yang dikerjakan oleh user yang masuk ke database."""
    allowed_codes = extract_sls_codes(user.get("sls_dikerjakan"))
    if not allowed_codes:
        return rows, 0

    allowed_set = set(allowed_codes)
    # Cek apakah ini format Rekap Operator (12 kolom, tidak punya kode 16 digit SubSLS)
    if rows and all(r.get("source_format") == "operator" for r in rows):
        user_name_norm = re.sub(r"\s+", " ", (user.get("nama_petugas") or "").strip().lower())
        matched = [
            r for r in rows
            if user_name_norm and (
                user_name_norm in re.sub(r"\s+", " ", (r.get("operator") or "").strip().lower())
                or re.sub(r"\s+", " ", (r.get("operator") or "").strip().lower()) in user_name_norm
            )
        ]
        return matched, len(rows) - len(matched)

    filtered = [r for r in rows if extract_row_sls_code(r.get("wilayah")) in allowed_set]
    return filtered, len(rows) - len(filtered)


def is_matching_rows_incomplete(rows: list[dict]) -> bool:
    """True jika hasil konversi PDF/Excel belum melengkapi seluruh kolom tabel Lampiran 3."""
    if not rows:
        return True
    required_pct_keys = (
        "match_pct", "mungkin_pct", "pes_pct", "se_pct",
        "belum_pct", "app_pct", "rej_pct", "selesai_pct", "belum_subsls_pct"
    )
    for r in rows:
        if r.get("source_format") == "operator":
            return True
        if not str(r.get("wilayah") or "").strip():
            return True
        for k in required_pct_keys:
            v = str(r.get(k) or "").strip()
            if not v or v == "-":
                return True
    return False


# ==========================================
# 3. PARSER FILE MATCHING (EXCEL & PDF)
# ==========================================
def parse_matching_file(filepath: str) -> tuple[str, list[dict]]:
    ext = os.path.splitext(filepath)[1].lower()
    filename = os.path.basename(filepath)
    records = []
    category = ""

    if ext in [".xlsx", ".xls"]:
        with pd.ExcelFile(filepath) as xl:
            sheet_names = list(xl.sheet_names)
            sheet_to_use = "Data" if "Data" in sheet_names else sheet_names[0]
            df = xl.parse(sheet_name=sheet_to_use)
        cols_norm = [str(c).strip().lower() for c in df.columns]

        # Format 1: Rekap Progress per Operator (12 kolom: No, Operator, Kabupaten, ..., Target SLS, Target Muatan, ...)
        if "operator" in cols_norm and ("target muatan" in cols_norm or "target sls" in cols_norm):
            category = _detect_category_from_text(filename, " ".join(sheet_names))
            if not category:
                raise ValueError(
                    "Kategori (Usaha/Individu/Keluarga) tidak ditemukan pada nama file Excel Rekap Operator. "
                    "Pastikan nama file mengandung kata 'usaha', 'individu', atau 'keluarga'."
                )

            col_idx = {str(c).strip().lower(): c for c in df.columns}
            for _, row in df.iterrows():
                op_name = str(row.get(col_idx["operator"], "") or "").strip()
                if not op_name or op_name.lower() == "nan":
                    continue
                kab = str(row.get(col_idx.get("kabupaten", ""), "") or "").strip()
                if kab.lower() == "nan":
                    kab = ""
                email_sobat = str(row.get(col_idx.get("email sobat", ""), "") or "").strip()
                if email_sobat.lower() == "nan":
                    email_sobat = ""

                t_sls = _safe_int(row.get(col_idx.get("target sls", "")))
                t_muatan = _safe_int(row.get(col_idx.get("target muatan", "")))
                s_sls = _safe_int(row.get(col_idx.get("selesai sls", "")))
                s_muatan = _safe_int(row.get(col_idx.get("selesai muatan", "")))
                b_sls = _safe_int(row.get(col_idx.get("belum selesai sls", "")))
                b_muatan = _safe_int(row.get(col_idx.get("belum selesai muatan", "")))
                pct_s_sls = _fmt_pct(row.get(col_idx.get("% selesai sls", "")))
                pct_s_muatan = _fmt_pct(row.get(col_idx.get("% selesai muatan", "")))
                pct_b_sls = f"{round(b_sls / t_sls * 100, 2)}%" if t_sls else "0%"
                pct_b_muatan = f"{round(b_muatan / t_muatan * 100, 2)}%" if t_muatan else "0%"

                records.append({
                    "source_format": "operator",
                    "operator": op_name,
                    "kabupaten": kab,
                    "email_sobat": email_sobat,
                    "wilayah": f"{op_name} ({kab})" if kab else op_name,
                    "target": t_muatan,
                    "selesai_muatan_qty": s_muatan,
                    "selesai_muatan_pct": pct_s_muatan,
                    "match_qty": 0, "match_pct": "-",
                    "mungkin_qty": 0, "mungkin_pct": "-",
                    "pes_qty": 0, "pes_pct": "-",
                    "se_qty": 0, "se_pct": "-",
                    "belum_qty": b_muatan, "belum_pct": pct_b_muatan,
                    "app_qty": 0, "app_pct": "-",
                    "rej_qty": 0, "rej_pct": "-",
                    "target_subsls": t_sls,
                    "selesai_qty": s_sls, "selesai_pct": pct_s_sls,
                    "belum_subsls_qty": b_sls, "belum_subsls_pct": pct_b_sls,
                })
        else:
            # Format 2: Laporan Matching Clerical per SubSLS (21 kolom, atau 22 kolom jika ada kolom 'Operator' di depan)
            offset = 1 if (len(cols_norm) >= 22 and cols_norm[0] == "operator") else 0
            target_col = str(df.columns[offset + 1]) if len(df.columns) > offset + 1 else ""
            category = _detect_category_from_text(target_col, " ".join(str(c) for c in df.columns), filename, " ".join(sheet_names))
            if not category:
                raise ValueError(f"Kategori tidak dikenali pada kolom Excel: {target_col or (df.columns[1] if len(df.columns) > 1 else '')}")

            for _, row in df.iterrows():
                vals = list(row.values)
                if len(vals) < offset + 21 or pd.isna(vals[offset]):
                    continue
                wilayah_val = str(vals[offset]).strip()
                if not wilayah_val or wilayah_val.lower() == "nan":
                    continue
                rec = {
                    "wilayah": wilayah_val,
                    "target": _safe_int(vals[offset + 1]),
                    "match_qty": _safe_int(vals[offset + 2]), "match_pct": _fmt_pct(vals[offset + 3]),
                    "mungkin_qty": _safe_int(vals[offset + 4]), "mungkin_pct": _fmt_pct(vals[offset + 5]),
                    "pes_qty": _safe_int(vals[offset + 6]), "pes_pct": _fmt_pct(vals[offset + 7]),
                    "se_qty": _safe_int(vals[offset + 8]), "se_pct": _fmt_pct(vals[offset + 9]),
                    "belum_qty": _safe_int(vals[offset + 10]), "belum_pct": _fmt_pct(vals[offset + 11]),
                    "app_qty": _safe_int(vals[offset + 12]), "app_pct": _fmt_pct(vals[offset + 13]),
                    "rej_qty": _safe_int(vals[offset + 14]), "rej_pct": _fmt_pct(vals[offset + 15]),
                    "target_subsls": _safe_int(vals[offset + 16]),
                    "selesai_qty": _safe_int(vals[offset + 17]), "selesai_pct": _fmt_pct(vals[offset + 18]),
                    "belum_subsls_qty": _safe_int(vals[offset + 19]), "belum_subsls_pct": _fmt_pct(vals[offset + 20]),
                }
                if offset == 1 and not pd.isna(vals[0]):
                    rec["operator"] = str(vals[0]).strip()
                records.append(rec)

    elif ext == ".pdf":
        reader = PdfReader(filepath)
        full_text = "\n".join(page.extract_text() or "" for page in reader.pages)
        if "Jenis Data: Usaha" in full_text:
            category = "usaha"
        elif "Jenis Data: Individu" in full_text:
            category = "individu"
        elif "Jenis Data: Keluarga" in full_text:
            category = "keluarga"
        else:
            raise ValueError("Header Jenis Data tidak ditemukan pada file PDF.")

        pattern = re.compile(
            r"(\[?\d{16}\]?.*?)\s+"
            r"(\d+)\s+"
            r"(\d+)\s+([\d.]+%)\s+"
            r"(\d+)\s+([\d.]+%)\s+"
            r"(\d+)\s+([\d.]+%)\s+"
            r"(\d+)\s+([\d.]+%)\s+"
            r"(\d+)\s+([\d.]+%)\s+"
            r"(\d+)\s+([\d.]+%)\s+"
            r"(\d+)\s+([\d.]+%)\s+"
            r"(\d+)\s+(\d+)\s+([\d.]+%)\s+(\d+)\s+([\d.]+%)"
        )
        clean_text = re.sub(r"\s+", " ", full_text)
        for m in pattern.finditer(clean_text):
            g = m.groups()
            records.append({
                "wilayah": g[0].strip(),
                "target": int(g[1]),
                "match_qty": int(g[2]), "match_pct": g[3],
                "mungkin_qty": int(g[4]), "mungkin_pct": g[5],
                "pes_qty": int(g[6]), "pes_pct": g[7],
                "se_qty": int(g[8]), "se_pct": g[9],
                "belum_qty": int(g[10]), "belum_pct": g[11],
                "app_qty": int(g[12]), "app_pct": g[13],
                "rej_qty": int(g[14]), "rej_pct": g[15],
                "target_subsls": int(g[16]),
                "selesai_qty": int(g[17]), "selesai_pct": g[18],
                "belum_subsls_qty": int(g[19]), "belum_subsls_pct": g[20],
            })
    else:
        raise ValueError("Format file harus .xlsx atau .pdf")

    return category, records


# ==========================================
# 4. HELPER TANGGAL 9 - 31 DESEMBER 2026
# ==========================================
HARI_ID = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
BULAN_ID = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni",
            "Juli", "Agustus", "September", "Oktober", "November", "Desember"]


def format_tgl_indo(date_str: str) -> str:
    d = datetime.strptime(date_str, "%Y-%m-%d")
    return f"{d.day} {BULAN_ID[d.month]} {d.year}"


def build_december_schedule(user_id: int):
    conn = get_db()
    rows = conn.execute("SELECT * FROM daily_admin WHERE user_id = ?", (user_id,)).fetchall()
    conn.close()
    by_date = {r["report_date"]: dict(r) for r in rows}

    start_d = date(2026, 12, 9)
    end_d = date(2026, 12, 31)
    total_days = (end_d - start_d).days + 1

    schedule = []
    cnt_presensi = 0
    cnt_foto = 0
    cnt_file_slots = 0

    cur = start_d
    while cur <= end_d:
        iso = cur.isoformat()
        rec = by_date.get(iso, {})
        has_presensi = bool(rec.get("presensi_status"))
        has_foto = bool(rec.get("foto_local_path") or rec.get("foto_drive_url"))
        has_usaha = bool(rec.get("usaha_json"))
        has_individu = bool(rec.get("individu_json"))
        has_keluarga = bool(rec.get("keluarga_json"))

        usaha_needs_confirm = has_usaha and not bool(rec.get("usaha_excel_confirmed")) and is_matching_rows_incomplete(_parse_json_rows(rec.get("usaha_json")))
        individu_needs_confirm = has_individu and not bool(rec.get("individu_excel_confirmed")) and is_matching_rows_incomplete(_parse_json_rows(rec.get("individu_json")))
        keluarga_needs_confirm = has_keluarga and not bool(rec.get("keluarga_excel_confirmed")) and is_matching_rows_incomplete(_parse_json_rows(rec.get("keluarga_json")))

        if has_presensi:
            cnt_presensi += 1
        if has_foto:
            cnt_foto += 1
        cnt_file_slots += int(has_usaha) + int(has_individu) + int(has_keluarga)

        schedule.append({
            "iso_date": iso,
            "hari_tanggal": f"{HARI_ID[cur.weekday()]}, {cur.day} Desember 2026",
            "presensi_status": rec.get("presensi_status"),
            "presensi_jam": rec.get("presensi_jam"),
            "foto_drive_url": rec.get("foto_drive_url"),
            "foto_local_path": rec.get("foto_local_path"),
            "has_foto": has_foto,
            "has_usaha": has_usaha,
            "usaha_drive_url": rec.get("usaha_drive_url"),
            "usaha_source": rec.get("usaha_source"),
            "usaha_excel_confirmed": bool(rec.get("usaha_excel_confirmed")),
            "usaha_needs_confirm": usaha_needs_confirm,
            "has_individu": has_individu,
            "individu_drive_url": rec.get("individu_drive_url"),
            "individu_source": rec.get("individu_source"),
            "individu_excel_confirmed": bool(rec.get("individu_excel_confirmed")),
            "individu_needs_confirm": individu_needs_confirm,
            "has_keluarga": has_keluarga,
            "keluarga_drive_url": rec.get("keluarga_drive_url"),
            "keluarga_source": rec.get("keluarga_source"),
            "keluarga_excel_confirmed": bool(rec.get("keluarga_excel_confirmed")),
            "keluarga_needs_confirm": keluarga_needs_confirm,
        })
        cur += timedelta(days=1)

    stats = {
        "pct_presensi": round(cnt_presensi / total_days * 100, 1),
        "cnt_presensi": cnt_presensi,
        "pct_foto": round(cnt_foto / total_days * 100, 1),
        "cnt_foto": cnt_foto,
        "pct_file": round(cnt_file_slots / (total_days * 3) * 100, 1),
        "cnt_file": cnt_file_slots,
        "total_days": total_days
    }
    return schedule, stats


# ==========================================
# 5. HEALTHCHECK & ROUTING LOGIN (EMAIL + PASSWORD)
# ==========================================
@app.get("/health")
async def health_check():
    return {"status": "ok"}


SESSION_REASON_MESSAGES = {
    "idle": f"Sesi Anda berakhir otomatis karena tidak ada aktivitas selama {SESSION_IDLE_MINUTES} menit. Silakan login kembali.",
    "expired": f"Masa sesi login Anda (maks. {SESSION_MAX_HOURS} jam) telah habis. Silakan login kembali.",
    "replaced": "Akun Anda baru saja login di perangkat/browser lain, sehingga sesi ini otomatis keluar.",
}


@app.get("/", response_class=HTMLResponse)
def root(request: Request, session_token: Optional[str] = Cookie(default=None)):
    user, reason = get_current_user_with_reason(session_token)
    if not user:
        info = SESSION_REASON_MESSAGES.get(reason or "")
        resp = templates.TemplateResponse(request, "login.html", {"error": None, "info": info, "email": ""})
        if session_token:
            resp.delete_cookie("session_token")
        return resp
    if user["role"] == "admin":
        return RedirectResponse(url="/admin", status_code=302)
    return RedirectResponse(url="/dashboard", status_code=302)


@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request, reason: Optional[str] = None, session_token: Optional[str] = Cookie(default=None)):
    user, auto_reason = get_current_user_with_reason(session_token)
    if user:
        target_url = "/admin" if user["role"] == "admin" else "/dashboard"
        return RedirectResponse(url=target_url, status_code=302)
    info = SESSION_REASON_MESSAGES.get((reason or auto_reason or "").strip().lower())
    resp = templates.TemplateResponse(request, "login.html", {"error": None, "info": info, "email": ""})
    if session_token:
        resp.delete_cookie("session_token")
    return resp


@app.post("/login")
def login(request: Request, email: str = Form(...), password: str = Form(...)):
    user = get_user_by_email(email)
    if not user or not verify_password(password, user["password_hash"]):
        return templates.TemplateResponse(request, "login.html", {
            "error": "Email atau Password salah. Silakan periksa kembali.",
            "info": None,
            "email": email.strip()
        })
    target_url = "/admin" if user["role"] == "admin" else "/dashboard"
    if user["role"] == "admin":
        log_admin_activity(user, "LOGIN", target=user["email"], detail="Admin masuk ke sistem")
    resp = RedirectResponse(url=target_url, status_code=302)
    resp.set_cookie(
        key="session_token",
        value=create_session_token(user["email"]),
        httponly=True,
        samesite="lax",
        max_age=SESSION_MAX_SECONDS
    )
    resp.delete_cookie("user_email")
    return resp


@app.get("/logout")
def logout(reason: Optional[str] = None, session_token: Optional[str] = Cookie(default=None)):
    user, _ = get_current_user_with_reason(session_token)
    if user:
        if user["role"] == "admin":
            detail = "Admin keluar otomatis karena idle" if reason == "idle" else "Admin keluar dari sistem"
            log_admin_activity(user, "LOGOUT", target=user["email"], detail=detail)
        clear_user_session(user["id"])
    target = f"/login?reason={reason}" if reason in SESSION_REASON_MESSAGES else "/login"
    resp = RedirectResponse(url=target, status_code=302)
    resp.delete_cookie("session_token")
    resp.delete_cookie("user_email")
    return resp


def build_clerical_progress(user_id: int, filter_date: Optional[str] = None, mode: str = "detail"):
    conn = get_db()
    rows = conn.execute("""
        SELECT report_date,
               usaha_json, usaha_source, usaha_excel_confirmed,
               individu_json, individu_source, individu_excel_confirmed,
               keluarga_json, keluarga_source, keluarga_excel_confirmed
        FROM daily_admin
        WHERE user_id = ?
        ORDER BY report_date ASC
    """, (user_id,)).fetchall()
    conn.close()

    available_dates = []
    parsed_history = []
    for r in rows:
        d = dict(r)
        parsed = {}
        sources = {}
        confirmed_map = {}
        has_any = False
        for key in ("usaha", "individu", "keluarga"):
            raw = d.get(f"{key}_json")
            has_raw = bool(raw)
            items = _parse_json_rows(raw)
            parsed[key] = items
            src = (d.get(f"{key}_source") or "").lower()
            if not src and items:
                src = "excel" if items[0].get("source_format") == "operator" else "pdf"
            sources[key] = src
            confirmed_map[key] = bool(d.get(f"{key}_excel_confirmed"))
            if has_raw:
                has_any = True
        if has_any:
            tgl_indo = format_tgl_indo(d["report_date"])
            available_dates.append({"iso_date": d["report_date"], "label": tgl_indo})
            parsed_history.append({
                "report_date": d["report_date"],
                "tanggal_indo": tgl_indo,
                "data": parsed,
                "raw_present": {k: bool(d.get(f"{k}_json")) for k in ("usaha", "individu", "keluarga")},
                "sources": sources,
                "confirmed": confirmed_map,
            })

    section_meta = [
        ("usaha", "Matching Clerical Usaha", "Target Usaha Matching"),
        ("individu", "Matching Clerical Individu", "Target Individu Matching"),
        ("keluarga", "Matching Clerical Keluarga", "Target Keluarga Matching"),
    ]

    sections = []
    for key, title, target_label in section_meta:
        detail_rows = []
        subsls_rows = []
        incomplete_dates = []
        date_count = 0

        for h in parsed_history:
            if filter_date and h["report_date"] != filter_date:
                continue
            items = h["data"][key]
            if not h["raw_present"][key]:
                continue
            date_count += 1
            src = h["sources"][key]
            is_conf = h["confirmed"][key]
            needs_confirm = (not is_conf) and is_matching_rows_incomplete(items)

            if needs_confirm:
                incomplete_dates.append({
                    "report_date": h["report_date"],
                    "tanggal_indo": h["tanggal_indo"],
                    "source": src or "file",
                })

            if not items:
                continue
            agg = aggregate_rows(items)

            if mode == "rekap":
                detail_rows.append({
                    **agg,
                    "report_date": h["report_date"],
                    "tanggal_indo": h["tanggal_indo"],
                    "file_source": src,
                    "excel_confirmed": is_conf,
                    "needs_confirm": needs_confirm,
                    "is_total": False,
                })
            else:
                for item in items:
                    detail_rows.append({
                        **item,
                        "report_date": h["report_date"],
                        "tanggal_indo": h["tanggal_indo"],
                        "file_source": src,
                        "excel_confirmed": is_conf,
                        "needs_confirm": needs_confirm,
                        "is_total": False,
                    })
                if len(items) > 1:
                    detail_rows.append({
                        **agg,
                        "report_date": h["report_date"],
                        "tanggal_indo": h["tanggal_indo"],
                        "file_source": src,
                        "excel_confirmed": is_conf,
                        "needs_confirm": needs_confirm,
                        "is_total": True,
                    })

            subsls_rows.append({
                "report_date": h["report_date"],
                "tanggal_indo": h["tanggal_indo"],
                "file_source": src,
                "excel_confirmed": is_conf,
                "needs_confirm": needs_confirm,
                "target_subsls": agg["target_subsls"],
                "selesai_qty": agg["selesai_qty"],
                "selesai_pct": agg["selesai_pct"],
                "belum_subsls_qty": agg["belum_subsls_qty"],
                "belum_subsls_pct": agg["belum_subsls_pct"],
            })

        sections.append({
            "key": key,
            "title": title,
            "target_label": target_label,
            "detail_rows": detail_rows,
            "subsls_rows": subsls_rows,
            "incomplete_dates": incomplete_dates,
            "date_count": date_count,
        })

    return sections, available_dates


@app.get("/dashboard", response_class=HTMLResponse)
def dashboard(
    request: Request,
    tab: str = "input",
    edit_date: Optional[str] = None,
    filter_date: Optional[str] = None,
    mode: str = "detail",
    jenis: str = "semua",
    session_token: Optional[str] = Cookie(default=None)
):
    user, reason = get_current_user_with_reason(session_token)
    if not user:
        url = f"/login?reason={reason}" if reason in SESSION_REASON_MESSAGES else "/login"
        resp = RedirectResponse(url=url, status_code=302)
        if session_token:
            resp.delete_cookie("session_token")
        return resp

    today_iso = date.today().isoformat()
    target_date = edit_date if edit_date else today_iso
    if not edit_date and (target_date < "2026-12-09" or target_date > "2026-12-31"):
        target_date = "2026-12-09"

    conn = get_db()
    existing_day = conn.execute(
        "SELECT * FROM daily_admin WHERE user_id = ? AND report_date = ?",
        (user["id"], target_date)
    ).fetchone()
    today_row = conn.execute(
        "SELECT presensi_status, presensi_jam, presensi_catatan FROM daily_admin WHERE user_id = ? AND report_date = ?",
        (user["id"], today_iso)
    ).fetchone()
    conn.close()

    schedule, stats = build_december_schedule(user["id"])
    clean_mode = "rekap" if mode == "rekap" else "detail"
    clean_jenis = jenis if jenis in ("semua", "usaha", "individu", "keluarga") else "semua"
    clean_filter_date = filter_date.strip() if filter_date and filter_date.strip() else None
    clerical_sections, clerical_dates = build_clerical_progress(
        user["id"], filter_date=clean_filter_date, mode=clean_mode
    )

    day_data = dict(existing_day) if existing_day else {}
    for cat in ("usaha", "individu", "keluarga"):
        has_cat = bool(day_data.get(f"{cat}_json"))
        day_data[f"{cat}_needs_confirm"] = (
            has_cat
            and not bool(day_data.get(f"{cat}_excel_confirmed"))
            and is_matching_rows_incomplete(_parse_json_rows(day_data.get(f"{cat}_json")))
        )

    return templates.TemplateResponse(request, "app.html", {
        "user": user,
        "user_sls_codes": extract_sls_codes(user.get("sls_dikerjakan")),
        "active_tab": tab,
        "target_date": target_date,
        "target_date_label": format_tgl_indo(target_date),
        "today_date": today_iso,
        "today_date_label": format_tgl_indo(today_iso),
        "today_presensi": dict(today_row) if today_row else {},
        "is_edit_mode": bool(edit_date),
        "day_data": day_data,
        "schedule": schedule,
        "stats": stats,
        "clerical_sections": clerical_sections,
        "clerical_dates": clerical_dates,
        "filter_date": clean_filter_date or "",
        "view_mode": clean_mode,
        "jenis_filter": clean_jenis,
        "gas_url": get_setting("gas_url"),
        "drive_folder_url": get_setting("drive_folder_url"),
        "session_idle_minutes": SESSION_IDLE_MINUTES,
    })


@app.get("/api/export-clerical-excel")
def export_clerical_excel(
    filter_date: Optional[str] = None,
    mode: str = "detail",
    target_user_id: Optional[int] = None,
    session_token: Optional[str] = Cookie(default=None)
):
    user = get_current_user(session_token)
    if not user:
        raise HTTPException(status_code=401, detail="Unauthorized")

    target_user = user
    if target_user_id and user["role"] == "admin":
        conn = get_db()
        row = conn.execute("SELECT * FROM users WHERE id = ?", (target_user_id,)).fetchone()
        conn.close()
        if not row:
            raise HTTPException(status_code=404, detail="User tidak ditemukan")
        target_user = dict(row)

    clean_mode = "rekap" if mode == "rekap" else "detail"
    clean_filter_date = filter_date.strip() if filter_date and filter_date.strip() else None
    sections, _ = build_clerical_progress(target_user["id"], filter_date=clean_filter_date, mode=clean_mode)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sec in sections:
            det_records = [
                {
                    "Tanggal": r["tanggal_indo"],
                    "Sumber": (r.get("file_source") or "").upper(),
                    "Konfirmasi Excel": ("Terkonfirmasi" if r.get("excel_confirmed") else "Belum Dikonfirmasi") if r.get("file_source") == "excel" else "-",
                    "SubSLS": r["wilayah"],
                    sec["target_label"]: r["target"],
                    "Match (Jumlah)": r["match_qty"],
                    "Match (%)": r["match_pct"],
                    "Mungkin Match (Jumlah)": r["mungkin_qty"],
                    "Mungkin Match (%)": r["mungkin_pct"],
                    "Hanya ada di PES (Jumlah)": r["pes_qty"],
                    "Hanya ada di PES (%)": r["pes_pct"],
                    "Hanya ada di SE (Jumlah)": r["se_qty"],
                    "Hanya ada di SE (%)": r["se_pct"],
                    "Belum Clerical (Jumlah)": r["belum_qty"],
                    "Belum Clerical (%)": r["belum_pct"],
                    "Approved (Jumlah)": r["app_qty"],
                    "Approved (%)": r["app_pct"],
                    "Rejected (Jumlah)": r["rej_qty"],
                    "Rejected (%)": r["rej_pct"],
                }
                for r in sec["detail_rows"]
            ]
            pd.DataFrame(det_records).to_excel(writer, index=False, sheet_name=f"Clerical_{sec['key'].capitalize()}")

            sub_records = [
                {
                    "Tanggal": r["tanggal_indo"],
                    "Target SubSLS": r["target_subsls"],
                    "Selesai Clerical (Jumlah)": r["selesai_qty"],
                    "Selesai Clerical (%)": r["selesai_pct"],
                    "Belum Selesai (Jumlah)": r["belum_subsls_qty"],
                    "Belum Selesai (%)": r["belum_subsls_pct"],
                }
                for r in sec["subsls_rows"]
            ]
            pd.DataFrame(sub_records).to_excel(writer, index=False, sheet_name=f"SubSLS_{sec['key'].capitalize()}")

    safe_name = re.sub(r"[^a-zA-Z0-9_-]", "_", target_user["nama_petugas"])
    return Response(
        content=buf.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="Progress_Harian_Clerical_{safe_name}.xlsx"'},
    )


HARI_SHORT_ID = ["Sen", "Sel", "Rab", "Kam", "Jum", "Sab", "Min"]


def build_admin_monitoring(filter_kab: str = "", monitor_view: str = "semua"):
    conn = get_db()
    petugas_rows = [dict(r) for r in conn.execute(
        "SELECT id, email, nama_petugas, nik, sobat_id, sls_dikerjakan, role, provinsi, kabupaten_kota FROM users WHERE role != 'admin' ORDER BY nama_petugas ASC"
    ).fetchall()]
    all_daily = conn.execute("SELECT * FROM daily_admin").fetchall()
    conn.close()

    kab_list = sorted({(u.get("kabupaten_kota") or "").strip() for u in petugas_rows if (u.get("kabupaten_kota") or "").strip()})
    if filter_kab:
        petugas_rows = [u for u in petugas_rows if (u.get("kabupaten_kota") or "").strip().lower() == filter_kab.strip().lower()]

    daily_map = {(r["user_id"], r["report_date"]): dict(r) for r in all_daily}

    start_d = date(2026, 12, 9)
    end_d = date(2026, 12, 31)
    today_iso = date.today().isoformat()
    dates = []
    cur = start_d
    while cur <= end_d:
        iso = cur.isoformat()
        dates.append({
            "iso_date": iso,
            "day_num": cur.day,
            "day_short": HARI_SHORT_ID[cur.weekday()],
            "label": f"{cur.day} Des",
            "full_label": f"{HARI_ID[cur.weekday()]}, {cur.day} Desember 2026",
            "is_today": iso == today_iso,
        })
        cur += timedelta(days=1)

    total_days = len(dates)
    date_totals = {
        d["iso_date"]: {"lengkap_5": 0, "presensi": 0, "foto": 0, "file_3": 0}
        for d in dates
    }

    matrix = []
    sum_pct_pres = 0.0
    sum_pct_foto = 0.0
    sum_pct_file = 0.0

    for u in petugas_rows:
        uid = u["id"]
        cells = []
        cnt_pres = 0
        cnt_foto = 0
        cnt_file = 0
        cnt_lengkap = 0

        for d in dates:
            iso = d["iso_date"]
            rec = daily_map.get((uid, iso), {})
            has_pres = bool(rec.get("presensi_status"))
            has_foto = bool(rec.get("foto_local_path") or rec.get("foto_drive_url"))
            has_u = bool(rec.get("usaha_json"))
            has_k = bool(rec.get("keluarga_json"))
            has_i = bool(rec.get("individu_json"))

            u_needs = has_u and not bool(rec.get("usaha_excel_confirmed")) and is_matching_rows_incomplete(_parse_json_rows(rec.get("usaha_json")))
            k_needs = has_k and not bool(rec.get("keluarga_excel_confirmed")) and is_matching_rows_incomplete(_parse_json_rows(rec.get("keluarga_json")))
            i_needs = has_i and not bool(rec.get("individu_excel_confirmed")) and is_matching_rows_incomplete(_parse_json_rows(rec.get("individu_json")))

            f_cnt = int(has_u) + int(has_k) + int(has_i)
            score = int(has_pres) + int(has_foto) + f_cnt

            if has_pres:
                cnt_pres += 1
                date_totals[iso]["presensi"] += 1
            if has_foto:
                cnt_foto += 1
                date_totals[iso]["foto"] += 1
            cnt_file += f_cnt
            if f_cnt == 3:
                date_totals[iso]["file_3"] += 1
            if score == 5:
                cnt_lengkap += 1
                date_totals[iso]["lengkap_5"] += 1

            cells.append({
                "iso_date": iso,
                "full_label": d["full_label"],
                "has_presensi": has_pres,
                "presensi_status": rec.get("presensi_status") or "",
                "presensi_jam": rec.get("presensi_jam") or "",
                "presensi_catatan": rec.get("presensi_catatan") or "",
                "has_foto": has_foto,
                "foto_drive_url": rec.get("foto_drive_url") or "",
                "has_usaha": has_u,
                "usaha_source": rec.get("usaha_source") or "",
                "usaha_drive_url": rec.get("usaha_drive_url") or "",
                "usaha_needs_confirm": u_needs,
                "has_keluarga": has_k,
                "keluarga_source": rec.get("keluarga_source") or "",
                "keluarga_drive_url": rec.get("keluarga_drive_url") or "",
                "keluarga_needs_confirm": k_needs,
                "has_individu": has_i,
                "individu_source": rec.get("individu_source") or "",
                "individu_drive_url": rec.get("individu_drive_url") or "",
                "individu_needs_confirm": i_needs,
                "file_count": f_cnt,
                "score": score,
                "has_incomplete": u_needs or k_needs or i_needs,
            })

        pct_pres = round(cnt_pres / total_days * 100, 1) if total_days else 0.0
        pct_foto = round(cnt_foto / total_days * 100, 1) if total_days else 0.0
        pct_file = round(cnt_file / (total_days * 3) * 100, 1) if total_days else 0.0
        pct_lengkap = round(cnt_lengkap / total_days * 100, 1) if total_days else 0.0

        sum_pct_pres += pct_pres
        sum_pct_foto += pct_foto
        sum_pct_file += pct_file

        matrix.append({
            "id": uid,
            "nama_petugas": u["nama_petugas"],
            "email": u["email"],
            "kabupaten_kota": u.get("kabupaten_kota") or "-",
            "sls_count": len(extract_sls_codes(u.get("sls_dikerjakan"))),
            "cnt_presensi": cnt_pres,
            "cnt_foto": cnt_foto,
            "cnt_file": cnt_file,
            "cnt_lengkap": cnt_lengkap,
            "pct_presensi": pct_pres,
            "pct_foto": pct_foto,
            "pct_file": pct_file,
            "pct_lengkap": pct_lengkap,
            "cells": cells,
        })

    n_petugas = len(matrix)
    summary = {
        "total_petugas": n_petugas,
        "total_days": total_days,
        "avg_presensi": round(sum_pct_pres / n_petugas, 1) if n_petugas else 0.0,
        "avg_foto": round(sum_pct_foto / n_petugas, 1) if n_petugas else 0.0,
        "avg_file": round(sum_pct_file / n_petugas, 1) if n_petugas else 0.0,
        "today_iso": today_iso,
        "today_presensi": date_totals.get(today_iso, {}).get("presensi", 0),
        "today_lengkap": date_totals.get(today_iso, {}).get("lengkap_5", 0),
    }

    return {
        "dates": dates,
        "matrix": matrix,
        "date_totals": date_totals,
        "summary": summary,
        "kab_list": kab_list,
        "filter_kab": filter_kab,
        "monitor_view": monitor_view if monitor_view in ("semua", "presensi", "foto", "file") else "semua",
    }


def _calc_cat_progress(rows: list[dict], last_date: str = "") -> dict:
    if not rows:
        return {
            "has_data": False,
            "last_date": "",
            "last_date_label": "-",
            "target": 0,
            "selesai": 0,
            "belum": 0,
            "pct_selesai": 0.0,
            "match_qty": 0,
            "pes_qty": 0,
            "se_qty": 0,
            "target_subsls": 0,
            "selesai_subsls": 0,
            "pct_subsls": 0.0,
        }
    t_target = sum(r.get("target", 0) for r in rows)
    t_belum = sum(r.get("belum_qty", 0) for r in rows)
    t_selesai = max(0, t_target - t_belum)
    t_match = sum(r.get("match_qty", 0) for r in rows)
    t_pes = sum(r.get("pes_qty", 0) for r in rows)
    t_se = sum(r.get("se_qty", 0) for r in rows)
    t_sub = sum(r.get("target_subsls", 0) for r in rows)
    s_sub = sum(r.get("selesai_qty", 0) for r in rows)
    return {
        "has_data": True,
        "last_date": last_date,
        "last_date_label": format_tgl_indo(last_date) if last_date else "-",
        "target": t_target,
        "selesai": t_selesai,
        "belum": t_belum,
        "pct_selesai": round(t_selesai / t_target * 100, 1) if t_target else 0.0,
        "match_qty": t_match,
        "pes_qty": t_pes,
        "se_qty": t_se,
        "target_subsls": t_sub,
        "selesai_subsls": s_sub,
        "pct_subsls": round(s_sub / t_sub * 100, 1) if t_sub else 0.0,
    }


def build_admin_progress_harian(filter_kab: str = ""):
    conn = get_db()
    mitra_rows = [dict(r) for r in conn.execute(
        "SELECT id, email, nama_petugas, nik, sobat_id, sls_dikerjakan, role, provinsi, kabupaten_kota FROM users WHERE role != 'admin' ORDER BY nama_petugas ASC"
    ).fetchall()]
    all_daily = conn.execute(
        "SELECT user_id, report_date, usaha_json, individu_json, keluarga_json FROM daily_admin ORDER BY report_date ASC"
    ).fetchall()
    conn.close()

    kab_list = sorted({(u.get("kabupaten_kota") or "").strip() for u in mitra_rows if (u.get("kabupaten_kota") or "").strip()})
    if filter_kab:
        mitra_rows = [u for u in mitra_rows if (u.get("kabupaten_kota") or "").strip().lower() == filter_kab.strip().lower()]

    by_user = {}
    for r in all_daily:
        by_user.setdefault(r["user_id"], []).append(dict(r))

    mitra_list = []
    totals = {
        "usaha_target": 0, "usaha_selesai": 0,
        "individu_target": 0, "individu_selesai": 0,
        "keluarga_target": 0, "keluarga_selesai": 0,
        "mitra_aktif": 0,
    }

    for u in mitra_rows:
        hist = by_user.get(u["id"], [])
        latest_cat = {k: ([], "") for k in ("usaha", "individu", "keluarga")}
        days_with_data = 0
        latest_any_date = ""

        for h in hist:
            has_any = False
            for k in ("usaha", "individu", "keluarga"):
                items = _parse_json_rows(h.get(f"{k}_json"))
                if items:
                    latest_cat[k] = (items, h["report_date"])
                    has_any = True
            if has_any:
                days_with_data += 1
                latest_any_date = h["report_date"]

        p_usaha = _calc_cat_progress(*latest_cat["usaha"])
        p_individu = _calc_cat_progress(*latest_cat["individu"])
        p_keluarga = _calc_cat_progress(*latest_cat["keluarga"])

        tot_target = p_usaha["target"] + p_individu["target"] + p_keluarga["target"]
        tot_selesai = p_usaha["selesai"] + p_individu["selesai"] + p_keluarga["selesai"]
        pct_total = round(tot_selesai / tot_target * 100, 1) if tot_target else 0.0

        if days_with_data > 0:
            totals["mitra_aktif"] += 1
        totals["usaha_target"] += p_usaha["target"]
        totals["usaha_selesai"] += p_usaha["selesai"]
        totals["individu_target"] += p_individu["target"]
        totals["individu_selesai"] += p_individu["selesai"]
        totals["keluarga_target"] += p_keluarga["target"]
        totals["keluarga_selesai"] += p_keluarga["selesai"]

        mitra_list.append({
            "id": u["id"],
            "nama_petugas": u["nama_petugas"],
            "email": u["email"],
            "nik": u.get("nik") or "",
            "sobat_id": u.get("sobat_id") or "",
            "kabupaten_kota": u.get("kabupaten_kota") or "-",
            "sls_count": len(extract_sls_codes(u.get("sls_dikerjakan"))),
            "days_reported": days_with_data,
            "latest_date": latest_any_date,
            "latest_date_label": format_tgl_indo(latest_any_date) if latest_any_date else "Belum ada",
            "usaha": p_usaha,
            "individu": p_individu,
            "keluarga": p_keluarga,
            "total_target": tot_target,
            "total_selesai": tot_selesai,
            "total_belum": max(0, tot_target - tot_selesai),
            "pct_total": pct_total,
        })

    pct_calc = lambda s, t: round(s / t * 100, 1) if t else 0.0
    grand_target = totals["usaha_target"] + totals["individu_target"] + totals["keluarga_target"]
    grand_selesai = totals["usaha_selesai"] + totals["individu_selesai"] + totals["keluarga_selesai"]

    summary = {
        "total_mitra": len(mitra_list),
        "mitra_aktif": totals["mitra_aktif"],
        "usaha_target": totals["usaha_target"],
        "usaha_selesai": totals["usaha_selesai"],
        "usaha_belum": max(0, totals["usaha_target"] - totals["usaha_selesai"]),
        "usaha_pct": pct_calc(totals["usaha_selesai"], totals["usaha_target"]),
        "individu_target": totals["individu_target"],
        "individu_selesai": totals["individu_selesai"],
        "individu_belum": max(0, totals["individu_target"] - totals["individu_selesai"]),
        "individu_pct": pct_calc(totals["individu_selesai"], totals["individu_target"]),
        "keluarga_target": totals["keluarga_target"],
        "keluarga_selesai": totals["keluarga_selesai"],
        "keluarga_belum": max(0, totals["keluarga_target"] - totals["keluarga_selesai"]),
        "keluarga_pct": pct_calc(totals["keluarga_selesai"], totals["keluarga_target"]),
        "grand_target": grand_target,
        "grand_selesai": grand_selesai,
        "grand_belum": max(0, grand_target - grand_selesai),
        "overall_pct": pct_calc(grand_selesai, grand_target),
    }

    return {
        "mitra_list": mitra_list,
        "summary": summary,
        "kab_list": kab_list,
        "filter_kab": filter_kab,
    }


def build_mitra_daily_trend(user_id: int) -> list[dict]:
    conn = get_db()
    rows = conn.execute(
        "SELECT report_date, usaha_json, individu_json, keluarga_json FROM daily_admin WHERE user_id = ? ORDER BY report_date ASC",
        (user_id,)
    ).fetchall()
    conn.close()

    trend = []
    for r in rows:
        d = dict(r)
        u_prog = _calc_cat_progress(_parse_json_rows(d.get("usaha_json")), d["report_date"])
        i_prog = _calc_cat_progress(_parse_json_rows(d.get("individu_json")), d["report_date"])
        k_prog = _calc_cat_progress(_parse_json_rows(d.get("keluarga_json")), d["report_date"])
        if not (u_prog["has_data"] or i_prog["has_data"] or k_prog["has_data"]):
            continue
        t_tot = u_prog["target"] + i_prog["target"] + k_prog["target"]
        s_tot = u_prog["selesai"] + i_prog["selesai"] + k_prog["selesai"]
        trend.append({
            "report_date": d["report_date"],
            "tanggal_indo": format_tgl_indo(d["report_date"]),
            "usaha": u_prog,
            "individu": i_prog,
            "keluarga": k_prog,
            "total_target": t_tot,
            "total_selesai": s_tot,
            "total_belum": max(0, t_tot - s_tot),
            "pct_total": round(s_tot / t_tot * 100, 1) if t_tot else 0.0,
        })
    return trend


# ==========================================
# 6. PANEL ADMIN (KELOLA USER/PASSWORD & DATABASE)
# ==========================================
@app.get("/admin", response_class=HTMLResponse)
def admin_panel(
    request: Request,
    tab: str = "users",
    filter_user_id: Optional[int] = None,
    db_table: str = "users",
    filter_kab: str = "",
    monitor_view: str = "semua",
    detail_user_id: Optional[int] = None,
    filter_date: Optional[str] = None,
    mode: str = "detail",
    jenis: str = "semua",
    subtab: str = "kegiatan",
    filter_admin_id: Optional[int] = None,
    filter_action: str = "",
    session_token: Optional[str] = Cookie(default=None)
):
    user, reason = get_current_user_with_reason(session_token)
    if not user or user["role"] != "admin":
        url = f"/login?reason={reason}" if (not user and reason in SESSION_REASON_MESSAGES) else "/"
        resp = RedirectResponse(url=url, status_code=302)
        if not user and session_token:
            resp.delete_cookie("session_token")
        return resp

    conn = get_db()
    all_users = [dict(r) for r in conn.execute(
        "SELECT id, email, nama_petugas, nik, sobat_id, sls_dikerjakan, role, provinsi, kabupaten_kota, waktu_pelaksanaan, tembusan FROM users ORDER BY role ASC, nama_petugas ASC"
    ).fetchall()]

    user_summaries = []
    for u in all_users:
        _, st = build_december_schedule(u["id"])
        u_copy = dict(u)
        u_copy["stats"] = st
        u_copy["sls_count"] = len(extract_sls_codes(u.get("sls_dikerjakan")))
        user_summaries.append(u_copy)

    if filter_user_id:
        daily_rows = [dict(r) for r in conn.execute("""
            SELECT d.*, u.nama_petugas, u.email, u.kabupaten_kota
            FROM daily_admin d JOIN users u ON d.user_id = u.id
            WHERE d.user_id = ? ORDER BY d.report_date DESC
        """, (filter_user_id,)).fetchall()]
    else:
        daily_rows = [dict(r) for r in conn.execute("""
            SELECT d.*, u.nama_petugas, u.email, u.kabupaten_kota
            FROM daily_admin d JOIN users u ON d.user_id = u.id
            ORDER BY d.report_date DESC, u.nama_petugas ASC
        """).fetchall()]

    db_tables = []
    db_selected_table = ""
    db_columns = []
    db_rows = []
    if tab == "dbbrowser":
        tbl_names = [
            r[0] for r in conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
            ).fetchall()
        ]
        for tname in tbl_names:
            cnt = conn.execute(f'SELECT COUNT(*) FROM "{tname}"').fetchone()[0]
            db_tables.append({"name": tname, "count": cnt})
        if tbl_names:
            db_selected_table = db_table if db_table in tbl_names else tbl_names[0]
            cur = conn.execute(f'SELECT * FROM "{db_selected_table}" LIMIT 200')
            db_columns = [col[0] for col in cur.description] if cur.description else []
            for row in cur.fetchall():
                vals = list(row)
                if db_selected_table == "app_settings" and len(vals) >= 2 and vals[0] == "session_secret":
                    vals[1] = "******** (tersembunyi)"
                db_rows.append(vals)

    conn.close()

    monitoring_data = build_admin_monitoring(filter_kab=filter_kab, monitor_view=monitor_view) if tab == "monitoring" else None
    if tab == "monitoring" and monitoring_data is not None:
        log_admin_activity(
            user,
            "VIEW_MONITORING",
            target=filter_kab or "Semua Kabupaten/Kota",
            detail=f"Membuka Monitoring Petugas (indikator={monitoring_data['monitor_view']}, total={monitoring_data['summary']['total_petugas']} petugas)"
        )

    progress_harian_data = None
    mitra_detail = None
    if tab == "progress_harian":
        if detail_user_id:
            conn_d = get_db()
            mu = conn_d.execute("SELECT * FROM users WHERE id = ?", (detail_user_id,)).fetchone()
            conn_d.close()
            if mu:
                mu_dict = dict(mu)
                clean_mode = "rekap" if mode == "rekap" else "detail"
                clean_jenis = jenis if jenis in ("semua", "usaha", "individu", "keluarga") else "semua"
                clean_fdate = filter_date.strip() if filter_date and filter_date.strip() else None
                c_sections, c_dates = build_clerical_progress(mu_dict["id"], filter_date=clean_fdate, mode=clean_mode)
                trend_rows = build_mitra_daily_trend(mu_dict["id"])
                latest_summary = trend_rows[-1] if trend_rows else None
                mitra_detail = {
                    "user": mu_dict,
                    "sls_count": len(extract_sls_codes(mu_dict.get("sls_dikerjakan"))),
                    "trend": trend_rows,
                    "latest": latest_summary,
                    "sections": c_sections,
                    "dates": c_dates,
                    "filter_date": clean_fdate or "",
                    "view_mode": clean_mode,
                    "jenis_filter": clean_jenis,
                }
                log_admin_activity(
                    user,
                    "INSPECT_PROGRESS_MITRA",
                    target=f"{mu_dict['nama_petugas']} ({mu_dict['email']})",
                    detail=f"Memeriksa detail progress harian {mu_dict['nama_petugas']} (tanggal={clean_fdate or 'Semua'}, mode={clean_mode}, jenis={clean_jenis})"
                )
        if not mitra_detail:
            progress_harian_data = build_admin_progress_harian(filter_kab=filter_kab)
            log_admin_activity(
                user,
                "VIEW_PROGRESS_HARIAN",
                target=filter_kab or "Semua Mitra",
                detail=f"Membuka Monitoring Progress Harian ({progress_harian_data['summary']['total_mitra']} mitra)"
            )

    for dr in daily_rows:
        for cat in ("usaha", "individu", "keluarga"):
            has_cat = bool(dr.get(f"{cat}_json"))
            dr[f"{cat}_needs_confirm"] = (
                has_cat
                and not bool(dr.get(f"{cat}_excel_confirmed"))
                and is_matching_rows_incomplete(_parse_json_rows(dr.get(f"{cat}_json")))
            )

    aktivitas_data = None
    if tab == "aktivitas":
        conn_a = get_db()
        admin_list = [dict(r) for r in conn_a.execute(
            "SELECT id, nama_petugas, email FROM users WHERE role = 'admin' ORDER BY nama_petugas ASC"
        ).fetchall()]
        mitra_options = [dict(r) for r in conn_a.execute(
            "SELECT id, nama_petugas, kabupaten_kota FROM users WHERE role != 'admin' ORDER BY nama_petugas ASC"
        ).fetchall()]

        act_where = []
        act_params = []
        if filter_admin_id:
            act_where.append("admin_id = ?")
            act_params.append(filter_admin_id)
        if filter_date and filter_date.strip():
            act_where.append("activity_date = ?")
            act_params.append(filter_date.strip())
        act_sql = "SELECT * FROM admin_activities" + (" WHERE " + " AND ".join(act_where) if act_where else "") + " ORDER BY activity_date DESC, activity_time DESC, id DESC LIMIT 200"
        admin_activities = [dict(r) for r in conn_a.execute(act_sql, act_params).fetchall()]

        log_where = []
        log_params = []
        if filter_admin_id:
            log_where.append("actor_id = ?")
            log_params.append(filter_admin_id)
        if filter_action and filter_action.strip():
            log_where.append("action = ?")
            log_params.append(filter_action.strip())
        if filter_date and filter_date.strip():
            log_where.append("substr(created_at, 1, 10) = ?")
            log_params.append(filter_date.strip())
        log_sql = "SELECT * FROM activity_logs" + (" WHERE " + " AND ".join(log_where) if log_where else "") + " ORDER BY id DESC LIMIT 300"
        audit_logs = [dict(r) for r in conn_a.execute(log_sql, log_params).fetchall()]

        action_types = [r[0] for r in conn_a.execute("SELECT DISTINCT action FROM activity_logs ORDER BY action ASC").fetchall()]
        today_iso_a = date.today().isoformat()
        today_act_cnt = conn_a.execute("SELECT COUNT(*) FROM admin_activities WHERE activity_date = ?", (today_iso_a,)).fetchone()[0]
        today_log_cnt = conn_a.execute("SELECT COUNT(*) FROM activity_logs WHERE substr(created_at, 1, 10) = ?", (today_iso_a,)).fetchone()[0]
        conn_a.close()

        aktivitas_data = {
            "subtab": "audit" if subtab == "audit" else "kegiatan",
            "admin_list": admin_list,
            "mitra_options": mitra_options,
            "activities": admin_activities,
            "audit_logs": audit_logs,
            "action_types": action_types,
            "filter_admin_id": filter_admin_id,
            "filter_action": filter_action or "",
            "filter_date": (filter_date or "").strip(),
            "today_iso": today_iso_a,
            "today_label": format_tgl_indo(today_iso_a),
            "today_act_cnt": today_act_cnt,
            "today_log_cnt": today_log_cnt,
        }

    return templates.TemplateResponse(request, "admin.html", {
        "user": user,
        "active_tab": tab,
        "all_users": user_summaries,
        "daily_rows": daily_rows,
        "filter_user_id": filter_user_id,
        "monitoring": monitoring_data,
        "progress_harian": progress_harian_data,
        "mitra_detail": mitra_detail,
        "aktivitas": aktivitas_data,
        "db_tables": db_tables,
        "db_selected_table": db_selected_table,
        "db_columns": db_columns,
        "db_rows": db_rows,
        "db_path_display": os.path.abspath(DB_PATH),
        "gas_url": get_setting("gas_url"),
        "drive_folder_url": get_setting("drive_folder_url"),
        "session_idle_minutes": SESSION_IDLE_MINUTES,
    })


@app.get("/admin/progress-harian/export-excel")
def admin_export_progress_harian_excel(
    filter_kab: str = "",
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    data = build_admin_progress_harian(filter_kab=filter_kab)
    rows_out = []
    for idx, m in enumerate(data["mitra_list"], start=1):
        rows_out.append({
            "No": idx,
            "Nama Mitra": m["nama_petugas"],
            "Email": m["email"],
            "Kabupaten/Kota": m["kabupaten_kota"],
            "Jumlah SLS": m["sls_count"],
            "Update Terakhir": m["latest_date_label"],
            "Target Usaha (Record)": m["usaha"]["target"],
            "Selesai Usaha (Record)": m["usaha"]["selesai"],
            "Belum Usaha (Record)": m["usaha"]["belum"],
            "% Selesai Usaha": f"{m['usaha']['pct_selesai']}%",
            "SubSLS Usaha": f"{m['usaha']['selesai_subsls']}/{m['usaha']['target_subsls']} ({m['usaha']['pct_subsls']}%)",
            "Target Individu (Record)": m["individu"]["target"],
            "Selesai Individu (Record)": m["individu"]["selesai"],
            "Belum Individu (Record)": m["individu"]["belum"],
            "% Selesai Individu": f"{m['individu']['pct_selesai']}%",
            "SubSLS Individu": f"{m['individu']['selesai_subsls']}/{m['individu']['target_subsls']} ({m['individu']['pct_subsls']}%)",
            "Target Keluarga (Record)": m["keluarga"]["target"],
            "Selesai Keluarga (Record)": m["keluarga"]["selesai"],
            "Belum Keluarga (Record)": m["keluarga"]["belum"],
            "% Selesai Keluarga": f"{m['keluarga']['pct_selesai']}%",
            "SubSLS Keluarga": f"{m['keluarga']['selesai_subsls']}/{m['keluarga']['target_subsls']} ({m['keluarga']['pct_subsls']}%)",
            "Total Target (Record)": m["total_target"],
            "Total Selesai (Record)": m["total_selesai"],
            "Total Belum (Record)": m["total_belum"],
            "% Selesai Total": f"{m['pct_total']}%",
        })

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame(rows_out).to_excel(writer, index=False, sheet_name="Progress_Mitra")

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_admin_activity(admin, "EXPORT_PROGRESS_HARIAN", target=f"Monitoring_Progress_Harian_Mitra_{stamp}.xlsx", detail="Admin mengunduh rekap Excel Monitoring Progress Harian Mitra")
    return Response(
        content=buf.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="Monitoring_Progress_Harian_Mitra_{stamp}.xlsx"'},
    )


@app.get("/admin/monitoring/export-excel")
def admin_export_monitoring_excel(
    filter_kab: str = "",
    monitor_view: str = "semua",
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    m = build_admin_monitoring(filter_kab=filter_kab, monitor_view=monitor_view)
    view = m["monitor_view"]

    mat_rows = []
    rekap_rows = []
    for idx, row in enumerate(m["matrix"], start=1):
        rec = {
            "No": idx,
            "Nama Petugas": row["nama_petugas"],
            "Email": row["email"],
            "Kabupaten/Kota": row["kabupaten_kota"],
            "Jumlah SLS": row["sls_count"],
            "% Presensi": f"{row['pct_presensi']}%",
            "% Foto": f"{row['pct_foto']}%",
            "% File Matching": f"{row['pct_file']}%",
        }
        for cell, d in zip(row["cells"], m["dates"]):
            if view == "presensi":
                val = cell["presensi_status"] if cell["has_presensi"] else "-"
            elif view == "foto":
                val = "Sudah" if cell["has_foto"] else "-"
            elif view == "file":
                val = f"{cell['file_count']}/3" if cell["file_count"] > 0 else "-"
            else:
                val = f"{cell['score']}/5" if cell["score"] > 0 else "-"
            rec[d["label"]] = val
        mat_rows.append(rec)

        rekap_rows.append({
            "No": idx,
            "Nama Petugas": row["nama_petugas"],
            "Email": row["email"],
            "Kabupaten/Kota": row["kabupaten_kota"],
            "Jumlah SLS": row["sls_count"],
            "Hari Lengkap (5/5)": f"{row['cnt_lengkap']}/{m['summary']['total_days']}",
            "Presensi Terisi": f"{row['cnt_presensi']}/{m['summary']['total_days']} ({row['pct_presensi']}%)",
            "Foto Terisi": f"{row['cnt_foto']}/{m['summary']['total_days']} ({row['pct_foto']}%)",
            "File Matching Terisi": f"{row['cnt_file']}/{m['summary']['total_days'] * 3} ({row['pct_file']}%)",
        })

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame(mat_rows).to_excel(writer, index=False, sheet_name="Matriks_Monitoring")
        pd.DataFrame(rekap_rows).to_excel(writer, index=False, sheet_name="Rekap_Per_Petugas")

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_admin_activity(admin, "EXPORT_MONITORING", target=f"Monitoring_Administrasi_Petugas_{stamp}.xlsx", detail="Admin mengunduh rekap Excel Monitoring Administrasi Petugas")
    return Response(
        content=buf.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="Monitoring_Administrasi_Petugas_{stamp}.xlsx"'},
    )


def _generate_monitoring_pdf_a4(
    monitoring: dict,
    admin_user: dict,
    scope: str = "harian",
    target_date: str = "",
    start_date: str = "2026-12-09",
    end_date: str = "2026-12-31",
) -> bytes:
    from xml.sax.saxutils import escape as xml_escape
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable, KeepTogether
    from reportlab.pdfgen import canvas as rl_canvas

    class _NumberedA4Canvas(rl_canvas.Canvas):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self._saved_page_states = []

        def showPage(self):
            self._saved_page_states.append(dict(self.__dict__))
            self._startPage()

        def save(self):
            total_pages = len(self._saved_page_states)
            for state in self._saved_page_states:
                self.__dict__.update(state)
                self._draw_footer(total_pages)
                super().showPage()
            super().save()

        def _draw_footer(self, total_pages: int):
            self.saveState()
            self.setStrokeColor(colors.HexColor("#dee2e6"))
            self.setLineWidth(0.5)
            self.line(14 * mm, 12.5 * mm, (A4[0] - 14 * mm), 12.5 * mm)
            self.setFont("Helvetica", 7.5)
            self.setFillColor(colors.HexColor("#6c757d"))
            self.drawString(14 * mm, 8.5 * mm, "Kendali Mitra - Matching PES SE2026 | Rekap Monitoring Kelengkapan Administrasi Petugas (A4)")
            self.drawRightString(A4[0] - 14 * mm, 8.5 * mm, f"Halaman {self._pageNumber} dari {total_pages}")
            self.restoreState()

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=14 * mm,
        rightMargin=14 * mm,
        topMargin=13 * mm,
        bottomMargin=17 * mm,
        title="Rekap Monitoring Kelengkapan Administrasi Petugas",
        author=admin_user.get("nama_petugas") or "Administrator",
    )

    styles = getSampleStyleSheet()
    st_title = ParagraphStyle(
        "TitleA4", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.5, leading=15,
        alignment=TA_CENTER, textColor=colors.HexColor("#14532d"), spaceAfter=2,
    )
    st_subtitle = ParagraphStyle(
        "SubA4", parent=styles["Normal"], fontName="Helvetica", fontSize=9, leading=12,
        alignment=TA_CENTER, textColor=colors.HexColor("#495057"), spaceAfter=4,
    )
    st_meta = ParagraphStyle(
        "MetaA4", parent=styles["Normal"], fontName="Helvetica", fontSize=8, leading=11,
        textColor=colors.HexColor("#212529"),
    )
    st_meta_r = ParagraphStyle(
        "MetaA4R", parent=st_meta, alignment=TA_RIGHT,
    )
    st_sec = ParagraphStyle(
        "SecA4", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.5, leading=12,
        textColor=colors.HexColor("#14532d"), spaceBefore=6, spaceAfter=4,
    )
    st_th = ParagraphStyle(
        "ThA4", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.8, leading=9.5,
        alignment=TA_CENTER, textColor=colors.white,
    )
    st_cell = ParagraphStyle(
        "CellA4", parent=styles["Normal"], fontName="Helvetica", fontSize=7.8, leading=9.8,
        textColor=colors.HexColor("#212529"),
    )
    st_cell_c = ParagraphStyle("CellA4C", parent=st_cell, alignment=TA_CENTER)
    st_cell_b = ParagraphStyle("CellA4B", parent=st_cell, fontName="Helvetica-Bold")
    st_cell_bc = ParagraphStyle("CellA4BC", parent=st_cell_c, fontName="Helvetica-Bold")
    st_kpi_lbl = ParagraphStyle(
        "KpiLbl", parent=styles["Normal"], fontName="Helvetica", fontSize=7.4, leading=12.5,
        alignment=TA_CENTER, textColor=colors.HexColor("#6c757d"),
    )
    st_kpi_val = ParagraphStyle(
        "KpiVal", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=11.5, leading=14,
        alignment=TA_CENTER, textColor=colors.HexColor("#14532d"),
    )
    st_note = ParagraphStyle(
        "NoteA4", parent=styles["Normal"], fontName="Helvetica", fontSize=7.5, leading=10,
        textColor=colors.HexColor("#495057"),
    )

    now_dt = datetime.now()
    printed_label = f"{format_tgl_indo(now_dt.strftime('%Y-%m-%d'))}, {now_dt.strftime('%H:%M')} WIB"
    wilayah_label = monitoring.get("filter_kab") or "Semua Kabupaten/Kota"
    admin_name = admin_user.get("nama_petugas") or admin_user.get("email") or "Administrator"

    all_dates = monitoring["dates"]
    date_map = {d["iso_date"]: d for d in all_dates}
    matrix = monitoring["matrix"]
    n_petugas = len(matrix)

    clean_scope = "periode" if scope == "periode" else "harian"
    if clean_scope == "harian":
        if target_date not in date_map:
            today_iso = date.today().isoformat()
            target_date = today_iso if today_iso in date_map else all_dates[0]["iso_date"]
        d_info = date_map[target_date]
        period_text = d_info["full_label"]
        subtitle_text = "Kegiatan Matching PES SE2026 - Laporan Harian Kelengkapan Administrasi (Format A4)"
    else:
        s_iso = start_date if start_date in date_map else all_dates[0]["iso_date"]
        e_iso = end_date if end_date in date_map else all_dates[-1]["iso_date"]
        if s_iso > e_iso:
            s_iso, e_iso = e_iso, s_iso
        selected_dates = [d for d in all_dates if s_iso <= d["iso_date"] <= e_iso]
        if not selected_dates:
            selected_dates = all_dates
        period_text = f"{format_tgl_indo(selected_dates[0]['iso_date'])} s.d. {format_tgl_indo(selected_dates[-1]['iso_date'])} ({len(selected_dates)} hari)"
        subtitle_text = "Kegiatan Matching PES SE2026 - Laporan Rekapitulasi Periode (Format A4)"

    story = []
    story.append(Paragraph("REKAPITULASI MONITORING KELENGKAPAN ADMINISTRASI PETUGAS", st_title))
    story.append(Paragraph(subtitle_text, st_subtitle))
    story.append(HRFlowable(width="100%", thickness=1.5, color=colors.HexColor("#198754"), spaceBefore=2, spaceAfter=6))

    meta_tbl = Table(
        [[
            Paragraph(f"<b>Periode / Tanggal:</b> {xml_escape(period_text)}<br/><b>Wilayah:</b> {xml_escape(wilayah_label)}", st_meta),
            Paragraph(f"<b>Tanggal Cetak:</b> {xml_escape(printed_label)}<br/><b>Dicetak oleh:</b> {xml_escape(admin_name)}", st_meta_r),
        ]],
        colWidths=[102 * mm, 80 * mm],
    )
    meta_tbl.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(meta_tbl)
    story.append(Spacer(1, 3 * mm))

    GREEN_BG = colors.HexColor("#e8f5e9")
    YELLOW_BG = colors.HexColor("#fff8e1")
    RED_BG = colors.HexColor("#ffebee")
    HEADER_BG = colors.HexColor("#198754")
    ALT_BG = colors.HexColor("#f8f9fa")
    BORDER_C = colors.HexColor("#cbd5e1")

    if clean_scope == "harian":
        date_idx = next(i for i, d in enumerate(all_dates) if d["iso_date"] == target_date)
        tot_hadir = 0
        tot_foto = 0
        tot_file3 = 0
        tot_file_any = 0
        tot_lengkap = 0
        rows_data = []

        for idx, row in enumerate(matrix, start=1):
            c = row["cells"][date_idx]
            if c["has_presensi"]:
                tot_hadir += 1
            if c["has_foto"]:
                tot_foto += 1
            if c["file_count"] == 3:
                tot_file3 += 1
            if c["file_count"] > 0:
                tot_file_any += 1
            if c["score"] == 5:
                tot_lengkap += 1

            # Kehadiran text
            if c["has_presensi"]:
                raw_jam = str(c["presensi_jam"] or "").strip()
                jam_txt = raw_jam if (" " in raw_jam or "-" in raw_jam) else (f"Jam {raw_jam}" if raw_jam else "")
                jam_part = f"<br/><font size='6.5' color='#495057'>{xml_escape(jam_txt)}</font>" if jam_txt else ""
                pres_color = "#157347" if c["presensi_status"].lower() == "hadir" else "#997404"
                pres_html = f"<font color='{pres_color}'><b>{xml_escape(c['presensi_status'])}</b></font>{jam_part}"
            else:
                pres_html = "<font color='#b02a37'><b>Belum</b></font>"

            # Dokumentasi text
            if c["has_foto"]:
                foto_html = "<font color='#157347'><b>Ada</b></font>"
            else:
                foto_html = "<font color='#b02a37'><b>Belum</b></font>"

            # Upload File Matching text
            u_lbl = "U:Ada" if c["has_usaha"] else "U:-"
            k_lbl = "K:Ada" if c["has_keluarga"] else "K:-"
            i_lbl = "I:Ada" if c["has_individu"] else "I:-"
            if c["file_count"] == 3:
                file_html = f"<font color='#157347'><b>Lengkap (3/3)</b></font><br/><font size='6.8' color='#495057'>{u_lbl} | {k_lbl} | {i_lbl}</font>"
            elif c["file_count"] > 0:
                file_html = f"<font color='#997404'><b>Sebagian ({c['file_count']}/3)</b></font><br/><font size='6.8' color='#495057'>{u_lbl} | {k_lbl} | {i_lbl}</font>"
            else:
                file_html = "<font color='#b02a37'><b>Belum (0/3)</b></font>"

            # Status
            if c["score"] == 5:
                stat_html = "<font color='#157347'><b>LENGKAP</b></font>"
                stat_bg = GREEN_BG
            elif c["score"] > 0:
                stat_html = f"<font color='#997404'><b>SEBAGIAN</b></font><br/><font size='6.8' color='#6c757d'>({c['score']}/5)</font>"
                stat_bg = YELLOW_BG
            else:
                stat_html = "<font color='#b02a37'><b>BELUM</b></font>"
                stat_bg = RED_BG

            nama_html = f"<b>{xml_escape(row['nama_petugas'])}</b><br/><font size='6.8' color='#6c757d'>{xml_escape(row['kabupaten_kota'])} ({row['sls_count']} SLS)</font>"
            rows_data.append((
                [
                    Paragraph(str(idx), st_cell_c),
                    Paragraph(nama_html, st_cell),
                    Paragraph(pres_html, st_cell_c),
                    Paragraph(foto_html, st_cell_c),
                    Paragraph(file_html, st_cell_c),
                    Paragraph(stat_html, st_cell_c),
                ],
                stat_bg,
            ))

        pct_h = round(tot_hadir / n_petugas * 100, 1) if n_petugas else 0.0
        pct_d = round(tot_foto / n_petugas * 100, 1) if n_petugas else 0.0
        pct_f = round(tot_file3 / n_petugas * 100, 1) if n_petugas else 0.0
        pct_l = round(tot_lengkap / n_petugas * 100, 1) if n_petugas else 0.0

        kpi_tbl = Table(
            [[
                Paragraph(f"Total Petugas<br/><font size='11' color='#212529'><b>{n_petugas} Orang</b></font><br/><font size='6.8' color='#157347'>Lengkap 5/5: {tot_lengkap} ({pct_l}%)</font>", st_kpi_lbl),
                Paragraph(f"Kehadiran (Presensi)<br/><font size='11' color='#157347'><b>{tot_hadir}/{n_petugas}</b></font><br/><font size='7' color='#495057'>{pct_h}%</font>", st_kpi_lbl),
                Paragraph(f"Ada Dokumentasi<br/><font size='11' color='#0d6efd'><b>{tot_foto}/{n_petugas}</b></font><br/><font size='7' color='#495057'>{pct_d}%</font>", st_kpi_lbl),
                Paragraph(f"Upload File (3/3)<br/><font size='11' color='#b45309'><b>{tot_file3}/{n_petugas}</b></font><br/><font size='7' color='#495057'>{pct_f}% (min 1 file: {tot_file_any})</font>", st_kpi_lbl),
            ]],
            colWidths=[45.5 * mm] * 4,
        )
        kpi_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#f8fafc")),
            ("BOX", (0, 0), (0, 0), 0.6, BORDER_C),
            ("BOX", (1, 0), (1, 0), 0.6, BORDER_C),
            ("BOX", (2, 0), (2, 0), 0.6, BORDER_C),
            ("BOX", (3, 0), (3, 0), 0.6, BORDER_C),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ]))
        story.append(kpi_tbl)
        story.append(Spacer(1, 4 * mm))
        story.append(Paragraph(f"Daftar Kelengkapan Administrasi Petugas - {xml_escape(period_text)}", st_sec))

        table_rows = [[
            Paragraph("No", st_th),
            Paragraph("Nama Petugas & Wilayah", st_th),
            Paragraph("Kehadiran<br/>(Presensi)", st_th),
            Paragraph("Dokumentasi<br/>Foto", st_th),
            Paragraph("Upload File Matching<br/>(U: Usaha, K: Kel, I: Ind)", st_th),
            Paragraph("Status<br/>Kelengkapan", st_th),
        ]]
        t_styles = [
            ("BACKGROUND", (0, 0), (-1, 0), HEADER_BG),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.45, BORDER_C),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]
        if rows_data:
            for r_i, (r_cells, stat_bg) in enumerate(rows_data, start=1):
                table_rows.append(r_cells)
                if r_i % 2 == 0:
                    t_styles.append(("BACKGROUND", (0, r_i), (4, r_i), ALT_BG))
                t_styles.append(("BACKGROUND", (5, r_i), (5, r_i), stat_bg))
            # Baris Total
            tot_row_idx = len(table_rows)
            table_rows.append([
                Paragraph("", st_cell_bc),
                Paragraph(f"TOTAL ({n_petugas} Petugas)", st_cell_b),
                Paragraph(f"{tot_hadir}/{n_petugas} ({pct_h}%)", st_cell_bc),
                Paragraph(f"{tot_foto}/{n_petugas} ({pct_d}%)", st_cell_bc),
                Paragraph(f"3/3: {tot_file3} | Min 1: {tot_file_any}", st_cell_bc),
                Paragraph(f"Lengkap: {tot_lengkap}", st_cell_bc),
            ])
            t_styles.append(("BACKGROUND", (0, tot_row_idx), (-1, tot_row_idx), colors.HexColor("#e2f0e6")))
            t_styles.append(("LINEABOVE", (0, tot_row_idx), (-1, tot_row_idx), 1.0, HEADER_BG))
        else:
            table_rows.append([Paragraph("Belum ada data petugas.", st_cell_c)] + [""] * 5)
            t_styles.append(("SPAN", (0, 1), (5, 1)))

        main_tbl = Table(table_rows, colWidths=[9 * mm, 48 * mm, 27 * mm, 24 * mm, 50 * mm, 24 * mm], repeatRows=1)
        main_tbl.setStyle(TableStyle(t_styles))
        story.append(main_tbl)

    else:
        # MODE PERIODE (Rekap Rentang Tanggal)
        sel_indices = [i for i, d in enumerate(all_dates) if s_iso <= d["iso_date"] <= e_iso]
        n_days = len(sel_indices)
        sum_p = sum_f = sum_fl = 0.0
        petugas_rows_pdf = []
        date_agg = {i: {"hadir": 0, "foto": 0, "file3": 0, "lengkap": 0} for i in sel_indices}

        for idx, row in enumerate(matrix, start=1):
            c_pres = c_foto = c_file = c_u = c_k = c_i = c_lengkap = 0
            for di in sel_indices:
                cell = row["cells"][di]
                if cell["has_presensi"]:
                    c_pres += 1
                    date_agg[di]["hadir"] += 1
                if cell["has_foto"]:
                    c_foto += 1
                    date_agg[di]["foto"] += 1
                if cell["has_usaha"]:
                    c_u += 1
                if cell["has_keluarga"]:
                    c_k += 1
                if cell["has_individu"]:
                    c_i += 1
                c_file += cell["file_count"]
                if cell["file_count"] == 3:
                    date_agg[di]["file3"] += 1
                if cell["score"] == 5:
                    c_lengkap += 1
                    date_agg[di]["lengkap"] += 1

            p_pres = round(c_pres / n_days * 100, 1) if n_days else 0.0
            p_foto = round(c_foto / n_days * 100, 1) if n_days else 0.0
            p_file = round(c_file / (n_days * 3) * 100, 1) if n_days else 0.0
            p_all = round((c_pres + c_foto + c_file) / (n_days * 5) * 100, 1) if n_days else 0.0
            sum_p += p_pres
            sum_f += p_foto
            sum_fl += p_file

            cap_bg = GREEN_BG if p_all >= 80 else (YELLOW_BG if p_all >= 40 else RED_BG)
            cap_col = "#157347" if p_all >= 80 else ("#997404" if p_all >= 40 else "#b02a37")
            nama_html = f"<b>{xml_escape(row['nama_petugas'])}</b><br/><font size='6.8' color='#6c757d'>{xml_escape(row['kabupaten_kota'])} ({row['sls_count']} SLS)</font>"
            petugas_rows_pdf.append((
                [
                    Paragraph(str(idx), st_cell_c),
                    Paragraph(nama_html, st_cell),
                    Paragraph(f"<b>{c_pres}/{n_days}</b> hari<br/><font size='6.8' color='#495057'>({p_pres}%)</font>", st_cell_c),
                    Paragraph(f"<b>{c_foto}/{n_days}</b> hari<br/><font size='6.8' color='#495057'>({p_foto}%)</font>", st_cell_c),
                    Paragraph(f"<b>{c_file}/{n_days * 3}</b> file ({p_file}%)<br/><font size='6.8' color='#495057'>U:{c_u} | K:{c_k} | I:{c_i}</font>", st_cell_c),
                    Paragraph(f"<b>{c_lengkap}/{n_days}</b>", st_cell_c),
                    Paragraph(f"<font color='{cap_col}'><b>{p_all}%</b></font>", st_cell_c),
                ],
                cap_bg,
            ))

        avg_p = round(sum_p / n_petugas, 1) if n_petugas else 0.0
        avg_f = round(sum_f / n_petugas, 1) if n_petugas else 0.0
        avg_fl = round(sum_fl / n_petugas, 1) if n_petugas else 0.0

        kpi_tbl = Table(
            [[
                Paragraph(f"Total Petugas<br/><font size='11' color='#212529'><b>{n_petugas} Orang</b></font><br/><font size='6.8' color='#6c757d'>{n_days} Hari Kerja</font>", st_kpi_lbl),
                Paragraph(f"Rata-rata Kehadiran<br/><font size='11' color='#157347'><b>{avg_p}%</b></font><br/><font size='6.8' color='#6c757d'>Presensi Harian</font>", st_kpi_lbl),
                Paragraph(f"Rata-rata Dokumentasi<br/><font size='11' color='#0d6efd'><b>{avg_f}%</b></font><br/><font size='6.8' color='#6c757d'>Foto Kegiatan</font>", st_kpi_lbl),
                Paragraph(f"Rata-rata Upload File<br/><font size='11' color='#b45309'><b>{avg_fl}%</b></font><br/><font size='6.8' color='#6c757d'>Usaha / Kel / Ind</font>", st_kpi_lbl),
            ]],
            colWidths=[45.5 * mm] * 4,
        )
        kpi_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#f8fafc")),
            ("BOX", (0, 0), (0, 0), 0.6, BORDER_C),
            ("BOX", (1, 0), (1, 0), 0.6, BORDER_C),
            ("BOX", (2, 0), (2, 0), 0.6, BORDER_C),
            ("BOX", (3, 0), (3, 0), 0.6, BORDER_C),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ]))
        story.append(kpi_tbl)
        story.append(Spacer(1, 4 * mm))
        story.append(Paragraph("A. Rekap Kelengkapan Administrasi Per Petugas", st_sec))

        p_table_rows = [[
            Paragraph("No", st_th),
            Paragraph("Nama Petugas & Wilayah", st_th),
            Paragraph("Kehadiran<br/>(Presensi)", st_th),
            Paragraph("Dokumentasi<br/>Foto", st_th),
            Paragraph("Upload File Matching<br/>(Usaha / Kel / Ind)", st_th),
            Paragraph("Hari<br/>Lengkap", st_th),
            Paragraph("Total<br/>Skor", st_th),
        ]]
        p_styles = [
            ("BACKGROUND", (0, 0), (-1, 0), HEADER_BG),
            ("GRID", (0, 0), (-1, -1), 0.45, BORDER_C),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 3.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
            ("LEFTPADDING", (0, 0), (-1, -1), 3.5),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3.5),
        ]
        if petugas_rows_pdf:
            for r_i, (r_cells, cap_bg) in enumerate(petugas_rows_pdf, start=1):
                p_table_rows.append(r_cells)
                if r_i % 2 == 0:
                    p_styles.append(("BACKGROUND", (0, r_i), (5, r_i), ALT_BG))
                p_styles.append(("BACKGROUND", (6, r_i), (6, r_i), cap_bg))
        else:
            p_table_rows.append([Paragraph("Belum ada data petugas.", st_cell_c)] + [""] * 6)
            p_styles.append(("SPAN", (0, 1), (6, 1)))

        tbl_p = Table(p_table_rows, colWidths=[9 * mm, 47 * mm, 26 * mm, 26 * mm, 40 * mm, 18 * mm, 16 * mm], repeatRows=1)
        tbl_p.setStyle(TableStyle(p_styles))
        story.append(tbl_p)

        # Bagian B: Ringkasan Per Tanggal
        story.append(Spacer(1, 5 * mm))
        story.append(Paragraph("B. Ringkasan Kelengkapan Harian Per Tanggal", st_sec))
        active_date_indices = [
            di for di in sel_indices
            if (date_agg[di]["hadir"] + date_agg[di]["foto"] + date_agg[di]["file3"]) > 0
        ]
        show_indices = active_date_indices if (active_date_indices and len(sel_indices) > 10) else sel_indices

        d_table_rows = [[
            Paragraph("No", st_th),
            Paragraph("Hari, Tanggal", st_th),
            Paragraph("Hadir / Presensi", st_th),
            Paragraph("Ada Dokumentasi", st_th),
            Paragraph("Upload 3 File", st_th),
            Paragraph("Lengkap Semua (5/5)", st_th),
        ]]
        d_styles = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0f5132")),
            ("GRID", (0, 0), (-1, -1), 0.45, BORDER_C),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 3.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
        ]
        for idx_d, di in enumerate(show_indices, start=1):
            d_obj = all_dates[di]
            ag = date_agg[di]
            ph = round(ag["hadir"] / n_petugas * 100, 1) if n_petugas else 0.0
            pf = round(ag["foto"] / n_petugas * 100, 1) if n_petugas else 0.0
            pfl = round(ag["file3"] / n_petugas * 100, 1) if n_petugas else 0.0
            pl = round(ag["lengkap"] / n_petugas * 100, 1) if n_petugas else 0.0
            d_table_rows.append([
                Paragraph(str(idx_d), st_cell_c),
                Paragraph(xml_escape(d_obj["full_label"]), st_cell),
                Paragraph(f"<b>{ag['hadir']}/{n_petugas}</b> ({ph}%)", st_cell_c),
                Paragraph(f"<b>{ag['foto']}/{n_petugas}</b> ({pf}%)", st_cell_c),
                Paragraph(f"<b>{ag['file3']}/{n_petugas}</b> ({pfl}%)", st_cell_c),
                Paragraph(f"<b>{ag['lengkap']}/{n_petugas}</b> ({pl}%)", st_cell_c),
            ])
            if idx_d % 2 == 0:
                d_styles.append(("BACKGROUND", (0, idx_d), (-1, idx_d), ALT_BG))

        tbl_d = Table(d_table_rows, colWidths=[10 * mm, 56 * mm, 29 * mm, 29 * mm, 29 * mm, 29 * mm], repeatRows=1)
        tbl_d.setStyle(TableStyle(d_styles))
        story.append(tbl_d)
        if len(show_indices) < len(sel_indices):
            story.append(Spacer(1, 2 * mm))
            story.append(Paragraph(
                f"<i>* Menampilkan {len(show_indices)} tanggal yang sudah memiliki aktivitas input dari total {len(sel_indices)} hari dalam periode terpilih.</i>",
                st_note,
            ))

    # Keterangan + Blok Pengesahan
    story.append(Spacer(1, 4 * mm))
    story.append(Paragraph(
        "<b>Keterangan:</b> Komponen kelengkapan harian terdiri dari 5 indikator: (1) Presensi/Kehadiran, "
        "(2) Foto Dokumentasi, dan (3-5) 3 File Matching (U = Usaha, K = Keluarga, I = Individu). "
        "Status <b>LENGKAP</b> jika kelima indikator telah terpenuhi.",
        st_note,
    ))
    story.append(Spacer(1, 8 * mm))

    ttd_block = Table(
        [[
            Paragraph("", st_meta),
            Paragraph(
                f"Dicetak pada {xml_escape(format_tgl_indo(now_dt.strftime('%Y-%m-%d')))}<br/>"
                f"Administrator / Pengawas,<br/><br/><br/><br/>"
                f"<b>{xml_escape(admin_name)}</b>",
                ParagraphStyle("TtdA4", parent=st_meta, alignment=TA_CENTER, leading=12),
            ),
        ]],
        colWidths=[112 * mm, 70 * mm],
    )
    ttd_block.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    story.append(KeepTogether([ttd_block]))

    doc.build(story, canvasmaker=_NumberedA4Canvas)
    return buf.getvalue()


@app.get("/admin/monitoring/export-pdf")
def admin_export_monitoring_pdf(
    scope: str = "harian",
    target_date: str = "",
    start_date: str = "2026-12-09",
    end_date: str = "2026-12-31",
    filter_kab: str = "",
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    m = build_admin_monitoring(filter_kab=filter_kab, monitor_view="semua")
    pdf_bytes = _generate_monitoring_pdf_a4(
        monitoring=m,
        admin_user=admin,
        scope=scope,
        target_date=target_date,
        start_date=start_date,
        end_date=end_date,
    )
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    tag = f"Harian_{target_date or date.today().isoformat()}" if scope != "periode" else f"Periode_{start_date}_sd_{end_date}"
    filename = f"Rekap_Monitoring_Administrasi_A4_{tag}_{stamp}.pdf"
    log_admin_activity(
        admin,
        "EXPORT_MONITORING_PDF",
        target=filename,
        detail=f"Admin mengunduh rekap PDF A4 Monitoring Petugas (mode={scope}, wilayah={filter_kab or 'Semua'})",
    )
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/admin/db/query")
def admin_db_query(
    sql: str = Form(...),
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    query = (sql or "").strip()
    if not query:
        return JSONResponse({"status": "error", "message": "Query SQL tidak boleh kosong."}, status_code=400)

    conn = get_db()
    try:
        cur = conn.execute(query)
        if cur.description:
            cols = [c[0] for c in cur.description]
            raw_rows = cur.fetchmany(500)
            out_rows = []
            for r in raw_rows:
                vals = list(r)
                if "key" in cols and "value" in cols:
                    k_idx = cols.index("key")
                    v_idx = cols.index("value")
                    if vals[k_idx] == "session_secret":
                        vals[v_idx] = "******** (tersembunyi)"
                out_rows.append(vals)
            conn.close()
            log_admin_activity(admin, "DB_SQL_QUERY", target="SELECT", detail=query[:250])
            return JSONResponse({
                "status": "success",
                "columns": cols,
                "rows": out_rows,
                "rowcount": len(out_rows),
                "message": f"Menampilkan {len(out_rows)} baris."
            })
        else:
            conn.commit()
            affected = cur.rowcount
            conn.close()
            log_admin_activity(admin, "DB_SQL_QUERY", target=f"WRITE ({affected} rows)", detail=query[:250])
            return JSONResponse({
                "status": "success",
                "columns": [],
                "rows": [],
                "rowcount": affected,
                "message": f"Query berhasil dieksekusi ({affected} baris terpengaruh)."
            })
    except Exception as e:
        conn.close()
        return JSONResponse({"status": "error", "message": f"SQL Error: {e}"}, status_code=400)


@app.get("/admin/db/download")
def admin_db_download(session_token: Optional[str] = Cookie(default=None)):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    with tempfile.NamedTemporaryFile(suffix=".db", delete=False) as tf:
        tmp_path = tf.name

    try:
        src_conn = sqlite3.connect(DB_PATH, timeout=30)
        dst_conn = sqlite3.connect(tmp_path)
        try:
            src_conn.backup(dst_conn)
        finally:
            dst_conn.close()
            src_conn.close()
        with open(tmp_path, "rb") as f:
            db_bytes = f.read()
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_admin_activity(admin, "DB_BACKUP_DOWNLOAD", target=f"laporan_pes_backup_{stamp}.db", detail="Admin mengunduh backup database SQLite")
    return Response(
        content=db_bytes,
        media_type="application/x-sqlite3",
        headers={"Content-Disposition": f'attachment; filename="laporan_pes_backup_{stamp}.db"'},
    )


@app.post("/admin/users/save")
def admin_save_user(
    user_id: Optional[str] = Form(None),
    email: str = Form(...),
    password: str = Form(""),
    nama_petugas: str = Form(...),
    nik: str = Form(""),
    sobat_id: str = Form(""),
    sls_dikerjakan: str = Form(""),
    role: str = Form("petugas"),
    provinsi: str = Form("Jawa Timur"),
    kabupaten_kota: str = Form(...),
    waktu_pelaksanaan: str = Form("9 - 31 Desember 2026"),
    tembusan: str = Form(""),
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    conn = get_db()
    try:
        if user_id and user_id.strip():
            if password.strip():
                conn.execute("""
                    UPDATE users SET email=?, password_hash=?, nama_petugas=?, nik=?, sobat_id=?, sls_dikerjakan=?, role=?, provinsi=?, kabupaten_kota=?, waktu_pelaksanaan=?, tembusan=?
                    WHERE id=?
                """, (email.strip().lower(), hash_password(password), nama_petugas.strip(), nik.strip(), sobat_id.strip(), sls_dikerjakan.strip(), role, provinsi, kabupaten_kota, waktu_pelaksanaan, tembusan, int(user_id)))
            else:
                conn.execute("""
                    UPDATE users SET email=?, nama_petugas=?, nik=?, sobat_id=?, sls_dikerjakan=?, role=?, provinsi=?, kabupaten_kota=?, waktu_pelaksanaan=?, tembusan=?
                    WHERE id=?
                """, (email.strip().lower(), nama_petugas.strip(), nik.strip(), sobat_id.strip(), sls_dikerjakan.strip(), role, provinsi, kabupaten_kota, waktu_pelaksanaan, tembusan, int(user_id)))
        else:
            pwd_to_use = password.strip() if password.strip() else "user"
            conn.execute("""
                INSERT INTO users (email, password_hash, nama_petugas, nik, sobat_id, sls_dikerjakan, role, provinsi, kabupaten_kota, waktu_pelaksanaan, tembusan)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(email) DO UPDATE SET
                    password_hash=excluded.password_hash,
                    nama_petugas=excluded.nama_petugas,
                    nik=excluded.nik,
                    sobat_id=excluded.sobat_id,
                    sls_dikerjakan=excluded.sls_dikerjakan,
                    role=excluded.role,
                    provinsi=excluded.provinsi,
                    kabupaten_kota=excluded.kabupaten_kota,
                    waktu_pelaksanaan=excluded.waktu_pelaksanaan,
                    tembusan=excluded.tembusan
            """, (email.strip().lower(), hash_password(pwd_to_use), nama_petugas.strip(), nik.strip(), sobat_id.strip(), sls_dikerjakan.strip(), role, provinsi, kabupaten_kota, waktu_pelaksanaan, tembusan))
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        return RedirectResponse(url="/admin?tab=users&msg=duplicate_email", status_code=302)
    conn.close()
    log_admin_activity(
        admin,
        "USER_SAVE",
        target=email.strip().lower(),
        detail=f"{'Edit' if (user_id and user_id.strip()) else 'Tambah'} user {nama_petugas.strip()} (role={role})"
    )
    return RedirectResponse(url="/admin?tab=users&msg=saved", status_code=302)


@app.post("/admin/users/delete/{target_id}")
def admin_delete_user(target_id: int, session_token: Optional[str] = Cookie(default=None)):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")
    if admin["id"] == target_id:
        return RedirectResponse(url="/admin?tab=users&msg=self_error", status_code=302)

    conn = get_db()
    target_u = conn.execute("SELECT email, nama_petugas FROM users WHERE id = ?", (target_id,)).fetchone()
    conn.execute("DELETE FROM daily_admin WHERE user_id = ?", (target_id,))
    conn.execute("DELETE FROM users WHERE id = ?", (target_id,))
    conn.commit()
    conn.close()
    log_admin_activity(
        admin,
        "USER_DELETE",
        target=target_u["email"] if target_u else f"id={target_id}",
        detail=f"Menghapus user {target_u['nama_petugas'] if target_u else target_id} beserta data hariannya"
    )
    return RedirectResponse(url="/admin?tab=users&msg=deleted", status_code=302)


@app.get("/admin/users/template-excel")
def admin_download_user_template(session_token: Optional[str] = Cookie(default=None)):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    sample_df = pd.DataFrame([
        {
            "Nama Lengkap": "Budi Santoso",
            "NIK": "3578010101950001",
            "SOBAT ID": "357822040001",
            "Email": "petugas1@gmail.com",
            "Password": "user",
            "Role": "petugas",
            "Alamat Provinsi": "Jawa Timur",
            "Alamat Kab/Kota": "Madiun",
            "SLS yang dikerjakan": "3519040010000700 (282), 3519050003001502 (192)",
            "Waktu Pelaksanaan": "9 - 31 Desember 2026",
            "Tembusan": "Kepala BPS Kabupaten Madiun",
        },
        {
            "Nama Lengkap": "Admin Wilayah",
            "NIK": "",
            "SOBAT ID": "",
            "Email": "admin2@gmail.com",
            "Password": "admin",
            "Role": "admin",
            "Alamat Provinsi": "Jawa Timur",
            "Alamat Kab/Kota": "Surabaya",
            "SLS yang dikerjakan": "",
            "Waktu Pelaksanaan": "9 - 31 Desember 2026",
            "Tembusan": "Kepala BPS Provinsi Jawa Timur",
        },
    ])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        sample_df.to_excel(writer, index=False, sheet_name="Users")
    buf.seek(0)
    return Response(
        content=buf.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="template_import_users.xlsx"'},
    )


def _normalize_excel_col(col_name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", str(col_name).strip().lower()).strip("_")


def _clean_cell(val) -> str:
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    return "" if s.lower() == "nan" else s


@app.post("/admin/users/import-excel")
def admin_import_users_excel(
    request: Request,
    excel_file: UploadFile = File(...),
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    wants_json = request.headers.get("x-requested-with") == "XMLHttpRequest"

    def error_resp(msg: str):
        if wants_json:
            return JSONResponse({"status": "error", "message": msg}, status_code=400)
        return RedirectResponse(
            url=f"/admin?tab=users&msg=import_error&detail={quote_plus(msg)}",
            status_code=302,
        )

    ext = os.path.splitext(excel_file.filename or "")[1].lower()
    if ext not in (".xlsx", ".xls", ".csv"):
        return error_resp("Format file harus .xlsx, .xls, atau .csv")

    try:
        raw_bytes = excel_file.file.read()
        if ext == ".csv":
            df = pd.read_csv(io.BytesIO(raw_bytes), dtype=str)
        else:
            df = pd.read_excel(io.BytesIO(raw_bytes), dtype=str)
    except Exception as e:
        return error_resp(f"Gagal membaca file: {e}")

    col_aliases = {
        "email": {"email", "email_login", "alamat_email"},
        "password": {"password", "kata_sandi", "sandi"},
        "nama_petugas": {"nama_petugas", "nama", "nama_lengkap", "nama_lengkap_petugas"},
        "nik": {"nik", "no_ktp", "nomor_induk_kependudukan"},
        "sobat_id": {"sobat_id", "id_sobat", "idsobat"},
        "sls_dikerjakan": {"sls_yang_dikerjakan", "sls_dikerjakan", "daftar_sls", "sls", "subsls", "id_sls"},
        "role": {"role", "peran", "level"},
        "provinsi": {"provinsi", "propinsi", "alamat_provinsi"},
        "kabupaten_kota": {"kabupaten_kota", "kabupaten", "kota", "kab_kota", "alamat_kab_kota", "alamat_kabupaten_kota"},
        "waktu_pelaksanaan": {"waktu_pelaksanaan", "waktu", "periode"},
        "tembusan": {"tembusan"},
    }

    def _find_col_map(columns):
        cmap = {}
        for orig_col in columns:
            norm = _normalize_excel_col(orig_col)
            for field, aliases in col_aliases.items():
                if norm in aliases and field not in cmap:
                    cmap[field] = orig_col
                    break
        return cmap

    col_map = _find_col_map(df.columns)
    # Jika header berada beberapa baris di bawah judul tabel (mis. baris 2-10), cari otomatis
    if "email" not in col_map or "nama_petugas" not in col_map:
        try:
            raw_df = (
                pd.read_csv(io.BytesIO(raw_bytes), header=None, dtype=str)
                if ext == ".csv"
                else pd.read_excel(io.BytesIO(raw_bytes), header=None, dtype=str)
            )
            for r_idx in range(min(15, len(raw_df))):
                candidate_cols = [str(v) if not pd.isna(v) else f"col_{i}" for i, v in enumerate(raw_df.iloc[r_idx].tolist())]
                cand_map = _find_col_map(candidate_cols)
                if "email" in cand_map and "nama_petugas" in cand_map:
                    df = raw_df.iloc[r_idx + 1:].copy()
                    df.columns = candidate_cols
                    col_map = cand_map
                    break
        except Exception:
            pass

    if "email" not in col_map or "nama_petugas" not in col_map:
        return error_resp("Kolom wajib email dan nama_petugas / Nama Lengkap tidak ditemukan. Gunakan template Excel yang disediakan.")

    added = 0
    updated = 0
    skipped = 0

    def _strip_bps_code(val: str) -> str:
        return re.sub(r"^\(\d+\)\s*", "", val or "").strip()

    conn = get_db()
    for _, row in df.iterrows():
        email_val = _clean_cell(row.get(col_map["email"])).lower()
        nama_val = _clean_cell(row.get(col_map["nama_petugas"]))
        if not email_val and not nama_val:
            continue
        if "@" not in email_val or not nama_val:
            skipped += 1
            continue

        pwd_val = _clean_cell(row.get(col_map["password"])) if "password" in col_map else ""
        nik_val = _clean_cell(row.get(col_map["nik"])) if "nik" in col_map else ""
        sobat_val = _clean_cell(row.get(col_map["sobat_id"])) if "sobat_id" in col_map else ""
        sls_val = _clean_cell(row.get(col_map["sls_dikerjakan"])) if "sls_dikerjakan" in col_map else ""
        role_raw = _clean_cell(row.get(col_map["role"])).lower() if "role" in col_map else ""
        role_val = "admin" if role_raw == "admin" else "petugas"
        prov_val = _strip_bps_code(_clean_cell(row.get(col_map["provinsi"])) if "provinsi" in col_map else "") or "Jawa Timur"
        kab_val = _strip_bps_code(_clean_cell(row.get(col_map["kabupaten_kota"])) if "kabupaten_kota" in col_map else "") or "Madiun"
        waktu_val = (_clean_cell(row.get(col_map["waktu_pelaksanaan"])) if "waktu_pelaksanaan" in col_map else "") or "9 - 31 Desember 2026"
        tembusan_val = (_clean_cell(row.get(col_map["tembusan"])) if "tembusan" in col_map else "") or "Kepala BPS Kabupaten/Kota"

        existing = conn.execute("SELECT id, role FROM users WHERE LOWER(email) = LOWER(?)", (email_val,)).fetchone()
        if existing:
            # Jangan sampai admin yang sedang login tidak sengaja turun role menjadi petugas
            final_role = "admin" if existing["id"] == admin["id"] else role_val
            if pwd_val:
                conn.execute("""
                    UPDATE users
                    SET password_hash=?, nama_petugas=?, nik=?, sobat_id=?, sls_dikerjakan=?, role=?, provinsi=?, kabupaten_kota=?, waktu_pelaksanaan=?, tembusan=?
                    WHERE id=?
                """, (hash_password(pwd_val), nama_val, nik_val, sobat_val, sls_val, final_role, prov_val, kab_val, waktu_val, tembusan_val, existing["id"]))
            else:
                conn.execute("""
                    UPDATE users
                    SET nama_petugas=?, nik=?, sobat_id=?, sls_dikerjakan=?, role=?, provinsi=?, kabupaten_kota=?, waktu_pelaksanaan=?, tembusan=?
                    WHERE id=?
                """, (nama_val, nik_val, sobat_val, sls_val, final_role, prov_val, kab_val, waktu_val, tembusan_val, existing["id"]))
            updated += 1
        else:
            pwd_to_use = pwd_val if pwd_val else "user"
            conn.execute("""
                INSERT INTO users (email, password_hash, nama_petugas, nik, sobat_id, sls_dikerjakan, role, provinsi, kabupaten_kota, waktu_pelaksanaan, tembusan)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (email_val, hash_password(pwd_to_use), nama_val, nik_val, sobat_val, sls_val, role_val, prov_val, kab_val, waktu_val, tembusan_val))
            added += 1

    conn.commit()
    conn.close()
    log_admin_activity(
        admin,
        "USER_IMPORT_EXCEL",
        target=excel_file.filename or "excel",
        detail=f"Import user: {added} ditambah, {updated} diperbarui, {skipped} dilewati"
    )
    redirect_url = f"/admin?tab=users&msg=imported&added={added}&updated={updated}&skipped={skipped}"
    if wants_json:
        return JSONResponse({
            "status": "success",
            "message": f"Import Excel selesai: {added} ditambah, {updated} diperbarui, {skipped} dilewati.",
            "redirect_url": redirect_url,
        })
    return RedirectResponse(url=redirect_url, status_code=302)


@app.post("/admin/daily/save")
def admin_save_daily(
    daily_id: Optional[str] = Form(None),
    target_user_id: int = Form(...),
    report_date: str = Form(...),
    presensi_status: str = Form(""),
    presensi_jam: str = Form(""),
    presensi_catatan: str = Form(""),
    foto_drive_url: str = Form(""),
    foto_caption: str = Form(""),
    usaha_drive_url: str = Form(""),
    individu_drive_url: str = Form(""),
    keluarga_drive_url: str = Form(""),
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_db()
    if daily_id and daily_id.strip():
        conn.execute("""
            UPDATE daily_admin SET
                user_id=?, report_date=?, presensi_status=?, presensi_jam=?, presensi_catatan=?,
                foto_drive_url=?, foto_caption=?, usaha_drive_url=?, individu_drive_url=?, keluarga_drive_url=?, updated_at=?
            WHERE id=?
        """, (
            target_user_id, report_date, presensi_status or None, presensi_jam or None, presensi_catatan,
            foto_drive_url or None, foto_caption, usaha_drive_url or None, individu_drive_url or None, keluarga_drive_url or None,
            now_str, int(daily_id)
        ))
    else:
        conn.execute("""
            INSERT INTO daily_admin (
                user_id, report_date, presensi_status, presensi_jam, presensi_catatan,
                foto_drive_url, foto_caption, usaha_drive_url, individu_drive_url, keluarga_drive_url, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(user_id, report_date) DO UPDATE SET
                presensi_status=excluded.presensi_status,
                presensi_jam=excluded.presensi_jam,
                presensi_catatan=excluded.presensi_catatan,
                foto_drive_url=excluded.foto_drive_url,
                foto_caption=excluded.foto_caption,
                usaha_drive_url=excluded.usaha_drive_url,
                individu_drive_url=excluded.individu_drive_url,
                keluarga_drive_url=excluded.keluarga_drive_url,
                updated_at=excluded.updated_at
        """, (
            target_user_id, report_date, presensi_status or None, presensi_jam or datetime.now().strftime("%H:%M:%S"),
            presensi_catatan, foto_drive_url or None, foto_caption, usaha_drive_url or None,
            individu_drive_url or None, keluarga_drive_url or None, now_str
        ))
    conn.commit()
    conn.close()
    log_admin_activity(
        admin,
        "DAILY_ADMIN_SAVE",
        target=f"user_id={target_user_id} ({report_date})",
        detail=f"Edit/tambah data harian tanggal {report_date} (presensi={presensi_status or '-'})"
    )
    return RedirectResponse(url="/admin?tab=database&msg=saved", status_code=302)


@app.post("/admin/daily/delete/{daily_id}")
def admin_delete_daily(daily_id: int, session_token: Optional[str] = Cookie(default=None)):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")
    conn = get_db()
    rec = conn.execute("SELECT user_id, report_date FROM daily_admin WHERE id = ?", (daily_id,)).fetchone()
    conn.execute("DELETE FROM daily_admin WHERE id = ?", (daily_id,))
    conn.commit()
    conn.close()
    log_admin_activity(
        admin,
        "DAILY_ADMIN_DELETE",
        target=f"daily_id={daily_id}",
        detail=f"Hapus data harian user_id={rec['user_id'] if rec else '?'} tanggal {rec['report_date'] if rec else '?'}"
    )
    return RedirectResponse(url="/admin?tab=database&msg=deleted", status_code=302)


@app.post("/admin/settings/save")
def admin_save_settings(
    gas_url: str = Form(""),
    drive_folder_url: str = Form(""),
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")
    conn = get_db()
    conn.execute("UPDATE app_settings SET value=? WHERE key='gas_url'", (gas_url.strip(),))
    conn.execute("UPDATE app_settings SET value=? WHERE key='drive_folder_url'", (drive_folder_url.strip(),))
    conn.commit()
    conn.close()
    log_admin_activity(admin, "SETTINGS_SAVE", target="Google Drive", detail="Memperbarui URL Folder Drive & Google Apps Script")
    return RedirectResponse(url="/admin?tab=settings&msg=saved", status_code=302)


@app.post("/admin/change-password")
def admin_change_password(
    old_password: str = Form(...),
    new_password: str = Form(...),
    confirm_password: str = Form(...),
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    if not verify_password(old_password, admin["password_hash"]):
        return JSONResponse({"status": "error", "message": "Password lama tidak sesuai."}, status_code=400)
    if not new_password.strip():
        return JSONResponse({"status": "error", "message": "Password baru tidak boleh kosong."}, status_code=400)
    if new_password.strip() != confirm_password.strip():
        return JSONResponse({"status": "error", "message": "Konfirmasi password baru tidak cocok."}, status_code=400)

    conn = get_db()
    conn.execute("UPDATE users SET password_hash = ? WHERE id = ?", (hash_password(new_password), admin["id"]))
    conn.commit()
    conn.close()

    log_admin_activity(admin, "PASSWORD_CHANGE", target=admin["email"], detail="Admin mengganti password akunnya sendiri")
    return JSONResponse({"status": "success", "message": "Password admin berhasil diperbarui!"})


@app.post("/admin/audit/log-inspect")
def admin_log_inspect(
    action: str = Form("INSPECT_ADMINISTRASI"),
    target: str = Form(""),
    detail: str = Form(""),
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    allowed_actions = {"INSPECT_ADMINISTRASI", "INSPECT_PROGRESS_MITRA"}
    act = action.strip().upper()
    if act not in allowed_actions:
        act = "INSPECT_ADMINISTRASI"
    log_admin_activity(admin, act, target=target, detail=detail)
    return JSONResponse({"status": "success"})


@app.post("/admin/activities/save")
def admin_save_activity(
    activity_id: Optional[str] = Form(None),
    activity_date: Optional[str] = Form(None),
    activity_time: Optional[str] = Form(None),
    kategori: str = Form(...),
    target_mitra: str = Form(""),
    uraian: str = Form(...),
    tindak_lanjut: str = Form(""),
    photo: Optional[UploadFile] = File(None),
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    uraian_clean = uraian.strip()
    if not uraian_clean:
        return RedirectResponse(url="/admin?tab=aktivitas&subtab=kegiatan", status_code=302)

    now_dt = datetime.now()
    act_date = (activity_date or "").strip() or now_dt.strftime("%Y-%m-%d")
    act_time = (activity_time or "").strip() or now_dt.strftime("%H:%M:%S")
    created_at = now_dt.strftime("%Y-%m-%d %H:%M:%S")

    foto_local = None
    foto_drive = None
    if photo and photo.filename:
        raw_path = os.path.join(UPLOAD_DIR, f"raw_adm_{admin['id']}_{act_date}_{now_dt.strftime('%H%M%S')}_{photo.filename}")
        comp_filename = f"Pengawasan_{act_date}_{now_dt.strftime('%H%M%S')}_{admin['nama_petugas'].replace(' ', '_')}.jpg"
        comp_path = os.path.join(UPLOAD_DIR, comp_filename)
        with open(raw_path, "wb") as buf:
            shutil.copyfileobj(photo.file, buf)
        try:
            compress_image(raw_path, comp_path, max_width=1200, quality=75)
            foto_local = comp_path
            foto_drive = push_file_to_drive(comp_path, comp_filename, "image/jpeg", "Pengawasan_Admin") or None
        finally:
            if os.path.exists(raw_path):
                os.remove(raw_path)

    conn = get_db()
    if activity_id and activity_id.strip():
        aid = int(activity_id)
        if foto_local:
            conn.execute("""
                UPDATE admin_activities
                SET activity_date=?, activity_time=?, kategori=?, target_mitra=?, uraian=?, tindak_lanjut=?,
                    foto_local_path=?, foto_drive_url=COALESCE(NULLIF(?, ''), foto_drive_url)
                WHERE id=?
            """, (act_date, act_time, kategori.strip(), target_mitra.strip(), uraian_clean, tindak_lanjut.strip(), foto_local, foto_drive or "", aid))
        else:
            conn.execute("""
                UPDATE admin_activities
                SET activity_date=?, activity_time=?, kategori=?, target_mitra=?, uraian=?, tindak_lanjut=?
                WHERE id=?
            """, (act_date, act_time, kategori.strip(), target_mitra.strip(), uraian_clean, tindak_lanjut.strip(), aid))
        conn.commit()
        conn.close()
        log_admin_activity(
            admin,
            "ACTIVITY_EDIT",
            target=f"activity_id={aid} ({act_date})",
            detail=f"Edit kegiatan ({kategori.strip()}): {uraian_clean[:180]}"
        )
    else:
        conn.execute("""
            INSERT INTO admin_activities (
                admin_id, admin_name, admin_email, activity_date, activity_time,
                kategori, target_mitra, uraian, tindak_lanjut, foto_local_path, foto_drive_url, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            admin["id"], admin["nama_petugas"], admin["email"], act_date, act_time,
            kategori.strip(), target_mitra.strip(), uraian_clean, tindak_lanjut.strip(),
            foto_local, foto_drive, created_at
        ))
        conn.commit()
        conn.close()
        log_admin_activity(
            admin,
            "ACTIVITY_ADD",
            target=f"{kategori.strip()} ({act_date})",
            detail=uraian_clean[:200]
        )
    return RedirectResponse(url="/admin?tab=aktivitas&subtab=kegiatan&msg=saved", status_code=302)


@app.post("/admin/activities/delete/{act_id}")
def admin_delete_activity(act_id: int, session_token: Optional[str] = Cookie(default=None)):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    conn = get_db()
    row = conn.execute("SELECT kategori, uraian, foto_local_path FROM admin_activities WHERE id = ?", (act_id,)).fetchone()
    if row and row["foto_local_path"] and os.path.exists(row["foto_local_path"]):
        try:
            os.remove(row["foto_local_path"])
        except OSError:
            pass
    conn.execute("DELETE FROM admin_activities WHERE id = ?", (act_id,))
    conn.commit()
    conn.close()

    log_admin_activity(
        admin,
        "ACTIVITY_DELETE",
        target=f"activity_id={act_id}",
        detail=f"Menghapus log kegiatan: {row['kategori'] if row else act_id}"
    )
    return RedirectResponse(url="/admin?tab=aktivitas&subtab=kegiatan&msg=deleted", status_code=302)


@app.get("/admin/activities/export-excel")
def admin_export_activities_excel(
    filter_admin_id: Optional[int] = None,
    filter_date: Optional[str] = None,
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    where = []
    params = []
    if filter_admin_id:
        where.append("admin_id = ?")
        params.append(filter_admin_id)
    if filter_date and filter_date.strip():
        where.append("activity_date = ?")
        params.append(filter_date.strip())

    conn = get_db()
    rows = conn.execute(
        "SELECT * FROM admin_activities" + (" WHERE " + " AND ".join(where) if where else "") + " ORDER BY activity_date DESC, activity_time DESC",
        params
    ).fetchall()
    conn.close()

    out = [
        {
            "No": idx,
            "Tanggal": r["activity_date"],
            "Jam": r["activity_time"],
            "Admin": r["admin_name"],
            "Email Admin": r["admin_email"],
            "Kategori": r["kategori"],
            "Mitra / Wilayah Terkait": r["target_mitra"] or "Umum / Semua Mitra",
            "Uraian Kegiatan": r["uraian"],
            "Hasil / Tindak Lanjut": r["tindak_lanjut"] or "-",
            "Link Foto Drive": r["foto_drive_url"] or "-",
        }
        for idx, r in enumerate(rows, start=1)
    ]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame(out).to_excel(writer, index=False, sheet_name="Kegiatan_Pengawasan")

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return Response(
        content=buf.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="Kegiatan_Pengawasan_Admin_{stamp}.xlsx"'},
    )


@app.get("/admin/audit-logs/export-excel")
def admin_export_audit_logs_excel(
    filter_admin_id: Optional[int] = None,
    filter_action: str = "",
    filter_date: Optional[str] = None,
    session_token: Optional[str] = Cookie(default=None)
):
    admin = get_current_user(session_token)
    if not admin or admin["role"] != "admin":
        raise HTTPException(status_code=403, detail="Forbidden")

    where = []
    params = []
    if filter_admin_id:
        where.append("actor_id = ?")
        params.append(filter_admin_id)
    if filter_action and filter_action.strip():
        where.append("action = ?")
        params.append(filter_action.strip())
    if filter_date and filter_date.strip():
        where.append("substr(created_at, 1, 10) = ?")
        params.append(filter_date.strip())

    conn = get_db()
    rows = conn.execute(
        "SELECT * FROM activity_logs" + (" WHERE " + " AND ".join(where) if where else "") + " ORDER BY id DESC LIMIT 1000",
        params
    ).fetchall()
    conn.close()

    out = [
        {
            "No": idx,
            "Waktu": r["created_at"],
            "Admin": r["actor_name"],
            "Email": r["actor_email"],
            "Aksi": r["action"],
            "Target": r["target"],
            "Detail": r["detail"],
        }
        for idx, r in enumerate(rows, start=1)
    ]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame(out).to_excel(writer, index=False, sheet_name="Audit_Log_Admin")

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return Response(
        content=buf.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="Audit_Log_Admin_{stamp}.xlsx"'},
    )


# ==========================================
# 7. API SIMPAN PER GRID PETUGAS (PRESENSI, FOTO, FILE)
# ==========================================
@app.post("/api/save-presensi")
def save_presensi(
    report_date: Optional[str] = Form(None),
    presensi_status: str = Form(...),
    presensi_catatan: str = Form(""),
    session_token: Optional[str] = Cookie(default=None)
):
    user = get_current_user(session_token)
    if not user:
        raise HTTPException(status_code=401, detail="Unauthorized")

    # Lokasi simpan mengikuti tanggal pojok kanan atas (target_date),
    # tetapi stempel waktu tercatat (presensi_jam) SELALU memakai tanggal & jam real-time hari ini.
    now_dt = datetime.now()
    today_str = now_dt.strftime("%Y-%m-%d")
    target_date = (report_date or "").strip()
    if not re.match(r"^\d{4}-\d{2}-\d{2}$", target_date):
        target_date = today_str
    presensi_stamp = now_dt.strftime("%d-%m-%Y %H:%M:%S")
    now_str = now_dt.strftime("%Y-%m-%d %H:%M:%S")

    conn = get_db()
    conn.execute("""
        INSERT INTO daily_admin (user_id, report_date, presensi_status, presensi_jam, presensi_catatan, updated_at)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(user_id, report_date) DO UPDATE SET
            presensi_status=excluded.presensi_status,
            presensi_jam=excluded.presensi_jam,
            presensi_catatan=excluded.presensi_catatan,
            updated_at=excluded.updated_at
    """, (user["id"], target_date, presensi_status, presensi_stamp, presensi_catatan, now_str))
    conn.commit()
    conn.close()
    return JSONResponse({
        "status": "success",
        "report_date": target_date,
        "presensi_jam": presensi_stamp,
        "message": f"Presensi ({presensi_status}) untuk tanggal {format_tgl_indo(target_date)} tersimpan! (Tercatat pada {presensi_stamp})"
    })


@app.post("/api/save-foto")
def save_foto(
    report_date: str = Form(...),
    foto_caption: str = Form(""),
    photo: UploadFile = File(...),
    session_token: Optional[str] = Cookie(default=None)
):
    user = get_current_user(session_token)
    if not user:
        raise HTTPException(status_code=401, detail="Unauthorized")

    raw_path = os.path.join(UPLOAD_DIR, f"raw_{user['id']}_{report_date}_{photo.filename}")
    comp_filename = f"Foto_{report_date}_{user['nama_petugas'].replace(' ', '_')}.jpg"
    comp_path = os.path.join(UPLOAD_DIR, comp_filename)

    with open(raw_path, "wb") as buf:
        shutil.copyfileobj(photo.file, buf)

    compress_image(raw_path, comp_path, max_width=1200, quality=75)
    if os.path.exists(raw_path):
        os.remove(raw_path)

    drive_url = push_file_to_drive(comp_path, comp_filename, "image/jpeg", "Dokumentasi_Foto")

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_db()
    conn.execute("""
        INSERT INTO daily_admin (user_id, report_date, foto_local_path, foto_drive_url, foto_caption, updated_at)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(user_id, report_date) DO UPDATE SET
            foto_local_path=excluded.foto_local_path,
            foto_drive_url=COALESCE(NULLIF(excluded.foto_drive_url, ''), daily_admin.foto_drive_url),
            foto_caption=excluded.foto_caption,
            updated_at=excluded.updated_at
    """, (user["id"], report_date, comp_path, drive_url, foto_caption, now_str))
    conn.commit()
    conn.close()

    msg = (
        "Foto berhasil dikompres, disimpan, & diupload ke Drive!"
        if drive_url
        else "Foto berhasil dikompres & disimpan di server (upload ke Google Drive sedang gagal/timeout)."
    )
    return JSONResponse({
        "status": "success",
        "message": msg,
        "drive_url": drive_url
    })


@app.post("/api/save-files")
def save_files(
    report_date: str = Form(...),
    problems: List[str] = Form([]),
    solutions: List[str] = Form([]),
    matching_files: List[UploadFile] = File(...),
    session_token: Optional[str] = Cookie(default=None)
):
    user = get_current_user(session_token)
    if not user:
        raise HTTPException(status_code=401, detail="Unauthorized")

    updates = {}
    uploaded_summary = []
    parsed_items = []
    allowed_codes = extract_sls_codes(user.get("sls_dikerjakan"))

    for f in matching_files:
        if not f.filename:
            continue
        ext = os.path.splitext(f.filename)[1].lower()
        temp_path = os.path.join(UPLOAD_DIR, f"{user['id']}_{report_date}_{f.filename}")
        with open(temp_path, "wb") as buf:
            shutil.copyfileobj(f.file, buf)

        try:
            cat, rows = parse_matching_file(temp_path)
        except ValueError as e:
            return JSONResponse({"status": "error", "message": str(e)}, status_code=400)

        filtered_rows, excluded_count = filter_rows_for_user(rows, user)
        if allowed_codes and not filtered_rows:
            return JSONResponse({
                "status": "error",
                "message": (
                    f"File '{f.filename}' tidak memuat data yang sesuai dengan daftar SLS yang dikerjakan Anda "
                    f"({len(allowed_codes)} SLS). Pastikan file yang diupload adalah milik Anda."
                ),
            }, status_code=400)

        file_source = "pdf" if ext == ".pdf" else "excel"
        mime = "application/pdf" if ext == ".pdf" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        drive_name = f"Matching_{cat.capitalize()}_{report_date}_{user['nama_petugas'].replace(' ', '_')}{ext}"
        parsed_items.append({
            "cat": cat,
            "temp_path": temp_path,
            "drive_name": drive_name,
            "mime": mime,
            "subfolder": f"File_Matching_{cat.capitalize()}",
            "file_source": file_source,
            "filtered_rows": filtered_rows,
            "excluded_count": excluded_count,
        })

    # Upload ke Google Drive secara paralel agar total waktu tetap cepat & tidak memicu timeout
    drive_urls = [""] * len(parsed_items)
    if parsed_items:
        with ThreadPoolExecutor(max_workers=min(3, len(parsed_items))) as pool:
            futures = [
                pool.submit(
                    push_file_to_drive,
                    item["temp_path"],
                    item["drive_name"],
                    item["mime"],
                    item["subfolder"],
                )
                for item in parsed_items
            ]
            for idx, fut in enumerate(futures):
                try:
                    drive_urls[idx] = fut.result()
                except Exception as e:
                    print("Parallel drive upload error:", e)
                    drive_urls[idx] = ""

    drive_failed = 0
    for idx, item in enumerate(parsed_items):
        cat = item["cat"]
        filtered_rows = item["filtered_rows"]
        excluded_count = item["excluded_count"]
        file_source = item["file_source"]
        drive_url = drive_urls[idx]
        incomplete = is_matching_rows_incomplete(filtered_rows)
        updates[f"{cat}_json"] = json.dumps(filtered_rows)
        updates[f"{cat}_source"] = file_source
        updates[f"{cat}_excel_confirmed"] = 0 if incomplete else 1
        if drive_url:
            updates[f"{cat}_drive_url"] = drive_url
        else:
            drive_failed += 1
        filter_info = f", {len(filtered_rows)} SLS sesuai tugas" + (f" ({excluded_count} SLS lain disaring)" if excluded_count > 0 else "") if allowed_codes else ""
        uploaded_summary.append(
            f"{cat.capitalize()} ({file_source.upper()}{filter_info}{' — Belum Lengkap' if incomplete else ''})"
        )

    issues_list = [
        {"problem": p, "solution": s}
        for p, s in zip(problems, solutions) if p.strip() or s.strip()
    ]

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_db()
    conn.execute("""
        INSERT INTO daily_admin (user_id, report_date, issues_json, updated_at)
        VALUES (?, ?, ?, ?)
        ON CONFLICT(user_id, report_date) DO UPDATE SET
            issues_json=excluded.issues_json,
            updated_at=excluded.updated_at
    """, (user["id"], report_date, json.dumps(issues_list), now_str))

    for col, val in updates.items():
        if val is not None:
            conn.execute(f"UPDATE daily_admin SET {col} = ? WHERE user_id = ? AND report_date = ?", (val, user["id"], report_date))

    conn.commit()
    conn.close()

    has_incomplete = any("Belum Lengkap" in s for s in uploaded_summary)
    extra_note = " Ada data yang belum lengkap sesuai Lampiran 3 — silakan lengkapi & konfirmasi lewat modal isian." if has_incomplete else ""
    drive_note = " (catatan: upload ke Google Drive sebagian/seluruhnya gagal atau timeout, data tetap aman tersimpan di server)" if drive_failed else ""
    return JSONResponse({
        "status": "success",
        "has_incomplete": has_incomplete,
        "message": f"Data ({', '.join(uploaded_summary)}) berhasil diparsing & disimpan ke DB!{drive_note}{extra_note}"
    })


@app.get("/api/daily-matching-rows")
def get_daily_matching_rows(
    report_date: str,
    category: str,
    target_user_id: Optional[int] = None,
    session_token: Optional[str] = Cookie(default=None)
):
    user = get_current_user(session_token)
    if not user:
        raise HTTPException(status_code=401, detail="Unauthorized")
    cat = category.strip().lower()
    if cat not in ("usaha", "individu", "keluarga"):
        raise HTTPException(status_code=400, detail="Kategori tidak valid")

    uid = target_user_id if (target_user_id and user["role"] == "admin") else user["id"]
    conn = get_db()
    row = conn.execute(
        f"SELECT {cat}_json, {cat}_source, {cat}_excel_confirmed, {cat}_drive_url FROM daily_admin WHERE user_id = ? AND report_date = ?",
        (uid, report_date)
    ).fetchone()
    u_row = conn.execute("SELECT sls_dikerjakan FROM users WHERE id = ?", (uid,)).fetchone()
    conn.close()
    if not row:
        raise HTTPException(status_code=404, detail="Data tanggal tersebut tidak ditemukan")

    try:
        items = json.loads(row[f"{cat}_json"] or "[]")
    except Exception:
        items = []
    allowed_sls = extract_sls_codes(u_row["sls_dikerjakan"] if u_row else "")
    return JSONResponse({
        "status": "success",
        "report_date": report_date,
        "tanggal_indo": format_tgl_indo(report_date),
        "category": cat,
        "source": row[f"{cat}_source"] or "",
        "confirmed": bool(row[f"{cat}_excel_confirmed"]),
        "drive_url": row[f"{cat}_drive_url"] or "",
        "allowed_sls": allowed_sls,
        "rows": items,
    })


@app.post("/api/save-excel-confirmation")
async def save_excel_confirmation(
    request: Request,
    session_token: Optional[str] = Cookie(default=None)
):
    user = get_current_user(session_token)
    if not user:
        raise HTTPException(status_code=401, detail="Unauthorized")

    payload = await request.json()
    report_date = str(payload.get("report_date") or "").strip()
    cat = str(payload.get("category") or "").strip().lower()
    raw_rows = payload.get("rows")
    mark_confirmed = bool(payload.get("mark_confirmed", True))
    target_user_id = payload.get("target_user_id")

    if cat not in ("usaha", "individu", "keluarga"):
        raise HTTPException(status_code=400, detail="Kategori tidak valid")
    if not report_date:
        raise HTTPException(status_code=400, detail="Tanggal wajib diisi")
    if not isinstance(raw_rows, list) or len(raw_rows) == 0:
        raise HTTPException(status_code=400, detail="Minimal harus ada 1 baris SubSLS")

    uid = int(target_user_id) if (target_user_id and user["role"] == "admin") else user["id"]
    pct = lambda v, b: f"{round(v / b * 100, 2)}%" if b else "0%"

    conn = get_db()
    u_row = conn.execute("SELECT sls_dikerjakan FROM users WHERE id = ?", (uid,)).fetchone()
    allowed_sls = set(extract_sls_codes(u_row["sls_dikerjakan"] if u_row else ""))

    cleaned_rows = []
    for item in raw_rows:
        wilayah = str(item.get("wilayah") or "").strip()
        if not wilayah:
            continue
        if allowed_sls:
            code = extract_row_sls_code(wilayah)
            if code not in allowed_sls:
                conn.close()
                raise HTTPException(
                    status_code=400,
                    detail=f"SubSLS '{wilayah}' tidak termasuk dalam daftar SLS yang dikerjakan user ini."
                )
        target = _safe_int(item.get("target"))
        match_qty = _safe_int(item.get("match_qty"))
        mungkin_qty = _safe_int(item.get("mungkin_qty"))
        pes_qty = _safe_int(item.get("pes_qty"))
        se_qty = _safe_int(item.get("se_qty"))
        belum_qty = _safe_int(item.get("belum_qty"))
        app_qty = _safe_int(item.get("app_qty"))
        rej_qty = _safe_int(item.get("rej_qty"))
        target_subsls = _safe_int(item.get("target_subsls"))
        selesai_qty = _safe_int(item.get("selesai_qty"))
        belum_subsls_qty = _safe_int(item.get("belum_subsls_qty"))

        cleaned_rows.append({
            "wilayah": wilayah,
            "target": target,
            "match_qty": match_qty, "match_pct": pct(match_qty, target),
            "mungkin_qty": mungkin_qty, "mungkin_pct": pct(mungkin_qty, target),
            "pes_qty": pes_qty, "pes_pct": pct(pes_qty, target),
            "se_qty": se_qty, "se_pct": pct(se_qty, target),
            "belum_qty": belum_qty, "belum_pct": pct(belum_qty, target),
            "app_qty": app_qty, "app_pct": pct(app_qty, target),
            "rej_qty": rej_qty, "rej_pct": pct(rej_qty, target),
            "target_subsls": target_subsls,
            "selesai_qty": selesai_qty, "selesai_pct": pct(selesai_qty, target_subsls),
            "belum_subsls_qty": belum_subsls_qty, "belum_subsls_pct": pct(belum_subsls_qty, target_subsls),
        })

    if not cleaned_rows:
        conn.close()
        raise HTTPException(status_code=400, detail="Minimal harus ada 1 baris SubSLS yang valid")

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    existing = conn.execute(
        f"SELECT id, {cat}_excel_confirmed FROM daily_admin WHERE user_id = ? AND report_date = ?",
        (uid, report_date)
    ).fetchone()
    if not existing:
        conn.close()
        raise HTTPException(status_code=404, detail="Data tanggal tersebut tidak ditemukan")

    new_conf = 1 if mark_confirmed else int(existing[f"{cat}_excel_confirmed"] or 0)
    conn.execute(
        f"UPDATE daily_admin SET {cat}_json = ?, {cat}_excel_confirmed = ?, updated_at = ? WHERE id = ?",
        (json.dumps(cleaned_rows), new_conf, now_str, existing["id"])
    )
    conn.commit()
    conn.close()

    msg = (
        f"Isian Excel {cat.capitalize()} tanggal {report_date} berhasil disimpan & dikonfirmasi!"
        if mark_confirmed
        else f"Perubahan baris {cat.capitalize()} tanggal {report_date} berhasil disimpan."
    )
    return JSONResponse({"status": "success", "confirmed": bool(new_conf), "message": msg})


@app.post("/api/delete-daily-file")
def delete_daily_file(
    report_date: str = Form(...),
    item_type: str = Form(...),
    target_user_id: Optional[int] = Form(None),
    session_token: Optional[str] = Cookie(default=None)
):
    user = get_current_user(session_token)
    if not user:
        raise HTTPException(status_code=401, detail="Unauthorized")

    itype = item_type.strip().lower()
    if itype not in ("foto", "usaha", "individu", "keluarga"):
        raise HTTPException(status_code=400, detail="Jenis file tidak valid")

    uid = target_user_id if (target_user_id and user["role"] == "admin") else user["id"]
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    conn = get_db()
    row = conn.execute(
        "SELECT id, foto_local_path FROM daily_admin WHERE user_id = ? AND report_date = ?",
        (uid, report_date)
    ).fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="Data tanggal tersebut tidak ditemukan")

    if itype == "foto":
        local_path = row["foto_local_path"]
        if local_path and os.path.exists(local_path):
            try:
                os.remove(local_path)
            except OSError:
                pass
        conn.execute(
            "UPDATE daily_admin SET foto_local_path = NULL, foto_drive_url = NULL, foto_caption = NULL, updated_at = ? WHERE id = ?",
            (now_str, row["id"])
        )
        label = "Foto Dokumentasi"
    else:
        conn.execute(
            f"UPDATE daily_admin SET {itype}_json = NULL, {itype}_drive_url = NULL, {itype}_source = NULL, {itype}_excel_confirmed = 0, updated_at = ? WHERE id = ?",
            (now_str, row["id"])
        )
        label = f"File Matching {itype.capitalize()}"

    conn.commit()
    conn.close()
    return JSONResponse({"status": "success", "message": f"{label} tanggal {report_date} berhasil dihapus."})


@app.post("/api/confirm-excel")
def confirm_excel_entry(
    report_date: str = Form(...),
    category: str = Form(...),
    confirmed: int = Form(1),
    target_user_id: Optional[int] = Form(None),
    session_token: Optional[str] = Cookie(default=None)
):
    user = get_current_user(session_token)
    if not user:
        raise HTTPException(status_code=401, detail="Unauthorized")
    cat = category.strip().lower()
    if cat not in ("usaha", "individu", "keluarga"):
        raise HTTPException(status_code=400, detail="Kategori tidak valid")

    uid = target_user_id if (target_user_id and user["role"] == "admin") else user["id"]
    conf_val = 1 if int(confirmed) else 0
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    conn = get_db()
    row = conn.execute(
        f"SELECT id, {cat}_json, {cat}_source FROM daily_admin WHERE user_id = ? AND report_date = ?",
        (uid, report_date)
    ).fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="Data tanggal tersebut tidak ditemukan")

    conn.execute(
        f"UPDATE daily_admin SET {cat}_excel_confirmed = ?, updated_at = ? WHERE id = ?",
        (conf_val, now_str, row["id"])
    )
    conn.commit()
    conn.close()

    status_label = "dikonfirmasi" if conf_val else "dibatalkan konfirmasinya"
    return JSONResponse({
        "status": "success",
        "confirmed": bool(conf_val),
        "message": f"Isian {cat.capitalize()} tanggal {report_date} berhasil {status_label}."
    })


@app.post("/api/update-profile")
def update_profile(
    nama_petugas: str = Form(...),
    new_password: str = Form(""),
    provinsi: str = Form(...),
    kabupaten_kota: str = Form(...),
    waktu_pelaksanaan: str = Form(...),
    tembusan: str = Form(""),
    gas_url: str = Form(""),
    drive_folder_url: str = Form(""),
    session_token: Optional[str] = Cookie(default=None)
):
    user = get_current_user(session_token)
    if not user:
        raise HTTPException(status_code=401, detail="Unauthorized")

    conn = get_db()
    if new_password.strip():
        conn.execute("""
            UPDATE users SET nama_petugas=?, password_hash=?, provinsi=?, kabupaten_kota=?, waktu_pelaksanaan=?, tembusan=?
            WHERE id=?
        """, (nama_petugas, hash_password(new_password), provinsi, kabupaten_kota, waktu_pelaksanaan, tembusan, user["id"]))
    else:
        conn.execute("""
            UPDATE users SET nama_petugas=?, provinsi=?, kabupaten_kota=?, waktu_pelaksanaan=?, tembusan=?
            WHERE id=?
        """, (nama_petugas, provinsi, kabupaten_kota, waktu_pelaksanaan, tembusan, user["id"]))

    if gas_url.strip():
        conn.execute("UPDATE app_settings SET value=? WHERE key='gas_url'", (gas_url.strip(),))
    if drive_folder_url.strip():
        conn.execute("UPDATE app_settings SET value=? WHERE key='drive_folder_url'", (drive_folder_url.strip(),))
    conn.commit()
    conn.close()
    return RedirectResponse(url="/dashboard?tab=profil&saved=1", status_code=302)


# ==========================================
# 8. GENERATE LAPORAN .DOCX KUMULATIF
# ==========================================
def set_cell_text(cell, text: str, font_size: int = 8):
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(str(text))
    run.font.size = Pt(font_size)


def aggregate_rows(rows: list[dict]) -> dict:
    t_target = sum(r.get("target", 0) for r in rows)
    t_match = sum(r.get("match_qty", 0) for r in rows)
    t_mungkin = sum(r.get("mungkin_qty", 0) for r in rows)
    t_pes = sum(r.get("pes_qty", 0) for r in rows)
    t_se = sum(r.get("se_qty", 0) for r in rows)
    t_belum = sum(r.get("belum_qty", 0) for r in rows)
    t_app = sum(r.get("app_qty", 0) for r in rows)
    t_rej = sum(r.get("rej_qty", 0) for r in rows)
    t_subsls = sum(r.get("target_subsls", 0) for r in rows)
    t_selesai = sum(r.get("selesai_qty", 0) for r in rows)
    t_belum_sub = sum(r.get("belum_subsls_qty", 0) for r in rows)
    pct = lambda v, b: f"{round(v / b * 100, 2)}%" if b else "0%"

    return {
        "wilayah": f"Total ({t_subsls} SubSLS)",
        "target": t_target,
        "match_qty": t_match, "match_pct": pct(t_match, t_target),
        "mungkin_qty": t_mungkin, "mungkin_pct": pct(t_mungkin, t_target),
        "pes_qty": t_pes, "pes_pct": pct(t_pes, t_target),
        "se_qty": t_se, "se_pct": pct(t_se, t_target),
        "belum_qty": t_belum, "belum_pct": pct(t_belum, t_target),
        "app_qty": t_app, "app_pct": pct(t_app, t_target),
        "rej_qty": t_rej, "rej_pct": pct(t_rej, t_target),
        "target_subsls": t_subsls,
        "selesai_qty": t_selesai, "selesai_pct": pct(t_selesai, t_subsls),
        "belum_subsls_qty": t_belum_sub, "belum_subsls_pct": pct(t_belum_sub, t_subsls),
    }


@app.post("/api/generate-docx")
def generate_docx_endpoint(
    mode_tabel: str = Form("detail"),
    push_drive: bool = Form(True),
    target_user_id: Optional[int] = Form(None),
    session_token: Optional[str] = Cookie(default=None)
):
    current = get_current_user(session_token)
    if not current:
        raise HTTPException(status_code=401, detail="Unauthorized")

    conn = get_db()
    if target_user_id and current["role"] == "admin":
        target_row = conn.execute("SELECT * FROM users WHERE id = ?", (target_user_id,)).fetchone()
        if not target_row:
            conn.close()
            raise HTTPException(status_code=404, detail="User tidak ditemukan")
        user = dict(target_row)
    else:
        user = current

    history = [dict(r) for r in conn.execute(
        "SELECT * FROM daily_admin WHERE user_id = ? ORDER BY report_date ASC", (user["id"],)
    ).fetchall()]
    conn.close()

    doc = Document(TEMPLATE_DOCX)
    last_date_str = history[-1]["report_date"] if history else "2026-12-31"
    tgl_indo = format_tgl_indo(last_date_str)

    doc.paragraphs[4].text = f"Perihal \t:\tLaporan Petugas Matching PES SE2026\t\t\t{user['kabupaten_kota']}, {tgl_indo}"
    doc.paragraphs[8].text = f"Kepala BPS Provinsi {user['provinsi']}"
    doc.paragraphs[13].text = f"Nama\t: {user['nama_petugas']}"
    doc.paragraphs[14].text = f"Waktu Pelaksanaan\t\t: {user['waktu_pelaksanaan']}"
    doc.paragraphs[27].text = f"({user['nama_petugas']})"
    doc.paragraphs[30].text = user["tembusan"] or "-"

    doc.paragraphs[42].text = f"PROVINSI {user['provinsi'].upper()}"
    doc.paragraphs[45].text = f"{user['kabupaten_kota']}, {tgl_indo}"
    doc.paragraphs[51].text = f"({user['nama_petugas']})"

    # Lampiran 2
    t_issues = doc.tables[1]
    while len(t_issues.rows) > 3:
        t_issues._tbl.remove(t_issues.rows[-1]._tr)
    no_idx = 1
    for h in history:
        for item in json.loads(h.get("issues_json") or "[]"):
            r = t_issues.add_row()
            set_cell_text(r.cells[0], no_idx, 10)
            set_cell_text(r.cells[1], f"[{format_tgl_indo(h['report_date'])}] {item.get('problem', '')}", 10)
            set_cell_text(r.cells[2], item.get("solution", ""), 10)
            no_idx += 1

    # Lampiran 3
    mapping = [("usaha_json", 2, 3), ("individu_json", 4, 5), ("keluarga_json", 6, 7)]
    for col_name, t_det_idx, t_sub_idx in mapping:
        t_det = doc.tables[t_det_idx]
        t_sub = doc.tables[t_sub_idx]
        while len(t_det.rows) > 2:
            t_det._tbl.remove(t_det.rows[-1]._tr)
        while len(t_sub.rows) > 2:
            t_sub._tbl.remove(t_sub.rows[-1]._tr)

        for h in history:
            rows = json.loads(h.get(col_name) or "[]")
            if not rows:
                continue
            tgl_h = format_tgl_indo(h["report_date"])
            display_rows = [aggregate_rows(rows)] if mode_tabel == "rekap" else rows
            for r in display_rows:
                nr = t_det.add_row()
                vals = [
                    tgl_h, r["wilayah"], r["target"],
                    r["match_qty"], r["match_pct"], r["mungkin_qty"], r["mungkin_pct"],
                    r["pes_qty"], r["pes_pct"], r["se_qty"], r["se_pct"],
                    r["belum_qty"], r["belum_pct"], r["app_qty"], r["app_pct"],
                    r["rej_qty"], r["rej_pct"]
                ]
                for idx, v in enumerate(vals):
                    set_cell_text(nr.cells[idx], v, 8)

            agg = aggregate_rows(rows)
            sr = t_sub.add_row()
            for idx, v in enumerate([tgl_h, agg["target_subsls"], agg["selesai_qty"], agg["selesai_pct"], agg["belum_subsls_qty"], agg["belum_subsls_pct"]]):
                set_cell_text(sr.cells[idx], v, 9)

    # Lampiran 5
    for h in history:
        p_path = h.get("foto_local_path")
        if p_path and os.path.exists(p_path):
            p_img = doc.add_paragraph()
            p_img.add_run().add_picture(p_path, width=Inches(4.3))
            p_cap = doc.add_paragraph(f"[{format_tgl_indo(h['report_date'])}] {h.get('foto_caption') or ''}")
            p_cap.runs[0].italic = True

    safe_name = re.sub(r"[^a-zA-Z0-9_-]", "_", user["nama_petugas"])
    out_filename = f"Laporan_Matching_PES_SE2026_{safe_name}.docx"
    out_path = os.path.join(GENERATED_DIR, out_filename)
    doc.save(out_path)

    drive_url = ""
    if push_drive:
        drive_url = push_file_to_drive(
            out_path, out_filename,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "Laporan_DOCX_Final"
        )

    return JSONResponse({
        "status": "success",
        "filename": out_filename,
        "download_url": f"/download-docx/{out_filename}",
        "drive_url": drive_url
    })


@app.get("/download-docx/{filename}")
def download_docx(filename: str, session_token: Optional[str] = Cookie(default=None)):
    if not get_current_user(session_token):
        raise HTTPException(status_code=401, detail="Unauthorized")
    path = os.path.join(GENERATED_DIR, os.path.basename(filename))
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="File tidak ditemukan")
    return FileResponse(path, filename=os.path.basename(filename))