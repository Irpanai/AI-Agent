"""
=============================================================================
Sistem AI Agen Gudang - Normalisasi Stok E-Commerce (Telegram Webhook & Polling)
=============================================================================
Fitur Unggulan:
1. 🛡️ Anti-Duplicate Resi (Pencegahan Input Resi Ganda pada Hari yang Sama)
2. 📦 Multi-Item dalam 1 Resi (Orderan Campuran / Bundle Produk Sekaligus)
3. ⏰ Auto-Briefing Pagi (08:00 WIB) & Rekap Tutup Buku Sore (17:00 WIB)
4. 📊 Ekspor Laporan Excel (.xlsx) 2-Tab Berwarna Langsung ke Chat Telegram
5. 🔄 Konversi Otomatis Satuan Kemasan (Lusin x12, Kodi x20, Box Garaga/Arjuna x5, Box G-MAX/V-MAX x10, Dus x24 -> Pcs)
6. 🎛️ Pemisahan Mode (Grup Khusus Pantau & Resi, Japri Khusus Panel Tombol Admin)
7. 🌐 Telegram Mini App (Web Panel Visual Interaktif di dalam Telegram / Browser)
8. 🔄 Koreksi Stock Opname (Penyesuaian Selisih Fisik Gudang dengan Alasan)
9. 🏆 Leaderboard & Rekap Per-Seller (Ranking Pengiriman Resi Terbanyak Hari Ini)
10. 📢 Broadcast Notifikasi Restok Otomatis ke Grup saat Admin Melakukan Restok
=============================================================================
"""

import os
import re
import io
import uuid
import base64
import json
import time
import shutil
import tempfile
import logging
import threading
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, date, timedelta, timezone
from typing import Dict, Any, Optional, Tuple, List
import gspread

from flask import Flask, request, jsonify, render_template
from dotenv import load_dotenv
import requests
import pypdf
from PIL import Image, ImageOps, ImageChops
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from oauth2client.service_account import ServiceAccountCredentials
import google.generativeai as genai
from google.api_core import exceptions as google_exceptions

# =============================================================================
# 1. KONFIGURASI DAN LOGGING
# =============================================================================
load_dotenv()

# Deteksi lingkungan Serverless (Vercel / AWS Lambda)
IS_VERCEL = bool(os.getenv("VERCEL") or os.getenv("AWS_LAMBDA_FUNCTION_NAME"))
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Di Vercel, filesystem bersifat read-only kecuali folder temp (/tmp)
DATA_DIR = tempfile.gettempdir() if IS_VERCEL else BASE_DIR

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s"
)
logger = logging.getLogger("WarehouseBot")

TELEGRAM_TOKEN = os.getenv("TELEGRAM_TOKEN", "").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
SPREADSHEET_ID_OR_URL = os.getenv("SPREADSHEET_ID_OR_URL", "").strip()
GOOGLE_SERVICE_ACCOUNT_FILE = os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE", "credentials.json").strip()
PORT = int(os.getenv("PORT", 5000))
DEBUG = os.getenv("DEBUG", "False").lower() in ("true", "1", "yes")
WEB_APP_URL = os.getenv("WEB_APP_URL", f"http://localhost:{PORT}/panel").strip()

# Pengaturan Admin & Superadmin Gudang
SUPERADMIN_TELEGRAM_IDS = [
    int(x.strip()) for x in os.getenv("SUPERADMIN_TELEGRAM_IDS", "").split(",") if x.strip().isdigit()
]
ADMIN_TELEGRAM_IDS = [
    int(x.strip()) for x in os.getenv("ADMIN_TELEGRAM_IDS", "").split(",") if x.strip().isdigit()
]
# Default superadmin jika belum terdaftar secara eksplisit
if not SUPERADMIN_TELEGRAM_IDS and ADMIN_TELEGRAM_IDS:
    SUPERADMIN_TELEGRAM_IDS = [ADMIN_TELEGRAM_IDS[0]]

ADMIN_PIN = os.getenv("ADMIN_PIN", "1717").strip()
ADMIN_PHONE_NUMBERS = [
    re.sub(r"\D", "", x) for x in os.getenv("ADMIN_PHONE_NUMBERS", "").split(",") if x.strip()
]

ACTIVE_GROUPS_FILE = os.path.join(DATA_DIR, "active_groups.json")
AUTH_ADMINS_FILE = os.path.join(DATA_DIR, "authorized_admins.json")

# Inisialisasi awal file JSON di /tmp saat running di Vercel
if IS_VERCEL:
    for _fname in ["active_groups.json", "authorized_admins.json"]:
        _src = os.path.join(BASE_DIR, _fname)
        _dst = os.path.join(DATA_DIR, _fname)
        if os.path.exists(_src) and not os.path.exists(_dst):
            try:
                shutil.copyfile(_src, _dst)
            except Exception as _e:
                logger.warning(f"Gagal menyalin {_fname} ke /tmp: {_e}")


def load_authorized_admins() -> dict:
    """Memuat data Superadmin, Admin, nomor HP, dan PIN dinamis dari file JSON."""
    default_data = {
        "superadmin_ids": list(SUPERADMIN_TELEGRAM_IDS),
        "admins": {},
        "current_pin": ADMIN_PIN,
        "whitelist_ids": list(set(ADMIN_TELEGRAM_IDS + SUPERADMIN_TELEGRAM_IDS)),
        "whitelist_phones": list(ADMIN_PHONE_NUMBERS),
        "authenticated_sessions": {},
        "logged_out_ids": []
    }
    if not os.path.exists(AUTH_ADMINS_FILE):
        save_authorized_admins(default_data)
        return default_data

    try:
        with open(AUTH_ADMINS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)

            # Pastikan superadmin_ids
            sa_ids = set(data.get("superadmin_ids", []))
            for said in SUPERADMIN_TELEGRAM_IDS:
                sa_ids.add(said)
            data["superadmin_ids"] = list(sa_ids)

            # Pastikan whitelist_ids
            wl_ids = set(data.get("whitelist_ids", []))
            for aid in ADMIN_TELEGRAM_IDS + list(sa_ids):
                wl_ids.add(aid)
            data["whitelist_ids"] = list(wl_ids)

            if "admins" not in data:
                data["admins"] = {}

            # Pastikan superadmin tercatat di data['admins']
            for said in sa_ids:
                s_key = str(said)
                if s_key not in data["admins"]:
                    data["admins"][s_key] = {
                        "name": "Superadmin (Owner)",
                        "role": "superadmin",
                        "added_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "added_by": "System"
                    }
                else:
                    data["admins"][s_key]["role"] = "superadmin"

            if "current_pin" not in data or not data["current_pin"]:
                data["current_pin"] = ADMIN_PIN

            if "whitelist_phones" not in data:
                data["whitelist_phones"] = list(ADMIN_PHONE_NUMBERS)

            if "authenticated_sessions" not in data:
                data["authenticated_sessions"] = {}
            if "logged_out_ids" not in data:
                data["logged_out_ids"] = []

            return data
    except Exception as e:
        logger.error(f"Gagal membaca file {AUTH_ADMINS_FILE}: {e}")
        return default_data


def save_authorized_admins(data: dict):
    """Menyimpan konfigurasi admin dan role ke file JSON."""
    try:
        with open(AUTH_ADMINS_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
    except Exception as e:
        logger.error(f"Gagal menulis ke {AUTH_ADMINS_FILE}: {e}")


def get_current_pin() -> str:
    """Mengambil PIN login aktif saat ini (bisa diubah oleh Superadmin secara runtime)."""
    data = load_authorized_admins()
    return str(data.get("current_pin", ADMIN_PIN)).strip()


def set_current_pin(new_pin: str, changed_by: str = "Superadmin") -> bool:
    """Mengubah PIN masuk gudang secara runtime oleh Superadmin."""
    clean_pin = re.sub(r"\s+", "", str(new_pin)).strip()
    if not clean_pin or len(clean_pin) < 4:
        return False
    data = load_authorized_admins()
    data["current_pin"] = clean_pin
    save_authorized_admins(data)
    logger.info(f"PIN gudang berhasil diubah menjadi '{clean_pin}' oleh {changed_by}.")
    return True


def is_superadmin(user_id: int) -> bool:
    """Mengecek apakah user adalah Superadmin (Owner)."""
    if not user_id:
        return False
    if SUPERADMIN_TELEGRAM_IDS and user_id in SUPERADMIN_TELEGRAM_IDS:
        return True
    data = load_authorized_admins()
    if user_id in data.get("superadmin_ids", []):
        return True
    str_uid = str(user_id)
    if data.get("admins", {}).get(str_uid, {}).get("role") == "superadmin":
        return True
    return False


def get_user_role(user_id: int) -> str:
    """Mendapatkan role pengguna: 'superadmin', 'admin', atau 'guest'."""
    if is_superadmin(user_id):
        return "superadmin"
    if is_user_authorized(user_id):
        return "admin"
    return "guest"


def is_user_authorized(user_id: int) -> bool:
    """
    Memeriksa apakah user_id memiliki otorisasi admin / superadmin:
    1. Jika user sengaja mengetik /logout, harus login PIN dulu.
    2. Jika user_id terdaftar di whitelist_ids atau superadmin_ids.
    3. Atau jika user_id ada di authenticated_sessions (sudah login PIN).
    """
    if not user_id:
        return False
    data = load_authorized_admins()
    str_uid = str(user_id)

    if user_id in data.get("logged_out_ids", []):
        return str_uid in data.get("authenticated_sessions", {})

    if is_superadmin(user_id):
        return True

    if user_id in data.get("whitelist_ids", []):
        return True

    if str_uid in data.get("authenticated_sessions", {}):
        return True

    return False


def verify_and_login_pin(user_id: int, user_name: str, input_text: str) -> bool:
    """
    Mengecek apakah teks yang dikirim adalah PIN yang benar.
    Mendukung format: '1717', '/login 1717', '/pin 1717', 'pin=1717', 'pin: 1717'.
    """
    clean_text = input_text.strip().lower()
    for prefix in ["/login", "/pin", "pin=", "pin:"]:
        if clean_text.startswith(prefix):
            clean_text = clean_text[len(prefix):].strip()
            break

    active_pin = get_current_pin().lower()
    if clean_text == active_pin:
        data = load_authorized_admins()
        str_uid = str(user_id)
        if "authenticated_sessions" not in data:
            data["authenticated_sessions"] = {}
        data["authenticated_sessions"][str_uid] = {
            "name": user_name,
            "login_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        if str_uid not in data.get("admins", {}):
            data["admins"][str_uid] = {
                "name": user_name,
                "role": "admin",
                "added_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "added_by": "PIN Login"
            }
        if user_id not in data.get("whitelist_ids", []):
            data["whitelist_ids"].append(user_id)
        if user_id in data.get("logged_out_ids", []):
            data["logged_out_ids"].remove(user_id)
        save_authorized_admins(data)
        logger.info(f"Otorisasi Berhasil: {user_name} (ID: {user_id}) berhasil login dengan PIN.")
        return True
    return False


def verify_and_login_phone(user_id: int, user_name: str, phone_number: str) -> bool:
    """Memeriksa apakah nomor telepon yang dikirim cocok dengan whitelist nomor HP admin."""
    clean_phone = re.sub(r"\D", "", phone_number)
    data = load_authorized_admins()
    whitelist_phones = data.get("whitelist_phones", [])
    for wp in whitelist_phones:
        if clean_phone.endswith(wp) or wp.endswith(clean_phone):
            str_uid = str(user_id)
            if "authenticated_sessions" not in data:
                data["authenticated_sessions"] = {}
            data["authenticated_sessions"][str_uid] = {
                "name": user_name,
                "phone": clean_phone,
                "login_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }
            if str_uid not in data.get("admins", {}):
                data["admins"][str_uid] = {
                    "name": user_name,
                    "role": "admin",
                    "added_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "added_by": f"Phone ({clean_phone})"
                }
            if user_id not in data.get("whitelist_ids", []):
                data["whitelist_ids"].append(user_id)
            if user_id in data.get("logged_out_ids", []):
                data["logged_out_ids"].remove(user_id)
            save_authorized_admins(data)
            logger.info(f"Otorisasi Berhasil: {user_name} (ID: {user_id}, No: {clean_phone}) login via Phone.")
            return True
    return False


def logout_admin_session(user_id: int):
    """Mengunci akses admin (logout) sehingga memerlukan input PIN untuk masuk kembali."""
    data = load_authorized_admins()
    str_uid = str(user_id)
    if str_uid in data.get("authenticated_sessions", {}):
        del data["authenticated_sessions"][str_uid]
    if user_id not in data.get("logged_out_ids", []):
        data["logged_out_ids"].append(user_id)
    save_authorized_admins(data)


def add_admin_member(target_id: int, name: str = "", role: str = "admin", added_by: str = "Superadmin") -> bool:
    """Menambahkan staf admin baru dengan nama dan role."""
    data = load_authorized_admins()
    str_id = str(target_id)
    if target_id not in data["whitelist_ids"]:
        data["whitelist_ids"].append(target_id)
    data["admins"][str_id] = {
        "name": name.strip() or f"Admin-{target_id}",
        "role": role,
        "added_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "added_by": added_by
    }
    if target_id in data.get("logged_out_ids", []):
        data["logged_out_ids"].remove(target_id)
    save_authorized_admins(data)
    logger.info(f"Admin baru ditambahkan: {name} (ID: {target_id}) role: {role} oleh {added_by}")
    return True


def remove_admin_member(target_id: int) -> Tuple[bool, str]:
    """Menghapus hak akses admin. Superadmin tidak dapat dihapus."""
    if is_superadmin(target_id):
        return False, "Tidak dapat mencabut hak akses Superadmin (Owner)!"
    data = load_authorized_admins()
    str_id = str(target_id)
    removed_any = False
    if target_id in data.get("whitelist_ids", []):
        data["whitelist_ids"].remove(target_id)
        removed_any = True
    if str_id in data.get("admins", {}):
        del data["admins"][str_id]
        removed_any = True
    if str_id in data.get("authenticated_sessions", {}):
        del data["authenticated_sessions"][str_id]
        removed_any = True
    if target_id not in data.get("logged_out_ids", []):
        data["logged_out_ids"].append(target_id)
    save_authorized_admins(data)
    if removed_any:
        return True, f"Hak akses admin untuk ID {target_id} berhasil dicabut!"
    return False, f"ID {target_id} tidak ditemukan dalam daftar admin."


def reset_all_admin_sessions(except_superadmin: bool = True) -> int:
    """Mereset seluruh sesi login admin lain sehingga harus memasukkan PIN baru."""
    data = load_authorized_admins()
    count = 0
    sessions = dict(data.get("authenticated_sessions", {}))
    for str_uid in sessions:
        uid = int(str_uid)
        if except_superadmin and is_superadmin(uid):
            continue
        del data["authenticated_sessions"][str_uid]
        if uid not in data.get("logged_out_ids", []):
            data["logged_out_ids"].append(uid)
        count += 1
    save_authorized_admins(data)
    return count


def check_is_admin(user_id: int, text: str = "") -> bool:
    """Wrapper kompatibilitas untuk memeriksa otorisasi admin."""
    if is_user_authorized(user_id):
        return True
    active_pin = get_current_pin()
    if active_pin and (active_pin.lower() in text.lower() or f"pin={active_pin}".lower() in text.lower()):
        return True
    return False


# Helper Manajemen Grup Aktif untuk Broadcast Otomatis
def normalize_warehouse_name(name: str = "") -> str:
    """Menyeragamkan nama gudang/cabang (kosong/'UTAMA'/'MAIN' -> 'PUSAT')."""
    clean = re.sub(r"\s+", " ", (name or "").strip()).upper()
    if not clean or clean in ("UTAMA", "MAIN", "PRIMARY", "GUDANG UTAMA", "GUDANG PUSAT"):
        return "PUSAT"
    return clean


def save_active_group(chat_id: int, title: str = ""):
    """Menyimpan ID grup Telegram aktif agar bisa menerima briefing pagi, rekap sore, dan info restok."""
    try:
        groups = {}
        if os.path.exists(ACTIVE_GROUPS_FILE):
            with open(ACTIVE_GROUPS_FILE, "r", encoding="utf-8") as f:
                groups = json.load(f)

        chat_key = str(chat_id)
        if chat_key not in groups:
            groups[chat_key] = {
                "chat_id": chat_id,
                "title": title or "Grup Gudang",
                "warehouse": "PUSAT",
                "registered_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }
            with open(ACTIVE_GROUPS_FILE, "w", encoding="utf-8") as f:
                json.dump(groups, f, indent=2, ensure_ascii=False)
            logger.info(f"Grup baru terdaftar untuk broadcast: {title} ({chat_id})")
    except Exception as e:
        logger.warning(f"Gagal menyimpan active group: {e}")


def get_group_warehouse(chat_id: Optional[int]) -> str:
    """Mengambil nama gudang/cabang yang terhubung ke grup Telegram (default 'PUSAT')."""
    if not chat_id:
        return "PUSAT"
    try:
        if os.path.exists(ACTIVE_GROUPS_FILE):
            with open(ACTIVE_GROUPS_FILE, "r", encoding="utf-8") as f:
                groups = json.load(f)
            entry = groups.get(str(chat_id), {})
            return normalize_warehouse_name(entry.get("warehouse", "PUSAT"))
    except Exception:
        pass
    return "PUSAT"


def set_group_warehouse(chat_id: int, warehouse_name: str, title: str = "") -> str:
    """Menghubungkan grup Telegram tertentu ke gudang/cabang tertentu."""
    wh = normalize_warehouse_name(warehouse_name)
    try:
        groups = {}
        if os.path.exists(ACTIVE_GROUPS_FILE):
            with open(ACTIVE_GROUPS_FILE, "r", encoding="utf-8") as f:
                groups = json.load(f)
        chat_key = str(chat_id)
        if chat_key not in groups:
            groups[chat_key] = {
                "chat_id": chat_id,
                "title": title or f"Grup {chat_id}",
                "registered_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }
        groups[chat_key]["warehouse"] = wh
        with open(ACTIVE_GROUPS_FILE, "w", encoding="utf-8") as f:
            json.dump(groups, f, indent=2, ensure_ascii=False)
    except Exception as e:
        logger.warning(f"Gagal set gudang grup {chat_id}: {e}")
    return wh


def get_active_group_ids() -> List[int]:
    """Mengambil seluruh chat_id grup yang terdaftar."""
    try:
        if os.path.exists(ACTIVE_GROUPS_FILE):
            with open(ACTIVE_GROUPS_FILE, "r", encoding="utf-8") as f:
                groups = json.load(f)
                return [item["chat_id"] for item in groups.values()]
    except Exception as e:
        logger.warning(f"Gagal membaca active groups: {e}")
    return []


app = Flask(
    __name__,
    template_folder=os.path.join(BASE_DIR, "templates"),
    static_folder=os.path.join(BASE_DIR, "static")
)


# =============================================================================
# 2. HELPER: REGEX EKSTRAKSI KUANTITAS (QTY) & SATUAN KEMASAN
# =============================================================================
BOX_PCS_BY_SKU: Dict[str, int] = {
    "MHPD 024": 5,   # ARJUNA: 1 box = 5 pcs
    "MHPD 025": 5,   # GARAGA: 1 box = 5 pcs
    "MHPD 022": 10,  # G-MAX: 1 box = 10 pcs
    "MHPD 023": 10,  # V-MAX: 1 box = 10 pcs
    "MHPD 027": 10,  # G-MAX SACHET: 1 box = 10 pcs
    "MHPD 028": 10,  # V-MAX SACHET: 1 box = 10 pcs
}


def get_box_pcs_for_product(kode_sku: str = "", text: str = "") -> int:
    """Mengembalikan jumlah pcs per 1 box berdasarkan kode SKU atau nama produk."""
    clean_sku = (kode_sku or "").strip().upper()
    if clean_sku in BOX_PCS_BY_SKU:
        return BOX_PCS_BY_SKU[clean_sku]
    txt = (text or "").lower()
    if re.search(r'\b(garaga|arjuna)\b', txt):
        return 5
    if re.search(r'\b(g-?max|v-?max)\b', txt):
        return 10
    return 10


def extract_qty_from_text(text: str, kode_sku: str = "") -> int:
    """
    Mengekstrak kuantitas (QTY) dari teks pesan seller dengan cerdas dan
    mengonversi satuan kemasan grosir ke PCS secara otomatis:
    - 1 Lusin = 12 pcs
    - 1 Kodi = 20 pcs
    - 1 Dus / Karton = 24 pcs
    - 1 Box / Kotak GARAGA (MHPD 025) = 5 pcs
    - 1 Box / Kotak ARJUNA (MHPD 024) = 5 pcs
    - 1 Box / Kotak G-MAX (MHPD 022 / MHPD 027) = 10 pcs
    - 1 Box / Kotak V-MAX (MHPD 023 / MHPD 028) = 10 pcs
    - 1 Box umum lainnya = 10 pcs
    """
    if not text:
        return 1

    clean_text = text.lower().strip()

    # 1. Cek satuan kemasan Lusin (x 12)
    match_lusin = re.search(r'(\d+)\s*lusin\b', clean_text)
    if match_lusin:
        return max(1, int(match_lusin.group(1)) * 12)

    # 2. Cek satuan kemasan Kodi (x 20)
    match_kodi = re.search(r'(\d+)\s*kodi\b', clean_text)
    if match_kodi:
        return max(1, int(match_kodi.group(1)) * 20)

    # 3. Cek satuan Dus / Karton (x 24)
    match_dus = re.search(r'(\d+)\s*(?:dus|karton)\b', clean_text)
    if match_dus:
        return max(1, int(match_dus.group(1)) * 24)

    # 4. Cek satuan Box / Kotak (Garaga & Arjuna = 5 pcs/box; G-MAX & V-MAX = 10 pcs/box)
    match_box = re.search(r'(\d+)\s*(?:box|kotak)\b', clean_text)
    if match_box:
        box_count = int(match_box.group(1))
        pcs_per_box = get_box_pcs_for_product(kode_sku=kode_sku, text=clean_text)
        return max(1, box_count * pcs_per_box)

    # 5. Angka yang diikuti satuan kuantitas standar (abaikan deskripsi produk 'isi N sachet' bila ada satuan lain)
    text_no_isi = re.sub(
        r'\bisi\s+\d+\s*(?:sachet|saset|pcs|pc|kapsul|tablet|butir)\b',
        ' ',
        clean_text,
        flags=re.IGNORECASE
    )
    unit_pattern = (
        r'(?:^|\s|[x*])(\d+)\s*'
        r'(?:pcs|pc|buah|biji|item|pack|paket|btl|botol|sachet|saset|sak|lembar|pasang)\b'
    )
    match_unit = re.search(unit_pattern, text_no_isi, re.IGNORECASE)
    if match_unit:
        return max(1, int(match_unit.group(1)))
    match_unit_orig = re.search(unit_pattern, clean_text, re.IGNORECASE)
    if match_unit_orig:
        return max(1, int(match_unit_orig.group(1)))

    # 6. Angka setelah keyword jumlah / perkalian (batasi < 500 agar harga/resi tidak terbaca sebagai qty)
    keyword_pattern = r'(?:qty|jumlah|total|ambil|x|\*)\s*[:=]?\s*(\d+)\b'
    match_keyword = re.search(keyword_pattern, clean_text, re.IGNORECASE)
    if match_keyword:
        val = int(match_keyword.group(1))
        if 1 <= val < 500:
            return val

    # 7. Angka murni di akhir kalimat (abaikan nominal harga/kode >= 500 seperti 112000)
    end_pattern = r'\b(\d+)\s*$'
    match_end = re.search(end_pattern, clean_text)
    if match_end:
        val = int(match_end.group(1))
        if 1 <= val < 500:
            return val

    # 8. Angka yang TIDAK diikuti satuan ukuran fisik (ml, l, g, gr, kg, oz, cm, m) dan < 500
    candidates = re.findall(
        r'\b(\d+)\b(?!\s*(?:ml|l|liter|g|gr|gram|kg|oz|mm|cm|m)\b)',
        clean_text,
        re.IGNORECASE
    )
    for c_str in reversed(candidates):
        val = int(c_str)
        if 1 <= val < 500:
            return val

    return 1


def extract_no_resi_from_text(text: str) -> Optional[str]:
    """
    Mengekstrak nomor resi kurir dari teks pesan atau hasil bacaan dokumen.
    Mendukung format Anteraja, Shopee Xpress (SPX), J&T Express, SiCepat, JNE, dsb.
    """
    if not text:
        return None

    pattern_label = r'(?i)(?:no\.?\s*resi|nomor\s*resi|resi|awb|tracking\s*no\.?|no\.?\s*pesanan)\s*[:#\s]*([A-Za-z0-9_-]{8,24})'
    m_label = re.search(pattern_label, text)
    if m_label:
        return m_label.group(1).strip()

    m_spx = re.search(r'\b(SPX[A-Za-z0-9]{8,18})\b', text, re.IGNORECASE)
    if m_spx:
        return m_spx.group(1).strip()

    m_jnt = re.search(r'\b(J[PX]\d{9,14})\b', text, re.IGNORECASE)
    if m_jnt:
        return m_jnt.group(1).strip()

    m_num = re.search(r'\b(1\d{11,15})\b', text)
    if m_num:
        return m_num.group(1).strip()

    m_sicepat = re.search(r'\b(00\d{10,14})\b', text)
    if m_sicepat:
        return m_sicepat.group(1).strip()

    return None


def detect_shipping_service(text: str, default: str = "REGULER") -> Tuple[str, str]:
    """
    Mendeteksi klasifikasi jenis layanan pengiriman (INSTANT, SAMEDAY, NEXT DAY, KARGO, HEMAT, REGULER)
    dan nama kurir dari teks orderan atau label resi.
    Mengembalikan tuple: (layanan, kurir).
    """
    if not text:
        return default, ""

    txt = text.lower()

    # 1. Deteksi Kurir / Ekspedisi
    kurir = ""
    if re.search(r'\b(gosend|go-send|gojek)\b', txt):
        kurir = "GoSend"
    elif re.search(r'\b(grabexpress|grab-express|grab)\b', txt):
        kurir = "GrabExpress"
    elif re.search(r'\b(spx[a-z0-9]*|shopee\s*xpress|shopee\s*express)\b', txt):
        kurir = "SPX Express"
    elif re.search(r'\b(j&t|jnt|jet\s*express|j[px]\d{8,})\b', txt):
        kurir = "J&T Express"
    elif re.search(r'\b(sicepat|si\s*cepat)\b', txt):
        kurir = "SiCepat"
    elif re.search(r'\b(jne)\b', txt):
        kurir = "JNE"
    elif re.search(r'\b(anteraja|anter\s*aja)\b', txt):
        kurir = "Anteraja"
    elif re.search(r'\b(paxel)\b', txt):
        kurir = "Paxel"
    elif re.search(r'\b(lalamove)\b', txt):
        kurir = "Lalamove"
    elif re.search(r'\b(maxim)\b', txt):
        kurir = "Maxim"
    elif re.search(r'\b(ninja\s*xpress|ninjaxpress|ninja)\b', txt):
        kurir = "Ninja Xpress"
    elif re.search(r'\b(lion\s*parcel|lion)\b', txt):
        kurir = "Lion Parcel"
    elif re.search(r'\b(pos\s*indonesia|pos\s*kilat|kantor\s*pos)\b', txt):
        kurir = "Pos Indonesia"
    elif re.search(r'\b(wahana)\b', txt):
        kurir = "Wahana"

    # 2. Deteksi Layanan Pengiriman (Urutan prioritas: SAMEDAY -> INSTANT -> NEXT DAY -> KARGO -> HEMAT -> REGULER)
    if re.search(r'\b(sameday|same\s*day|same-day|paxel\s*sameday)\b', txt):
        return "SAMEDAY", kurir or "Sameday Courier"

    if re.search(r'\b(instant|instan|gosend|grabexpress|grab-express|lalamove|maxim|borzo)\b', txt):
        return "INSTANT", kurir or ("GoSend" if "gosend" in txt else "Instant Courier")

    if re.search(r'\b(next\s*day|nextday|yes|ons|best|esok\s*sampai)\b', txt):
        return "NEXT DAY", kurir or "Next Day"

    if re.search(r'\b(kargo|cargo|jtr|trucking|gokil|sentral\s*cargo|dakota|indah\s*cargo)\b', txt):
        return "KARGO", kurir or "Kargo"

    if re.search(r'\b(hemat|economy|ekonomi|halu|eco)\b', txt):
        return "HEMAT", kurir or "Hemat"

    if re.search(r'\b(reguler|regular|reg|standar|standard|ez|siuntung)\b', txt):
        return "REGULER", kurir or "Reguler"

    return default, kurir


def format_shipping_badge(layanan: str, kurir: str = "") -> str:
    """Mengembalikan badge visual dan peringatan prioritas penanganan paket gudang."""
    layanan_clean = (layanan or "REGULER").upper().strip()
    kurir_suffix = f" ({kurir})" if kurir and kurir.upper() not in layanan_clean else ""

    if layanan_clean == "INSTANT":
        return (
            f"🚨 <b>PRIORITAS PENGIRIMAN: INSTANT ⚡{kurir_suffix}</b>\n"
            f"⚠️ <i>Driver kurir segera tiba / pickup! Harap langsung dipacking prioritas utama.</i>\n"
        )
    elif layanan_clean == "SAMEDAY":
        return (
            f"🕒 <b>PRIORITAS PENGIRIMAN: SAMEDAY ⚡{kurir_suffix}</b>\n"
            f"⚠️ <i>Paket harus selesai dipacking & pickup hari ini.</i>\n"
        )
    elif layanan_clean == "NEXT DAY":
        return f"🚀 <b>PRIORITAS PENGIRIMAN: NEXT DAY (ESOK SAMPAI){kurir_suffix}</b>\n"
    elif layanan_clean == "KARGO":
        return f"🚛 <b>Layanan Pengiriman: KARGO / TRUCKING{kurir_suffix}</b>\n"
    elif layanan_clean == "HEMAT":
        return f"🏷️ <b>Layanan Pengiriman: HEMAT / EKONOMI{kurir_suffix}</b>\n"
    else:
        return f"🚚 <b>Layanan Pengiriman: REGULER{kurir_suffix}</b>\n"


def parse_shipping_service_from_keterangan(ket: str) -> str:
    """Mengekstrak jenis layanan pengiriman dari teks keterangan mutasi."""
    if not ket:
        return "REGULER"
    m = re.search(r'\[(INSTANT|SAMEDAY|NEXT DAY|KARGO|HEMAT|REGULER)\]', ket, re.IGNORECASE)
    if m:
        return m.group(1).upper()
    layanan, _ = detect_shipping_service(ket, default="REGULER")
    return layanan


def normalize_courier_label(
    kurir: str = "",
    no_resi: str = "",
    layanan: str = "",
    ket: str = ""
) -> str:
    """Menyeragamkan nama ekspedisi/kurir (misal 'SPX' dan 'SPX Express') serta mendeteksi dari pola resi."""
    raw = (kurir or "").strip()
    low = raw.lower()
    resi_low = (no_resi or "").strip().lower()
    ket_low = (ket or "").strip().lower()

    generic_names = {"", "hemat", "reguler", "regular", "sameday courier", "instant courier", "next day", "kargo"}
    combined_hint = " ".join(p for p in ([low] if low not in generic_names else []) + [ket_low, resi_low]).strip()

    if any(k in combined_hint for k in ["spx", "shopee xpress", "shopee express"]):
        return "SPX Express"
    if "gosend" in combined_hint or "go-send" in combined_hint or "gojek" in combined_hint:
        return "GoSend"
    if "grabexpress" in combined_hint or "grab-express" in combined_hint or re.search(r'\bgrab\b', combined_hint):
        return "GrabExpress"
    if "j&t" in combined_hint or "jnt" in combined_hint or "jet express" in combined_hint or re.match(r'^j[pnytx]\d{8,}', resi_low):
        return "J&T Express"
    if re.search(r'\bsicepat\b|\bsi\s*cepat\b', combined_hint) or resi_low.startswith(("socag", "00")):
        return "SiCepat"
    if re.search(r'\bjne\b', combined_hint) or resi_low.startswith(("jne", "tljr")):
        return "JNE"
    if "anteraja" in combined_hint or "anter aja" in combined_hint or resi_low.startswith("1000"):
        return "Anteraja"
    if "paxel" in combined_hint:
        return "Paxel"
    if "lalamove" in combined_hint:
        return "Lalamove"
    if "maxim" in combined_hint:
        return "Maxim"
    if "ninja" in combined_hint:
        return "Ninja Xpress"
    if "lion" in combined_hint:
        return "Lion Parcel"
    if re.search(r'\bpos\b|pos\s*indonesia|pos\s*kilat', combined_hint):
        return "Pos Indonesia"
    if "wahana" in combined_hint:
        return "Wahana"

    if raw and low not in generic_names:
        return raw

    lay_up = (layanan or "").upper().strip()
    if lay_up in ("INSTANT", "SAMEDAY"):
        return f"Kurir {lay_up.title()} (Shopee/Lainnya)"
    if lay_up in ("HEMAT", "REGULER", "NEXT DAY", "KARGO"):
        return "Shopee / Ekspedisi Lainnya"
    return "Ekspedisi Lainnya"


def extract_batas_kirim_from_text(text: str) -> str:
    """Mengekstrak tanggal Batas Kirim / Ship By dari teks resi ke format YYYY-MM-DD."""
    if not text:
        return ""
    patterns = [
        r'(?:batas\s*kirim|kirim\s*sebelum|ship\s*by|pick\s*up\s*sebelum)\s*[:\-]?\s*(\d{2})[-/](\d{2})[-/](\d{4})',
        r'(?:batas\s*kirim|kirim\s*sebelum|ship\s*by|pick\s*up\s*sebelum)\s*[:\-]?\s*(\d{4})[-/](\d{2})[-/](\d{2})',
    ]
    for idx, pat in enumerate(patterns):
        m = re.search(pat, text, flags=re.IGNORECASE)
        if m:
            if idx == 0:
                dd, mm_val, yyyy = m.groups()
            else:
                yyyy, mm_val, dd = m.groups()
            try:
                dt = datetime(int(yyyy), int(mm_val), int(dd))
                return dt.strftime("%Y-%m-%d")
            except ValueError:
                pass
    return ""


# =============================================================================
# 3. HELPER: TELEGRAM BOT API INTERACTION
# =============================================================================
class TelegramClient:
    """Kelas pembungkus untuk memanggil Telegram Bot API dengan Persistent Session & Connection Pooling."""

    def __init__(self, token: str):
        self.token = token
        self.api_url = f"https://api.telegram.org/bot{token}"
        self.session = requests.Session()
        adapter = requests.adapters.HTTPAdapter(
            pool_connections=25,
            pool_maxsize=25,
            max_retries=1
        )
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

    def _send_message_raw(
        self,
        chat_id: int,
        text: str,
        reply_to_message_id: Optional[int] = None,
        parse_mode: Optional[str] = None,
        reply_markup: Optional[dict] = None
    ) -> Optional[dict]:
        """Mengirim pesan teks ke Telegram dan mengembalikan payload respons JSON."""
        if not self.token:
            logger.error("Telegram token belum dikonfigurasi.")
            return None

        endpoint = f"{self.api_url}/sendMessage"
        payload: Dict[str, Any] = {
            "chat_id": chat_id,
            "text": text,
        }
        if reply_to_message_id:
            payload["reply_to_message_id"] = reply_to_message_id
        if parse_mode:
            payload["parse_mode"] = parse_mode
        if reply_markup:
            payload["reply_markup"] = reply_markup

        for attempt in range(1, 4):
            try:
                response = self.session.post(endpoint, json=payload, timeout=15)
                data = response.json()
                if not data.get("ok"):
                    logger.error(f"Telegram API gagal mengirim pesan: {data}")
                    return None
                return data
            except requests.RequestException as e:
                logger.warning(f"Telegram sendMessage attempt {attempt} error: {e}")
                time.sleep(1.0)

        return None

    def send_message(
        self,
        chat_id: int,
        text: str,
        reply_to_message_id: Optional[int] = None,
        parse_mode: Optional[str] = None,
        reply_markup: Optional[dict] = None
    ) -> bool:
        """Mengirim pesan teks ke chat atau grup Telegram."""
        return self._send_message_raw(
            chat_id,
            text,
            reply_to_message_id=reply_to_message_id,
            parse_mode=parse_mode,
            reply_markup=reply_markup
        ) is not None

    def send_message_returning_id(
        self,
        chat_id: int,
        text: str,
        reply_to_message_id: Optional[int] = None,
        parse_mode: Optional[str] = None,
        reply_markup: Optional[dict] = None
    ) -> Optional[int]:
        """Mengirim pesan Telegram dan mengembalikan message_id balasan agar dapat diupdate statusnya."""
        res = self._send_message_raw(
            chat_id,
            text,
            reply_to_message_id=reply_to_message_id,
            parse_mode=parse_mode,
            reply_markup=reply_markup
        )
        if res and isinstance(res.get("result"), dict):
            return res["result"].get("message_id")
        return None

    def send_message_with_keyboard(
        self,
        chat_id: int,
        text: str,
        reply_markup: dict,
        parse_mode: Optional[str] = "HTML"
    ) -> bool:
        """Mengirim pesan dengan Inline Keyboard (Tombol Interaktif) ke chat Telegram."""
        if not self.token:
            return False

        endpoint = f"{self.api_url}/sendMessage"
        payload = {
            "chat_id": chat_id,
            "text": text,
            "reply_markup": reply_markup
        }
        if parse_mode:
            payload["parse_mode"] = parse_mode

        for attempt in range(1, 4):
            try:
                response = self.session.post(endpoint, json=payload, timeout=15)
                data = response.json()
                if not data.get("ok"):
                    logger.error(f"Telegram send_message_with_keyboard error: {data}")
                    return False
                return True
            except Exception as e:
                logger.warning(f"Telegram send_message_with_keyboard attempt {attempt} error: {e}")
                time.sleep(1.0)
        return False

    def answer_callback_query(self, callback_query_id: str, text: Optional[str] = None, show_alert: bool = False) -> bool:
        """Menjawab event klik tombol callback dari pengguna dengan respons instan."""
        if not self.token:
            return False
        endpoint = f"{self.api_url}/answerCallbackQuery"
        payload = {"callback_query_id": callback_query_id}
        if text:
            payload["text"] = text
        if show_alert:
            payload["show_alert"] = True
        try:
            self.session.post(endpoint, json=payload, timeout=6)
            return True
        except Exception as e:
            logger.warning(f"Error answerCallbackQuery: {e}")
            return False

    def edit_message_text(
        self,
        chat_id: int,
        message_id: int,
        text: str,
        reply_markup: Optional[dict] = None,
        parse_mode: Optional[str] = "HTML"
    ) -> bool:
        """Mengubah teks & tombol pada pesan yang sudah ada (Smooth In-Place Telegram UI)."""
        if not self.token:
            return False
        endpoint = f"{self.api_url}/editMessageText"
        payload = {
            "chat_id": chat_id,
            "message_id": message_id,
            "text": text,
        }
        if reply_markup:
            payload["reply_markup"] = reply_markup
        if parse_mode:
            payload["parse_mode"] = parse_mode

        for attempt in range(1, 4):
            try:
                resp = self.session.post(endpoint, json=payload, timeout=15)
                data = resp.json()
                if not data.get("ok"):
                    if "message is not modified" in str(data):
                        return True
                    logger.warning(f"Telegram editMessageText error: {data}")
                    return False
                return True
            except Exception as e:
                logger.warning(f"editMessageText attempt {attempt} error: {e}")
                time.sleep(0.8)
        return False

    def edit_message_reply_markup(
        self,
        chat_id: int,
        message_id: int,
        reply_markup: Optional[dict] = None
    ) -> bool:
        """Memperbarui tombol inline (seperti status centang cetak) tanpa mengubah teks HTML asli."""
        if not self.token or not chat_id or not message_id:
            return False
        endpoint = f"{self.api_url}/editMessageReplyMarkup"
        payload: Dict[str, Any] = {
            "chat_id": chat_id,
            "message_id": message_id,
        }
        if reply_markup is not None:
            payload["reply_markup"] = reply_markup
        try:
            resp = self.session.post(endpoint, json=payload, timeout=10)
            data = resp.json()
            if not data.get("ok"):
                if "message is not modified" in str(data):
                    return True
                logger.debug(f"Telegram editMessageReplyMarkup info: {data}")
                return False
            return True
        except Exception as e:
            logger.debug(f"editMessageReplyMarkup error: {e}")
            return False

    def set_message_reaction(
        self,
        chat_id: int,
        message_id: int,
        emoji: Optional[str] = "👍"
    ) -> bool:
        """Memberi atau menghapus reaction emoji pada pesan asli resi di grup (best-effort)."""
        if not self.token or not chat_id or not message_id:
            return False
        endpoint = f"{self.api_url}/setMessageReaction"
        reaction_list = [{"type": "emoji", "emoji": emoji}] if emoji else []
        payload = {
            "chat_id": chat_id,
            "message_id": message_id,
            "reaction": reaction_list
        }
        try:
            resp = self.session.post(endpoint, json=payload, timeout=8)
            data = resp.json()
            if not data.get("ok"):
                logger.warning(f"Telegram setMessageReaction gagal (pastikan bot adalah Admin di grup): {data}")
                return False
            return True
        except Exception as e:
            logger.warning(f"setMessageReaction error: {e}")
            return False

    def send_chat_action(self, chat_id: int, action: str = "typing") -> bool:
        """Menampilkan indikator progres native di header chat Telegram ('mengetik...' / 'mengirim dokumen...')."""
        if not self.token or not chat_id:
            return False
        endpoint = f"{self.api_url}/sendChatAction"
        try:
            resp = self.session.post(
                endpoint,
                json={"chat_id": chat_id, "action": action},
                timeout=5
            )
            return bool(resp.json().get("ok"))
        except Exception:
            return False

    def delete_message(self, chat_id: int, message_id: Optional[int]) -> bool:
        """Menghapus pesan sementara (seperti pesan loading) setelah hasil akhir terkirim."""
        if not self.token or not chat_id or not message_id:
            return False
        endpoint = f"{self.api_url}/deleteMessage"
        try:
            resp = self.session.post(
                endpoint,
                json={"chat_id": chat_id, "message_id": int(message_id)},
                timeout=8
            )
            return bool(resp.json().get("ok"))
        except Exception:
            return False

    def send_or_edit_message(
        self,
        chat_id: int,
        text: str,
        reply_to_message_id: Optional[int] = None,
        loading_msg_id: Optional[int] = None,
        parse_mode: Optional[str] = "HTML",
        reply_markup: Optional[dict] = None
    ) -> Optional[int]:
        """Mengubah pesan loading in-place menjadi hasil akhir, atau mengirim pesan baru bila gagal."""
        if loading_msg_id:
            ok = self.edit_message_text(
                chat_id,
                int(loading_msg_id),
                text,
                reply_markup=reply_markup,
                parse_mode=parse_mode
            )
            if ok:
                return int(loading_msg_id)
        return self.send_message_returning_id(
            chat_id,
            text,
            reply_to_message_id=reply_to_message_id,
            parse_mode=parse_mode,
            reply_markup=reply_markup
        )

    def send_document(
        self,
        chat_id: int,
        file_bytes: bytes,
        filename: str,
        caption: Optional[str] = None,
        reply_to_message_id: Optional[int] = None,
        parse_mode: Optional[str] = "HTML",
        mime_type: Optional[str] = None,
        reply_markup: Optional[dict] = None
    ) -> bool:
        """Mengirim dokumen/file (seperti .xlsx atau .pdf) langsung ke chat Telegram."""
        if not self.token:
            return False

        endpoint = f"{self.api_url}/sendDocument"
        data = {"chat_id": chat_id}
        if caption:
            data["caption"] = caption
        if parse_mode:
            data["parse_mode"] = parse_mode
        if reply_to_message_id:
            data["reply_to_message_id"] = reply_to_message_id
        if reply_markup:
            data["reply_markup"] = json.dumps(reply_markup)

        if not mime_type:
            if filename.lower().endswith(".pdf"):
                mime_type = "application/pdf"
            else:
                mime_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

        files = {
            "document": (
                filename,
                io.BytesIO(file_bytes),
                mime_type
            )
        }

        for attempt in range(1, 4):
            try:
                response = self.session.post(endpoint, data=data, files=files, timeout=45)
                res_data = response.json()
                if not res_data.get("ok"):
                    logger.error(f"Telegram sendDocument gagal: {res_data}")
                    return False
                logger.info(f"Berhasil mengirim dokumen '{filename}' ke chat {chat_id}")
                return True
            except Exception as e:
                logger.warning(f"Telegram sendDocument attempt {attempt} error: {e}")
                time.sleep(1.5)

        return False

    def get_file_bytes(self, file_id: str) -> Optional[bytes]:
        """Mengunduh file dari server Telegram berdasarkan file_id."""
        if not self.token:
            return None
        for attempt in range(1, 4):
            try:
                get_file_url = f"{self.api_url}/getFile?file_id={file_id}"
                res = self.session.get(get_file_url, timeout=15).json()
                if not res.get("ok"):
                    logger.error(f"Telegram getFile gagal: {res}")
                    return None
                file_path = res["result"]["file_path"]
                download_url = f"https://api.telegram.org/file/bot{self.token}/{file_path}"
                r = self.session.get(download_url, timeout=30)
                if r.status_code == 200:
                    return r.content
                return None
            except Exception as e:
                logger.warning(f"Telegram get_file_bytes attempt {attempt} error: {e}")
                time.sleep(1.0)
        return None

    def set_webhook(self, webhook_url: str) -> Tuple[bool, dict]:
        """Mendaftarkan URL webhook ke Telegram."""
        if not self.token:
            return False, {"error": "Token Telegram belum dikonfigurasi"}
        endpoint = f"{self.api_url}/setWebhook"
        payload = {
            "url": webhook_url,
            "allowed_updates": ["message", "callback_query"],
            "drop_pending_updates": False
        }
        try:
            resp = self.session.post(endpoint, json=payload, timeout=15)
            data = resp.json()
            return bool(data.get("ok")), data
        except Exception as e:
            return False, {"error": str(e)}

    def get_webhook_info(self) -> dict:
        """Mengambil informasi status webhook Telegram saat ini."""
        if not self.token:
            return {"error": "Token Telegram belum dikonfigurasi"}
        endpoint = f"{self.api_url}/getWebhookInfo"
        try:
            resp = self.session.get(endpoint, timeout=15)
            return resp.json()
        except Exception as e:
            return {"error": str(e)}

    def delete_webhook(self) -> Tuple[bool, dict]:
        """Menghapus webhook Telegram (berguna jika ingin kembali ke mode polling lokal)."""
        if not self.token:
            return False, {"error": "Token Telegram belum dikonfigurasi"}
        endpoint = f"{self.api_url}/deleteWebhook"
        try:
            resp = self.session.post(endpoint, json={}, timeout=15)
            data = resp.json()
            return bool(data.get("ok")), data
        except Exception as e:
            return False, {"error": str(e)}


# Ukuran standar resi cetak thermal: 100mm x 150mm
LABEL_WIDTH_PT = 100.0 * mm
LABEL_HEIGHT_PT = 150.0 * mm
STAMP_FOOTER_HEIGHT_PT = 13.5 * mm


def normalize_filename_for_parsing(file_name: str) -> str:
    """Membersihkan nama file resi agar mudah dibaca AI, regex qty, dan Kamus Alias."""
    if not file_name:
        return ""
    base = re.sub(r"\.(pdf|jpg|jpeg|png|webp)$", "", file_name.strip(), flags=re.IGNORECASE)
    cleaned = re.sub(r"[_\-.+]+", " ", base)
    return re.sub(r"\s+", " ", cleaned).strip()


def find_master_skus_in_text(text: str, master_map: Dict[str, str]) -> List[str]:
    """Menemukan daftar SKU unik yang nama resminya muncul utuh (word-boundary) di dalam teks."""
    if not text or not master_map:
        return []
    low = re.sub(r"\s+", " ", text.lower()).strip()
    candidates = sorted(
        ((sku.strip().upper(), nama.strip().lower()) for sku, nama in master_map.items() if sku and nama and len(nama.strip()) >= 3),
        key=lambda item: len(item[1]),
        reverse=True
    )
    occupied_spans: List[Tuple[int, int]] = []
    matched_skus: List[str] = []
    for sku, nama_low in candidates:
        pattern = r"(?<![a-z0-9])" + re.escape(nama_low).replace(r"\ ", r"[\s\-]+") + r"(?![a-z0-9])"
        for m in re.finditer(pattern, low):
            span = m.span()
            if any(not (span[1] <= s0 or span[0] >= s1) for s0, s1 in occupied_spans):
                continue
            occupied_spans.append(span)
            if sku not in matched_skus:
                matched_skus.append(sku)
            break
    return matched_skus


def resolve_combo_sku_from_context(
    kode_sku: str,
    nama_asli_seller: str,
    fname_clean: str,
    pdf_text: str,
    master_map: Dict[str, str],
    kamus_lookup_fn: Any = None
) -> str:
    """
    Menyelesaikan disambiguasi judul listing marketplace yang menyebut lebih dari 1 produk
    (misal judul Paket Combo 'Extrass & Breast G') dengan memprioritaskan Nama File resi
    dan konfirmasi teks resi ketika hanya satu SKU teridentifikasi jelas pada nama file.
    """
    if not fname_clean or not master_map:
        return kode_sku

    fname_skus = find_master_skus_in_text(fname_clean, master_map)
    if len(fname_skus) != 1 and kamus_lookup_fn:
        k_sku = kamus_lookup_fn(fname_clean)
        if k_sku and not fname_skus:
            fname_skus = [k_sku.strip().upper()]

    if len(fname_skus) != 1:
        return kode_sku

    target_sku = fname_skus[0]
    if target_sku == kode_sku:
        return kode_sku

    # Hanya override bila konteks judul/resi juga memang menyebut produk pada nama file (listing combo/salah pilih AI)
    title_skus = find_master_skus_in_text(nama_asli_seller, master_map)
    pdf_skus = find_master_skus_in_text(pdf_text, master_map)
    if target_sku in title_skus or target_sku in pdf_skus:
        return target_sku
    return kode_sku


def is_non_product_dummy_text(text: str) -> bool:
    """Mendeteksi apakah baris/item merupakan pelengkap non-stok seperti [NOT FOR SALE] atau packing/peking bubblewrap/kardus."""
    if not text:
        return False
    low = text.lower()
    if re.search(r'not\s*for\s*sale|tidak\s*untuk\s*dijual', low):
        return True
    if re.search(
        r'(?:p[ae]cking\s+(?:aman|nyaman|extra|tambahan)|p[ae]king\s+(?:aman|nyaman|extra|tambahan)|'
        r'hadiah\s+(?:p[ae]cking|p[ae]king|tambahan)|bubble\s*wrap|extra\s*bubble|dan\s*kardus)',
        low
    ):
        return True
    return False


def strip_non_product_dummy_lines(text: str) -> Tuple[str, int]:
    """
    Menyaring baris '[ NOT FOR SALE ] = packing aman nyaman bubblewrap dan kardus'
    dari hasil ekstraksi teks PDF agar tidak memicu anomali penjumlahan qty.
    """
    if not text:
        return "", 0

    raw_lines = text.splitlines()
    kept_lines: List[str] = []
    removed_count = 0
    prev_was_dummy = False

    for line in raw_lines:
        stripped = line.strip()
        if not stripped:
            prev_was_dummy = False
            continue

        if is_non_product_dummy_text(stripped):
            # Abaikan baris continuation pendek seperti "dan kardus" tepat setelah dummy line
            if prev_was_dummy and re.fullmatch(r'(?:dan|&)?\s*kardus\s*', stripped, flags=re.IGNORECASE):
                continue
            removed_count += 1
            prev_was_dummy = True
            continue

        if prev_was_dummy and re.fullmatch(r'(?:dan|&)?\s*kardus\s*(?:\d+\s*){0,2}', stripped, flags=re.IGNORECASE):
            prev_was_dummy = False
            continue

        prev_was_dummy = False
        kept_lines.append(line)

    return "\n".join(kept_lines).strip(), removed_count


def extract_pdf_pages_info(pdf_bytes: bytes) -> Tuple[str, int, List[str]]:
    """Mengekstrak teks per halaman dari file PDF resi beserta jumlah halamannya."""
    try:
        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
        page_texts: List[str] = []
        annotated_blocks: List[str] = []
        for idx, page in enumerate(reader.pages, start=1):
            t = (page.extract_text() or "").strip()
            page_texts.append(t)
            if t:
                annotated_blocks.append(f"--- Halaman {idx} ---\n{t}")
        return "\n".join(annotated_blocks).strip(), len(reader.pages), page_texts
    except Exception as e:
        logger.error(f"Gagal mengekstrak teks dari PDF: {e}")
        return "", 1, []


def extract_text_from_pdf_bytes(pdf_bytes: bytes) -> str:
    """Mengekstrak teks dari seluruh halaman file PDF resi."""
    text, _, _ = extract_pdf_pages_info(pdf_bytes)
    return text


def is_pdf_page_meaningful(page: Any, page_idx: int = 0) -> bool:
    """
    Memeriksa apakah halaman PDF berisi konten nyata (bukan halaman kosong dan bukan halaman
    luapan '[NOT FOR SALE] / bubblewrap' saja pada halaman lanjutan).
    """
    try:
        txt = (page.extract_text() or "").strip()
        if page_idx > 0 and txt:
            cleaned, dummy_cnt = strip_non_product_dummy_lines(txt)
            # Jika halaman 2+ hanya berisi luapan baris NOT FOR SALE & tidak ada alamat/label utama
            if dummy_cnt >= 2:
                has_label_markers = any(k in cleaned.lower() for k in ["penerima", "pengirim", "alamat"])
                # Buang baris footer pendek seperti "# Nama Produk SKU Variasi Qty" / "Pesan:" / no resi berulang
                non_header = [
                    ln for ln in cleaned.splitlines()
                    if ln.strip()
                    and not re.match(r'^#\s*nama\s*produk', ln.strip(), re.IGNORECASE)
                    and not re.match(r'^pesan\s*:', ln.strip(), re.IGNORECASE)
                ]
                if not has_label_markers and len(" ".join(non_header)) < 60:
                    return False

        if len(txt) >= 5:
            return True
        if getattr(page, "images", None) and len(page.images) > 0:
            return True
        resources = page.get("/Resources")
        if resources and hasattr(resources, "get") and resources.get("/XObject"):
            return True
        contents = page.get_contents()
        if contents is not None:
            raw_len = len(contents.get_data() or b"")
            if raw_len > 150:
                return True
    except Exception:
        return True
    return False


def detect_best_label_page_index(reader: pypdf.PdfReader, ai_label_page: Optional[int] = None) -> int:
    """
    Memilih 1 indeks halaman (0-based) yang paling tepat sebagai halaman label utama resi
    dari file PDF multi-halaman (1-3 halaman).
    """
    total = len(reader.pages)
    if total <= 1:
        return 0

    valid_indices = [i for i, p in enumerate(reader.pages) if is_pdf_page_meaningful(p, page_idx=i)]
    if not valid_indices:
        return 0
    if len(valid_indices) == 1:
        return valid_indices[0]

    if ai_label_page and 1 <= ai_label_page <= total and (ai_label_page - 1) in valid_indices:
        return ai_label_page - 1

    best_idx = valid_indices[0]
    best_score = -999
    for idx in valid_indices:
        page = reader.pages[idx]
        txt = (page.extract_text() or "").lower()
        score = 0
        if idx == 0:
            score += 3
        for kw in ["resi", "awb", "penerima", "pengirim", "cod", "shopee", "spx", "j&t", "jne", "sicepat", "anteraja", "gosend", "grab", "berat", "weight"]:
            if kw in txt:
                score += 2
        try:
            if getattr(page, "images", None) and len(page.images) > 0:
                score += 4
            resources = page.get("/Resources")
            if resources and hasattr(resources, "get") and resources.get("/XObject"):
                score += 3
        except Exception:
            pass
        if score > best_score:
            best_score = score
            best_idx = idx

    return best_idx


def _sanitize_pdf_text(text: str) -> str:
    """Membersihkan karakter non-Latin-1 (seperti emoji) agar tercetak rapi dengan font standar thermal."""
    if not text:
        return ""
    return text.encode("latin-1", errors="ignore").decode("latin-1").strip()


def _wrap_pdf_lines(text: str, font_name: str, font_size: float, max_width: float, max_lines: int = 2) -> List[str]:
    """Membungkus teks agar pas di dalam lebar label 100mm tanpa terpotong keluar batas."""
    from reportlab.pdfbase import pdfmetrics
    words = _sanitize_pdf_text(text).split()
    if not words:
        return []
    lines: List[str] = []
    current = ""
    for w in words:
        candidate = f"{current} {w}".strip() if current else w
        if pdfmetrics.stringWidth(candidate, font_name, font_size) <= max_width:
            current = candidate
        else:
            if current:
                lines.append(current)
                current = w
            else:
                lines.append(w)
                current = ""
            if len(lines) >= max_lines:
                break
    if current and len(lines) < max_lines:
        lines.append(current)
    elif current and len(lines) == max_lines:
        last = lines[-1]
        while last and pdfmetrics.stringWidth(last + "...", font_name, font_size) > max_width:
            last = last[:-1]
        lines[-1] = last.rstrip() + "..."
    return lines[:max_lines]


def _draw_warehouse_stamp_on_canvas(
    c: Any,
    items_summary: str,
    layanan: str,
    no_resi: str,
    file_name: str,
    page_info: str = ""
):
    """Menggambar stempel identifikasi barang & prioritas di bagian bawah stiker 100x150mm."""
    layanan_clean = _sanitize_pdf_text((layanan or "REGULER").upper()) or "REGULER"
    items_clean = _sanitize_pdf_text(items_summary) or "Lihat Rincian Resi"
    resi_clean = _sanitize_pdf_text(no_resi) or "-"
    fname_clean = _sanitize_pdf_text(normalize_filename_for_parsing(file_name))
    if len(fname_clean) > 28:
        fname_clean = fname_clean[:25] + "..."

    # Background putih solid + garis batas tipis atas agar kontras tajam di printer thermal
    c.setFillColorRGB(1, 1, 1)
    c.rect(0, 0, LABEL_WIDTH_PT, STAMP_FOOTER_HEIGHT_PT, stroke=0, fill=1)
    c.setStrokeColorRGB(0, 0, 0)
    c.setLineWidth(0.8)
    c.line(2 * mm, STAMP_FOOTER_HEIGHT_PT, LABEL_WIDTH_PT - 2 * mm, STAMP_FOOTER_HEIGHT_PT)

    c.setFillColorRGB(0, 0, 0)
    max_text_w = LABEL_WIDTH_PT - 5 * mm
    header_line = f"[{layanan_clean}] {items_clean}"
    wrapped = _wrap_pdf_lines(header_line, "Helvetica-Bold", 7.2, max_text_w, max_lines=2)

    y_pos = STAMP_FOOTER_HEIGHT_PT - 3.6 * mm
    c.setFont("Helvetica-Bold", 7.2)
    for ln in wrapped:
        c.drawString(2.5 * mm, y_pos, ln)
        y_pos -= 3.1 * mm

    meta_parts = [f"Resi: {resi_clean}"]
    if fname_clean:
        meta_parts.append(f"File: {fname_clean}")
    if page_info:
        meta_parts.append(_sanitize_pdf_text(page_info))
    meta_line = " | ".join(meta_parts)
    c.setFont("Helvetica", 5.8)
    meta_wrapped = _wrap_pdf_lines(meta_line, "Helvetica", 5.8, max_text_w, max_lines=1)
    if meta_wrapped:
        c.drawString(2.5 * mm, 2.0 * mm, meta_wrapped[0])


_PHONE_REDACTION_PATTERNS = [
    re.compile(r'(?<!\d)(?:\+?62[\s\-]*8|08)[\d\*\s\-]{7,14}[\d\*](?!\d)'),
    re.compile(r'(?i)(?:no\.?\s*hp|hp|telp|telepon|phone|wa|whatsapp)\s*[:.]?\s*(\+?[\d\*\-\s]{9,17})'),
]


def _mult_pdf_matrix(m1: List[float], m2: List[float]) -> List[float]:
    """Mengalikan 2 matriks transformasi PDF 2D [a, b, c, d, e, f] (row-vector)."""
    a1, b1, c1, d1, e1, f1 = m1
    a2, b2, c2, d2, e2, f2 = m2
    return [
        a1 * a2 + b1 * c2,
        a1 * b2 + b1 * d2,
        c1 * a2 + d1 * c2,
        c1 * b2 + d1 * d2,
        e1 * a2 + f1 * c2 + e2,
        e1 * b2 + f1 * d2 + f2,
    ]


def _apply_pdf_matrix(x: float, y: float, m: List[float]) -> Tuple[float, float]:
    """Menerapkan matriks 2D [a, b, c, d, e, f] ke titik (x, y)."""
    a, b, c, d, e, f = m
    return a * x + c * y + e, b * x + d * y + f


def find_phone_redaction_boxes(page: Any) -> List[Tuple[float, float, float, float]]:
    """
    Mendeteksi posisi koordinat (x, y, w, h) seluruh nomor HP/telepon pada halaman PDF
    (mendukung teks horizontal, terotasi 90/180/270 derajat, maupun terpecah antar-span)
    agar dapat ditutupi rapi saat dicetak ke stiker 100mm x 150mm.
    """
    spans: List[Tuple[str, List[float], float]] = []

    def _visitor(text, cm, tm, font_dict, font_size):
        if not text:
            return
        try:
            M = _mult_pdf_matrix(list(tm), list(cm))
            fs = float(font_size or 10.0)
            spans.append((text, M, fs))
        except Exception:
            pass

    try:
        page.extract_text(visitor_text=_visitor)
    except Exception as e:
        logger.debug(f"visitor_text gagal: {e}")
        return []

    # Gabungkan span berurutan yang berada pada baseline sama bila terpecah (misal '62851' + '56767900')
    merged_spans: List[Tuple[str, List[float], float]] = []
    for txt, M, fs in spans:
        clean_t = txt.rstrip("\r\n")
        if not clean_t:
            continue
        if merged_spans and "\n" not in clean_t:
            prev_t, prev_M, prev_fs = merged_spans[-1]
            if "\n" not in prev_t and abs(prev_fs - fs) < 1.0:
                same_dir = (
                    abs(prev_M[0] - M[0]) < 1e-2
                    and abs(prev_M[1] - M[1]) < 1e-2
                    and abs(prev_M[2] - M[2]) < 1e-2
                    and abs(prev_M[3] - M[3]) < 1e-2
                )
                if same_dir:
                    prev_end_x, prev_end_y = _apply_pdf_matrix(len(prev_t) * 0.56 * prev_fs, 0.0, prev_M)
                    cur_start_x, cur_start_y = _apply_pdf_matrix(0.0, 0.0, M)
                    dist_xy = ((cur_start_x - prev_end_x) ** 2 + (cur_start_y - prev_end_y) ** 2) ** 0.5
                    eff_fs = max(1.0, fs * (prev_M[0] ** 2 + prev_M[1] ** 2) ** 0.5)
                    if dist_xy <= 2.2 * eff_fs:
                        merged_spans[-1] = (prev_t + clean_t, prev_M, prev_fs)
                        continue
        merged_spans.append((clean_t, M, fs))

    boxes: List[Tuple[float, float, float, float]] = []
    for text_block, M, fs in merged_spans:
        for line in text_block.splitlines():
            if not line.strip():
                continue
            raw_matches: List[Tuple[int, int]] = []
            for rx in _PHONE_REDACTION_PATTERNS:
                for m in rx.finditer(line):
                    grp = 1 if rx.groups >= 1 else 0
                    s_idx, e_idx = m.span(grp)
                    sub = line[s_idx:e_idx].strip()
                    if not sub:
                        continue
                    e_idx = s_idx + len(line[s_idx:e_idx].rstrip())
                    alnum_cnt = len(re.sub(r'[^0-9\*]', '', sub))
                    if alnum_cnt >= 9:
                        raw_matches.append((s_idx, e_idx))

            if not raw_matches:
                continue

            # Deduplikasi interval tumpang-tindih agar 1 nomor HP tidak diproses dua kali
            raw_matches.sort()
            deduped: List[Tuple[int, int]] = []
            for s_idx, e_idx in raw_matches:
                if deduped and s_idx <= deduped[-1][1]:
                    deduped[-1] = (deduped[-1][0], max(deduped[-1][1], e_idx))
                else:
                    deduped.append((s_idx, e_idx))

            for s_idx, e_idx in deduped:
                x0 = max(0.0, s_idx * 0.50 * fs - 0.25 * fs)
                x1 = (e_idx * 0.63 * fs) + 0.45 * fs
                y0 = -0.32 * fs
                y1 = 1.00 * fs
                corners = [
                    _apply_pdf_matrix(x0, y0, M),
                    _apply_pdf_matrix(x1, y0, M),
                    _apply_pdf_matrix(x1, y1, M),
                    _apply_pdf_matrix(x0, y1, M),
                ]
                xs = [p[0] for p in corners]
                ys = [p[1] for p in corners]
                boxes.append((min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)))

    return boxes


def create_stamp_overlay_pdf(
    items_summary: str,
    layanan: str,
    no_resi: str,
    file_name: str,
    page_info: str = "",
    redaction_boxes: Optional[List[Tuple[float, float, float, float]]] = None
) -> bytes:
    """
    Membuat PDF overlay 1 halaman ukuran 100mm x 150mm berisi penutup privasi nomor HP (bila ada)
    serta stempel info produk gudang di bagian bawah.
    """
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=(LABEL_WIDTH_PT, LABEL_HEIGHT_PT))
    if redaction_boxes:
        c.setFillColorRGB(1, 1, 1)
        for rx, ry, rw, rh in redaction_boxes:
            c.rect(rx, ry, rw, rh, stroke=0, fill=1)
    _draw_warehouse_stamp_on_canvas(c, items_summary, layanan, no_resi, file_name, page_info=page_info)
    c.showPage()
    c.save()
    return buf.getvalue()


def detect_tight_content_bbox(page: Any) -> Tuple[float, float, float, float]:
    """
    Mendeteksi batas konten aktual (teks, barcode, QR, garis tabel) pada halaman PDF
    agar area putih kosong pada PDF A4 setengah halaman atau landscape dapat dipotong otomatis
    sehingga label tercetak besar & penuh di ukuran 100mm x 150mm.
    """
    mbox = page.cropbox if page.cropbox is not None else page.mediabox
    mx0 = float(mbox.left)
    my0 = float(mbox.bottom)
    mx1 = float(mbox.right)
    my1 = float(mbox.top)
    mw = max(1.0, mx1 - mx0)
    mh = max(1.0, my1 - my0)

    xs: List[float] = []
    ys: List[float] = []

    def _add_pt(px: float, py: float):
        if (mx0 - 5.0) <= px <= (mx1 + 5.0) and (my0 - 5.0) <= py <= (my1 + 5.0):
            xs.append(max(mx0, min(mx1, px)))
            ys.append(max(my0, min(my1, py)))

    def _v_text(text, cm, tm, font_dict, font_size):
        if not text or not text.strip():
            return
        try:
            fs = float(font_size or 10.0)
            M = _mult_pdf_matrix(list(tm), list(cm))
            char_len = max(1, len(text.rstrip()))
            for lx, ly in [(0.0, -0.3 * fs), (char_len * 0.6 * fs, 1.0 * fs)]:
                px, py = _apply_pdf_matrix(lx, ly, M)
                _add_pt(px, py)
        except Exception:
            pass

    def _v_op(op, args, cm, tm):
        try:
            ca, cb, cc, cd, ce, cf = [float(v) for v in cm]
            if op == b"re" and len(args) == 4:
                rx, ry, rw, rh = [float(a) for a in args]
                # Abaikan persegi latar belakang satu halaman penuh
                p1x, p1y = ca * rx + cc * ry + ce, cb * rx + cd * ry + cf
                p2x, p2y = ca * (rx + rw) + cc * (ry + rh) + ce, cb * (rx + rw) + cd * (ry + rh) + cf
                box_w = abs(p2x - p1x)
                box_h = abs(p2y - p1y)
                if box_w >= 0.90 * mw and box_h >= 0.90 * mh:
                    return
                if box_w < 1.0 and box_h < 1.0:
                    return
                _add_pt(p1x, p1y)
                _add_pt(p2x, p2y)
            elif op in (b"m", b"l") and len(args) == 2:
                lx, ly = float(args[0]), float(args[1])
                _add_pt(ca * lx + cc * ly + ce, cb * lx + cd * ly + cf)
            elif op == b"Do":
                # Unit square [0,1]x[0,1] untuk gambar barcode / QR code
                p1x, p1y = ce, cf
                p2x, p2y = ca + cc + ce, cb + cd + cf
                box_w = abs(p2x - p1x)
                box_h = abs(p2y - p1y)
                if 5.0 <= box_w < 0.92 * mw and 5.0 <= box_h < 0.92 * mh:
                    _add_pt(p1x, p1y)
                    _add_pt(p2x, p2y)
        except Exception:
            pass

    try:
        page.extract_text(visitor_text=_v_text, visitor_operand_before=_v_op)
    except Exception:
        return mx0, my0, mx1, my1

    if not xs or not ys:
        return mx0, my0, mx1, my1

    pad = 6.0  # ~2.1mm ruang batas tepi frame resi
    bx0 = max(mx0, min(xs) - pad)
    by0 = max(my0, min(ys) - pad)
    bx1 = min(mx1, max(xs) + pad)
    by1 = min(my1, max(ys) + pad)

    cw = bx1 - bx0
    ch = by1 - by0
    if cw < 50.0 or ch < 50.0:
        return mx0, my0, mx1, my1
    return bx0, by0, bx1, by1


def build_100x150_pages_from_pdf(
    pdf_bytes: bytes,
    items_summary: str = "",
    layanan: str = "REGULER",
    no_resi: str = "",
    file_name: str = "",
    compact_one_page: bool = True,
    ai_label_page: Optional[int] = None,
    mask_phone_numbers: bool = True
) -> Tuple[List[Any], int, int]:
    """
    Mengonversi file PDF resi (1-3+ halaman) menjadi daftar halaman ukuran standar
    100mm x 150mm, memangkas ruang putih kosong A4, memutar otomatis resi landscape
    jika diperlukan agar terbaca penuh, menutup nomor HP, dan memberi stempel info produk.
    """
    reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    orig_count = len(reader.pages)
    if orig_count == 0:
        return [], 0, 0

    if compact_one_page:
        selected_indices = [detect_best_label_page_index(reader, ai_label_page=ai_label_page)]
    else:
        selected_indices = [i for i, p in enumerate(reader.pages) if is_pdf_page_meaningful(p, page_idx=i)]
        if not selected_indices:
            selected_indices = [0]

    margin_x = 1.5 * mm
    top_margin = 1.5 * mm
    bottom_reserved = STAMP_FOOTER_HEIGHT_PT + 1.0 * mm
    avail_w = LABEL_WIDTH_PT - (2.0 * margin_x)
    avail_h = LABEL_HEIGHT_PT - top_margin - bottom_reserved

    work_writer = pypdf.PdfWriter(clone_from=reader)
    out_pages: List[Any] = []
    for pos, idx in enumerate(selected_indices, start=1):
        src_page = work_writer.pages[idx]
        try:
            if getattr(src_page, "rotation", 0):
                src_page.transfer_rotation_to_content()
        except Exception:
            pass

        # 1. Pangkas ruang putih kosong (misal label Shopee hanya di sisi kiri kertas A4)
        bx0, by0, bx1, by1 = detect_tight_content_bbox(src_page)
        cw = max(1.0, bx1 - bx0)
        ch = max(1.0, by1 - by0)

        # 2. Auto-rotasi 90 derajat bila konten aktual benar-benar berbentuk landscape lebar
        # agar memenuhi stiker vertikal 100mm x 150mm secara maksimal
        if cw > ch * 1.25:
            portrait_scale = min(avail_w / cw, avail_h / ch)
            rotated_scale = min(avail_w / ch, avail_h / cw)
            if rotated_scale > portrait_scale * 1.15:
                try:
                    src_page.rotate(90)
                    src_page.transfer_rotation_to_content()
                    bx0, by0, bx1, by1 = detect_tight_content_bbox(src_page)
                    cw = max(1.0, bx1 - bx0)
                    ch = max(1.0, by1 - by0)
                except Exception:
                    pass

        try:
            src_page.cropbox = pypdf.generic.RectangleObject((bx0, by0, bx1, by1))
        except Exception:
            pass

        scale = min(avail_w / cw, avail_h / ch)
        tx = (LABEL_WIDTH_PT - cw * scale) / 2.0 - bx0 * scale
        ty = bottom_reserved + (avail_h - ch * scale) / 2.0 - by0 * scale

        dest_redaction_boxes: List[Tuple[float, float, float, float]] = []
        if mask_phone_numbers:
            src_boxes = find_phone_redaction_boxes(src_page)
            for rbx, rby, rbw, rbh in src_boxes:
                dest_redaction_boxes.append((
                    rbx * scale + tx,
                    rby * scale + ty,
                    rbw * scale,
                    rbh * scale
                ))

        tmp_writer = pypdf.PdfWriter()
        dest_page = tmp_writer.add_blank_page(width=LABEL_WIDTH_PT, height=LABEL_HEIGHT_PT)
        op = pypdf.Transformation().scale(scale, scale).translate(tx, ty)
        dest_page.merge_transformed_page(src_page, op)

        p_info = f"Hal {idx + 1}/{orig_count}" if orig_count > 1 else ""
        stamp_bytes = create_stamp_overlay_pdf(
            items_summary,
            layanan,
            no_resi,
            file_name,
            page_info=p_info,
            redaction_boxes=dest_redaction_boxes
        )
        stamp_reader = pypdf.PdfReader(io.BytesIO(stamp_bytes))
        dest_page.merge_page(stamp_reader.pages[0])
        out_pages.append(dest_page)

    return out_pages, orig_count, len(out_pages)


def build_100x150_page_from_image(
    img_bytes: bytes,
    items_summary: str = "",
    layanan: str = "REGULER",
    no_resi: str = "",
    file_name: str = ""
) -> Any:
    """Mengonversi gambar/foto resi (JPG/PNG) menjadi 1 halaman PDF ukuran 100mm x 150mm."""
    img = Image.open(io.BytesIO(img_bytes))
    img = ImageOps.exif_transpose(img)
    if img.mode not in ("RGB", "L"):
        img = img.convert("RGB")

    # Pangkas margin putih polos di tepi screenshot bila ada
    try:
        rgb_img = img.convert("RGB")
        bg = Image.new("RGB", rgb_img.size, (255, 255, 255))
        diff = ImageChops.difference(rgb_img, bg).point(lambda px: 255 if px > 15 else 0)
        bbox = diff.getbbox()
        if bbox:
            bw = bbox[2] - bbox[0]
            bh = bbox[3] - bbox[1]
            if bw >= 80 and bh >= 80 and (bw < rgb_img.width * 0.95 or bh < rgb_img.height * 0.95):
                pad_px = 6
                crop_box = (
                    max(0, bbox[0] - pad_px),
                    max(0, bbox[1] - pad_px),
                    min(rgb_img.width, bbox[2] + pad_px),
                    min(rgb_img.height, bbox[3] + pad_px),
                )
                img = img.crop(crop_box)
    except Exception:
        pass

    # Auto-rotasi foto resi landscape yang melebar agar memenuhi cetakan 100mm x 150mm
    if img.width > img.height * 1.25:
        img = img.rotate(-90, expand=True)

    # Optimalkan resolusi agar tetap tajam untuk printer thermal 300 DPI (~1200px) namun ukuran PDF jauh lebih kecil
    if max(img.size) > 1280:
        img.thumbnail((1280, 1280), Image.Resampling.LANCZOS)

    img_w, img_h = img.size
    margin_x = 1.5 * mm
    top_margin = 1.5 * mm
    bottom_reserved = STAMP_FOOTER_HEIGHT_PT + 1.0 * mm
    avail_w = LABEL_WIDTH_PT - (2.0 * margin_x)
    avail_h = LABEL_HEIGHT_PT - top_margin - bottom_reserved

    scale = min(avail_w / max(1, img_w), avail_h / max(1, img_h))
    draw_w = img_w * scale
    draw_h = img_h * scale
    draw_x = (LABEL_WIDTH_PT - draw_w) / 2.0
    draw_y = bottom_reserved + (avail_h - draw_h) / 2.0

    img_buf = io.BytesIO()
    img.save(img_buf, format="JPEG", quality=78, optimize=True)
    img_buf.seek(0)

    pdf_buf = io.BytesIO()
    c = rl_canvas.Canvas(pdf_buf, pagesize=(LABEL_WIDTH_PT, LABEL_HEIGHT_PT))
    c.drawImage(ImageReader(img_buf), draw_x, draw_y, width=draw_w, height=draw_h)
    _draw_warehouse_stamp_on_canvas(c, items_summary, layanan, no_resi, file_name, page_info="Foto")
    c.showPage()
    c.save()

    reader = pypdf.PdfReader(io.BytesIO(pdf_buf.getvalue()))
    return reader.pages[0]


def merge_resis_to_single_pdf(
    entries: List[Dict[str, Any]],
    compact_one_page: bool = True
) -> Tuple[Optional[bytes], Dict[str, Any]]:
    """
    Mengunduh seluruh file resi dari Telegram (PDF multi-halaman atau Foto) secara paralel,
    mengurutkan berdasarkan prioritas layanan (INSTANT > SAMEDAY > NEXT DAY > REGULER),
    lalu menggabungkannya ke dalam 1 file PDF ukuran standar 100mm x 150mm.
    """
    priority_order = {
        "INSTANT": 0,
        "SAMEDAY": 1,
        "NEXT DAY": 2,
        "REGULER": 3,
        "HEMAT": 4,
        "KARGO": 5
    }
    sorted_entries = sorted(
        entries,
        key=lambda e: (priority_order.get((e.get("layanan") or "REGULER").upper(), 9), e.get("row_idx", 0))
    )

    def _download(item: Dict[str, Any]) -> Tuple[Dict[str, Any], Optional[bytes]]:
        fid = item.get("file_id", "").strip()
        if not fid:
            return item, None
        return item, telegram_client.get_file_bytes(fid)

    downloaded: List[Tuple[Dict[str, Any], Optional[bytes]]] = []
    with ThreadPoolExecutor(max_workers=5) as pool:
        downloaded = list(pool.map(_download, sorted_entries))

    writer = pypdf.PdfWriter()
    total_resi = 0
    total_orig_pages = 0
    total_out_pages = 0
    skipped = 0
    layanan_counts: Dict[str, int] = {}

    for entry, fbytes in downloaded:
        if not fbytes:
            skipped += 1
            continue

        mime = (entry.get("mime_type") or "").lower()
        fname = entry.get("file_name") or ""
        layanan = (entry.get("layanan") or "REGULER").upper()
        items_summary = entry.get("items_summary") or ""
        no_resi = entry.get("no_resi") or ""
        try:
            ai_label_page = int(entry.get("halaman_label") or 0) or None
        except (ValueError, TypeError):
            ai_label_page = None

        try:
            if "pdf" in mime or fname.lower().endswith(".pdf"):
                pages, orig_cnt, out_cnt = build_100x150_pages_from_pdf(
                    fbytes,
                    items_summary=items_summary,
                    layanan=layanan,
                    no_resi=no_resi,
                    file_name=fname,
                    compact_one_page=compact_one_page,
                    ai_label_page=ai_label_page
                )
                for p in pages:
                    writer.add_page(p)
                total_orig_pages += orig_cnt
                total_out_pages += out_cnt
            else:
                page = build_100x150_page_from_image(
                    fbytes,
                    items_summary=items_summary,
                    layanan=layanan,
                    no_resi=no_resi,
                    file_name=fname
                )
                writer.add_page(page)
                total_orig_pages += 1
                total_out_pages += 1

            total_resi += 1
            layanan_counts[layanan] = layanan_counts.get(layanan, 0) + 1
        except Exception as proc_err:
            logger.error(f"Gagal memproses resi '{fname}' ({no_resi}) saat penggabungan PDF: {proc_err}")
            skipped += 1

    if total_out_pages == 0:
        return None, {
            "total_resi": 0,
            "total_orig_pages": 0,
            "total_out_pages": 0,
            "skipped": skipped,
            "layanan_counts": {}
        }

    try:
        writer.compress_identical_objects(remove_identicals=True, remove_orphans=True)
    except Exception:
        pass

    out_buf = io.BytesIO()
    writer.write(out_buf)
    return out_buf.getvalue(), {
        "total_resi": total_resi,
        "total_orig_pages": total_orig_pages,
        "total_out_pages": total_out_pages,
        "skipped": skipped,
        "layanan_counts": layanan_counts
    }


def extract_message_media_details(message: dict) -> Tuple[str, Optional[bytes], Optional[str], Dict[str, Any]]:
    """
    Mengekstrak teks, file PDF resi (seluruh halaman), atau foto dari message Telegram
    beserta metadata nama file dan Telegram file_id untuk antrian cetak PDF 100x150mm.
    """
    caption_or_text = (message.get("text") or message.get("caption") or "").strip()
    meta: Dict[str, Any] = {
        "file_id": "",
        "file_name": "",
        "file_name_clean": "",
        "mime_type": "",
        "is_pdf": False,
        "is_image": False,
        "page_count": 0,
        "dummy_count": 0,
        "cleaned_pdf_text": ""
    }

    document = message.get("document")
    if document:
        file_id = document.get("file_id", "")
        file_name = document.get("file_name", "")
        mime_type = document.get("mime_type", "")
        file_name_clean = normalize_filename_for_parsing(file_name)
        logger.info(f"Menerima dokumen resi: '{file_name}' ({mime_type})")

        file_bytes = telegram_client.get_file_bytes(file_id)
        if file_bytes:
            if file_name.lower().endswith(".pdf") or "pdf" in mime_type.lower():
                extracted_pdf_text, page_count, page_texts = extract_pdf_pages_info(file_bytes)
                cleaned_pdf_text, dummy_count = strip_non_product_dummy_lines(extracted_pdf_text)
                meta.update({
                    "file_id": file_id,
                    "file_name": file_name,
                    "file_name_clean": file_name_clean,
                    "mime_type": "application/pdf",
                    "is_pdf": True,
                    "page_count": page_count,
                    "dummy_count": dummy_count,
                    "cleaned_pdf_text": cleaned_pdf_text
                })
                parts = [f"Nama File: {file_name} ({file_name_clean})"]
                if page_count > 1:
                    parts.append(f"Total Halaman PDF: {page_count} halaman")
                if dummy_count > 0:
                    parts.append(f"Info Filter: {dummy_count} baris [NOT FOR SALE]/packing bubblewrap telah disaring (BUKAN barang stok).")
                if cleaned_pdf_text:
                    parts.append(f"Isi Teks Resi:\n{cleaned_pdf_text}")
                elif extracted_pdf_text:
                    parts.append(f"Isi Teks Resi:\n{extracted_pdf_text}")
                if caption_or_text:
                    parts.append(f"Catatan Caption: {caption_or_text}")
                combined_text = "\n".join(parts).strip()
                logger.info(f"Hasil ekstraksi teks dari PDF ({len(cleaned_pdf_text)} karakter bersih, {page_count} halaman, {dummy_count} baris NOT FOR SALE disaring).")
                # Jika PDF teksnya bersih & mengandung baris NOT FOR SALE spam, cukup kirim teks bersih ke Gemini
                # agar AI tidak tertipu oleh 30 baris dummy visual. Jika teks minim/PDF gambar, tetap kirim file PDF.
                has_unreadable_page = any(len((pt or "").strip()) < 25 for pt in page_texts[:2])
                if dummy_count >= 3 and len(cleaned_pdf_text) >= 60 and not has_unreadable_page:
                    media_payload = None
                    media_mime = None
                else:
                    media_payload = file_bytes if len(file_bytes) <= 4_500_000 else None
                    media_mime = "application/pdf" if media_payload else None
                return combined_text, media_payload, media_mime, meta

            elif any(mime_type.lower().startswith(p) for p in ["image/", "photo/"]):
                meta.update({
                    "file_id": file_id,
                    "file_name": file_name,
                    "file_name_clean": file_name_clean,
                    "mime_type": mime_type,
                    "is_image": True,
                    "page_count": 1
                })
                parts = []
                if file_name:
                    parts.append(f"Nama File: {file_name} ({file_name_clean})")
                if caption_or_text:
                    parts.append(caption_or_text)
                combined_text = "\n".join(parts).strip() or f"Foto resi: {file_name}"
                return combined_text, file_bytes, mime_type, meta

    photos = message.get("photo")
    if photos and isinstance(photos, list):
        largest_photo = photos[-1]
        file_id = largest_photo.get("file_id", "")
        msg_id = message.get("message_id", int(time.time()))
        fname = f"foto_resi_{msg_id}.jpg"
        logger.info("Menerima foto resi dari Telegram.")
        img_bytes = telegram_client.get_file_bytes(file_id)
        if img_bytes:
            meta.update({
                "file_id": file_id,
                "file_name": fname,
                "file_name_clean": "foto resi",
                "mime_type": "image/jpeg",
                "is_image": True,
                "page_count": 1
            })
            return caption_or_text or "Foto resi kurir", img_bytes, "image/jpeg", meta

    return caption_or_text, None, None, meta


def extract_content_from_message(message: dict) -> Tuple[str, Optional[bytes], Optional[str]]:
    """Mengekstrak teks, PDF resi, atau foto dari message Telegram."""
    text, media_bytes, media_mime, _ = extract_message_media_details(message)
    return text, media_bytes, media_mime


telegram_client = TelegramClient(TELEGRAM_TOKEN)


# =============================================================================
# 4. HELPER: GOOGLE SHEETS MANAGER (gspread & oauth2client)
# =============================================================================
class GoogleSheetsManager:
    """Mengelola seluruh pembacaan dan pembaruan data di Google Sheets."""

    SCOPE = [
        "https://spreadsheets.google.com/feeds",
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]

    TAB_MASTER = "Master_Barang"
    TAB_STOK = "Stok_Barang"
    TAB_STOK_CABANG = "Stok_Cabang"
    TAB_KAMUS = "Kamus_Alias"
    TAB_MUTASI = "Riwayat_Mutasi"
    TAB_ANTRIAN_CETAK = "Antrian_Cetak"
    DEFAULT_MIN_STOK = 10

    def __init__(self, creds_path: str, spreadsheet_target: str):
        self.creds_path = creds_path
        self.spreadsheet_target = spreadsheet_target
        self.client: Optional[gspread.Client] = None
        self.spreadsheet: Optional[gspread.Spreadsheet] = None
        self._worksheets: Dict[str, gspread.Worksheet] = {}

        # In-Memory High Speed Caching
        self._kamus_cache: Optional[List[Tuple[str, str]]] = None
        self._kamus_cache_time: float = 0.0

        self._master_cache: Optional[Dict[str, str]] = None
        self._master_cache_time: float = 0.0

        self._min_stok_cache: Optional[Dict[str, int]] = None
        self._min_stok_cache_time: float = 0.0

        self._stok_cache: Optional[Dict[str, int]] = None
        self._stok_cache_time: float = 0.0

        self._today_resi_cache: Dict[str, Dict[str, str]] = {}
        self._today_resi_cache_date: str = ""

    def _authenticate(self):
        """Autentikasi Service Account JSON via oauth2client & gspread (mendukung file fisik atau ENV var untuk Vercel)."""
        creds_json_str = (
            os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON")
            or os.getenv("GOOGLE_CREDENTIALS_JSON")
            or ""
        ).strip()

        if creds_json_str:
            try:
                key_dict = json.loads(creds_json_str)
                creds = ServiceAccountCredentials.from_json_keyfile_dict(key_dict, self.SCOPE)
            except Exception as e:
                logger.error(f"Gagal memproses GOOGLE_SERVICE_ACCOUNT_JSON env: {e}")
                raise ValueError(f"Format JSON pada GOOGLE_SERVICE_ACCOUNT_JSON tidak valid: {e}")
        else:
            target_path = self.creds_path
            if not os.path.isabs(target_path):
                target_path = os.path.join(BASE_DIR, target_path)

            if not os.path.exists(target_path):
                raise FileNotFoundError(
                    f"File kredensial '{self.creds_path}' tidak ditemukan! "
                    "Jika di-deploy ke Vercel, salin isi file kredensial ke Environment Variable 'GOOGLE_SERVICE_ACCOUNT_JSON'."
                )
            creds = ServiceAccountCredentials.from_json_keyfile_name(target_path, self.SCOPE)

        self.client = gspread.authorize(creds)

        if "http" in self.spreadsheet_target:
            self.spreadsheet = self.client.open_by_url(self.spreadsheet_target)
        else:
            self.spreadsheet = self.client.open_by_key(self.spreadsheet_target)
        self._worksheets.clear()
        logger.info(f"Berhasil terhubung ke Spreadsheet: '{self.spreadsheet.title}'")

    def _execute_with_retry(self, func, *args, max_retries: int = 3, **kwargs):
        """Mengeksekusi fungsi gspread dengan retry dan exponential backoff."""
        delay = 2.0
        for attempt in range(1, max_retries + 1):
            try:
                if not self.spreadsheet:
                    self._authenticate()
                return func(*args, **kwargs)
            except gspread.exceptions.APIError as e:
                error_code = getattr(e.response, "status_code", None)
                if error_code == 429 or "RESOURCE_EXHAUSTED" in str(e):
                    logger.warning(
                        f"Google Sheets Quota Exceeded (Attempt {attempt}/{max_retries}). Tidur {delay}s..."
                    )
                    time.sleep(delay)
                    delay *= 2
                    if attempt == max_retries:
                        raise e
                else:
                    logger.error(f"Gspread API Error: {e}")
                    raise e
            except Exception as e:
                logger.warning(f"Error gspread ({e}), mencoba re-autentikasi...")
                try:
                    self._authenticate()
                    return func(*args, **kwargs)
                except Exception as inner_e:
                    if attempt == max_retries:
                        raise inner_e
                    time.sleep(delay)

    def get_worksheet(self, tab_name: str) -> gspread.Worksheet:
        """Mengambil worksheet dengan caching agar tidak re-fetch metadata berulang-ulang."""
        if tab_name in self._worksheets and self._worksheets[tab_name] is not None:
            return self._worksheets[tab_name]

        def _get():
            ws = self.spreadsheet.worksheet(tab_name)
            self._worksheets[tab_name] = ws
            return ws

        return self._execute_with_retry(_get)

    def _get_kamus_aliases(self) -> List[Tuple[str, str]]:
        """Mengambil kamus alias dengan in-memory cache TTL 5 menit (Super Cepat)."""
        now = time.time()
        if self._kamus_cache is not None and (now - self._kamus_cache_time) < 300:
            return self._kamus_cache

        def _fetch():
            ws = self.get_worksheet(self.TAB_KAMUS)
            records = ws.get_all_values()
            aliases = []
            for row in records[1:]:
                if len(row) >= 2 and row[0].strip():
                    aliases.append((row[0].strip().lower(), row[1].strip()))
            return aliases

        try:
            aliases = self._execute_with_retry(_fetch)
            self._kamus_cache = aliases
            self._kamus_cache_time = now
            return aliases
        except Exception as e:
            logger.warning(f"Gagal refresh kamus alias: {e}")
            return self._kamus_cache or []

    def search_kamus_alias(self, pesan_seller: str) -> Optional[str]:
        """Pencarian alias lokal di RAM (0.0001s) tanpa menunggu round-trip Google Sheets."""
        clean_pesan = pesan_seller.lower().strip()
        aliases = self._get_kamus_aliases()
        if not aliases:
            return None

        for nama_alias, kode_sku in aliases:
            if nama_alias == clean_pesan:
                return kode_sku

        aliases_sorted = sorted(aliases, key=lambda x: len(x[0]), reverse=True)
        for nama_alias, kode_sku in aliases_sorted:
            if len(nama_alias) >= 3 and nama_alias in clean_pesan:
                return kode_sku

        return None

    def _get_master_map(self) -> Dict[str, str]:
        """Mengambil mapping SKU -> Nama Standar dengan in-memory cache TTL 5 menit."""
        now = time.time()
        if self._master_cache is not None and (now - self._master_cache_time) < 300:
            return self._master_cache

        def _fetch():
            ws = self.get_worksheet(self.TAB_MASTER)
            records = ws.get_all_values()
            m_map = {}
            for r in records[1:]:
                if len(r) >= 2 and r[0].strip():
                    m_map[r[0].strip().upper()] = r[1].strip()
            return m_map

        try:
            m_map = self._execute_with_retry(_fetch)
            self._master_cache = m_map
            self._master_cache_time = now
            return m_map
        except Exception as e:
            logger.warning(f"Gagal refresh master barang: {e}")
            return self._master_cache or {}

    def _get_min_stok_map(self) -> Dict[str, int]:
        """Mengambil mapping SKU -> ambang batas Min_Stok dari kolom ke-3 Master_Barang (cache 5 menit)."""
        now = time.time()
        if self._min_stok_cache is not None and (now - self._min_stok_cache_time) < 300:
            return self._min_stok_cache

        def _fetch():
            ws = self.get_worksheet(self.TAB_MASTER)
            records = ws.get_all_values()
            ms_map: Dict[str, int] = {}
            for r in records[1:]:
                if len(r) >= 1 and r[0].strip():
                    sku = r[0].strip().upper()
                    val = self.DEFAULT_MIN_STOK
                    if len(r) >= 3 and r[2].strip().isdigit():
                        val = max(1, int(r[2].strip()))
                    ms_map[sku] = val
            return ms_map

        try:
            ms_map = self._execute_with_retry(_fetch)
            self._min_stok_cache = ms_map
            self._min_stok_cache_time = now
            return ms_map
        except Exception as e:
            logger.warning(f"Gagal refresh min stok map: {e}")
            return self._min_stok_cache or {}

    def get_min_stok(self, kode_sku: str) -> int:
        clean_sku = (kode_sku or "").strip().upper()
        return self._get_min_stok_map().get(clean_sku, self.DEFAULT_MIN_STOK)

    def set_min_stok(self, kode_sku: str, min_stok: int) -> Tuple[bool, str, int]:
        """Mengatur ambang batas minimum stok per SKU pada kolom ke-3 Master_Barang."""
        clean_sku = (kode_sku or "").strip().upper()
        target_val = max(1, int(min_stok))

        def _set():
            ws = self.get_worksheet(self.TAB_MASTER)
            if ws.col_count < 3:
                ws.add_cols(3 - ws.col_count)
            records = ws.get_all_values()
            if records and (len(records[0]) < 3 or not records[0][2].strip()):
                ws.update_cell(1, 3, "Min_Stok")
            for idx, r in enumerate(records[1:], start=2):
                if r and r[0].strip().upper() == clean_sku:
                    ws.update_cell(idx, 3, target_val)
                    self._min_stok_cache = None
                    nama = r[1].strip() if len(r) >= 2 else clean_sku
                    return True, nama, target_val
            return False, clean_sku, target_val

        return self._execute_with_retry(_set)

    def resolve_sku_input(self, raw_sku_or_alias: str) -> Optional[str]:
        """Menyelesaikan input SKU (termasuk format tanpa spasi 'MHPD021' atau Kamus Alias)."""
        raw = (raw_sku_or_alias or "").strip()
        if not raw:
            return None
        cand = re.sub(r"\s+", " ", raw).upper()
        m_map = self._get_master_map()
        if cand in m_map:
            return cand
        m_compact = re.fullmatch(r"([A-Za-z]+)(\d+)", cand)
        if m_compact:
            spaced = f"{m_compact.group(1)} {m_compact.group(2)}"
            if spaced in m_map:
                return spaced
        alias_sku = self.search_kamus_alias(raw)
        if alias_sku:
            return alias_sku.strip().upper()
        return None

    def get_master_barang_reference(self) -> str:
        m_map = self._get_master_map()
        if not m_map:
            return "Belum ada data di Master_Barang."
        items_ref = [f"- SKU: {sku} | Nama: {nama}" for sku, nama in m_map.items()]
        return "\n".join(items_ref)

    def get_nama_standar_by_sku(self, kode_sku: str) -> str:
        clean_sku = kode_sku.strip().upper()
        m_map = self._get_master_map()
        return m_map.get(clean_sku, clean_sku)

    def get_stok_by_sku(self, kode_sku: str) -> int:
        """Mengambil sisa stok fisik saat ini untuk SKU tertentu secara cepat."""
        clean_sku = kode_sku.strip().upper()
        now = time.time()
        if self._stok_cache is not None and (now - self._stok_cache_time) < 20:
            return self._stok_cache.get(clean_sku, 0)

        items = self.get_all_products_list()
        for it in items:
            if it.get("sku") == clean_sku:
                return it.get("qty", 0)
        return 0

    def check_duplicate_resi(
        self,
        no_resi: str,
        target_date: Optional[str] = None
    ) -> Optional[Dict[str, str]]:
        if not no_resi or len(no_resi.strip()) < 5:
            return None

        clean_resi = no_resi.strip().lower()
        today_str = datetime.now().strftime("%Y-%m-%d")
        if not target_date:
            target_date = today_str

        # 1. Cek dari in-memory cache hari ini (Super Cepat 0.0001s)
        if target_date == today_str and self._today_resi_cache_date == today_str and self._today_resi_cache:
            if clean_resi in self._today_resi_cache:
                return self._today_resi_cache[clean_resi]
            return None

        def _check():
            try:
                ws = self.get_worksheet(self.TAB_MUTASI)
                records = ws.get_all_values()
            except gspread.exceptions.WorksheetNotFound:
                return None

            today_cache = {}
            matched_info = None

            for row in records[1:]:
                if len(row) >= 9:
                    row_tanggal = row[1].strip()
                    keterangan = row[8].strip().lower()

                    if (target_date in row_tanggal or row_tanggal.startswith(target_date)):
                        ts = row[0].strip()
                        jam = ts.split()[1][:5] if " " in ts else ts
                        pengirim = row[7].strip() or "Seller"

                        resi_found = extract_no_resi_from_text(row[8])
                        if resi_found:
                            today_cache[resi_found.lower()] = {
                                "timestamp": ts,
                                "jam": jam,
                                "pengirim": pengirim,
                                "no_resi": resi_found
                            }

                        if clean_resi in keterangan or any(clean_resi in str(c).lower() for c in row):
                            matched_info = {
                                "timestamp": ts,
                                "jam": jam,
                                "pengirim": pengirim,
                                "no_resi": no_resi.strip()
                            }

            if target_date == today_str:
                self._today_resi_cache = today_cache
                self._today_resi_cache_date = today_str

            return matched_info

        return self._execute_with_retry(_check)

    def _get_or_create_branch_ws(self):
        try:
            return self.get_worksheet(self.TAB_STOK_CABANG)
        except gspread.exceptions.WorksheetNotFound:
            ws = self.spreadsheet.add_worksheet(title=self.TAB_STOK_CABANG, rows=1000, cols=5)
            self._worksheets[self.TAB_STOK_CABANG] = ws
            ws.append_row(["Kode_SKU", "Nama_Gudang", "Qty", "Updated_At"])
            return ws

    def update_or_create_stok(
        self,
        kode_sku: str,
        qty: int,
        action: str = "KELUAR",
        warehouse: str = "PUSAT"
    ) -> Tuple[int, int, bool, bool]:
        wh = normalize_warehouse_name(warehouse)

        def _update():
            clean_sku = kode_sku.strip().upper()
            is_stok_kurang = False
            now_str = datetime.now(timezone(timedelta(hours=8))).strftime("%d/%m/%Y %H:%M:%S")

            if wh == "PUSAT":
                ws = self.get_worksheet(self.TAB_STOK)
                records = ws.get_all_values()
                target_row = None
                current_qty = 0
                for index, row in enumerate(records[1:], start=2):
                    if len(row) >= 1 and row[0].strip().upper() == clean_sku:
                        target_row = index
                        try:
                            current_qty = int(row[1]) if len(row) >= 2 and row[1].strip() else 0
                        except ValueError:
                            current_qty = 0
                        break

                if action.upper() == "KELUAR":
                    if current_qty < qty:
                        is_stok_kurang = True
                    new_qty = max(0, current_qty - qty)
                else:
                    new_qty = current_qty + qty

                if target_row:
                    ws.update_cell(target_row, 2, new_qty)
                    logger.info(f"Stok PUSAT diupdate ({action}): SKU {clean_sku} dari {current_qty} -> {new_qty}")
                else:
                    ws.append_row([clean_sku, new_qty])
                    logger.info(f"SKU baru di Stok_Barang: SKU {clean_sku}, Stok: {new_qty}")

                if self._stok_cache is not None:
                    self._stok_cache[clean_sku] = new_qty
                    self._stok_cache_time = time.time()

                return current_qty, new_qty, is_stok_kurang, (target_row is None)

            ws_branch = self._get_or_create_branch_ws()
            records = ws_branch.get_all_values()
            target_row = None
            current_qty = 0
            for index, row in enumerate(records[1:], start=2):
                if len(row) >= 2 and row[0].strip().upper() == clean_sku and normalize_warehouse_name(row[1]) == wh:
                    target_row = index
                    try:
                        current_qty = int(row[2]) if len(row) >= 3 and row[2].strip() else 0
                    except ValueError:
                        current_qty = 0
                    break

            if action.upper() == "KELUAR":
                if current_qty < qty:
                    is_stok_kurang = True
                new_qty = max(0, current_qty - qty)
            else:
                new_qty = current_qty + qty

            if target_row:
                ws_branch.update_cells([
                    gspread.Cell(row=target_row, col=3, value=new_qty),
                    gspread.Cell(row=target_row, col=4, value=now_str),
                ])
            else:
                ws_branch.append_row([clean_sku, wh, new_qty, now_str])

            logger.info(f"Stok {wh} diupdate ({action}): SKU {clean_sku} dari {current_qty} -> {new_qty}")
            return current_qty, new_qty, is_stok_kurang, (target_row is None)

        return self._execute_with_retry(_update)

    def get_warehouse_stock_map(self) -> Dict[str, Dict[str, int]]:
        """Mengembalikan map {NAMA_GUDANG: {SKU: qty}} untuk PUSAT (Stok_Barang) dan semua cabang (Stok_Cabang)."""
        def _get_map():
            wh_map: Dict[str, Dict[str, int]] = {"PUSAT": {}}
            ws_stok = self.get_worksheet(self.TAB_STOK)
            for r in ws_stok.get_all_values()[1:]:
                if len(r) >= 2 and r[0].strip():
                    sku = r[0].strip().upper()
                    try:
                        wh_map["PUSAT"][sku] = int(r[1]) if r[1].strip() else 0
                    except ValueError:
                        wh_map["PUSAT"][sku] = 0

            try:
                ws_branch = self.get_worksheet(self.TAB_STOK_CABANG)
                for r in ws_branch.get_all_values()[1:]:
                    if len(r) >= 3 and r[0].strip() and r[1].strip():
                        sku = r[0].strip().upper()
                        wh = normalize_warehouse_name(r[1])
                        if wh == "PUSAT":
                            continue
                        try:
                            qty = int(r[2]) if r[2].strip() else 0
                        except ValueError:
                            qty = 0
                        wh_map.setdefault(wh, {})[sku] = qty
            except gspread.exceptions.WorksheetNotFound:
                pass
            return wh_map

        return self._execute_with_retry(_get_map)

    def get_multi_warehouse_overview(self, warehouse_filter: Optional[str] = None) -> str:
        """Memformat ringkasan stok per gudang/cabang."""
        wh_map = self.get_warehouse_stock_map()
        master_map = self._get_master_map()
        target_wh = normalize_warehouse_name(warehouse_filter) if warehouse_filter else None

        if target_wh and target_wh not in wh_map:
            avail = ", ".join(f"<code>{k}</code>" for k in wh_map.keys())
            return f"🏢 Gudang <b>{target_wh}</b> belum memiliki data stok.\nGudang aktif: {avail}"

        selected = {target_wh: wh_map[target_wh]} if target_wh else wh_map
        lines = ["🏢 <b>STOK MULTI-GUDANG / CABANG:</b>", "━━━━━━━━━━━━━━━━━━━━━━"]
        for wh_name, sku_dict in selected.items():
            total_pcs = sum(sku_dict.values())
            lines.append(f"\n📍 <b>Gudang {wh_name}</b> <i>({len(sku_dict)} SKU | Total {total_pcs} pcs)</i>:")
            if not sku_dict:
                lines.append("  • <i>(Kosong)</i>")
                continue
            for sku, qty in sku_dict.items():
                nama = master_map.get(sku, sku)
                min_s = self.get_min_stok(sku)
                warn = " ⚠️" if wh_name == "PUSAT" and qty < min_s else ""
                lines.append(f"  • <code>[{sku}]</code> {nama}: <b>{qty} pcs</b>{warn}")
        lines.append("\n━━━━━━━━━━━━━━━━━━━━━━")
        lines.append("💡 <i>Transfer antar gudang (Admin):</i>\n<code>/transfer_stok [SKU] [QTY] [DARI] [KE]</code>")
        return "\n".join(lines)

    def transfer_stok_between_warehouses(
        self,
        kode_sku: str,
        qty: int,
        src_wh: str,
        dst_wh: str,
        alasan: str = "",
        admin_name: str = "Admin"
    ) -> Tuple[bool, str, Dict[str, Any]]:
        """Memindahkan stok antar gudang/cabang dan mencatat mutasi TRANSFER."""
        clean_sku = (kode_sku or "").strip().upper()
        src = normalize_warehouse_name(src_wh)
        dst = normalize_warehouse_name(dst_wh)
        if qty <= 0:
            return False, "Qty transfer harus lebih besar dari 0.", {}
        if src == dst:
            return False, f"Gudang asal dan tujuan sama-sama <b>{src}</b>.", {}

        nama_barang = self.get_nama_standar_by_sku(clean_sku)
        if clean_sku not in self._get_master_map():
            return False, f"SKU <code>{clean_sku}</code> tidak terdaftar di Master_Barang.", {}

        wh_map = self.get_warehouse_stock_map()
        src_cur = wh_map.get(src, {}).get(clean_sku, 0)
        if src_cur < qty:
            return False, (
                f"Stok <b>[{clean_sku}] {nama_barang}</b> di gudang <b>{src}</b> tidak mencukupi "
                f"(tersedia <b>{src_cur} pcs</b>, diminta <b>{qty} pcs</b>)."
            ), {}

        _, src_new, _, _ = self.update_or_create_stok(clean_sku, qty, action="KELUAR", warehouse=src)
        dst_cur, dst_new, _, _ = self.update_or_create_stok(clean_sku, qty, action="MASUK", warehouse=dst)
        ket = f"Transfer {src} -> {dst} ({qty} pcs)" + (f" | {alasan.strip()}" if alasan.strip() else "")
        self.record_mutasi(
            tipe="TRANSFER",
            kode_sku=clean_sku,
            nama_barang=nama_barang,
            qty=qty,
            sisa_stok=src_new,
            pengirim=admin_name,
            keterangan=ket
        )
        return True, "ok", {
            "sku": clean_sku, "nama": nama_barang, "qty": qty,
            "src": src, "src_old": src_cur, "src_new": src_new,
            "dst": dst, "dst_old": dst_cur, "dst_new": dst_new
        }

    def perform_stock_opname(
        self,
        kode_sku: str,
        diff_qty: int,
        alasan: str,
        admin_name: str = "Admin"
    ) -> Tuple[int, int, bool, str]:
        """
        Melakukan koreksi stock opname penyesuaian stok fisik (barang rusak, pecah, atau selisih).
        diff_qty bisa bertanda minus (berkurang) atau positif (bertambah).
        Return: (current_qty, new_qty, success, nama_barang)
        """
        def _opname():
            ws_stok = self.get_worksheet(self.TAB_STOK)
            records = ws_stok.get_all_values()

            target_row = None
            current_qty = 0
            clean_sku = kode_sku.strip().upper()

            for index, row in enumerate(records[1:], start=2):
                if len(row) >= 1 and row[0].strip().upper() == clean_sku:
                    target_row = index
                    try:
                        current_qty = int(row[1]) if len(row) >= 2 and row[1].strip() else 0
                    except ValueError:
                        current_qty = 0
                    break

            if not target_row:
                return current_qty, current_qty, False, clean_sku

            new_qty = max(0, current_qty + diff_qty)
            ws_stok.update_cell(target_row, 2, new_qty)

            if self._stok_cache is not None:
                self._stok_cache[clean_sku] = new_qty
                self._stok_cache_time = time.time()

            nama_barang = self.get_nama_standar_by_sku(clean_sku)
            tanda = "+" if diff_qty >= 0 else ""
            keterangan = f"Stock Opname ({tanda}{diff_qty}): {alasan.strip()}"

            self.record_mutasi(
                tipe="OPNAME",
                kode_sku=clean_sku,
                nama_barang=nama_barang,
                qty=abs(diff_qty),
                sisa_stok=new_qty,
                pengirim=admin_name,
                keterangan=keterangan
            )
            logger.info(f"Stock Opname Sukses: {clean_sku} {tanda}{diff_qty} pcs (Stok: {current_qty} -> {new_qty}). Alasan: {alasan}")
            return current_qty, new_qty, True, nama_barang

        return self._execute_with_retry(_opname)

    def record_mutasi(
        self,
        tipe: str,
        kode_sku: str,
        nama_barang: str,
        qty: int,
        sisa_stok: int,
        pengirim: str = "",
        keterangan: str = ""
    ) -> bool:
        def _record():
            try:
                ws = self.get_worksheet(self.TAB_MUTASI)
            except gspread.exceptions.WorksheetNotFound:
                ws = self.spreadsheet.add_worksheet(title=self.TAB_MUTASI, rows=1000, cols=10)
                self._worksheets[self.TAB_MUTASI] = ws
                ws.append_row([
                    "Timestamp", "Tanggal", "Tipe", "Kode_SKU", "Nama_Barang",
                    "Qty", "Sisa_Stok", "Pengirim", "Keterangan"
                ])

            now = datetime.now()
            row_data = [
                now.strftime("%d/%m/%Y %H:%M:%S"),
                now.strftime("%Y-%m-%d"),
                tipe.upper(),
                kode_sku.strip().upper(),
                nama_barang.strip(),
                qty,
                sisa_stok,
                pengirim.strip(),
                keterangan.strip()
            ]
            ws.append_row(row_data)

            # Update cache resi hari ini jika baris memuat resi
            clean_resi = extract_no_resi_from_text(keterangan)
            if clean_resi:
                self._today_resi_cache[clean_resi.lower()] = {
                    "timestamp": row_data[0],
                    "jam": now.strftime("%H:%M"),
                    "pengirim": pengirim.strip(),
                    "no_resi": clean_resi
                }
                self._today_resi_cache_date = now.strftime("%Y-%m-%d")

            logger.info(f"Mutasi dicatat: [{tipe}] SKU {kode_sku} Qty {qty} Sisa {sisa_stok}")
            return True

        return self._execute_with_retry(_record)

    def add_master_sku(self, kode_sku: str, nama_standar: str, stok_awal: int = 0, min_stok: int = 10) -> bool:
        def _add():
            clean_sku = kode_sku.strip().upper()
            clean_nama = nama_standar.strip()
            clean_min = max(1, int(min_stok or self.DEFAULT_MIN_STOK))

            ws_master = self.get_worksheet(self.TAB_MASTER)
            if ws_master.col_count < 3:
                ws_master.add_cols(3 - ws_master.col_count)
            records = ws_master.get_all_values()
            if records and (len(records[0]) < 3 or not records[0][2].strip()):
                ws_master.update_cell(1, 3, "Min_Stok")
            for row in records[1:]:
                if len(row) >= 1 and row[0].strip().upper() == clean_sku:
                    return False

            ws_master.append_row([clean_sku, clean_nama, clean_min])

            ws_stok = self.get_worksheet(self.TAB_STOK)
            ws_stok.append_row([clean_sku, max(0, stok_awal)])

            self._master_cache = None
            self._min_stok_cache = None
            self._stok_cache = None

            if stok_awal > 0:
                self.record_mutasi(
                    tipe="MASUK",
                    kode_sku=clean_sku,
                    nama_barang=clean_nama,
                    qty=stok_awal,
                    sisa_stok=stok_awal,
                    pengirim="Admin",
                    keterangan="Pendaftaran SKU Baru & Stok Awal"
                )
            return True

        return self._execute_with_retry(_add)

    def get_morning_briefing_text(self) -> str:
        def _briefing():
            ws_stok = self.spreadsheet.worksheet(self.TAB_STOK)
            stok_records = ws_stok.get_all_values()

            nama_map = self._get_master_map()
            min_map = self._get_min_stok_map()

            low_stock_items = []
            for row in stok_records[1:]:
                if len(row) >= 2 and row[0].strip():
                    sku = row[0].strip().upper()
                    try:
                        sisa = int(row[1]) if row[1].strip() else 0
                        min_s = min_map.get(sku, self.DEFAULT_MIN_STOK)
                        if sisa < min_s:
                            nama = nama_map.get(sku, sku)
                            low_stock_items.append((sku, nama, sisa, min_s))
                    except ValueError:
                        pass

            now_wita = datetime.now(timezone(timedelta(hours=8)))
            tgl_display = now_wita.strftime("%d %B %Y")

            msg_lines = [
                "☀️ <b>OPERASIONAL GUDANG RESMI DIBUKA!</b> 👋",
                "━━━━━━━━━━━━━━━━━━━━━━",
                "⏰ <i>Jam Operasional: 08:00 WITA (07:00 WIB)</i>",
                f"📅 <i>{tgl_display}</i>\n",
                "Halo Rekan Seller & Tim Logistik! Seluruh pesanan, pencatatan resi, dan packing barang hari ini siap diproses.\n"
            ]

            if low_stock_items:
                msg_lines.append(f"⚠️ <b>Catatan: Ada {len(low_stock_items)} barang di bawah ambang Min Stok:</b>")
                for sku, nama, sisa, min_s in low_stock_items:
                    msg_lines.append(f"• <b>{sku}</b> ({nama}: sisa <b>{sisa} pcs</b> / Min: {min_s})")
                msg_lines.append("\n<i>Mohon tim admin segera berkoordinasi untuk restok.</i>")
            else:
                msg_lines.append("✅ <b>Seluruh stok produk dalam kondisi AMAN (di atas Min Stok).</b>")

            deadline_block = self.get_deadline_and_unprinted_summary(compact=True)
            if deadline_block:
                msg_lines.append("")
                msg_lines.append(deadline_block)

            msg_lines.append("━━━━━━━━━━━━━━━━━━━━━━")
            msg_lines.append("🚀 <i>Selamat beraktivitas &amp; salam sukses pengiriman!</i>")
            return "\n".join(msg_lines)

        return self._execute_with_retry(_briefing)

    def get_packing_recap_text(self, target_date: Optional[str] = None, is_closing: bool = False) -> str:
        """
        Menyusun rekap pengiriman harian lengkap untuk kebutuhan hitung ulang saat packing
        maupun tutup buku sore: total pengiriman fisik, rincian per ekspedisi & layanan,
        status cetak resi, dan total pcs per produk keluar.
        """
        def _recap():
            nonlocal target_date
            now_wita = datetime.now(timezone(timedelta(hours=8)))
            if not target_date:
                target_date = now_wita.strftime("%Y-%m-%d")

            queue_items = self.get_print_queue_items(target_date=target_date, only_unprinted=False)

            try:
                ws_mutasi = self.spreadsheet.worksheet(self.TAB_MUTASI)
                mutasi_records = ws_mutasi.get_all_values()
            except gspread.exceptions.WorksheetNotFound:
                mutasi_records = []

            courier_stats: Dict[str, Dict[str, Any]] = {}
            shipping_counts = {
                "INSTANT": 0,
                "SAMEDAY": 0,
                "NEXT DAY": 0,
                "REGULER": 0,
                "HEMAT": 0,
                "KARGO": 0
            }
            printed_count = 0
            unprinted_count = 0
            queue_resi_set = set()

            for q_it in queue_items:
                no_resi = (q_it.get("no_resi") or "").strip()
                if no_resi:
                    queue_resi_set.add(no_resi.upper())
                layanan = (q_it.get("layanan") or "REGULER").upper().strip()
                if layanan not in shipping_counts:
                    layanan = "REGULER"
                shipping_counts[layanan] = shipping_counts.get(layanan, 0) + 1

                is_printed = (q_it.get("status_cetak") == "TERCETAK")
                if is_printed:
                    printed_count += 1
                else:
                    unprinted_count += 1

                courier = normalize_courier_label(
                    kurir=q_it.get("kurir", ""),
                    no_resi=no_resi,
                    layanan=layanan
                )
                if courier not in courier_stats:
                    courier_stats[courier] = {"total": 0, "printed": 0, "unprinted": 0, "services": {}}
                c_entry = courier_stats[courier]
                c_entry["total"] += 1
                if is_printed:
                    c_entry["printed"] += 1
                else:
                    c_entry["unprinted"] += 1
                c_entry["services"][layanan] = c_entry["services"].get(layanan, 0) + 1

            total_keluar_pcs = 0
            total_transaksi_mutasi = 0
            retur_layak_pcs = 0
            retur_rusak_pcs = 0
            detail_keluar: Dict[str, Dict[str, Any]] = {}
            manual_order_keys = set()
            manual_courier_stats: Dict[str, int] = {}

            for row in mutasi_records[1:]:
                if len(row) < 6:
                    continue
                row_tanggal = row[1].strip()
                if target_date not in row_tanggal and not row_tanggal.startswith(target_date):
                    continue
                tipe = row[2].strip().upper()
                try:
                    qty_row = int(row[5])
                except ValueError:
                    qty_row = 0

                if tipe == "RETUR_LAYAK":
                    retur_layak_pcs += qty_row
                    continue
                if tipe == "RETUR_RUSAK":
                    retur_rusak_pcs += qty_row
                    continue
                if tipe != "KELUAR":
                    continue

                sku = row[3].strip().upper()
                nama = row[4].strip()
                qty = qty_row

                total_keluar_pcs += qty
                total_transaksi_mutasi += 1
                if sku not in detail_keluar:
                    detail_keluar[sku] = {"nama": nama, "qty": 0}
                detail_keluar[sku]["qty"] += qty

                ket = row[8].strip() if len(row) > 8 else ""
                m_resi = re.search(r'Resi:\s*\[([^\]]+)\]', ket, re.IGNORECASE)
                mut_resi = m_resi.group(1).strip().upper() if m_resi else ""
                svc = parse_shipping_service_from_keterangan(ket)

                # Orderan manual / tanpa resi di Antrian_Cetak tetap dihitung agar tidak terlewat saat hitung ulang
                if not mut_resi or mut_resi not in queue_resi_set:
                    order_key = mut_resi or f"{row[0].strip()[:16]}|{row[7].strip() if len(row) > 7 else ''}|{ket[:60]}"
                    if order_key not in manual_order_keys:
                        manual_order_keys.add(order_key)
                        shipping_counts[svc] = shipping_counts.get(svc, 0) + 1
                        m_kurir = re.search(r'Kurir:\s*([^\n|]+?)(?:\s+Resi:|\s*\||$)', ket, re.IGNORECASE)
                        raw_kurir = m_kurir.group(1).strip() if m_kurir else ""
                        if raw_kurir or mut_resi:
                            c_label = normalize_courier_label(raw_kurir, no_resi=mut_resi, layanan=svc, ket=ket)
                        else:
                            c_label = "Order Teks / Manual (Tanpa Resi PDF)"
                        manual_courier_stats[c_label] = manual_courier_stats.get(c_label, 0) + 1
                        if c_label not in courier_stats:
                            courier_stats[c_label] = {"total": 0, "printed": 0, "unprinted": 0, "services": {}}
                        courier_stats[c_label]["total"] += 1
                        courier_stats[c_label]["services"][svc] = courier_stats[c_label]["services"].get(svc, 0) + 1

            total_resi_paket = len(queue_items)
            total_manual_orders = len(manual_order_keys)
            total_pengiriman = total_resi_paket + total_manual_orders

            try:
                tgl_obj = datetime.strptime(target_date, "%Y-%m-%d")
                tgl_display = tgl_obj.strftime("%d %B %Y")
            except ValueError:
                tgl_display = now_wita.strftime("%d %B %Y")

            if is_closing:
                msg_lines = [
                    "🏁 <b>OPERASIONAL GUDANG DITUTUP (18:00 WITA / 17:00 WIB)</b>",
                    "━━━━━━━━━━━━━━━━━━━━━━",
                    f"📅 <i>Rekapitulasi Harian: {tgl_display}</i>\n"
                ]
            else:
                msg_lines = [
                    "📦 <b>REKAP PENGIRIMAN &amp; HITUNG ULANG PACKING</b>",
                    "━━━━━━━━━━━━━━━━━━━━━━",
                    f"📅 <i>Tanggal: {tgl_display} • Update: {now_wita.strftime('%H:%M')} WITA</i>\n"
                ]

            paket_sub = f" ({total_resi_paket} resi + {total_manual_orders} order teks)" if total_manual_orders > 0 and total_resi_paket > 0 else ""
            msg_lines.extend([
                f"📮 <b>TOTAL PENGIRIMAN HARI INI: {total_pengiriman} paket</b>{paket_sub}",
                f"📦 <b>Total Barang Keluar:</b> <b>{total_keluar_pcs} pcs</b> <i>({total_transaksi_mutasi} baris mutasi)</i>",
            ])
            if total_resi_paket > 0:
                msg_lines.append(
                    f"🖨️ <b>Status Resi:</b> ✅ Sudah Dicetak: <b>{printed_count}</b> | ⏳ Belum Dicetak: <b>{unprinted_count}</b>"
                )
            msg_lines.append("")

            # Rincian Per Ekspedisi (Urut terbanyak)
            if courier_stats:
                msg_lines.append("🚛 <b>RINCIAN PER EKSPEDISI (HITUNG ULANG PICKUP):</b>")
                sorted_couriers = sorted(courier_stats.items(), key=lambda x: x[1]["total"], reverse=True)
                svc_order = ["INSTANT", "SAMEDAY", "NEXT DAY", "REGULER", "HEMAT", "KARGO"]
                for c_name, c_info in sorted_couriers:
                    svc_dict = c_info["services"]
                    svc_parts = [f"{s.title()}: {svc_dict[s]}" for s in svc_order if svc_dict.get(s, 0) > 0]
                    svc_str = f" <i>({', '.join(svc_parts)})</i>" if svc_parts else ""
                    cetak_note = ""
                    if c_info["unprinted"] > 0:
                        cetak_note = f" — ⏳ {c_info['unprinted']} blm cetak"
                    msg_lines.append(f"• <b>{c_name}:</b> <b>{c_info['total']} paket</b>{svc_str}{cetak_note}")
                msg_lines.append("")

            # Rincian Layanan Pengiriman
            svc_lines = []
            svc_labels = [
                ("INSTANT", "⚡", "Instant"),
                ("SAMEDAY", "🕒", "Sameday"),
                ("NEXT DAY", "🚀", "Next Day"),
                ("REGULER", "🚚", "Reguler"),
                ("HEMAT", "🏷️", "Hemat"),
                ("KARGO", "🚛", "Kargo")
            ]
            for key, icon, label in svc_labels:
                cnt = shipping_counts.get(key, 0)
                if cnt > 0:
                    svc_lines.append(f"• {icon} <b>{label}:</b> {cnt} paket")

            if svc_lines:
                msg_lines.append("🚚 <b>Rincian Layanan Pengiriman:</b>")
                msg_lines.extend(svc_lines)
                msg_lines.append("")

            if detail_keluar:
                msg_lines.append("📋 <b>Rincian Barang Keluar (Cek Isi Packing):</b>")
                sorted_items = sorted(detail_keluar.items(), key=lambda x: x[1]["qty"], reverse=True)
                for sku, data in sorted_items:
                    msg_lines.append(f"• <b>[{sku}]</b> {data['nama']}: <b>{data['qty']} pcs</b>")
            else:
                msg_lines.append("<i>(Belum ada pengiriman / mutasi barang keluar yang tercatat hari ini)</i>")

            if unprinted_count > 0:
                msg_lines.append(f"\n⚠️ <b>Catatan Packing:</b> Masih ada <b>{unprinted_count} resi</b> berstatus <i>Belum Dicetak</i> di antrian. Pastikan cek ulang sebelum tutup packing.")

            if retur_layak_pcs > 0 or retur_rusak_pcs > 0:
                ret_parts = []
                if retur_layak_pcs > 0:
                    ret_parts.append(f"✅ Layak Jual (+Stok): <b>{retur_layak_pcs} pcs</b>")
                if retur_rusak_pcs > 0:
                    ret_parts.append(f"❌ Rusak/Cacat: <b>{retur_rusak_pcs} pcs</b>")
                msg_lines.append(f"\n↩️ <b>Retur / Batal Hari Ini:</b> {' | '.join(ret_parts)}")

            deadline_block = self.get_deadline_and_unprinted_summary(compact=True)
            if deadline_block:
                msg_lines.append("")
                msg_lines.append(deadline_block)

            if is_closing:
                msg_lines.append("\n━━━━━━━━━━━━━━━━━━━━━━")
                msg_lines.append("📌 <b>Informasi Jam Operasional:</b>")
                msg_lines.append("• Layanan packing & input resi hari ini telah <b>resmi selesai</b>.")
                msg_lines.append("• Resi atau orderan yang masuk setelah jam 18:00 WITA (17:00 WIB) tetap dicatat otomatis oleh bot, dan dijadwalkan dipacking pada kloter pertama besok pagi mulai pukul 08:00 WITA.")
                msg_lines.append("\n🙏 <i>Terima kasih atas dedikasi dan kerja keras seluruh seller & tim logistik hari ini! 🚀</i>")
            else:
                msg_lines.append("\n━━━━━━━━━━━━━━━━━━━━━━")
                msg_lines.append("💡 <i>Cocokkan jumlah paket fisik per ekspedisi di atas sebelum serah-terima kurir pickup.</i>")

            return "\n".join(msg_lines)

        return self._execute_with_retry(_recap)

    def get_evening_recap_text(self, target_date: Optional[str] = None) -> str:
        return self.get_packing_recap_text(target_date=target_date, is_closing=True)

    def get_leaderboard_text(self, target_date: Optional[str] = None) -> str:
        """Menghasilkan teks ranking leaderboard seller pengirim resi terbanyak hari ini beserta rincian produk."""
        def _leaderboard():
            nonlocal target_date
            if not target_date:
                target_date = datetime.now().strftime("%Y-%m-%d")

            try:
                ws_mutasi = self.get_worksheet(self.TAB_MUTASI)
                records = ws_mutasi.get_all_values()
            except gspread.exceptions.WorksheetNotFound:
                return "Belum ada catatan transaksi di Riwayat_Mutasi."

            seller_stats = {}
            shipping_counts = {
                "INSTANT": 0,
                "SAMEDAY": 0,
                "NEXT DAY": 0,
                "REGULER": 0,
                "HEMAT": 0,
                "KARGO": 0
            }
            for row in records[1:]:
                if len(row) >= 8:
                    row_tgl = row[1].strip()
                    if target_date in row_tgl or row_tgl.startswith(target_date):
                        tipe = row[2].strip().upper()
                        if tipe == "KELUAR":
                            pengirim = row[7].strip() or "Seller Lapangan"
                            try:
                                qty = int(row[5])
                            except ValueError:
                                qty = 1

                            ket = row[8].strip() if len(row) > 8 else ""
                            m_resi = re.search(r'Resi:\s*\[?([A-Za-z0-9_-]+)\]?', ket)
                            resi_key = m_resi.group(1) if m_resi else f"order_{row[0]}"

                            svc = parse_shipping_service_from_keterangan(ket)
                            shipping_counts[svc] = shipping_counts.get(svc, 0) + 1

                            sku = row[3].strip().upper() if len(row) > 3 else ""
                            nama = row[4].strip() if len(row) > 4 else sku
                            if not nama:
                                nama = sku or "Produk"

                            if pengirim not in seller_stats:
                                seller_stats[pengirim] = {"resi_set": set(), "total_pcs": 0, "items": {}}
                            seller_stats[pengirim]["resi_set"].add(resi_key)
                            seller_stats[pengirim]["total_pcs"] += qty

                            item_key = (sku, nama)
                            seller_stats[pengirim]["items"][item_key] = seller_stats[pengirim]["items"].get(item_key, 0) + qty

            if not seller_stats:
                tgl_str = datetime.now().strftime("%d %B %Y")
                return f"🏆 <b>LEADERBOARD SELLER GUDANG:</b>\n━━━━━━━━━━━━━━━━━━━━━━\n<i>Belum ada catatan order/resi keluar pada tanggal {tgl_str}.</i>"

            sorted_sellers = sorted(
                seller_stats.items(),
                key=lambda x: (len(x[1]["resi_set"]), x[1]["total_pcs"]),
                reverse=True
            )

            medals = ["🥇", "🥈", "🥉"]
            lines = [
                "🏆 <b>LEADERBOARD PENGIRIMAN SELLER HARI INI:</b>",
                "━━━━━━━━━━━━━━━━━━━━━━",
                f"📅 <i>Tanggal: {datetime.now().strftime('%d %B %Y')}</i>\n"
            ]

            total_semua_resi = sum(len(d["resi_set"]) for d in seller_stats.values())
            total_semua_pcs = sum(d["total_pcs"] for d in seller_stats.values())

            for idx, (seller, data) in enumerate(sorted_sellers, 1):
                badge = medals[idx-1] if idx <= 3 else f"<b>{idx}.</b>"
                resi_cnt = len(data["resi_set"])
                pcs_cnt = data["total_pcs"]
                lines.append(f"{badge} <b>{seller}</b>: <b>{resi_cnt} resi</b> <i>({pcs_cnt} pcs)</i>")

                if data.get("items"):
                    sorted_items = sorted(data["items"].items(), key=lambda it: it[1], reverse=True)
                    item_parts = [f"{nama} (<b>{qty}</b>)" for (sku, nama), qty in sorted_items]
                    lines.append(f"   └ 📦 <i>{', '.join(item_parts)}</i>")

            svc_summary = []
            if shipping_counts.get("INSTANT", 0) > 0:
                svc_summary.append(f"⚡ Instant ({shipping_counts['INSTANT']})")
            if shipping_counts.get("SAMEDAY", 0) > 0:
                svc_summary.append(f"🕒 Sameday ({shipping_counts['SAMEDAY']})")
            if shipping_counts.get("NEXT DAY", 0) > 0:
                svc_summary.append(f"🚀 Next Day ({shipping_counts['NEXT DAY']})")
            if shipping_counts.get("REGULER", 0) > 0:
                svc_summary.append(f"🚚 Reguler ({shipping_counts['REGULER']})")
            if shipping_counts.get("HEMAT", 0) > 0:
                svc_summary.append(f"🏷️ Hemat ({shipping_counts['HEMAT']})")
            if shipping_counts.get("KARGO", 0) > 0:
                svc_summary.append(f"🚛 Kargo ({shipping_counts['KARGO']})")

            lines.append("\n━━━━━━━━━━━━━━━━━━━━━━")
            lines.append(f"🔥 <b>Total Hari Ini:</b> {total_semua_resi} resi ({total_semua_pcs} pcs terkirim).")
            if svc_summary:
                lines.append(f"🚚 <b>Layanan:</b> {', '.join(svc_summary)}")
            lines.append("💡 <i>Ketik <code>/seller &lt;nama&gt;</code> untuk rincian detail resi & barang per seller.</i>")
            return "\n".join(lines)

        return self._execute_with_retry(_leaderboard)

    def get_seller_detail_text(self, seller_query: Optional[str] = None, target_date: Optional[str] = None) -> str:
        """Menampilkan rincian barang keluar dan nomor resi untuk seller tertentu atau seluruh seller."""
        def _seller_detail():
            nonlocal target_date
            if not target_date:
                target_date = datetime.now().strftime("%Y-%m-%d")

            try:
                ws_mutasi = self.get_worksheet(self.TAB_MUTASI)
                records = ws_mutasi.get_all_values()
            except gspread.exceptions.WorksheetNotFound:
                return "Belum ada catatan transaksi di Riwayat_Mutasi."

            seller_stats = {}
            for row in records[1:]:
                if len(row) >= 8:
                    row_tgl = row[1].strip()
                    if target_date in row_tgl or row_tgl.startswith(target_date):
                        tipe = row[2].strip().upper()
                        if tipe == "KELUAR":
                            pengirim = row[7].strip() or "Seller Lapangan"
                            try:
                                qty = int(row[5])
                            except ValueError:
                                qty = 1

                            ket = row[8].strip() if len(row) > 8 else ""
                            m_resi = re.search(r'Resi:\s*\[?([A-Za-z0-9_-]+)\]?', ket)
                            resi_key = m_resi.group(1) if m_resi else f"order_{row[0]}"

                            sku = row[3].strip().upper() if len(row) > 3 else ""
                            nama = row[4].strip() if len(row) > 4 else sku
                            if not nama:
                                nama = sku or "Produk"

                            if pengirim not in seller_stats:
                                seller_stats[pengirim] = {
                                    "resi_set": set(),
                                    "total_pcs": 0,
                                    "items": {},
                                    "resi_map": {}
                                }
                            seller_stats[pengirim]["resi_set"].add(resi_key)
                            seller_stats[pengirim]["total_pcs"] += qty

                            item_key = (sku, nama)
                            seller_stats[pengirim]["items"][item_key] = seller_stats[pengirim]["items"].get(item_key, 0) + qty

                            if resi_key not in seller_stats[pengirim]["resi_map"]:
                                seller_stats[pengirim]["resi_map"][resi_key] = []
                            seller_stats[pengirim]["resi_map"][resi_key].append(f"{nama} ({qty} pcs)")

            tgl_str = datetime.now().strftime("%d %B %Y")
            if not seller_stats:
                return f"📦 <b>DATA BARANG KELUAR PER SELLER:</b>\n━━━━━━━━━━━━━━━━━━━━━━\n<i>Belum ada catatan transaksi keluar pada tanggal {tgl_str}.</i>"

            # Jika ada filter seller_query
            if seller_query:
                q = seller_query.strip().lower()
                matched = [s for s in seller_stats.keys() if q in s.lower()]
                if not matched:
                    avail = ", ".join(f"<code>{s}</code>" for s in seller_stats.keys())
                    return (
                        f"🔍 <b>Seller '{seller_query}' Tidak Ditemukan:</b>\n"
                        f"Tidak ada pengiriman untuk '{seller_query}' pada tanggal {tgl_str}.\n\n"
                        f"Seller yang tercatat aktif hari ini:\n{avail}\n\n"
                        f"<i>Ketik <code>/seller &lt;nama&gt;</code> dengan nama yang sesuai.</i>"
                    )

                lines = []
                for s_name in matched[:2]:
                    data = seller_stats[s_name]
                    resi_cnt = len(data["resi_set"])
                    pcs_cnt = data["total_pcs"]
                    lines.append(f"👤 <b>RINCIAN BARANG SELLER: {s_name}</b>")
                    lines.append("━━━━━━━━━━━━━━━━━━━━━━")
                    lines.append(f"📅 <i>Tanggal: {tgl_str}</i>")
                    lines.append(f"📦 <b>Total Pengiriman:</b> {resi_cnt} resi ({pcs_cnt} pcs)\n")

                    lines.append("🏷️ <b>Barang yang Laku / Keluar:</b>")
                    sorted_items = sorted(data["items"].items(), key=lambda it: it[1], reverse=True)
                    for (sku, nama), qty in sorted_items:
                        lines.append(f"  • [{sku}] <b>{nama}</b>: <b>{qty} pcs</b>")

                    lines.append("\n📋 <b>Daftar Resi Kurir:</b>")
                    for r_num, items in list(data["resi_map"].items())[:20]:
                        lines.append(f"  • <code>{r_num}</code>: {', '.join(items)}")
                    if len(data["resi_map"]) > 20:
                        lines.append(f"  <i>...dan {len(data['resi_map']) - 20} resi lainnya.</i>")
                    lines.append("")
                return "\n".join(lines).strip()

            # Rekap seluruh seller dengan rincian barang keluar
            sorted_sellers = sorted(
                seller_stats.items(),
                key=lambda x: (len(x[1]["resi_set"]), x[1]["total_pcs"]),
                reverse=True
            )

            lines = [
                "👥 <b>REKAP BARANG KELUAR PER SELLER HARI INI:</b>",
                "━━━━━━━━━━━━━━━━━━━━━━",
                f"📅 <i>Tanggal: {tgl_str}</i>\n"
            ]

            for idx, (seller, data) in enumerate(sorted_sellers, 1):
                resi_cnt = len(data["resi_set"])
                pcs_cnt = data["total_pcs"]
                lines.append(f"<b>{idx}. {seller}</b> — {resi_cnt} resi ({pcs_cnt} pcs):")
                sorted_items = sorted(data["items"].items(), key=lambda it: it[1], reverse=True)
                for (sku, nama), qty in sorted_items:
                    lines.append(f"   • [{sku}] {nama}: <b>{qty} pcs</b>")
                lines.append("")

            lines.append("━━━━━━━━━━━━━━━━━━━━━━")
            lines.append("💡 <i>Ketik <code>/seller &lt;nama&gt;</code> untuk melihat detail resi seller tertentu.</i>")
            return "\n".join(lines)

        return self._execute_with_retry(_seller_detail)

    def get_leaderboard_data(self, target_date: Optional[str] = None) -> Dict[str, Any]:
        """Mengambil data leaderboard seller dalam format JSON untuk Web App."""
        def _get():
            nonlocal target_date
            if not target_date:
                target_date = datetime.now().strftime("%Y-%m-%d")

            try:
                ws_mutasi = self.get_worksheet(self.TAB_MUTASI)
                records = ws_mutasi.get_all_values()
            except Exception:
                return {"status": "ok", "date": datetime.now().strftime("%d %B %Y"), "sellers": []}

            seller_stats = {}
            shipping_stats = {
                "INSTANT": 0,
                "SAMEDAY": 0,
                "NEXT DAY": 0,
                "REGULER": 0,
                "HEMAT": 0,
                "KARGO": 0
            }
            for row in records[1:]:
                if len(row) >= 8:
                    row_tgl = row[1].strip()
                    if target_date in row_tgl or row_tgl.startswith(target_date):
                        tipe = row[2].strip().upper()
                        if tipe == "KELUAR":
                            pengirim = row[7].strip() or "Seller Lapangan"
                            try:
                                qty = int(row[5])
                            except ValueError:
                                qty = 1

                            ket = row[8].strip() if len(row) > 8 else ""
                            m_resi = re.search(r'Resi:\s*\[?([A-Za-z0-9_-]+)\]?', ket)
                            resi_key = m_resi.group(1) if m_resi else f"order_{row[0]}"

                            svc = parse_shipping_service_from_keterangan(ket)
                            shipping_stats[svc] = shipping_stats.get(svc, 0) + 1

                            sku = row[3].strip().upper() if len(row) > 3 else ""
                            nama = row[4].strip() if len(row) > 4 else sku
                            if not nama:
                                nama = sku or "Produk"

                            if pengirim not in seller_stats:
                                seller_stats[pengirim] = {"resi_set": set(), "total_pcs": 0, "items": {}}
                            seller_stats[pengirim]["resi_set"].add(resi_key)
                            seller_stats[pengirim]["total_pcs"] += qty

                            item_key = (sku, nama)
                            seller_stats[pengirim]["items"][item_key] = seller_stats[pengirim]["items"].get(item_key, 0) + qty

            sorted_sellers = sorted(
                seller_stats.items(),
                key=lambda x: (len(x[1]["resi_set"]), x[1]["total_pcs"]),
                reverse=True
            )

            result_sellers = []
            for seller, data in sorted_sellers:
                sorted_items = sorted(data["items"].items(), key=lambda it: it[1], reverse=True)
                items_list = [
                    {"sku": sku, "nama": nama, "qty": qty}
                    for (sku, nama), qty in sorted_items
                ]
                result_sellers.append({
                    "name": seller,
                    "resi": len(data["resi_set"]),
                    "pcs": data["total_pcs"],
                    "items": items_list
                })

            return {
                "status": "ok",
                "date": datetime.now().strftime("%d %B %Y"),
                "sellers": result_sellers,
                "shipping_stats": shipping_stats
            }

        return self._execute_with_retry(_get)

    def get_all_products_list(self, force_refresh: bool = False) -> List[Dict[str, Any]]:
        """Mengambil daftar seluruh SKU dan sisa stok untuk Web App & Tombol Native (Cached)."""
        now = time.time()
        if not force_refresh and self._stok_cache is not None and (now - self._stok_cache_time) < 20:
            master_map = self._get_master_map()
            min_map = self._get_min_stok_map()
            return [
                {"sku": sku, "nama": master_map.get(sku, "-"), "qty": qty, "min_stok": min_map.get(sku, self.DEFAULT_MIN_STOK)}
                for sku, qty in self._stok_cache.items()
            ]

        def _get():
            ws_stok = self.get_worksheet(self.TAB_STOK)
            stok_records = ws_stok.get_all_values()

            master_map = self._get_master_map()
            min_map = self._get_min_stok_map()

            items = []
            new_stok_map = {}
            for r in stok_records[1:]:
                if len(r) >= 2 and r[0].strip():
                    sku = r[0].strip().upper()
                    try:
                        qty = int(r[1]) if r[1].strip() else 0
                    except ValueError:
                        qty = 0
                    new_stok_map[sku] = qty
                    items.append({
                        "sku": sku,
                        "nama": master_map.get(sku, "-"),
                        "qty": qty,
                        "min_stok": min_map.get(sku, self.DEFAULT_MIN_STOK)
                    })

            self._stok_cache = new_stok_map
            self._stok_cache_time = now
            return items

        return self._execute_with_retry(_get)

    def export_excel_bytes(self, target_date: Optional[str] = None) -> Tuple[bytes, str, int, int, int]:
        def _export():
            nonlocal target_date
            if not target_date:
                target_date = datetime.now().strftime("%Y-%m-%d")

            now = datetime.now()
            tgl_display = now.strftime("%d %B %Y")

            ws_mutasi_sheet = self.get_worksheet(self.TAB_MUTASI)
            mutasi_records = ws_mutasi_sheet.get_all_values()

            ws_stok_sheet = self.get_worksheet(self.TAB_STOK)
            stok_records = ws_stok_sheet.get_all_values()

            ws_master_sheet = self.get_worksheet(self.TAB_MASTER)
            master_records = ws_master_sheet.get_all_values()
            nama_map = {r[0].strip().upper(): r[1].strip() for r in master_records[1:] if len(r) >= 2}

            wb = openpyxl.Workbook()

            font_title = Font(name="Segoe UI", size=13, bold=True, color="FFFFFF")
            fill_title = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
            font_header = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
            fill_header = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
            font_body = Font(name="Segoe UI", size=10)
            fill_zebra = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
            thin_border = Border(
                left=Side(style='thin', color='D0D7DE'),
                right=Side(style='thin', color='D0D7DE'),
                top=Side(style='thin', color='D0D7DE'),
                bottom=Side(style='thin', color='D0D7DE')
            )

            # TAB 1: MUTASI GUDANG
            ws1 = wb.active
            ws1.title = "Mutasi Gudang"
            ws1.views.sheetView[0].showGridLines = True

            ws1.merge_cells("A1:J1")
            ws1["A1"] = f"LAPORAN OPERASIONAL & MUTASI GUDANG ({tgl_display})"
            ws1["A1"].font = font_title
            ws1["A1"].fill = fill_title
            ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
            ws1.row_dimensions[1].height = 38

            headers_mutasi = [
                "No", "Timestamp", "Tanggal", "Tipe", "Kode SKU",
                "Nama Barang", "Qty (pcs)", "Sisa Stok", "Pengirim", "Keterangan"
            ]
            ws1.row_dimensions[3].height = 25
            for c_idx, h in enumerate(headers_mutasi, 1):
                cell = ws1.cell(row=3, column=c_idx, value=h)
                cell.font = font_header
                cell.fill = fill_header
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin_border

            row_pos = 4
            total_keluar = 0
            total_masuk = 0
            filtered_count = 0

            for r in mutasi_records[1:]:
                tipe = r[2] if len(r) > 2 else ""
                try:
                    qty = int(r[5]) if len(r) > 5 else 0
                except ValueError:
                    qty = 0

                if tipe.upper() == "KELUAR":
                    total_keluar += qty
                elif tipe.upper() in ["MASUK", "OPNAME"]:
                    total_masuk += qty

                filtered_count += 1
                row_vals = [
                    filtered_count,
                    r[0] if len(r) > 0 else "",
                    r[1] if len(r) > 1 else "",
                    tipe,
                    r[3] if len(r) > 3 else "",
                    r[4] if len(r) > 4 else "",
                    qty,
                    r[6] if len(r) > 6 else "",
                    r[7] if len(r) > 7 else "",
                    r[8] if len(r) > 8 else "",
                ]

                row_fill = fill_zebra if filtered_count % 2 == 0 else None
                for c_idx, val in enumerate(row_vals, 1):
                    cell = ws1.cell(row=row_pos, column=c_idx, value=val)
                    cell.font = font_body
                    cell.border = thin_border
                    if row_fill:
                        cell.fill = row_fill
                    cell.alignment = Alignment(
                        horizontal="center" if c_idx in (1, 2, 3, 4, 5, 7, 8) else "left",
                        vertical="center"
                    )
                row_pos += 1

            for col in ws1.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                col_letter = get_column_letter(col[0].column)
                ws1.column_dimensions[col_letter].width = max(max_len + 3, 11)

            # TAB 2: STOK BARANG TERKINI
            ws2 = wb.create_sheet(title="Stok Gudang Terkini")
            ws2.views.sheetView[0].showGridLines = True

            ws2.merge_cells("A1:E1")
            ws2["A1"] = f"MASTER SISA STOK GUDANG TERKINI ({tgl_display})"
            ws2["A1"].font = font_title
            ws2["A1"].fill = fill_title
            ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
            ws2.row_dimensions[1].height = 38

            stok_headers = ["No", "Kode SKU", "Nama Produk Standar", "Sisa Stok (pcs)", "Status"]
            ws2.row_dimensions[3].height = 25
            for c_idx, h in enumerate(stok_headers, 1):
                cell = ws2.cell(row=3, column=c_idx, value=h)
                cell.font = font_header
                cell.fill = fill_header
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin_border

            danger_fill = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
            warning_fill = PatternFill(start_color="FCF3CF", end_color="FCF3CF", fill_type="solid")
            ok_fill = PatternFill(start_color="D4EFDF", end_color="D4EFDF", fill_type="solid")

            r2_pos = 4
            for idx, r in enumerate(stok_records[1:], 1):
                sku = r[0].strip().upper() if len(r) > 0 else ""
                try:
                    sisa = int(r[1]) if len(r) > 1 and r[1].strip() else 0
                except ValueError:
                    sisa = 0
                nama = nama_map.get(sku, "-")

                if sisa == 0:
                    status = "HABIS"
                    status_fill = danger_fill
                elif sisa < 10:
                    status = "KRITIS (< 10)"
                    status_fill = warning_fill
                else:
                    status = "AMAN"
                    status_fill = ok_fill

                r_vals = [idx, sku, nama, sisa, status]
                for c_idx, val in enumerate(r_vals, 1):
                    cell = ws2.cell(row=r2_pos, column=c_idx, value=val)
                    cell.font = font_body
                    cell.border = thin_border
                    if c_idx == 5:
                        cell.fill = status_fill
                        cell.font = Font(name="Segoe UI", size=10, bold=True)
                    cell.alignment = Alignment(
                        horizontal="center" if c_idx in (1, 2, 4, 5) else "left",
                        vertical="center"
                    )
                r2_pos += 1

            for col in ws2.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                col_letter = get_column_letter(col[0].column)
                ws2.column_dimensions[col_letter].width = max(max_len + 3, 12)

            buf = io.BytesIO()
            wb.save(buf)
            buf.seek(0)
            data_bytes = buf.getvalue()
            filename = f"Laporan_Gudang_{now.strftime('%d%b%Y')}.xlsx"

            return data_bytes, filename, total_keluar, total_masuk, filtered_count

        return self._execute_with_retry(_export)

    def get_laporan_mutasi(self, target_date: Optional[str] = None) -> str:
        def _laporan():
            nonlocal target_date
            if not target_date:
                target_date = datetime.now().strftime("%Y-%m-%d")

            try:
                ws_mutasi = self.get_worksheet(self.TAB_MUTASI)
                mutasi_records = ws_mutasi.get_all_values()
            except gspread.exceptions.WorksheetNotFound:
                return "Belum ada data di tab Riwayat_Mutasi."

            total_keluar = 0
            total_masuk = 0
            detail_keluar: Dict[str, Dict[str, Any]] = {}
            detail_masuk: Dict[str, Dict[str, Any]] = {}
            shipping_counts = {
                "INSTANT": 0,
                "SAMEDAY": 0,
                "NEXT DAY": 0,
                "REGULER": 0,
                "HEMAT": 0,
                "KARGO": 0
            }

            for row in mutasi_records[1:]:
                if len(row) >= 6:
                    row_tanggal = row[1].strip()
                    if target_date in row_tanggal or row_tanggal.startswith(target_date):
                        tipe = row[2].strip().upper()
                        sku = row[3].strip().upper()
                        nama = row[4].strip()
                        try:
                            qty = int(row[5])
                        except ValueError:
                            qty = 0

                        if tipe == "KELUAR":
                            total_keluar += qty
                            if sku not in detail_keluar:
                                detail_keluar[sku] = {"nama": nama, "qty": 0}
                            detail_keluar[sku]["qty"] += qty

                            ket = row[8].strip() if len(row) > 8 else ""
                            svc = parse_shipping_service_from_keterangan(ket)
                            shipping_counts[svc] = shipping_counts.get(svc, 0) + 1
                        elif tipe in ["MASUK", "OPNAME"]:
                            total_masuk += qty
                            if sku not in detail_masuk:
                                detail_masuk[sku] = {"nama": nama, "qty": 0}
                            detail_masuk[sku]["qty"] += qty

            ws_stok = self.get_worksheet(self.TAB_STOK)
            stok_records = ws_stok.get_all_values()
            low_stock_items = []
            for row in stok_records[1:]:
                if len(row) >= 2 and row[0].strip():
                    sku = row[0].strip().upper()
                    try:
                        sisa = int(row[1])
                        if sisa < self.get_min_stok(sku):
                            low_stock_items.append((sku, sisa))
                    except ValueError:
                        pass

            tgl_tampil = target_date
            try:
                tgl_tampil = datetime.strptime(target_date, "%Y-%m-%d").strftime("%d %B %Y")
            except Exception:
                pass

            report_lines = [
                f"📊 <b>REKAP LAPORAN GUDANG ({tgl_tampil})</b>",
                "━━━━━━━━━━━━━━━━━━━━━━",
                f"🔻 <b>TOTAL BARANG KELUAR: {total_keluar} pcs</b>"
            ]

            # Rincian Layanan Pengiriman
            svc_lines = []
            if shipping_counts.get("INSTANT", 0) > 0:
                svc_lines.append(f"  • ⚡ Instant: <b>{shipping_counts['INSTANT']} paket</b>")
            if shipping_counts.get("SAMEDAY", 0) > 0:
                svc_lines.append(f"  • 🕒 Sameday: <b>{shipping_counts['SAMEDAY']} paket</b>")
            if shipping_counts.get("NEXT DAY", 0) > 0:
                svc_lines.append(f"  • 🚀 Next Day: <b>{shipping_counts['NEXT DAY']} paket</b>")
            if shipping_counts.get("REGULER", 0) > 0:
                svc_lines.append(f"  • 🚚 Reguler: <b>{shipping_counts['REGULER']} paket</b>")
            if shipping_counts.get("HEMAT", 0) > 0:
                svc_lines.append(f"  • 🏷️ Hemat: <b>{shipping_counts['HEMAT']} paket</b>")
            if shipping_counts.get("KARGO", 0) > 0:
                svc_lines.append(f"  • 🚛 Kargo: <b>{shipping_counts['KARGO']} paket</b>")

            if svc_lines:
                report_lines.append("🚚 <b>Layanan Pengiriman:</b>")
                report_lines.extend(svc_lines)
                report_lines.append("")

            if detail_keluar:
                for sku, data in detail_keluar.items():
                    report_lines.append(f"  • [{sku}] {data['nama']}: <b>{data['qty']} pcs</b>")
            else:
                report_lines.append("  <i>(Belum ada barang keluar pada tanggal ini)</i>")

            report_lines.append("")
            report_lines.append(f"🔺 <b>TOTAL BARANG MASUK (RESTOK / OPNAME): {total_masuk} pcs</b>")
            if detail_masuk:
                for sku, data in detail_masuk.items():
                    report_lines.append(f"  • [{sku}] {data['nama']}: <b>+{data['qty']} pcs</b>")
            else:
                report_lines.append("  <i>(Belum ada restok masuk pada tanggal ini)</i>")

            if low_stock_items:
                report_lines.append("")
                report_lines.append("⚠️ <b>PERINGATAN STOK MENIPIS (&lt; 10 pcs):</b>")
                for sku, sisa in low_stock_items[:5]:
                    report_lines.append(f"  • [{sku}]: sisa <b>{sisa} pcs</b>")

            report_lines.append("━━━━━━━━━━━━━━━━━━━━━━")
            report_lines.append("<i>💡 Ketik /export untuk download laporan Excel lengkap.</i>")

            return "\n".join(report_lines)

        return self._execute_with_retry(_laporan)

    def get_stok_overview(self, search_query: Optional[str] = None) -> str:
        items = self.get_all_products_list()
        if not items:
            return "Belum ada data stok barang."

        lines = ["📦 <b>STATUS SISA STOK GUDANG (PUSAT):</b>", "━━━━━━━━━━━━━━━━━━━━━━"]
        count = 0
        for item in items:
            sku = item["sku"]
            nama = item["nama"]
            qty = item["qty"]
            min_s = item.get("min_stok", self.DEFAULT_MIN_STOK)
            if search_query:
                sq = search_query.lower()
                if sq not in sku.lower() and sq not in nama.lower():
                    continue
            warn = f" ⚠️<i>(Min {min_s})</i>" if qty < min_s else ""
            lines.append(f"• <b>[{sku}]</b> {nama}: <b>{qty} pcs</b>{warn}")
            count += 1

        if count == 0 and search_query:
            return f"Tidak ditemukan barang dengan kata kunci '{search_query}'."

        lines.append("━━━━━━━━━━━━━━━━━━━━━━")
        return "\n".join(lines)

    def append_kamus_alias(self, nama_asli_seller: str, kode_sku: str) -> bool:
        def _append():
            clean_nama = nama_asli_seller.strip()
            clean_sku = kode_sku.strip().upper()
            if not clean_nama or not clean_sku:
                return False

            # Cegah menyimpan judul listing combo/ambigu (yang menyebut >= 2 produk Master berbeda) ke Kamus_Alias
            master_map = self._get_master_map()
            matched_master_skus = find_master_skus_in_text(clean_nama, master_map)
            if len(matched_master_skus) >= 2:
                logger.info(
                    f"Alias combo/ambigu ({matched_master_skus}) tidak disimpan otomatis ke Kamus_Alias: '{clean_nama[:80]}'"
                )
                return False

            # Cegah duplikasi baris yang sudah tersimpan di Kamus_Alias
            clean_low = clean_nama.lower()
            for existing_alias, _existing_sku in self._get_kamus_aliases():
                if existing_alias == clean_low:
                    return False

            ws = self.get_worksheet(self.TAB_KAMUS)
            ws.append_row([clean_nama, clean_sku])
            self._kamus_cache = None
            logger.info(f"Data baru diappend ke Kamus_Alias: ['{clean_nama}', '{clean_sku}']")
            return True

        return self._execute_with_retry(_append)

    @staticmethod
    def _row_to_queue_item(row_idx: int, row: List[str]) -> Dict[str, Any]:
        return {
            "row_idx": row_idx,
            "queue_id": row[0].strip(),
            "timestamp": row[1].strip() if len(row) > 1 else "",
            "tanggal": row[2].strip() if len(row) > 2 else "",
            "chat_id": row[3].strip() if len(row) > 3 else "",
            "pengirim": row[4].strip() if len(row) > 4 else "",
            "file_id": row[5].strip() if len(row) > 5 else "",
            "mime_type": row[6].strip() if len(row) > 6 else "",
            "file_name": row[7].strip() if len(row) > 7 else "",
            "no_resi": row[8].strip() if len(row) > 8 else "",
            "layanan": (row[9].strip().upper() if len(row) > 9 else "REGULER") or "REGULER",
            "kurir": row[10].strip() if len(row) > 10 else "",
            "items_summary": row[11].strip() if len(row) > 11 else "",
            "jml_halaman": int(row[12]) if len(row) > 12 and row[12].isdigit() else 1,
            "halaman_label": int(row[13]) if len(row) > 13 and row[13].isdigit() else 1,
            "status_cetak": (row[14].strip().upper() if len(row) > 14 else "BELUM") or "BELUM",
            "orig_msg_id": int(row[15]) if len(row) > 15 and row[15].strip().isdigit() else None,
            "bot_msg_id": int(row[16]) if len(row) > 16 and row[16].strip().isdigit() else None,
            "printed_by": row[17].strip() if len(row) > 17 else "",
            "batas_kirim": row[18].strip() if len(row) > 18 else ""
        }

    def add_print_queue_item(
        self,
        chat_id: int,
        pengirim: str,
        file_id: str,
        mime_type: str,
        file_name: str,
        no_resi: str,
        layanan: str,
        kurir: str,
        items_summary: str,
        jml_halaman: int = 1,
        halaman_label: int = 1,
        queue_id: Optional[str] = None,
        orig_msg_id: Optional[int] = None,
        bot_msg_id: Optional[int] = None,
        batas_kirim: str = ""
    ) -> Optional[str]:
        """Menyimpan metadata, Telegram file_id, & ID pesan resi ke Tab Antrian_Cetak."""
        if not file_id:
            return None

        queue_id = (queue_id or ("Q" + uuid.uuid4().hex[:7].upper())).strip().upper()

        def _add():
            try:
                ws = self.get_worksheet(self.TAB_ANTRIAN_CETAK)
                if ws.col_count < 19:
                    ws.add_cols(19 - ws.col_count)
            except gspread.exceptions.WorksheetNotFound:
                ws = self.spreadsheet.add_worksheet(title=self.TAB_ANTRIAN_CETAK, rows=1000, cols=19)
                self._worksheets[self.TAB_ANTRIAN_CETAK] = ws
                ws.append_row([
                    "Queue_ID", "Timestamp", "Tanggal", "Chat_ID", "Pengirim",
                    "File_ID", "Mime_Type", "File_Name", "No_Resi", "Layanan",
                    "Kurir", "Ringkasan_Barang", "Jml_Halaman", "Halaman_Label", "Status_Cetak",
                    "Orig_Msg_ID", "Bot_Msg_ID", "Printed_By", "Batas_Kirim"
                ])

            now_wita = datetime.now(timezone(timedelta(hours=8)))
            ws.append_row([
                queue_id,
                now_wita.strftime("%d/%m/%Y %H:%M:%S"),
                now_wita.strftime("%Y-%m-%d"),
                str(chat_id),
                pengirim.strip(),
                file_id.strip(),
                mime_type.strip(),
                file_name.strip(),
                no_resi.strip(),
                layanan.strip().upper(),
                kurir.strip(),
                items_summary.strip(),
                int(jml_halaman or 1),
                int(halaman_label or 1),
                "BELUM",
                str(orig_msg_id or ""),
                str(bot_msg_id or ""),
                "",
                (batas_kirim or "").strip()
            ])
            return queue_id

        try:
            return self._execute_with_retry(_add)
        except Exception as e:
            logger.warning(f"Gagal menambah item ke Antrian_Cetak: {e}")
            return None

    def get_print_queue_items(
        self,
        target_date: Optional[str] = None,
        only_unprinted: bool = False
    ) -> List[Dict[str, Any]]:
        """Mengambil daftar resi yang masuk antrian cetak pada tanggal tertentu."""
        def _get():
            nonlocal target_date
            if not target_date:
                target_date = datetime.now(timezone(timedelta(hours=8))).strftime("%Y-%m-%d")

            try:
                ws = self.get_worksheet(self.TAB_ANTRIAN_CETAK)
                records = ws.get_all_values()
            except gspread.exceptions.WorksheetNotFound:
                return []

            items: List[Dict[str, Any]] = []
            for row_idx, row in enumerate(records[1:], start=2):
                if len(row) < 6:
                    continue
                row_tgl = row[2].strip() if len(row) > 2 else ""
                if target_date not in row_tgl and not row_tgl.startswith(target_date):
                    continue
                item = self._row_to_queue_item(row_idx, row)
                if only_unprinted and item["status_cetak"] == "TERCETAK":
                    continue
                items.append(item)
            return items

        return self._execute_with_retry(_get)

    def get_print_queue_item_by_id(self, queue_id: str) -> Optional[Dict[str, Any]]:
        """Mencari satu item resi dari Antrian_Cetak berdasarkan Queue_ID."""
        qid = (queue_id or "").strip().upper()
        if not qid:
            return None

        def _get_one():
            try:
                ws = self.get_worksheet(self.TAB_ANTRIAN_CETAK)
                records = ws.get_all_values()
            except gspread.exceptions.WorksheetNotFound:
                return None

            for row_idx, row in enumerate(records[1:], start=2):
                if row and row[0].strip().upper() == qid:
                    return self._row_to_queue_item(row_idx, row)
            return None

        return self._execute_with_retry(_get_one)

    def search_resi_records(self, query: str, limit: int = 5) -> List[Dict[str, Any]]:
        """Mencari resi lama berdasarkan No. Resi, nama file/pembeli, produk, atau Queue_ID."""
        q = (query or "").strip().lower()
        if not q:
            return []

        def _search():
            results: List[Dict[str, Any]] = []
            seen_resi = set()

            try:
                ws_q = self.get_worksheet(self.TAB_ANTRIAN_CETAK)
                q_rows = ws_q.get_all_values()
                for row_idx in range(len(q_rows) - 1, 0, -1):
                    row = q_rows[row_idx]
                    if len(row) < 6:
                        continue
                    item = self._row_to_queue_item(row_idx + 1, row)
                    hay = " ".join([
                        item["queue_id"], item["no_resi"], item["file_name"],
                        item["items_summary"], item["pengirim"], item["kurir"]
                    ]).lower()
                    if q in hay:
                        results.append(item)
                        if item["no_resi"]:
                            seen_resi.add(item["no_resi"].upper())
                        if len(results) >= limit:
                            return results
            except gspread.exceptions.WorksheetNotFound:
                pass

            if len(results) < limit:
                try:
                    ws_m = self.get_worksheet(self.TAB_MUTASI)
                    m_rows = ws_m.get_all_values()
                    for idx in range(len(m_rows) - 1, 0, -1):
                        row = m_rows[idx]
                        if len(row) < 9:
                            continue
                        if row[2].strip().upper() != "KELUAR":
                            continue
                        ket = row[8].strip()
                        hay = " ".join([row[3], row[4], row[7], ket]).lower()
                        if q in hay:
                            m_resi = re.search(r'Resi:\s*\[([^\]]+)\]', ket, re.IGNORECASE)
                            no_resi = m_resi.group(1).strip() if m_resi else ""
                            if no_resi and no_resi.upper() in seen_resi:
                                continue
                            if no_resi:
                                seen_resi.add(no_resi.upper())
                            results.append({
                                "queue_id": "",
                                "timestamp": row[0].strip(),
                                "tanggal": row[1].strip(),
                                "pengirim": row[7].strip(),
                                "file_name": "",
                                "no_resi": no_resi or "-",
                                "layanan": parse_shipping_service_from_keterangan(ket),
                                "kurir": normalize_courier_label("", no_resi=no_resi, ket=ket),
                                "items_summary": f"{row[5]}x {row[4]}",
                                "status_cetak": "RIWAYAT_MUTASI",
                                "batas_kirim": ""
                            })
                            if len(results) >= limit:
                                break
                except gspread.exceptions.WorksheetNotFound:
                    pass

            return results

        return self._execute_with_retry(_search)

    def get_deadline_and_unprinted_summary(self, compact: bool = False) -> str:
        """Memeriksa resi belum dicetak dan yang mendekati/melewati Batas Kirim."""
        def _check():
            now_wita = datetime.now(timezone(timedelta(hours=8)))
            today_str = now_wita.strftime("%Y-%m-%d")
            tomorrow_str = (now_wita + timedelta(days=1)).strftime("%Y-%m-%d")

            try:
                ws_q = self.get_worksheet(self.TAB_ANTRIAN_CETAK)
                rows = ws_q.get_all_values()
            except gspread.exceptions.WorksheetNotFound:
                return "" if compact else "✅ Belum ada antrian resi tercatat."

            overdue: List[Dict[str, Any]] = []
            due_today: List[Dict[str, Any]] = []
            due_tomorrow: List[Dict[str, Any]] = []
            unprinted_other: List[Dict[str, Any]] = []

            for row_idx, row in enumerate(rows[1:], start=2):
                if len(row) < 6:
                    continue
                item = self._row_to_queue_item(row_idx, row)
                if item["status_cetak"] == "TERCETAK":
                    continue
                bk = item.get("batas_kirim", "").strip()
                if bk and re.match(r"^\d{4}-\d{2}-\d{2}$", bk):
                    if bk < today_str:
                        overdue.append(item)
                    elif bk == today_str:
                        due_today.append(item)
                    elif bk == tomorrow_str:
                        due_tomorrow.append(item)
                    else:
                        unprinted_other.append(item)
                else:
                    if item.get("layanan") in ("INSTANT", "SAMEDAY"):
                        due_today.append(item)
                    else:
                        unprinted_other.append(item)

            total_unprinted = len(overdue) + len(due_today) + len(due_tomorrow) + len(unprinted_other)
            if total_unprinted == 0:
                return "" if compact else "✅ <b>TIDAK ADA RESI TERTUNDA!</b>\nSeluruh resi yang masuk sudah berstatus <b>TERCETAK</b>."

            if compact:
                parts = []
                if overdue:
                    parts.append(f"🚨 <b>{len(overdue)} resi LEWAT Batas Kirim</b>")
                if due_today:
                    parts.append(f"⏰ <b>{len(due_today)} resi deadline HARI INI / Instant-Sameday</b>")
                if due_tomorrow:
                    parts.append(f"📅 {len(due_tomorrow)} resi batas kirim besok")
                if unprinted_other:
                    parts.append(f"🖨️ {len(unprinted_other)} resi belum dicetak lainnya")
                return "⏰ <b>PERINGATAN BATAS KIRIM &amp; CETAK RESI:</b>\n• " + "\n• ".join(parts) + "\n<i>Ketik <code>/deadline</code> atau <code>/gabung_resi</code> untuk cetak segera.</i>"

            lines = [
                "⏰ <b>PERINGATAN BATAS KIRIM &amp; RESI BELUM DICETAK</b>",
                "━━━━━━━━━━━━━━━━━━━━━━",
                f"📌 Total belum dicetak: <b>{total_unprinted} resi</b>\n"
            ]
            for label, bucket in [
                ("🚨 LEWAT BATAS KIRIM:", overdue),
                ("⏰ BATAS KIRIM HARI INI / INSTANT-SAMEDAY:", due_today),
                ("📅 BATAS KIRIM BESOK:", due_tomorrow),
                ("🖨️ BELUM DICETAK LAINNYA:", unprinted_other),
            ]:
                if not bucket:
                    continue
                lines.append(f"<b>{label} ({len(bucket)})</b>")
                for it in bucket[:8]:
                    bk_info = f" | Batas: {it['batas_kirim']}" if it.get("batas_kirim") else ""
                    lines.append(f"• <code>{it['no_resi'] or it['queue_id']}</code> [{it['layanan']}] — {it['items_summary']}{bk_info}")
                if len(bucket) > 8:
                    lines.append(f"  <i>...dan {len(bucket) - 8} resi lainnya</i>")
                lines.append("")

            lines.append("💡 <i>Klik tombol di bawah untuk langsung gabung &amp; cetak seluruh resi yang belum tercetak.</i>")
            return "\n".join(lines).strip()

        return self._execute_with_retry(_check)

    def check_already_returned(self, no_resi: str) -> Optional[Dict[str, str]]:
        """Mengecek apakah resi sudah pernah diproses retur agar tidak double-retur."""
        clean = (no_resi or "").strip().lower()
        if not clean or len(clean) < 5:
            return None

        def _check():
            try:
                ws = self.get_worksheet(self.TAB_MUTASI)
                rows = ws.get_all_values()
            except gspread.exceptions.WorksheetNotFound:
                return None
            for row in rows[1:]:
                if len(row) >= 9:
                    tipe = row[2].strip().upper()
                    if tipe in ("RETUR_LAYAK", "RETUR_RUSAK") and clean in row[8].lower():
                        return {
                            "timestamp": row[0].strip(),
                            "tipe": tipe,
                            "pengirim": row[7].strip() or "Staf"
                        }
            return None

        return self._execute_with_retry(_check)

    def lookup_resi_items_for_return(self, no_resi: str) -> List[Dict[str, Any]]:
        """Mengambil daftar SKU & Qty asli yang pernah keluar untuk nomor resi tertentu."""
        clean = (no_resi or "").strip().lower()
        if not clean:
            return []

        def _lookup():
            items: List[Dict[str, Any]] = []
            try:
                ws_m = self.get_worksheet(self.TAB_MUTASI)
                for row in ws_m.get_all_values()[1:]:
                    if len(row) >= 9 and row[2].strip().upper() == "KELUAR":
                        if clean in row[8].lower():
                            try:
                                q = int(row[5])
                            except ValueError:
                                q = 1
                            items.append({
                                "kode_sku": row[3].strip().upper(),
                                "nama_standar": row[4].strip(),
                                "qty": max(1, q)
                            })
            except gspread.exceptions.WorksheetNotFound:
                pass
            if items:
                return items

            # Fallback parsing Ringkasan_Barang di Antrian_Cetak jika ada
            try:
                ws_q = self.get_worksheet(self.TAB_ANTRIAN_CETAK)
                for row in ws_q.get_all_values()[1:]:
                    if len(row) >= 12 and row[8].strip().lower() == clean:
                        summary = row[11].strip()
                        for part in summary.split(","):
                            m = re.match(r"\s*(\d+)\s*x\s+(.+)", part.strip(), flags=re.IGNORECASE)
                            if m:
                                q_val = int(m.group(1))
                                nama_part = m.group(2).strip()
                                sku_resolved = self.resolve_sku_input(nama_part)
                                if sku_resolved:
                                    items.append({
                                        "kode_sku": sku_resolved,
                                        "nama_standar": self.get_nama_standar_by_sku(sku_resolved),
                                        "qty": q_val
                                    })
                        if items:
                            break
            except gspread.exceptions.WorksheetNotFound:
                pass
            return items

        return self._execute_with_retry(_lookup)

    def process_resi_return(
        self,
        no_resi: str,
        items: List[Dict[str, Any]],
        kondisi: str = "LAYAK",
        alasan: str = "",
        pengirim: str = "Staf",
        warehouse: str = "PUSAT"
    ) -> Tuple[bool, str, List[Dict[str, Any]]]:
        """
        Memproses retur/pembatalan paket ke Riwayat_Mutasi ('RETUR_LAYAK' atau 'RETUR_RUSAK').
        Hanya kondisi 'LAYAK' yang menambah kembali stok siap jual; 'RUSAK' hanya mencatat log audit.
        """
        cond = "RUSAK" if (kondisi or "").strip().upper() in ("RUSAK", "CACAT", "BAD", "DAMAGED") else "LAYAK"
        wh = normalize_warehouse_name(warehouse)
        clean_resi = (no_resi or "").strip()

        if clean_resi:
            dup_ret = self.check_already_returned(clean_resi)
            if dup_ret:
                return False, f"Resi <code>{clean_resi}</code> sudah pernah diretur pada {dup_ret['timestamp']} ({dup_ret['tipe']}).", []

        processed: List[Dict[str, Any]] = []
        for it in items:
            sku = (it.get("kode_sku") or "").strip().upper()
            if not sku or sku == "UNKNOWN":
                continue
            qty = max(1, int(it.get("qty") or 1))
            nama_resmi = self.get_nama_standar_by_sku(sku)
            wh_tag = f" [Gudang: {wh}]" if wh != "PUSAT" else ""
            resi_tag = f"Resi: [{clean_resi}]" if clean_resi else "Retur Manual"
            alasan_tag = f" | {alasan.strip()}" if alasan.strip() else ""

            if cond == "LAYAK":
                old_q, new_q, _, _ = self.update_or_create_stok(sku, qty, action="MASUK", warehouse=wh)
                self.record_mutasi(
                    tipe="RETUR_LAYAK",
                    kode_sku=sku,
                    nama_barang=nama_resmi,
                    qty=qty,
                    sisa_stok=new_q,
                    pengirim=pengirim,
                    keterangan=f"[RETUR LAYAK JUAL]{wh_tag} {resi_tag}{alasan_tag}"
                )
            else:
                if wh == "PUSAT":
                    new_q = self.get_stok_by_sku(sku)
                else:
                    new_q = self.get_warehouse_stock_map().get(wh, {}).get(sku, 0)
                old_q = new_q
                self.record_mutasi(
                    tipe="RETUR_RUSAK",
                    kode_sku=sku,
                    nama_barang=nama_resmi,
                    qty=qty,
                    sisa_stok=new_q,
                    pengirim=pengirim,
                    keterangan=f"[RETUR RUSAK/CACAT - Tidak Masuk Stok Jual]{wh_tag} {resi_tag}{alasan_tag}"
                )

            processed.append({
                "sku": sku,
                "nama": nama_resmi,
                "qty": qty,
                "old_qty": old_q,
                "new_qty": new_q,
                "kondisi": cond
            })

        if not processed:
            return False, "Tidak ada SKU valid yang dapat diproses untuk retur ini.", []
        return True, "ok", processed

    def mark_print_queue_printed(
        self,
        queue_ids: List[str],
        printed_by: str = "",
        status: str = "TERCETAK"
    ) -> int:
        """Memperbarui Status_Cetak ('TERCETAK' atau 'BELUM') dan informasi pencetak di Antrian_Cetak."""
        targets = {q.strip().upper() for q in queue_ids if q and q.strip()}
        if not targets:
            return 0

        status_val = "TERCETAK" if status.upper() == "TERCETAK" else "BELUM"
        now_wita = datetime.now(timezone(timedelta(hours=8)))
        short_actor = (printed_by or "Staf").strip().split()[0][:12]
        printed_note = f"{short_actor} {now_wita.strftime('%H:%M')}" if status_val == "TERCETAK" else ""

        def _mark():
            try:
                ws = self.get_worksheet(self.TAB_ANTRIAN_CETAK)
                if ws.col_count < 18:
                    ws.add_cols(18 - ws.col_count)
                records = ws.get_all_values()
            except gspread.exceptions.WorksheetNotFound:
                return 0

            cells = []
            matched_rows = 0
            for row_idx, row in enumerate(records[1:], start=2):
                if row and row[0].strip().upper() in targets:
                    matched_rows += 1
                    cells.append(gspread.Cell(row=row_idx, col=15, value=status_val))
                    cells.append(gspread.Cell(row=row_idx, col=18, value=printed_note))
            if cells:
                ws.update_cells(cells)
            return matched_rows

        return self._execute_with_retry(_mark)


sheets_manager = GoogleSheetsManager(GOOGLE_SERVICE_ACCOUNT_FILE, SPREADSHEET_ID_OR_URL)


# Helper Broadcast Notifikasi Restok Otomatis ke Seluruh Grup Aktif
def broadcast_restok_to_groups(kode_sku: str, nama_barang: str, qty_masuk: int, new_qty: int, admin_name: str = "Admin"):
    """Menyiarkan pesan restok secara otomatis ke seluruh grup Telegram aktif."""
    active_group_ids = get_active_group_ids()
    if not active_group_ids:
        logger.info("Tidak ada grup aktif untuk broadcast restok.")
        return

    msg = (
        f"📢 <b>INFO RESTOK GUDANG:</b>\n"
        f"━━━━━━━━━━━━━━━━━━━━━━\n"
        f"Produk <b>[{kode_sku}] {nama_barang}</b> baru saja ditambah <b>+{qty_masuk} pcs</b> oleh {admin_name}!\n"
        f"📊 <b>Total Stok Siap Kirim:</b> <b>{new_qty} pcs</b>\n\n"
        f"<i>Stok siap diproses kembali untuk pengiriman order &amp; resi seller!</i> 🚀\n"
        f"━━━━━━━━━━━━━━━━━━━━━━"
    )
    for gid in active_group_ids:
        try:
            telegram_client.send_message(gid, msg, parse_mode="HTML")
            time.sleep(0.5)
        except Exception as e:
            logger.warning(f"Gagal broadcast restok ke grup {gid}: {e}")


def notify_low_stock_alert(
    kode_sku: str,
    nama_barang: str,
    prev_qty: int,
    new_qty: int,
    min_stok: int,
    warehouse: str = "PUSAT"
):
    """Mengirim peringatan instan ke Admin saat sisa stok menembus di bawah ambang Min_Stok."""
    if new_qty >= min_stok:
        return
    # Kirim alert segera saat baru melewati ambang batas atau saat stok habis (= 0)
    if prev_qty < min_stok and new_qty > 0:
        return

    try:
        auth_data = load_authorized_admins()
        admin_ids = set(auth_data.get("superadmin_ids", [])) | set(auth_data.get("whitelist_ids", []))
    except Exception:
        admin_ids = set(SUPERADMIN_TELEGRAM_IDS + ADMIN_TELEGRAM_IDS)

    if not admin_ids:
        return

    status_tag = "🚨 STOK HABIS (0 pcs)" if new_qty == 0 else f"⚠️ STOK DI BAWAH AMBANG MINIMUM (< {min_stok} pcs)"
    wh_line = f"🏢 <b>Gudang:</b> {warehouse}\n" if warehouse and warehouse != "PUSAT" else ""
    alert_msg = (
        f"{status_tag}\n"
        f"━━━━━━━━━━━━━━━━━━━━━━\n"
        f"🏷️ <b>SKU:</b> <code>[{kode_sku}]</code>\n"
        f"📦 <b>Barang:</b> {nama_barang}\n"
        f"{wh_line}"
        f"📊 <b>Sisa Stok:</b> <b>{new_qty} pcs</b> (Min. Stok: <b>{min_stok} pcs</b>)\n\n"
        f"💡 <i>Segera lakukan restok melalui <code>/restok {kode_sku} [Qty]</code>.</i>"
    )
    for aid in admin_ids:
        try:
            telegram_client.send_message(int(aid), alert_msg, parse_mode="HTML")
        except Exception as e:
            logger.warning(f"Gagal kirim alert min stok ke admin {aid}: {e}")


# =============================================================================
# 5. HELPER: GEMINI AI NORMALIZER (Multi-Item & Konversi Kemasan)
# =============================================================================
class GeminiNormalizer:
    def __init__(self, api_key: str):
        self.api_key = api_key
        if api_key:
            genai.configure(api_key=api_key)

    def normalize(
        self,
        pesan_seller: str,
        daftar_master_sku: str,
        media_bytes: Optional[bytes] = None,
        media_mime_type: Optional[str] = None
    ) -> Optional[Dict[str, Any]]:
        if not self.api_key:
            logger.error("Gemini API Key belum dikonfigurasi.")
            return None

        system_instruction = (
            "Kamu adalah sistem AI admin logistik gudang ahli di Indonesia. "
            "Tugasmu menormalisasi pesanan/resi barang masuk ke format JSON standar.\n\n"
            f"DAFTAR MASTER SKU RESMI:\n{daftar_master_sku}\n\n"
            "ATURAN KONVERSI SATUAN KEMASAN KE PCS:\n"
            "- 1 lusin = 12 pcs (misal: '2 lusin Bio Binahong' -> qty = 24 pcs)\n"
            "- 1 kodi = 20 pcs\n"
            "- 1 box / kotak GARAGA (MHPD 025) = 5 pcs/sachet (misal: '1 box Garaga' -> qty = 5 pcs, '2 box Garaga' -> qty = 10 pcs)\n"
            "- 1 box / kotak ARJUNA (MHPD 024) = 5 pcs/sachet (misal: '1 box Arjuna' -> qty = 5 pcs, '2 box Arjuna' -> qty = 10 pcs)\n"
            "- 1 box / kotak G-MAX (MHPD 022 / MHPD 027) = 10 pcs/sachet (misal: '1 box G-MAX' -> qty = 10 pcs, '2 box G-MAX' -> qty = 20 pcs)\n"
            "- 1 box / kotak V-MAX (MHPD 023 / MHPD 028) = 10 pcs/sachet (misal: '1 box V-MAX' -> qty = 10 pcs, '2 box V-MAX' -> qty = 20 pcs)\n"
            "- 1 box / kotak umum lainnya = 10 pcs\n"
            "- 1 dus / karton = 24 pcs\n"
            "- Satuan botol, kapsul, tube, sachet, pcs, buah, pack = dihitung per satuan (1 unit = 1 pcs). "
            "PENTING: Bedakan teks deskripsi judul produk (misal 'isi 5 sachet' atau '10 sachet') dengan jumlah beli/varian yang dipesan! "
            "Jika order berupa box (misal '1 box Garaga' / '1 box Arjuna'), konversi mengikuti isi box (Garaga/Arjuna = 5 pcs/box; G-MAX/V-MAX = 10 pcs/box). "
            "Jika order berupa eceran (misal '3 pcs' atau '3 sachet'), gunakan jumlah eceran tersebut.\n\n"
            "ATURAN PENTING PENGECUALIAN BARANG NON-STOK / DUMMY (WAJIB DIPATUHI):\n"
            "- ABAIKAN dan JANGAN PERNAH menghitung atau memasukkan baris item bertuliskan: '[ NOT FOR SALE ]', 'NOT FOR SALE', 'TIDAK UNTUK DIJUAL', 'packing aman', 'bubblewrap', 'bubble wrap', 'kardus', 'extra packing', 'free gift', 'bonus'.\n"
            "- Seringkali 1 resi marketplace berisi 10-35 baris dummy '[ NOT FOR SALE ] = packing aman nyaman bubblewrap dan kardus' dengan Qty masing-masing 1. JANGAN menjumlahkan baris dummy tersebut ke dalam qty produk utama, dan JANGAN pernah mengambil nomor urut tabel (#1..#31) atau kolom Variasi (28, 20, 24, dll) atau harga (misal 112000) sebagai qty!\n"
            "- Contoh: Jika baris #1 adalah 'Intimate Blue Gel ... | Qty: 1', lalu baris #2 s.d #31 adalah '[ NOT FOR SALE ] = packing aman ... | Qty: 1', maka produk keluar HANYA 'VERBAGEL BLUE' dengan qty = 1 (BUKAN 31!).\n\n"
            "ATURAN EKSTRAKSI RESI, NAMA FILE, MULTI-HALAMAN & MULTI-ITEM:\n"
            "1. Ekstrak 'no_resi' dari teks/dokumen/nama file resi jika ada (misal nomor resi Anteraja, SPX, J&T, SiCepat, JNE, dsb). Jika tidak ada resi, isi string kosong \"\".\n"
            "2. Ekstrak 'kurir' (nama ekspedisi/kurir, contoh: 'SPX', 'J&T', 'SiCepat', 'JNE', 'GoSend', 'GrabExpress', 'Anteraja', 'Paxel', 'Lion Parcel', dsb). Jika tidak terdeteksi, isi \"\".\n"
            "3. Ekstrak 'layanan_pengiriman': klasifikasikan jenis layanan pengiriman ke salah satu nilai persis ini: 'INSTANT', 'SAMEDAY', 'NEXT DAY', 'KARGO', 'HEMAT', 'REGULER'. Jika tidak tertera atau standar, isi 'REGULER'.\n"
            "3b. Ekstrak 'batas_kirim': jika tercantum tanggal batas kirim / Ship By / Pick Up Sebelum (misal 'Batas Kirim: 30-11-2026'), tulis ke format YYYY-MM-DD (contoh: '2026-11-30'), jika tidak ada isi \"\".\n"
            "4. PENTING - BACA NAMA FILE & SELURUH HALAMAN PDF: Resi PDF sering memiliki 1-3 halaman di mana barcode di halaman 1 dan nama barang baru muncul di halaman 2 atau 3, ATAU nama barang tidak tercetak di dalam label namun tertulis pada 'Nama File'. WAJIB periksa seluruh halaman PDF maupun 'Nama File' untuk mengekstrak nama barang, kuantitas (qty), dan layanan pengiriman!\n"
            "4b. PENTING - PRIORITAS KOLOM SKU, VARIASI & NAMA FILE PADA LISTING COMBO: Jika judul 'Nama Produk' marketplace berupa paket/combo yang menyebut beberapa produk sekaligus (contoh: 'Paket Breast & Body Perfect Combo - Extrass Pembesar Bokong & Breast G Serum...'), JANGAN langsung mengambil nama produk pertama atau lain dari judul iklan tersebut sebelum mengecek kolom 'SKU', kolom 'Variasi', dan 'Nama File'!\n"
            "    - Jika kolom SKU='EXTRASS' atau Variasi='Pembesar Bokong' atau Nama File menyebut 'Extrass' -> item yang keluar HANYA SKU EXTRASS!\n"
            "    - Jika kolom Variasi='Breast G' atau Nama File menyebut 'Breast G' -> item yang keluar HANYA SKU BREAST G!\n"
            "    - Hanya keluarkan 2 item jika kolom Variasi/Qty memang menunjukkan beli paket combo isi keduanya sekaligus.\n"
            "5. Tentukan juga 'halaman_label' (nomor halaman 1-based tempat barcode/resi utama berada, default 1) dan 'halaman_produk' (nomor halaman 1-based tempat nama barang ditemukan, atau 0 jika hanya dari Nama File, default 1).\n"
            "6. Ekstrak SEMUA barang dalam pesanan ke dalam list 'items'. Jika pesanan berisi lebih dari 1 macam barang (orderan campuran/bundle), masukkan seluruh barang ke dalam array 'items'.\n"
            "7. Cocokkan setiap barang ke SKU terdekat di Master SKU. Jika barang tidak ada di Master SKU, set 'kode_sku': 'UNKNOWN' dan 'nama_standar': 'UNKNOWN'.\n"
            "8. Nilai 'qty' HARUS bertipe integer dalam satuan PCS setelah dikonversi kemasannya.\n"
            "9. Format output HARUS JSON valid dengan struktur persis seperti ini:\n"
            "{\n"
            "  \"no_resi\": \"11004683469987\",\n"
            "  \"kurir\": \"SPX\",\n"
            "  \"layanan_pengiriman\": \"REGULER\",\n"
            "  \"batas_kirim\": \"2026-11-30\",\n"
            "  \"halaman_label\": 1,\n"
            "  \"halaman_produk\": 2,\n"
            "  \"items\": [\n"
            "    {\n"
            "      \"kode_sku\": \"MHPD 021\",\n"
            "      \"nama_standar\": \"DEPHERO KAPSUL\",\n"
            "      \"qty\": 1,\n"
            "      \"satuan_asli\": \"pcs\",\n"
            "      \"nama_asli_seller\": \"dephero 1 pcs\"\n"
            "    }\n"
            "  ]\n"
            "}\n"
            "Kembalikan HANYA JSON tanpa teks pengantar atau markdown."
        )

        user_prompt = f"Pesan/Resi seller: {pesan_seller}" if pesan_seller else "Ekstrak nomor resi, seluruh barang pesanan, dan kuantitas PCS dari resi ini."

        prompt_parts: List[Dict[str, Any]] = [{"text": user_prompt}]
        if media_bytes:
            b64_data = base64.b64encode(media_bytes).decode("utf-8")
            prompt_parts.append({
                "inline_data": {
                    "mime_type": media_mime_type or "application/pdf",
                    "data": b64_data
                }
            })

        candidate_models = ["gemini-flash-lite-latest", "gemini-3.1-flash-lite", "gemini-flash-latest"]
        raw_text = None

        for candidate in candidate_models:
            try:
                url = f"https://generativelanguage.googleapis.com/v1beta/models/{candidate}:generateContent?key={self.api_key}"
                payload = {
                    "system_instruction": {
                        "parts": [{"text": system_instruction}]
                    },
                    "contents": [
                        {"parts": prompt_parts}
                    ],
                    "generationConfig": {
                        "responseMimeType": "application/json",
                        "temperature": 0.1
                    }
                }
                resp = requests.post(url, json=payload, timeout=25)
                if resp.status_code == 200:
                    data = resp.json()
                    candidates = data.get("candidates", [])
                    if candidates:
                        parts = candidates[0].get("content", {}).get("parts", [])
                        if parts:
                            raw_text = parts[0].get("text", "").strip()
                            logger.info(f"Gemini AI ({candidate}) Berhasil via REST API")
                            break
                else:
                    logger.warning(f"Gemini REST ({candidate}) HTTP {resp.status_code}: {resp.text[:100]}")
            except Exception as rest_err:
                logger.warning(f"Gemini REST error ({candidate}): {rest_err}")

        if not raw_text:
            for candidate in candidate_models:
                try:
                    model = genai.GenerativeModel(
                        model_name=candidate,
                        system_instruction=system_instruction,
                        generation_config={
                            "temperature": 0.1,
                            "response_mime_type": "application/json"
                        }
                    )
                    response = model.generate_content(user_prompt)
                    raw_text = response.text.strip()
                    logger.info(f"Gemini AI ({candidate}) Berhasil via SDK")
                    break
                except Exception as sdk_err:
                    logger.warning(f"Gemini SDK error ({candidate}): {sdk_err}")

        if not raw_text:
            logger.error("Semua kandidat model Gemini Flash tidak dapat merespons.")
            return None

        try:
            cleaned_text = re.sub(r"^```(?:json)?\s*", "", raw_text, flags=re.MULTILINE)
            cleaned_text = re.sub(r"\s*```$", "", cleaned_text, flags=re.MULTILINE).strip()
            result = json.loads(cleaned_text)

            if isinstance(result, list) and len(result) > 0:
                result = {"no_resi": "", "items": result}

            if "items" not in result:
                if "kode_sku" in result:
                    result = {
                        "no_resi": result.get("no_resi", ""),
                        "items": [result]
                    }
                else:
                    result = {"no_resi": "", "items": []}

            valid_items = []
            for it in result.get("items", []):
                if not isinstance(it, dict):
                    continue
                raw_label = f"{it.get('nama_asli_seller', '')} {it.get('nama_standar', '')}"
                if is_non_product_dummy_text(raw_label) and (it.get("kode_sku", "").strip().upper() in ("", "UNKNOWN")):
                    continue
                try:
                    it["qty"] = max(1, int(it.get("qty", 1)))
                except (ValueError, TypeError):
                    it["qty"] = 1
                valid_items.append(it)

            result["items"] = valid_items
            return result

        except Exception as e:
            logger.error(f"Gagal mem-parsing JSON dari Gemini: {e}. Raw: {raw_text}")
            return None


gemini_normalizer = GeminiNormalizer(GEMINI_API_KEY)


# =============================================================================
# 6. SCHEDULER: BACKGROUND THREAD AUTO-BRIEFING PAGI (08:00) & REKAP SORE (17:00)
# =============================================================================
_scheduler_started = False
_scheduler_lock = threading.Lock()


def run_scheduler_loop():
    logger.info("Background Scheduler Auto-Briefing (08:00 WITA) & Rekap Sore (18:00 WITA) telah aktif.")
    last_morning_date = ""
    last_evening_date = ""

    while True:
        try:
            now_wita = datetime.now(timezone(timedelta(hours=8)))
            today_str = now_wita.strftime("%Y-%m-%d")
            hour = now_wita.hour
            minute = now_wita.minute

            if hour == 8 and minute == 0 and last_morning_date != today_str:
                active_group_ids = get_active_group_ids()
                if active_group_ids:
                    logger.info(f"Memicu Auto-Briefing Pagi ke {len(active_group_ids)} grup...")
                    briefing_msg = sheets_manager.get_morning_briefing_text()
                    for gid in active_group_ids:
                        telegram_client.send_message(gid, briefing_msg, parse_mode="HTML")
                        time.sleep(1)
                last_morning_date = today_str

            if hour == 18 and minute == 0 and last_evening_date != today_str:
                active_group_ids = get_active_group_ids()
                if active_group_ids:
                    logger.info(f"Memicu Rekap Sore Tutup Buku ke {len(active_group_ids)} grup...")
                    recap_msg = sheets_manager.get_evening_recap_text()
                    for gid in active_group_ids:
                        telegram_client.send_message(gid, recap_msg, parse_mode="HTML")
                        time.sleep(1)
                last_evening_date = today_str

        except Exception as e:
            logger.error(f"Error pada Scheduler Loop: {e}")

        time.sleep(30)


def start_background_scheduler():
    global _scheduler_started
    with _scheduler_lock:
        if not _scheduler_started:
            t = threading.Thread(target=run_scheduler_loop, daemon=True)
            t.start()
            _scheduler_started = True


# =============================================================================
# 7. BUSINESS LOGIC HANDLER: MEMPROSES PESAN TELEGRAM (100% NATIVE TELEGRAM UI)
# =============================================================================
def get_admin_dashboard_markup(is_superadmin_user: bool = False) -> dict:
    """Membuat Inline Keyboard untuk Panel Admin / Superadmin."""
    keyboard = [
        [
            {"text": "📦 Katalog Sisa Stok", "callback_data": "btn_stok_p1"},
            {"text": "📥 Restok Cepat (1-Klik)", "callback_data": "btn_restok_menu"}
        ],
        [
            {"text": "🔄 Stock Opname Cepat", "callback_data": "btn_opname_menu"},
            {"text": "➕ Tambah Master SKU", "callback_data": "btn_tambah_sku"}
        ],
        [
            {"text": "🖨️ Gabung Resi 100x150mm", "callback_data": "btn_print_menu"},
            {"text": "📦 Rekap Kirim & Packing", "callback_data": "btn_rekap_kirim"}
        ],
        [
            {"text": "🏢 Stok Multi-Gudang", "callback_data": "btn_gudang"},
            {"text": "⏰ Cek Batas Kirim", "callback_data": "btn_deadline"}
        ],
        [
            {"text": "🏆 Leaderboard Seller", "callback_data": "btn_leaderboard"},
            {"text": "📊 Unduh Laporan Excel", "callback_data": "btn_export"}
        ]
    ]
    if is_superadmin_user:
        keyboard.append([
            {"text": "👑 Kelola Admin & Keamanan", "callback_data": "btn_superadmin_menu"}
        ])
    return {"inline_keyboard": keyboard}


def get_print_queue_menu_markup(chat_type: str = "private") -> Tuple[str, dict]:
    """Menampilkan status antrian resi hari ini dan tombol penggabungan PDF standar 100mm x 150mm."""
    now_wita = datetime.now(timezone(timedelta(hours=8)))
    tgl_str = now_wita.strftime("%d %B %Y")
    all_items = sheets_manager.get_print_queue_items()
    unprinted_items = [it for it in all_items if it.get("status_cetak") != "TERCETAK"]

    total_all = len(all_items)
    total_unprinted = len(unprinted_items)
    total_printed = max(0, total_all - total_unprinted)
    orig_pages_unprinted = sum(it.get("jml_halaman", 1) for it in unprinted_items)

    layanan_counts: Dict[str, int] = {}
    for it in unprinted_items:
        lay = it.get("layanan", "REGULER")
        layanan_counts[lay] = layanan_counts.get(lay, 0) + 1

    svc_parts = []
    if layanan_counts.get("INSTANT", 0):
        svc_parts.append(f"⚡ Instant ({layanan_counts['INSTANT']})")
    if layanan_counts.get("SAMEDAY", 0):
        svc_parts.append(f"🕒 Sameday ({layanan_counts['SAMEDAY']})")
    if layanan_counts.get("NEXT DAY", 0):
        svc_parts.append(f"🚀 Next Day ({layanan_counts['NEXT DAY']})")
    if layanan_counts.get("REGULER", 0):
        svc_parts.append(f"🚚 Reguler ({layanan_counts['REGULER']})")
    if layanan_counts.get("HEMAT", 0):
        svc_parts.append(f"🏷️ Hemat ({layanan_counts['HEMAT']})")
    if layanan_counts.get("KARGO", 0):
        svc_parts.append(f"🚛 Kargo ({layanan_counts['KARGO']})")

    svc_line = f"🚚 <b>Prioritas Belum Cetak:</b> {', '.join(svc_parts)}\n" if svc_parts else ""

    text = (
        f"🖨️ <b>GABUNG &amp; CETAK RESI (STANDAR 100mm x 150mm)</b>\n"
        f"━━━━━━━━━━━━━━━━━━━━━━\n"
        f"📅 <i>Tanggal: {tgl_str}</i>\n\n"
        f"⏳ <b>Belum Dicetak:</b> <b>{total_unprinted} resi</b> "
        f"<i>({orig_pages_unprinted} hal asli → {total_unprinted} hal ringkas)</i>\n"
        f"✅ <b>Sudah Dicetak:</b> <b>{total_printed} resi</b>\n"
        f"📚 <b>Total Masuk Hari Ini:</b> <b>{total_all} resi</b>\n"
        f"{svc_line}\n"
        f"💡 <b>Fitur Otomatis:</b>\n"
        f"• Ukuran persis <b>100mm x 150mm</b> (Printer Thermal)\n"
        f"• Urut otomatis: ⚡ Instant → 🕒 Sameday → 🚚 Reguler\n"
        f"• Stempel nama barang &amp; qty langsung di bawah resi\n"
        f"• Mode <b>Ringkas</b> memadatkan resi 1-3 halaman menjadi 1 halaman label saja!\n"
        f"• Privasi: No. HP pada resi PDF otomatis ditutupi saat dicetak 🔒\n\n"
        f"Silakan pilih aksi di bawah ini:"
    )

    buttons = []
    if total_unprinted > 0:
        buttons.append([{"text": f"⚡ Gabung Belum Cetak ({total_unprinted} Hal Ringkas)", "callback_data": "cb_merge_unprinted_compact"}])
        buttons.append([{"text": f"📑 Gabung Belum Cetak (Semua Hal Valid)", "callback_data": "cb_merge_unprinted_full"}])
    if total_all > 0:
        buttons.append([{"text": f"📦 Gabung Semua Resi Hari Ini ({total_all} Resi)", "callback_data": "cb_merge_all_compact"}])
    if total_unprinted > 0:
        buttons.append([{"text": "✅ Tandai Semua Sudah Dicetak", "callback_data": "cb_print_mark_done"}])
    buttons.append([{"text": "📦 Rekap Pengiriman & Packing", "callback_data": "btn_rekap_kirim"}])
    buttons.append([{"text": "🔄 Refresh Antrian", "callback_data": "btn_print_menu"}])
    if chat_type == "private":
        buttons.append([{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}])

    return text, {"inline_keyboard": buttons}


def get_superadmin_menu_markup() -> Tuple[str, dict]:
    """Menampilkan menu khusus Superadmin untuk kelola staf admin dan keamanan PIN."""
    current_pin = get_current_pin()
    data = load_authorized_admins()
    admins_dict = data.get("admins", {})
    total_admins = len(admins_dict) or len(data.get("whitelist_ids", []))

    text = (
        "👑 <b>PANEL SUPERADMIN GUDANG (OWNER)</b> 🛡️\n"
        "━━━━━━━━━━━━━━━━━━━━━━\n"
        f"🔑 <b>PIN Masuk Gudang Saat Ini:</b> <code>{current_pin}</code>\n"
        f"👥 <b>Total Staf Admin Terdaftar:</b> <b>{total_admins} orang</b>\n\n"
        "Sebagai Superadmin, Anda memiliki wewenang penuh untuk:\n"
        "• Mendaftarkan staf admin baru agar bisa akses japri\n"
        "• Mencabut hak akses admin staf\n"
        "• Mengganti PIN masuk bot kapan saja\n"
        "• Reset / kunci seluruh sesi login staf\n\n"
        "Silakan pilih menu pengaturan di bawah ini:"
    )
    buttons = [
        [
            {"text": "👥 Daftar Seluruh Admin", "callback_data": "btn_sa_list"},
            {"text": "➕ Tambah Admin Baru", "callback_data": "btn_sa_add"}
        ],
        [
            {"text": "❌ Cabut Akses Admin", "callback_data": "btn_sa_del_menu"},
            {"text": "🔑 Ganti PIN Gudang", "callback_data": "btn_sa_change_pin"}
        ],
        [
            {"text": "🔒 Kunci / Reset Semua Sesi", "callback_data": "btn_sa_reset_sessions"}
        ],
        [
            {"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}
        ]
    ]
    return text, {"inline_keyboard": buttons}


def get_sa_delete_admin_markup() -> Tuple[str, dict]:
    """Menampilkan pilihan admin yang bisa dicabut hak aksesnya dengan 1 klik."""
    data = load_authorized_admins()
    admins_dict = data.get("admins", {})
    buttons = []
    text_lines = [
        "❌ <b>CABUT HAK AKSES ADMIN GUDANG:</b>",
        "━━━━━━━━━━━━━━━━━━━━━━",
        "Pilih salah satu staf admin di bawah untuk mencabut aksesnya langsung:",
        ""
    ]
    has_removable = False
    for str_uid, info in admins_dict.items():
        try:
            uid = int(str_uid)
        except ValueError:
            continue
        if is_superadmin(uid):
            continue
        has_removable = True
        nama = info.get("name", f"Admin {uid}")
        buttons.append([
            {"text": f"❌ Hapus: {nama} ({uid})", "callback_data": f"cb_sa_del_{uid}"}
        ])

    if not has_removable:
        text_lines.append("<i>Belum ada staf admin tambahan yang dapat dihapus.</i>\n")
        text_lines.append("<i>Atau gunakan perintah manual: <code>/hapus_admin [ID_Telegram]</code></i>")
    else:
        text_lines.append("<i>💡 Atau gunakan perintah manual: <code>/hapus_admin [ID_Telegram]</code></i>")

    buttons.append([{"text": "🔙 Kembali ke Menu Superadmin", "callback_data": "btn_superadmin_menu"}])
    return "\n".join(text_lines), {"inline_keyboard": buttons}


def get_stok_page_content(page: int = 1) -> Tuple[str, dict]:
    """Menghasilkan teks katalog stok berhalaman (pagination) langsung di chat Telegram."""
    items = sheets_manager.get_all_products_list()
    page_size = 7
    total_pages = max(1, (len(items) + page_size - 1) // page_size)
    page = max(1, min(page, total_pages))

    start_idx = (page - 1) * page_size
    page_items = items[start_idx:start_idx + page_size]

    lines = [
        f"📦 <b>KATALOG SISA STOK GUDANG (Hal {page}/{total_pages})</b>",
        "━━━━━━━━━━━━━━━━━━━━━━"
    ]

    for it in page_items:
        sku = it["sku"]
        nama = it["nama"]
        qty = it["qty"]
        min_s = it.get("min_stok", sheets_manager.DEFAULT_MIN_STOK)
        if qty == 0:
            badge = "🔴 <b>HABIS (0 pcs)</b>"
        elif qty < min_s:
            badge = f"🟡 <b>KRITIS ({qty} pcs &lt; Min {min_s})</b>"
        else:
            badge = f"🟢 <b>AMAN ({qty} pcs)</b>"
        lines.append(f"• <b>[{sku}]</b> {nama}\n  └ Status: {badge}")

    lines.append("━━━━━━━━━━━━━━━━━━━━━━")
    lines.append(f"<i>Total Produk: {len(items)} SKU | Diperbarui real-time.</i>")

    nav_row = []
    if page > 1:
        nav_row.append({"text": "⬅️ Prev", "callback_data": f"btn_stok_p{page - 1}"})
    nav_row.append({"text": f"📄 {page}/{total_pages}", "callback_data": "btn_noop"})
    if page < total_pages:
        nav_row.append({"text": "Next ➡️", "callback_data": f"btn_stok_p{page + 1}"})

    keyboard = {
        "inline_keyboard": [
            nav_row,
            [{"text": "📥 Restok Produk", "callback_data": "btn_restok_menu"}],
            [{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}]
        ]
    }
    return "\n".join(lines), keyboard


def get_restok_menu_markup(page: int = 1) -> Tuple[str, dict]:
    """Menampilkan pilihan produk untuk restok cepat langsung di Telegram dengan nama produk dan sisa stok."""
    items = sheets_manager.get_all_products_list()
    page_size = 8
    total_pages = max(1, (len(items) + page_size - 1) // page_size)
    page = max(1, min(page, total_pages))

    start_idx = (page - 1) * page_size
    page_items = items[start_idx:start_idx + page_size]

    text = (
        f"📥 <b>RESTOK CEPAT (1-KLIK DI TELEGRAM)</b>\n"
        f"━━━━━━━━━━━━━━━━━━━━━━\n"
        f"Pilih salah satu produk di bawah yang ingin ditambah stoknya (Hal {page}/{total_pages}):\n\n"
        f"<i>💡 Atau gunakan perintah manual:\n<code>/restok [Kode_SKU / Nama] [Qty]</code></i>"
    )

    buttons = []
    for i in range(0, len(page_items), 2):
        row = []
        for it in page_items[i:i+2]:
            nama_clean = (it["nama"] or "").strip().title()
            if not nama_clean or nama_clean == "-":
                nama_clean = it["sku"]
            nama_clean = (
                nama_clean.replace("Violla Sweet Cream", "Violla Sweet")
                          .replace("Xt Spray 10 Ml", "XT Spray 10ml")
            )
            if len(nama_clean) > 15:
                nama_clean = nama_clean[:14] + "…"
            button_label = f"📦 {nama_clean} ({it['qty']})"
            row.append({
                "text": button_label,
                "callback_data": f"cb_p_restok_{it['sku']}"
            })
        buttons.append(row)

    nav_row = []
    if page > 1:
        nav_row.append({"text": "⬅️ Prev", "callback_data": f"btn_restok_p{page - 1}"})
    nav_row.append({"text": f"📄 Hal {page}/{total_pages}", "callback_data": "btn_noop"})
    if page < total_pages:
        nav_row.append({"text": "Next ➡️", "callback_data": f"btn_restok_p{page + 1}"})
    buttons.append(nav_row)

    buttons.append([{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}])
    return text, {"inline_keyboard": buttons}


def get_restok_qty_markup(sku: str) -> Tuple[str, dict]:
    """Menampilkan tombol kuantitas penambahan stok untuk produk tertentu."""
    nama = sheets_manager.get_nama_standar_by_sku(sku)
    cur_qty = sheets_manager.get_stok_by_sku(sku)
    text = (
        f"📥 <b>PILIH JUMLAH RESTOK PRODUK:</b>\n"
        f"━━━━━━━━━━━━━━━━━━━━━━\n"
        f"📦 <b>Nama Produk:</b> {nama}\n"
        f"🏷️ <b>SKU:</b> <code>[{sku}]</code>\n"
        f"📊 <b>Stok Gudang Saat Ini:</b> <b>{cur_qty} pcs</b>\n\n"
        f"Klik salah satu jumlah penambahan stok di bawah:"
    )
    buttons = [
        [
            {"text": "➕ 10 pcs", "callback_data": f"do_restok_{sku}_10"},
            {"text": "➕ 25 pcs", "callback_data": f"do_restok_{sku}_25"},
            {"text": "➕ 50 pcs", "callback_data": f"do_restok_{sku}_50"}
        ],
        [
            {"text": "➕ 100 pcs", "callback_data": f"do_restok_{sku}_100"},
            {"text": "➕ 200 pcs", "callback_data": f"do_restok_{sku}_200"},
            {"text": "➕ 500 pcs", "callback_data": f"do_restok_{sku}_500"}
        ],
        [
            {"text": "🔙 Batal / Pilih Produk Lain", "callback_data": "btn_restok_menu"}
        ]
    ]
    return text, {"inline_keyboard": buttons}


def get_opname_menu_markup(page: int = 1) -> Tuple[str, dict]:
    """Menampilkan pilihan produk untuk stock opname fisik langsung di Telegram dengan nama produk dan sisa stok."""
    items = sheets_manager.get_all_products_list()
    page_size = 8
    total_pages = max(1, (len(items) + page_size - 1) // page_size)
    page = max(1, min(page, total_pages))

    start_idx = (page - 1) * page_size
    page_items = items[start_idx:start_idx + page_size]

    text = (
        f"🔄 <b>STOCK OPNAME (KOREKSI FISIK GUDANG)</b>\n"
        f"━━━━━━━━━━━━━━━━━━━━━━\n"
        f"Pilih salah satu produk yang ingin disesuaikan stok fisiknya (Hal {page}/{total_pages}):\n\n"
        f"<i>💡 Atau gunakan perintah manual:\n<code>/opname [Kode_SKU] [Selisih] [Alasan]</code></i>"
    )

    buttons = []
    for i in range(0, len(page_items), 2):
        row = []
        for it in page_items[i:i+2]:
            nama_clean = (it["nama"] or "").strip().title()
            if not nama_clean or nama_clean == "-":
                nama_clean = it["sku"]
            nama_clean = (
                nama_clean.replace("Violla Sweet Cream", "Violla Sweet")
                          .replace("Xt Spray 10 Ml", "XT Spray 10ml")
            )
            if len(nama_clean) > 15:
                nama_clean = nama_clean[:14] + "…"
            button_label = f"🏷️ {nama_clean} ({it['qty']})"
            row.append({
                "text": button_label,
                "callback_data": f"cb_p_opname_{it['sku']}"
            })
        buttons.append(row)

    nav_row = []
    if page > 1:
        nav_row.append({"text": "⬅️ Prev", "callback_data": f"btn_opname_p{page - 1}"})
    nav_row.append({"text": f"📄 Hal {page}/{total_pages}", "callback_data": "btn_noop"})
    if page < total_pages:
        nav_row.append({"text": "Next ➡️", "callback_data": f"btn_opname_p{page + 1}"})
    buttons.append(nav_row)

    buttons.append([{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}])
    return text, {"inline_keyboard": buttons}


def get_opname_qty_markup(sku: str) -> Tuple[str, dict]:
    """Menampilkan pilihan selisih koreksi stock opname."""
    nama = sheets_manager.get_nama_standar_by_sku(sku)
    cur_qty = sheets_manager.get_stok_by_sku(sku)
    text = (
        f"🔄 <b>PILIH PENYESUAIAN STOCK OPNAME:</b>\n"
        f"━━━━━━━━━━━━━━━━━━━━━━\n"
        f"📦 <b>Nama Produk:</b> {nama}\n"
        f"🏷️ <b>SKU:</b> <code>[{sku}]</code>\n"
        f"📊 <b>Stok Gudang Saat Ini:</b> <b>{cur_qty} pcs</b>\n\n"
        f"Pilih salah satu jenis koreksi fisik di bawah ini:"
    )
    buttons = [
        [
            {"text": "💥 -1 pcs (Pecah/Rusak)", "callback_data": f"do_opname_{sku}_-1_pecah"},
            {"text": "💥 -2 pcs (Pecah/Rusak)", "callback_data": f"do_opname_{sku}_-2_pecah"}
        ],
        [
            {"text": "📉 -5 pcs (Selisih Kurang)", "callback_data": f"do_opname_{sku}_-5_selisih"},
            {"text": "📈 +5 pcs (Fisik Lebih)", "callback_data": f"do_opname_{sku}_5_lebih"}
        ],
        [
            {"text": "🔙 Batal / Pilih Produk Lain", "callback_data": "btn_opname_menu"}
        ]
    ]
    return text, {"inline_keyboard": buttons}


def build_resi_action_markup(queue_id: str, is_printed: bool = False, printed_note: str = "") -> dict:
    """Membuat inline keyboard di bawah resi dengan indikator status cetak (⏳ Belum / ✅ Sudah Dicetak)."""
    if is_printed:
        suffix = f" ({printed_note})" if printed_note else ""
        status_btn_text = f"✅ SUDAH DICETAK{suffix}"
    else:
        status_btn_text = "⏳ Belum Dicetak • Tandai ✅"

    return {
        "inline_keyboard": [
            [
                {"text": "🖨️ Cetak 100x150mm (1 Hal)", "callback_data": f"cb_p150_{queue_id}"},
                {"text": "📚 Gabung Resi Hari Ini", "callback_data": "btn_print_menu"}
            ],
            [
                {"text": status_btn_text, "callback_data": f"cb_tgl_print_{queue_id}"}
            ]
        ]
    }


def sync_print_status_in_chats(entries: List[Dict[str, Any]], is_printed: bool = True, actor_name: str = ""):
    """
    Memperbarui tombol status cetak (⏳ / ✅) pada pesan bot di grup serta memberi/menghapus
    reaction 👍 pada pesan PDF asli resi secara paralel (best-effort).
    """
    if not entries:
        return

    now_wita = datetime.now(timezone(timedelta(hours=8)))
    short_actor = (actor_name or "Staf").strip().split()[0][:12]
    printed_note = f"{short_actor} {now_wita.strftime('%H:%M')}" if is_printed else ""

    def _sync_one(entry: Dict[str, Any]):
        try:
            c_id = int(entry.get("chat_id") or 0)
        except (ValueError, TypeError):
            c_id = 0
        if not c_id:
            return
        qid = entry.get("queue_id", "")
        b_msg_id = entry.get("bot_msg_id")
        o_msg_id = entry.get("orig_msg_id")

        if qid and b_msg_id:
            telegram_client.edit_message_reply_markup(
                c_id,
                int(b_msg_id),
                reply_markup=build_resi_action_markup(qid, is_printed=is_printed, printed_note=printed_note)
            )
        if o_msg_id:
            telegram_client.set_message_reaction(
                c_id,
                int(o_msg_id),
                emoji="👍" if is_printed else None
            )

    with ThreadPoolExecutor(max_workers=6) as pool:
        list(pool.map(_sync_one, entries[:35]))


def handle_incoming_callback_query(callback_query: dict) -> Tuple[bool, str]:
    """Menangani aksi klik tombol dari inline keyboard (100% Native Telegram)."""
    cb_id = callback_query.get("id")
    data = callback_query.get("data", "")
    message = callback_query.get("message", {})
    chat = message.get("chat", {})
    chat_id = chat.get("id")
    message_id = message.get("message_id")
    from_user = callback_query.get("from", {})
    user_id = from_user.get("id")
    user_name = (from_user.get("first_name", "") + " " + from_user.get("last_name", "")).strip() or "Admin"

    chat_type = chat.get("type", "")
    is_print_cb = data.startswith((
        "btn_print_menu", "btn_rekap_kirim", "btn_gudang", "btn_deadline",
        "cb_p150_", "cb_merge_", "cb_print_", "cb_tgl_print_",
        "cb_ret_ok_", "cb_ret_bad_", "cb_ret_ok|", "cb_ret_bad|"
    ))

    # Verifikasi Otorisasi: Tombol admin hanya bisa diklik oleh user yang terotorisasi,
    # kecuali tombol cetak/gabung resi di grup operasional yang boleh diakses staf/seller.
    if not is_user_authorized(user_id) and not (is_print_cb and chat_type in ["group", "supergroup"]):
        telegram_client.answer_callback_query(
            cb_id,
            text="🔒 Akses Ditolak: Anda belum login! Silakan ketik PIN Admin di chat terlebih dahulu.",
            show_alert=True
        )
        return False, "callback_unauthorized"

    if not data.startswith("cb_tgl_print_"):
        toast_map = {
            "cb_p150_": "⏳ Menyiapkan PDF resi 100x150mm...",
            "cb_merge_": "⏳ Menggabungkan resi ke PDF 100x150mm...",
            "btn_export": "⏳ Menyiapkan laporan Excel...",
            "do_restok_": "⏳ Memperbarui stok...",
            "do_opname_": "⏳ Menyimpan stock opname...",
            "cb_print_mark_done": "⏳ Memperbarui status cetak...",
            "btn_print_menu": "⏳ Memuat antrian cetak...",
            "btn_rekap_kirim": "⏳ Menghitung rekap pengiriman & ekspedisi...",
            "btn_gudang": "⏳ Memuat stok multi-gudang...",
            "btn_deadline": "⏳ Memeriksa batas kirim & resi belum cetak...",
            "cb_ret_ok_": "⏳ Memproses retur layak jual (+Stok)...",
            "cb_ret_bad_": "⏳ Mencatat retur rusak/cacat...",
            "cb_ret_ok|": "⏳ Memproses retur layak jual (+Stok)...",
            "cb_ret_bad|": "⏳ Mencatat retur rusak/cacat...",
            "btn_leaderboard": "⏳ Memuat leaderboard...",
            "btn_seller_detail": "⏳ Memuat rincian seller...",
            "btn_stok_p": "⏳ Memuat katalog stok...",
            "btn_restok_menu": "⏳ Memuat daftar produk...",
            "btn_opname_menu": "⏳ Memuat daftar opname...",
        }
        toast_text = None
        for prefix, msg_txt in toast_map.items():
            if data.startswith(prefix):
                toast_text = msg_txt
                break
        telegram_client.answer_callback_query(cb_id, text=toast_text)

    if data.startswith(("cb_p150_", "cb_merge_", "btn_export")):
        telegram_client.send_chat_action(chat_id, "upload_document")
    else:
        telegram_client.send_chat_action(chat_id, "typing")

    # 0. Fitur Gabung & Cetak Resi 100x150mm (Bisa dari Grup maupun Admin Japri)
    if data == "btn_print_menu":
        p_text, p_markup = get_print_queue_menu_markup(chat_type=chat_type)
        if message.get("reply_markup") and "GABUNG" in (message.get("text") or ""):
            telegram_client.edit_message_text(chat_id, message_id, p_text, reply_markup=p_markup)
        else:
            telegram_client.send_message_with_keyboard(chat_id, p_text, reply_markup=p_markup, parse_mode="HTML")
        return True, "cb_print_menu"

    elif data.startswith("cb_p150_"):
        queue_id = data.replace("cb_p150_", "").strip()
        loading_id = telegram_client.send_message_returning_id(
            chat_id,
            "⏳ <i>Sedang memproses &amp; mengonversi resi ke ukuran 100mm x 150mm...</i>",
            reply_to_message_id=message_id,
            parse_mode="HTML"
        )
        entry = sheets_manager.get_print_queue_item_by_id(queue_id)
        if not entry:
            telegram_client.send_or_edit_message(
                chat_id,
                "⚠️ Data file resi tersebut tidak ditemukan di antrian cetak.",
                reply_to_message_id=message_id,
                loading_msg_id=loading_id
            )
            return False, "print_item_not_found"

        pdf_bytes, stats = merge_resis_to_single_pdf([entry], compact_one_page=True)
        if not pdf_bytes:
            telegram_client.send_or_edit_message(
                chat_id,
                "⚠️ Gagal mengunduh atau mengonversi resi ke format 100mm x 150mm.",
                reply_to_message_id=message_id,
                loading_msg_id=loading_id
            )
            return False, "single_pdf_failed"

        no_resi_label = entry.get("no_resi") or queue_id
        out_name = f"Resi_{no_resi_label}_100x150mm.pdf"
        cap = (
            f"🖨️ <b>RESI SIAP CETAK (100mm x 150mm)</b>\n"
            f"📋 <b>Resi:</b> <code>{no_resi_label}</code> | ⚡ <b>{entry.get('layanan', 'REGULER')}</b>\n"
            f"📦 <b>Produk:</b> {entry.get('items_summary') or '-'}\n"
            f"📄 <i>Diringkas dari {stats['total_orig_pages']} hal → {stats['total_out_pages']} hal • No. HP otomatis ditutupi 🔒.</i>"
        )
        telegram_client.send_document(
            chat_id, pdf_bytes, out_name, caption=cap,
            reply_to_message_id=message_id, parse_mode="HTML", mime_type="application/pdf"
        )
        telegram_client.delete_message(chat_id, loading_id)
        sheets_manager.mark_print_queue_printed([queue_id], printed_by=user_name, status="TERCETAK")
        entry["chat_id"] = str(chat_id)
        entry["bot_msg_id"] = message_id
        if not entry.get("orig_msg_id"):
            entry["orig_msg_id"] = (message.get("reply_to_message") or {}).get("message_id")
        sync_print_status_in_chats([entry], is_printed=True, actor_name=user_name)
        return True, "cb_single_p150_sent"

    elif data.startswith("cb_tgl_print_"):
        queue_id = data.replace("cb_tgl_print_", "").strip()
        entry = sheets_manager.get_print_queue_item_by_id(queue_id)
        if not entry:
            telegram_client.answer_callback_query(cb_id, text="⚠️ Data resi tidak ditemukan di antrian.", show_alert=True)
            return False, "toggle_print_not_found"

        new_is_printed = entry.get("status_cetak") != "TERCETAK"
        new_status = "TERCETAK" if new_is_printed else "BELUM"
        sheets_manager.mark_print_queue_printed([queue_id], printed_by=user_name, status=new_status)

        now_wita = datetime.now(timezone(timedelta(hours=8)))
        short_actor = (user_name or "Staf").strip().split()[0][:12]
        note = f"{short_actor} {now_wita.strftime('%H:%M')}" if new_is_printed else ""

        telegram_client.edit_message_reply_markup(
            chat_id,
            message_id,
            reply_markup=build_resi_action_markup(queue_id, is_printed=new_is_printed, printed_note=note)
        )
        orig_mid = entry.get("orig_msg_id") or (message.get("reply_to_message") or {}).get("message_id")
        react_ok = True
        if orig_mid:
            react_ok = telegram_client.set_message_reaction(
                chat_id,
                int(orig_mid),
                emoji="👍" if new_is_printed else None
            )
        toast_txt = (
            "✅ Resi ditandai SUDAH DICETAK!"
            if (new_is_printed and react_ok)
            else ("✅ Ditandai SUDAH DICETAK! (Jadikan bot Admin grup agar emoji 👍 muncul di PDF)" if new_is_printed else "⏳ Dikembalikan ke status BELUM DICETAK.")
        )
        telegram_client.answer_callback_query(cb_id, text=toast_txt, show_alert=False)
        return True, "cb_tgl_print_updated"

    elif data in ["cb_merge_unprinted_compact", "cb_merge_unprinted_full", "cb_merge_all_compact"]:
        only_unprinted = data in ["cb_merge_unprinted_compact", "cb_merge_unprinted_full"]
        compact_one_page = data != "cb_merge_unprinted_full"
        loading_id = telegram_client.send_message_returning_id(
            chat_id,
            "⏳ <i>Sedang memeriksa antrian, mengunduh resi, menutup No. HP, &amp; menggabungkan ke PDF 100mm x 150mm...</i>",
            reply_to_message_id=message_id,
            parse_mode="HTML"
        )
        entries = sheets_manager.get_print_queue_items(only_unprinted=only_unprinted)
        if not entries:
            telegram_client.send_or_edit_message(
                chat_id,
                "ℹ️ Belum ada resi dalam antrian cetak untuk pilihan ini.",
                reply_to_message_id=message_id,
                loading_msg_id=loading_id
            )
            return False, "print_queue_empty"

        if only_unprinted:
            # Tandai lebih awal sebelum download paralel agar webhook retry tidak memproses antrian dua kali
            sheets_manager.mark_print_queue_printed([e["queue_id"] for e in entries], printed_by=user_name, status="TERCETAK")

        pdf_bytes, stats = merge_resis_to_single_pdf(entries, compact_one_page=compact_one_page)
        if not pdf_bytes:
            telegram_client.send_or_edit_message(
                chat_id,
                "⚠️ Gagal menggabungkan resi menjadi file PDF.",
                reply_to_message_id=message_id,
                loading_msg_id=loading_id
            )
            return False, "merge_pdf_failed"

        now_wita = datetime.now(timezone(timedelta(hours=8)))
        mode_tag = "Ringkas" if compact_one_page else "Lengkap"
        out_name = f"Resi_Gabungan_{mode_tag}_100x150mm_{now_wita.strftime('%Y%m%d_%H%M')}.pdf"
        lc = stats.get("layanan_counts", {})
        lc_parts = [f"{k}: {v}" for k, v in lc.items() if v > 0]
        cap = (
            f"🖨️ <b>FILE GABUNGAN RESI SIAP CETAK (100mm x 150mm)</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"📦 <b>Total Resi Digabung:</b> <b>{stats['total_resi']} resi</b>\n"
            f"📄 <b>Halaman:</b> {stats['total_orig_pages']} hal asli → <b>{stats['total_out_pages']} halaman cetak</b>\n"
            f"📐 <b>Ukuran Standar:</b> 100mm x 150mm (Mode {mode_tag})\n"
            f"🚚 <b>Layanan:</b> {', '.join(lc_parts) or '-'}\n"
            f"<i>Semua resi sudah diberi stempel produk, No. HP ditutupi 🔒, &amp; diurutkan prioritas.</i>"
        )
        telegram_client.send_document(
            chat_id, pdf_bytes, out_name, caption=cap,
            parse_mode="HTML", mime_type="application/pdf"
        )
        telegram_client.delete_message(chat_id, loading_id)
        if only_unprinted:
            sync_print_status_in_chats(entries, is_printed=True, actor_name=user_name)
        return True, "cb_merged_pdf_sent"

    elif data == "cb_print_mark_done":
        unprinted = sheets_manager.get_print_queue_items(only_unprinted=True)
        cnt = sheets_manager.mark_print_queue_printed([e["queue_id"] for e in unprinted], printed_by=user_name, status="TERCETAK")
        if unprinted:
            sync_print_status_in_chats(unprinted, is_printed=True, actor_name=user_name)
        p_text, p_markup = get_print_queue_menu_markup(chat_type=chat_type)
        if cnt > 0:
            note = f"✅ <b>{cnt} resi</b> telah ditandai sudah dicetak (tombol status &amp; tanda 👍 diperbarui).\n\n"
        else:
            note = "ℹ️ <i>Seluruh resi yang ada saat ini sudah berstatus <b>SUDAH DICETAK</b> sebelumnya.</i>\n\n"
        telegram_client.edit_message_text(chat_id, message_id, note + p_text, reply_markup=p_markup)
        return True, "cb_print_marked_done"

    # 1. Menu Utama
    elif data == "btn_menu_utama":
        is_sa = is_superadmin(user_id)
        role_label = "Superadmin (Owner) 👑" if is_sa else "Admin Gudang 🚀"
        dashboard_text = (
            f"🎛️ <b>PANEL KENDALI GUDANG TIRA ({role_label})</b> 👋\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"Halo <b>{user_name}</b>! Seluruh kontrol dan pencatatan gudang dapat dilakukan langsung di Telegram tanpa perlu membuka web:\n\n"
            f"Silakan pilih menu aksi cepat di bawah ini:"
        )
        telegram_client.edit_message_text(
            chat_id, message_id, dashboard_text, reply_markup=get_admin_dashboard_markup(is_superadmin_user=is_sa)
        )
        return True, "cb_menu_utama"

    # 2. Katalog Sisa Stok (Pagination)
    elif data.startswith("btn_stok_p"):
        try:
            page_num = int(data.replace("btn_stok_p", ""))
        except ValueError:
            page_num = 1
        stok_text, stok_markup = get_stok_page_content(page_num)
        telegram_client.edit_message_text(chat_id, message_id, stok_text, reply_markup=stok_markup)
        return True, "cb_stok_page"

    # 3. Menu Pilihan Produk Restok (dengan Pagination)
    elif data == "btn_restok_menu" or data.startswith("btn_restok_p"):
        page_num = 1
        if data.startswith("btn_restok_p"):
            try:
                page_num = int(data.replace("btn_restok_p", ""))
            except ValueError:
                page_num = 1
        menu_text, menu_markup = get_restok_menu_markup(page=page_num)
        telegram_client.edit_message_text(chat_id, message_id, menu_text, reply_markup=menu_markup)
        return True, "cb_restok_menu"

    # 4. Pilih Jumlah Restok untuk SKU Tertentu
    elif data.startswith("cb_p_restok_"):
        sku = data.replace("cb_p_restok_", "").strip()
        qty_text, qty_markup = get_restok_qty_markup(sku)
        telegram_client.edit_message_text(chat_id, message_id, qty_text, reply_markup=qty_markup)
        return True, "cb_p_restok"

    # 5. Eksekusi Restok Cepat
    elif data.startswith("do_restok_"):
        parts = data.split("_")
        sku = parts[2]
        qty = int(parts[3])
        nama_resmi = sheets_manager.get_nama_standar_by_sku(sku)
        cur_qty, new_qty, _, _ = sheets_manager.update_or_create_stok(sku, qty, action="MASUK")
        sheets_manager.record_mutasi(
            tipe="MASUK",
            kode_sku=sku,
            nama_barang=nama_resmi,
            qty=qty,
            sisa_stok=new_qty,
            pengirim=user_name,
            keterangan="Restok 1-Klik Telegram"
        )
        # Broadcast ke seluruh grup aktif
        broadcast_restok_to_groups(sku, nama_resmi, qty, new_qty, admin_name=user_name)

        success_text = (
            f"✅ <b>RESTOK 1-KLIK BERHASIL!</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"🏷️ <b>SKU:</b> <code>[{sku}]</code>\n"
            f"📦 <b>Produk:</b> {nama_resmi}\n"
            f"🔺 <b>Qty Masuk:</b> +{qty} pcs\n"
            f"📊 <b>Total Stok Sekarang:</b> <b>{new_qty} pcs</b>\n\n"
            f"📢 <i>Pengumuman restok otomatis telah disiarkan ke seluruh grup logistik!</i> 🚀"
        )
        success_markup = {
            "inline_keyboard": [
                [{"text": "📥 Restok Produk Lain", "callback_data": "btn_restok_menu"}],
                [{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}]
            ]
        }
        telegram_client.edit_message_text(chat_id, message_id, success_text, reply_markup=success_markup)
        return True, "cb_restok_executed"

    # 6. Menu Pilihan Produk Stock Opname (dengan Pagination)
    elif data == "btn_opname_menu" or data.startswith("btn_opname_p"):
        page_num = 1
        if data.startswith("btn_opname_p"):
            try:
                page_num = int(data.replace("btn_opname_p", ""))
            except ValueError:
                page_num = 1
        menu_text, menu_markup = get_opname_menu_markup(page=page_num)
        telegram_client.edit_message_text(chat_id, message_id, menu_text, reply_markup=menu_markup)
        return True, "cb_opname_menu"

    # 7. Pilih Penyesuaian Opname untuk SKU Tertentu
    elif data.startswith("cb_p_opname_"):
        sku = data.replace("cb_p_opname_", "").strip()
        qty_text, qty_markup = get_opname_qty_markup(sku)
        telegram_client.edit_message_text(chat_id, message_id, qty_text, reply_markup=qty_markup)
        return True, "cb_p_opname"

    # 8. Eksekusi Stock Opname Cepat
    elif data.startswith("do_opname_"):
        parts = data.split("_")
        sku = parts[2]
        diff_qty = int(parts[3])
        alasan_code = parts[4] if len(parts) > 4 else "koreksi"
        alasan_map = {
            "pecah": "Barang Pecah/Rusak saat Bongkar Muat",
            "selisih": "Selisih Kurang saat Hitung Fisik Gudang",
            "lebih": "Fisik Lebih Banyak saat Hitung Fisik"
        }
        alasan_str = alasan_map.get(alasan_code, "Koreksi Fisik Mingguan")

        cur_qty, new_qty, success, nama_barang = sheets_manager.perform_stock_opname(
            sku, diff_qty, alasan_str, admin_name=user_name
        )

        tanda = "+" if diff_qty >= 0 else ""
        res_text = (
            f"✅ <b>KOREKSI STOCK OPNAME BERHASIL!</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"🏷️ <b>SKU:</b> <code>[{sku}]</code>\n"
            f"📦 <b>Produk:</b> {nama_barang}\n"
            f"📉 <b>Penyesuaian:</b> <b>{tanda}{diff_qty} pcs</b>\n"
            f"📊 <b>Stok:</b> {cur_qty} pcs ➡️ <b>{new_qty} pcs</b>\n"
            f"📝 <b>Alasan:</b> <i>{alasan_str}</i>\n"
            f"👤 <b>Petugas:</b> {user_name}\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"<i>Tercatat resmi di Tab Riwayat_Mutasi sebagai OPNAME.</i>"
        )
        res_markup = {
            "inline_keyboard": [
                [{"text": "🔄 Opname Produk Lain", "callback_data": "btn_opname_menu"}],
                [{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}]
            ]
        }
        telegram_client.edit_message_text(chat_id, message_id, res_text, reply_markup=res_markup)
        return True, "cb_opname_executed"

    # 9. Panduan Tambah Master SKU
    elif data == "btn_tambah_sku":
        msg = (
            "➕ <b>PANDUAN TAMBAH MASTER SKU BARU:</b>\n"
            "━━━━━━━━━━━━━━━━━━━━━━\n"
            "Ketik perintah di chat ini dengan format:\n"
            "<code>/tambah_sku [Kode_SKU] | [Nama_Standar] | [Stok_Awal]</code>\n\n"
            "Contoh (klik untuk salin):\n"
            "<code>/tambah_sku MHPD 029 | KOPI MANTAP | 100</code>"
        )
        markup = {"inline_keyboard": [[{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}]]}
        telegram_client.edit_message_text(chat_id, message_id, msg, reply_markup=markup)
        return True, "cb_tambah_sku_sent"

    # 10. Leaderboard Seller Langsung di Chat
    elif data == "btn_leaderboard":
        lb_text = sheets_manager.get_leaderboard_text()
        markup = {"inline_keyboard": [
            [{"text": "👥 Rincian Lengkap Semua Seller", "callback_data": "btn_seller_detail"}],
            [{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}]
        ]}
        telegram_client.edit_message_text(chat_id, message_id, lb_text, reply_markup=markup)
        return True, "cb_leaderboard_sent"

    elif data == "btn_seller_detail":
        detail_text = sheets_manager.get_seller_detail_text()
        markup = {"inline_keyboard": [
            [{"text": "🏆 Kembali ke Leaderboard", "callback_data": "btn_leaderboard"}],
            [{"text": "🔙 Menu Utama", "callback_data": "btn_menu_utama"}]
        ]}
        telegram_client.edit_message_text(chat_id, message_id, detail_text, reply_markup=markup)
        return True, "cb_seller_detail_sent"

    elif data == "btn_rekap_kirim":
        recap_text = sheets_manager.get_packing_recap_text(is_closing=False)
        recap_btns = [
            [
                {"text": "🔄 Refresh Rekap", "callback_data": "btn_rekap_kirim"},
                {"text": "🖨️ Gabung & Cetak Resi", "callback_data": "btn_print_menu"}
            ]
        ]
        if chat_type == "private":
            recap_btns.append([{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}])
        telegram_client.edit_message_text(chat_id, message_id, recap_text, reply_markup={"inline_keyboard": recap_btns})
        return True, "cb_rekap_kirim_sent"

    elif data == "btn_gudang":
        wh_text = sheets_manager.get_multi_warehouse_overview()
        wh_btns = [[{"text": "🔄 Refresh Stok Gudang", "callback_data": "btn_gudang"}]]
        if chat_type == "private":
            wh_btns.append([{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}])
        telegram_client.edit_message_text(chat_id, message_id, wh_text, reply_markup={"inline_keyboard": wh_btns})
        return True, "cb_gudang_sent"

    elif data == "btn_deadline":
        dl_text = sheets_manager.get_deadline_and_unprinted_summary(compact=False)
        dl_btns = [
            [
                {"text": "⚡ Gabung & Cetak Belum Tercetak", "callback_data": "cb_merge_unprinted_compact"},
                {"text": "🔄 Refresh", "callback_data": "btn_deadline"}
            ]
        ]
        if chat_type == "private":
            dl_btns.append([{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}])
        telegram_client.edit_message_text(chat_id, message_id, dl_text, reply_markup={"inline_keyboard": dl_btns})
        return True, "cb_deadline_sent"

    elif data.startswith(("cb_ret_ok_", "cb_ret_bad_", "cb_ret_ok|", "cb_ret_bad|")):
        is_ok = data.startswith(("cb_ret_ok_", "cb_ret_ok|"))
        kondisi = "LAYAK" if is_ok else "RUSAK"
        items_to_ret: List[Dict[str, Any]] = []
        if "|" in data:
            parts = data.split("|", 2)
            no_resi_ret = parts[1].strip() if len(parts) > 1 else ""
            raw_items_str = parts[2].strip() if len(parts) > 2 else ""
            for tok in raw_items_str.split(","):
                if ":" in tok:
                    s_code, q_str = tok.split(":", 1)
                    if s_code.strip() and q_str.strip().isdigit():
                        items_to_ret.append({"kode_sku": s_code.strip().upper(), "qty": int(q_str.strip())})
        else:
            no_resi_ret = data.replace("cb_ret_ok_", "").replace("cb_ret_bad_", "").strip()
            items_to_ret = sheets_manager.lookup_resi_items_for_return(no_resi_ret)

        if not items_to_ret:
            telegram_client.edit_message_text(
                chat_id,
                message_id,
                f"⚠️ Rincian barang untuk resi <code>{no_resi_ret or '-'}</code> tidak ditemukan di riwayat. "
                f"Silakan ketik manual:\n<code>/retur {'layak' if is_ok else 'rusak'} {no_resi_ret or 'NORESI'} [SKU] [Qty]</code>"
            )
            return False, "retur_items_not_found"

        wh_name = get_group_warehouse(chat_id) if chat_type in ["group", "supergroup"] else "PUSAT"
        ok_ret, msg_ret, proc_ret = sheets_manager.process_resi_return(
            no_resi=no_resi_ret,
            items=items_to_ret,
            kondisi=kondisi,
            pengirim=user_name,
            warehouse=wh_name
        )
        if not ok_ret:
            telegram_client.edit_message_text(chat_id, message_id, f"⚠️ {msg_ret}")
            return False, "retur_failed"

        ret_msg = format_return_confirmation_message(no_resi_ret, proc_ret, kondisi, user_name, warehouse=wh_name)
        telegram_client.edit_message_text(chat_id, message_id, ret_msg)
        return True, "cb_retur_processed"

    # 11. Unduh File Excel Langsung ke Chat
    elif data == "btn_export":
        loading_id = telegram_client.send_message_returning_id(
            chat_id,
            "⏳ <i>Sedang membuat dokumen Excel laporan gudang (.xlsx)...</i>",
            parse_mode="HTML"
        )
        excel_bytes, filename, total_keluar, total_masuk, total_baris = sheets_manager.export_excel_bytes()
        caption = (
            f"📊 <b>DOKUMEN LAPORAN GUDANG SIAP!</b>\n"
            f"📁 <code>{filename}</code> | Keluar: <b>{total_keluar} pcs</b> | Masuk: <b>{total_masuk} pcs</b>\n"
            f"<i>File Excel terlampir siap dibuka langsung di HP / Komputer.</i>"
        )
        telegram_client.send_document(chat_id, excel_bytes, filename, caption=caption, parse_mode="HTML")
        telegram_client.delete_message(chat_id, loading_id)
        return True, "cb_export_sent"

    # 12. Menu Khusus Superadmin (Kelola Admin & Keamanan)
    elif data == "btn_superadmin_menu":
        if not is_superadmin(user_id):
            telegram_client.answer_callback_query(
                cb_id, text="⛔ Akses Ditolak: Fitur ini khusus untuk Superadmin (Owner).", show_alert=True
            )
            return False, "superadmin_forbidden"
        sa_text, sa_markup = get_superadmin_menu_markup()
        telegram_client.edit_message_text(chat_id, message_id, sa_text, reply_markup=sa_markup)
        return True, "cb_superadmin_menu"

    # 13. Superadmin: Daftar Seluruh Admin
    elif data == "btn_sa_list":
        if not is_superadmin(user_id):
            telegram_client.answer_callback_query(cb_id, text="⛔ Khusus Superadmin.", show_alert=True)
            return False, "superadmin_forbidden"
        auth_data = load_authorized_admins()
        current_pin = get_current_pin()
        admins = auth_data.get("admins", {})
        sa_list = []
        adm_list = []
        for str_uid, info in admins.items():
            try:
                line = f"• <b>{info.get('name', 'Admin')}</b> (<code>{str_uid}</code>) - Ditambahkan: {info.get('added_at', '-')[:10]}"
                if info.get("role") == "superadmin" or int(str_uid) in auth_data.get("superadmin_ids", []):
                    sa_list.append(line)
                else:
                    adm_list.append(line)
            except Exception:
                continue

        list_text = (
            "👥 <b>DAFTAR STAF & ROLE ADMIN GUDANG:</b>\n"
            "━━━━━━━━━━━━━━━━━━━━━━\n"
            f"👑 <b>Superadmin (Owner):</b>\n" + ("\n".join(sa_list) or "• Belum diset") + "\n\n"
            f"🛠️ <b>Admin Gudang Terdaftar:</b>\n" + ("\n".join(adm_list) or "• Belum ada staf admin tambahan") + "\n\n"
            f"🔑 <b>PIN Masuk Aktif:</b> <code>{current_pin}</code>\n"
            "━━━━━━━━━━━━━━━━━━━━━━\n"
            "<i>💡 Untuk menambah staf baru, klik tombol 'Tambah Admin' atau ketik <code>/tambah_admin [ID] [Nama]</code></i>"
        )
        back_markup = {
            "inline_keyboard": [
                [{"text": "➕ Tambah Admin Baru", "callback_data": "btn_sa_add"}],
                [{"text": "🔙 Kembali ke Menu Superadmin", "callback_data": "btn_superadmin_menu"}]
            ]
        }
        telegram_client.edit_message_text(chat_id, message_id, list_text, reply_markup=back_markup)
        return True, "cb_sa_list"

    # 14. Superadmin: Panduan Tambah Admin Baru
    elif data == "btn_sa_add":
        if not is_superadmin(user_id):
            telegram_client.answer_callback_query(cb_id, text="⛔ Khusus Superadmin.", show_alert=True)
            return False, "superadmin_forbidden"
        add_text = (
            "➕ <b>CARA MENAMBAH ADMIN BARU:</b>\n"
            "━━━━━━━━━━━━━━━━━━━━━━\n"
            "Superadmin dapat mendaftarkan ID Telegram staf agar langsung bisa mengakses bot secara japri tanpa perlu memasukkan PIN:\n\n"
            "Ketik perintah di chat ini:\n"
            "<code>/tambah_admin [ID_Telegram] [Nama_Staf]</code>\n\n"
            "Contoh:\n"
            "<code>/tambah_admin 7957273991 Dwi Cahya</code>\n\n"
            "<i>💡 Minta staf untuk membuka chat @mh_gudang_bot lalu ketik /start. Bot akan menampilkan ID Telegram staf tersebut di layar ponsel mereka.</i>"
        )
        back_markup = {
            "inline_keyboard": [
                [{"text": "👥 Lihat Daftar Admin", "callback_data": "btn_sa_list"}],
                [{"text": "🔙 Kembali ke Menu Superadmin", "callback_data": "btn_superadmin_menu"}]
            ]
        }
        telegram_client.edit_message_text(chat_id, message_id, add_text, reply_markup=back_markup)
        return True, "cb_sa_add"

    # 15. Superadmin: Menu Cabut Hak Akses Admin
    elif data == "btn_sa_del_menu":
        if not is_superadmin(user_id):
            telegram_client.answer_callback_query(cb_id, text="⛔ Khusus Superadmin.", show_alert=True)
            return False, "superadmin_forbidden"
        del_text, del_markup = get_sa_delete_admin_markup()
        telegram_client.edit_message_text(chat_id, message_id, del_text, reply_markup=del_markup)
        return True, "cb_sa_del_menu"

    # 16. Superadmin: Eksekusi Cabut Hak Akses
    elif data.startswith("cb_sa_del_"):
        if not is_superadmin(user_id):
            telegram_client.answer_callback_query(cb_id, text="⛔ Khusus Superadmin.", show_alert=True)
            return False, "superadmin_forbidden"
        target_uid = int(data.replace("cb_sa_del_", ""))
        ok, msg = remove_admin_member(target_uid)
        del_text, del_markup = get_sa_delete_admin_markup()
        res_text = f"✅ <b>HASIL:</b> {msg}\n\n" + del_text
        telegram_client.edit_message_text(chat_id, message_id, res_text, reply_markup=del_markup)
        return True, "cb_sa_del_executed"

    # 17. Superadmin: Panduan Ganti PIN Gudang
    elif data == "btn_sa_change_pin":
        if not is_superadmin(user_id):
            telegram_client.answer_callback_query(cb_id, text="⛔ Khusus Superadmin.", show_alert=True)
            return False, "superadmin_forbidden"
        current_pin = get_current_pin()
        pin_text = (
            "🔑 <b>CARA MENGGANTI PIN GUDANG:</b>\n"
            "━━━━━━━━━━━━━━━━━━━━━━\n"
            f"PIN aktif saat ini: <code>{current_pin}</code>\n\n"
            "Untuk mengatur PIN masuk baru, ketik perintah:\n"
            "<code>/ubah_pin [PIN_BARU]</code>\n\n"
            "Contoh:\n"
            "<code>/ubah_pin 5678</code>\n\n"
            "<i>💡 PIN baru harus berupa 4 hingga 8 digit angka. Setelah diubah, staf yang login dengan PIN lama akan otomatis terputus dan wajib memasukkan PIN baru ini.</i>"
        )
        back_markup = {
            "inline_keyboard": [
                [{"text": "🔙 Kembali ke Menu Superadmin", "callback_data": "btn_superadmin_menu"}]
            ]
        }
        telegram_client.edit_message_text(chat_id, message_id, pin_text, reply_markup=back_markup)
        return True, "cb_sa_change_pin"

    # 18. Superadmin: Kunci / Reset Semua Sesi Staf
    elif data == "btn_sa_reset_sessions":
        if not is_superadmin(user_id):
            telegram_client.answer_callback_query(cb_id, text="⛔ Khusus Superadmin.", show_alert=True)
            return False, "superadmin_forbidden"
        count = reset_all_admin_sessions(except_superadmin=True)
        current_pin = get_current_pin()
        reset_text = (
            f"🔒 <b>SELURUH SESI LOGIN STAF TELAH DIKUNCI!</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"Sebanyak <b>{count} sesi login</b> staf admin telah dikeluarkan (logged out).\n"
            f"Staf admin yang ingin membuka bot kembali wajib memasukkan PIN aktif: <code>{current_pin}</code>."
        )
        back_markup = {
            "inline_keyboard": [
                [{"text": "🔙 Kembali ke Menu Superadmin", "callback_data": "btn_superadmin_menu"}]
            ]
        }
        telegram_client.edit_message_text(chat_id, message_id, reset_text, reply_markup=back_markup)
        return True, "cb_sa_reset_sessions"

    elif data == "btn_noop":
        return True, "noop"

    return False, "unknown_callback"


def format_return_confirmation_message(
    no_resi: str,
    processed_items: List[Dict[str, Any]],
    kondisi: str,
    actor_name: str,
    warehouse: str = "PUSAT"
) -> str:
    """Memformat pesan konfirmasi hasil pencatatan paket retur / batal."""
    is_ok = (kondisi or "").upper() == "LAYAK"
    title = "✅ <b>RETUR LAYAK JUAL (STOK KEMBALI MASUK)</b>" if is_ok else "⚠️ <b>RETUR BARANG RUSAK / CACAT (LOG AUDIT)</b>"
    status_note = (
        "Stok telah ditambahkan kembali ke stok siap jual &amp; dicatat terpisah sebagai <code>RETUR_LAYAK</code>."
        if is_ok
        else "Stok siap jual <b>TIDAK</b> ditambah agar tidak tercampur barang rusak; tercatat sebagai <code>RETUR_RUSAK</code>."
    )
    lines = [title, "━━━━━━━━━━━━━━━━━━━━━━"]
    if no_resi:
        lines.append(f"📋 <b>No. Resi:</b> <code>{no_resi}</code>")
    if warehouse and warehouse != "PUSAT":
        lines.append(f"🏢 <b>Gudang:</b> {warehouse}")
    lines.append(f"👤 <b>Diproses oleh:</b> {actor_name}\n")

    for idx, p in enumerate(processed_items, 1):
        delta_str = f"+{p['qty']} pcs" if is_ok else f"{p['qty']} pcs (Rusak)"
        lines.append(
            f"{idx}. <b>[{p['sku']}]</b> {p['nama']}\n"
            f"   ↩️ {delta_str} | Stok Jual Sekarang: <b>{p['new_qty']} pcs</b>"
        )
    lines.append("━━━━━━━━━━━━━━━━━━━━━━")
    lines.append(f"<i>{status_note}</i>")
    return "\n".join(lines)


def handle_retur_request(
    chat_id: int,
    chat_type: str,
    message_id: Optional[int],
    user_name: str,
    pesan_seller: str,
    media_bytes: Optional[bytes],
    media_mime_type: Optional[str],
    media_meta: Dict[str, Any],
    loading_msg_id: Optional[int] = None,
    raw_caption: str = ""
) -> Tuple[bool, str, dict]:
    """Menangani perintah /retur & /batal (teks no resi maupun PDF/foto resi retur)."""
    if not loading_msg_id:
        loading_msg_id = telegram_client.send_message_returning_id(
            chat_id,
            "⏳ <i>Memeriksa data resi retur / pembatalan...</i>",
            reply_to_message_id=message_id,
            parse_mode="HTML"
        )

    cmd_source = (raw_caption or "").strip() or (pesan_seller or "")
    first_line = cmd_source.splitlines()[0].strip() if cmd_source else ""
    rest_cmd = re.sub(r"^(?:/retur|/batal|retur)\b", "", first_line, flags=re.IGNORECASE).strip()

    kondisi_explicit = ""
    if re.match(r"^(layak(?:\s+jual)?|ok|baik|bagus|normal)\b", rest_cmd, flags=re.IGNORECASE):
        kondisi_explicit = "LAYAK"
        rest_cmd = re.sub(r"^(layak(?:\s+jual)?|ok|baik|bagus|normal)\b", "", rest_cmd, flags=re.IGNORECASE).strip()
    elif re.match(r"^(rusak|cacat|bad|damaged|pecah)\b", rest_cmd, flags=re.IGNORECASE):
        kondisi_explicit = "RUSAK"
        rest_cmd = re.sub(r"^(rusak|cacat|bad|damaged|pecah)\b", "", rest_cmd, flags=re.IGNORECASE).strip()

    if not rest_cmd and not media_bytes:
        guide = (
            "↩️ <b>CARA INPUT RESI RETUR / BATAL:</b>\n"
            "━━━━━━━━━━━━━━━━━━━━━━\n"
            "1️⃣ <b>Kirim PDF / Foto Resi Retur</b> dengan caption <code>/retur</code> (atau <code>/retur layak</code> / <code>/retur rusak</code>)\n"
            "2️⃣ <b>Ketik Nomor Resi:</b>\n"
            "   • <code>/retur SPXID06352295242B</code> (bot akan menanyakan kondisi Layak/Rusak)\n"
            "   • <code>/retur layak SPXID06352295242B</code> (langsung kembalikan stok)\n"
            "   • <code>/retur rusak SPXID06352295242B</code> (catat barang rusak tanpa tambah stok jual)"
        )
        telegram_client.send_or_edit_message(
            chat_id, guide, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML"
        )
        return True, "retur_guide_sent", {}

    no_resi = extract_no_resi_from_text(pesan_seller)
    if not no_resi and rest_cmd:
        first_tok = rest_cmd.split()[0].strip()
        if len(first_tok) >= 6 and any(c.isdigit() for c in first_tok):
            no_resi = first_tok.upper()

    if no_resi:
        dup_ret = sheets_manager.check_already_returned(no_resi)
        if dup_ret:
            telegram_client.send_or_edit_message(
                chat_id,
                f"⚠️ Resi <code>{no_resi}</code> sudah pernah diproses retur pada {dup_ret['timestamp']} "
                f"(<code>{dup_ret['tipe']}</code> oleh {dup_ret['pengirim']}). Stok tidak digandakan.",
                reply_to_message_id=message_id,
                loading_msg_id=loading_msg_id,
                parse_mode="HTML"
            )
            return False, "duplicate_retur_prevented", {"no_resi": no_resi}

    items: List[Dict[str, Any]] = sheets_manager.lookup_resi_items_for_return(no_resi) if no_resi else []
    in_sheet_history = bool(items)

    # Coba baca manual "[SKU] [Qty]" bila ditulis di perintah, atau via AI jika ada PDF/foto
    if not items and rest_cmd:
        cmd_wo_resi = re.sub(re.escape(no_resi), "", rest_cmd, flags=re.IGNORECASE).strip() if no_resi else rest_cmd
        if cmd_wo_resi:
            qty_manual = extract_qty_from_text(cmd_wo_resi)
            clean_prod_part = re.sub(r"\b\d+\s*(?:pcs|pc|buah|btl|botol|pack|box|dus|lusin)?\b", "", cmd_wo_resi, flags=re.IGNORECASE).strip()
            sku_manual = sheets_manager.resolve_sku_input(clean_prod_part) if clean_prod_part else None
            if sku_manual:
                items = [{"kode_sku": sku_manual, "nama_standar": sheets_manager.get_nama_standar_by_sku(sku_manual), "qty": qty_manual}]

    if not items and (media_bytes or pesan_seller):
        master_ref = sheets_manager.get_master_barang_reference()
        ai_res = gemini_normalizer.normalize(pesan_seller, master_ref, media_bytes=media_bytes, media_mime_type=media_mime_type)
        if ai_res:
            no_resi = no_resi or (ai_res.get("no_resi") or "").strip()
            fname_clean = media_meta.get("file_name_clean", "")
            for it in ai_res.get("items", []):
                k_sku = (it.get("kode_sku") or "").strip().upper()
                if not k_sku or k_sku == "UNKNOWN":
                    continue
                if len(ai_res.get("items", [])) == 1:
                    k_sku = resolve_combo_sku_from_context(
                        k_sku, it.get("nama_asli_seller", ""), fname_clean,
                        media_meta.get("cleaned_pdf_text", "") or pesan_seller,
                        sheets_manager._get_master_map(), sheets_manager.search_kamus_alias
                    )
                items.append({
                    "kode_sku": k_sku,
                    "nama_standar": sheets_manager.get_nama_standar_by_sku(k_sku),
                    "qty": max(1, int(it.get("qty") or 1))
                })

    if not items:
        telegram_client.send_or_edit_message(
            chat_id,
            f"⚠️ Tidak ditemukan rincian produk untuk retur <code>{no_resi or rest_cmd}</code>.\n"
            f"Gunakan format: <code>/retur layak {no_resi or 'NORESI'} [SKU/Produk] [Qty]</code>",
            reply_to_message_id=message_id,
            loading_msg_id=loading_msg_id,
            parse_mode="HTML"
        )
        return False, "retur_items_not_found", {}

    wh_name = get_group_warehouse(chat_id) if chat_type in ["group", "supergroup"] else "PUSAT"

    if kondisi_explicit:
        ok_ret, msg_ret, proc_ret = sheets_manager.process_resi_return(
            no_resi=no_resi,
            items=items,
            kondisi=kondisi_explicit,
            pengirim=user_name,
            warehouse=wh_name
        )
        if not ok_ret:
            telegram_client.send_or_edit_message(
                chat_id, f"⚠️ {msg_ret}", reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML"
            )
            return False, "retur_failed", {}
        ret_msg = format_return_confirmation_message(no_resi, proc_ret, kondisi_explicit, user_name, warehouse=wh_name)
        telegram_client.send_or_edit_message(
            chat_id, ret_msg, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML"
        )
        return True, "retur_processed", {"no_resi": no_resi, "kondisi": kondisi_explicit, "items": proc_ret}

    # Jika belum memilih Layak / Rusak, tampilkan tombol konfirmasi stateless
    item_lines = "\n".join(f"• <b>[{it['kode_sku']}]</b> {it.get('nama_standar') or it['kode_sku']}: <b>{it['qty']} pcs</b>" for it in items)
    compact_items = ",".join(f"{it['kode_sku']}:{it['qty']}" for it in items)
    if in_sheet_history and no_resi and len(f"cb_ret_bad_{no_resi}".encode("utf-8")) <= 64:
        cb_ok = f"cb_ret_ok_{no_resi}"
        cb_bad = f"cb_ret_bad_{no_resi}"
    else:
        cb_ok = f"cb_ret_ok|{no_resi}|{compact_items}"
        cb_bad = f"cb_ret_bad|{no_resi}|{compact_items}"

    if len(cb_ok.encode("utf-8")) > 64 or len(cb_bad.encode("utf-8")) > 64:
        ask_msg = (
            f"↩️ <b>KONFIRMASI KONDISI PAKET RETUR</b>\n━━━━━━━━━━━━━━━━━━━━━━\n"
            f"📋 <b>Resi:</b> <code>{no_resi or '-'}</code>\n{item_lines}\n\n"
            f"Silakan ketik ulang salah satu:\n"
            f"• <code>/retur layak {no_resi}</code>\n• <code>/retur rusak {no_resi}</code>"
        )
        telegram_client.send_or_edit_message(
            chat_id, ask_msg, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML"
        )
        return True, "retur_condition_prompted_text", {}

    ask_msg = (
        f"↩️ <b>KONFIRMASI KONDISI PAKET RETUR / BATAL</b>\n━━━━━━━━━━━━━━━━━━━━━━\n"
        f"📋 <b>No. Resi:</b> <code>{no_resi or '-'}</code>\n"
        f"📦 <b>Produk Terdeteksi:</b>\n{item_lines}\n\n"
        f"Pilih kondisi barang saat diterima kembali di gudang:"
    )
    ask_markup = {
        "inline_keyboard": [
            [{"text": "✅ Layak Jual (+Kembalikan ke Stok)", "callback_data": cb_ok}],
            [{"text": "❌ Rusak / Cacat (Catat Log Saja)", "callback_data": cb_bad}]
        ]
    }
    telegram_client.send_or_edit_message(
        chat_id, ask_msg, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML", reply_markup=ask_markup
    )
    return True, "retur_condition_prompted", {"no_resi": no_resi}


def handle_incoming_message(message: dict) -> Tuple[bool, str, dict]:
    """
    Memproses setiap pesan masuk dari Telegram (Webhook maupun Polling):
    1. Pemisahan Mode: Grup (khusus resi & monitoring) vs Japri (Panel Admin & Tombol)
    2. Cek Anti-Duplicate Resi
    3. Cek Leaderboard Seller
    4. Cek Stock Opname
    5. Cek Restok Masuk & Broadcast Otomatis ke Grup
    6. Ekspor Excel & Laporan
    7. Normalisasi Barang Keluar Multi-Item & Konversi Kemasan
    """
    chat = message.get("chat", {})
    chat_id = chat.get("id")
    chat_type = chat.get("type", "")
    chat_title = chat.get("title", "")
    message_id = message.get("message_id")
    from_user = message.get("from", {})
    user_id = from_user.get("id", 0)
    user_name = (from_user.get("first_name", "") + " " + from_user.get("last_name", "")).strip() or from_user.get("username", "Seller")

    if chat_type not in ["group", "supergroup", "private"]:
        return False, "unsupported_chat_type", {}

    if chat_type in ["group", "supergroup"]:
        save_active_group(chat_id, chat_title)

    telegram_client.send_chat_action(chat_id, "typing")
    loading_msg_id: Optional[int] = None
    has_media_payload = bool(message.get("document") or message.get("photo"))
    if has_media_payload and (chat_type in ["group", "supergroup"] or is_user_authorized(user_id)):
        loading_msg_id = telegram_client.send_message_returning_id(
            chat_id,
            "⏳ <i>Sedang mengunduh &amp; membaca resi...</i>",
            reply_to_message_id=message_id,
            parse_mode="HTML"
        )

    pesan_seller, media_bytes, media_mime_type, media_meta = extract_message_media_details(message)
    if not pesan_seller and not media_bytes:
        if loading_msg_id:
            telegram_client.delete_message(chat_id, loading_msg_id)
        return False, "no_content", {}

    clean_text = pesan_seller.strip().lower()

    # -------------------------------------------------------------------------
    # PEMISAHAN MODE 1: PROTEKSI PERINTAH ADMIN DI GRUP
    # -------------------------------------------------------------------------
    is_admin_cmd_attempt = clean_text.startswith((
        "/restok", "restok ", "/restok_gudang", "/tambah_sku", "/tambahsku", "/opname", "opname ",
        "/set_min_stok", "/min_stok", "/transfer_stok", "/transfer ",
        "/laporan", "laporan", "/export", "/excel", "kirim excel", "download excel",
        "unduh excel", "laporan excel", "/leaderboard", "/top_seller", "leaderboard", "top seller", "rekap seller",
        "/seller", "seller ", "cek seller", "barang seller"
    ))

    if chat_type in ["group", "supergroup"] and is_admin_cmd_attempt:
        warning_grup = (
            "⛔ <b>Perintah Dibatasi:</b>\n"
            "Perintah ini merupakan fitur internal yang hanya dapat diakses oleh Admin yang memiliki otorisasi di chat pribadi.\n\n"
            "<i>Di grup ini, Anda dapat mengecek stok barang dengan <code>/stok</code> atau mengirim resi pesanan kurir.</i>"
        )
        telegram_client.send_or_edit_message(
            chat_id, warning_grup, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML"
        )
        return False, "admin_action_blocked_in_group", {}

    # -------------------------------------------------------------------------
    # PEMISAHAN MODE 2: PANEL KHUSUS ADMIN DI CHAT PRIBADI (JAPRI) DENGAN PIN & ID
    # -------------------------------------------------------------------------
    if chat_type == "private":
        # 1. Cek Perintah Logout / Kunci
        if clean_text in ["/logout", "logout", "/kunci", "kunci"]:
            logout_admin_session(user_id)
            lock_msg = (
                "🔒 <b>PANEL ADMIN TELAH DIKUNCI (LOGOUT)</b>\n"
                "━━━━━━━━━━━━━━━━━━━━━━\n"
                "Sesi kendali Anda telah diakhiri.\n\n"
                "🔑 Silakan masukkan <b>PIN Admin</b> kembali untuk membuka menu kendali:\n"
                "<i>(Ketik langsung angka PIN atau <code>/pin [PIN]</code>)</i>"
            )
            telegram_client.send_message(chat_id, lock_msg, reply_to_message_id=message_id, parse_mode="HTML")
            return True, "admin_logged_out", {}

        # 2. Cek Manajemen Superadmin & Admin (/superadmin, /ubah_pin, /tambah_admin, /hapus_admin, /list_admin)
        if is_user_authorized(user_id):
            is_sa = is_superadmin(user_id)

            if clean_text in ["/superadmin", "superadmin", "/owner", "owner"]:
                if not is_sa:
                    telegram_client.send_message(
                        chat_id,
                        "⛔ <b>Akses Ditolak:</b> Menu ini khusus untuk <b>Superadmin (Owner)</b>.",
                        reply_to_message_id=message_id,
                        parse_mode="HTML"
                    )
                    return False, "superadmin_forbidden", {}
                sa_text, sa_markup = get_superadmin_menu_markup()
                telegram_client.send_message_with_keyboard(
                    chat_id, sa_text, reply_markup=sa_markup, parse_mode="HTML"
                )
                return True, "superadmin_menu_opened", {}

            elif clean_text.startswith("/ubah_pin") or clean_text.startswith("/ganti_pin") or clean_text.startswith("/ubahpin"):
                if not is_sa:
                    telegram_client.send_message(
                        chat_id,
                        "⛔ <b>Akses Ditolak:</b> Hanya <b>Superadmin (Owner)</b> yang berhak mengubah PIN login gudang.",
                        reply_to_message_id=message_id,
                        parse_mode="HTML"
                    )
                    return False, "change_pin_forbidden", {}

                parts = clean_text.split()
                if len(parts) >= 2 and parts[1].isdigit() and len(parts[1]) >= 4:
                    new_pin = parts[1].strip()
                    set_current_pin(new_pin, changed_by=user_name)
                    reset_count = reset_all_admin_sessions(except_superadmin=True)
                    reply_pin = (
                        "🔑 <b>PIN GUDANG BERHASIL DIUBAH!</b>\n"
                        "━━━━━━━━━━━━━━━━━━━━━━\n"
                        f"PIN baru aktif sekarang: <code>{new_pin}</code>\n"
                        f"👤 Diubah oleh: <b>{user_name} (Superadmin)</b>\n\n"
                        f"🔒 Sebanyak <b>{reset_count} sesi login</b> staf admin telah dikeluarkan (reset) demi keamanan. "
                        f"Staf yang masuk kembali wajib menggunakan PIN baru ini."
                    )
                    telegram_client.send_message(chat_id, reply_pin, reply_to_message_id=message_id, parse_mode="HTML")
                    return True, "pin_changed_success", {"new_pin": new_pin}
                else:
                    telegram_client.send_message(
                        chat_id,
                        "⚠️ Format salah! PIN harus berupa minimal 4 angka.\nContoh: <code>/ubah_pin 5678</code>",
                        reply_to_message_id=message_id,
                        parse_mode="HTML"
                    )
                    return False, "invalid_pin_format", {}

            elif clean_text.startswith("/tambah_admin") or clean_text.startswith("/tambahadmin"):
                if not is_sa:
                    telegram_client.send_message(
                        chat_id,
                        "⛔ <b>Akses Ditolak:</b> Hanya <b>Superadmin (Owner)</b> yang berhak menambahkan admin baru.",
                        reply_to_message_id=message_id,
                        parse_mode="HTML"
                    )
                    return False, "tambah_admin_forbidden", {}

                parts = pesan_seller.split(maxsplit=2)
                if len(parts) >= 2 and parts[1].isdigit():
                    new_aid = int(parts[1])
                    nama_staf = parts[2].strip() if len(parts) > 2 else f"Admin-{new_aid}"
                    add_admin_member(new_aid, nama_staf, role="admin", added_by=user_name)
                    succ_msg = (
                        "✅ <b>ADMIN BARU BERHASIL DITAMBAHKAN!</b>\n"
                        "━━━━━━━━━━━━━━━━━━━━━━\n"
                        f"🏷️ <b>Nama:</b> {nama_staf}\n"
                        f"🆔 <b>ID Telegram:</b> <code>{new_aid}</code>\n"
                        f"🛡️ <b>Role:</b> Admin Gudang\n\n"
                        f"<i>Staf ini kini dapat langsung membuka menu admin di chat pribadi bot tanpa perlu memasukkan PIN!</i>"
                    )
                    telegram_client.send_message(chat_id, succ_msg, reply_to_message_id=message_id, parse_mode="HTML")
                    return True, "admin_added", {"id": new_aid, "name": nama_staf}
                else:
                    telegram_client.send_message(
                        chat_id,
                        "⚠️ Format salah! Gunakan format:\n<code>/tambah_admin [ID_Telegram] [Nama_Staf]</code>\nContoh: <code>/tambah_admin 7957273991 Dwi Cahya</code>",
                        reply_to_message_id=message_id,
                        parse_mode="HTML"
                    )
                    return False, "invalid_tambah_admin", {}

            elif clean_text.startswith("/hapus_admin") or clean_text.startswith("/hapusadmin"):
                if not is_sa:
                    telegram_client.send_message(
                        chat_id,
                        "⛔ <b>Akses Ditolak:</b> Hanya <b>Superadmin (Owner)</b> yang berhak mencabut hak akses admin.",
                        reply_to_message_id=message_id,
                        parse_mode="HTML"
                    )
                    return False, "hapus_admin_forbidden", {}

                parts = pesan_seller.split()
                if len(parts) >= 2 and parts[1].isdigit():
                    del_aid = int(parts[1])
                    ok, msg = remove_admin_member(del_aid)
                    icon = "✅" if ok else "⚠️"
                    telegram_client.send_message(
                        chat_id,
                        f"{icon} {msg}",
                        reply_to_message_id=message_id,
                        parse_mode="HTML"
                    )
                    return ok, "admin_removed", {}
                else:
                    telegram_client.send_message(
                        chat_id,
                        "⚠️ Format salah! Gunakan format:\n<code>/hapus_admin [ID_Telegram]</code>\nContoh: <code>/hapus_admin 7957273991</code>",
                        reply_to_message_id=message_id,
                        parse_mode="HTML"
                    )
                    return False, "invalid_hapus_admin", {}

            elif clean_text in ["/list_admin", "/daftar_admin", "list admin", "daftar admin"]:
                auth_data = load_authorized_admins()
                current_pin = get_current_pin()
                admins = auth_data.get("admins", {})
                sa_list = []
                adm_list = []
                for str_uid, info in admins.items():
                    try:
                        line = f"• <b>{info.get('name', 'Admin')}</b> (<code>{str_uid}</code>) - Sejak: {info.get('added_at', '-')[:10]}"
                        if info.get("role") == "superadmin" or int(str_uid) in auth_data.get("superadmin_ids", []):
                            sa_list.append(line)
                        else:
                            adm_list.append(line)
                    except Exception:
                        continue

                list_text = (
                    "👥 <b>DAFTAR ANGGOTA & ROLE ADMIN GUDANG:</b>\n"
                    "━━━━━━━━━━━━━━━━━━━━━━\n"
                    f"👑 <b>Superadmin (Owner):</b>\n" + ("\n".join(sa_list) or "• Belum diset") + "\n\n"
                    f"🛠️ <b>Admin Gudang:</b>\n" + ("\n".join(adm_list) or "• Belum ada staf admin tambahan") + "\n\n"
                    f"🔑 <b>PIN Masuk Aktif:</b> <code>{current_pin}</code>\n"
                    "━━━━━━━━━━━━━━━━━━━━━━\n"
                    "<i>💡 Superadmin dapat menggunakan <code>/tambah_admin</code>, <code>/hapus_admin</code>, dan <code>/ubah_pin</code>.</i>"
                )
                telegram_client.send_message(chat_id, list_text, reply_to_message_id=message_id, parse_mode="HTML")
                return True, "list_admin_sent", {}

        # 3. Cek Input PIN
        is_pin_attempt = (
            clean_text == get_current_pin().lower() or
            clean_text == ADMIN_PIN.lower() or
            clean_text.isdigit() or
            any(clean_text.startswith(p) for p in ["/login", "/pin", "pin=", "pin:"])
        )

        if is_pin_attempt:
            if verify_and_login_pin(user_id, user_name, clean_text):
                is_sa = is_superadmin(user_id)
                role_label = "Superadmin (Owner) 👑" if is_sa else "Admin Gudang 🚀"
                login_success_text = (
                    f"🔓 <b>LOGIN ADMIN BERHASIL!</b>\n"
                    f"━━━━━━━━━━━━━━━━━━━━━━\n"
                    f"Selamat datang <b>{user_name}</b>!\n"
                    f"🆔 <b>ID Telegram:</b> <code>{user_id}</code>\n"
                    f"🛡️ <b>Role Akses:</b> <b>{role_label}</b>\n\n"
                    f"Panel Kendali Operasional Gudang kini telah terbuka:"
                )
                telegram_client.send_message_with_keyboard(
                    chat_id,
                    login_success_text,
                    reply_markup=get_admin_dashboard_markup(is_superadmin_user=is_sa),
                    parse_mode="HTML"
                )
                return True, "pin_login_success", {}
            else:
                if clean_text.isdigit() or any(clean_text.startswith(p) for p in ["/login", "/pin", "pin=", "pin:"]):
                    denied_msg = (
                        "❌ <b>PIN ADMIN SALAH!</b>\n"
                        "━━━━━━━━━━━━━━━━━━━━━━\n"
                        "Akses ke panel kendali gudang ditolak.\n\n"
                        "Silakan masukkan PIN Admin yang valid, atau hubungi Owner untuk mendaftarkan ID Telegram Anda:\n"
                        f"🆔 <b>ID Anda:</b> <code>{user_id}</code>"
                    )
                    telegram_client.send_message(chat_id, denied_msg, reply_to_message_id=message_id, parse_mode="HTML")
                    return False, "invalid_pin_rejected", {}

        # 4. Cek Kirim Kontak / Nomor Telepon
        contact = message.get("contact")
        if contact and contact.get("phone_number"):
            phone_num = contact.get("phone_number")
            if verify_and_login_phone(user_id, user_name, phone_num):
                is_sa = is_superadmin(user_id)
                role_label = "Superadmin (Owner) 👑" if is_sa else "Admin Gudang 🚀"
                login_phone_text = (
                    f"🔓 <b>LOGIN NOMOR TELEPON BERHASIL!</b>\n"
                    f"━━━━━━━━━━━━━━━━━━━━━━\n"
                    f"Selamat datang <b>{user_name}</b>!\n"
                    f"Nomor HP <code>{phone_num}</code> terverifikasi sebagai nomor admin resmi.\n"
                    f"🛡️ <b>Role:</b> {role_label}\n\n"
                    f"Panel Kendali Operasional Gudang kini telah aktif:"
                )
                telegram_client.send_message_with_keyboard(
                    chat_id,
                    login_phone_text,
                    reply_markup=get_admin_dashboard_markup(is_superadmin_user=is_sa),
                    parse_mode="HTML"
                )
                return True, "phone_login_success", {}

        # 5. Cek apakah User SUDAH diotorisasi
        if not is_user_authorized(user_id):
            login_prompt = (
                f"🔒 <b>AKSES TERBATAS — PANEL ADMIN GUDANG TIRA</b>\n"
                f"━━━━━━━━━━━━━━━━━━━━━━\n"
                f"Halo <b>{user_name}</b>!\n"
                f"Chat bot pribadi ini diproteksi khusus untuk pengelolaan stok gudang internal.\n\n"
                f"🔑 <b>Silakan masukkan PIN Admin</b> untuk membuka menu kendali:\n"
                f"<i>(Cukup ketik angka PIN Anda langsung di chat ini atau <code>/pin [PIN]</code>)</i>\n\n"
                f"━━━━━━━━━━━━━━━━━━━━━━\n"
                f"🆔 <b>ID Telegram Anda:</b> <code>{user_id}</code>\n"
                f"<i>(ID ini dapat didaftarkan langsung oleh Owner ke sistem)</i>"
            )
            telegram_client.send_message(chat_id, login_prompt, reply_to_message_id=message_id, parse_mode="HTML")
            return False, "unauthorized_user_prompted_for_pin", {}

        # 6. User Terverifikasi: Tampilkan Dashboard jika kirim salam / /start / menu
        greeting_words = [
            "tes", "test", "tira", "halo", "hai", "/start", "/menu", "menu", "admin", "panel", "buka panel"
        ]
        is_japri_menu = clean_text in greeting_words

        if is_japri_menu and not media_bytes:
            is_sa = is_superadmin(user_id)
            role_label = "Superadmin (Owner) 👑" if is_sa else "Admin Gudang 🚀"
            dashboard_text = (
                f"🎛️ <b>PANEL KENDALI GUDANG TIRA ({role_label})</b>\n"
                f"━━━━━━━━━━━━━━━━━━━━━━\n"
                f"Halo <b>{user_name}</b>! Seluruh operasional gudang dapat Anda kendalikan <b>100% langsung di Telegram</b> tanpa perlu membuka browser web.\n\n"
                f"Silakan pilih menu aksi cepat di bawah ini:"
            )
            telegram_client.send_message_with_keyboard(
                chat_id,
                dashboard_text,
                reply_markup=get_admin_dashboard_markup(is_superadmin_user=is_sa),
                parse_mode="HTML"
            )
            return True, "admin_dashboard_opened", {}

    # -------------------------------------------------------------------------
    # FITUR LEADERBOARD & REKAP SELLER (Khusus Admin di Chat Pribadi)
    # -------------------------------------------------------------------------
    if clean_text in ["/leaderboard", "/top_seller", "leaderboard", "top seller", "rekap seller"] or clean_text.startswith(("/leaderboard", "/top_seller")):
        if chat_type != "private":
            telegram_client.send_message(
                chat_id,
                "⛔ <i>Leaderboard Seller merupakan fitur internal khusus Admin di chat pribadi.</i>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "leaderboard_not_in_private", {}
        lb_text = sheets_manager.get_leaderboard_text()
        markup = {"inline_keyboard": [
            [{"text": "👥 Rincian Semua Seller", "callback_data": "btn_seller_detail"}],
            [{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}]
        ]}
        telegram_client.send_message(chat_id, lb_text, reply_to_message_id=message_id, reply_markup=markup, parse_mode="HTML")
        return True, "leaderboard_sent", {}

    # -------------------------------------------------------------------------
    # FITUR CEK BARANG PER SELLER (/seller atau /seller <nama>)
    # -------------------------------------------------------------------------
    if clean_text.startswith("/seller") or clean_text.startswith("seller ") or clean_text in ["seller", "rekap seller", "cek seller", "barang seller"]:
        if chat_type != "private":
            telegram_client.send_message(
                chat_id,
                "⛔ <i>Rincian Barang Seller merupakan fitur internal khusus Admin di chat pribadi.</i>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "seller_not_in_private", {}

        parts = clean_text.split(maxsplit=1)
        seller_query = None
        if len(parts) > 1 and parts[0] in ["/seller", "seller", "cek", "barang"]:
            seller_query = parts[1].strip()
        elif len(parts) > 1:
            seller_query = parts[1].strip()

        detail_text = sheets_manager.get_seller_detail_text(seller_query=seller_query)
        markup = {"inline_keyboard": [
            [{"text": "🏆 Lihat Leaderboard", "callback_data": "btn_leaderboard"}],
            [{"text": "🔙 Kembali ke Menu Utama", "callback_data": "btn_menu_utama"}]
        ]}
        telegram_client.send_message(chat_id, detail_text, reply_to_message_id=message_id, reply_markup=markup, parse_mode="HTML")
        return True, "seller_detail_sent", {}

    # -------------------------------------------------------------------------
    # FITUR KOREKSI STOCK OPNAME (Khusus Admin di Japri)
    # -------------------------------------------------------------------------
    if clean_text.startswith("/opname") or clean_text.startswith("opname"):
        if chat_type != "private":
            telegram_client.send_message(
                chat_id,
                "⛔ <i>Perintah Stock Opname dibatasi untuk otorisasi admin internal di chat pribadi.</i>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "opname_not_in_private", {}

        # Format: /opname [SKU] [selisih] [alasan] (mendukung SKU berspasi seperti 'MHPD 016')
        raw_op = pesan_seller.strip()
        m_op = re.match(
            r"^(?:/opname|opname)\s+([A-Za-z]{2,10}\s+\d{1,5}|[A-Za-z0-9_-]+)\s+([+-]?\d+)(?:\s+(.+))?$",
            raw_op,
            flags=re.IGNORECASE
        )
        if not m_op:
            # Fallback bila user menuliskan nama produk berspasi sebelum selisih bertanda (+30 / -2)
            m_op = re.match(
                r"^(?:/opname|opname)\s+(.+?)\s+([+-]\d+)(?:\s+(.+))?$",
                raw_op,
                flags=re.IGNORECASE
            )

        if not m_op:
            msg = (
                "⚠️ Format salah! Gunakan format:\n"
                "<code>/opname [Kode_SKU] [Selisih_Qty] [Alasan]</code>\n\n"
                "Contoh (Barang Pecah / Hilang):\n"
                "<code>/opname MHPD 021 -2 Pecah saat bongkar muat</code>\n\n"
                "Contoh (Fisik Lebih Banyak):\n"
                "<code>/opname MHPD 016 +30 Koreksi selisih resi</code>"
            )
            telegram_client.send_message(chat_id, msg, reply_to_message_id=message_id, parse_mode="HTML")
            return False, "invalid_opname_format", {}

        sku_raw = m_op.group(1).strip()
        sku_target = re.sub(r"\s+", " ", sku_raw).upper()
        # Normalisasi MHPD016 -> MHPD 016 jika tanpa spasi
        m_compact_sku = re.fullmatch(r"([A-Za-z]+)(\d+)", sku_target)
        if m_compact_sku and not sheets_manager.get_nama_standar_by_sku(sku_target):
            candidate_spaced = f"{m_compact_sku.group(1)} {m_compact_sku.group(2)}"
            if sheets_manager.get_nama_standar_by_sku(candidate_spaced):
                sku_target = candidate_spaced

        try:
            diff_qty = int(m_op.group(2).replace("+", "").strip())
        except ValueError:
            telegram_client.send_message(chat_id, "⚠️ Nilai selisih Qty harus berupa angka (contoh: -2 atau +5).", reply_to_message_id=message_id)
            return False, "invalid_opname_qty", {}

        alasan_opname = (m_op.group(3) or "Koreksi Admin").strip()
        cur_qty, new_qty, success, nama_barang = sheets_manager.perform_stock_opname(
            sku_target, diff_qty, alasan_opname, admin_name=user_name
        )

        # Jika belum cocok langsung di Stok_Barang, coba cari SKU via Kamus Alias
        if not success:
            alias_sku = sheets_manager.search_kamus_alias(sku_raw)
            if alias_sku:
                sku_target = alias_sku
                cur_qty, new_qty, success, nama_barang = sheets_manager.perform_stock_opname(
                    sku_target, diff_qty, alasan_opname, admin_name=user_name
                )

        if not success:
            telegram_client.send_message(chat_id, f"⚠️ SKU <code>{sku_target}</code> tidak ditemukan di database stok.", reply_to_message_id=message_id, parse_mode="HTML")
            return False, "opname_sku_not_found", {}

        tanda = "+" if diff_qty >= 0 else ""
        res_opname = (
            f"🔄 <b>KOREKSI STOCK OPNAME BERHASIL (ADMIN):</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"🏷️ <b>SKU:</b> <code>[{sku_target}]</code>\n"
            f"📦 <b>Produk:</b> {nama_barang}\n"
            f"📉 <b>Penyesuaian Fisik:</b> <b>{tanda}{diff_qty} pcs</b>\n"
            f"📊 <b>Stok Sebelumnya:</b> {cur_qty} pcs ➡️ <b>Stok Baru:</b> {new_qty} pcs\n"
            f"📝 <b>Alasan:</b> <i>{alasan_opname}</i>\n"
            f"👤 <b>Petugas:</b> {user_name}\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"<i>Data tersimpan resmi di Tab Riwayat_Mutasi &amp; Stok_Barang.</i>"
        )
        telegram_client.send_message(chat_id, res_opname, reply_to_message_id=message_id, parse_mode="HTML")
        return True, "opname_success", {"sku": sku_target, "diff": diff_qty}

    # -------------------------------------------------------------------------
    # FITUR RESTOK MASUK ADMIN & BROADCAST OTOMATIS KE GRUP
    # -------------------------------------------------------------------------
    if clean_text.startswith("/restok") or clean_text.startswith("restok"):
        clean_target = re.sub(r"^/restok\b|^restok\b", "", pesan_seller, flags=re.IGNORECASE).strip()
        clean_target = re.sub(r"\b\d+\s*(?:pcs|pc|buah|btl|botol|pack|box|dus|lusin)?\b", "", clean_target, flags=re.IGNORECASE).strip()
        clean_target = re.sub(r"pin=\S+", "", clean_target, flags=re.IGNORECASE).strip()

        target_sku = sheets_manager.search_kamus_alias(clean_target) if clean_target else None
        if not target_sku and clean_target:
            daftar_master = sheets_manager.get_master_barang_reference()
            ai_match = gemini_normalizer.normalize(clean_target, daftar_master)
            if ai_match and ai_match.get("items"):
                first_item = ai_match["items"][0]
                if first_item.get("kode_sku") != "UNKNOWN":
                    target_sku = first_item.get("kode_sku")

        if not target_sku:
            telegram_client.send_message(
                chat_id,
                f"⚠️ Tidak dapat mengenali barang yang ingin direstok dari teks: '{clean_target}'.\n"
                "Gunakan format: <code>/restok [Kode_SKU / Nama] [Qty]</code>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "restok_unknown_sku", {}

        qty_masuk = extract_qty_from_text(pesan_seller, kode_sku=target_sku)
        nama_resmi = sheets_manager.get_nama_standar_by_sku(target_sku)
        current_qty, new_qty, _, _ = sheets_manager.update_or_create_stok(target_sku, qty_masuk, action="MASUK")
        sheets_manager.record_mutasi(
            tipe="MASUK",
            kode_sku=target_sku,
            nama_barang=nama_resmi,
            qty=qty_masuk,
            sisa_stok=new_qty,
            pengirim=user_name,
            keterangan="Restok Pabrik / Suplai Admin"
        )

        reply_msg = (
            f"📥 <b>RESTOK MASUK BERHASIL (ADMIN):</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"🏷️ <b>SKU:</b> <code>[{target_sku}]</code>\n"
            f"📦 <b>Barang:</b> {nama_resmi}\n"
            f"🔺 <b>Qty Masuk:</b> +{qty_masuk} pcs\n"
            f"📊 <b>Total Stok Sekarang:</b> {new_qty} pcs\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"<i>Tercatat di Riwayat Mutasi oleh {user_name}.</i>"
        )
        telegram_client.send_message(chat_id, reply_msg, reply_to_message_id=message_id, parse_mode="HTML")

        # FITUR: BROADCAST NOTIFIKASI RESTOK OTOMATIS KE GRUP
        broadcast_restok_to_groups(target_sku, nama_resmi, qty_masuk, new_qty, admin_name=user_name)
        return True, "restok_success_and_broadcasted", {"sku": target_sku, "qty": qty_masuk}

    # -------------------------------------------------------------------------
    # FITUR TAMBAH SKU BARU KHUSUS ADMIN
    # -------------------------------------------------------------------------
    if clean_text.startswith("/tambah_sku") or clean_text.startswith("/tambahsku"):
        raw_cmd = pesan_seller.split(maxsplit=1)
        if len(raw_cmd) < 2 or "|" not in raw_cmd[1]:
            msg = (
                "⚠️ Format salah! Gunakan format:\n"
                "<code>/tambah_sku [Kode_SKU] | [Nama_Standar] | [Stok_Awal] | [Min_Stok Opsional]</code>\n"
                "Contoh: <code>/tambah_sku MHPD 030 | KOPI SEHAT | 100 | 20</code>"
            )
            telegram_client.send_message(chat_id, msg, reply_to_message_id=message_id, parse_mode="HTML")
            return False, "invalid_format", {}

        params = [p.strip() for p in raw_cmd[1].split("|")]
        new_sku = params[0].upper()
        new_nama = params[1]
        stok_awal = int(params[2]) if len(params) >= 3 and params[2].isdigit() else 0
        min_stok_val = int(params[3]) if len(params) >= 4 and params[3].isdigit() else sheets_manager.DEFAULT_MIN_STOK

        success = sheets_manager.add_master_sku(new_sku, new_nama, stok_awal, min_stok=min_stok_val)
        if success:
            res_msg = (
                f"✅ <b>MASTER SKU BERHASIL DITAMBAHKAN (ADMIN):</b>\n"
                f"━━━━━━━━━━━━━━━━━━━━━━\n"
                f"🏷️ <b>Kode SKU:</b> <code>{new_sku}</code>\n"
                f"📦 <b>Nama Standar:</b> {new_nama}\n"
                f"📊 <b>Stok Awal:</b> {stok_awal} pcs\n"
                f"⚠️ <b>Ambang Min. Stok:</b> {min_stok_val} pcs\n"
                f"<i>Data resmi telah tersimpan di Tab Master_Barang &amp; Stok_Barang.</i>"
            )
        else:
            res_msg = f"⚠️ Kode SKU <code>{new_sku}</code> sudah terdaftar sebelumnya di Master_Barang."

        telegram_client.send_message(chat_id, res_msg, reply_to_message_id=message_id, parse_mode="HTML")
        return True, "sku_added", {}

    # -------------------------------------------------------------------------
    # FITUR AMBANG BATAS STOK MINIMUM PER SKU (/set_min_stok)
    # -------------------------------------------------------------------------
    if clean_text.startswith(("/set_min_stok", "/min_stok", "/minstok")):
        raw_min = re.sub(r"^/(?:set_min_stok|min_stok|minstok)\b", "", pesan_seller, flags=re.IGNORECASE).strip()
        m_min = re.match(r"^(.+?)\s+(\d+)$", raw_min)
        if not m_min:
            telegram_client.send_message(
                chat_id,
                "⚠️ Format salah! Gunakan:\n<code>/set_min_stok [Kode_SKU / Nama] [Batas_Minimum]</code>\n"
                "Contoh: <code>/set_min_stok MHPD 021 30</code>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "invalid_min_stok_format", {}

        sku_cand = sheets_manager.resolve_sku_input(m_min.group(1).strip())
        min_val = int(m_min.group(2))
        if not sku_cand or min_val <= 0:
            telegram_client.send_message(
                chat_id,
                f"⚠️ SKU <code>{m_min.group(1).strip()}</code> tidak ditemukan di Master_Barang.",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "min_stok_sku_not_found", {}

        ok_ms, nama_ms, saved_val = sheets_manager.set_min_stok(sku_cand, min_val)
        if ok_ms:
            telegram_client.send_message(
                chat_id,
                f"✅ <b>AMBANG MINIMUM STOK DIPERBARUI:</b>\n━━━━━━━━━━━━━━━━━━━━━━\n"
                f"🏷️ <b>SKU:</b> <code>[{sku_cand}]</code>\n"
                f"📦 <b>Produk:</b> {nama_ms}\n"
                f"⚠️ <b>Min. Stok Baru:</b> <b>{saved_val} pcs</b>\n\n"
                f"<i>Bot akan otomatis mengirim peringatan ke Admin setiap kali stok di bawah {saved_val} pcs.</i>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return True, "min_stok_updated", {"sku": sku_cand, "min_stok": saved_val}
        telegram_client.send_message(chat_id, "⚠️ Gagal menyimpan Min_Stok.", reply_to_message_id=message_id)
        return False, "min_stok_failed", {}

    # -------------------------------------------------------------------------
    # FITUR TRANSFER STOK ANTAR GUDANG & RESTOK CABANG (/transfer_stok, /restok_gudang)
    # -------------------------------------------------------------------------
    if clean_text.startswith(("/transfer_stok", "/transfer ")):
        raw_tr = re.sub(r"^/(?:transfer_stok|transfer)\b", "", pesan_seller, flags=re.IGNORECASE).strip()
        raw_tr = re.sub(r"\s*(?:->|=>|→)\s*", " ", raw_tr)
        m_tr = re.match(r"^(.+?)\s+(\d+)\s+([A-Za-z0-9_\-]+)\s+(?:ke\s+)?([A-Za-z0-9_\-]+)(?:\s+(.+))?$", raw_tr, flags=re.IGNORECASE)
        if not m_tr:
            telegram_client.send_message(
                chat_id,
                "⚠️ Format transfer stok salah! Gunakan:\n"
                "<code>/transfer_stok [SKU/Nama] [QTY] [DARI_GUDANG] [KE_GUDANG] [Catatan Opsional]</code>\n\n"
                "Contoh:\n<code>/transfer_stok MHPD 021 15 PUSAT CABANG_JKT Pengiriman stok awal</code>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "invalid_transfer_format", {}

        sku_tr = sheets_manager.resolve_sku_input(m_tr.group(1).strip())
        qty_tr = int(m_tr.group(2))
        src_tr = m_tr.group(3).strip()
        dst_tr = m_tr.group(4).strip()
        note_tr = (m_tr.group(5) or "").strip()
        if not sku_tr:
            telegram_client.send_message(
                chat_id,
                f"⚠️ SKU <code>{m_tr.group(1).strip()}</code> tidak dikenali di Master_Barang.",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "transfer_sku_not_found", {}

        ok_tr, err_tr, tr_info = sheets_manager.transfer_stok_between_warehouses(
            sku_tr, qty_tr, src_tr, dst_tr, alasan=note_tr, admin_name=user_name
        )
        if not ok_tr:
            telegram_client.send_message(chat_id, f"⚠️ {err_tr}", reply_to_message_id=message_id, parse_mode="HTML")
            return False, "transfer_failed", {}

        tr_msg = (
            f"🔄 <b>TRANSFER STOK ANTAR GUDANG BERHASIL!</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━━━\n"
            f"🏷️ <b>SKU:</b> <code>[{tr_info['sku']}]</code> — {tr_info['nama']}\n"
            f"📦 <b>Jumlah Transfer:</b> <b>{tr_info['qty']} pcs</b>\n"
            f"📤 <b>Dari Gudang {tr_info['src']}:</b> {tr_info['src_old']} ➡️ <b>{tr_info['src_new']} pcs</b>\n"
            f"📥 <b>Ke Gudang {tr_info['dst']}:</b> {tr_info['dst_old']} ➡️ <b>{tr_info['dst_new']} pcs</b>\n"
            f"👤 <b>Admin:</b> {user_name}\n"
            f"<i>Tercatat sebagai mutasi TRANSFER di Riwayat_Mutasi.</i>"
        )
        telegram_client.send_message(chat_id, tr_msg, reply_to_message_id=message_id, parse_mode="HTML")
        notify_low_stock_alert(
            tr_info["sku"], tr_info["nama"], tr_info["src_old"], tr_info["src_new"],
            sheets_manager.get_min_stok(tr_info["sku"]), warehouse=tr_info["src"]
        )
        return True, "transfer_stok_success", tr_info

    if clean_text.startswith("/restok_gudang"):
        raw_rg = re.sub(r"^/restok_gudang\b", "", pesan_seller, flags=re.IGNORECASE).strip()
        m_rg = re.match(r"^([A-Za-z0-9_\-]+)\s+(.+?)\s+(\d+)$", raw_rg)
        if not m_rg:
            telegram_client.send_message(
                chat_id,
                "⚠️ Format salah! Gunakan:\n<code>/restok_gudang [NAMA_GUDANG] [SKU/Nama] [QTY]</code>\n"
                "Contoh: <code>/restok_gudang CABANG_JKT MHPD 021 25</code>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "invalid_restok_gudang_format", {}

        wh_rg = normalize_warehouse_name(m_rg.group(1))
        sku_rg = sheets_manager.resolve_sku_input(m_rg.group(2).strip())
        qty_rg = int(m_rg.group(3))
        if not sku_rg or qty_rg <= 0:
            telegram_client.send_message(chat_id, "⚠️ SKU atau Qty tidak valid.", reply_to_message_id=message_id)
            return False, "restok_gudang_invalid", {}

        nama_rg = sheets_manager.get_nama_standar_by_sku(sku_rg)
        old_rg, new_rg, _, _ = sheets_manager.update_or_create_stok(sku_rg, qty_rg, action="MASUK", warehouse=wh_rg)
        sheets_manager.record_mutasi(
            tipe="MASUK",
            kode_sku=sku_rg,
            nama_barang=nama_rg,
            qty=qty_rg,
            sisa_stok=new_rg,
            pengirim=user_name,
            keterangan=f"[Gudang: {wh_rg}] Restok Cabang / Gudang"
        )
        telegram_client.send_message(
            chat_id,
            f"📥 <b>RESTOK GUDANG {wh_rg} BERHASIL:</b>\n━━━━━━━━━━━━━━━━━━━━━━\n"
            f"🏷️ <b>SKU:</b> <code>[{sku_rg}]</code> {nama_rg}\n"
            f"🔺 <b>Masuk:</b> +{qty_rg} pcs ({old_rg} ➡️ <b>{new_rg} pcs</b>)",
            reply_to_message_id=message_id,
            parse_mode="HTML"
        )
        return True, "restok_gudang_success", {"warehouse": wh_rg, "sku": sku_rg, "qty": qty_rg}

    # -------------------------------------------------------------------------
    # FITUR EKSPOR LAPORAN EXCEL (.xlsx) KE CHAT (Khusus Admin di Chat Pribadi)
    # -------------------------------------------------------------------------
    if clean_text in ["/export", "/excel", "/laporan_excel", "kirim excel", "download excel", "unduh excel", "laporan excel"] or clean_text.startswith("/export"):
        if chat_type != "private":
            telegram_client.send_message(
                chat_id,
                "⛔ <i>Ekspor file Excel laporan gudang merupakan fitur internal khusus Admin di chat pribadi.</i>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "export_not_in_private", {}

        telegram_client.send_chat_action(chat_id, "upload_document")
        exp_loading_id = telegram_client.send_message_returning_id(
            chat_id,
            "⏳ <i>Sedang menyiapkan dokumen Excel laporan gudang terbaru dari Google Sheets...</i>",
            reply_to_message_id=message_id,
            parse_mode="HTML"
        )
        try:
            excel_bytes, filename, total_keluar, total_masuk, total_baris = sheets_manager.export_excel_bytes()
            caption = (
                f"📊 <b>DOKUMEN LAPORAN GUDANG SIAP!</b>\n"
                f"━━━━━━━━━━━━━━━━━━━━━━\n"
                f"📅 <b>Periode:</b> {datetime.now().strftime('%d %B %Y')}\n"
                f"📁 <b>Nama File:</b> <code>{filename}</code>\n\n"
                f"🔻 Total Barang Keluar: <b>{total_keluar} pcs</b>\n"
                f"🔺 Total Restok / Masuk: <b>{total_masuk} pcs</b>\n"
                f"📑 Total Baris Mutasi: <b>{total_baris} transaksi</b>\n"
                f"━━━━━━━━━━━━━━━━━━━━━━\n"
                f"<i>💡 Berisi 2 Tab: 'Mutasi Gudang' &amp; 'Stok Gudang Terkini' dengan formatting warna.</i>"
            )
            success = telegram_client.send_document(
                chat_id,
                excel_bytes,
                filename,
                caption=caption,
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            telegram_client.delete_message(chat_id, exp_loading_id)
            return success, "excel_exported", {}
        except Exception as e:
            logger.error(f"Gagal generate laporan Excel: {e}")
            telegram_client.send_or_edit_message(
                chat_id,
                f"⚠️ Gagal membuat file Excel: {e}",
                reply_to_message_id=message_id,
                loading_msg_id=exp_loading_id,
                parse_mode=None
            )
            return False, "excel_error", {}

    # -------------------------------------------------------------------------
    # FITUR BRIEFING PAGI & REKAP SORE MANUAL
    # -------------------------------------------------------------------------
    if clean_text in ["/briefing_pagi", "/briefing", "briefing pagi"]:
        briefing_text = sheets_manager.get_morning_briefing_text()
        telegram_client.send_message(chat_id, briefing_text, reply_to_message_id=message_id, parse_mode="HTML")
        return True, "briefing_pagi_sent", {}

    if clean_text in [
        "/rekap_paket", "/rekap_kirim", "/rekap_packing", "/cek_paket",
        "rekap pengiriman", "rekap paket", "rekap packing", "hitung ulang"
    ]:
        rekap_loading_id = telegram_client.send_message_returning_id(
            chat_id,
            "⏳ <i>Menghitung total pengiriman, ekspedisi, &amp; rincian barang keluar hari ini...</i>",
            reply_to_message_id=message_id,
            parse_mode="HTML"
        )
        recap_text = sheets_manager.get_packing_recap_text(is_closing=False)
        recap_btns = [
            [
                {"text": "🔄 Refresh Rekap", "callback_data": "btn_rekap_kirim"},
                {"text": "🖨️ Gabung & Cetak Resi", "callback_data": "btn_print_menu"}
            ]
        ]
        if chat_type == "private":
            recap_btns.append([{"text": "🔙 Menu Utama", "callback_data": "btn_menu_utama"}])
        telegram_client.send_or_edit_message(
            chat_id,
            recap_text,
            reply_to_message_id=message_id,
            loading_msg_id=rekap_loading_id,
            parse_mode="HTML",
            reply_markup={"inline_keyboard": recap_btns}
        )
        return True, "rekap_packing_sent", {}

    if clean_text in ["/rekap_sore", "/rekap", "rekap sore", "tutup buku"]:
        rekap_loading_id = telegram_client.send_message_returning_id(
            chat_id,
            "⏳ <i>Menyusun rekap pengiriman &amp; tutup buku hari ini...</i>",
            reply_to_message_id=message_id,
            parse_mode="HTML"
        )
        recap_text = sheets_manager.get_evening_recap_text()
        telegram_client.send_or_edit_message(
            chat_id, recap_text, reply_to_message_id=message_id, loading_msg_id=rekap_loading_id, parse_mode="HTML"
        )
        return True, "rekap_sore_sent", {}

    # -------------------------------------------------------------------------
    # LAPORAN TEKS MUTASI (Khusus Admin di Chat Pribadi) & CEK SISA STOK
    # -------------------------------------------------------------------------
    if clean_text.startswith("/laporan") or any(k in clean_text for k in ["laporan hari ini", "rekap hari ini", "rekap mutasi", "laporan stok"]):
        if chat_type != "private":
            telegram_client.send_message(
                chat_id,
                "⛔ <i>Laporan mutasi gudang merupakan fitur internal khusus Admin di chat pribadi.</i>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "laporan_not_in_private", {}

        parts = clean_text.split()
        target_date = None
        for p in parts[1:]:
            if re.match(r"^\d{4}-\d{2}-\d{2}$", p):
                target_date = p
                break
            elif p in ["kemarin", "yesterday"]:
                target_date = (date.today() - timedelta(days=1)).strftime("%Y-%m-%d")
                break

        report_text = sheets_manager.get_laporan_mutasi(target_date)
        telegram_client.send_message(chat_id, report_text, reply_to_message_id=message_id, parse_mode="HTML")
        return True, "laporan_sent", {}

    # -------------------------------------------------------------------------
    # GABUNG & CETAK RESI PDF 100mm x 150mm (Bisa di Grup maupun Chat Pribadi)
    # -------------------------------------------------------------------------
    if clean_text.startswith(("/set_gudang", "/set_gudang_grup")):
        if not is_user_authorized(user_id):
            telegram_client.send_message(
                chat_id,
                "⛔ Hanya Admin terotorisasi yang dapat mengatur cabang gudang untuk grup ini.",
                reply_to_message_id=message_id
            )
            return False, "set_gudang_forbidden", {}
        raw_sg = re.sub(r"^/(?:set_gudang|set_gudang_grup)\b", "", pesan_seller, flags=re.IGNORECASE).strip()
        if not raw_sg:
            cur_wh = get_group_warehouse(chat_id)
            telegram_client.send_message(
                chat_id,
                f"🏢 Grup ini saat ini terhubung ke Gudang: <b>{cur_wh}</b>.\n"
                f"Untuk mengganti, ketik: <code>/set_gudang CABANG_JKT</code> (atau <code>PUSAT</code>).",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return True, "set_gudang_info", {}
        assigned_wh = set_group_warehouse(chat_id, raw_sg, title=chat_title)
        telegram_client.send_message(
            chat_id,
            f"✅ <b>GUDANG GRUP DIPERBARUI:</b>\nResi dan retur dari chat ini kini tercatat pada gudang: <b>{assigned_wh}</b>.",
            reply_to_message_id=message_id,
            parse_mode="HTML"
        )
        return True, "set_gudang_updated", {"warehouse": assigned_wh}

    if clean_text.startswith(("/gudang", "/stok_gudang", "/cabang")):
        wh_filter = re.sub(r"^/(?:gudang|stok_gudang|cabang)\b", "", pesan_seller, flags=re.IGNORECASE).strip() or None
        wh_loading = telegram_client.send_message_returning_id(
            chat_id, "⏳ <i>Memuat data stok multi-gudang...</i>", reply_to_message_id=message_id, parse_mode="HTML"
        )
        wh_text = sheets_manager.get_multi_warehouse_overview(warehouse_filter=wh_filter)
        telegram_client.send_or_edit_message(
            chat_id, wh_text, reply_to_message_id=message_id, loading_msg_id=wh_loading, parse_mode="HTML"
        )
        return True, "gudang_overview_sent", {}

    if clean_text in ["/deadline", "/cek_deadline", "/belum_cetak", "cek deadline", "batas kirim"]:
        dl_loading = telegram_client.send_message_returning_id(
            chat_id, "⏳ <i>Memeriksa batas kirim &amp; resi belum tercetak...</i>", reply_to_message_id=message_id, parse_mode="HTML"
        )
        dl_text = sheets_manager.get_deadline_and_unprinted_summary(compact=False)
        dl_markup = {
            "inline_keyboard": [
                [{"text": "⚡ Gabung & Cetak Belum Tercetak", "callback_data": "cb_merge_unprinted_compact"}],
                [{"text": "🔄 Refresh Deadline", "callback_data": "btn_deadline"}]
            ]
        }
        telegram_client.send_or_edit_message(
            chat_id, dl_text, reply_to_message_id=message_id, loading_msg_id=dl_loading, parse_mode="HTML", reply_markup=dl_markup
        )
        return True, "deadline_alert_sent", {}

    if clean_text.startswith(("/cari_resi", "/lacak_resi", "cari resi ")):
        q_resi = re.sub(r"^(?:/cari_resi|/lacak_resi|cari resi)\b", "", pesan_seller, flags=re.IGNORECASE).strip()
        if not q_resi:
            telegram_client.send_message(
                chat_id,
                "🔍 Gunakan format: <code>/cari_resi [Nomor Resi / Nama Penerima / Produk]</code>\n"
                "Contoh: <code>/cari_resi SPXID0635</code> atau <code>/cari_resi Gibran</code>",
                reply_to_message_id=message_id,
                parse_mode="HTML"
            )
            return False, "cari_resi_empty", {}

        cari_loading = telegram_client.send_message_returning_id(
            chat_id, f"⏳ <i>Mencari resi '{q_resi}' di database...</i>", reply_to_message_id=message_id, parse_mode="HTML"
        )
        matches = sheets_manager.search_resi_records(q_resi, limit=5)
        if not matches:
            telegram_client.send_or_edit_message(
                chat_id,
                f"🔍 Tidak ditemukan resi atau pengiriman yang cocok dengan kata kunci: <code>{q_resi}</code>.",
                reply_to_message_id=message_id,
                loading_msg_id=cari_loading,
                parse_mode="HTML"
            )
            return False, "cari_resi_not_found", {}

        res_lines = [
            f"🔍 <b>HASIL PENCARIAN RESI (<code>{q_resi}</code>):</b>",
            "━━━━━━━━━━━━━━━━━━━━━━"
        ]
        print_buttons = []
        for idx, m_it in enumerate(matches, 1):
            r_num = m_it.get("no_resi") or "-"
            st = m_it.get("status_cetak", "-")
            st_icon = "✅ Sudah Cetak" if st == "TERCETAK" else ("⏳ Belum Cetak" if st == "BELUM" else "📋 Riwayat")
            res_lines.append(
                f"<b>{idx}. <code>{r_num}</code></b> | {m_it.get('kurir') or m_it.get('layanan', '-')}\n"
                f"   📦 {m_it.get('items_summary') or '-'}\n"
                f"   📁 {m_it.get('file_name') or '-'} | 👤 {m_it.get('pengirim') or '-'}\n"
                f"   🕒 {m_it.get('timestamp') or m_it.get('tanggal') or '-'} | {st_icon}"
            )
            if m_it.get("queue_id"):
                print_buttons.append([{
                    "text": f"🖨️ Cetak Ulang 100x150mm ({r_num[:18]})",
                    "callback_data": f"cb_p150_{m_it['queue_id']}"
                }])

        telegram_client.send_or_edit_message(
            chat_id,
            "\n".join(res_lines),
            reply_to_message_id=message_id,
            loading_msg_id=cari_loading,
            parse_mode="HTML",
            reply_markup={"inline_keyboard": print_buttons} if print_buttons else None
        )
        return True, "cari_resi_found", {"count": len(matches)}

    # -------------------------------------------------------------------------
    # FITUR SCAN / INPUT RESI RETUR & BATAL (/retur)
    # -------------------------------------------------------------------------
    first_line_clean = clean_text.splitlines()[0].strip() if clean_text else ""
    raw_caption = (message.get("caption") or "").strip()
    caption_first_line = raw_caption.lower().splitlines()[0].strip() if raw_caption else ""
    if first_line_clean.startswith(("/retur", "/batal", "retur ", "retur")) or caption_first_line.startswith(("/retur", "/batal", "retur ", "retur")):
        return handle_retur_request(
            chat_id=chat_id,
            chat_type=chat_type,
            message_id=message_id,
            user_name=user_name,
            pesan_seller=pesan_seller,
            media_bytes=media_bytes,
            media_mime_type=media_mime_type,
            media_meta=media_meta,
            loading_msg_id=loading_msg_id,
            raw_caption=raw_caption
        )

    if clean_text in ["/gabung_resi", "/cetak_resi", "/gabung", "gabung resi", "cetak resi", "gabung pdf", "print resi"] or clean_text.startswith(("/gabung_resi", "/cetak_resi")):
        p_text, p_markup = get_print_queue_menu_markup(chat_type=chat_type)
        telegram_client.send_message(
            chat_id, p_text, reply_to_message_id=message_id, reply_markup=p_markup, parse_mode="HTML"
        )
        return True, "print_queue_menu_sent", {}

    if clean_text.startswith("/stok") or any(k in clean_text for k in ["cek stok", "sisa stok", "lihat stok", "status stok"]):
        query = None
        if clean_text.startswith("/stok"):
            parts = clean_text.split(maxsplit=1)
            query = parts[1].strip() if len(parts) > 1 else None
        else:
            match_item = re.search(r"(?:cek stok|sisa stok|lihat stok)\s+(.+)", clean_text)
            if match_item:
                query = match_item.group(1).strip()

        stok_text = sheets_manager.get_stok_overview(query)
        telegram_client.send_message(chat_id, stok_text, reply_to_message_id=message_id, parse_mode="HTML")
        return True, "stok_sent", {}

    # -------------------------------------------------------------------------
    # GREETING / PERKENALAN DIRI DI GRUP
    # -------------------------------------------------------------------------
    greeting_words = [
        "tes", "test", "testing", "tira", "halo tira", "hai tira", "hei tira",
        "halo", "hai", "pagi", "siang", "sore", "malam",
        "/start", "/help", "help", "panduan", "/panduan", "menu", "/menu",
        "@mh_gudang_bot"
    ]
    is_greeting_match = (clean_text in greeting_words) or any(
        clean_text.startswith(w) for w in ["halo tira", "hai tira", "tira ", "hei tira", "tes ", "test "]
    )
    is_order_intent = any(k in clean_text for k in [
        "siapin", "kirim", "order", "ambilkan", "minta", "pcs", "botol", "sachet",
        "box", "dus", "lusin", "kodi", "resi"
    ])

    if is_greeting_match and not is_order_intent and not media_bytes and not media_meta.get("file_id"):
        help_msg = (
            f"🤖 <b>Halo {user_name}! Kenalkan, aku Tira</b> 👋\n"
            f"<i>AI Asisten Operasional Logistik &amp; Gudang Anda</i>\n"
            "━━━━━━━━━━━━━━━━━━━━━━\n"
            "Aku bertugas mencatat barang keluar dari resi kurir dan orderan seller secara otomatis.\n\n"
            "📋 <b>FITUR YANG BISA ANDA GUNAKAN DI GRUP INI:</b>\n\n"
            "📦 <b>1. Pencatatan Barang Keluar:</b>\n"
            "• Kirim file <b>PDF Resi</b> (1-3 halaman) atau <b>Foto Resi</b> kurir\n"
            "• Nama file resi otomatis dibaca bila nama produk tidak tercantum di resi\n"
            "• Ketik order: <i>'Kirim 1 Dephero dan 2 Habbafit'</i>\n"
            "• Ketik kemasan: <i>'Siapin 2 box G-MAX & 1 lusin Bio Binahong'</i>\n"
            "👉 <i>Stok otomatis dipotong &amp; dilindungi Anti-Duplicate Resi!</i>\n\n"
            "🖨️ <b>2. Gabung Resi, Rekap &amp; Lacak:</b>\n"
            "• <code>/gabung_resi</code> (Gabung resi jadi 1 file PDF 100x150mm siap thermal print!)\n"
            "• <code>/rekap_paket</code> (Hitung ulang total pengiriman, ekspedisi &amp; barang keluar hari ini)\n"
            "• <code>/cari_resi [No.Resi/Nama]</code> (Cari &amp; cetak ulang resi lama)\n"
            "• <code>/deadline</code> (Cek resi belum cetak &amp; mendekati batas kirim)\n"
            "• <code>/retur [No.Resi / Foto-PDF]</code> (Catat paket retur Layak Jual / Rusak)\n\n"
            "📊 <b>3. Pengecekan Sisa Stok &amp; Multi-Gudang:</b>\n"
            "• <code>/stok</code> (Cek seluruh sisa stok barang gudang)\n"
            "• <code>/stok [Nama / SKU]</code> (Cek sisa stok produk tertentu, misal: <code>/stok dephero</code>)\n"
            "• <code>/gudang</code> (Cek stok per gudang / cabang)\n"
            "━━━━━━━━━━━━━━━━━━━━━━\n"
            "💡 <i>Terhubung langsung ke Google Sheets secara real-time.</i>"
        )
        telegram_client.send_or_edit_message(
            chat_id, help_msg, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML"
        )
        return True, "greeting_and_docs_sent", {}

    # -------------------------------------------------------------------------
    # PROSES BARANG KELUAR: CEK RESI GANDA, MULTI-ITEM, KONVERSI KEMASAN
    # -------------------------------------------------------------------------
    logger.info(f"Memproses orderan / resi barang keluar: '{pesan_seller[:80]}' (media={bool(media_bytes)})")
    if not loading_msg_id:
        loading_msg_id = telegram_client.send_message_returning_id(
            chat_id,
            "⏳ <i>Sedang memproses orderan &amp; mengecek stok...</i>",
            reply_to_message_id=message_id,
            parse_mode="HTML"
        )

    detected_resi = extract_no_resi_from_text(pesan_seller)

    if detected_resi:
        dup_info = sheets_manager.check_duplicate_resi(detected_resi)
        if dup_info:
            dup_msg = (
                f"⚠️ Resi [<code>{dup_info['no_resi']}</code>] sudah pernah diproses "
                f"hari ini pukul {dup_info['jam']} oleh {dup_info['pengirim']}!\n\n"
                f"Stok <b>TIDAK</b> dipotong dua kali."
            )
            telegram_client.send_or_edit_message(
                chat_id, dup_msg, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML"
            )
            logger.info(f"Resi ditolak (DUPLIKAT): {detected_resi}")
            return False, "duplicate_resi_prevented", {"no_resi": detected_resi}

    matched_sku = None
    if pesan_seller and not media_bytes and not media_meta.get("file_id") and not detected_resi and not any(k in clean_text for k in [",", " dan ", "&", "+"]):
        try:
            matched_sku = sheets_manager.search_kamus_alias(pesan_seller)
        except Exception as e:
            logger.error(f"Gagal saat membaca Kamus_Alias: {e}")

    if matched_sku:
        qty_keluar = extract_qty_from_text(pesan_seller, matched_sku)
        nama_standar = sheets_manager.get_nama_standar_by_sku(matched_sku)
        wh_name = get_group_warehouse(chat_id) if chat_type in ["group", "supergroup"] else "PUSAT"
        current_qty, new_qty, is_stok_kurang, _ = sheets_manager.update_or_create_stok(
            matched_sku, qty_keluar, action="KELUAR", warehouse=wh_name
        )

        layanan, kurir = detect_shipping_service(pesan_seller)
        badge = format_shipping_badge(layanan, kurir)
        kurir_tag = f" | Kurir: {kurir}" if kurir else ""
        wh_tag = f" [Gudang: {wh_name}]" if wh_name != "PUSAT" else ""

        sheets_manager.record_mutasi(
            tipe="KELUAR",
            kode_sku=matched_sku,
            nama_barang=nama_standar,
            qty=qty_keluar,
            sisa_stok=new_qty,
            pengirim=user_name,
            keterangan=f"[{layanan}]{kurir_tag}{wh_tag} Order: {pesan_seller[:80]}"
        )

        min_stok = sheets_manager.get_min_stok(matched_sku)
        warning_stok = ""
        if is_stok_kurang:
            warning_stok = "\n⚠️ <b>PERINGATAN: Stok sebelumnya tidak mencukupi permintaan order ini!</b>"
        elif new_qty < min_stok:
            warning_stok = f"\n⚠️ <i>Perhatian: Sisa stok di bawah Min. Stok (&lt; {min_stok} pcs). Segera restok!</i>"
        notify_low_stock_alert(matched_sku, nama_standar, current_qty, new_qty, min_stok, warehouse=wh_name)

        lines = [
            "📦 <b>BARANG KELUAR (VIA KAMUS ALIAS):</b>",
            "━━━━━━━━━━━━━━━━━━━━━━"
        ]
        if badge:
            lines.append(badge.strip())
            lines.append("──────────────────────")

        lines.extend([
            f"🏷️ <b>SKU:</b> <code>[{matched_sku}]</code>",
            f"📦 <b>Barang:</b> {nama_standar}",
            f"🔻 <b>Qty Keluar:</b> -{qty_keluar} pcs",
            f"📊 <b>Sisa Stok{' (' + wh_name + ')' if wh_name != 'PUSAT' else ''}:</b> {new_qty} pcs{warning_stok}",
            "━━━━━━━━━━━━━━━━━━━━━━",
            "<i>Tercatat di Riwayat Mutasi.</i>"
        ])

        now_wita = datetime.now(timezone(timedelta(hours=8)))
        if now_wita.hour >= 18 or now_wita.hour < 8:
            lines.append("🌙 <i>Catatan: Order diterima di luar jam operasional (tutup 18:00 WITA). Paket dijadwalkan dipacking pada kloter pagi besok (mulai 08:00 WITA / 07:00 WIB).</i>")

        telegram_msg = "\n".join(lines)
        telegram_client.send_or_edit_message(
            chat_id, telegram_msg, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML"
        )
        return True, "kamus_outflow", {"sku": matched_sku, "qty": qty_keluar, "layanan": layanan}

    # PROSES VIA AI GEMINI
    logger.info("Menghubungi Gemini AI (Multi-Item Normalizer)...")
    try:
        daftar_master_sku = sheets_manager.get_master_barang_reference()
    except Exception as e:
        logger.error(f"Gagal membaca Master_Barang: {e}")
        telegram_client.send_or_edit_message(
            chat_id,
            "⚠️ Gagal mengambil referensi Master_Barang dari Google Sheets.",
            reply_to_message_id=message_id,
            loading_msg_id=loading_msg_id,
            parse_mode=None
        )
        return False, "master_error", {}

    ai_result = gemini_normalizer.normalize(
        pesan_seller,
        daftar_master_sku,
        media_bytes=media_bytes,
        media_mime_type=media_mime_type
    )

    fname_clean = media_meta.get("file_name_clean", "")
    # Fallback bila AI gagal/kosong, coba cocokkan dari nama file resi ke Kamus Alias
    if (not ai_result or not ai_result.get("items")) and fname_clean:
        fb_sku = sheets_manager.search_kamus_alias(fname_clean)
        if fb_sku:
            fb_nama = sheets_manager.get_nama_standar_by_sku(fb_sku)
            fb_qty = extract_qty_from_text(fname_clean, fb_sku)
            ai_result = {
                "no_resi": detected_resi or "",
                "kurir": "",
                "layanan_pengiriman": "REGULER",
                "halaman_label": 1,
                "halaman_produk": 0,
                "items": [{
                    "kode_sku": fb_sku,
                    "nama_standar": fb_nama,
                    "qty": fb_qty,
                    "satuan_asli": "pcs",
                    "nama_asli_seller": fname_clean
                }]
            }

    if not ai_result or not ai_result.get("items"):
        telegram_client.send_or_edit_message(
            chat_id,
            "⚠️ Maaf, AI belum berhasil membaca nama produk dari pesan / resi tersebut. "
            "Pastikan teks, label produk, atau nama file mencantumkan nama barang dengan jelas.",
            reply_to_message_id=message_id,
            loading_msg_id=loading_msg_id,
            parse_mode=None
        )
        return False, "ai_failed", {}

    final_no_resi = detected_resi or ai_result.get("no_resi", "").strip()

    # Ekstraksi Layanan & Kurir dari AI dan Rule regex (termasuk dari nama file)
    ai_layanan = (ai_result.get("layanan_pengiriman") or "").strip().upper()
    ai_kurir = (ai_result.get("kurir") or "").strip()
    rule_layanan, rule_kurir = detect_shipping_service(f"{pesan_seller} {fname_clean}")

    if rule_layanan != "REGULER":
        final_layanan = rule_layanan
    elif ai_layanan in ["INSTANT", "SAMEDAY", "NEXT DAY", "KARGO", "HEMAT", "REGULER"]:
        final_layanan = ai_layanan
    else:
        final_layanan = "REGULER"

    final_kurir = rule_kurir or ai_kurir

    if final_no_resi:
        dup_info = sheets_manager.check_duplicate_resi(final_no_resi)
        if dup_info:
            dup_msg = (
                f"⚠️ Resi [<code>{dup_info['no_resi']}</code>] sudah pernah diproses "
                f"hari ini pukul {dup_info['jam']} oleh {dup_info['pengirim']}!\n\n"
                f"Stok <b>TIDAK</b> dipotong dua kali."
            )
            telegram_client.send_or_edit_message(
                chat_id, dup_msg, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML"
            )
            logger.info(f"Resi ditolak (DUPLIKAT via AI): {final_no_resi}")
            return False, "duplicate_resi_prevented", {"no_resi": final_no_resi}

    items_to_process = ai_result.get("items", [])
    # Jika AI mengembalikan UNKNOWN semua namun nama file mengandung produk valid di Kamus Alias
    if items_to_process and all((it.get("kode_sku", "").strip().upper() in ("", "UNKNOWN")) for it in items_to_process) and fname_clean:
        fb_sku = sheets_manager.search_kamus_alias(fname_clean)
        if fb_sku:
            fb_nama = sheets_manager.get_nama_standar_by_sku(fb_sku)
            fb_qty = extract_qty_from_text(fname_clean, fb_sku)
            items_to_process = [{
                "kode_sku": fb_sku,
                "nama_standar": fb_nama,
                "qty": fb_qty,
                "satuan_asli": "pcs",
                "nama_asli_seller": fname_clean
            }]

    processed_items = []
    unknown_items = []
    dummy_count = media_meta.get("dummy_count", 0)
    cleaned_pdf_text = media_meta.get("cleaned_pdf_text", "")

    for item in items_to_process:
        kode_sku = item.get("kode_sku", "").strip().upper()
        nama_standar = item.get("nama_standar", "").strip()
        qty_pcs = item.get("qty", 1)
        satuan_asli = item.get("satuan_asli", "pcs")
        nama_asli_seller = item.get("nama_asli_seller", "").strip() or fname_clean or pesan_seller

        if is_non_product_dummy_text(f"{nama_asli_seller} {nama_standar}"):
            logger.info(f"Item dummy non-stok diabaikan: {nama_asli_seller}")
            continue

        if kode_sku == "UNKNOWN" or not kode_sku:
            unknown_items.append(nama_asli_seller or "Produk Tidak Dikenal")
            continue

        if len(items_to_process) == 1:
            resolved_sku = resolve_combo_sku_from_context(
                kode_sku=kode_sku,
                nama_asli_seller=nama_asli_seller,
                fname_clean=fname_clean,
                pdf_text=cleaned_pdf_text or pesan_seller,
                master_map=sheets_manager._get_master_map(),
                kamus_lookup_fn=sheets_manager.search_kamus_alias
            )
            if resolved_sku != kode_sku:
                logger.info(
                    f"Disambiguasi combo: AI memilih '{kode_sku}' tetapi Nama File/Konteks ('{fname_clean}') menunjuk ke '{resolved_sku}'."
                )
                kode_sku = resolved_sku

        # Anomaly Guard: Cegah penjumlahan baris [NOT FOR SALE] ke dalam qty produk utama
        if dummy_count >= 3 and qty_pcs >= dummy_count:
            if qty_pcs == dummy_count + 1:
                corrected_qty = 1
            else:
                corrected_qty = max(1, qty_pcs - dummy_count)
            logger.warning(
                f"Anomaly Guard aktif untuk {kode_sku}: qty AI={qty_pcs} terindikasi tercampur "
                f"{dummy_count} baris NOT FOR SALE -> dikoreksi menjadi {corrected_qty} pcs."
            )
            qty_pcs = corrected_qty

        nama_resmi = sheets_manager.get_nama_standar_by_sku(kode_sku) or nama_standar
        wh_name = get_group_warehouse(chat_id) if chat_type in ["group", "supergroup"] else "PUSAT"
        current_qty, new_qty, is_stok_kurang, _ = sheets_manager.update_or_create_stok(
            kode_sku, qty_pcs, action="KELUAR", warehouse=wh_name
        )

        kurir_tag = f" | Kurir: {final_kurir}" if final_kurir else ""
        wh_tag = f" [Gudang: {wh_name}]" if wh_name != "PUSAT" else ""
        if final_no_resi:
            ket = f"[{final_layanan}]{kurir_tag}{wh_tag} Resi: [{final_no_resi}] | {nama_asli_seller}"
        else:
            ket = f"[{final_layanan}]{kurir_tag}{wh_tag} Order: {nama_asli_seller}"

        sheets_manager.record_mutasi(
            tipe="KELUAR",
            kode_sku=kode_sku,
            nama_barang=nama_resmi,
            qty=qty_pcs,
            sisa_stok=new_qty,
            pengirim=user_name,
            keterangan=ket
        )

        min_stok_sku = sheets_manager.get_min_stok(kode_sku)
        notify_low_stock_alert(kode_sku, nama_resmi, current_qty, new_qty, min_stok_sku, warehouse=wh_name)

        try:
            if nama_asli_seller and len(nama_asli_seller) < 150:
                sheets_manager.append_kamus_alias(nama_asli_seller, kode_sku)
        except Exception as e:
            logger.warning(f"Gagal append alias: {e}")

        processed_items.append({
            "sku": kode_sku,
            "nama": nama_resmi,
            "qty": qty_pcs,
            "sisa": new_qty,
            "min_stok": min_stok_sku,
            "is_kurang": is_stok_kurang,
            "satuan_asli": satuan_asli,
            "nama_asli": nama_asli_seller
        })

    if not processed_items and unknown_items:
        telegram_msg = (
            f"❓ AI tidak menemukan SKU yang cocok di Master Barang untuk:\n"
            f"<code>\"{', '.join(unknown_items)[:120]}\"</code>\n\n"
            f"Silakan periksa apakah barang sudah terdaftar di Tab Master_Barang."
        )
        telegram_client.send_or_edit_message(
            chat_id, telegram_msg, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML"
        )
        return False, "sku_unknown", {"unknown": unknown_items}

    # Siapkan Queue_ID lebih awal jika berupa file PDF/Gambar resi agar balasan langsung menyertakan tombol status cetak
    queue_id: Optional[str] = None
    has_printable_media = bool(media_meta.get("file_id") and processed_items)
    if has_printable_media:
        queue_id = "Q" + uuid.uuid4().hex[:7].upper()

    try:
        ai_label_page = int(ai_result.get("halaman_label") or 1)
    except (ValueError, TypeError):
        ai_label_page = 1
    try:
        ai_product_page = int(ai_result.get("halaman_produk") or 1)
    except (ValueError, TypeError):
        ai_product_page = 1

    is_resi = bool(final_no_resi or media_bytes or media_meta.get("file_id"))
    header_title = "📄 <b>BARANG KELUAR (RESI TERVERIFIKASI):</b>" if is_resi else "🤖 <b>BARANG KELUAR (GEMINI AI):</b>"

    lines = [
        header_title,
        "━━━━━━━━━━━━━━━━━━━━━━"
    ]

    badge = format_shipping_badge(final_layanan, final_kurir)
    if badge:
        lines.append(badge.strip())
        lines.append("──────────────────────")

    final_batas_kirim = extract_batas_kirim_from_text(pesan_seller) or (ai_result.get("batas_kirim") or "").strip()
    if final_batas_kirim and not re.match(r"^\d{4}-\d{2}-\d{2}$", final_batas_kirim):
        final_batas_kirim = extract_batas_kirim_from_text(final_batas_kirim)

    if final_no_resi:
        lines.append(f"📋 <b>No. Resi:</b> <code>{final_no_resi}</code>")
    if final_batas_kirim:
        today_wita = datetime.now(timezone(timedelta(hours=8))).strftime("%Y-%m-%d")
        bk_note = " 🚨 <i>(DEADLINE HARI INI / LEWAT!)</i>" if final_batas_kirim <= today_wita else ""
        lines.append(f"⏰ <b>Batas Kirim:</b> <code>{final_batas_kirim}</code>{bk_note}")
    if media_meta.get("file_name"):
        lines.append(f"📁 <b>File:</b> <code>{media_meta['file_name']}</code>")
    if media_meta.get("is_pdf") and media_meta.get("page_count", 1) > 1:
        prod_src = f"Hal {ai_product_page}" if ai_product_page > 0 else "Nama File"
        lines.append(f"📑 <b>Info PDF:</b> {media_meta['page_count']} halaman (Label: Hal {ai_label_page} | Produk: {prod_src})")
    lines.append(f"👤 <b>Diproses oleh:</b> {user_name}\n")

    if len(processed_items) == 1:
        p = processed_items[0]
        min_s = p.get("min_stok", sheets_manager.DEFAULT_MIN_STOK)
        satuan_info = f" <i>({p['satuan_asli']})</i>" if p.get('satuan_asli') and p.get('satuan_asli') != 'pcs' else ''
        lines.append(f"🏷️ <b>SKU:</b> <code>[{p['sku']}]</code>")
        lines.append(f"📦 <b>Barang:</b> {p['nama']}")
        lines.append(f"🔻 <b>Qty Keluar:</b> -{p['qty']} pcs{satuan_info}")
        lines.append(f"📊 <b>Sisa Stok:</b> {p['sisa']} pcs")
        if p["is_kurang"]:
            lines.append("⚠️ <b>PERINGATAN: Stok sebelumnya tidak mencukupi permintaan order ini!</b>")
        elif p["sisa"] < min_s:
            lines.append(f"⚠️ <i>Perhatian: Sisa stok menipis (&lt; Min. {min_s} pcs). Segera restok!</i>")
    else:
        lines.append(f"📦 <b>Daftar Barang Keluar ({len(processed_items)} Produk):</b>")
        for idx, p in enumerate(processed_items, 1):
            min_s = p.get("min_stok", sheets_manager.DEFAULT_MIN_STOK)
            satuan_info = f" ({p['satuan_asli']})" if p.get('satuan_asli') and p.get('satuan_asli') != 'pcs' else ''
            lines.append(f"{idx}. <b>[{p['sku']}]</b> {p['nama']}")
            lines.append(f"   🔻 -{p['qty']} pcs{satuan_info} | Sisa: <b>{p['sisa']} pcs</b>")
            if p["is_kurang"]:
                lines.append("   ⚠️ <i>(Stok tidak mencukupi!)</i>")
            elif p["sisa"] < min_s:
                lines.append(f"   ⚠️ <i>(Sisa stok menipis &lt; Min. {min_s} pcs)</i>")

    if unknown_items:
        lines.append(f"\n⚠️ <i>Ada {len(unknown_items)} item tidak dikenali di Master: {', '.join(unknown_items)}</i>")

    lines.append("━━━━━━━━━━━━━━━━━━━━━━")
    lines.append("✅ <i>Stok seluruh produk berhasil dipotong &amp; dicatat di Riwayat Mutasi!</i>")

    now_wita = datetime.now(timezone(timedelta(hours=8)))
    if now_wita.hour >= 18 or now_wita.hour < 8:
        lines.append("🌙 <i>Catatan: Resi diterima di luar jam operasional (tutup 18:00 WITA). Paket dijadwalkan dipacking pada kloter pagi besok (mulai 08:00 WITA / 07:00 WIB).</i>")

    resi_markup = build_resi_action_markup(queue_id, is_printed=False) if queue_id else None

    telegram_msg = "\n".join(lines)
    bot_msg_id = telegram_client.send_or_edit_message(
        chat_id, telegram_msg, reply_to_message_id=message_id, loading_msg_id=loading_msg_id, parse_mode="HTML", reply_markup=resi_markup
    )

    if has_printable_media and queue_id:
        items_summary_str = ", ".join(f"{p['qty']}x {p['nama']}" for p in processed_items)
        sheets_manager.add_print_queue_item(
            chat_id=chat_id,
            pengirim=user_name,
            file_id=media_meta["file_id"],
            mime_type=media_meta.get("mime_type", "application/pdf"),
            file_name=media_meta.get("file_name", ""),
            no_resi=final_no_resi,
            layanan=final_layanan,
            kurir=final_kurir,
            items_summary=items_summary_str,
            jml_halaman=media_meta.get("page_count", 1),
            halaman_label=ai_label_page,
            queue_id=queue_id,
            orig_msg_id=message_id,
            bot_msg_id=bot_msg_id,
            batas_kirim=final_batas_kirim
        )

    return True, "multi_item_outflow", {"items": processed_items, "no_resi": final_no_resi, "queue_id": queue_id}


# =============================================================================
# 8. ROUTE UTAMA FLASK (/webhook & TELEGRAM MINI APP WEB PANEL)
# =============================================================================
@app.route("/", methods=["GET"])
@app.route("/api", methods=["GET"])
@app.route("/api/", methods=["GET"])
@app.route("/api/index", methods=["GET"])
def health_check():
    """Endpoint untuk verifikasi server berjalan."""
    return jsonify({
        "status": "online",
        "service": "AI Agen Gudang Telegram Bot (Tira)",
        "features": [
            "Pemisahan Mode (Grup Monitoring & Resi, Japri Panel Admin)",
            "Telegram Mini App (Web Panel Visual)",
            "Koreksi Stock Opname",
            "Leaderboard Seller Hari Ini",
            "Broadcast Notifikasi Restok Otomatis ke Grup",
            "Anti-Duplicate Resi",
            "Multi-Item dalam 1 Resi",
            "Ekstraksi Nama File & Multi-Halaman Resi",
            "Gabung & Cetak Resi PDF Standar 100mm x 150mm",
            "Ekspor Laporan Excel (.xlsx)"
        ],
        "web_panel": f"{WEB_APP_URL}",
        "timestamp": time.time(),
        "matched_path": request.environ.get("HTTP_X_MATCHED_PATH", ""),
        "path_info": request.environ.get("PATH_INFO", "")
    }), 200


@app.route("/panel", methods=["GET"])
@app.route("/api/panel", methods=["GET"])
def web_panel():
    """Menampilkan halaman Telegram Mini App (Web Panel Visual Gudang)."""
    return render_template("panel.html")


@app.route("/api/stok", methods=["GET"])
def api_get_stok():
    """API JSON mengambil seluruh daftar stok untuk Web Panel."""
    try:
        items = sheets_manager.get_all_products_list()
        return jsonify({"status": "ok", "items": items}), 200
    except Exception as e:
        logger.error(f"Error api_get_stok: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/restok", methods=["POST"])
def api_restok():
    """API JSON restok barang masuk + memicu broadcast otomatis ke seluruh grup Telegram."""
    try:
        data = request.get_json(force=True) or {}
        sku = data.get("sku", "").strip().upper()
        qty = int(data.get("qty", 0))
        admin = data.get("admin", "Admin Web Panel").strip()

        if not sku or qty <= 0:
            return jsonify({"status": "error", "message": "SKU atau Qty tidak valid."}), 400

        nama_resmi = sheets_manager.get_nama_standar_by_sku(sku)
        current_qty, new_qty, _, _ = sheets_manager.update_or_create_stok(sku, qty, action="MASUK")
        sheets_manager.record_mutasi(
            tipe="MASUK",
            kode_sku=sku,
            nama_barang=nama_resmi,
            qty=qty,
            sisa_stok=new_qty,
            pengirim=admin,
            keterangan="Restok Pabrik via Web Panel"
        )

        broadcast_restok_to_groups(sku, nama_resmi, qty, new_qty, admin_name=admin)
        return jsonify({
            "status": "ok",
            "message": f"Berhasil restok {sku} (+{qty} pcs).",
            "new_qty": new_qty
        }), 200
    except Exception as e:
        logger.error(f"Error api_restok: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/tambah_sku", methods=["POST"])
def api_tambah_sku():
    """API JSON pendaftaran Master SKU baru dari Web Panel."""
    try:
        data = request.get_json(force=True) or {}
        sku = data.get("sku", "").strip().upper()
        nama = data.get("nama", "").strip()
        stok_awal = int(data.get("stok_awal", 0))

        if not sku or not nama:
            return jsonify({"status": "error", "message": "SKU dan nama produk harus diisi."}), 400

        success = sheets_manager.add_master_sku(sku, nama, stok_awal)
        if success:
            return jsonify({"status": "ok", "message": f"SKU {sku} berhasil didaftarkan."}), 200
        else:
            return jsonify({"status": "error", "message": f"SKU {sku} sudah terdaftar sebelumnya."}), 400
    except Exception as e:
        logger.error(f"Error api_tambah_sku: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/opname", methods=["POST"])
def api_opname():
    """API JSON koreksi stock opname dari Web Panel."""
    try:
        data = request.get_json(force=True) or {}
        sku = data.get("sku", "").strip().upper()
        diff_qty = int(data.get("diff_qty", 0))
        alasan = data.get("alasan", "Koreksi Fisik").strip()
        admin = data.get("admin", "Admin Web Panel").strip()

        if not sku or diff_qty == 0 or not alasan:
            return jsonify({"status": "error", "message": "Parameter opname tidak lengkap."}), 400

        cur_qty, new_qty, success, nama = sheets_manager.perform_stock_opname(sku, diff_qty, alasan, admin_name=admin)
        if success:
            return jsonify({
                "status": "ok",
                "message": f"Stock opname {sku} berhasil ({'+' if diff_qty >= 0 else ''}{diff_qty} pcs).",
                "current_qty": cur_qty,
                "new_qty": new_qty
            }), 200
        else:
            return jsonify({"status": "error", "message": f"SKU {sku} tidak ditemukan."}), 404
    except Exception as e:
        logger.error(f"Error api_opname: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/leaderboard", methods=["GET"])
def api_leaderboard():
    """API JSON mengambil ranking leaderboard seller hari ini."""
    try:
        data = sheets_manager.get_leaderboard_data()
        return jsonify(data), 200
    except Exception as e:
        logger.error(f"Error api_leaderboard: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/set_min_stok", methods=["POST"])
def api_set_min_stok():
    """API JSON mengatur ambang batas Min_Stok per SKU."""
    try:
        data = request.get_json(force=True) or {}
        sku = sheets_manager.resolve_sku_input(data.get("sku", ""))
        min_stok = int(data.get("min_stok", 0))
        if not sku or min_stok <= 0:
            return jsonify({"status": "error", "message": "SKU atau min_stok tidak valid."}), 400
        ok, nama, val = sheets_manager.set_min_stok(sku, min_stok)
        if not ok:
            return jsonify({"status": "error", "message": f"SKU {sku} tidak ditemukan."}), 404
        return jsonify({"status": "ok", "sku": sku, "nama": nama, "min_stok": val}), 200
    except Exception as e:
        logger.error(f"Error api_set_min_stok: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/warehouses", methods=["GET"])
def api_warehouses():
    """API JSON mengambil stok per gudang/cabang."""
    try:
        wh_map = sheets_manager.get_warehouse_stock_map()
        return jsonify({"status": "ok", "warehouses": wh_map}), 200
    except Exception as e:
        logger.error(f"Error api_warehouses: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/transfer_stok", methods=["POST"])
def api_transfer_stok():
    """API JSON transfer stok antar gudang/cabang."""
    try:
        data = request.get_json(force=True) or {}
        sku = sheets_manager.resolve_sku_input(data.get("sku", ""))
        qty = int(data.get("qty", 0))
        src = data.get("src", "PUSAT")
        dst = data.get("dst", "")
        alasan = data.get("alasan", "")
        admin = data.get("admin", "Admin Web Panel")
        if not sku or not dst or qty <= 0:
            return jsonify({"status": "error", "message": "Parameter transfer tidak lengkap."}), 400
        ok, msg, info = sheets_manager.transfer_stok_between_warehouses(sku, qty, src, dst, alasan=alasan, admin_name=admin)
        return jsonify({"status": "ok" if ok else "error", "message": msg, "data": info}), (200 if ok else 400)
    except Exception as e:
        logger.error(f"Error api_transfer_stok: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/cari_resi", methods=["GET"])
def api_cari_resi():
    """API JSON pencarian resi berdasarkan nomor resi / nama / produk."""
    try:
        q = (request.args.get("q") or "").strip()
        if not q:
            return jsonify({"status": "error", "message": "Query q wajib diisi."}), 400
        matches = sheets_manager.search_resi_records(q, limit=10)
        return jsonify({"status": "ok", "count": len(matches), "results": matches}), 200
    except Exception as e:
        logger.error(f"Error api_cari_resi: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/retur", methods=["POST"])
def api_retur():
    """API JSON pencatatan retur/batal paket (LAYAK atau RUSAK)."""
    try:
        data = request.get_json(force=True) or {}
        no_resi = (data.get("no_resi") or "").strip()
        kondisi = (data.get("kondisi") or "LAYAK").strip().upper()
        alasan = (data.get("alasan") or "").strip()
        pengirim = (data.get("pengirim") or "Admin Web Panel").strip()
        wh = data.get("warehouse", "PUSAT")
        items = data.get("items") or (sheets_manager.lookup_resi_items_for_return(no_resi) if no_resi else [])
        ok, msg, proc = sheets_manager.process_resi_return(
            no_resi=no_resi, items=items, kondisi=kondisi, alasan=alasan, pengirim=pengirim, warehouse=wh
        )
        return jsonify({"status": "ok" if ok else "error", "message": msg, "items": proc}), (200 if ok else 400)
    except Exception as e:
        logger.error(f"Error api_retur: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/deadline", methods=["GET"])
def api_deadline():
    """API JSON memeriksa peringatan batas kirim & resi belum tercetak."""
    try:
        summary = sheets_manager.get_deadline_and_unprinted_summary(compact=False)
        return jsonify({"status": "ok", "summary": summary}), 200
    except Exception as e:
        logger.error(f"Error api_deadline: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


_PROCESSED_UPDATE_IDS: Dict[int, float] = {}
_UPDATE_ID_LOCK = threading.Lock()


@app.route("/webhook", methods=["POST"])
@app.route("/api/webhook", methods=["POST"])
def telegram_webhook():
    """Endpoint webhook Telegram dengan proteksi anti-duplikasi update_id."""
    try:
        data = request.get_json(force=True, silent=True)
        if not data:
            return jsonify({"status": "ignored", "reason": "empty_payload"}), 200

        update_id = data.get("update_id")
        if update_id is not None:
            now_ts = time.time()
            with _UPDATE_ID_LOCK:
                if update_id in _PROCESSED_UPDATE_IDS:
                    logger.info(f"Melewati webhook retry duplikat update_id={update_id}")
                    return jsonify({"status": "ignored", "reason": "duplicate_update_id"}), 200
                _PROCESSED_UPDATE_IDS[update_id] = now_ts
                if len(_PROCESSED_UPDATE_IDS) > 500:
                    cutoff = now_ts - 600
                    for k in [uid for uid, ts in _PROCESSED_UPDATE_IDS.items() if ts < cutoff]:
                        _PROCESSED_UPDATE_IDS.pop(k, None)

        callback_query = data.get("callback_query")
        if callback_query:
            success, reason = handle_incoming_callback_query(callback_query)
            return jsonify({"status": "ok" if success else "handled", "reason": reason}), 200

        message = data.get("message")
        if not message:
            return jsonify({"status": "ignored", "reason": "no_message"}), 200

        success, reason, extra = handle_incoming_message(message)
        return jsonify({"status": "ok" if success else "handled", "reason": reason, **extra}), 200

    except Exception as e:
        logger.exception(f"Unhandled Exception pada webhook: {e}")
        return jsonify({"status": "error", "message": str(e)}), 200


# =============================================================================
# 8. HELPER ROUTES UNTUK VERCEL (WEBHOOK MANAGEMENT & CRON JOBS)
# =============================================================================
@app.route("/set_webhook", methods=["GET", "POST"])
@app.route("/api/set_webhook", methods=["GET", "POST"])
def set_webhook_route():
    """
    Helper 1-klik untuk mendaftarkan URL Webhook Telegram setelah deploy ke Vercel.
    Cukup buka URL ini di browser: https://<domain-vercel>/set_webhook
    """
    custom_url = request.args.get("url")
    if not custom_url:
        host = request.headers.get("X-Forwarded-Host") or request.host
        proto = request.headers.get("X-Forwarded-Proto") or "https"
        custom_url = f"{proto}://{host}/webhook"

    ok, res = telegram_client.set_webhook(custom_url)
    return jsonify({
        "status": "ok" if ok else "error",
        "webhook_url": custom_url,
        "telegram_response": res,
        "message": "✅ Webhook Telegram berhasil didaftarkan!" if ok else "❌ Gagal mendaftarkan webhook."
    }), (200 if ok else 400)


@app.route("/get_webhook_info", methods=["GET"])
@app.route("/webhook_info", methods=["GET"])
@app.route("/api/webhook_info", methods=["GET"])
def get_webhook_info_route():
    """Melihat status webhook Telegram yang sedang aktif."""
    info = telegram_client.get_webhook_info()
    return jsonify(info), 200


@app.route("/delete_webhook", methods=["GET", "POST"])
@app.route("/api/delete_webhook", methods=["GET", "POST"])
def delete_webhook_route():
    """Menghapus webhook dari Telegram (agar bisa kembali ke mode run_polling.py lokal)."""
    ok, res = telegram_client.delete_webhook()
    return jsonify({
        "status": "ok" if ok else "error",
        "telegram_response": res,
        "message": "✅ Webhook berhasil dihapus. Bot siap untuk polling lokal!" if ok else "❌ Gagal menghapus webhook."
    }), (200 if ok else 400)


@app.route("/api/cron/briefing", methods=["GET", "POST"])
def cron_morning_briefing():
    """
    Vercel Cron endpoint: Otomatis kirim briefing pagi (08:00 WITA / 07:00 WIB / 00:00 UTC) ke grup.
    Dijalankan secara serverless oleh Vercel Scheduler tanpa perlu server lokal standby.
    """
    try:
        briefing_text = sheets_manager.get_morning_briefing_text()
        group_ids = get_active_group_ids()
        sent_count = 0
        for gid in group_ids:
            if telegram_client.send_message(gid, briefing_text, parse_mode="HTML"):
                sent_count += 1
        return jsonify({
            "status": "ok",
            "job": "morning_briefing",
            "sent_to_groups": sent_count,
            "total_groups": len(group_ids)
        }), 200
    except Exception as e:
        logger.error(f"Error cron morning briefing: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/cron/recap", methods=["GET", "POST"])
def cron_evening_recap():
    """
    Vercel Cron endpoint: Otomatis kirim rekap sore tutup operasional (18:00 WITA / 17:00 WIB / 10:00 UTC) ke grup.
    """
    try:
        recap_text = sheets_manager.get_evening_recap_text()
        group_ids = get_active_group_ids()
        sent_count = 0
        for gid in group_ids:
            if telegram_client.send_message(gid, recap_text, parse_mode="HTML"):
                sent_count += 1
        return jsonify({
            "status": "ok",
            "job": "evening_recap",
            "sent_to_groups": sent_count,
            "total_groups": len(group_ids)
        }), 200
    except Exception as e:
        logger.error(f"Error cron evening recap: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


# Pada serverless (Vercel), background scheduler thread tidak dijalankan karena digantikan oleh Vercel Crons
if not IS_VERCEL:
    start_background_scheduler()


# =============================================================================
# 9. MAIN ENTRYPOINT
# =============================================================================
if __name__ == "__main__":
    logger.info(f"Menjalankan Warehouse AI Bot di port {PORT} (Debug={DEBUG})...")
    app.run(host="0.0.0.0", port=PORT, debug=DEBUG)
