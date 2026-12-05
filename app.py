from datetime import datetime
import difflib
from email.message import EmailMessage
import hashlib
import io
import json
import os
from pathlib import Path
import random
import re
import smtplib
import time
import uuid

import docx
from google import genai
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from pydantic import BaseModel, Field
import pypdf
import streamlit as st

KEY_FILE = Path(__file__).with_name("api_key.txt")
USERS_FILE = Path(__file__).with_name("akun_pengguna.json")
TOKENS_FILE = Path(__file__).with_name("reset_tokens.json")

AKUN_DEFAULT = {
    "admin": {"email": "admin@gallaraya.sch.id", "password_plain": "gallaraya2026"},
    "guru": {"email": "guru@gallaraya.sch.id", "password_plain": "123456"},
    "user": {"email": "user@gallaraya.sch.id", "password_plain": "user2026"},
}


def hash_password(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def validasi_email(email: str) -> bool:
    return bool(re.match(r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$", email.strip()))


def muat_semua_akun() -> dict[str, dict]:
    if not USERS_FILE.exists():
        data_awal = {}
        for uname, info in AKUN_DEFAULT.items():
            data_awal[uname] = {
                "email": info["email"],
                "password_hash": hash_password(info["password_plain"]),
                "email_terkonfirmasi": True,
                "kode_konfirmasi": "",
                "dibuat_pada": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
        simpan_semua_akun(data_awal)
        return data_awal

    try:
        data = json.loads(USERS_FILE.read_text(encoding="utf-8"))
        for _, info in data.items():
            if "email_terkonfirmasi" not in info:
                info["email_terkonfirmasi"] = True
            if "kode_konfirmasi" not in info:
                info["kode_konfirmasi"] = ""
        return data
    except Exception:
        return {}


def simpan_semua_akun(data_akun: dict[str, dict]) -> None:
    USERS_FILE.write_text(json.dumps(data_akun, indent=2, ensure_ascii=False), encoding="utf-8")


def muat_token_reset() -> dict[str, dict]:
    if not TOKENS_FILE.exists():
        return {}
    try:
        return json.loads(TOKENS_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def simpan_token_reset(data_token: dict[str, dict]) -> None:
    TOKENS_FILE.write_text(json.dumps(data_token, indent=2, ensure_ascii=False), encoding="utf-8")


def ambil_konfigurasi_smtp() -> tuple[str, int, str, str]:
    smtp_host = ""
    smtp_port = 587
    smtp_user = ""
    smtp_pass = ""

    try:
        if "smtp" in st.secrets:
            smtp_host = str(st.secrets["smtp"].get("host", "")).strip()
            smtp_port = int(st.secrets["smtp"].get("port", 587))
            smtp_user = str(st.secrets["smtp"].get("user", "")).strip()
            smtp_pass = str(st.secrets["smtp"].get("password", "")).strip()
    except Exception:
        pass

    smtp_host = smtp_host or os.getenv("SMTP_HOST", "").strip()
    smtp_port = int(os.getenv("SMTP_PORT", str(smtp_port)))
    smtp_user = smtp_user or os.getenv("SMTP_USER", "").strip()
    smtp_pass = smtp_pass or os.getenv("SMTP_PASS", "").strip()
    return smtp_host, smtp_port, smtp_user, smtp_pass


def ambil_base_url() -> str:
    base_url = ""
    try:
        if "app" in st.secrets:
            base_url = str(st.secrets["app"].get("base_url", "")).strip()
    except Exception:
        pass
    base_url = base_url or os.getenv("APP_BASE_URL", "").strip()
    if not base_url:
        base_url = "http://localhost:8501"
    return base_url.rstrip("/")


def kirim_email_html(email_tujuan: str, subjek: str, teks_polos: str, html_body: str) -> tuple[bool, str]:
    smtp_host, smtp_port, smtp_user, smtp_pass = ambil_konfigurasi_smtp()
    if not (smtp_host and smtp_user and smtp_pass):
        return True, "SIMULASI"

    try:
        msg = EmailMessage()
        msg["Subject"] = subjek
        msg["From"] = smtp_user
        msg["To"] = email_tujuan
        msg.set_content(teks_polos)
        msg.add_alternative(html_body, subtype="html")

        with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
            server.starttls()
            server.login(smtp_user, smtp_pass)
            server.send_message(msg)

        return True, "TERKIRIM"
    except Exception as e:
        return False, f"Gagal mengirim email: {e}"


def cari_akun_by_email(email: str) -> tuple[str | None, dict | None]:
    e_clean = email.strip().lower()
    semua_akun = muat_semua_akun()
    for uname, info in semua_akun.items():
        if info.get("email", "").strip().lower() == e_clean:
            return uname, info
    return None, None


def buat_akun_menunggu_konfirmasi(username: str, email: str, password: str) -> tuple[bool, str, str]:
    u_clean = username.strip().lower()
    e_clean = email.strip().lower()

    if not re.match(r"^[a-z0-9_.-]{3,25}$", u_clean):
        return False, "Username harus 3-25 karakter (huruf kecil, angka, titik, atau underscore).", ""
    if not validasi_email(e_clean):
        return False, "Format alamat email tidak valid.", ""
    if len(password) < 6:
        return False, "Kata sandi minimal 6 karakter.", ""

    semua_akun = muat_semua_akun()
    if u_clean in semua_akun:
        return False, f"Username '{u_clean}' sudah terdaftar. Silakan pilih username lain.", ""

    for info in semua_akun.values():
        if info.get("email", "").strip().lower() == e_clean:
            return False, f"Email '{e_clean}' sudah digunakan oleh akun lain.", ""

    kode_konf = f"{random.randint(100000, 999999)}"
    semua_akun[u_clean] = {
        "email": e_clean,
        "password_hash": hash_password(password),
        "email_terkonfirmasi": False,
        "kode_konfirmasi": kode_konf,
        "dibuat_pada": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    simpan_semua_akun(semua_akun)

    link_konf = f"{ambil_base_url()}/?konfirmasi={kode_konf}"
    teks_polos = (
        f"Kepada {u_clean.upper()},\n\n"
        f"Silakan konfirmasi email Anda agar akun aktif dan dapat digunakan untuk login maupun reset password.\n"
        f"Kode Konfirmasi: {kode_konf}\n"
        f"Link Konfirmasi: {link_konf}\n"
    )
    html_body = f"""
    <div style="font-family: Arial, sans-serif; max-width: 520px; margin: 0 auto; padding: 20px; border: 1px solid #e2e8f0; border-radius: 10px;">
        <h3 style="color: #067655; margin-top: 0;">Konfirmasi Akun - PONPES AR-RAHMAN DDI GALLA RAYA</h3>
        <p>Kepada <strong>{u_clean.upper()}</strong>,</p>
        <p>Terima kasih telah mendaftar. Silakan klik tombol di bawah ini untuk mengonfirmasi email dan mengaktifkan akun Anda:</p>
        <p style="text-align: center; margin: 24px 0;">
            <a href="{link_konf}" style="background-color: #15803D; color: #ffffff; padding: 11px 22px; text-decoration: none; border-radius: 6px; font-weight: bold;">
                Konfirmasi Email
            </a>
        </p>
        <p style="font-size: 13px; color: #475569;">Kode konfirmasi manual: <strong>{kode_konf}</strong></p>
    </div>
    """

    ok, status = kirim_email_html(
        email_tujuan=e_clean,
        subjek="Konfirmasi Pendaftaran Akun - Pemeriksa Soal",
        teks_polos=teks_polos,
        html_body=html_body,
    )
    if not ok:
        return False, status, ""
    if status == "SIMULASI":
        return True, "Pendaftaran berhasil! Konfirmasi email untuk mengaktifkan akun dan masuk ke halaman login.", f"{kode_konf}|{link_konf}"
    return True, f"Kami sudah mengirim surel konfirmasi ke {e_clean}. Setelah dikonfirmasi, Anda akan diarahkan ke halaman login.", ""


def konfirmasi_akun_dengan_kode(kode_in: str) -> tuple[bool, str, str]:
    k_clean = kode_in.strip()
    if not k_clean:
        return False, "Masukkan kode konfirmasi dari email.", ""

    semua_akun = muat_semua_akun()
    for uname, info in semua_akun.items():
        if info.get("kode_konfirmasi") == k_clean:
            info["email_terkonfirmasi"] = True
            info["kode_konfirmasi"] = ""
            info["dikonfirmasi_pada"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            simpan_semua_akun(semua_akun)
            return True, f"Email untuk akun '{uname}' berhasil dikonfirmasi! Silakan masuk.", info.get("email", "")

    return False, "Kode konfirmasi tidak valid atau sudah digunakan.", ""


def verifikasi_login_pengguna(identitas: str, password: str) -> tuple[bool, str, str]:
    id_clean = identitas.strip().lower()
    pass_hash = hash_password(password)
    semua_akun = muat_semua_akun()

    for uname, info in semua_akun.items():
        email_tersimpan = info.get("email", "").strip().lower()
        if id_clean in (uname, email_tersimpan) and info.get("password_hash") == pass_hash:
            if not info.get("email_terkonfirmasi", True):
                return (
                    False,
                    "",
                    "Email akun ini belum dikonfirmasi. Silakan cek email konfirmasi terlebih dahulu.",
                )
            return True, uname.upper(), ""

    return False, "", "Username/email atau kata sandi tidak sesuai."


def buat_dan_kirim_link_reset(email: str) -> tuple[bool, str, str]:
    e_clean = email.strip().lower()
    if not validasi_email(e_clean):
        return False, "Format alamat email tidak valid.", ""

    uname, info = cari_akun_by_email(e_clean)
    if not uname or not info:
        return False, "Email tersebut tidak terdaftar pada sistem.", ""
    if not info.get("email_terkonfirmasi", True):
        return False, "Email ini belum dikonfirmasi. Silakan konfirmasi email pendaftaran terlebih dahulu.", ""

    token = uuid.uuid4().hex
    tokens = muat_token_reset()
    tokens[token] = {
        "username": uname,
        "email": e_clean,
        "dibuat_pada": time.time(),
        "digunakan": False,
    }
    simpan_token_reset(tokens)

    link_reset = f"{ambil_base_url()}/?reset_token={token}"
    teks_polos = (
        f"Kepada {uname.upper()},\n\n"
        f"Anda mendapatkan email ini karena kami menerima permohonan reset password untuk akun anda.\n"
        f"Silakan buka tautan berikut untuk membuat password baru:\n{link_reset}\n\n"
        f"Jika anda tidak merasa melakukan permohonan reset password, silakan abaikan email ini.\n"
    )
    html_body = f"""
    <div style="font-family: Arial, sans-serif; max-width: 520px; margin: 0 auto; padding: 22px; border: 1px solid #e2e8f0; border-radius: 10px;">
        <p style="margin-top: 0;">Kepada <strong>{uname.upper()}</strong>,</p>
        <p>Anda mendapatkan email ini karena kami menerima permohonan reset password untuk akun anda.</p>
        <p style="text-align: center; margin: 24px 0;">
            <a href="{link_reset}" style="background-color: #15803D; color: #ffffff; padding: 11px 22px; text-decoration: none; border-radius: 6px; font-weight: bold;">
                Reset Password
            </a>
        </p>
        <p style="color: #475569; font-size: 13px;">Jika anda tidak merasa melakukan permohonan reset password, silakan abaikan email ini.</p>
        <p style="margin-bottom: 0; font-size: 13px;">Hormat Kami,<br><strong>PONPES AR-RAHMAN DDI GALLA RAYA</strong></p>
    </div>
    """

    ok, status = kirim_email_html(
        email_tujuan=e_clean,
        subjek="Reset Password Akun - Pemeriksa Soal",
        teks_polos=teks_polos,
        html_body=html_body,
    )
    if not ok:
        return False, status, ""
    if status == "SIMULASI":
        return True, "Kami sudah mengirimkan surel yang berisi tautan untuk mereset kata sandi Anda!", link_reset
    return True, "Kami sudah mengirimkan surel yang berisi tautan untuk mereset kata sandi Anda!", ""


def validasi_token_reset(token: str) -> tuple[bool, str, str]:
    t_clean = token.strip()
    tokens = muat_token_reset()
    info_t = tokens.get(t_clean)
    if not info_t:
        return False, "Tautan reset password tidak valid.", ""
    if info_t.get("digunakan"):
        return False, "Tautan reset password ini sudah digunakan.", ""
    if time.time() - float(info_t.get("dibuat_pada", 0)) > 900:
        return False, "Tautan reset password sudah kedaluwarsa. Silakan minta ulang.", ""
    return True, "", info_t.get("email", "")


def simpan_password_baru_by_token(token: str, password_baru: str) -> tuple[bool, str, str]:
    ok_t, msg_t, email_t = validasi_token_reset(token)
    if not ok_t:
        return False, msg_t, ""
    if len(password_baru) < 6:
        return False, "Password baru minimal 6 karakter.", ""

    uname, _ = cari_akun_by_email(email_t)
    if not uname:
        return False, "Akun tidak ditemukan.", ""

    semua_akun = muat_semua_akun()
    semua_akun[uname]["password_hash"] = hash_password(password_baru)
    semua_akun[uname]["diperbarui_pada"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    simpan_semua_akun(semua_akun)

    tokens = muat_token_reset()
    if token.strip() in tokens:
        tokens[token.strip()]["digunakan"] = True
        simpan_token_reset(tokens)

    return True, "Password berhasil diubah! Silakan masuk menggunakan password baru Anda.", email_t


def deteksi_periode_otomatis(tanggal: datetime | None = None) -> tuple[str, str]:
    sekarang = tanggal or datetime.now()
    tahun = sekarang.year
    bulan = sekarang.month
    if bulan >= 7:
        return f"{tahun}/{tahun + 1}", "1 (Ganjil)"
    return f"{tahun - 1}/{tahun}", "2 (Genap)"


def muat_api_key_tersimpan() -> str:
    if KEY_FILE.exists():
        return KEY_FILE.read_text(encoding="utf-8").strip()
    return os.getenv("GEMINI_API_KEY", "").strip()


def simpan_api_key(key_baru: str) -> None:
    KEY_FILE.write_text(key_baru.strip(), encoding="utf-8")


def hapus_api_key() -> None:
    if KEY_FILE.exists():
        KEY_FILE.unlink()


def ekstrak_teks_docx(file_bytes: bytes) -> str:
    doc = docx.Document(io.BytesIO(file_bytes))
    potongan = []

    for p in doc.paragraphs:
        teks = p.text.strip()
        if teks:
            potongan.append(teks)

    for idx_tbl, tabel in enumerate(doc.tables, start=1):
        baris_tbl = [f"[Tabel {idx_tbl}]"]
        for row in tabel.rows:
            sel = [cell.text.strip().replace("\n", " ") for cell in row.cells]
            baris_tbl.append(" | ".join(sel))
        potongan.append("\n".join(baris_tbl))

    return "\n".join(potongan).strip()


def ekstrak_gambar_docx(file_bytes: bytes) -> list[tuple[str, bytes, str]]:
    doc = docx.Document(io.BytesIO(file_bytes))
    daftar_gambar = []
    nomor_img = 1

    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            img_bytes = rel.target_part.blob
            ctype = (rel.target_part.content_type or "image/png").lower()
            ext = ctype.split("/")[-1]
            if ext == "jpg":
                ext = "jpeg"
            mime = f"image/{ext}" if ext in ("jpeg", "png", "webp", "gif") else "image/png"
            daftar_gambar.append((f"Gambar_{nomor_img}.{ext}", img_bytes, mime))
            nomor_img += 1

    return daftar_gambar


def ekstrak_teks_pdf(file_bytes: bytes) -> str:
    reader = pypdf.PdfReader(io.BytesIO(file_bytes))
    teks_hal = []
    for idx, page in enumerate(reader.pages, start=1):
        t = (page.extract_text() or "").strip()
        if t:
            teks_hal.append(f"--- Halaman {idx} ---\n{t}")
    return "\n".join(teks_hal).strip()


def normalisasi_teks(teks: str) -> str:
    return re.sub(r"[^a-z0-9\s]", "", (teks or "").lower()).strip()


def bersihkan_nis(nis_val: str) -> str:
    s = (nis_val or "").strip().strip("'\"")
    if not s or s == "-":
        return "-"
    if re.search(r"[a-zA-Z]{3,}", s):
        return "-"
    angka = re.sub(r"\D", "", s)
    return angka if len(angka) >= 5 else "-"


def parse_absen_dari_teks(teks_absen: str) -> list[dict[str, str]]:
    if not teks_absen or not teks_absen.strip():
        return []

    hasil: list[dict[str, str]] = []
    for baris_raw in re.split(r"[\r\n;]+", teks_absen):
        baris = baris_raw.strip()
        if not baris:
            continue
        baris_tanpa_no = re.sub(r"^\d{1,2}[\.\)\-\|\s]+", "", baris).strip()
        if not baris_tanpa_no:
            continue

        nis = ""
        nama = baris_tanpa_no
        bagian_pipa = [b.strip() for b in re.split(r"[\|\t]+", baris_tanpa_no) if b.strip()]
        if len(bagian_pipa) >= 2:
            kandidat_angka = [
                re.sub(r"\D", "", b)
                for b in bagian_pipa
                if 5 <= len(re.sub(r"\D", "", b)) <= 20 and not re.search(r"[a-zA-Z]{3,}", b)
            ]
            kandidat_nama = [b for b in bagian_pipa if re.search(r"[a-zA-Z]{3,}", b)]
            if kandidat_nama:
                nama = kandidat_nama[0]
            if kandidat_angka:
                nis = kandidat_angka[0]
        else:
            match_angka = re.search(r"\b(\d{6,20})\b", baris_tanpa_no)
            if match_angka:
                nis = match_angka.group(1)
                nama_sisa = re.sub(r"\b\d{6,20}\b", "", baris_tanpa_no)
                nama_sisa = re.sub(r"[\(\)\[\]\:\-\/\|]+", " ", nama_sisa)
                nama_sisa = re.sub(r"\s{2,}", " ", nama_sisa).strip()
                if nama_sisa:
                    nama = nama_sisa

        nama_bersih = re.sub(r"^[\d\.\)\-\|\s]+", "", nama).strip()
        if nama_bersih:
            hasil.append({"nama": nama_bersih, "nis": bersihkan_nis(nis)})
    return hasil


def muat_data_absen_file(file_absen_obj) -> list[dict[str, str]]:
    if file_absen_obj is None:
        return []

    nama_file = file_absen_obj.name
    ext = nama_file.rsplit(".", 1)[-1].lower() if "." in nama_file else ""
    raw_bytes = file_absen_obj.getvalue()

    if ext in ("xlsx", "xls"):
        excel_data = pd.read_excel(io.BytesIO(raw_bytes), sheet_name=None, dtype=str)
        data_terkumpul: list[dict[str, str]] = []
        for _, df_sheet in excel_data.items():
            if df_sheet is None or df_sheet.empty:
                continue
            df_clean = df_sheet.dropna(how="all").fillna("")
            kol_nama = None
            kol_nis = None
            for col in df_clean.columns:
                c_low = str(col).strip().lower()
                if any(k in c_low for k in ("nama", "peserta", "siswa", "santri")) and kol_nama is None:
                    kol_nama = col
                if any(k in c_low for k in ("nis", "nisn", "no induk", "induk")) and kol_nis is None:
                    kol_nis = col

            if kol_nama is not None:
                for _, row in df_clean.iterrows():
                    nm = str(row[kol_nama]).strip()
                    if not nm or nm.lower() in ("nama", "nama siswa", "nama peserta", "nan"):
                        continue
                    nis_val = bersihkan_nis(str(row[kol_nis])) if kol_nis is not None else "-"
                    data_terkumpul.append({"nama": nm, "nis": nis_val})
            else:
                teks_baris = []
                for _, row in df_clean.iterrows():
                    vals = [str(v).strip() for v in row.tolist() if str(v).strip() and str(v).strip().lower() != "nan"]
                    if vals:
                        teks_baris.append(" | ".join(vals))
                data_terkumpul.extend(parse_absen_dari_teks("\n".join(teks_baris)))
        return data_terkumpul

    if ext == "csv":
        teks_csv = raw_bytes.decode("utf-8", errors="ignore")
        try:
            df_csv = pd.read_csv(io.StringIO(teks_csv), dtype=str).dropna(how="all").fillna("")
            kol_nama = None
            kol_nis = None
            for col in df_csv.columns:
                c_low = str(col).strip().lower()
                if any(k in c_low for k in ("nama", "peserta", "siswa", "santri")) and kol_nama is None:
                    kol_nama = col
                if any(k in c_low for k in ("nis", "nisn", "no induk", "induk")) and kol_nis is None:
                    kol_nis = col
            if kol_nama is not None:
                hasil_csv = []
                for _, row in df_csv.iterrows():
                    nm = str(row[kol_nama]).strip()
                    if not nm or nm.lower() in ("nama", "nama siswa", "nama peserta"):
                        continue
                    nis_val = bersihkan_nis(str(row[kol_nis])) if kol_nis is not None else "-"
                    hasil_csv.append({"nama": nm, "nis": nis_val})
                if hasil_csv:
                    return hasil_csv
        except Exception:
            pass
        return parse_absen_dari_teks(teks_csv)

    if ext == "docx":
        return parse_absen_dari_teks(ekstrak_teks_docx(raw_bytes))

    if ext == "pdf":
        return parse_absen_dari_teks(ekstrak_teks_pdf(raw_bytes))

    return parse_absen_dari_teks(raw_bytes.decode("utf-8", errors="ignore"))


def gabungkan_daftar_absen(*sumber_lists: list[dict[str, str]]) -> list[dict[str, str]]:
    gabungan: list[dict[str, str]] = []
    kunci_dilihat: set[str] = set()

    for daftar in sumber_lists:
        for item in daftar:
            k_norm = normalisasi_teks(item.get("nama", ""))
            if not k_norm:
                continue
            nis_item = bersihkan_nis(item.get("nis", "-"))
            if k_norm in kunci_dilihat:
                for g in gabungan:
                    if normalisasi_teks(g["nama"]) == k_norm and (g["nis"] in ("", "-")) and (nis_item != "-"):
                        g["nis"] = nis_item
                continue
            kunci_dilihat.add(k_norm)
            gabungan.append({"nama": item["nama"], "nis": nis_item})

    return gabungan


def parse_daftar_nama(teks_nama: str) -> list[str]:
    if not teks_nama or not teks_nama.strip():
        return []
    potongan = re.split(r"[\n,;]+", teks_nama)
    hasil = []
    for p in potongan:
        bersih = re.sub(r"^\d+[\.\)\-\s]+", "", p.strip())
        if bersih:
            hasil.append(bersih)
    return hasil


def cocokkan_nama_target(nama_terbaca: str, daftar_target: list[str]) -> tuple[bool, str]:
    if not daftar_target:
        return True, nama_terbaca

    nama_clean = normalisasi_teks(nama_terbaca)
    if not nama_clean or nama_clean == "tidak tercantum":
        return False, nama_terbaca

    for target in daftar_target:
        target_clean = normalisasi_teks(target)
        if not target_clean:
            continue
        if target_clean in nama_clean or nama_clean in target_clean:
            return True, target
        rasio = difflib.SequenceMatcher(None, nama_clean, target_clean).ratio()
        if rasio >= 0.68:
            return True, target

    return False, nama_terbaca


def cocokkan_ke_absen_lengkap(
    nama_terbaca: str,
    nis_terbaca: str,
    daftar_absen_lengkap: list[dict[str, str]],
) -> tuple[str, str, int]:
    nis_bersih_awal = bersihkan_nis(nis_terbaca)
    if not daftar_absen_lengkap:
        return nama_terbaca, nis_bersih_awal, 9999

    nama_clean = normalisasi_teks(nama_terbaca)
    nis_angka_awal = re.sub(r"\D", "", nis_bersih_awal)

    if len(nis_angka_awal) >= 5:
        for idx, item in enumerate(daftar_absen_lengkap):
            nis_absen_angka = re.sub(r"\D", "", item.get("nis", ""))
            if nis_absen_angka and nis_absen_angka == nis_angka_awal:
                return item["nama"], bersihkan_nis(item.get("nis") or nis_bersih_awal), idx

    if not nama_clean or nama_clean == "tidak tercantum":
        return nama_terbaca, nis_bersih_awal, 9999

    best_idx = 9999
    best_item: dict[str, str] | None = None
    best_score = 0.0
    token_terbaca = set(nama_clean.split())

    for idx, item in enumerate(daftar_absen_lengkap):
        absen_nama = item["nama"]
        absen_clean = normalisasi_teks(absen_nama)
        if not absen_clean:
            continue
        if absen_clean == nama_clean or absen_clean in nama_clean or nama_clean in absen_clean:
            nis_absen = bersihkan_nis(item.get("nis", "-"))
            nis_final = nis_absen if nis_absen != "-" else nis_bersih_awal
            return absen_nama, nis_final, idx

        skor_seq = difflib.SequenceMatcher(None, nama_clean, absen_clean).ratio()
        token_absen = set(absen_clean.split())
        skor_token = 0.0
        if token_terbaca and token_absen:
            cocok_kata = sum(
                1
                for t1 in token_terbaca
                if any(difflib.SequenceMatcher(None, t1, t2).ratio() >= 0.72 for t2 in token_absen)
            )
            skor_token = cocok_kata / max(len(token_terbaca), 1)

        skor_gabung = max(skor_seq, (skor_seq * 0.55 + skor_token * 0.45))
        if skor_gabung > best_score:
            best_score = skor_gabung
            best_idx = idx
            best_item = item

    if best_score >= 0.62 and best_item is not None:
        nis_absen = bersihkan_nis(best_item.get("nis", "-"))
        nis_final = nis_absen if nis_absen != "-" else nis_bersih_awal
        return best_item["nama"], nis_final, best_idx

    return nama_terbaca, nis_bersih_awal, 9999


def buat_excel_rapi(
    df: pd.DataFrame,
    sheet_title: str = "Rekap Nilai",
    kelas: str = "",
    tahun_ajaran: str = "",
    semester: str = "",
) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31] if sheet_title else "Rekap Nilai"

    total_kolom = max(1, len(df.columns))
    last_col_letter = get_column_letter(total_kolom)

    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = "MADRASAH ALIYAH"
    ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="067655")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 18

    ws.merge_cells(f"A2:{last_col_letter}2")
    ws["A2"] = "PONPES AR-RAHMAN DDI GALLA RAYA"
    ws["A2"].font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24

    ws.merge_cells(f"A3:{last_col_letter}3")
    ws["A3"] = "Jl. Pendidikan Galla Raya, Desa Coppo Tompong, Kec. Mandalle, Kab. Pangkep"
    ws["A3"].font = Font(name="Calibri", size=10, italic=True, color="475569")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 18

    thick_bottom = Side(border_style="medium", color="067655")
    for c_idx in range(1, total_kolom + 1):
        ws.cell(row=3, column=c_idx).border = Border(bottom=thick_bottom)

    ws.row_dimensions[4].height = 8

    ws["A5"] = "KELAS"
    ws["A5"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws["B5"] = f": {kelas}"
    ws["B5"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws.row_dimensions[5].height = 20

    ws["A6"] = "SEMESTER"
    ws["A6"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    info_sem_ta = f": {semester} ({tahun_ajaran})" if tahun_ajaran else f": {semester}"
    ws["B6"] = info_sem_ta
    ws["B6"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws.row_dimensions[6].height = 20

    ws.row_dimensions[7].height = 8

    start_table_row = 8
    headers_upper = [str(col).upper() for col in df.columns]
    for col_idx, h_text in enumerate(headers_upper, start=1):
        ws.cell(row=start_table_row, column=col_idx, value=h_text)

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="067655", end_color="067655", fill_type="solid")
    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx in range(1, total_kolom + 1):
        cell = ws.cell(row=start_table_row, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = cell_border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.row_dimensions[start_table_row].height = 26

    for idx_data, row_tuple in enumerate(df.itertuples(index=False, name=None), start=start_table_row + 1):
        max_lines_in_row = 1
        for col_idx, val in enumerate(row_tuple, start=1):
            cell = ws.cell(row=idx_data, column=col_idx, value=val)
            val_str = "" if val is None else str(val)
            col_name = headers_upper[col_idx - 1]

            if "NILAI" in col_name:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = "0"
            elif (
                "TOTAL POIN" in col_name
                or "STATUS" in col_name
                or col_name in ("NO", "NO.")
                or "NIS/NISN" in col_name
            ):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                if "NIS/NISN" in col_name:
                    cell.number_format = "@"
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            cell.font = Font(name="Calibri", size=11, bold=False, color="0F172A")
            cell.border = cell_border

            line_count = max(1, len(val_str.splitlines()))
            if line_count > max_lines_in_row:
                max_lines_in_row = line_count

        ws.row_dimensions[idx_data].height = max(22, max_lines_in_row * 18)

    for col_idx in range(1, total_kolom + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(start_table_row, ws.max_row + 1):
            v = ws.cell(row=row_idx, column=col_idx).value
            v_str = "" if v is None else str(v)
            longest_line = max((len(line) for line in v_str.splitlines()), default=0)
            if longest_line > max_len:
                max_len = longest_line
        ws.column_dimensions[col_letter].width = min(max(max_len + 5, 10), 85)

    ws.freeze_panes = f"A{start_table_row + 1}"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class SiswaAbsenAI(BaseModel):
    no_absen: int = Field(default=0, description="Nomor urut pada daftar hadir")
    nama_siswa: str = Field(description="Nama lengkap siswa sesuai daftar hadir")
    nisn: str = Field(default="-", description="Nomor NIS atau NISN siswa (hanya angka, atau '-' jika kosong)")


class HasilDeteksiDaftarHadirAI(BaseModel):
    memiliki_daftar_hadir: bool = Field(
        description="True jika dokumen/halaman ini memuat tabel atau daftar hadir/absen siswa beserta nama dan/atau NISN"
    )
    daftar_siswa: list[SiswaAbsenAI] = Field(default_factory=list)


class HasilNomor(BaseModel):
    nomor: int = Field(description="Nomor soal")
    jenis_soal: str = Field(description="Pilihan Ganda atau Essay")
    jawaban_peserta: str = Field(
        default="-",
        description="Opsi PG (A/B/C/D/E) atau ringkasan jawaban siswa",
    )
    kunci_jawaban: str = Field(default="-", description="Kunci/intisari jawaban benar")
    status: str = Field(
        description="Benar / Cocok, Cukup Mendekati, Kurang Cocok, Salah / Tidak Cocok, atau Perlu Cek Guru (Tulisan Samar)"
    )
    tulisan_jelas: bool = Field(
        default=True,
        description="False jika tulisan tangan atau gambar pada nomor ini samar, terpotong, atau sulit dibaca",
    )
    poin_didapat: float = Field(description="Poin yang diperoleh sesuai bobot soal tersebut")
    poin_maksimal: float = Field(description="Bobot poin maksimal untuk nomor soal tersebut")
    catatan_singkat: str = Field(description="Alasan penilaian atau keterangan jika tulisan samar")


class EvaluasiLembar(BaseModel):
    halaman_kosong: bool = Field(
        default=False,
        description="True jika halaman/dokumen ini adalah lembar daftar hadir saja, halaman kosong, buram total, atau tidak ada jawaban siswa",
    )
    nama_peserta: str = Field(default="Tidak tercantum", description="Nama siswa/peserta pada lembar jawaban ini")
    nis_nisn: str = Field(default="-", description="NIS atau NISN siswa yang dicocokkan dari daftar hadir/NISN, isi '-' jika tidak ada")
    ringkasan_umum: str = Field(description="Ringkasan singkat hasil pemeriksaan siswa ini")
    detail_soal: list[HasilNomor]
    total_poin_didapat: float
    total_poin_maksimal: float
    nilai_skala_100: float


class EvaluasiMultiPeserta(BaseModel):
    daftar_peserta: list[EvaluasiLembar] = Field(
        description="Daftar hasil evaluasi tiap siswa yang ditemukan pada lembar/bagian ini"
    )


st.set_page_config(
    page_title="Pemeriksa Soal - PONPES AR-RAHMAN DDI GALLA RAYA",
    page_icon="📝",
    layout="wide",
    initial_sidebar_state="expanded",
)

muat_semua_akun()

if "sudah_login" not in st.session_state:
    st.session_state["sudah_login"] = False
if "user_aktif" not in st.session_state:
    st.session_state["user_aktif"] = ""
if "api_key_input" not in st.session_state:
    st.session_state["api_key_input"] = muat_api_key_tersimpan()
if "hasil_evaluasi_tersimpan" not in st.session_state:
    st.session_state["hasil_evaluasi_tersimpan"] = []
if "absen_ai_resmi" not in st.session_state:
    st.session_state["absen_ai_resmi"] = []
if "auth_view" not in st.session_state:
    st.session_state["auth_view"] = "login"
if "login_prefill_id" not in st.session_state:
    st.session_state["login_prefill_id"] = ""
if "auth_banner_msg" not in st.session_state:
    st.session_state["auth_banner_msg"] = ""
if "reset_sent_msg" not in st.session_state:
    st.session_state["reset_sent_msg"] = ""
if "reset_sim_link" not in st.session_state:
    st.session_state["reset_sim_link"] = ""
if "active_reset_token" not in st.session_state:
    st.session_state["active_reset_token"] = ""
if "active_reset_email" not in st.session_state:
    st.session_state["active_reset_email"] = ""
if "pending_konfirmasi_email" not in st.session_state:
    st.session_state["pending_konfirmasi_email"] = ""
if "pending_konfirmasi_sim" not in st.session_state:
    st.session_state["pending_konfirmasi_sim"] = ""

kode_konf_url = st.query_params.get("konfirmasi", "")
if kode_konf_url:
    ok_k, msg_k, email_k = konfirmasi_akun_dengan_kode(str(kode_konf_url))
    st.query_params.clear()
    st.session_state["auth_view"] = "login"
    st.session_state["pending_konfirmasi_email"] = ""
    st.session_state["pending_konfirmasi_sim"] = ""
    if ok_k:
        st.session_state["login_prefill_id"] = email_k
        st.session_state["auth_banner_msg"] = msg_k
    else:
        st.session_state["auth_banner_msg"] = f"ERROR:{msg_k}"

token_reset_url = st.query_params.get("reset_token", "")
if token_reset_url:
    ok_t, msg_t, email_t = validasi_token_reset(str(token_reset_url))
    st.query_params.clear()
    if ok_t:
        st.session_state["active_reset_token"] = str(token_reset_url)
        st.session_state["active_reset_email"] = email_t
        st.session_state["auth_view"] = "new_password"
        st.session_state["auth_banner_msg"] = ""
    else:
        st.session_state["auth_view"] = "forgot"
        st.session_state["auth_banner_msg"] = f"ERROR:{msg_t}"


def tampilkan_halaman_login():
    st.markdown(
        """
        <style>
            @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

            html, body, [data-testid="stAppViewContainer"] {
                font-family: 'Plus Jakarta Sans', sans-serif !important;
                background:
                    radial-gradient(circle at 18% 35%, rgba(163, 230, 53, 0.22) 0%, transparent 28%),
                    radial-gradient(circle at 85% 78%, rgba(52, 211, 153, 0.24) 0%, transparent 32%),
                    linear-gradient(135deg, #067655 0%, #0E8A68 50%, #055E43 100%) !important;
            }

            [data-testid="stHeader"],
            #MainMenu,
            section[data-testid="stSidebar"] {
                display: none !important;
            }

            .block-container {
                padding-top: 2rem !important;
                padding-bottom: 2rem !important;
                max-width: 1100px !important;
            }

            .card-putih {
                background-color: #FFFFFF;
                border-radius: 18px;
                padding: 32px 30px 26px 30px;
                box-shadow: 0 20px 45px rgba(0, 0, 0, 0.22);
                border: 1px solid rgba(255, 255, 255, 0.85);
            }

            .judul-lupa {
                font-size: 26px;
                font-weight: 800;
                color: #0F172A;
                margin: 0 0 8px 0;
            }
            .subjudul-lupa {
                font-size: 14px;
                color: #475569;
                margin: 0 0 22px 0;
            }
            .label-field {
                font-size: 13.5px;
                font-weight: 600;
                color: #1E293B;
                margin-bottom: 6px;
            }
            .notif-terkirim {
                background-color: #F3E8FF;
                border: 1px solid #E9D5FF;
                color: #9D174D;
                border-radius: 8px;
                padding: 12px 14px;
                font-size: 13.5px;
                margin-bottom: 18px;
                line-height: 1.5;
            }

            div[data-testid="stForm"] {
                background-color: transparent !important;
                border: none !important;
                padding: 0 !important;
                box-shadow: none !important;
            }

            div[data-testid="stForm"] input {
                background-color: #EEF4FF !important;
                color: #0F172A !important;
                border: 1.5px solid #CBD5E1 !important;
                border-radius: 999px !important;
                padding: 11px 18px !important;
                font-size: 14px !important;
            }
            div[data-testid="stForm"] input:focus {
                border-color: #15803D !important;
                box-shadow: 0 0 0 3px rgba(21, 128, 61, 0.15) !important;
            }

            div[data-testid="stFormSubmitButton"] button {
                background-color: #15803D !important;
                color: #FFFFFF !important;
                font-weight: 700 !important;
                font-size: 15px !important;
                border-radius: 999px !important;
                padding: 11px 22px !important;
                border: none !important;
                margin-top: 8px !important;
                box-shadow: 0 6px 14px rgba(21, 128, 61, 0.25) !important;
            }
            div[data-testid="stFormSubmitButton"] button:hover {
                background-color: #166534 !important;
            }

            .link-kembali-wrap button {
                background: transparent !important;
                border: none !important;
                box-shadow: none !important;
                color: #15803D !important;
                font-weight: 700 !important;
                font-size: 14px !important;
                padding: 4px 8px !important;
            }
            .link-kembali-wrap button:hover {
                text-decoration: underline !important;
                background: transparent !important;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    view = st.session_state["auth_view"]
    _, col_tengah, _ = st.columns([1.15, 1.35, 1.15])

    with col_tengah:
        if st.session_state.get("auth_banner_msg"):
            msg_b = st.session_state["auth_banner_msg"]
            st.session_state["auth_banner_msg"] = ""
            if msg_b.startswith("ERROR:"):
                st.error(msg_b.replace("ERROR:", "", 1))
            else:
                st.success(msg_b)

        if view == "forgot":
            st.markdown('<div class="card-putih">', unsafe_allow_html=True)
            st.markdown('<div class="judul-lupa">Lupa Password?</div>', unsafe_allow_html=True)
            st.markdown('<div class="subjudul-lupa">Masukkan Email anda untuk reset password</div>', unsafe_allow_html=True)

            if st.session_state.get("reset_sent_msg"):
                st.markdown(
                    f'<div class="notif-terkirim">{st.session_state["reset_sent_msg"]}</div>',
                    unsafe_allow_html=True,
                )
                if st.session_state.get("reset_sim_link"):
                    st.caption(f"Mode uji coba (SMTP belum diatur) · Tautan reset: {st.session_state['reset_sim_link']}")
                    if st.button("🔗 Buka Halaman Buat Password Baru Sekarang", use_container_width=True):
                        tok = st.session_state["reset_sim_link"].split("reset_token=")[-1]
                        st.query_params["reset_token"] = tok
                        st.rerun()

            with st.form("form_lupa_password_email"):
                st.markdown('<div class="label-field">Email</div>', unsafe_allow_html=True)
                email_in = st.text_input(
                    "Email",
                    placeholder="Masukkan Email",
                    label_visibility="collapsed",
                )
                klik_kirim = st.form_submit_button("Kirim", use_container_width=True)

                if klik_kirim:
                    if not email_in.strip():
                        st.warning("Silakan masukkan alamat email Anda.")
                    else:
                        ok_r, msg_r, sim_link = buat_dan_kirim_link_reset(email_in)
                        if ok_r:
                            st.session_state["reset_sent_msg"] = msg_r
                            st.session_state["reset_sim_link"] = sim_link
                            st.rerun()
                        else:
                            st.session_state["reset_sent_msg"] = ""
                            st.session_state["reset_sim_link"] = ""
                            st.error(msg_r)

            st.markdown('<div class="link-kembali-wrap" style="text-align:center; margin-top:10px;">', unsafe_allow_html=True)
            if st.button("← Kembali Ke Halaman Login"):
                st.session_state["reset_sent_msg"] = ""
                st.session_state["reset_sim_link"] = ""
                st.session_state["auth_view"] = "login"
                st.rerun()
            st.markdown("</div></div>", unsafe_allow_html=True)

        elif view == "new_password":
            st.markdown('<div class="card-putih">', unsafe_allow_html=True)
            st.markdown('<div class="judul-lupa">Buat Password Baru</div>', unsafe_allow_html=True)
            st.markdown(
                '<div class="subjudul-lupa">Kami menerima permintaan reset password. Silakan masukkan password baru anda!</div>',
                unsafe_allow_html=True,
            )

            with st.form("form_buat_password_baru"):
                st.markdown('<div class="label-field">Email</div>', unsafe_allow_html=True)
                st.text_input(
                    "Email",
                    value=st.session_state.get("active_reset_email", ""),
                    disabled=True,
                    label_visibility="collapsed",
                )
                st.markdown('<div class="label-field" style="margin-top:10px;">Password Baru</div>', unsafe_allow_html=True)
                pass_baru = st.text_input(
                    "Password Baru",
                    type="password",
                    placeholder="Masukkan Password Baru",
                    label_visibility="collapsed",
                )
                st.markdown('<div class="label-field" style="margin-top:10px;">Konfirmasi Password</div>', unsafe_allow_html=True)
                pass_konf = st.text_input(
                    "Konfirmasi Password",
                    type="password",
                    placeholder="Konfirmasi password",
                    label_visibility="collapsed",
                )
                klik_ubah = st.form_submit_button("Ubah Password", use_container_width=True)

                if klik_ubah:
                    if pass_baru != pass_konf:
                        st.error("Password baru dan konfirmasi password tidak sama.")
                    else:
                        ok_s, msg_s, email_s = simpan_password_baru_by_token(
                            st.session_state.get("active_reset_token", ""),
                            pass_baru,
                        )
                        if ok_s:
                            st.session_state["active_reset_token"] = ""
                            st.session_state["active_reset_email"] = ""
                            st.session_state["reset_sent_msg"] = ""
                            st.session_state["reset_sim_link"] = ""
                            st.session_state["login_prefill_id"] = email_s
                            st.session_state["auth_banner_msg"] = msg_s
                            st.session_state["auth_view"] = "login"
                            st.rerun()
                        else:
                            st.error(msg_s)

            st.markdown('<div class="link-kembali-wrap" style="text-align:center; margin-top:10px;">', unsafe_allow_html=True)
            if st.button("← Kembali Ke Halaman Login"):
                st.session_state["active_reset_token"] = ""
                st.session_state["active_reset_email"] = ""
                st.session_state["auth_view"] = "login"
                st.rerun()
            st.markdown("</div></div>", unsafe_allow_html=True)

        elif view == "register":
            st.markdown('<div class="card-putih">', unsafe_allow_html=True)
            st.markdown('<div class="judul-lupa">Daftar Akun Baru</div>', unsafe_allow_html=True)
            st.markdown('<div class="subjudul-lupa">Buat username, daftarkan email aktif, dan atur password</div>', unsafe_allow_html=True)

            if st.session_state.get("pending_konfirmasi_email"):
                email_p = st.session_state["pending_konfirmasi_email"]
                sim_p = st.session_state.get("pending_konfirmasi_sim", "")
                st.info(f"Konfirmasi email untuk **{email_p}** agar akun aktif dan bisa digunakan.")
                if sim_p:
                    kode_sim, link_sim = sim_p.split("|", 1)
                    st.caption(f"Kode konfirmasi uji coba: **{kode_sim}**")
                    if st.button("🔗 Klik Link Konfirmasi Email & Ke Halaman Login", use_container_width=True):
                        tok_k = link_sim.split("konfirmasi=")[-1]
                        st.query_params["konfirmasi"] = tok_k
                        st.rerun()

                with st.form("form_konfirmasi_kode_daftar"):
                    kode_in = st.text_input("Kode Konfirmasi Email", placeholder="Masukkan 6 digit kode konfirmasi")
                    klik_konf = st.form_submit_button("Konfirmasi & Ke Halaman Login", use_container_width=True)
                    if klik_konf:
                        ok_c, msg_c, em_c = konfirmasi_akun_dengan_kode(kode_in)
                        if ok_c:
                            st.session_state["pending_konfirmasi_email"] = ""
                            st.session_state["pending_konfirmasi_sim"] = ""
                            st.session_state["login_prefill_id"] = em_c or email_p
                            st.session_state["auth_banner_msg"] = msg_c
                            st.session_state["auth_view"] = "login"
                            st.rerun()
                        else:
                            st.error(msg_c)
            else:
                with st.form("form_daftar_akun_baru"):
                    st.markdown('<div class="label-field">Username</div>', unsafe_allow_html=True)
                    u_reg = st.text_input("Username", placeholder="Masukkan username", label_visibility="collapsed")
                    st.markdown('<div class="label-field" style="margin-top:8px;">Email</div>', unsafe_allow_html=True)
                    e_reg = st.text_input("Email", placeholder="Masukkan email aktif", label_visibility="collapsed")
                    st.markdown('<div class="label-field" style="margin-top:8px;">Password</div>', unsafe_allow_html=True)
                    p_reg = st.text_input("Password", type="password", placeholder="Minimal 6 karakter", label_visibility="collapsed")
                    st.markdown('<div class="label-field" style="margin-top:8px;">Konfirmasi Password</div>', unsafe_allow_html=True)
                    p_reg2 = st.text_input("Konfirmasi Password", type="password", placeholder="Ulangi password", label_visibility="collapsed")
                    klik_reg = st.form_submit_button("Daftar & Kirim Email Konfirmasi", use_container_width=True)

                    if klik_reg:
                        if not u_reg.strip() or not e_reg.strip() or not p_reg:
                            st.warning("Semua kolom pendaftaran wajib diisi.")
                        elif p_reg != p_reg2:
                            st.error("Konfirmasi password tidak sama.")
                        else:
                            ok_d, msg_d, sim_d = buat_akun_menunggu_konfirmasi(u_reg, e_reg, p_reg)
                            if ok_d:
                                st.session_state["pending_konfirmasi_email"] = e_reg.strip().lower()
                                st.session_state["pending_konfirmasi_sim"] = sim_d
                                st.session_state["auth_banner_msg"] = msg_d
                                st.rerun()
                            else:
                                st.error(msg_d)

            st.markdown('<div class="link-kembali-wrap" style="text-align:center; margin-top:10px;">', unsafe_allow_html=True)
            if st.button("← Kembali Ke Halaman Login"):
                st.session_state["auth_view"] = "login"
                st.rerun()
            st.markdown("</div></div>", unsafe_allow_html=True)

        else:
            st.markdown('<div class="card-putih">', unsafe_allow_html=True)
            st.markdown('<div class="judul-lupa">Masuk Ke Sistem</div>', unsafe_allow_html=True)
            st.markdown('<div class="subjudul-lupa">PONPES AR-RAHMAN DDI GALLA RAYA · Kec. Mandalle</div>', unsafe_allow_html=True)

            with st.form("form_login_utama"):
                st.markdown('<div class="label-field">Username atau Email</div>', unsafe_allow_html=True)
                id_login = st.text_input(
                    "Username atau Email",
                    value=st.session_state.get("login_prefill_id", ""),
                    placeholder="Masukkan username atau email",
                    label_visibility="collapsed",
                )
                st.markdown('<div class="label-field" style="margin-top:8px;">Password</div>', unsafe_allow_html=True)
                pw_login = st.text_input(
                    "Password",
                    type="password",
                    placeholder="Masukkan password",
                    label_visibility="collapsed",
                )
                klik_login = st.form_submit_button("Masuk", use_container_width=True)

                if klik_login:
                    ok_l, user_l, err_l = verifikasi_login_pengguna(id_login, pw_login)
                    if ok_l:
                        st.session_state["sudah_login"] = True
                        st.session_state["user_aktif"] = user_l
                        st.session_state["login_prefill_id"] = ""
                        st.rerun()
                    else:
                        st.error(err_l)

            c_lupa, c_daftar = st.columns(2)
            with c_lupa:
                st.markdown('<div class="link-kembali-wrap">', unsafe_allow_html=True)
                if st.button("Lupa Password?"):
                    st.session_state["reset_sent_msg"] = ""
                    st.session_state["reset_sim_link"] = ""
                    st.session_state["auth_view"] = "forgot"
                    st.rerun()
                st.markdown("</div>", unsafe_allow_html=True)
            with c_daftar:
                st.markdown('<div class="link-kembali-wrap" style="text-align:right;">', unsafe_allow_html=True)
                if st.button("Daftar Akun Baru"):
                    st.session_state["auth_view"] = "register"
                    st.rerun()
                st.markdown("</div>", unsafe_allow_html=True)

            st.markdown("</div>", unsafe_allow_html=True)


if not st.session_state["sudah_login"]:
    tampilkan_halaman_login()
    st.stop()

st.markdown(
    """
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

        html, body, [data-testid="stAppViewContainer"], .stMarkdown {
            font-family: 'Plus Jakarta Sans', sans-serif;
        }

        [data-testid="stAppViewContainer"] {
            background-color: #F4F7F6 !important;
        }

        [data-testid="stAppViewContainer"] label,
        [data-testid="stAppViewContainer"] .stMarkdown p,
        [data-testid="stAppViewContainer"] [data-testid="stWidgetLabel"] p,
        [data-testid="stAppViewContainer"] .stProgress p {
            color: #0F172A !important;
            opacity: 1 !important;
        }

        [data-testid="stHeader"],
        #MainMenu {
            display: none !important;
        }

        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #0E8A68 0%, #065F46 100%) !important;
            border-right: 1px solid #064E3B;
        }
        section[data-testid="stSidebar"] label,
        section[data-testid="stSidebar"] p,
        section[data-testid="stSidebar"] h1,
        section[data-testid="stSidebar"] h2,
        section[data-testid="stSidebar"] h3,
        section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p {
            color: #FFFFFF !important;
        }
        section[data-testid="stSidebar"] div[data-baseweb="select"] > div,
        section[data-testid="stSidebar"] div[data-baseweb="input"] > div,
        section[data-testid="stSidebar"] input,
        section[data-testid="stSidebar"] textarea {
            background-color: #044E3A !important;
            color: #FFFFFF !important;
            border: 1.5px solid #6EE7B7 !important;
            border-radius: 8px !important;
        }
        section[data-testid="stSidebar"] div[data-baseweb="select"] span,
        section[data-testid="stSidebar"] div[data-baseweb="select"] div {
            color: #FFFFFF !important;
        }
        section[data-testid="stSidebar"] div[data-baseweb="select"] svg {
            fill: #FFFFFF !important;
        }
        section[data-testid="stSidebar"] button {
            background-color: #044E3A !important;
            color: #FFFFFF !important;
            border: 1.5px solid #6EE7B7 !important;
        }
        section[data-testid="stSidebar"] button:hover {
            background-color: #DC2626 !important;
            border-color: #FCA5A5 !important;
        }

        ul[data-baseweb="menu"] {
            background-color: #044E3A !important;
            border: 1px solid #6EE7B7 !important;
        }
        ul[data-baseweb="menu"] li {
            color: #FFFFFF !important;
        }
        ul[data-baseweb="menu"] li:hover {
            background-color: #0D8A68 !important;
            color: #FFFFFF !important;
        }

        .sidebar-periode {
            background: rgba(255, 255, 255, 0.14);
            border: 1px solid rgba(255, 255, 255, 0.28);
            border-radius: 10px;
            padding: 10px 12px;
            margin-bottom: 14px;
            font-size: 12px;
            line-height: 1.5;
            color: #FFFFFF;
        }

        .topbar-box {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            padding: 12px 18px;
            margin-bottom: 16px;
            display: flex;
            align-items: center;
            justify-content: space-between;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
        }
        .topbar-brand {
            font-weight: 800;
            font-size: 16px;
            color: #067655;
        }
        .topbar-badge {
            background: #ECFDF5;
            color: #065F46;
            border: 1px solid #A7F3D0;
            padding: 4px 12px;
            border-radius: 999px;
            font-size: 12px;
            font-weight: 700;
        }

        .banner-profil {
            background: linear-gradient(120deg, #0D8A68 0%, #05684D 100%);
            color: #FFFFFF;
            border-radius: 14px;
            padding: 20px 24px;
            margin-bottom: 18px;
            box-shadow: 0 6px 16px rgba(6, 118, 85, 0.18);
        }
        .banner-top {
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            align-items: center;
            gap: 12px;
        }
        .banner-title {
            font-size: 21px;
            font-weight: 800;
            margin: 0;
            letter-spacing: 0.3px;
            color: #FFFFFF;
        }
        .banner-sub {
            font-size: 12.5px;
            color: #D1FAE5;
            margin: 3px 0 0 0;
        }
        .banner-pill {
            background: #F59E0B;
            color: #FFFFFF;
            font-weight: 700;
            font-size: 12px;
            padding: 5px 14px;
            border-radius: 999px;
        }
        .banner-meta {
            display: grid;
            grid-template-columns: repeat(4, minmax(120px, 1fr));
            gap: 12px;
            margin-top: 16px;
            padding-top: 14px;
            border-top: 1px solid rgba(255, 255, 255, 0.22);
            font-size: 12px;
        }
        .banner-meta-label {
            color: #A7F3D0;
            font-size: 11px;
            display: block;
        }
        .banner-meta-val {
            color: #FFFFFF;
            font-weight: 700;
            font-size: 13px;
        }

        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(4, minmax(150px, 1fr));
            gap: 14px;
            margin-bottom: 18px;
        }
        .kpi-card {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            padding: 16px;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
            display: flex;
            justify-content: space-between;
            align-items: center;
        }
        .kpi-title {
            font-size: 12px;
            color: #475569;
            font-weight: 600;
            margin-bottom: 4px;
        }
        .kpi-num {
            font-size: 24px;
            font-weight: 800;
            color: #0F172A;
            line-height: 1.1;
        }
        .kpi-hint {
            font-size: 11px;
            color: #64748B;
            margin-top: 4px;
        }
        .kpi-icon {
            width: 40px;
            height: 40px;
            border-radius: 10px;
            background: #ECFDF5;
            color: #067655;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 18px;
            font-weight: 700;
        }

        .section-card {
            background: #FFFFFF;
            padding: 20px;
            border-radius: 12px;
            border: 1px solid #E2E8F0;
            margin-bottom: 18px;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
        }

        button[kind="primary"] {
            background-color: #067655 !important;
            color: #FFFFFF !important;
            font-weight: 700 !important;
            border-radius: 8px !important;
            border: 1px solid #055E43 !important;
        }
        button[kind="primary"]:hover {
            background-color: #055E43 !important;
        }

        button[kind="secondary"] {
            background-color: #FFFFFF !important;
            color: #0F172A !important;
            font-weight: 700 !important;
            border-radius: 6px !important;
            border: 1px solid #CBD5E1 !important;
        }
        button[kind="secondary"]:hover {
            background-color: #ECFDF5 !important;
            border-color: #067655 !important;
            color: #067655 !important;
        }

        .nomor-ljk {
            font-weight: 700;
            font-size: 13px;
            color: #0F172A;
            padding-top: 6px;
            text-align: right;
        }

        .daftar-title {
            color: #065F46;
            font-size: 18px;
            font-weight: 800;
            margin-top: 10px;
            margin-bottom: 12px;
            border-bottom: 2px solid #E2E8F0;
            padding-bottom: 6px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

ta_otomatis, sem_otomatis = deteksi_periode_otomatis()

with st.sidebar:
    st.markdown("### PEMERIKSA SOAL")

    mode_periode = st.selectbox(
        "Mode Tahun & Semester:",
        options=["Otomatis", "Manual"],
        index=0,
    )

    if mode_periode == "Manual":
        tahun_ajaran_aktif = st.selectbox(
            "Tahun Ajaran:",
            options=["2025/2026", "2026/2027", "2027/2028", "2028/2029"],
            index=1 if ta_otomatis == "2026/2027" else 0,
        )
        semester_aktif = st.selectbox(
            "Semester:",
            options=["1 (Ganjil)", "2 (Genap)"],
            index=0 if "1" in sem_otomatis else 1,
        )
    else:
        tahun_ajaran_aktif = ta_otomatis
        semester_aktif = sem_otomatis

    st.markdown(
        f"""
        <div class="sidebar-periode">
            <strong>Pengguna:</strong> {st.session_state["user_aktif"]}<br>
            <strong>Tahun Ajaran:</strong> {tahun_ajaran_aktif}<br>
            <strong>Semester:</strong> {semester_aktif}<br>
            <strong>Lembaga:</strong> PONPES AR-RAHMAN DDI GALLA RAYA
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("**Kelas / Sheet:**")
    kelas_pilihan = st.selectbox(
        "Pilih Kelas",
        options=[
            "X ALJAZAIR",
            "X AZZAHRAWI",
            "XI ALFARABY",
            "XI ALKHAWARIZMI",
            "XII IBNU SINA",
            "XII ALBIRUNI",
        ],
        label_visibility="collapsed",
    )

    st.markdown("**Bentuk Soal:**")
    bentuk_soal = st.selectbox(
        "Bentuk Soal",
        options=[
            "Essay Saja",
            "Pilihan Ganda Saja",
            "Campuran (Pilihan Ganda + Essay)",
        ],
        label_visibility="collapsed",
    )

    st.markdown("**Sumber Penilaian:**")
    sumber_jawaban = st.selectbox(
        "Sumber Jawaban",
        options=["AI Otomatis + Koreksi Manual", "Manual Penuh (Tanpa AI)"],
        label_visibility="collapsed",
    )

    if "AI" in sumber_jawaban:
        st.markdown("**Model AI:**")
        model_name = st.selectbox(
            "Pilih Model AI",
            options=["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-3.5-flash-lite"],
            label_visibility="collapsed",
        )
        st.markdown("**Mode Penilaian:**")
        toleransi_mode = st.selectbox(
            "Mode Penilaian",
            options=["Toleran (Mendekati Inti & Tulisan Samar)", "Ketat (Tepat Konsep)"],
            label_visibility="collapsed",
        )
    else:
        model_name = "gemini-2.5-flash"
        toleransi_mode = "Manual"

    st.markdown("---")
    if st.button("🚪 Keluar (Logout)", use_container_width=True):
        st.session_state["sudah_login"] = False
        st.session_state["user_aktif"] = ""
        st.rerun()

st.markdown(
    f"""
    <div class="topbar-box">
        <div class="topbar-brand">📝 ASISTEN KOREKSI & REKAP NILAI</div>
        <div class="topbar-badge">Kelas Aktif: {kelas_pilihan} · {tahun_ajaran_aktif}</div>
    </div>
    """,
    unsafe_allow_html=True,
)

if "jumlah_soal_state" not in st.session_state:
    st.session_state["jumlah_soal_state"] = 5

jumlah_soal = int(st.session_state["jumlah_soal_state"])
for i in range(1, 61):
    if f"poin_soal_{i}" not in st.session_state:
        st.session_state[f"poin_soal_{i}"] = 20.0

total_bobot_diatur = sum(float(st.session_state[f"poin_soal_{i}"]) for i in range(1, jumlah_soal + 1))

hasil_tersimpan_awal = st.session_state.get("hasil_evaluasi_tersimpan", [])
jumlah_peserta_terperiksa = sum(1 for item in hasil_tersimpan_awal if item.get("data"))
nilai_list_awal = []
for item in hasil_tersimpan_awal:
    d_item = item.get("data")
    if d_item:
        det = d_item.get("detail_soal", [])
        td = sum(float(x.get("poin_didapat", 0)) for x in det)
        tm = sum(float(x.get("poin_maksimal", 0)) for x in det)
        nilai_list_awal.append(round((td / tm) * 100) if tm > 0 else 0)
rata_rata_nilai = f"{sum(nilai_list_awal) / len(nilai_list_awal):.1f}" if nilai_list_awal else "-"

st.markdown(
    f"""
    <div class="banner-profil">
        <div class="banner-top">
            <div>
                <h1 class="banner-title">PONPES AR-RAHMAN DDI GALLA RAYA</h1>
                <p class="banner-sub">Jl. Pendidikan Galla Raya, Desa Coppo Tompong, Kec. Mandalle, Kab. Pangkep</p>
            </div>
            <div class="banner-pill">{sumber_jawaban}</div>
        </div>
        <div class="banner-meta">
            <div>
                <span class="banner-meta-label">KELAS / ROMBEL</span>
                <span class="banner-meta-val">{kelas_pilihan}</span>
            </div>
            <div>
                <span class="banner-meta-label">TAHUN & SEMESTER</span>
                <span class="banner-meta-val">{tahun_ajaran_aktif} · {semester_aktif}</span>
            </div>
            <div>
                <span class="banner-meta-label">FORMAT DIDUKUNG</span>
                <span class="banner-meta-val">DOCX, PDF, JPG, PNG, XLSX</span>
            </div>
            <div>
                <span class="banner-meta-label">TOTAL BOBOT MAKSIMAL</span>
                <span class="banner-meta-val">{total_bobot_diatur:g} Poin</span>
            </div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    f"""
    <div class="kpi-grid">
        <div class="kpi-card">
            <div>
                <div class="kpi-title">Total Soal</div>
                <div class="kpi-num">{jumlah_soal}</div>
                <div class="kpi-hint">Nomor 1 s.d. {jumlah_soal}</div>
            </div>
            <div class="kpi-icon">#</div>
        </div>
        <div class="kpi-card">
            <div>
                <div class="kpi-title">Total Poin Maksimal</div>
                <div class="kpi-num">{total_bobot_diatur:g}</div>
                <div class="kpi-hint">Skala konversi 0 - 100</div>
            </div>
            <div class="kpi-icon">∑</div>
        </div>
        <div class="kpi-card">
            <div>
                <div class="kpi-title">Peserta Terperiksa</div>
                <div class="kpi-num">{jumlah_peserta_terperiksa}</div>
                <div class="kpi-hint">Siap rekap Excel (.xlsx)</div>
            </div>
            <div class="kpi-icon">✓</div>
        </div>
        <div class="kpi-card">
            <div>
                <div class="kpi-title">Rata-Rata Nilai</div>
                <div class="kpi-num">{rata_rata_nilai}</div>
                <div class="kpi-hint">Berdasarkan hasil aktif</div>
            </div>
            <div class="kpi-icon">★</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown('<div class="section-card">', unsafe_allow_html=True)
st.markdown('<div class="daftar-title">⚙️ Konfigurasi Soal, Kunci PG & Bobot Poin</div>', unsafe_allow_html=True)

jumlah_soal = int(
    st.number_input(
        "Total Soal:",
        min_value=1,
        max_value=60,
        value=int(st.session_state["jumlah_soal_state"]),
        step=1,
    )
)
st.session_state["jumlah_soal_state"] = jumlah_soal

jumlah_pg = 0
jumlah_essay = 0
opsi_huruf = ["A", "B", "C", "D"]

if bentuk_soal == "Pilihan Ganda Saja":
    jumlah_pg = jumlah_soal
    c_opsi, c_info = st.columns([1.5, 3.5])
    with c_opsi:
        jumlah_opsi = st.selectbox("Jumlah Opsi PG:", options=["4 Opsi (A - D)", "5 Opsi (A - E)"], index=0)
        opsi_huruf = ["A", "B", "C", "D"] if "4" in jumlah_opsi else ["A", "B", "C", "D", "E"]
    with c_info:
        st.info(f"Mode **Pilihan Ganda Saja**: Nomor **1 – {jumlah_pg}** ({', '.join(opsi_huruf)}).")
elif bentuk_soal == "Campuran (Pilihan Ganda + Essay)":
    c_pg, c_opsi, c_info = st.columns([1.3, 1.5, 2.5])
    with c_pg:
        jumlah_pg = int(
            st.number_input(
                "Jumlah Soal PG (mulai No. 1):",
                min_value=1,
                max_value=max(1, jumlah_soal - 1) if jumlah_soal > 1 else 1,
                value=min(3, max(1, jumlah_soal - 1)),
                step=1,
            )
        )
    with c_opsi:
        jumlah_opsi = st.selectbox("Jumlah Opsi PG:", options=["4 Opsi (A - D)", "5 Opsi (A - E)"], index=0)
        opsi_huruf = ["A", "B", "C", "D"] if "4" in jumlah_opsi else ["A", "B", "C", "D", "E"]
    jumlah_essay = max(0, jumlah_soal - jumlah_pg)
    with c_info:
        st.info(f"Nomor **1 – {jumlah_pg}** = PG · Nomor **{jumlah_pg + 1} – {jumlah_soal}** = Essay ({jumlah_essay} soal).")
else:
    jumlah_essay = jumlah_soal

kunci_pg_dict: dict[int, str] = {}
if jumlah_pg > 0:
    st.markdown("---")
    st.markdown("**Kunci Jawaban Pilihan Ganda:**")
    for no_pg in range(1, jumlah_pg + 1):
        if f"kunci_pg_{no_pg}" not in st.session_state:
            st.session_state[f"kunci_pg_{no_pg}"] = ""

    c_cepat1, c_cepat2, c_cepat3 = st.columns([2.2, 1.2, 1.2])
    with c_cepat1:
        kunci_string = st.text_input(
            "Isi cepat kunci PG berurutan:",
            placeholder="Contoh: A, B, C, D",
        )
    with c_cepat2:
        st.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
        if st.button("Terapkan Urutan Kunci", type="primary"):
            bersih = [ch for ch in kunci_string.upper() if ch in opsi_huruf]
            for idx_h, huruf in enumerate(bersih[:jumlah_pg], start=1):
                st.session_state[f"kunci_pg_{idx_h}"] = huruf
            st.rerun()
    with c_cepat3:
        st.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
        if st.button("Reset Kunci PG"):
            for no_pg in range(1, jumlah_pg + 1):
                st.session_state[f"kunci_pg_{no_pg}"] = ""
            st.rerun()

    jumlah_kolom_ljk = 3 if jumlah_pg >= 15 else (2 if jumlah_pg >= 6 else 1)
    per_kolom = (jumlah_pg + jumlah_kolom_ljk - 1) // jumlah_kolom_ljk
    kolom_utama = st.columns(jumlah_kolom_ljk)

    for k_idx in range(jumlah_kolom_ljk):
        start_num = k_idx * per_kolom + 1
        end_num = min(jumlah_pg, (k_idx + 1) * per_kolom)
        with kolom_utama[k_idx]:
            for no_pg in range(start_num, end_num + 1):
                terpilih = st.session_state.get(f"kunci_pg_{no_pg}", "")
                row_ljk = st.columns([0.8] + [1.0] * len(opsi_huruf))
                with row_ljk[0]:
                    st.markdown(f"<div class='nomor-ljk'>{no_pg}.</div>", unsafe_allow_html=True)
                for idx_opt, huruf in enumerate(opsi_huruf):
                    with row_ljk[idx_opt + 1]:
                        is_selected = terpilih == huruf
                        label_btn = f"✓ {huruf}" if is_selected else huruf
                        if st.button(
                            label_btn,
                            key=f"btn_ljk_{no_pg}_{huruf}",
                            type="primary" if is_selected else "secondary",
                            use_container_width=True,
                        ):
                            st.session_state[f"kunci_pg_{no_pg}"] = "" if is_selected else huruf
                            st.rerun()

    for no_pg in range(1, jumlah_pg + 1):
        kunci_pg_dict[no_pg] = st.session_state.get(f"kunci_pg_{no_pg}", "")

st.markdown("---")
st.markdown("**Bobot Poin Tiap Nomor Soal:**")
c_def, c_koma, c_btn = st.columns([1.2, 2.2, 1.3])
with c_def:
    bobot_seragam = st.number_input("Poin seragam:", min_value=0.5, max_value=500.0, value=20.0, step=0.5)
with c_koma:
    daftar_koma = st.text_input("Atau daftar poin dipisah koma:", placeholder="Contoh: 20, 20, 20, 20, 20")
with c_btn:
    st.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
    if st.button("Terapkan Poin Seragam", type="primary"):
        for i in range(1, jumlah_soal + 1):
            st.session_state[f"poin_soal_{i}"] = float(bobot_seragam)
        st.rerun()

if daftar_koma.strip():
    try:
        angka_list = [float(x.strip()) for x in daftar_koma.split(",") if x.strip()]
        if angka_list and st.button("Terapkan Daftar Koma"):
            for idx_k, val_k in enumerate(angka_list[:jumlah_soal], start=1):
                st.session_state[f"poin_soal_{idx_k}"] = float(val_k)
            st.rerun()
    except ValueError:
        st.caption("Format koma tidak valid.")

bobot_per_nomor: dict[int, float] = {}
cols_per_row = 6
for start_no in range(1, jumlah_soal + 1, cols_per_row):
    row_cols = st.columns(cols_per_row)
    for offset in range(cols_per_row):
        no_soal = start_no + offset
        if no_soal <= jumlah_soal:
            tag_jenis = "PG" if no_soal <= jumlah_pg else "Essay"
            with row_cols[offset]:
                val_poin = st.number_input(
                    f"No {no_soal} ({tag_jenis})",
                    min_value=0.5,
                    max_value=500.0,
                    step=0.5,
                    key=f"poin_soal_{no_soal}",
                )
                bobot_per_nomor[no_soal] = float(val_poin)

total_bobot_diatur = sum(bobot_per_nomor.values())
st.caption(f"Total bobot maksimal ({jumlah_soal} soal): **{total_bobot_diatur:g} poin**")
st.markdown("</div>", unsafe_allow_html=True)

st.markdown('<div class="section-card">', unsafe_allow_html=True)
st.markdown('<div class="daftar-title">📂 Upload Lembar Jawaban, Kunci & Deteksi NISN Otomatis oleh AI</div>', unsafe_allow_html=True)

MIME_MAP = {
    "pdf": "application/pdf",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "png": "image/png",
    "webp": "image/webp",
    "txt": "text/plain",
}

mode_isi_pdf = "1 File = 1 Peserta"
halaman_per_batch = 1
target_nama_input = ""
daftar_absen_input = ""
file_absen = None

if "AI" in sumber_jawaban:
    c_mode, c_batch, c_filter = st.columns([2.0, 1.0, 2.2])
    with c_mode:
        mode_isi_pdf = st.selectbox(
            "Struktur Isi File PDF / Upload:",
            options=[
                "1 PDF = Banyak Siswa (Otomatis Periksa per Halaman/Siswa)",
                "1 File = 1 Peserta",
            ],
        )
    with c_batch:
        halaman_per_batch = int(
            st.number_input(
                "Halaman / Proses:",
                min_value=1,
                max_value=5,
                value=1,
                step=1,
                disabled=("1 File = 1 Peserta" in mode_isi_pdf),
            )
        )
    with c_filter:
        target_nama_input = st.text_input(
            "Filter Nama Peserta Tertentu (Opsional):",
            placeholder="Contoh: Muhammad Arya, Sartika",
        )

    st.markdown("---")
    c_api, c_kunci_file, c_file = st.columns([1.1, 1.3, 1.4])

    with c_api:
        st.markdown("**1. Gemini API Key:**")
        api_key = st.text_input(
            "API Key",
            key="api_key_input",
            type="password",
            placeholder="Tempel API Key...",
            label_visibility="collapsed",
        )
        b_simpan, b_hapus = st.columns(2)
        with b_simpan:
            if st.button("Simpan Key", type="primary"):
                if api_key.strip():
                    simpan_api_key(api_key)
                    st.success("Tersimpan.")
                else:
                    st.warning("Isi dulu.")
        with b_hapus:
            if st.button("Hapus Key"):
                hapus_api_key()
                st.session_state["api_key_input"] = ""
                st.rerun()

    with c_kunci_file:
        st.markdown("**2. Upload File Kunci Jawaban (Opsional):**")
        file_kunci = st.file_uploader(
            "Upload kunci (DOCX, PDF, JPG, PNG, TXT)",
            type=["docx", "pdf", "jpg", "jpeg", "png", "webp", "txt"],
            accept_multiple_files=False,
            key="uploader_kunci",
            label_visibility="collapsed",
        )
        if file_kunci:
            st.success(f"Kunci aktif: **{file_kunci.name}**")
        kunci_atau_rubrik = st.text_area(
            "Kunci / Rubrik Teks Singkat:",
            placeholder="Ringkasan kunci essay atau catatan guru...",
            height=75,
        )

    with c_file:
        st.markdown("**3. Upload Lembar Jawaban Siswa:**")
        uploaded_files = st.file_uploader(
            "Upload lembar jawaban (DOCX, PDF, JPG, PNG, WEBP)",
            type=["docx", "pdf", "jpg", "jpeg", "png", "webp"],
            accept_multiple_files=True,
            key="uploader_siswa",
            label_visibility="collapsed",
        )
        if uploaded_files:
            st.info(f"**{len(uploaded_files)} file** siap diperiksa · AI akan mendeteksi & mengisi NISN otomatis.")

    with st.expander("📋 File Absen Tambahan / Manual (Opsional jika belum ada di PDF)", expanded=False):
        a_col1, a_col2 = st.columns([1.4, 1.6])
        with a_col1:
            file_absen = st.file_uploader(
                "Upload file absen (XLSX, XLS, CSV, DOCX, PDF, TXT):",
                type=["xlsx", "xls", "csv", "docx", "pdf", "txt"],
                accept_multiple_files=False,
                key="uploader_absen",
            )
        with a_col2:
            daftar_absen_input = st.text_area(
                "Atau tempel daftar nama & NIS/NISN:",
                placeholder="1. Muhammad Arya Dwi Anugrah | 0087362329",
                height=90,
            )

    daftar_absen_lengkap = gabungkan_daftar_absen(
        muat_data_absen_file(file_absen),
        parse_absen_dari_teks(daftar_absen_input),
        st.session_state.get("absen_ai_resmi", []),
    )
    daftar_target_nama = parse_daftar_nama(target_nama_input)

    if daftar_absen_lengkap:
        st.success(f"NISN & Daftar Hadir AI aktif: **{len(daftar_absen_lengkap)} siswa** siap diisikan otomatis ke rekap & Excel.")
        with st.expander("Lihat daftar Nama & NISN hasil deteksi AI"):
            st.dataframe(
                pd.DataFrame([
                    {"No. Absen": idx, "NISN": item["nis"], "Nama Siswa": item["nama"].upper()}
                    for idx, item in enumerate(daftar_absen_lengkap, start=1)
                ]),
                use_container_width=True,
                hide_index=True,
            )

    st.markdown("</div>", unsafe_allow_html=True)

    _, btn_mid, _ = st.columns([1, 2, 1])
    with btn_mid:
        mulai_periksa_ai = st.button("🚀 MULAI PERIKSA LEMBAR JAWABAN", type="primary", use_container_width=True)

    def panggil_gemini_dengan_retry(client: genai.Client, model: str, contents: list, config: types.GenerateContentConfig, max_coba: int = 4):
        jeda = 2
        for percobaan in range(1, max_coba + 1):
            try:
                return client.models.generate_content(model=model, contents=contents, config=config)
            except Exception as err:
                teks_err = str(err)
                bisa_ulang = ("503" in teks_err) or ("UNAVAILABLE" in teks_err) or ("429" in teks_err)
                if (not bisa_ulang) or (percobaan == max_coba):
                    raise
                time.sleep(jeda)
                jeda *= 2

    def deteksi_nisn_otomatis_ai(client: genai.Client, model: str, pdf_bytes: bytes, nama_file: str) -> list[dict[str, str]]:
        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
        if len(reader.pages) == 0:
            return []

        writer = pypdf.PdfWriter()
        for idx_p in range(min(2, len(reader.pages))):
            writer.add_page(reader.pages[idx_p])
        buf = io.BytesIO()
        writer.write(buf)

        instruksi_nisn = f"""
Tugas Anda adalah mendeteksi dan mengekstrak seluruh data NAMA SISWA dan NISN secara otomatis dari dokumen ini ({nama_file}).
1. Periksa apakah ada daftar hadir / daftar nama siswa / kolom NIS atau NISN pada halaman ini.
2. Jika ada, masukkan seluruh siswa ke `daftar_siswa` dengan `nama_siswa` dan `nisn` (ambil angka NIS/NISN yang tepat; jika tidak ada NISN pada baris tersebut, isi "-").
3. Set `memiliki_daftar_hadir = true` jika ditemukan daftar nama/NISN siswa, atau `false` jika tidak ada.
""".strip()

        try:
            resp = panggil_gemini_dengan_retry(
                client=client,
                model=model,
                contents=[
                    types.Part.from_bytes(data=buf.getvalue(), mime_type="application/pdf"),
                    instruksi_nisn,
                ],
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=HasilDeteksiDaftarHadirAI,
                    temperature=0.0,
                ),
            )
            parsed = (
                resp.parsed
                if resp.parsed is not None
                else HasilDeteksiDaftarHadirAI.model_validate(json.loads(resp.text))
            )
            if parsed.memiliki_daftar_hadir and parsed.daftar_siswa:
                return [
                    {
                        "nama": s.nama_siswa.strip(),
                        "nis": bersihkan_nis(s.nisn),
                    }
                    for s in parsed.daftar_siswa
                    if s.nama_siswa and s.nama_siswa.strip()
                ]
        except Exception:
            pass
        return []

    def pecah_pdf_per_chunk(pdf_bytes: bytes, pages_per_chunk: int) -> list[tuple[str, bytes]]:
        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
        total_hal = len(reader.pages)
        chunks = []
        for start_p in range(0, total_hal, pages_per_chunk):
            end_p = min(total_hal, start_p + pages_per_chunk)
            writer = pypdf.PdfWriter()
            for p_idx in range(start_p, end_p):
                writer.add_page(reader.pages[p_idx])
            buf = io.BytesIO()
            writer.write(buf)
            label_hal = f"Hal {start_p + 1}" if start_p + 1 == end_p else f"Hal {start_p + 1}-{end_p}"
            chunks.append((label_hal, buf.getvalue()))
        return chunks

    def format_daftar_bobot_dan_kunci() -> str:
        baris = []
        for no, bobot in bobot_per_nomor.items():
            if no <= jumlah_pg:
                kunci_h = kunci_pg_dict.get(no, "")
                info_kunci = f"Kunci PG = {kunci_h}" if kunci_h else "Lihat kunci PG dari file kunci/soal"
                baris.append(f"- Nomor {no} [Pilihan Ganda]: maksimal {bobot:g} poin | {info_kunci}")
            else:
                baris.append(f"- Nomor {no} [Essay]: maksimal {bobot:g} poin")
        return "\n".join(baris)

    def buat_contents_kunci(file_kunci_obj) -> list:
        if file_kunci_obj is None:
            return []
        ext_k = file_kunci_obj.name.rsplit(".", 1)[-1].lower()
        if ext_k == "docx":
            teks_k = ekstrak_teks_docx(file_kunci_obj.getvalue())
            return [f"ISI FILE KUNCI JAWABAN WORD ({file_kunci_obj.name}):\n{teks_k}"]
        if ext_k == "txt":
            teks_k = file_kunci_obj.getvalue().decode("utf-8", errors="ignore")
            return [f"ISI FILE KUNCI JAWABAN ({file_kunci_obj.name}):\n{teks_k}"]
        mime_k = MIME_MAP.get(ext_k, "application/octet-stream")
        return [
            f"LAMPIRAN FILE KUNCI JAWABAN RESMI ({file_kunci_obj.name}) — jadikan acuan utama:",
            types.Part.from_bytes(data=file_kunci_obj.getvalue(), mime_type=mime_k),
        ]

    def periksa_bagian_dokumen(
        client: genai.Client,
        file_bytes: bytes,
        ext_file: str,
        label_sumber: str,
        file_kunci_obj,
        multi_siswa: bool,
        absen_rujukan: list[dict[str, str]],
    ) -> list[EvaluasiLembar]:
        rincian = format_daftar_bobot_dan_kunci()
        instruksi_multi = (
            "Dokumen ini bisa berisi 1 atau beberapa siswa. Pisahkan setiap siswa menjadi entri tersendiri di daftar_peserta."
            if multi_siswa
            else "Dokumen ini milik 1 peserta."
        )
        instruksi_filter = ""
        if daftar_target_nama:
            instruksi_filter = (
                f"\nFILTER NAMA PESERTA AKTIF: Guru HANYA ingin memeriksa peserta dengan nama berikut: "
                f"{', '.join(daftar_target_nama)}. Jika lembar/siswa ini BUKAN salah satu nama tersebut, "
                "set `halaman_kosong = true` dan jangan nilai."
            )
        instruksi_absen = ""
        if absen_rujukan:
            ringkas_absen = "; ".join(f"{x['nama']} [NISN: {x['nis']}]" for x in absen_rujukan)
            instruksi_absen = (
                f"\nDATA NISN & ABSEN SISWA TERDETEKSI: {ringkas_absen}. "
                "Wajib cocokkan nama siswa pada lembar jawaban dengan nama yang paling sesuai pada daftar ini "
                "dan masukkan NISN-nya secara otomatis ke field `nis_nisn` serta gunakan ejaan nama resmi tersebut."
            )

        prompt = f"""
Anda adalah guru pemeriksa lembar jawaban di PONPES AR-RAHMAN DDI GALLA RAYA (Kelas {kelas_pilihan} - {bentuk_soal}, {tahun_ajaran_aktif} {semester_aktif}).
{instruksi_multi}
{instruksi_filter}
{instruksi_absen}

Daftar nomor soal, jenis soal, bobot poin maksimal, dan kunci acuan:
{rincian}

ATURAN PENILAIAN:
1. Jika halaman/dokumen ini HANYA berisi tabel Daftar Hadir / Absen Kelas (tanpa soal & jawaban siswa), atau halaman kosong/buram total, atau tidak termasuk filter nama peserta aktif, set `halaman_kosong = true`.
2. Deteksi nama siswa pada lembar jawaban, lalu masukkan `nis_nisn` secara otomatis sesuai daftar absen/NISN (jika benar-benar tidak ada, isi `nis_nisn = "-"`).
3. Cocokkan setiap jawaban siswa ke nomor soal yang tepat meskipun urutannya acak.
4. Jika tulisan atau gambar kurang jelas:
  - Jika masih terbaca arah/inti jawabannya dalam mode `{toleransi_mode}`, beri poin proporsional dan set `tulisan_jelas = false` serta status `"Perlu Cek Guru (Tulisan Samar)"`.
  - Jika benar-benar tidak terbaca, beri 0 poin, set `tulisan_jelas = false`, dan status `"Perlu Cek Guru (Tulisan Samar)"`.
5. Pastikan `poin_didapat` tiap nomor tidak melebihi `poin_maksimal`.
6. Hitung `total_poin_didapat`, `total_poin_maksimal = {total_bobot_diatur:g}`, dan `nilai_skala_100 = round((total_poin_didapat / total_poin_maksimal) * 100)` (bilangan bulat).
{f"Catatan/rubrik tambahan dari guru:{chr(10)}{kunci_atau_rubrik}" if kunci_atau_rubrik.strip() else ""}
""".strip()

        if ext_file == "docx":
            teks_docx = ekstrak_teks_docx(file_bytes)
            gambar_docx = ekstrak_gambar_docx(file_bytes)
            contents_kirim = buat_contents_kunci(file_kunci_obj) + [
                f"LEMBAR JAWABAN SISWA FILE WORD ({label_sumber}):\n{teks_docx or '(Tidak ada teks paragraf/tabel)'}"
            ]
            for nama_img, img_bytes, img_mime in gambar_docx:
                contents_kirim.append(f"Gambar di dalam file Word ({nama_img}):")
                contents_kirim.append(types.Part.from_bytes(data=img_bytes, mime_type=img_mime))
            contents_kirim.append(prompt)
        else:
            mime_type = MIME_MAP.get(ext_file, "application/octet-stream")
            contents_kirim = buat_contents_kunci(file_kunci_obj) + [
                f"LEMBAR JAWABAN SISWA ({label_sumber}):",
                types.Part.from_bytes(data=file_bytes, mime_type=mime_type),
                prompt,
            ]

        schema_target = EvaluasiMultiPeserta if multi_siswa else EvaluasiLembar
        response = panggil_gemini_dengan_retry(
            client=client,
            model=model_name,
            contents=contents_kirim,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=schema_target,
                temperature=0.1,
            ),
        )

        parsed_obj = response.parsed if response.parsed is not None else schema_target.model_validate(json.loads(response.text))
        kandidat = (
            [x for x in parsed_obj.daftar_peserta if not x.halaman_kosong]
            if multi_siswa
            else ([] if parsed_obj.halaman_kosong else [parsed_obj])
        )

        terfilter = []
        for ev in kandidat:
            lolos, nama_cocok = cocokkan_nama_target(ev.nama_peserta, daftar_target_nama)
            if not lolos:
                continue
            nama_final, nis_final, _ = cocokkan_ke_absen_lengkap(
                nama_terbaca=nama_cocok,
                nis_terbaca=ev.nis_nisn,
                daftar_absen_lengkap=absen_rujukan,
            )
            ev.nama_peserta = nama_final
            ev.nis_nisn = bersihkan_nis(nis_final)
            terfilter.append(ev)

        return terfilter

    if mulai_periksa_ai:
        active_key = api_key.strip() or muat_api_key_tersimpan()
        if not active_key:
            st.error("Masukkan Gemini API Key terlebih dahulu.")
            st.stop()
        if not uploaded_files:
            st.warning("Silakan upload minimal 1 file lembar jawaban terlebih dahulu.")
            st.stop()

        client = genai.Client(api_key=active_key)

        absen_ai_terdeteksi: list[dict[str, str]] = []
        for f in uploaded_files:
            if f.name.lower().endswith(".pdf"):
                absen_ai_terdeteksi.extend(
                    deteksi_nisn_otomatis_ai(
                        client=client,
                        model=model_name,
                        pdf_bytes=f.getvalue(),
                        nama_file=f.name,
                    )
                )

        daftar_absen_aktif = gabungkan_daftar_absen(
            muat_data_absen_file(file_absen),
            parse_absen_dari_teks(daftar_absen_input),
            absen_ai_terdeteksi,
        )
        st.session_state["absen_ai_resmi"] = daftar_absen_aktif

        for k_sess in list(st.session_state.keys()):
            if k_sess.startswith("edit_nama_") or k_sess.startswith("edit_nis_"):
                del st.session_state[k_sess]

        hasil_batch = []
        tugas_periksa = []
        for f in uploaded_files:
            ext = f.name.rsplit(".", 1)[-1].lower()
            if ext == "pdf" and "Banyak Siswa" in mode_isi_pdf:
                chunks = pecah_pdf_per_chunk(f.getvalue(), halaman_per_batch)
                for label_hal, chunk_bytes in chunks:
                    tugas_periksa.append((f"{f.name} ({label_hal})", chunk_bytes, "pdf", True))
            else:
                tugas_periksa.append((f.name, f.getvalue(), ext, False))

        progress_bar = st.progress(0, text="AI sedang mendeteksi NISN & memeriksa lembar jawaban...")
        for idx, (label_item, item_bytes, item_ext, is_multi) in enumerate(tugas_periksa, start=1):
            progress_bar.progress((idx - 1) / len(tugas_periksa), text=f"Memeriksa ({idx}/{len(tugas_periksa)}): {label_item}...")
            try:
                daftar_eval = periksa_bagian_dokumen(
                    client=client,
                    file_bytes=item_bytes,
                    ext_file=item_ext,
                    label_sumber=label_item,
                    file_kunci_obj=file_kunci,
                    multi_siswa=is_multi,
                    absen_rujukan=daftar_absen_aktif,
                )
                for s_idx, ev in enumerate(daftar_eval, start=1):
                    nama_sumber = label_item if len(daftar_eval) == 1 else f"{label_item} - Siswa #{s_idx}"
                    hasil_batch.append({"filename": nama_sumber, "data": ev.model_dump(), "error": None})
            except Exception as e:
                hasil_batch.append({"filename": label_item, "data": None, "error": str(e)})

            if idx < len(tugas_periksa):
                time.sleep(0.8)

        progress_bar.progress(1.0, text="Selesai mendeteksi NISN & memeriksa lembar jawaban.")
        st.session_state["hasil_evaluasi_tersimpan"] = hasil_batch
        st.rerun()

else:
    daftar_absen_lengkap = []
    m_col1, m_col2, m_col3, m_col4 = st.columns([1.4, 1.2, 1.3, 1.7])
    with m_col1:
        nama_siswa_manual = st.text_input("Nama Siswa / Peserta:", placeholder="Contoh: Muhammad Arya Dwi Anugrah")
    with m_col2:
        nis_nisn_manual = st.text_input("NIS/NISN:", placeholder="Contoh: 0087362329")
    with m_col3:
        label_lembar_manual = st.text_input("Kode Lembar:", value="Lembar_Manual_1")
    with m_col4:
        ringkasan_manual = st.text_input("Catatan / Ringkasan Guru:", placeholder="Koreksi manual oleh guru")

    detail_manual: list[HasilNomor] = []
    for no_s in range(1, jumlah_soal + 1):
        jenis_s = "Pilihan Ganda" if no_s <= jumlah_pg else "Essay"
        poin_max_s = bobot_per_nomor[no_s]
        kunci_s = kunci_pg_dict.get(no_s, "-") if jenis_s == "Pilihan Ganda" else "-"

        r1, r2, r3, r4 = st.columns([1.2, 2.2, 1.4, 2.2])
        with r1:
            st.markdown(f"**Soal {no_s} ({jenis_s})**")
            st.caption(f"Maks: {poin_max_s:g} poin")
        with r2:
            if jenis_s == "Pilihan Ganda":
                pilihan_jwb = st.selectbox(
                    f"Jawaban Siswa No {no_s}",
                    options=["-"] + opsi_huruf + ["Kosong", "Ganda"],
                    key=f"man_jwb_pg_{no_s}",
                )
                default_poin_s = float(poin_max_s) if (kunci_s and pilihan_jwb == kunci_s) else 0.0
            else:
                pilihan_jwb = st.text_input(f"Jawaban Siswa No {no_s}", key=f"man_jwb_es_{no_s}")
                default_poin_s = float(poin_max_s)
        with r3:
            poin_s = st.number_input(
                f"Poin No {no_s}",
                min_value=0.0,
                max_value=float(poin_max_s),
                value=float(st.session_state.get(f"man_poin_{no_s}", default_poin_s)),
                step=0.5,
                key=f"man_poin_{no_s}",
            )
        with r4:
            catatan_s = st.text_input(f"Catatan No {no_s}", key=f"man_cat_{no_s}")

        status_s = (
            ("Benar" if poin_s >= poin_max_s and poin_max_s > 0 else "Salah")
            if jenis_s == "Pilihan Ganda"
            else ("Cocok" if poin_s >= poin_max_s and poin_max_s > 0 else ("Cukup Mendekati" if poin_s > 0 else "Tidak Cocok"))
        )
        detail_manual.append(
            HasilNomor(
                nomor=no_s,
                jenis_soal=jenis_s,
                jawaban_peserta=str(pilihan_jwb) if pilihan_jwb else "-",
                kunci_jawaban=kunci_s or "-",
                status=status_s,
                tulisan_jelas=True,
                poin_didapat=float(poin_s),
                poin_maksimal=float(poin_max_s),
                catatan_singkat=catatan_s.strip() or "Diisi manual",
            )
        )

    st.markdown("</div>", unsafe_allow_html=True)
    _, btn_mid, _ = st.columns([1, 2, 1])
    with btn_mid:
        simpan_manual = st.button("✅ HITUNG & SIMPAN PENILAIAN MANUAL", type="primary", use_container_width=True)

    if simpan_manual:
        tot_didapat = sum(x.poin_didapat for x in detail_manual)
        tot_maks = sum(x.poin_maksimal for x in detail_manual)
        nilai_bulat = int(round((tot_didapat / tot_maks) * 100)) if tot_maks > 0 else 0
        eval_obj = EvaluasiLembar(
            halaman_kosong=False,
            nama_peserta=nama_siswa_manual.strip() or "Tidak tercantum",
            nis_nisn=bersihkan_nis(nis_nisn_manual),
            ringkasan_umum=ringkasan_manual.strip() or "Penilaian diinput secara manual.",
            detail_soal=detail_manual,
            total_poin_didapat=tot_didapat,
            total_poin_maksimal=tot_maks,
            nilai_skala_100=float(nilai_bulat),
        )
        st.session_state["hasil_evaluasi_tersimpan"] = [
            {"filename": label_lembar_manual.strip() or "Lembar_Manual", "data": eval_obj.model_dump(), "error": None}
        ]
        st.rerun()

hasil_list = st.session_state.get("hasil_evaluasi_tersimpan", [])
if hasil_list:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown(f'<div class="daftar-title">📊 Hasil & Rekapitulasi — Kelas {kelas_pilihan}</div>', unsafe_allow_html=True)

    c_cari, c_urut = st.columns([2.2, 1.5])
    with c_cari:
        kata_cari_nama = st.text_input("Cari Nama Peserta:", placeholder="Ketik nama siswa untuk memfilter...")
    with c_urut:
        urutkan_berdasarkan = st.selectbox(
            "Urutkan Rekap:",
            options=["Sesuai Urutan Absen / Lembar", "Nama Peserta (A - Z)", "Nilai Tertinggi - Terendah"],
        )

    daftar_absen_rekap = gabungkan_daftar_absen(
        muat_data_absen_file(file_absen),
        parse_absen_dari_teks(daftar_absen_input),
        st.session_state.get("absen_ai_resmi", []),
    )

    rekap_rows = []
    for entry_idx, item_entry in enumerate(hasil_list):
        fname = item_entry["filename"]
        if item_entry.get("error"):
            st.error(f"Gagal memeriksa **{fname}**: {item_entry['error']}")
            continue

        d = item_entry["data"]
        nama_awal = d.get("nama_peserta", "Tidak tercantum")
        nis_awal = bersihkan_nis(d.get("nis_nisn", "-"))

        if daftar_absen_rekap:
            nama_sinkron, nis_sinkron, _ = cocokkan_ke_absen_lengkap(nama_awal, nis_awal, daftar_absen_rekap)
            nis_sinkron = bersihkan_nis(nis_sinkron)
            if f"edit_nama_{entry_idx}" not in st.session_state:
                nama_awal = nama_sinkron
            if f"edit_nis_{entry_idx}" not in st.session_state and nis_sinkron != "-":
                nis_awal = nis_sinkron

        nama_tersimpan_edit = st.session_state.get(f"edit_nama_{entry_idx}", nama_awal)
        nis_tersimpan_edit = bersihkan_nis(st.session_state.get(f"edit_nis_{entry_idx}", nis_awal))

        if kata_cari_nama.strip() and kata_cari_nama.strip().lower() not in nama_tersimpan_edit.lower():
            continue

        detail_list = d.get("detail_soal", [])
        tot_d_awal = sum(float(x.get("poin_didapat", 0)) for x in detail_list)
        tot_m_awal = sum(float(x.get("poin_maksimal", 0)) for x in detail_list)
        nilai_bulat_awal = int(round((tot_d_awal / tot_m_awal) * 100)) if tot_m_awal > 0 else 0
        ada_samar = any(not x.get("tulisan_jelas", True) for x in detail_list)
        tanda_samar = " · Perlu Cek Tulisan Samar" if ada_samar else ""

        with st.expander(
            f"{fname} — {nama_tersimpan_edit} (NIS/NISN: {nis_tersimpan_edit}) | Nilai: {nilai_bulat_awal} ({tot_d_awal:g}/{tot_m_awal:g} poin){tanda_samar}",
            expanded=ada_samar or bool(kata_cari_nama.strip()) or (len(hasil_list) <= 3),
        ):
            e_col1, e_col2 = st.columns([2.2, 1.3])
            with e_col1:
                nama_edit = st.text_input("Nama Peserta:", value=nama_awal, key=f"edit_nama_{entry_idx}")
            with e_col2:
                nis_edit = st.text_input("NIS/NISN:", value=nis_awal, key=f"edit_nis_{entry_idx}")
            st.caption(f"Ringkasan: {d.get('ringkasan_umum', '')}")

            df_detail_edit = pd.DataFrame([
                {
                    "No": x.get("nomor"),
                    "Jenis": x.get("jenis_soal"),
                    "Jawaban Siswa": x.get("jawaban_peserta"),
                    "Status": x.get("status"),
                    "Poin Didapat": float(x.get("poin_didapat", 0)),
                    "Poin Maks": float(x.get("poin_maksimal", 0)),
                    "Catatan Guru": x.get("catatan_singkat", ""),
                }
                for x in detail_list
            ])

            edited_df = st.data_editor(
                df_detail_edit,
                use_container_width=True,
                hide_index=True,
                disabled=["No", "Jenis", "Poin Maks"],
                key=f"editor_detail_{entry_idx}",
            )

            tot_d = float(edited_df["Poin Didapat"].sum()) if not edited_df.empty else 0.0
            tot_m = float(edited_df["Poin Maks"].sum()) if not edited_df.empty else 0.0
            nilai_bulat = int(round((tot_d / tot_m) * 100)) if tot_m > 0 else 0
            nis_bersih_final = bersihkan_nis(nis_edit)
            _, _, idx_absen = cocokkan_ke_absen_lengkap(nama_edit, nis_bersih_final, daftar_absen_rekap)

            rekap_rows.append({
                "_idx_absen": idx_absen,
                "NIS/NISN": nis_bersih_final,
                "Nama Peserta": str(nama_edit).upper(),
                "Total Poin": f"{tot_d:g}/{tot_m:g}",
                "Nilai (0-100)": nilai_bulat,
                "Status Baca": "Perlu Cek Tulisan Samar" if ada_samar else "Jelas",
                "Ringkasan Evaluasi": d.get("ringkasan_umum", ""),
            })

    if rekap_rows:
        st.markdown("---")
        df_rekap = pd.DataFrame(rekap_rows)
        if urutkan_berdasarkan == "Nama Peserta (A - Z)":
            df_rekap = df_rekap.sort_values(by="Nama Peserta", ascending=True)
        elif urutkan_berdasarkan == "Nilai Tertinggi - Terendah":
            df_rekap = df_rekap.sort_values(by="Nilai (0-100)", ascending=False)
        elif daftar_absen_rekap:
            df_rekap = df_rekap.sort_values(by="_idx_absen", ascending=True)

        df_rekap = df_rekap.drop(columns=["_idx_absen"]).reset_index(drop=True)
        df_rekap.insert(0, "NO.", range(1, len(df_rekap) + 1))
        df_rekap["Nama Peserta"] = df_rekap["Nama Peserta"].fillna("").astype(str).str.upper()
        df_rekap["NIS/NISN"] = df_rekap["NIS/NISN"].fillna("-").astype(str)
        st.dataframe(df_rekap, use_container_width=True, hide_index=True)

        excel_bytes = buat_excel_rapi(
            df_rekap,
            sheet_title=f"Rekap {kelas_pilihan}",
            kelas=kelas_pilihan,
            tahun_ajaran=tahun_ajaran_aktif,
            semester=semester_aktif,
        )
        st.download_button(
            label="📥 Unduh Rekapitulasi Excel (.XLSX)",
            data=excel_bytes,
            file_name=f"Rekap_Nilai_{kelas_pilihan.replace(' ', '_')}_{tahun_ajaran_aktif.replace('/', '-')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

    st.markdown("</div>", unsafe_allow_html=True)
