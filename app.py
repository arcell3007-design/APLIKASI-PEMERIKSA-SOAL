from datetime import datetime
import difflib
from email.message import EmailMessage
import hashlib
import io
import json
import os
import random
import re
import smtplib
import time
from pathlib import Path
import docx
import pandas as pd
import pypdf
import streamlit as st
from google import genai
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field

KEY_FILE = Path(__file__).with_name("api_key.txt")
USERS_FILE = Path(__file__).with_name("akun_pengguna.json")

AKUN_DEFAULT = {
    "admin": {"email": "admin@gallaraya.sch.id", "password_plain": "gallaraya2026"},
    "guru": {"email": "guru@gallaraya.sch.id", "password_plain": "123456"},
    "user": {"email": "user@gallaraya.sch.id", "password_plain": "user2026"},
}


def hash_password(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def validasi_email(email: str) -> bool:
    return bool(re.match(r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$", email.strip()))


def muat_semua_akun() -> dict[str, dict[str, str]]:
    if not USERS_FILE.exists():
        data_awal = {}
        for uname, info in AKUN_DEFAULT.items():
            data_awal[uname] = {
                "email": info["email"],
                "password_hash": hash_password(info["password_plain"]),
                "dibuat_pada": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
        simpan_semua_akun(data_awal)
        return data_awal

    try:
        return json.loads(USERS_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def simpan_semua_akun(data_akun: dict[str, dict[str, str]]) -> None:
    USERS_FILE.write_text(json.dumps(data_akun, indent=2, ensure_ascii=False), encoding="utf-8")


def daftar_akun_baru(username: str, email: str, password: str) -> tuple[bool, str]:
    u_clean = username.strip().lower()
    e_clean = email.strip().lower()

    if not re.match(r"^[a-z0-9_.-]{3,25}$", u_clean):
        return False, "Username harus 3-25 karakter (huruf kecil, angka, titik, atau underscore)."
    if not validasi_email(e_clean):
        return False, "Format alamat email tidak valid."
    if len(password) < 6:
        return False, "Kata sandi minimal 6 karakter."

    semua_akun = muat_semua_akun()
    if u_clean in semua_akun:
        return False, f"Username '{u_clean}' sudah terdaftar. Silakan pilih username lain."

    for info in semua_akun.values():
        if info.get("email", "").strip().lower() == e_clean:
            return False, f"Email '{e_clean}' sudah digunakan oleh akun lain."

    semua_akun[u_clean] = {
        "email": e_clean,
        "password_hash": hash_password(password),
        "dibuat_pada": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    simpan_semua_akun(semua_akun)
    return True, "Pendaftaran berhasil! Silakan masuk menggunakan username/email dan kata sandi Anda."


def verifikasi_login_pengguna(identitas: str, password: str) -> tuple[bool, str]:
    id_clean = identitas.strip().lower()
    pass_hash = hash_password(password)
    semua_akun = muat_semua_akun()

    for uname, info in semua_akun.items():
        email_tersimpan = info.get("email", "").strip().lower()
        if id_clean in (uname, email_tersimpan) and info.get("password_hash") == pass_hash:
            return True, uname.upper()

    return False, ""


def cari_akun_by_email(email: str) -> tuple[str | None, dict[str, str] | None]:
    e_clean = email.strip().lower()
    semua_akun = muat_semua_akun()
    for uname, info in semua_akun.items():
        if info.get("email", "").strip().lower() == e_clean:
            return uname, info
    return None, None


def kirim_kode_reset_email(email_tujuan: str, username: str, kode_otp: str) -> tuple[bool, str]:
    """
    Mengirim kode reset password melalui SMTP jika konfigurasi SMTP tersedia
    di st.secrets atau environment variable (SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASS).
    Jika belum dikonfigurasi, mengembalikan kode simulasi agar aplikasi tetap bisa diuji.
    """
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

    if not (smtp_host and smtp_user and smtp_pass):
        return True, f"SIMULASI:{kode_otp}"

    try:
        msg = EmailMessage()
        msg["Subject"] = "Kode Reset Kata Sandi - Pemeriksa Soal PONPES AR-RAHMAN DDI GALLA RAYA"
        msg["From"] = smtp_user
        msg["To"] = email_tujuan
        msg.set_content(
            f"Assalamu'alaikum {username.upper()},\n\n"
            f"Kami menerima permintaan reset kata sandi untuk akun Anda.\n"
            f"Kode Verifikasi (OTP) Anda adalah: {kode_otp}\n\n"
            f"Kode ini berlaku selama 10 menit. Abaikan email ini jika Anda tidak meminta reset password.\n\n"
            f"Salam,\nAdmin Pemeriksa Soal PONPES AR-RAHMAN DDI GALLA RAYA"
        )

        with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
            server.starttls()
            server.login(smtp_user, smtp_pass)
            server.send_message(msg)

        return True, f"Kode verifikasi telah dikirim ke email {email_tujuan}. Silakan cek kotak masuk atau folder Spam."
    except Exception as e:
        return False, f"Gagal mengirim email reset: {e}"


def reset_password_pengguna(email: str, password_baru: str) -> tuple[bool, str]:
    if len(password_baru) < 6:
        return False, "Kata sandi baru minimal 6 karakter."

    uname, _ = cari_akun_by_email(email)
    if not uname:
        return False, "Akun dengan email tersebut tidak ditemukan."

    semua_akun = muat_semua_akun()
    semua_akun[uname]["password_hash"] = hash_password(password_baru)
    semua_akun[uname]["diperbarui_pada"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    simpan_semua_akun(semua_akun)
    return True, f"Kata sandi untuk akun '{uname}' berhasil diperbarui! Silakan login dengan kata sandi baru."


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
                1 for t1 in token_terbaca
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

# Pastikan file akun bawaan terbuat sejak awal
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
if "reset_email_target" not in st.session_state:
    st.session_state["reset_email_target"] = ""
if "reset_otp_kode" not in st.session_state:
    st.session_state["reset_otp_kode"] = ""
if "reset_otp_waktu" not in st.session_state:
    st.session_state["reset_otp_waktu"] = 0.0


def tampilkan_halaman_login():
    st.markdown("""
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
        [data-testid="stToolbar"],
        [data-testid="stDecoration"],
        [data-testid="stStatusWidget"],
        [data-testid="manage-app-button"],
        .viewerBadge_container__r5tak,
        .viewerBadge_link__qRIco,
        .stAppDeployButton,
        #MainMenu,
        section[data-testid="stSidebar"] {
            display: none !important;
            visibility: hidden !important;
        }

        .block-container {
            padding-top: 2rem !important;
            padding-bottom: 2rem !important;
            max-width: 1100px !important;
        }

        .auth-card-header {
            background-color: #FFFFFF;
            border-radius: 18px 18px 0 0;
            padding: 26px 28px 14px 28px;
            box-shadow: 0 12px 30px rgba(0, 0, 0, 0.16);
            border: 1px solid rgba(255, 255, 255, 0.85);
            border-bottom: none;
        }

        div[data-testid="stTabs"] {
            background-color: #FFFFFF !important;
            border-radius: 0 0 18px 18px !important;
            padding: 6px 28px 26px 28px !important;
            box-shadow: 0 20px 45px rgba(0, 0, 0, 0.22) !important;
            border: 1px solid rgba(255, 255, 255, 0.85) !important;
            border-top: none !important;
        }

        div[data-testid="stTabs"] button[role="tab"] {
            font-weight: 700 !important;
            font-size: 13.5px !important;
            color: #475569 !important;
        }
        div[data-testid="stTabs"] button[role="tab"][aria-selected="true"] {
            color: #067655 !important;
        }

        div[data-testid="stForm"] {
            background-color: transparent !important;
            border: none !important;
            padding: 8px 0 0 0 !important;
            box-shadow: none !important;
        }

        .login-logo {
            text-align: center;
            margin-bottom: 8px;
        }
        .login-badge-icon {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 50px;
            height: 50px;
            border-radius: 14px;
            background: linear-gradient(135deg, #06B6D4 0%, #067655 100%);
            color: #FFFFFF;
            font-size: 24px;
            font-weight: 800;
            box-shadow: 0 6px 14px rgba(6, 118, 85, 0.25);
        }
        .login-brand-text {
            font-size: 18px;
            font-weight: 800;
            color: #0891B2;
            letter-spacing: 0.5px;
            margin-left: 8px;
            vertical-align: middle;
        }
        .login-heading {
            font-size: 20px;
            font-weight: 800;
            color: #0F172A;
            margin: 10px 0 2px 0;
            text-align: center;
        }
        .login-sub {
            font-size: 12.5px;
            color: #64748B;
            margin: 0;
            text-align: center;
        }

        div[data-testid="stForm"] label p,
        div[data-testid="stTabs"] label p {
            font-size: 13px !important;
            font-weight: 600 !important;
            color: #1E293B !important;
        }

        div[data-testid="stForm"] input,
        div[data-testid="stTabs"] input {
            background-color: #EEF4FF !important;
            color: #0F172A !important;
            border: 1.5px solid #CBD5E1 !important;
            border-radius: 999px !important;
            padding: 10px 16px !important;
            font-size: 14px !important;
        }
        div[data-testid="stForm"] input:focus,
        div[data-testid="stTabs"] input:focus {
            border-color: #067655 !important;
            box-shadow: 0 0 0 3px rgba(6, 118, 85, 0.15) !important;
        }

        div[data-testid="stFormSubmitButton"] button {
            background-color: #067655 !important;
            color: #FFFFFF !important;
            font-weight: 700 !important;
            font-size: 14px !important;
            border-radius: 999px !important;
            padding: 10px 20px !important;
            border: none !important;
            margin-top: 6px !important;
            box-shadow: 0 6px 14px rgba(6, 118, 85, 0.28) !important;
        }
        div[data-testid="stFormSubmitButton"] button:hover {
            background-color: #055E43 !important;
        }

        .login-info-box {
            background-color: #EFF6FF;
            border: 1px solid #93C5FD;
            border-radius: 12px;
            padding: 11px 14px;
            font-size: 12px;
            color: #1D4ED8;
            line-height: 1.5;
            margin-top: 12px;
        }
        .login-footer {
            text-align: center;
            font-size: 11.5px;
            color: #64748B;
            margin-top: 14px;
        }
    </style>
    """, unsafe_allow_html=True)

    _, col_tengah, _ = st.columns([1.05, 1.45, 1.05])
    with col_tengah:
        st.markdown(
            """
            <div class="auth-card-header">
                <div class="login-logo">
                    <span class="login-badge-icon">📝</span>
                    <span class="login-brand-text">PEMERIKSA SOAL</span>
                </div>
                <div class="login-heading">Portal Guru & Operator Madrasah</div>
                <div class="login-sub">PONPES AR-RAHMAN DDI GALLA RAYA · Kec. Mandalle</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        tab_masuk, tab_daftar, tab_reset = st.tabs(["↪ Masuk", "📝 Daftar Akun", "🔑 Lupa Kata Sandi"])

        # TAB 1: LOGIN
        with tab_masuk:
            with st.form("form_login_madrasah"):
                username_in = st.text_input(
                    "Username atau Email Terdaftar",
                    placeholder="Masukkan username atau email Anda",
                )
                password_in = st.text_input(
                    "Kata Sandi",
                    type="password",
                    placeholder="Masukkan kata sandi",
                )
                klik_masuk = st.form_submit_button("↪ Masuk ke Sistem", use_container_width=True)

                if klik_masuk:
                    berhasil, nama_user = verifikasi_login_pengguna(username_in, password_in)
                    if berhasil:
                        st.session_state["sudah_login"] = True
                        st.session_state["user_aktif"] = nama_user
                        st.rerun()
                    else:
                        st.error("Username/email atau kata sandi tidak sesuai. Silakan daftar akun terlebih dahulu jika belum memiliki akun.")

            st.markdown(
                """
                <div class="login-info-box">
                    ℹ️ Belum punya akun? Pilih tab <strong>Daftar Akun</strong> di atas untuk membuat username, mendaftarkan email aktif, dan mengatur kata sandi.<br>
                    Lupa kata sandi? Gunakan tab <strong>Lupa Kata Sandi</strong> untuk reset melalui email terdaftar.
                </div>
                <div class="login-footer">© 2026 PONPES AR-RAHMAN DDI GALLA RAYA</div>
                """,
                unsafe_allow_html=True,
            )

        # TAB 2: REGISTRASI AKUN BARU
        with tab_daftar:
            with st.form("form_daftar_akun"):
                reg_username = st.text_input(
                    "Buat Username",
                    placeholder="Contoh: ahmad_guru (huruf kecil/angka, min. 3 karakter)",
                )
                reg_email = st.text_input(
                    "Alamat Email Aktif (untuk pemulihan password)",
                    placeholder="Contoh: ahmad.guru@gmail.com",
                )
                reg_password = st.text_input(
                    "Buat Kata Sandi",
                    type="password",
                    placeholder="Minimal 6 karakter",
                )
                reg_konfirmasi = st.text_input(
                    "Ulangi Kata Sandi",
                    type="password",
                    placeholder="Ketik ulang kata sandi yang sama",
                )
                klik_daftar = st.form_submit_button("✅ Daftar & Buat Akun", use_container_width=True)

                if klik_daftar:
                    if not reg_username.strip() or not reg_email.strip() or not reg_password:
                        st.warning("Semua kolom pendaftaran wajib diisi.")
                    elif reg_password != reg_konfirmasi:
                        st.error("Konfirmasi kata sandi tidak cocok dengan kata sandi yang dibuat.")
                    else:
                        sukses, pesan = daftar_akun_baru(reg_username, reg_email, reg_password)
                        if sukses:
                            st.success(pesan)
                        else:
                            st.error(pesan)

            st.markdown(
                '<div class="login-footer">Pastikan email yang didaftarkan aktif untuk keperluan reset kata sandi.</div>',
                unsafe_allow_html=True,
            )

        # TAB 3: LUPA KATA SANDI (RESET VIA EMAIL TERDAFTAR)
        with tab_reset:
            with st.form("form_kirim_otp_reset"):
                email_reset_in = st.text_input(
                    "Email yang Sudah Didaftarkan",
                    value=st.session_state.get("reset_email_target", ""),
                    placeholder="Masukkan email terdaftar Anda",
                )
                klik_kirim_otp = st.form_submit_button("📧 Kirim Kode Verifikasi ke Email", use_container_width=True)

                if klik_kirim_otp:
                    uname_found, _ = cari_akun_by_email(email_reset_in)
                    if not uname_found:
                        st.error("Email tersebut tidak terdaftar di sistem.")
                    else:
                        otp_baru = f"{random.randint(100000, 999999)}"
                        st.session_state["reset_email_target"] = email_reset_in.strip().lower()
                        st.session_state["reset_otp_kode"] = otp_baru
                        st.session_state["reset_otp_waktu"] = time.time()

                        terkirim, info_kirim = kirim_kode_reset_email(
                            email_tujuan=email_reset_in.strip().lower(),
                            username=uname_found,
                            kode_otp=otp_baru,
                        )
                        if terkirim and info_kirim.startswith("SIMULASI:"):
                            kode_sim = info_kirim.split(":", 1)[1]
                            st.info(
                                f"Akun **{uname_found}** ditemukan. Server SMTP belum dikonfigurasi, "
                                f"gunakan kode verifikasi berikut: **{kode_sim}**"
                            )
                        elif terkirim:
                            st.success(info_kirim)
                        else:
                            st.error(info_kirim)

            if st.session_state.get("reset_email_target") and st.session_state.get("reset_otp_kode"):
                st.markdown("---")
                with st.form("form_konfirmasi_reset_password"):
                    st.caption(f"Reset kata sandi untuk email: **{st.session_state['reset_email_target']}**")
                    otp_input = st.text_input("Kode Verifikasi (6 Digit)", placeholder="Masukkan 6 digit kode dari email")
                    pass_baru_1 = st.text_input("Kata Sandi Baru", type="password", placeholder="Minimal 6 karakter")
                    pass_baru_2 = st.text_input("Konfirmasi Kata Sandi Baru", type="password", placeholder="Ulangi kata sandi baru")
                    klik_simpan_pass_baru = st.form_submit_button("🔒 Simpan Kata Sandi Baru", use_container_width=True)

                    if klik_simpan_pass_baru:
                        selisih_detik = time.time() - float(st.session_state.get("reset_otp_waktu", 0))
                        if selisih_detik > 600:
                            st.error("Kode verifikasi sudah kedaluwarsa (lebih dari 10 menit). Silakan minta kode baru.")
                        elif otp_input.strip() != st.session_state.get("reset_otp_kode"):
                            st.error("Kode verifikasi salah. Periksa kembali email Anda.")
                        elif pass_baru_1 != pass_baru_2:
                            st.error("Konfirmasi kata sandi baru tidak cocok.")
                        else:
                            ok_reset, msg_reset = reset_password_pengguna(
                                st.session_state["reset_email_target"],
                                pass_baru_1,
                            )
                            if ok_reset:
                                st.session_state["reset_email_target"] = ""
                                st.session_state["reset_otp_kode"] = ""
                                st.session_state["reset_otp_waktu"] = 0.0
                                st.success(msg_reset)
                            else:
                                st.error(msg_reset)


if not st.session_state["sudah_login"]:
    tampilkan_halaman_login()
    st.stop()
