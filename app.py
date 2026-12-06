from datetime import date, datetime
import difflib
import hashlib
import io
import json
import os
from pathlib import Path
import re
import secrets
import time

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

DATA_DIR = Path(".")
KEY_FILE = DATA_DIR / ".gemini_api_key.txt"
TOKENS_DB_FILE = DATA_DIR / ".semester_tokens_20d.json"
KOP_FILE = DATA_DIR / ".kop_lembaga.json"


# ==============================================================================
# HELPER PERIODE SEMESTER, KOP LEMBAGA & TOKEN
# ==============================================================================
def deteksi_periode_otomatis(tanggal: datetime | date | None = None) -> tuple[str, str]:
    sekarang = tanggal or datetime.now()
    tahun = sekarang.year
    bulan = sekarang.month
    if bulan >= 7:
        return f"{tahun}/{tahun + 1}", "1 (Ganjil)"
    return f"{tahun - 1}/{tahun}", "2 (Genap)"


def akhir_semester_otomatis(tanggal: datetime | date | None = None) -> str:
    """
    Semester 1 (Ganjil): Juli - Desember -> berakhir 31 Desember tahun berjalan.
    Semester 2 (Genap): Januari - Juni -> berakhir 30 Juni tahun berjalan.
    """
    sekarang = tanggal or datetime.now()
    if sekarang.month >= 7:
        return f"{sekarang.year}-12-31"
    return f"{sekarang.year}-06-30"


def muat_kop_lembaga() -> dict[str, str]:
    default_kop = {
        "nama_lembaga": "REKAPITULASI NILAI UJIAN / EVALUASI",
        "alamat_lembaga": "",
        "penanda_tangan": "",
    }
    if KOP_FILE.exists():
        try:
            loaded = json.loads(KOP_FILE.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                default_kop.update({k: str(v or "") for k, v in loaded.items()})
        except Exception:
            pass
    return default_kop


def simpan_kop_lembaga(kop_dict: dict[str, str]) -> None:
    KOP_FILE.write_text(json.dumps(kop_dict, indent=2, ensure_ascii=False), encoding="utf-8")


def normalisasi_username(u: str) -> str:
    return re.sub(r"\s+", "", (u or "").strip().lower())


def hanya_angka(raw: str) -> str:
    return re.sub(r"\D", "", raw or "")


def format_token_tampil(digits: str, role: str = "guru") -> str:
    angka = hanya_angka(digits)
    if role == "admin":
        return angka[:6]
    if len(angka) == 20:
        return f"{angka[0:5]}-{angka[5:10]}-{angka[10:15]}-{angka[15:20]}"
    return (digits or "").strip()


def hash_token_angka(token_raw: str) -> str:
    angka = hanya_angka(token_raw)
    return hashlib.sha256(angka.encode("utf-8")).hexdigest()


def buat_token_acak(role: str = "guru") -> str:
    if role == "admin":
        return "".join(str(secrets.randbelow(10)) for _ in range(6))
    digits = "".join(str(secrets.randbelow(10)) for _ in range(20))
    return f"{digits[0:5]}-{digits[5:10]}-{digits[10:15]}-{digits[15:20]}"


def _seed_token_awal() -> list[dict]:
    """
    Token awal:
    - admin: 6 digit ("849201"), tanpa masa berlaku (berlaku_sampai = None).
    - guru: 20 digit ("56473-82910-65748-39201"), berlaku sampai akhir semester berjalan.
    """
    periode_str = f"{deteksi_periode_otomatis()[0]} · {deteksi_periode_otomatis()[1]}"
    exp_guru = akhir_semester_otomatis()
    tok_admin = "849201"
    tok_guru = "56473-82910-65748-39201"
    return [
        {
            "id": "TOK-ADMIN-INIT",
            "token_hash": hash_token_angka(tok_admin),
            "token_preview": tok_admin,
            "username_terikat": "admin",
            "username_tampil": "admin",
            "role": "admin",
            "periode": "Permanen (Tanpa Masa Berlaku)",
            "berlaku_sampai": None,
            "aktif": True,
            "sudah_diklaim": False,
            "diklaim_pada": None,
            "dibuat_pada": datetime.now().isoformat(),
        },
        {
            "id": "TOK-GURU-INIT",
            "token_hash": hash_token_angka(tok_guru),
            "token_preview": tok_guru,
            "username_terikat": "guru",
            "username_tampil": "guru",
            "role": "guru",
            "periode": periode_str,
            "berlaku_sampai": exp_guru,
            "aktif": True,
            "sudah_diklaim": False,
            "diklaim_pada": None,
            "dibuat_pada": datetime.now().isoformat(),
        },
    ]


def muat_tokens_db() -> list[dict]:
    if TOKENS_DB_FILE.exists():
        try:
            loaded = json.loads(TOKENS_DB_FILE.read_text(encoding="utf-8"))
            if isinstance(loaded, list) and loaded:
                return loaded
        except Exception:
            pass
    records = _seed_token_awal()
    simpan_tokens_db(records)
    return records


def simpan_tokens_db(records: list[dict]) -> None:
    TOKENS_DB_FILE.write_text(json.dumps(records, indent=2, ensure_ascii=False), encoding="utf-8")


def cek_status_token_record(rec: dict) -> tuple[bool, str]:
    if not rec.get("aktif", True):
        return False, "Dinonaktifkan Admin"

    if rec.get("role") == "admin" or not rec.get("berlaku_sampai"):
        return True, "Aktif (Tanpa Masa Berlaku)"

    tgl_exp_str = str(rec.get("berlaku_sampai", "")).strip()
    if tgl_exp_str:
        try:
            if date.today() > date.fromisoformat(tgl_exp_str):
                return False, f"Habis Masa Semester ({tgl_exp_str})"
        except ValueError:
            pass

    return True, "Aktif"


def terbitkan_token_terkunci(
    username_terikat: str,
    berlaku_sampai: str | None,
    periode: str,
    role: str = "guru",
    token_kustom: str = "",
) -> tuple[bool, str, str]:
    u_tampil = (username_terikat or "").strip()
    u_key = normalisasi_username(u_tampil)
    if len(u_key) < 3:
        return False, "Username terikat minimal 3 karakter.", ""

    panjang_wajib = 6 if role == "admin" else 20
    exp_final: str | None = None

    if role == "admin":
        exp_final = None
        periode_final = "Permanen (Tanpa Masa Berlaku)"
    else:
        exp_str = (berlaku_sampai or "").strip()
        try:
            date.fromisoformat(exp_str)
        except ValueError:
            return False, "Format tanggal berakhir harus YYYY-MM-DD.", ""
        exp_final = exp_str
        periode_final = periode.strip()

    if token_kustom.strip():
        angka = hanya_angka(token_kustom)
        if len(angka) != panjang_wajib:
            return False, f"Token {role} harus tepat {panjang_wajib} digit angka.", ""
        token_tampil = format_token_tampil(angka, role=role)
    else:
        token_tampil = buat_token_acak(role=role)

    h_baru = hash_token_angka(token_tampil)
    records = muat_tokens_db()

    for r in records:
        if secrets.compare_digest(r.get("token_hash", ""), h_baru):
            return False, "Token ini sudah pernah dibuat, silakan acak ulang.", ""

    new_rec = {
        "id": f"TOK-{secrets.token_hex(4).upper()}",
        "token_hash": h_baru,
        "token_preview": token_tampil,
        "username_terikat": u_key,
        "username_tampil": u_tampil,
        "role": role,
        "periode": periode_final,
        "berlaku_sampai": exp_final,
        "aktif": True,
        "sudah_diklaim": False,
        "diklaim_pada": None,
        "dibuat_pada": datetime.now().isoformat(),
    }
    records.append(new_rec)
    simpan_tokens_db(records)
    return True, f"Token {panjang_wajib} digit untuk '{u_tampil}' ({role}) berhasil dibuat.", token_tampil


def verifikasi_dan_kunci_token_login(
    username_input: str,
    token_input: str,
) -> tuple[bool, str, str, str, str]:
    """
    Mengembalikan: (sukses, username_tampil, role, label_masa_berlaku, pesan_error)
    """
    u_in = normalisasi_username(username_input)
    angka_tok = hanya_angka(token_input)

    if not u_in:
        return False, "", "", "", "Masukkan username terlebih dahulu."
    if len(angka_tok) not in (6, 20):
        return False, "", "", "", "Token harus terdiri dari 6 digit (Admin) atau 20 digit (Guru)."

    h_in = hash_token_angka(angka_tok)
    records = muat_tokens_db()

    for rec in records:
        if secrets.compare_digest(rec.get("token_hash", ""), h_in):
            role_rec = rec.get("role", "guru")
            panjang_cocok = 6 if role_rec == "admin" else 20
            if len(angka_tok) != panjang_cocok:
                return False, "", "", "", f"Format panjang token tidak sesuai untuk peran {role_rec}."

            if not rec.get("aktif", True):
                return False, "", "", "", "Token ini telah dinonaktifkan oleh admin."

            if rec.get("username_terikat") != u_in:
                return (
                    False,
                    "",
                    "",
                    "",
                    "Token ini terkunci untuk username lain dan tidak dapat digunakan oleh akun ini.",
                )

            tgl_exp_str = str(rec.get("berlaku_sampai") or "").strip()
            if role_rec != "admin" and tgl_exp_str:
                try:
                    if date.today() > date.fromisoformat(tgl_exp_str):
                        return (
                            False,
                            "",
                            "",
                            "",
                            f"Masa berlaku token semester ini telah habis pada {tgl_exp_str}. Hubungi admin untuk token semester baru.",
                        )
                except ValueError:
                    pass

            if not rec.get("sudah_diklaim"):
                rec["sudah_diklaim"] = True
                rec["diklaim_pada"] = datetime.now().isoformat()
                simpan_tokens_db(records)

            label_exp = "Tanpa Masa Berlaku" if role_rec == "admin" or not tgl_exp_str else tgl_exp_str
            return (
                True,
                rec.get("username_tampil", u_in),
                role_rec,
                label_exp,
                "",
            )

    if u_in == "admin" and angka_tok == "849201":
        return True, "admin", "admin", "Tanpa Masa Berlaku", ""

    return False, "", "", "", "Token tidak ditemukan atau tidak cocok dengan username."


# ==============================================================================
# HELPER API KEY, EKSTRAKSI DOKUMEN, ABSEN & EXCEL
# ==============================================================================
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
    tingkatan: str = "",
    tahun_ajaran: str = "",
    semester: str = "",
    kkm: int = 75,
    kop_info: dict[str, str] | None = None,
    df_butir: pd.DataFrame | None = None,
) -> bytes:
    kop = kop_info or muat_kop_lembaga()
    judul_lembaga = (kop.get("nama_lembaga") or "REKAPITULASI NILAI UJIAN / EVALUASI").strip().upper()
    alamat_lembaga = (kop.get("alamat_lembaga") or "").strip()
    penanda_tangan = (kop.get("penanda_tangan") or "").strip()

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31] if sheet_title else "Rekap Nilai"

    total_kolom = max(1, len(df.columns))
    last_col_letter = get_column_letter(total_kolom)

    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = judul_lembaga
    ws["A1"].font = Font(name="Calibri", size=12, bold=True, color="067655")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 20

    ws.merge_cells(f"A2:{last_col_letter}2")
    sub_kop = f"TINGKAT {tingkatan.upper()} — KELAS {kelas.upper()}" if tingkatan else f"KELAS {kelas.upper()}"
    if alamat_lembaga:
        sub_kop = f"{alamat_lembaga} · {sub_kop}"
    ws["A2"] = sub_kop
    ws["A2"].font = Font(name="Calibri", size=13, bold=True, color="0F172A")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24

    ws.merge_cells(f"A3:{last_col_letter}3")
    ws["A3"] = f"Tahun Ajaran {tahun_ajaran} · Semester {semester} · KKM: {kkm}"
    ws["A3"].font = Font(name="Calibri", size=10, italic=True, color="475569")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 18

    thick_bottom = Side(border_style="medium", color="067655")
    for c_idx in range(1, total_kolom + 1):
        ws.cell(row=3, column=c_idx).border = Border(bottom=thick_bottom)

    ws.row_dimensions[4].height = 8

    ws["A5"] = "TINGKATAN"
    ws["A5"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws["B5"] = f": {tingkatan}"
    ws["B5"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws.row_dimensions[5].height = 20

    ws["A6"] = "KELAS"
    ws["A6"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws["B6"] = f": {kelas}"
    ws["B6"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws.row_dimensions[6].height = 20

    ws["A7"] = "SEMESTER"
    ws["A7"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    info_sem_ta = f": {semester} ({tahun_ajaran})" if tahun_ajaran else f": {semester}"
    ws["B7"] = info_sem_ta
    ws["B7"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws.row_dimensions[7].height = 20

    ws.row_dimensions[8].height = 8

    start_table_row = 9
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

    nilai_vals: list[float] = []
    for idx_data, row_tuple in enumerate(df.itertuples(index=False, name=None), start=start_table_row + 1):
        max_lines_in_row = 1
        for col_idx, val in enumerate(row_tuple, start=1):
            cell = ws.cell(row=idx_data, column=col_idx, value=val)
            val_str = "" if val is None else str(val)
            col_name = headers_upper[col_idx - 1]

            if "NILAI" in col_name:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = "0"
                try:
                    nilai_vals.append(float(val))
                except (TypeError, ValueError):
                    pass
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

    # Statistik Kelas di bagian bawah tabel
    stat_start_row = start_table_row + len(df) + 2
    if nilai_vals:
        rata_kls = sum(nilai_vals) / len(nilai_vals)
        nilai_max = max(nilai_vals)
        nilai_min = min(nilai_vals)
        jml_tuntas = sum(1 for n in nilai_vals if n >= kkm)
        ringkasan_stat = [
            ("RATA-RATA KELAS", f"{rata_kls:.1f}"),
            ("NILAI TERTINGGI", f"{nilai_max:g}"),
            ("NILAI TERENDAH", f"{nilai_min:g}"),
            (f"PESERTA TUNTAS (KKM {kkm})", f"{jml_tuntas} / {len(nilai_vals)}"),
        ]
        stat_fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
        for offset_s, (label_s, val_s) in enumerate(ringkasan_stat):
            r_curr = stat_start_row + offset_s
            ws.cell(row=r_curr, column=1, value=label_s).font = Font(name="Calibri", size=10, bold=True, color="065F46")
            ws.cell(row=r_curr, column=2, value=val_s).font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            ws.cell(row=r_curr, column=1).fill = stat_fill
            ws.cell(row=r_curr, column=2).fill = stat_fill
            ws.cell(row=r_curr, column=1).border = cell_border
            ws.cell(row=r_curr, column=2).border = cell_border
            ws.row_dimensions[r_curr].height = 19

        if penanda_tangan:
            ttd_row = stat_start_row + len(ringkasan_stat) + 1
            ws.cell(row=ttd_row, column=max(1, total_kolom - 1), value=penanda_tangan).font = Font(
                name="Calibri", size=10, bold=True, color="0F172A"
            )

    for col_idx in range(1, total_kolom + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(start_table_row, ws.max_row + 1):
            v = ws.cell(row=row_idx, column=col_idx).value
            v_str = "" if v is None else str(v)
            longest_line = max((len(line) for line in v_str.splitlines()), default=0)
            if longest_line > max_len:
                max_len = longest_line
        ws.column_dimensions[col_letter].width = min(max(max_len + 5, 12), 85)

    ws.freeze_panes = f"A{start_table_row + 1}"

    # Sheet ke-2: Analisis Butir Soal
    if df_butir is not None and not df_butir.empty:
        ws_b = wb.create_sheet(title="Analisis Butir Soal")
        b_cols = max(1, len(df_butir.columns))
        for c_i, h_b in enumerate([str(c).upper() for c in df_butir.columns], start=1):
            cell_h = ws_b.cell(row=1, column=c_i, value=h_b)
            cell_h.font = header_font
            cell_h.fill = header_fill
            cell_h.border = cell_border
            cell_h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_b.row_dimensions[1].height = 24

        for r_i, tup_b in enumerate(df_butir.itertuples(index=False, name=None), start=2):
            for c_i, v_b in enumerate(tup_b, start=1):
                c_cell = ws_b.cell(row=r_i, column=c_i, value=v_b)
                c_cell.font = Font(name="Calibri", size=10, color="0F172A")
                c_cell.border = cell_border
                c_cell.alignment = Alignment(horizontal="center" if c_i <= 4 else "left", vertical="center")
            ws_b.row_dimensions[r_i].height = 20

        for c_i in range(1, b_cols + 1):
            col_l = get_column_letter(c_i)
            m_len = max((len(str(ws_b.cell(row=rr, column=c_i).value or "")) for rr in range(1, ws_b.max_row + 1)), default=10)
            ws_b.column_dimensions[col_l].width = min(max(m_len + 5, 12), 45)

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
    page_title="Pemeriksa Soal - Sistem Koreksi & Rekap Nilai",
    page_icon="📝",
    layout="wide",
    initial_sidebar_state="expanded",
)

if "sudah_login" not in st.session_state:
    st.session_state["sudah_login"] = False
if "user_aktif" not in st.session_state:
    st.session_state["user_aktif"] = ""
if "role_aktif" not in st.session_state:
    st.session_state["role_aktif"] = "guru"
if "token_exp_aktif" not in st.session_state:
    st.session_state["token_exp_aktif"] = ""
if "api_key_input" not in st.session_state:
    st.session_state["api_key_input"] = muat_api_key_tersimpan()
if "hasil_evaluasi_tersimpan" not in st.session_state:
    st.session_state["hasil_evaluasi_tersimpan"] = []
if "absen_ai_resmi" not in st.session_state:
    st.session_state["absen_ai_resmi"] = []


def tampilkan_halaman_login():
    ta_now, _ = deteksi_periode_otomatis()

    st.markdown(
        """
        <style>
            @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

            html, body, [data-testid="stAppViewContainer"] {
                font-family: 'Plus Jakarta Sans', sans-serif !important;
                background:
                    radial-gradient(circle at 12% 18%, rgba(16, 185, 129, 0.22) 0%, transparent 38%),
                    radial-gradient(circle at 88% 82%, rgba(245, 158, 11, 0.14) 0%, transparent 40%),
                    linear-gradient(145deg, #06281E 0%, #0B3B2C 52%, #051E17 100%) !important;
            }

            [data-testid="stAppViewContainer"] p,
            [data-testid="stAppViewContainer"] label,
            [data-testid="stAppViewContainer"] div {
                color: #0F172A;
            }

            [data-testid="stHeader"],
            #MainMenu,
            section[data-testid="stSidebar"] {
                display: none !important;
            }

            .block-container {
                padding-top: 2.6rem !important;
                padding-bottom: 2.6rem !important;
                max-width: 1080px !important;
            }

            .brand-hero {
                background: linear-gradient(160deg, rgba(16, 185, 129, 0.16) 0%, rgba(6, 78, 59, 0.35) 100%);
                border: 1px solid rgba(110, 231, 183, 0.25);
                border-radius: 20px;
                padding: 32px 28px;
                height: 100%;
                display: flex;
                flex-direction: column;
                justify-content: space-between;
                box-shadow: 0 24px 48px rgba(0, 0, 0, 0.32);
            }
            .brand-tag {
                display: inline-block;
                background: rgba(16, 185, 129, 0.22);
                border: 1px solid rgba(110, 231, 183, 0.45);
                color: #A7F3D0 !important;
                font-size: 11.5px;
                font-weight: 700;
                letter-spacing: 0.6px;
                text-transform: uppercase;
                padding: 5px 12px;
                border-radius: 999px;
                margin-bottom: 16px;
            }
            .brand-heading {
                font-size: 27px;
                font-weight: 800;
                line-height: 1.22;
                color: #FFFFFF !important;
                margin: 0 0 12px 0;
            }
            .brand-desc {
                font-size: 13.5px;
                line-height: 1.6;
                color: #D1FAE5 !important;
                margin: 0 0 22px 0;
            }
            .brand-features {
                display: grid;
                gap: 10px;
                margin-bottom: 22px;
            }
            .brand-feat-item {
                background: rgba(4, 30, 23, 0.55);
                border: 1px solid rgba(110, 231, 183, 0.16);
                border-radius: 12px;
                padding: 11px 14px;
                font-size: 12.5px;
                color: #ECFDF5 !important;
            }
            .brand-feat-item strong {
                color: #6EE7B7 !important;
            }
            .brand-footer-meta {
                border-top: 1px solid rgba(110, 231, 183, 0.2);
                padding-top: 14px;
                font-size: 12px;
                color: #A7F3D0 !important;
            }

            div[data-testid="stVerticalBlockBorderWrapper"] {
                background-color: #FFFFFF !important;
                border-radius: 20px !important;
                padding: 30px 30px 26px 30px !important;
                box-shadow: 0 24px 52px rgba(0, 0, 0, 0.36) !important;
                border: 1px solid #E2E8F0 !important;
            }

            .login-kicker {
                font-size: 11.5px !important;
                font-weight: 800 !important;
                text-transform: uppercase;
                letter-spacing: 0.7px;
                color: #067655 !important;
                margin-bottom: 4px !important;
            }
            .judul-login {
                font-size: 23px !important;
                font-weight: 800 !important;
                color: #0F172A !important;
                margin: 0 0 4px 0 !important;
            }
            .subjudul-login {
                font-size: 13px !important;
                font-weight: 500 !important;
                color: #475569 !important;
                margin: 0 0 20px 0 !important;
            }
            .label-field {
                font-size: 12.5px !important;
                font-weight: 700 !important;
                color: #1E293B !important;
                margin-bottom: 6px !important;
            }

            div[data-testid="stForm"] {
                background-color: #FFFFFF !important;
                border: none !important;
                padding: 0 !important;
                box-shadow: none !important;
            }

            div[data-testid="stForm"] [data-testid="InputInstructions"] {
                display: none !important;
            }

            div[data-testid="stForm"] input {
                background-color: #F8FAFC !important;
                color: #0F172A !important;
                border: 1.5px solid #CBD5E1 !important;
                border-radius: 10px !important;
                padding: 11px 14px !important;
                font-size: 14px !important;
            }
            div[data-testid="stForm"] input:focus {
                border-color: #067655 !important;
                background-color: #FFFFFF !important;
            }

            div[data-testid="stFormSubmitButton"] button {
                background: linear-gradient(135deg, #067655 0%, #055E43 100%) !important;
                color: #FFFFFF !important;
                font-weight: 700 !important;
                font-size: 14.5px !important;
                border-radius: 10px !important;
                padding: 11px 20px !important;
                border: none !important;
                margin-top: 12px !important;
                box-shadow: 0 8px 18px rgba(6, 118, 85, 0.25) !important;
            }
            div[data-testid="stFormSubmitButton"] button:hover {
                background: linear-gradient(135deg, #055E43 0%, #044733 100%) !important;
            }

            .bantuan-admin-box {
                margin-top: 14px;
                background: #F8FAFC !important;
                border: 1px dashed #CBD5E1 !important;
                border-radius: 10px !important;
                padding: 11px 14px !important;
                font-size: 12px !important;
                line-height: 1.5 !important;
                color: #475569 !important;
            }
            .bantuan-admin-box strong {
                color: #0F172A !important;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    col_kiri, col_kanan = st.columns([1.15, 1.05], gap="large")

    with col_kiri:
        st.markdown(
            f"""
            <div class="brand-hero">
                <div>
                    <div class="brand-tag">Enterprise Exam Grading Suite</div>
                    <h1 class="brand-heading">Sistem Koreksi & Rekap Nilai Akademik</h1>
                    <p class="brand-desc">
                        Platform pemeriksaan lembar jawaban cerdas dengan autentikasi token terkunci per akun,
                        deteksi NISN otomatis, dan rekapitulasi nilai siap ekspor.
                    </p>
                    <div class="brand-features">
                        <div class="brand-feat-item">
                            <strong>🔒 Kunci Akun & Masa Semester:</strong> Token terkunci pada username terdaftar dan mengikuti masa berlaku yang ditetapkan.
                        </div>
                        <div class="brand-feat-item">
                            <strong>⚡ Koreksi PG & Essay Terstruktur:</strong> Penilaian otomatis dengan bobot poin per nomor serta penyesuaian manual yang fleksibel.
                        </div>
                        <div class="brand-feat-item">
                            <strong>📊 Rekap Terstandar (.XLSX):</strong> Otomatis menyusun identitas tingkatan, kelas, statistik kelas, analisis butir, dan nilai skala 0–100.
                        </div>
                    </div>
                </div>
                <div class="brand-footer-meta">
                    Tahun Ajaran: <strong>{ta_now}</strong> · © <strong>AR-Cell</strong>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with col_kanan:
        with st.container(border=True):
            st.markdown('<div class="login-kicker">Autentikasi Token</div>', unsafe_allow_html=True)
            st.markdown('<div class="judul-login">Masuk ke Workspace</div>', unsafe_allow_html=True)
            st.markdown(
                '<div class="subjudul-login">Gunakan username terdaftar beserta kode token akses Anda.</div>',
                unsafe_allow_html=True,
            )

            with st.form("form_login_token_enterprise"):
                st.markdown('<div class="label-field">Username</div>', unsafe_allow_html=True)
                u_in = st.text_input(
                    "Username",
                    placeholder="Masukkan username Anda",
                    label_visibility="collapsed",
                )
                st.markdown('<div class="label-field" style="margin-top:12px;">Kode Token</div>', unsafe_allow_html=True)
                t_in = st.text_input(
                    "Kode Token",
                    placeholder="Masukkan kode token Anda",
                    label_visibility="collapsed",
                )
                klik_masuk = st.form_submit_button("✓ Verifikasi & Masuk", use_container_width=True)

                if klik_masuk:
                    ok, u_res, role_res, exp_res, err_msg = verifikasi_dan_kunci_token_login(u_in, t_in)
                    if ok:
                        st.session_state["sudah_login"] = True
                        st.session_state["user_aktif"] = u_res
                        st.session_state["role_aktif"] = role_res
                        st.session_state["token_exp_aktif"] = exp_res
                        st.rerun()
                    else:
                        st.error(err_msg)

            st.markdown(
                """
                <div class="bantuan-admin-box">
                    <strong>Butuh Bantuan Akses?</strong> Jika token kedaluwarsa, belum diterima, atau terjadi gangguan/kendala saat verifikasi, silakan <strong>hubungi Admin</strong> untuk penerbitan atau pengecekan token akun Anda.
                </div>
                """,
                unsafe_allow_html=True,
            )


if not st.session_state["sudah_login"]:
    tampilkan_halaman_login()
    st.stop()


# ==============================================================================
# HALAMAN UTAMA DASHBOARD (SETELAH LOGIN TOKEN)
# ==============================================================================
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
        [data-testid="stToolbar"],
        [data-testid="stDecoration"],
        [data-testid="stStatusWidget"],
        [data-testid="manage-app-button"],
        .viewerBadge_container__r5tak,
        .viewerBadge_link__qRIco,
        .stAppDeployButton,
        #MainMenu {
            display: none !important;
            visibility: hidden !important;
            height: 0px !important;
            position: fixed !important;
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
kop_aktif = muat_kop_lembaga()

OPSI_KELAS_BAWAAN: dict[str, list[str]] = {
    "MA/SMA": [
        "X ALJAZARI",
        "X AZZAHRAWI",
        "XI ALFARABY",
        "XI ALKHAWARIZMI",
        "XII IBNU SINA",
        "XII ALBIRUNI",
    ],
    "MTS/SMP": [
        "VII A",
        "VII B",
        "VIII A",
        "VIII B",
        "IX A",
        "IX B",
    ],
    "MI/SD": [
        "KELAS 1",
        "KELAS 2",
        "KELAS 3",
        "KELAS 4",
        "KELAS 5",
        "KELAS 6",
    ],
}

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

    kkm_aktif = int(st.number_input("KKM Kelulusan:", min_value=1, max_value=100, value=75, step=1))

    st.markdown(
        f"""
        <div class="sidebar-periode">
            <strong>Username Terkunci:</strong> {st.session_state["user_aktif"]} ({st.session_state["role_aktif"]})<br>
            <strong>Masa Berlaku:</strong> {st.session_state.get("token_exp_aktif") or "Tanpa Masa Berlaku"}<br>
            <strong>Tahun Ajaran:</strong> {tahun_ajaran_aktif}<br>
            <strong>Semester:</strong> {semester_aktif} · <strong>KKM:</strong> {kkm_aktif}
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("**Tingkatan:**")
    tingkatan_pilihan = st.selectbox(
        "Pilih Tingkatan",
        options=["MA/SMA", "MTS/SMP", "MI/SD"],
        index=0,
        label_visibility="collapsed",
    )

    daftar_kelas_opsi = OPSI_KELAS_BAWAAN.get(tingkatan_pilihan, []) + ["Input Manual Kelas..."]
    st.markdown("**Kelas / Sheet:**")
    kelas_opsi_pilihan = st.selectbox(
        "Pilih Kelas",
        options=daftar_kelas_opsi,
        index=0,
        label_visibility="collapsed",
    )

    if kelas_opsi_pilihan == "Input Manual Kelas...":
        kelas_manual_in = st.text_input(
            "Ketik Nama Kelas Manual:",
            placeholder="Contoh: X IPA 1 atau VII Tahfidz",
        )
        kelas_pilihan = (kelas_manual_in or "").strip().upper() or "KELAS MANUAL"
    else:
        kelas_pilihan = kelas_opsi_pilihan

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
        st.session_state["role_aktif"] = "guru"
        st.rerun()

st.markdown(
    f"""
    <div class="topbar-box">
        <div class="topbar-brand">📝 ASISTEN KOREKSI & REKAP NILAI</div>
        <div class="topbar-badge">{tingkatan_pilihan} · {kelas_pilihan} · {tahun_ajaran_aktif}</div>
    </div>
    """,
    unsafe_allow_html=True,
)

# Pengaturan Identitas Lembaga / Kop Excel
with st.expander("🏫 Identitas Lembaga / Kop Rekap Excel", expanded=False):
    k_col1, k_col2, k_col3 = st.columns([1.4, 1.4, 1.2])
    with k_col1:
        kop_nama_in = st.text_input("Nama Lembaga / Judul Rekap:", value=kop_aktif.get("nama_lembaga", ""))
    with k_col2:
        kop_alamat_in = st.text_input("Alamat / Keterangan Singkat:", value=kop_aktif.get("alamat_lembaga", ""))
    with k_col3:
        kop_ttd_in = st.text_input("Penanda Tangan (Opsional):", value=kop_aktif.get("penanda_tangan", ""))

    if st.button("Simpan Identitas Lembaga"):
        kop_baru = {
            "nama_lembaga": (kop_nama_in or "").strip() or "REKAPITULASI NILAI UJIAN / EVALUASI",
            "alamat_lembaga": (kop_alamat_in or "").strip(),
            "penanda_tangan": (kop_ttd_in or "").strip(),
        }
        simpan_kop_lembaga(kop_baru)
        kop_aktif = kop_baru
        st.success("Identitas lembaga tersimpan.")
        st.rerun()

# Panel Admin: Terbitkan Token + Filter + Backup/Restore JSON
if st.session_state.get("role_aktif") == "admin":
    with st.expander("🎟️ Admin: Kelola & Backup Token (Admin 6 Digit · Guru 20 Digit)", expanded=False):
        records_tok = muat_tokens_db()

        def _ganti_peran_callback():
            peran_pil = st.session_state.get("adm_role_select", "guru")
            st.session_state["draft_token_val"] = buat_token_acak(role=peran_pil)

        def _acak_token_callback():
            peran_pil = st.session_state.get("adm_role_select", "guru")
            st.session_state["draft_token_val"] = buat_token_acak(role=peran_pil)

        def _terbitkan_token_callback(u_val, tok_val, exp_val, per_val, role_val):
            exp_kirim = None if role_val == "admin" else exp_val
            ok_t, msg_t, _ = terbitkan_token_terkunci(
                username_terikat=u_val,
                berlaku_sampai=exp_kirim,
                periode=per_val,
                role=role_val,
                token_kustom=tok_val,
            )
            if ok_t:
                st.session_state["token_terbit_msg"] = ("success", msg_t)
                st.session_state["draft_token_val"] = buat_token_acak(role=role_val)
            else:
                st.session_state["token_terbit_msg"] = ("error", msg_t)

        a_col1, a_col2, a_col3, a_col4 = st.columns([1.3, 1.0, 1.8, 1.3])
        with a_col1:
            u_target = st.text_input("Username Terkunci:", placeholder="Contoh: guru_fiqih")
        with a_col2:
            role_target = st.selectbox(
                "Peran:",
                options=["guru", "admin"],
                index=0,
                key="adm_role_select",
                on_change=_ganti_peran_callback,
            )
        if "draft_token_val" not in st.session_state:
            st.session_state["draft_token_val"] = buat_token_acak(role=role_target)
        with a_col3:
            label_tok_in = "Token Admin (6 Digit):" if role_target == "admin" else "Token Guru (20 Digit Acak):"
            tok_in = st.text_input(label_tok_in, key="draft_token_val")
        with a_col4:
            if role_target == "admin":
                st.text_input("Masa Berlaku:", value="Tanpa Masa Berlaku", disabled=True)
                exp_semester_in = None
            else:
                exp_semester_in = st.text_input("Berlaku Sampai (YYYY-MM-DD):", value=akhir_semester_otomatis())

        b_col1, b_col2, b_col3 = st.columns([1.2, 1.6, 1.4])
        with b_col1:
            st.button(
                "🎲 Acak Token 6 Digit" if role_target == "admin" else "🎲 Acak Token 20 Digit",
                on_click=_acak_token_callback,
            )
        with b_col2:
            st.button(
                "🔒 Terbitkan & Kunci ke Username",
                type="primary",
                on_click=_terbitkan_token_callback,
                args=(
                    u_target,
                    tok_in,
                    exp_semester_in,
                    f"{tahun_ajaran_aktif} · {semester_aktif}",
                    role_target,
                ),
            )
        with b_col3:
            st.download_button(
                label="💾 Backup JSON Token",
                data=json.dumps(records_tok, indent=2, ensure_ascii=False).encode("utf-8"),
                file_name=f"backup_token_{date.today().isoformat()}.json",
                mime="application/json",
            )

        up_backup_json = st.file_uploader("♻️ Restore Token dari File Backup JSON:", type=["json"], key="restore_tok_json")
        if up_backup_json is not None:
            try:
                data_restore = json.loads(up_backup_json.getvalue().decode("utf-8"))
                if isinstance(data_restore, list):
                    simpan_tokens_db(data_restore)
                    st.success(f"Berhasil me-restore {len(data_restore)} data token.")
                    st.rerun()
                else:
                    st.error("Format file JSON harus berupa daftar (list) token.")
            except Exception as err_r:
                st.error(f"Gagal membaca file backup: {err_r}")

        status_terbit = st.session_state.pop("token_terbit_msg", None)
        if status_terbit:
            jenis_msg, isi_msg = status_terbit
            if jenis_msg == "success":
                st.success(isi_msg)
            else:
                st.error(isi_msg)

        if records_tok:
            st.markdown("**Daftar Token Terkunci:**")
            filter_status_tok = st.selectbox(
                "Filter Status Token:",
                options=["Semua", "Aktif", "Kedaluwarsa / Nonaktif", "Sudah Diklaim", "Belum Diklaim"],
                index=0,
            )
            tabel_tok = []
            for r in records_tok:
                sah, label_st = cek_status_token_record(r)
                status_tampil = label_st if not sah else ("Aktif (Permanen)" if r.get("role") == "admin" else "Aktif")
                sudah_klaim = bool(r.get("sudah_diklaim"))

                if filter_status_tok == "Aktif" and not sah:
                    continue
                if filter_status_tok == "Kedaluwarsa / Nonaktif" and sah:
                    continue
                if filter_status_tok == "Sudah Diklaim" and not sudah_klaim:
                    continue
                if filter_status_tok == "Belum Diklaim" and sudah_klaim:
                    continue

                exp_tampil = "Tanpa Masa Berlaku" if r.get("role") == "admin" or not r.get("berlaku_sampai") else r.get("berlaku_sampai")
                tabel_tok.append({
                    "Username Terkunci": r.get("username_tampil", r.get("username_terikat", "-")),
                    "Peran": r.get("role", "guru"),
                    "Token": r.get("token_preview", "-"),
                    "Periode": r.get("periode", "-"),
                    "Masa Berlaku": exp_tampil,
                    "Sudah Diklaim": "Ya" if sudah_klaim else "Belum",
                    "Status": status_tampil,
                })
            st.dataframe(pd.DataFrame(tabel_tok), use_container_width=True, hide_index=True)

            pilihan_tok_id = st.selectbox(
                "Pilih Token untuk Diperpanjang / Diubah Status (Khusus Admin):",
                options=[r["id"] for r in records_tok],
                format_func=lambda tid: next(
                    (
                        f"{x['username_tampil']} ({x.get('role', 'guru')}) — {x['token_preview']}"
                        for x in records_tok
                        if x["id"] == tid
                    ),
                    tid,
                ),
            )
            m_col1, m_col2, m_col3 = st.columns([1.4, 1.2, 1.2])
            with m_col1:
                tgl_perpanjang = st.text_input("Tanggal Berlaku Baru (Guru):", value=akhir_semester_otomatis(), key="adm_exp_edit")
            with m_col2:
                st.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
                if st.button("📅 Perpanjang Semester"):
                    try:
                        date.fromisoformat(tgl_perpanjang.strip())
                        for r in records_tok:
                            if r["id"] == pilihan_tok_id:
                                if r.get("role") != "admin":
                                    r["berlaku_sampai"] = tgl_perpanjang.strip()
                                r["aktif"] = True
                        simpan_tokens_db(records_tok)
                        st.success("Masa berlaku / status token diperbarui.")
                        st.rerun()
                    except ValueError:
                        st.error("Format tanggal harus YYYY-MM-DD.")
            with m_col3:
                st.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
                if st.button("⛔ Cabut / Aktifkan"):
                    for r in records_tok:
                        if r["id"] == pilihan_tok_id:
                            r["aktif"] = not bool(r.get("aktif", True))
                    simpan_tokens_db(records_tok)
                    st.rerun()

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
                <h1 class="banner-title">{kop_aktif.get("nama_lembaga") or "SISTEM KOREKSI & REKAP NILAI"}</h1>
                <p class="banner-sub">Tingkatan {tingkatan_pilihan} · Kelas {kelas_pilihan} · Tahun Ajaran {tahun_ajaran_aktif}</p>
            </div>
            <div class="banner-pill">{sumber_jawaban}</div>
        </div>
        <div class="banner-meta">
            <div>
                <span class="banner-meta-label">TINGKATAN / KELAS</span>
                <span class="banner-meta-val">{tingkatan_pilihan} · {kelas_pilihan}</span>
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
if abs(total_bobot_diatur - 100.0) > 1e-6:
    st.warning(
        f"⚠️ Total bobot saat ini **{total_bobot_diatur:g} poin** (tidak sama dengan `100` poin). "
        "Nilai skala 0–100 tetap dihitung proporsional dari total bobot, atau sesuaikan bobot tiap soal agar berjumlah 100."
    )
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

    def panggil_gemini_dengan_retry(
        client: genai.Client,
        model: str,
        contents: list,
        config: types.GenerateContentConfig,
        max_coba: int = 4,
    ):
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
Anda adalah guru pemeriksa lembar jawaban untuk tingkatan {tingkatan_pilihan}, Kelas {kelas_pilihan} ({bentuk_soal}, {tahun_ajaran_aktif} {semester_aktif}).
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

# Bagian Hasil & Rekapitulasi (selalu tersedia untuk tambah peserta manual / susulan maupun melihat hasil)
st.markdown('<div class="section-card">', unsafe_allow_html=True)
st.markdown(f'<div class="daftar-title">📊 Hasil & Rekapitulasi — {tingkatan_pilihan} · Kelas {kelas_pilihan}</div>', unsafe_allow_html=True)

with st.expander("➕ Tambah Peserta Manual / Susulan ke Rekap", expanded=False):
    t_col1, t_col2, t_col3, t_col4 = st.columns([1.8, 1.3, 1.1, 1.8])
    with t_col1:
        add_nama = st.text_input("Nama Peserta Susulan:", placeholder="Contoh: Ahmad Fauzi", key="add_peserta_nama")
    with t_col2:
        add_nis = st.text_input("NIS/NISN:", placeholder="Contoh: 0081234567", key="add_peserta_nis")
    with t_col3:
        add_poin = st.number_input(
            f"Total Poin (Maks {total_bobot_diatur:g}):",
            min_value=0.0,
            max_value=float(max(total_bobot_diatur, 0.5)),
            value=0.0,
            step=0.5,
            key="add_peserta_poin",
        )
    with t_col4:
        add_catatan = st.text_input("Keterangan:", value="Peserta susulan / input manual", key="add_peserta_cat")

    if st.button("Simpan Peserta ke Rekap", type="primary"):
        if not add_nama.strip():
            st.warning("Isi nama peserta terlebih dahulu.")
        else:
            porsi = (float(add_poin) / total_bobot_diatur) if total_bobot_diatur > 0 else 0.0
            detail_susulan = [
                HasilNomor(
                    nomor=no_i,
                    jenis_soal="Pilihan Ganda" if no_i <= jumlah_pg else "Essay",
                    jawaban_peserta="-",
                    kunci_jawaban="-",
                    status="Input Manual",
                    tulisan_jelas=True,
                    poin_didapat=round(bobot_per_nomor[no_i] * porsi, 2),
                    poin_maksimal=float(bobot_per_nomor[no_i]),
                    catatan_singkat=add_catatan.strip() or "Input manual",
                ).model_dump()
                for no_i in range(1, jumlah_soal + 1)
            ]
            nilai_s_bulat = int(round((float(add_poin) / total_bobot_diatur) * 100)) if total_bobot_diatur > 0 else 0
            ev_susulan = EvaluasiLembar(
                halaman_kosong=False,
                nama_peserta=add_nama.strip(),
                nis_nisn=bersihkan_nis(add_nis),
                ringkasan_umum=add_catatan.strip() or "Peserta susulan / input manual",
                detail_soal=[HasilNomor.model_validate(x) for x in detail_susulan],
                total_poin_didapat=float(add_poin),
                total_poin_maksimal=float(total_bobot_diatur),
                nilai_skala_100=float(nilai_s_bulat),
            )
            st.session_state["hasil_evaluasi_tersimpan"].append({
                "filename": f"Manual_{add_nama.strip().replace(' ', '_')}",
                "data": ev_susulan.model_dump(),
                "error": None,
            })
            st.success(f"Peserta '{add_nama.strip()}' ditambahkan ke rekap.")
            st.rerun()

hasil_list = st.session_state.get("hasil_evaluasi_tersimpan", [])
if hasil_list:
    c_cari, c_urut, c_samar = st.columns([2.0, 1.5, 1.5])
    with c_cari:
        kata_cari_nama = st.text_input("Cari Nama Peserta:", placeholder="Ketik nama siswa untuk memfilter...")
    with c_urut:
        urutkan_berdasarkan = st.selectbox(
            "Urutkan Rekap:",
            options=["Sesuai Urutan Absen / Lembar", "Nama Peserta (A - Z)", "Nilai Tertinggi - Terendah"],
        )
    with c_samar:
        st.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
        hanya_tulisan_samar = st.checkbox("Hanya Perlu Cek Tulisan Samar", value=False)

    daftar_absen_rekap = gabungkan_daftar_absen(
        muat_data_absen_file(file_absen),
        parse_absen_dari_teks(daftar_absen_input),
        st.session_state.get("absen_ai_resmi", []),
    )

    rekap_rows = []
    akumulasi_butir: dict[int, list[float]] = {no_b: [] for no_b in range(1, jumlah_soal + 1)}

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

        detail_list = d.get("detail_soal", [])
        ada_samar = any(not x.get("tulisan_jelas", True) for x in detail_list)

        if kata_cari_nama.strip() and kata_cari_nama.strip().lower() not in nama_tersimpan_edit.lower():
            continue
        if hanya_tulisan_samar and not ada_samar:
            continue

        tot_d_awal = sum(float(x.get("poin_didapat", 0)) for x in detail_list)
        tot_m_awal = sum(float(x.get("poin_maksimal", 0)) for x in detail_list)
        nilai_bulat_awal = int(round((tot_d_awal / tot_m_awal) * 100)) if tot_m_awal > 0 else 0
        tanda_samar = " · Perlu Cek Tulisan Samar" if ada_samar else ""

        with st.expander(
            f"{fname} — {nama_tersimpan_edit} (NIS/NISN: {nis_tersimpan_edit}) | Nilai: {nilai_bulat_awal} ({tot_d_awal:g}/{tot_m_awal:g} poin){tanda_samar}",
            expanded=ada_samar or hanya_tulisan_samar or bool(kata_cari_nama.strip()) or (len(hasil_list) <= 3),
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

            for _, r_ed in edited_df.iterrows():
                try:
                    no_ed = int(r_ed["No"])
                    p_ed = float(r_ed["Poin Didapat"])
                    if no_ed in akumulasi_butir:
                        akumulasi_butir[no_ed].append(p_ed)
                except Exception:
                    pass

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
                "Ketuntasan": "Tuntas" if nilai_bulat >= kkm_aktif else "Belum Tuntas",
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

        # Analisis Butir Soal untuk Sheet ke-2 Excel
        baris_butir = []
        for no_b in range(1, jumlah_soal + 1):
            list_p = akumulasi_butir.get(no_b, [])
            rata_p = round(sum(list_p) / len(list_p), 2) if list_p else 0.0
            maks_p = float(bobot_per_nomor.get(no_b, 0.0))
            persen_p = round((rata_p / maks_p) * 100, 1) if maks_p > 0 else 0.0
            baris_butir.append({
                "No. Soal": no_b,
                "Jenis": "Pilihan Ganda" if no_b <= jumlah_pg else "Essay",
                "Bobot Maks": f"{maks_p:g}",
                "Rata-Rata Poin": rata_p,
                "Persentase Tercapai (%)": persen_p,
            })
        df_butir_soal = pd.DataFrame(baris_butir)

        excel_bytes = buat_excel_rapi(
            df_rekap,
            sheet_title=f"Rekap {kelas_pilihan}",
            kelas=kelas_pilihan,
            tingkatan=tingkatan_pilihan,
            tahun_ajaran=tahun_ajaran_aktif,
            semester=semester_aktif,
            kkm=kkm_aktif,
            kop_info=kop_aktif,
            df_butir=df_butir_soal,
        )
        nama_file_excel = f"Rekap_Nilai_{tingkatan_pilihan.replace('/', '-')}_{kelas_pilihan.replace(' ', '_')}_{tahun_ajaran_aktif.replace('/', '-')}.xlsx"
        st.download_button(
            label="📥 Unduh Rekapitulasi Excel (.XLSX)",
            data=excel_bytes,
            file_name=nama_file_excel,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
else:
    st.info("Belum ada hasil koreksi yang ditampilkan. Upload lembar jawaban atau gunakan **Tambah Peserta Manual / Susulan** di atas.")

st.markdown("</div>", unsafe_allow_html=True)from datetime import date, datetime
import difflib
import hashlib
import io
import json
import os
from pathlib import Path
import re
import secrets
import time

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

DATA_DIR = Path(".")
KEY_FILE = DATA_DIR / ".gemini_api_key.txt"
TOKENS_DB_FILE = DATA_DIR / ".semester_tokens_20d.json"


# ==============================================================================
# HELPER PERIODE SEMESTER & TOKEN (ADMIN 6 DIGIT TANPA EXP | GURU 20 DIGIT SEM)
# ==============================================================================
def deteksi_periode_otomatis(tanggal: datetime | date | None = None) -> tuple[str, str]:
    sekarang = tanggal or datetime.now()
    tahun = sekarang.year
    bulan = sekarang.month
    if bulan >= 7:
        return f"{tahun}/{tahun + 1}", "1 (Ganjil)"
    return f"{tahun - 1}/{tahun}", "2 (Genap)"


def akhir_semester_otomatis(tanggal: datetime | date | None = None) -> str:
    """
    Semester 1 (Ganjil): Juli - Desember -> berakhir 31 Desember tahun berjalan.
    Semester 2 (Genap): Januari - Juni -> berakhir 30 Juni tahun berjalan.
    """
    sekarang = tanggal or datetime.now()
    if sekarang.month >= 7:
        return f"{sekarang.year}-12-31"
    return f"{sekarang.year}-06-30"


def normalisasi_username(u: str) -> str:
    return re.sub(r"\s+", "", (u or "").strip().lower())


def hanya_angka(raw: str) -> str:
    return re.sub(r"\D", "", raw or "")


def format_token_tampil(digits: str, role: str = "guru") -> str:
    angka = hanya_angka(digits)
    if role == "admin":
        return angka[:6]
    if len(angka) == 20:
        return f"{angka[0:5]}-{angka[5:10]}-{angka[10:15]}-{angka[15:20]}"
    return (digits or "").strip()


def hash_token_angka(token_raw: str) -> str:
    angka = hanya_angka(token_raw)
    return hashlib.sha256(angka.encode("utf-8")).hexdigest()


def buat_token_acak(role: str = "guru") -> str:
    if role == "admin":
        return "".join(str(secrets.randbelow(10)) for _ in range(6))
    digits = "".join(str(secrets.randbelow(10)) for _ in range(20))
    return f"{digits[0:5]}-{digits[5:10]}-{digits[10:15]}-{digits[15:20]}"


def _seed_token_awal() -> list[dict]:
    """
    Token awal:
    - admin: 6 digit ("849201"), tanpa masa berlaku (berlaku_sampai = None).
    - guru: 20 digit ("56473-82910-65748-39201"), berlaku sampai akhir semester berjalan.
    """
    periode_str = f"{deteksi_periode_otomatis()[0]} · {deteksi_periode_otomatis()[1]}"
    exp_guru = akhir_semester_otomatis()
    tok_admin = "849201"
    tok_guru = "56473-82910-65748-39201"
    return [
        {
            "id": "TOK-ADMIN-INIT",
            "token_hash": hash_token_angka(tok_admin),
            "token_preview": tok_admin,
            "username_terikat": "admin",
            "username_tampil": "admin",
            "role": "admin",
            "periode": "Permanen (Tanpa Masa Berlaku)",
            "berlaku_sampai": None,
            "aktif": True,
            "sudah_diklaim": False,
            "diklaim_pada": None,
            "dibuat_pada": datetime.now().isoformat(),
        },
        {
            "id": "TOK-GURU-INIT",
            "token_hash": hash_token_angka(tok_guru),
            "token_preview": tok_guru,
            "username_terikat": "guru",
            "username_tampil": "guru",
            "role": "guru",
            "periode": periode_str,
            "berlaku_sampai": exp_guru,
            "aktif": True,
            "sudah_diklaim": False,
            "diklaim_pada": None,
            "dibuat_pada": datetime.now().isoformat(),
        },
    ]


def muat_tokens_db() -> list[dict]:
    if TOKENS_DB_FILE.exists():
        try:
            loaded = json.loads(TOKENS_DB_FILE.read_text(encoding="utf-8"))
            if isinstance(loaded, list) and loaded:
                return loaded
        except Exception:
            pass
    records = _seed_token_awal()
    simpan_tokens_db(records)
    return records


def simpan_tokens_db(records: list[dict]) -> None:
    TOKENS_DB_FILE.write_text(json.dumps(records, indent=2, ensure_ascii=False), encoding="utf-8")


def cek_status_token_record(rec: dict) -> tuple[bool, str]:
    if not rec.get("aktif", True):
        return False, "Dinonaktifkan Admin"

    if rec.get("role") == "admin" or not rec.get("berlaku_sampai"):
        return True, "Aktif (Tanpa Masa Berlaku)"

    tgl_exp_str = str(rec.get("berlaku_sampai", "")).strip()
    if tgl_exp_str:
        try:
            if date.today() > date.fromisoformat(tgl_exp_str):
                return False, f"Habis Masa Semester ({tgl_exp_str})"
        except ValueError:
            pass

    return True, "Aktif"


def terbitkan_token_terkunci(
    username_terikat: str,
    berlaku_sampai: str | None,
    periode: str,
    role: str = "guru",
    token_kustom: str = "",
) -> tuple[bool, str, str]:
    u_tampil = (username_terikat or "").strip()
    u_key = normalisasi_username(u_tampil)
    if len(u_key) < 3:
        return False, "Username terikat minimal 3 karakter.", ""

    panjang_wajib = 6 if role == "admin" else 20
    exp_final: str | None = None

    if role == "admin":
        exp_final = None
        periode_final = "Permanen (Tanpa Masa Berlaku)"
    else:
        exp_str = (berlaku_sampai or "").strip()
        try:
            date.fromisoformat(exp_str)
        except ValueError:
            return False, "Format tanggal berakhir harus YYYY-MM-DD.", ""
        exp_final = exp_str
        periode_final = periode.strip()

    if token_kustom.strip():
        angka = hanya_angka(token_kustom)
        if len(angka) != panjang_wajib:
            return False, f"Token {role} harus tepat {panjang_wajib} digit angka.", ""
        token_tampil = format_token_tampil(angka, role=role)
    else:
        token_tampil = buat_token_acak(role=role)

    h_baru = hash_token_angka(token_tampil)
    records = muat_tokens_db()

    for r in records:
        if secrets.compare_digest(r.get("token_hash", ""), h_baru):
            return False, "Token ini sudah pernah dibuat, silakan acak ulang.", ""

    new_rec = {
        "id": f"TOK-{secrets.token_hex(4).upper()}",
        "token_hash": h_baru,
        "token_preview": token_tampil,
        "username_terikat": u_key,
        "username_tampil": u_tampil,
        "role": role,
        "periode": periode_final,
        "berlaku_sampai": exp_final,
        "aktif": True,
        "sudah_diklaim": False,
        "diklaim_pada": None,
        "dibuat_pada": datetime.now().isoformat(),
    }
    records.append(new_rec)
    simpan_tokens_db(records)
    return True, f"Token {panjang_wajib} digit untuk '{u_tampil}' ({role}) berhasil dibuat.", token_tampil


def verifikasi_dan_kunci_token_login(
    username_input: str,
    token_input: str,
) -> tuple[bool, str, str, str, str]:
    """
    Mengembalikan: (sukses, username_tampil, role, label_masa_berlaku, pesan_error)
    """
    u_in = normalisasi_username(username_input)
    angka_tok = hanya_angka(token_input)

    if not u_in:
        return False, "", "", "", "Masukkan username terlebih dahulu."
    if len(angka_tok) not in (6, 20):
        return False, "", "", "", "Token harus terdiri dari 6 digit (Admin) atau 20 digit (Guru)."

    h_in = hash_token_angka(angka_tok)
    records = muat_tokens_db()

    for rec in records:
        if secrets.compare_digest(rec.get("token_hash", ""), h_in):
            role_rec = rec.get("role", "guru")
            panjang_cocok = 6 if role_rec == "admin" else 20
            if len(angka_tok) != panjang_cocok:
                return False, "", "", "", f"Format panjang token tidak sesuai untuk peran {role_rec}."

            if not rec.get("aktif", True):
                return False, "", "", "", "Token ini telah dinonaktifkan oleh admin."

            if rec.get("username_terikat") != u_in:
                return (
                    False,
                    "",
                    "",
                    "",
                    "Token ini terkunci untuk username lain dan tidak dapat digunakan oleh akun ini.",
                )

            tgl_exp_str = str(rec.get("berlaku_sampai") or "").strip()
            if role_rec != "admin" and tgl_exp_str:
                try:
                    if date.today() > date.fromisoformat(tgl_exp_str):
                        return (
                            False,
                            "",
                            "",
                            "",
                            f"Masa berlaku token semester ini telah habis pada {tgl_exp_str}. Hubungi admin untuk token semester baru.",
                        )
                except ValueError:
                    pass

            if not rec.get("sudah_diklaim"):
                rec["sudah_diklaim"] = True
                rec["diklaim_pada"] = datetime.now().isoformat()
                simpan_tokens_db(records)

            label_exp = "Tanpa Masa Berlaku" if role_rec == "admin" or not tgl_exp_str else tgl_exp_str
            return (
                True,
                rec.get("username_tampil", u_in),
                role_rec,
                label_exp,
                "",
            )

    if u_in == "admin" and angka_tok == "849201":
        return True, "admin", "admin", "Tanpa Masa Berlaku", ""

    return False, "", "", "", "Token tidak ditemukan atau tidak cocok dengan username."


# ==============================================================================
# HELPER API KEY, EKSTRAKSI DOKUMEN, ABSEN & EXCEL
# ==============================================================================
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
    tingkatan: str = "",
    tahun_ajaran: str = "",
    semester: str = "",
) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31] if sheet_title else "Rekap Nilai"

    total_kolom = max(1, len(df.columns))
    last_col_letter = get_column_letter(total_kolom)

    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = "REKAPITULASI NILAI UJIAN / EVALUASI"
    ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="067655")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 18

    ws.merge_cells(f"A2:{last_col_letter}2")
    ws["A2"] = f"TINGKAT {tingkatan.upper()} — KELAS {kelas.upper()}" if tingkatan else f"KELAS {kelas.upper()}"
    ws["A2"].font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24

    ws.merge_cells(f"A3:{last_col_letter}3")
    ws["A3"] = f"Tahun Ajaran {tahun_ajaran} · Semester {semester}"
    ws["A3"].font = Font(name="Calibri", size=10, italic=True, color="475569")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 18

    thick_bottom = Side(border_style="medium", color="067655")
    for c_idx in range(1, total_kolom + 1):
        ws.cell(row=3, column=c_idx).border = Border(bottom=thick_bottom)

    ws.row_dimensions[4].height = 8

    ws["A5"] = "TINGKATAN"
    ws["A5"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws["B5"] = f": {tingkatan}"
    ws["B5"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws.row_dimensions[5].height = 20

    ws["A6"] = "KELAS"
    ws["A6"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws["B6"] = f": {kelas}"
    ws["B6"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws.row_dimensions[6].height = 20

    ws["A7"] = "SEMESTER"
    ws["A7"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    info_sem_ta = f": {semester} ({tahun_ajaran})" if tahun_ajaran else f": {semester}"
    ws["B7"] = info_sem_ta
    ws["B7"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws.row_dimensions[7].height = 20

    ws.row_dimensions[8].height = 8

    start_table_row = 9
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
    page_title="Pemeriksa Soal - Sistem Koreksi & Rekap Nilai",
    page_icon="📝",
    layout="wide",
    initial_sidebar_state="expanded",
)

if "sudah_login" not in st.session_state:
    st.session_state["sudah_login"] = False
if "user_aktif" not in st.session_state:
    st.session_state["user_aktif"] = ""
if "role_aktif" not in st.session_state:
    st.session_state["role_aktif"] = "guru"
if "token_exp_aktif" not in st.session_state:
    st.session_state["token_exp_aktif"] = ""
if "api_key_input" not in st.session_state:
    st.session_state["api_key_input"] = muat_api_key_tersimpan()
if "hasil_evaluasi_tersimpan" not in st.session_state:
    st.session_state["hasil_evaluasi_tersimpan"] = []
if "absen_ai_resmi" not in st.session_state:
    st.session_state["absen_ai_resmi"] = []


def tampilkan_halaman_login():
    ta_now, _ = deteksi_periode_otomatis()

    st.markdown(
        """
        <style>
            @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

            html, body, [data-testid="stAppViewContainer"] {
                font-family: 'Plus Jakarta Sans', sans-serif !important;
                background:
                    radial-gradient(circle at 12% 18%, rgba(16, 185, 129, 0.22) 0%, transparent 38%),
                    radial-gradient(circle at 88% 82%, rgba(245, 158, 11, 0.14) 0%, transparent 40%),
                    linear-gradient(145deg, #06281E 0%, #0B3B2C 52%, #051E17 100%) !important;
            }

            [data-testid="stAppViewContainer"] p,
            [data-testid="stAppViewContainer"] label,
            [data-testid="stAppViewContainer"] div {
                color: #0F172A;
            }

            [data-testid="stHeader"],
            #MainMenu,
            section[data-testid="stSidebar"] {
                display: none !important;
            }

            .block-container {
                padding-top: 2.6rem !important;
                padding-bottom: 2.6rem !important;
                max-width: 1080px !important;
            }

            .brand-hero {
                background: linear-gradient(160deg, rgba(16, 185, 129, 0.16) 0%, rgba(6, 78, 59, 0.35) 100%);
                border: 1px solid rgba(110, 231, 183, 0.25);
                border-radius: 20px;
                padding: 32px 28px;
                height: 100%;
                display: flex;
                flex-direction: column;
                justify-content: space-between;
                box-shadow: 0 24px 48px rgba(0, 0, 0, 0.32);
            }
            .brand-tag {
                display: inline-block;
                background: rgba(16, 185, 129, 0.22);
                border: 1px solid rgba(110, 231, 183, 0.45);
                color: #A7F3D0 !important;
                font-size: 11.5px;
                font-weight: 700;
                letter-spacing: 0.6px;
                text-transform: uppercase;
                padding: 5px 12px;
                border-radius: 999px;
                margin-bottom: 16px;
            }
            .brand-heading {
                font-size: 27px;
                font-weight: 800;
                line-height: 1.22;
                color: #FFFFFF !important;
                margin: 0 0 12px 0;
            }
            .brand-desc {
                font-size: 13.5px;
                line-height: 1.6;
                color: #D1FAE5 !important;
                margin: 0 0 22px 0;
            }
            .brand-features {
                display: grid;
                gap: 10px;
                margin-bottom: 22px;
            }
            .brand-feat-item {
                background: rgba(4, 30, 23, 0.55);
                border: 1px solid rgba(110, 231, 183, 0.16);
                border-radius: 12px;
                padding: 11px 14px;
                font-size: 12.5px;
                color: #ECFDF5 !important;
            }
            .brand-feat-item strong {
                color: #6EE7B7 !important;
            }
            .brand-footer-meta {
                border-top: 1px solid rgba(110, 231, 183, 0.2);
                padding-top: 14px;
                font-size: 12px;
                color: #A7F3D0 !important;
            }

            div[data-testid="stVerticalBlockBorderWrapper"] {
                background-color: #FFFFFF !important;
                border-radius: 20px !important;
                padding: 30px 30px 26px 30px !important;
                box-shadow: 0 24px 52px rgba(0, 0, 0, 0.36) !important;
                border: 1px solid #E2E8F0 !important;
            }

            .login-kicker {
                font-size: 11.5px !important;
                font-weight: 800 !important;
                text-transform: uppercase;
                letter-spacing: 0.7px;
                color: #067655 !important;
                margin-bottom: 4px !important;
            }
            .judul-login {
                font-size: 23px !important;
                font-weight: 800 !important;
                color: #0F172A !important;
                margin: 0 0 4px 0 !important;
            }
            .subjudul-login {
                font-size: 13px !important;
                font-weight: 500 !important;
                color: #475569 !important;
                margin: 0 0 20px 0 !important;
            }
            .label-field {
                font-size: 12.5px !important;
                font-weight: 700 !important;
                color: #1E293B !important;
                margin-bottom: 6px !important;
            }

            div[data-testid="stForm"] {
                background-color: #FFFFFF !important;
                border: none !important;
                padding: 0 !important;
                box-shadow: none !important;
            }

            div[data-testid="stForm"] [data-testid="InputInstructions"] {
                display: none !important;
            }

            div[data-testid="stForm"] input {
                background-color: #F8FAFC !important;
                color: #0F172A !important;
                border: 1.5px solid #CBD5E1 !important;
                border-radius: 10px !important;
                padding: 11px 14px !important;
                font-size: 14px !important;
            }
            div[data-testid="stForm"] input:focus {
                border-color: #067655 !important;
                background-color: #FFFFFF !important;
            }

            div[data-testid="stFormSubmitButton"] button {
                background: linear-gradient(135deg, #067655 0%, #055E43 100%) !important;
                color: #FFFFFF !important;
                font-weight: 700 !important;
                font-size: 14.5px !important;
                border-radius: 10px !important;
                padding: 11px 20px !important;
                border: none !important;
                margin-top: 12px !important;
                box-shadow: 0 8px 18px rgba(6, 118, 85, 0.25) !important;
            }
            div[data-testid="stFormSubmitButton"] button:hover {
                background: linear-gradient(135deg, #055E43 0%, #044733 100%) !important;
            }

            .bantuan-admin-box {
                margin-top: 14px;
                background: #F8FAFC !important;
                border: 1px dashed #CBD5E1 !important;
                border-radius: 10px !important;
                padding: 11px 14px !important;
                font-size: 12px !important;
                line-height: 1.5 !important;
                color: #475569 !important;
            }
            .bantuan-admin-box strong {
                color: #0F172A !important;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    col_kiri, col_kanan = st.columns([1.15, 1.05], gap="large")

    with col_kiri:
        st.markdown(
            f"""
            <div class="brand-hero">
                <div>
                    <div class="brand-tag">Enterprise Exam Grading Suite</div>
                    <h1 class="brand-heading">Sistem Koreksi & Rekap Nilai Akademik</h1>
                    <p class="brand-desc">
                        Platform pemeriksaan lembar jawaban cerdas dengan autentikasi token terkunci per akun,
                        deteksi NISN otomatis, dan rekapitulasi nilai siap ekspor.
                    </p>
                    <div class="brand-features">
                        <div class="brand-feat-item">
                            <strong>🔒 Kunci Akun & Masa Semester:</strong> Token terkunci pada username terdaftar dan mengikuti masa berlaku yang ditetapkan.
                        </div>
                        <div class="brand-feat-item">
                            <strong>⚡ Koreksi PG & Essay Terstruktur:</strong> Penilaian otomatis dengan bobot poin per nomor serta penyesuaian manual yang fleksibel.
                        </div>
                        <div class="brand-feat-item">
                            <strong>📊 Rekap Terstandar (.XLSX):</strong> Otomatis menyusun identitas tingkatan, kelas, total poin, dan nilai skala 0–100 dalam format siap unduh.
                        </div>
                    </div>
                </div>
                <div class="brand-footer-meta">
                    Tahun Ajaran: <strong>{ta_now}</strong> · © <strong>AR-Cell</strong>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with col_kanan:
        with st.container(border=True):
            st.markdown('<div class="login-kicker">Autentikasi Token</div>', unsafe_allow_html=True)
            st.markdown('<div class="judul-login">Masuk ke Workspace</div>', unsafe_allow_html=True)
            st.markdown(
                '<div class="subjudul-login">Gunakan username terdaftar beserta kode token akses Anda.</div>',
                unsafe_allow_html=True,
            )

            with st.form("form_login_token_enterprise"):
                st.markdown('<div class="label-field">Username</div>', unsafe_allow_html=True)
                u_in = st.text_input(
                    "Username",
                    placeholder="Masukkan username Anda",
                    label_visibility="collapsed",
                )
                st.markdown('<div class="label-field" style="margin-top:12px;">Kode Token</div>', unsafe_allow_html=True)
                t_in = st.text_input(
                    "Kode Token",
                    placeholder="Masukkan kode token Anda",
                    label_visibility="collapsed",
                )
                klik_masuk = st.form_submit_button("✓ Verifikasi & Masuk", use_container_width=True)

                if klik_masuk:
                    ok, u_res, role_res, exp_res, err_msg = verifikasi_dan_kunci_token_login(u_in, t_in)
                    if ok:
                        st.session_state["sudah_login"] = True
                        st.session_state["user_aktif"] = u_res
                        st.session_state["role_aktif"] = role_res
                        st.session_state["token_exp_aktif"] = exp_res
                        st.rerun()
                    else:
                        st.error(err_msg)

            st.markdown(
                """
                <div class="bantuan-admin-box">
                    <strong>Butuh Bantuan Akses?</strong> Jika token kedaluwarsa, belum diterima, atau terjadi gangguan/kendala saat verifikasi, silakan <strong>hubungi Admin</strong> untuk penerbitan atau pengecekan token akun Anda.
                </div>
                """,
                unsafe_allow_html=True,
            )


if not st.session_state["sudah_login"]:
    tampilkan_halaman_login()
    st.stop()


# ==============================================================================
# HALAMAN UTAMA DASHBOARD (SETELAH LOGIN TOKEN)
# ==============================================================================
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
        [data-testid="stToolbar"],
        [data-testid="stDecoration"],
        [data-testid="stStatusWidget"],
        [data-testid="manage-app-button"],
        .viewerBadge_container__r5tak,
        .viewerBadge_link__qRIco,
        .stAppDeployButton,
        #MainMenu {
            display: none !important;
            visibility: hidden !important;
            height: 0px !important;
            position: fixed !important;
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

OPSI_KELAS_BAWAAN: dict[str, list[str]] = {
    "MA/SMA": [
        "X ALJAZARI",
        "X AZZAHRAWI",
        "XI ALFARABY",
        "XI ALKHAWARIZMI",
        "XII IBNU SINA",
        "XII ALBIRUNI",
    ],
    "MTS/SMP": [
        "VII A",
        "VII B",
        "VIII A",
        "VIII B",
        "IX A",
        "IX B",
    ],
    "MI/SD": [
        "KELAS 1",
        "KELAS 2",
        "KELAS 3",
        "KELAS 4",
        "KELAS 5",
        "KELAS 6",
    ],
}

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
            <strong>Username Terkunci:</strong> {st.session_state["user_aktif"]} ({st.session_state["role_aktif"]})<br>
            <strong>Masa Berlaku:</strong> {st.session_state.get("token_exp_aktif") or "Tanpa Masa Berlaku"}<br>
            <strong>Tahun Ajaran:</strong> {tahun_ajaran_aktif}<br>
            <strong>Semester:</strong> {semester_aktif}
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("**Tingkatan:**")
    tingkatan_pilihan = st.selectbox(
        "Pilih Tingkatan",
        options=["MA/SMA", "MTS/SMP", "MI/SD"],
        index=0,
        label_visibility="collapsed",
    )

    daftar_kelas_opsi = OPSI_KELAS_BAWAAN.get(tingkatan_pilihan, []) + ["Input Manual Kelas..."]
    st.markdown("**Kelas / Sheet:**")
    kelas_opsi_pilihan = st.selectbox(
        "Pilih Kelas",
        options=daftar_kelas_opsi,
        index=0,
        label_visibility="collapsed",
    )

    if kelas_opsi_pilihan == "Input Manual Kelas...":
        kelas_manual_in = st.text_input(
            "Ketik Nama Kelas Manual:",
            placeholder="Contoh: X IPA 1 atau VII Tahfidz",
        )
        kelas_pilihan = (kelas_manual_in or "").strip().upper() or "KELAS MANUAL"
    else:
        kelas_pilihan = kelas_opsi_pilihan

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
        st.session_state["role_aktif"] = "guru"
        st.rerun()

st.markdown(
    f"""
    <div class="topbar-box">
        <div class="topbar-brand">📝 ASISTEN KOREKSI & REKAP NILAI</div>
        <div class="topbar-badge">{tingkatan_pilihan} · {kelas_pilihan} · {tahun_ajaran_aktif}</div>
    </div>
    """,
    unsafe_allow_html=True,
)

# Panel Admin: Terbitkan Token (Admin 6 digit tanpa exp | Guru 20 digit per semester)
if st.session_state.get("role_aktif") == "admin":
    with st.expander("🎟️ Admin: Terbitkan Token (Admin 6 Digit Permanen · Guru 20 Digit Semester)", expanded=False):
        records_tok = muat_tokens_db()

        def _ganti_peran_callback():
            peran_pil = st.session_state.get("adm_role_select", "guru")
            st.session_state["draft_token_val"] = buat_token_acak(role=peran_pil)

        def _acak_token_callback():
            peran_pil = st.session_state.get("adm_role_select", "guru")
            st.session_state["draft_token_val"] = buat_token_acak(role=peran_pil)

        def _terbitkan_token_callback(u_val, tok_val, exp_val, per_val, role_val):
            exp_kirim = None if role_val == "admin" else exp_val
            ok_t, msg_t, _ = terbitkan_token_terkunci(
                username_terikat=u_val,
                berlaku_sampai=exp_kirim,
                periode=per_val,
                role=role_val,
                token_kustom=tok_val,
            )
            if ok_t:
                st.session_state["token_terbit_msg"] = ("success", msg_t)
                st.session_state["draft_token_val"] = buat_token_acak(role=role_val)
            else:
                st.session_state["token_terbit_msg"] = ("error", msg_t)

        a_col1, a_col2, a_col3, a_col4 = st.columns([1.3, 1.0, 1.8, 1.3])
        with a_col1:
            u_target = st.text_input("Username Terkunci:", placeholder="Contoh: guru_fiqih")
        with a_col2:
            role_target = st.selectbox(
                "Peran:",
                options=["guru", "admin"],
                index=0,
                key="adm_role_select",
                on_change=_ganti_peran_callback,
            )
        if "draft_token_val" not in st.session_state:
            st.session_state["draft_token_val"] = buat_token_acak(role=role_target)
        with a_col3:
            label_tok_in = "Token Admin (6 Digit):" if role_target == "admin" else "Token Guru (20 Digit Acak):"
            tok_in = st.text_input(label_tok_in, key="draft_token_val")
        with a_col4:
            if role_target == "admin":
                st.text_input("Masa Berlaku:", value="Tanpa Masa Berlaku", disabled=True)
                exp_semester_in = None
            else:
                exp_semester_in = st.text_input("Berlaku Sampai (YYYY-MM-DD):", value=akhir_semester_otomatis())

        b_col1, b_col2 = st.columns([1.3, 2.2])
        with b_col1:
            st.button(
                "🎲 Acak Token 6 Digit" if role_target == "admin" else "🎲 Acak Token 20 Digit",
                on_click=_acak_token_callback,
            )
        with b_col2:
            st.button(
                "🔒 Terbitkan & Kunci ke Username",
                type="primary",
                on_click=_terbitkan_token_callback,
                args=(
                    u_target,
                    tok_in,
                    exp_semester_in,
                    f"{tahun_ajaran_aktif} · {semester_aktif}",
                    role_target,
                ),
            )

        status_terbit = st.session_state.pop("token_terbit_msg", None)
        if status_terbit:
            jenis_msg, isi_msg = status_terbit
            if jenis_msg == "success":
                st.success(isi_msg)
            else:
                st.error(isi_msg)

        if records_tok:
            st.markdown("**Daftar Token Terkunci:**")
            tabel_tok = []
            for r in records_tok:
                sah, label_st = cek_status_token_record(r)
                exp_tampil = "Tanpa Masa Berlaku" if r.get("role") == "admin" or not r.get("berlaku_sampai") else r.get("berlaku_sampai")
                tabel_tok.append({
                    "Username Terkunci": r.get("username_tampil", r.get("username_terikat", "-")),
                    "Peran": r.get("role", "guru"),
                    "Token": r.get("token_preview", "-"),
                    "Periode": r.get("periode", "-"),
                    "Masa Berlaku": exp_tampil,
                    "Sudah Diklaim": "Ya" if r.get("sudah_diklaim") else "Belum",
                    "Status": label_st if not sah else ("Aktif (Permanen)" if r.get("role") == "admin" else "Aktif"),
                })
            st.dataframe(pd.DataFrame(tabel_tok), use_container_width=True, hide_index=True)

            pilihan_tok_id = st.selectbox(
                "Pilih Token untuk Diperpanjang / Diubah Status (Khusus Admin):",
                options=[r["id"] for r in records_tok],
                format_func=lambda tid: next(
                    (
                        f"{x['username_tampil']} ({x.get('role', 'guru')}) — {x['token_preview']}"
                        for x in records_tok
                        if x["id"] == tid
                    ),
                    tid,
                ),
            )
            m_col1, m_col2, m_col3 = st.columns([1.4, 1.2, 1.2])
            with m_col1:
                tgl_perpanjang = st.text_input("Tanggal Berlaku Baru (Guru):", value=akhir_semester_otomatis(), key="adm_exp_edit")
            with m_col2:
                st.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
                if st.button("📅 Perpanjang Semester"):
                    try:
                        date.fromisoformat(tgl_perpanjang.strip())
                        for r in records_tok:
                            if r["id"] == pilihan_tok_id:
                                if r.get("role") != "admin":
                                    r["berlaku_sampai"] = tgl_perpanjang.strip()
                                r["aktif"] = True
                        simpan_tokens_db(records_tok)
                        st.success("Masa berlaku / status token diperbarui.")
                        st.rerun()
                    except ValueError:
                        st.error("Format tanggal harus YYYY-MM-DD.")
            with m_col3:
                st.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
                if st.button("⛔ Cabut / Aktifkan"):
                    for r in records_tok:
                        if r["id"] == pilihan_tok_id:
                            r["aktif"] = not bool(r.get("aktif", True))
                    simpan_tokens_db(records_tok)
                    st.rerun()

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
                <h1 class="banner-title">SISTEM KOREKSI & REKAP NILAI</h1>
                <p class="banner-sub">Tingkatan {tingkatan_pilihan} · Kelas {kelas_pilihan} · Tahun Ajaran {tahun_ajaran_aktif}</p>
            </div>
            <div class="banner-pill">{sumber_jawaban}</div>
        </div>
        <div class="banner-meta">
            <div>
                <span class="banner-meta-label">TINGKATAN / KELAS</span>
                <span class="banner-meta-val">{tingkatan_pilihan} · {kelas_pilihan}</span>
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

    def panggil_gemini_dengan_retry(
        client: genai.Client,
        model: str,
        contents: list,
        config: types.GenerateContentConfig,
        max_coba: int = 4,
    ):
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
Anda adalah guru pemeriksa lembar jawaban untuk tingkatan {tingkatan_pilihan}, Kelas {kelas_pilihan} ({bentuk_soal}, {tahun_ajaran_aktif} {semester_aktif}).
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
    st.markdown(f'<div class="daftar-title">📊 Hasil & Rekapitulasi — {tingkatan_pilihan} · Kelas {kelas_pilihan}</div>', unsafe_allow_html=True)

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
            tingkatan=tingkatan_pilihan,
            tahun_ajaran=tahun_ajaran_aktif,
            semester=semester_aktif,
        )
        nama_file_excel = f"Rekap_Nilai_{tingkatan_pilihan.replace('/', '-')}_{kelas_pilihan.replace(' ', '_')}_{tahun_ajaran_aktif.replace('/', '-')}.xlsx"
        st.download_button(
            label="📥 Unduh Rekapitulasi Excel (.XLSX)",
            data=excel_bytes,
            file_name=nama_file_excel,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

    st.markdown("</div>", unsafe_allow_html=True)
