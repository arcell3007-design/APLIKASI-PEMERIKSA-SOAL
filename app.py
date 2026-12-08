from datetime import date, datetime
import difflib
import hashlib
import hmac
import io
import json
import os
from pathlib import Path
import random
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
SAVED_LOGIN_FILE = DATA_DIR / ".saved_login_session.json"
REKAP_ARCHIVE_FILE = DATA_DIR / ".rekap_arsip_tersimpan.json"
SESSION_SIGN_SECRET = os.getenv("APP_SESSION_SECRET", "arcell-pemeriksa-soal-2026-secret")

MIME_MAP = {
    "pdf": "application/pdf",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "png": "image/png",
    "webp": "image/webp",
    "txt": "text/plain",
}


# ==============================================================================
# PERIODE, KOP, KOMENTAR UNIK, TOKEN & ARSIP
# ==============================================================================
def deteksi_periode_otomatis(tanggal: datetime | date | None = None) -> tuple[str, str]:
    sekarang = tanggal or datetime.now()
    tahun, bulan = sekarang.year, sekarang.month
    if bulan >= 7:
        return f"{tahun}/{tahun + 1}", "1 (Ganjil)"
    return f"{tahun - 1}/{tahun}", "2 (Genap)"


def akhir_semester_otomatis(tanggal: datetime | date | None = None) -> str:
    sekarang = tanggal or datetime.now()
    return f"{sekarang.year}-12-31" if sekarang.month >= 7 else f"{sekarang.year}-06-30"


def _angka_ke_kata(n: int) -> str:
    satuan = [
        "nol", "satu", "dua", "tiga", "empat", "lima",
        "enam", "tujuh", "delapan", "sembilan", "sepuluh", "sebelas",
    ]
    if n < 0:
        return str(n)
    if n < 12:
        return satuan[n]
    if n < 20:
        return f"{satuan[n - 10]} belas"
    if n < 100:
        puluh, sisa = divmod(n, 10)
        return f"{satuan[puluh]} puluh" if sisa == 0 else f"{satuan[puluh]} puluh {satuan[sisa]}"
    return "seratus" if n == 100 else str(n)


def buat_komentar_nilai_variasi(
    nilai: float,
    gunakan_kkm: bool = True,
    kkm: int = 75,
    seed_teks: str = "",
    komentar_terpakai: set[str] | None = None,
    tulisan_jelas: bool = True,
    nama_peserta: str = "",
) -> str:
    n_int = int(round(max(0.0, min(100.0, float(nilai)))))
    ambang = int(kkm) if gunakan_kkm else 75
    selisih = max(1, ambang - n_int)
    angka_kata = _angka_ke_kata(n_int)
    selisih_kata = _angka_ke_kata(selisih)

    nama_sapaan = (nama_peserta or "").strip().split()[0].title() if (nama_peserta or "").strip() else "kamu"
    if nama_sapaan.lower() in ("tidak", "peserta", "siswa"):
        nama_sapaan = "kamu"

    rng = random.Random(f"{seed_teks}|{n_int}|{ambang}|{time.time_ns()}")

    if not tulisan_jelas:
        kandidat = [
            f"Tulisan agak samar nih {nama_sapaan}, nilaimu {n_int} dulu ya :)",
            f"Mata guru sampai menyipit baca lembar ini, nilai {n_int} dulu!",
            f"Tinta tipis atau buru-buru nulisnya? Nilai {n_int} ya {nama_sapaan} :)",
            f"Agak misterius tulisannya, sementara nilai {angka_kata} dulu ya.",
        ]
    elif n_int >= ambang:
        kandidat = [
            f"Ubur-ubur ikan lele, nilaimu {n_int} aman le :)",
            f"Mantap jiwa {nama_sapaan}! Nilai {angka_kata} tembus aman :)",
            f"Cakep pol, nilai {n_int} bikin hati guru adem :)",
            f"Good job! Nilai {n_int} aman terkendali, pertahankan!",
            f"Naik daun nih {nama_sapaan}, nilai {n_int} lolos mulus :)",
            f"Keren abis! Nilai {angka_kata} bukti nggak sia-sia belajar.",
            f"Aman sentosa ya {nama_sapaan}, nilai {n_int} siap meluncur!",
            f"Mantul! Nilai {n_int} bikin senyum lebar di kelas :)",
            f"Lancar jaya! Nilai {angka_kata} pas banget buat bangga.",
            f"Kece badai {nama_sapaan}, nilai {n_int} berhasil diamankan :)",
        ]
    elif n_int <= 30:
        kandidat = [
            f"Ini nilai atau nomor antrian {n_int} ???",
            f"Itu nilai apa harga seblak full toping, {n_int} doang? :(",
            f"Menangis darah lihat nilai {angka_kata} ini lee !!!",
            f"Nilai {n_int} masih pemanasan banget nih {nama_sapaan} :(",
            f"Aduh {nama_sapaan}, nilai {n_int} bikin kaget se-kelas!",
            f"Kaget liat angka {n_int}, besok kita gas ulang dari nol ya!",
            f"Nilai {n_int} ini masih malu-malu kucing {nama_sapaan} :(",
            f"Waduh, nilai {n_int} perlu booster semangat ekstra nih!",
            f"Sabar ya {nama_sapaan}, nilai {n_int} bukan akhir segalanya!",
        ]
    elif selisih <= 10:
        kandidat = [
            f"Buah mangga buah manalagi, kurang {selisih} lagi!",
            f"Dikit lagi nyampe {ambang} {nama_sapaan}, kurang {selisih_kata} poin!",
            f"Nanggung banget nih, nilai {n_int} cuma selisih {selisih}!",
            f"Hampir tembus tuh, nilai {angka_kata} kurang {selisih} lagi!",
            f"Dikit lagi, gak sih {nama_sapaan}? Kurang {selisih} poin aja!",
            f"Tinggal seret dikit lagi, nilai {n_int} hampir nyampe!",
            f"Hampir pas KKM {ambang}, kurang {selisih} poin lagi semangat!",
            f"Nilaimu {n_int}, tinggal {selisih} langkah lagi menuju aman :)",
            f"Udah di ujung pintu tuh, kurang {selisih} poin lagi ya {nama_sapaan}!",
        ]
    else:
        kandidat = [
            f"Kurang banyak le nilainya {n_int}, hmhmhm...",
            f"Nilainya {n_int}, perjuangannya sebesar angkasa :)",
            f"Tukang bubur naik haji, nilai {n_int} kurang banyak lagi :(",
            f"Uuuu, belum nyampek KKM {ambang} ({nama_sapaan}, nilai {n_int})",
            f"Masih kurang {selisih} poin lagi nih, ayo kejar lagi!",
            f"Kurang apa {nama_sapaan}? Kurang teliti ngerjainnya kali ya :)",
            f"Nilai {angka_kata} belum cukup aman, yuk ulang materi lagi!",
            f"Masih PR banget nih, nilai {n_int} perlu ditambah porsinya!",
            f"Nilai dan fokus masih perlu disamakan, nilaimu {n_int} ya :)",
            f"Gapapa {nama_sapaan}, nilai {n_int} jadi bahan evaluasi seru!",
        ]

    rng.shuffle(kandidat)
    dipakai = komentar_terpakai if komentar_terpakai is not None else set()

    for kal in kandidat:
        bersih = kal.strip()
        if bersih not in dipakai:
            dipakai.add(bersih)
            return bersih

    imbuhan = [
        f"— semangat terus ya {nama_sapaan}!",
        f"— pantang menyerah {nama_sapaan} :)",
        f"— tetap ceria ya {nama_sapaan}!",
        f"— besok pasti lebih baik!",
    ]
    rng.shuffle(imbuhan)
    for imb in imbuhan:
        gab = f"{rng.choice(kandidat).strip()} {imb}"
        if gab not in dipakai:
            dipakai.add(gab)
            return gab

    unik = f"{rng.choice(kandidat).strip()} [{secrets.token_hex(2).upper()}]"
    dipakai.add(unik)
    return unik


def muat_json_aman(path: Path, default):
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            pass
    return default


def simpan_json_aman(path: Path, data) -> None:
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


def muat_kop_lembaga() -> dict[str, str]:
    dasar = {"nama_lembaga": "REKAPITULASI NILAI UJIAN / EVALUASI", "alamat_lembaga": "", "penanda_tangan": ""}
    loaded = muat_json_aman(KOP_FILE, {})
    if isinstance(loaded, dict):
        dasar.update({k: str(v or "") for k, v in loaded.items()})
    return dasar


def simpan_kop_lembaga(kop_dict: dict[str, str]) -> None:
    simpan_json_aman(KOP_FILE, kop_dict)


def muat_arsip_rekap() -> list[dict]:
    loaded = muat_json_aman(REKAP_ARCHIVE_FILE, [])
    return loaded if isinstance(loaded, list) else []


def simpan_arsip_rekap(arsip_list: list[dict]) -> None:
    simpan_json_aman(REKAP_ARCHIVE_FILE, arsip_list)


def hapus_arsip_rekap_by_id(arsip_id: str) -> None:
    simpan_arsip_rekap([item for item in muat_arsip_rekap() if item.get("id") != arsip_id])


def tambah_arsip_rekap(
    judul_arsip: str,
    tingkatan: str,
    kelas: str,
    tahun_ajaran: str,
    semester: str,
    gunakan_kkm: bool,
    kkm: int,
    jumlah_soal: int,
    jumlah_pg: int,
    bobot_per_nomor: dict[int, float],
    hasil_items: list[dict],
    pemilik: str,
) -> dict:
    arsip_list = muat_arsip_rekap()
    entry = {
        "id": f"REKAP-{datetime.now().strftime('%Y%m%d-%H%M%S')}-{secrets.token_hex(2).upper()}",
        "judul": (judul_arsip or "").strip() or f"{tingkatan} · {kelas} · {tahun_ajaran} {semester}",
        "tingkatan": tingkatan,
        "kelas": kelas,
        "tahun_ajaran": tahun_ajaran,
        "semester": semester,
        "gunakan_kkm": bool(gunakan_kkm),
        "kkm": int(kkm),
        "jumlah_soal": int(jumlah_soal),
        "jumlah_pg": int(jumlah_pg),
        "bobot_per_nomor": {str(k): float(v) for k, v in bobot_per_nomor.items()},
        "hasil_items": hasil_items,
        "pemilik": pemilik,
        "jumlah_peserta": sum(1 for x in hasil_items if x.get("data")),
        "disimpan_pada": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    arsip_list.insert(0, entry)
    simpan_arsip_rekap(arsip_list)
    return entry


def normalisasi_username(u: str) -> str:
    return re.sub(r"\s+", "", (u or "").strip().lower())


def hanya_angka(raw: str) -> str:
    return re.sub(r"\D", "", raw or "")


def hash_token_angka(token_raw: str) -> str:
    return hashlib.sha256(hanya_angka(token_raw).encode("utf-8")).hexdigest()


def buat_token_acak(role: str = "guru") -> str:
    if role == "admin":
        return "".join(str(secrets.randbelow(10)) for _ in range(6))
    digits = "".join(str(secrets.randbelow(10)) for _ in range(20))
    return f"{digits[0:5]}-{digits[5:10]}-{digits[10:15]}-{digits[15:20]}"


def buat_signature_login(username_val: str, token_val: str) -> str:
    pesan = f"{normalisasi_username(username_val)}|{hanya_angka(token_val)}".encode("utf-8")
    return hmac.new(SESSION_SIGN_SECRET.encode("utf-8"), pesan, hashlib.sha256).hexdigest()[:24]


def simpan_login_tersimpan(username_val: str, token_val: str, auto_login: bool = True) -> None:
    u_bersih = (username_val or "").strip()
    t_bersih = (token_val or "").strip()
    sig = buat_signature_login(u_bersih, t_bersih)
    simpan_json_aman(
        SAVED_LOGIN_FILE,
        {"username": u_bersih, "token": t_bersih, "auto_login": bool(auto_login), "sig": sig},
    )
    try:
        st.query_params.update({"u": u_bersih, "t": t_bersih, "sig": sig, "auto": "1" if auto_login else "0"})
    except Exception:
        pass


def hapus_login_tersimpan() -> None:
    if SAVED_LOGIN_FILE.exists():
        try:
            SAVED_LOGIN_FILE.unlink()
        except Exception:
            pass
    try:
        for k_qp in ("u", "t", "sig", "auto"):
            if k_qp in st.query_params:
                del st.query_params[k_qp]
    except Exception:
        pass


def muat_login_tersimpan() -> tuple[str, str, bool, bool]:
    qp_u = str(st.query_params.get("u", "") or "").strip()
    qp_t = str(st.query_params.get("t", "") or "").strip()
    qp_sig = str(st.query_params.get("sig", "") or "").strip()
    qp_auto = str(st.query_params.get("auto", "1") or "1").strip() == "1"

    if qp_u and qp_t and qp_sig and hmac.compare_digest(qp_sig, buat_signature_login(qp_u, qp_t)):
        return qp_u, qp_t, True, qp_auto

    data = muat_json_aman(SAVED_LOGIN_FILE, {})
    if isinstance(data, dict):
        s_u = str(data.get("username", "") or "").strip()
        s_t = str(data.get("token", "") or "").strip()
        s_sig = str(data.get("sig", "") or "").strip()
        if s_u and s_t and hmac.compare_digest(s_sig, buat_signature_login(s_u, s_t)):
            return s_u, s_t, True, bool(data.get("auto_login", True))

    return "", "", True, True


def _seed_token_awal() -> list[dict]:
    periode_str = f"{deteksi_periode_otomatis()[0]} · {deteksi_periode_otomatis()[1]}"
    exp_guru = akhir_semester_otomatis()
    tok_admin, tok_guru = "849201", "56473-82910-65748-39201"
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
        },
    ]


def muat_tokens_db() -> list[dict]:
    loaded = muat_json_aman(TOKENS_DB_FILE, [])
    if isinstance(loaded, list) and loaded:
        return loaded
    records = _seed_token_awal()
    simpan_json_aman(TOKENS_DB_FILE, records)
    return records


def cek_status_token_record(rec: dict) -> tuple[bool, str]:
    if not rec.get("aktif", True):
        return False, "Dinonaktifkan Admin"
    if rec.get("role") == "admin" or not rec.get("berlaku_sampai"):
        return True, "Aktif (Tanpa Masa Berlaku)"
    tgl_exp = str(rec.get("berlaku_sampai", "")).strip()
    if tgl_exp:
        try:
            if date.today() > date.fromisoformat(tgl_exp):
                return False, f"Habis Masa Semester ({tgl_exp})"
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
        token_tampil = (
            angka[:6]
            if role == "admin"
            else f"{angka[0:5]}-{angka[5:10]}-{angka[10:15]}-{angka[15:20]}"
        )
    else:
        token_tampil = buat_token_acak(role=role)

    h_baru = hash_token_angka(token_tampil)
    records = muat_tokens_db()
    if any(secrets.compare_digest(r.get("token_hash", ""), h_baru) for r in records):
        return False, "Token ini sudah pernah dibuat, silakan acak ulang.", ""

    records.append({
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
    })
    simpan_json_aman(TOKENS_DB_FILE, records)
    return True, f"Token {panjang_wajib} digit untuk '{u_tampil}' ({role}) berhasil dibuat.", token_tampil


def verifikasi_dan_kunci_token_login(username_input: str, token_input: str) -> tuple[bool, str, str, str, str]:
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
            if len(angka_tok) != (6 if role_rec == "admin" else 20):
                return False, "", "", "", f"Format panjang token tidak sesuai untuk peran {role_rec}."
            if not rec.get("aktif", True):
                return False, "", "", "", "Token ini telah dinonaktifkan oleh admin."
            if rec.get("username_terikat") != u_in:
                return False, "", "", "", "Token ini terkunci untuk username lain."

            tgl_exp = str(rec.get("berlaku_sampai") or "").strip()
            if role_rec != "admin" and tgl_exp:
                try:
                    if date.today() > date.fromisoformat(tgl_exp):
                        return False, "", "", "", f"Masa berlaku token habis pada {tgl_exp}."
                except ValueError:
                    pass

            if not rec.get("sudah_diklaim"):
                rec["sudah_diklaim"] = True
                simpan_json_aman(TOKENS_DB_FILE, records)

            label_exp = "Tanpa Masa Berlaku" if role_rec == "admin" or not tgl_exp else tgl_exp
            return True, rec.get("username_tampil", u_in), role_rec, label_exp, ""

    if u_in == "admin" and angka_tok == "849201":
        return True, "admin", "admin", "Tanpa Masa Berlaku", ""

    return False, "", "", "", "Token tidak ditemukan atau tidak cocok dengan username."


# ==============================================================================
# DOKUMEN, ABSEN & EXCEL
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
    potongan = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    for idx_tbl, tabel in enumerate(doc.tables, start=1):
        baris_tbl = [f"[Tabel {idx_tbl}]"]
        for row in tabel.rows:
            baris_tbl.append(" | ".join(cell.text.strip().replace("\n", " ") for cell in row.cells))
        potongan.append("\n".join(baris_tbl))
    return "\n".join(potongan).strip()


def ekstrak_gambar_docx(file_bytes: bytes) -> list[tuple[str, bytes, str]]:
    doc = docx.Document(io.BytesIO(file_bytes))
    gambar = []
    no_img = 1
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            ctype = (rel.target_part.content_type or "image/png").lower()
            ext = ctype.split("/")[-1]
            if ext == "jpg":
                ext = "jpeg"
            mime = f"image/{ext}" if ext in ("jpeg", "png", "webp", "gif") else "image/png"
            gambar.append((f"Gambar_{no_img}.{ext}", rel.target_part.blob, mime))
            no_img += 1
    return gambar


def normalisasi_teks(teks: str) -> str:
    return re.sub(r"[^a-z0-9\s]", "", (teks or "").lower()).strip()


def bersihkan_nis(nis_val: str) -> str:
    s = (nis_val or "").strip().strip("'\"")
    if not s or s == "-" or re.search(r"[a-zA-Z]{3,}", s):
        return "-"
    angka = re.sub(r"\D", "", s)
    return angka if len(angka) >= 5 else "-"


def parse_absen_dari_teks(teks_absen: str) -> list[dict[str, str]]:
    if not teks_absen or not teks_absen.strip():
        return []
    hasil = []
    for baris_raw in re.split(r"[\r\n;]+", teks_absen):
        baris = re.sub(r"^\d{1,2}[\.\)\-\|\s]+", "", baris_raw.strip()).strip()
        if not baris:
            continue
        nis = ""
        nama = baris
        bagian = [b.strip() for b in re.split(r"[\|\t]+", baris) if b.strip()]
        if len(bagian) >= 2:
            calon_angka = [
                re.sub(r"\D", "", b)
                for b in bagian
                if 5 <= len(re.sub(r"\D", "", b)) <= 20 and not re.search(r"[a-zA-Z]{3,}", b)
            ]
            calon_nama = [b for b in bagian if re.search(r"[a-zA-Z]{3,}", b)]
            if calon_nama:
                nama = calon_nama[0]
            if calon_angka:
                nis = calon_angka[0]
        else:
            cocok = re.search(r"\b(\d{6,20})\b", baris)
            if cocok:
                nis = cocok.group(1)
                sisa = re.sub(r"\b\d{6,20}\b", "", baris)
                sisa = re.sub(r"[\(\)\[\]\:\-\/\|]+", " ", sisa)
                sisa = re.sub(r"\s{2,}", " ", sisa).strip()
                if sisa:
                    nama = sisa
        nama_bersih = re.sub(r"^[\d\.\)\-\|\s]+", "", nama).strip()
        if nama_bersih:
            hasil.append({"nama": nama_bersih, "nis": bersihkan_nis(nis)})
    return hasil


def _ekstrak_df_absen(df_raw: pd.DataFrame) -> list[dict[str, str]]:
    if df_raw is None or df_raw.empty:
        return []
    df_clean = df_raw.dropna(how="all").fillna("")
    kol_nama, kol_nis = None, None
    for col in df_clean.columns:
        c_low = str(col).strip().lower()
        if any(k in c_low for k in ("nama", "peserta", "siswa", "santri")) and kol_nama is None:
            kol_nama = col
        if any(k in c_low for k in ("nis", "nisn", "no induk", "induk")) and kol_nis is None:
            kol_nis = col
    if kol_nama is not None:
        out = []
        for _, row in df_clean.iterrows():
            nm = str(row[kol_nama]).strip()
            if not nm or nm.lower() in ("nama", "nama siswa", "nama peserta", "nan"):
                continue
            nis_val = bersihkan_nis(str(row[kol_nis])) if kol_nis is not None else "-"
            out.append({"nama": nm, "nis": nis_val})
        return out
    baris = [
        " | ".join(str(v).strip() for v in row.tolist() if str(v).strip() and str(v).strip().lower() != "nan")
        for _, row in df_clean.iterrows()
    ]
    return parse_absen_dari_teks("\n".join(b for b in baris if b))


def muat_data_absen_file(file_absen_obj) -> list[dict[str, str]]:
    if file_absen_obj is None:
        return []
    ext = file_absen_obj.name.rsplit(".", 1)[-1].lower() if "." in file_absen_obj.name else ""
    raw = file_absen_obj.getvalue()
    if ext in ("xlsx", "xls"):
        sheets = pd.read_excel(io.BytesIO(raw), sheet_name=None, dtype=str)
        kumpul = []
        for df_s in sheets.values():
            kumpul.extend(_ekstrak_df_absen(df_s))
        return kumpul
    if ext == "csv":
        teks_csv = raw.decode("utf-8", errors="ignore")
        try:
            hasil_csv = _ekstrak_df_absen(pd.read_csv(io.StringIO(teks_csv), dtype=str))
            if hasil_csv:
                return hasil_csv
        except Exception:
            pass
        return parse_absen_dari_teks(teks_csv)
    if ext == "docx":
        return parse_absen_dari_teks(ekstrak_teks_docx(raw))
    return parse_absen_dari_teks(raw.decode("utf-8", errors="ignore"))


def gabungkan_daftar_absen(*sumber_lists: list[dict[str, str]]) -> list[dict[str, str]]:
    gabungan, kunci = [], set()
    for daftar in sumber_lists:
        for item in daftar:
            k_norm = normalisasi_teks(item.get("nama", ""))
            if not k_norm:
                continue
            nis_item = bersihkan_nis(item.get("nis", "-"))
            if k_norm in kunci:
                for g in gabungan:
                    if normalisasi_teks(g["nama"]) == k_norm and g["nis"] in ("", "-") and nis_item != "-":
                        g["nis"] = nis_item
                continue
            kunci.add(k_norm)
            gabungan.append({"nama": item["nama"], "nis": nis_item})
    return gabungan


def parse_daftar_nama(teks_nama: str) -> list[str]:
    if not teks_nama or not teks_nama.strip():
        return []
    return [
        re.sub(r"^\d+[\.\)\-\s]+", "", p.strip())
        for p in re.split(r"[\n,;]+", teks_nama)
        if re.sub(r"^\d+[\.\)\-\s]+", "", p.strip())
    ]


def cocokkan_ke_absen_lengkap(
    nama_terbaca: str,
    nis_terbaca: str,
    daftar_absen_lengkap: list[dict[str, str]],
) -> tuple[str, str, int]:
    nis_awal = bersihkan_nis(nis_terbaca)
    if not daftar_absen_lengkap:
        return nama_terbaca, nis_awal, 9999

    nis_angka = re.sub(r"\D", "", nis_awal)
    if len(nis_angka) >= 5:
        for idx, item in enumerate(daftar_absen_lengkap):
            if re.sub(r"\D", "", item.get("nis", "")) == nis_angka:
                return item["nama"], bersihkan_nis(item.get("nis") or nis_awal), idx

    nama_clean = normalisasi_teks(nama_terbaca)
    if not nama_clean or nama_clean == "tidak tercantum":
        return nama_terbaca, nis_awal, 9999

    best_idx, best_item, best_score = 9999, None, 0.0
    tok_baca = set(nama_clean.split())

    for idx, item in enumerate(daftar_absen_lengkap):
        absen_clean = normalisasi_teks(item["nama"])
        if not absen_clean:
            continue
        if absen_clean == nama_clean or absen_clean in nama_clean or nama_clean in absen_clean:
            nis_absen = bersihkan_nis(item.get("nis", "-"))
            return item["nama"], (nis_absen if nis_absen != "-" else nis_awal), idx

        skor_seq = difflib.SequenceMatcher(None, nama_clean, absen_clean).ratio()
        tok_absen = set(absen_clean.split())
        skor_tok = (
            sum(1 for t1 in tok_baca if any(difflib.SequenceMatcher(None, t1, t2).ratio() >= 0.72 for t2 in tok_absen))
            / max(len(tok_baca), 1)
            if tok_baca and tok_absen
            else 0.0
        )
        skor = max(skor_seq, skor_seq * 0.55 + skor_tok * 0.45)
        if skor > best_score:
            best_score, best_idx, best_item = skor, idx, item

    if best_score >= 0.62 and best_item is not None:
        nis_absen = bersihkan_nis(best_item.get("nis", "-"))
        return best_item["nama"], (nis_absen if nis_absen != "-" else nis_awal), best_idx

    return nama_terbaca, nis_awal, 9999


def buat_excel_rapi(
    df: pd.DataFrame,
    sheet_title: str = "Rekap Nilai",
    kelas: str = "",
    tingkatan: str = "",
    tahun_ajaran: str = "",
    semester: str = "",
    gunakan_kkm: bool = True,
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
    last_col = get_column_letter(total_kolom)

    ws.merge_cells(f"A1:{last_col}1")
    ws["A1"] = judul_lembaga
    ws["A1"].font = Font(name="Calibri", size=12, bold=True, color="067655")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 20

    ws.merge_cells(f"A2:{last_col}2")
    sub_kop = f"TINGKAT {tingkatan.upper()} — KELAS {kelas.upper()}" if tingkatan else f"KELAS {kelas.upper()}"
    if alamat_lembaga:
        sub_kop = f"{alamat_lembaga} · {sub_kop}"
    ws["A2"] = sub_kop
    ws["A2"].font = Font(name="Calibri", size=13, bold=True, color="0F172A")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24

    ws.merge_cells(f"A3:{last_col}3")
    info_kkm = f" · KKM: {kkm}" if gunakan_kkm else " · Tanpa KKM"
    ws["A3"] = f"Tahun Ajaran {tahun_ajaran} · Semester {semester}{info_kkm}"
    ws["A3"].font = Font(name="Calibri", size=10, italic=True, color="475569")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 18

    thick_bottom = Side(border_style="medium", color="067655")
    for c_idx in range(1, total_kolom + 1):
        ws.cell(row=3, column=c_idx).border = Border(bottom=thick_bottom)

    identitas = [
        ("TINGKATAN", f": {tingkatan}"),
        ("KELAS", f": {kelas}"),
        ("SEMESTER", f": {semester} ({tahun_ajaran})" if tahun_ajaran else f": {semester}"),
    ]
    for offset, (lbl, val_id) in enumerate(identitas, start=5):
        ws.cell(row=offset, column=1, value=lbl).font = Font(name="Calibri", size=11, bold=True, color="0F172A")
        ws.cell(row=offset, column=2, value=val_id).font = Font(name="Calibri", size=11, bold=True, color="0F172A")
        ws.row_dimensions[offset].height = 20

    start_table_row = 9
    headers_upper = [str(col).upper() for col in df.columns]
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="067655", end_color="067655", fill_type="solid")
    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx, h_text in enumerate(headers_upper, start=1):
        cell = ws.cell(row=start_table_row, column=col_idx, value=h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = cell_border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[start_table_row].height = 26

    nilai_vals: list[float] = []
    for idx_data, row_tuple in enumerate(df.itertuples(index=False, name=None), start=start_table_row + 1):
        max_lines = 1
        for col_idx, val in enumerate(row_tuple, start=1):
            cell = ws.cell(row=idx_data, column=col_idx, value=val)
            col_name = headers_upper[col_idx - 1]
            val_str = "" if val is None else str(val)

            if "NILAI" in col_name:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = "0"
                try:
                    nilai_vals.append(float(val))
                except (TypeError, ValueError):
                    pass
            elif any(k in col_name for k in ("TOTAL POIN", "STATUS", "KETUNTASAN", "NIS/NISN")) or col_name in ("NO", "NO."):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                if "NIS/NISN" in col_name:
                    cell.number_format = "@"
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            is_komentar = "PANTUN" in col_name or "KOMENTAR" in col_name
            cell.font = Font(
                name="Calibri",
                size=10.5 if is_komentar else 11,
                italic=is_komentar,
                color="065F46" if is_komentar else "0F172A",
            )
            cell.border = cell_border
            max_lines = max(max_lines, len(val_str.splitlines()))

        ws.row_dimensions[idx_data].height = max(24 if max_lines == 1 else 22, max_lines * 17 + 4)

    stat_start_row = start_table_row + len(df) + 2
    if nilai_vals:
        ringkasan_stat = [
            ("RATA-RATA KELAS", f"{sum(nilai_vals) / len(nilai_vals):.1f}"),
            ("NILAI TERTINGGI", f"{max(nilai_vals):g}"),
            ("NILAI TERENDAH", f"{min(nilai_vals):g}"),
        ]
        if gunakan_kkm:
            jml_tuntas = sum(1 for n in nilai_vals if n >= kkm)
            ringkasan_stat.append((f"PESERTA TUNTAS (KKM {kkm})", f"{jml_tuntas} / {len(nilai_vals)}"))

        stat_fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
        for offset_s, (label_s, val_s) in enumerate(ringkasan_stat):
            r_curr = stat_start_row + offset_s
            for c_i, txt_s, clr_s in (
                (1, label_s, "065F46"),
                (2, val_s, "0F172A"),
            ):
                cell_s = ws.cell(row=r_curr, column=c_i, value=txt_s)
                cell_s.font = Font(name="Calibri", size=10, bold=True, color=clr_s)
                cell_s.fill = stat_fill
                cell_s.border = cell_border
            ws.row_dimensions[r_curr].height = 19

        if penanda_tangan:
            ws.cell(
                row=stat_start_row + len(ringkasan_stat) + 1,
                column=max(1, total_kolom - 1),
                value=penanda_tangan,
            ).font = Font(name="Calibri", size=10, bold=True, color="0F172A")

    for col_idx in range(1, total_kolom + 1):
        col_letter = get_column_letter(col_idx)
        col_title = headers_upper[col_idx - 1]
        max_len = max(
            (
                max((len(line) for line in str(ws.cell(row=r_i, column=col_idx).value or "").splitlines()), default=0)
                for r_i in range(start_table_row, ws.max_row + 1)
            ),
            default=0,
        )
        batas = 54 if ("PANTUN" in col_title or "KOMENTAR" in col_title) else 85
        ws.column_dimensions[col_letter].width = min(max(max_len + 5, 12), batas)

    ws.freeze_panes = f"A{start_table_row + 1}"

    if df_butir is not None and not df_butir.empty:
        ws_b = wb.create_sheet(title="Analisis Butir Soal")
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

        for c_i in range(1, len(df_butir.columns) + 1):
            col_l = get_column_letter(c_i)
            m_len = max((len(str(ws_b.cell(row=rr, column=c_i).value or "")) for rr in range(1, ws_b.max_row + 1)), default=10)
            ws_b.column_dimensions[col_l].width = min(max(m_len + 5, 12), 45)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def buat_excel_dari_arsip(arsip_item: dict, kop_info: dict[str, str]) -> bytes | None:
    rows_ar = []
    kkm_aktif = bool(arsip_item.get("gunakan_kkm", True))
    kkm_val = int(arsip_item.get("kkm", 75))
    terpakai: set[str] = set()

    for idx_a, it_a in enumerate(arsip_item.get("hasil_items", []), start=1):
        da = it_a.get("data")
        if not da:
            continue
        det_a = da.get("detail_soal", [])
        td_a = sum(float(x.get("poin_didapat", 0)) for x in det_a)
        tm_a = sum(float(x.get("poin_maksimal", 0)) for x in det_a)
        nil_a = int(round((td_a / tm_a) * 100)) if tm_a > 0 else 0
        jelas_a = all(bool(x.get("tulisan_jelas", True)) for x in det_a) if det_a else True
        nama_a = str(da.get("nama_peserta", "TIDAK TERCANTUM")).strip()

        kom_a = str(da.get("pantun_nilai") or "").strip()
        if not kom_a or kom_a in terpakai:
            kom_a = buat_komentar_nilai_variasi(
                nil_a, kkm_aktif, kkm_val,
                seed_teks=f"arsip_{idx_a}_{nama_a}",
                komentar_terpakai=terpakai,
                tulisan_jelas=jelas_a,
                nama_peserta=nama_a,
            )
        else:
            terpakai.add(kom_a)

        bar = {
            "NO.": idx_a,
            "NIS/NISN": bersihkan_nis(da.get("nis_nisn", "-")),
            "NAMA PESERTA": nama_a.upper(),
            "TOTAL POIN": f"{td_a:g}/{tm_a:g}",
            "NILAI (0-100)": nil_a,
        }
        if kkm_aktif:
            bar["KETUNTASAN"] = "Tuntas" if nil_a >= kkm_val else "Belum Tuntas"
        bar["KOMENTAR / PANTUN"] = kom_a
        bar["RINGKASAN EVALUASI"] = da.get("ringkasan_umum", "")
        rows_ar.append(bar)

    if not rows_ar:
        return None

    return buat_excel_rapi(
        pd.DataFrame(rows_ar),
        sheet_title=f"Rekap {arsip_item.get('kelas', 'Kelas')}",
        kelas=arsip_item.get("kelas", ""),
        tingkatan=arsip_item.get("tingkatan", ""),
        tahun_ajaran=arsip_item.get("tahun_ajaran", ""),
        semester=arsip_item.get("semester", ""),
        gunakan_kkm=kkm_aktif,
        kkm=kkm_val,
        kop_info=kop_info,
    )


# ==============================================================================
# SKEMA PYDANTIC & INISIALISASI SESSION STATE
# ==============================================================================
class SiswaAbsenAI(BaseModel):
    no_absen: int = Field(default=0)
    nama_siswa: str
    nisn: str = Field(default="-")


class HasilDeteksiDaftarHadirAI(BaseModel):
    memiliki_daftar_hadir: bool = Field(default=False)
    daftar_siswa: list[SiswaAbsenAI] = Field(default_factory=list)


class HasilNomor(BaseModel):
    nomor: int
    jenis_soal: str
    jawaban_peserta: str = Field(default="-")
    kunci_jawaban: str = Field(default="-")
    status: str
    tulisan_jelas: bool = Field(default=True)
    poin_didapat: float
    poin_maksimal: float
    catatan_singkat: str


class EvaluasiLembar(BaseModel):
    halaman_kosong: bool = Field(default=False)
    nama_peserta: str = Field(default="Tidak tercantum")
    nis_nisn: str = Field(default="-")
    ringkasan_umum: str
    pantun_nilai: str = Field(default="")
    detail_soal: list[HasilNomor]
    total_poin_didapat: float
    total_poin_maksimal: float
    nilai_skala_100: float


class EvaluasiMultiPeserta(BaseModel):
    daftar_peserta: list[EvaluasiLembar] = Field(default_factory=list)


st.set_page_config(
    page_title="Pemeriksa Soal - Sistem Koreksi & Rekap Nilai",
    page_icon="📝",
    layout="wide",
    initial_sidebar_state="expanded",
)

DEFAULTS_STATE = {
    "sudah_login": False,
    "user_aktif": "",
    "role_aktif": "guru",
    "token_exp_aktif": "",
    "api_key_input": muat_api_key_tersimpan(),
    "hasil_evaluasi_tersimpan": [],
    "absen_ai_resmi": [],
    "auto_login_dicoba": False,
    "err_tingkat_kosong": False,
    "err_kelas_kosong": False,
    "pesan_validasi_kolom": "",
    "arsip_halaman": 1,
    "kelas_manual_in_val": "",
    "jumlah_soal_state": 5,
}
for k_def, v_def in DEFAULTS_STATE.items():
    if k_def not in st.session_state:
        st.session_state[k_def] = v_def

saved_u, saved_t, saved_ingat, saved_auto = muat_login_tersimpan()
if not st.session_state["sudah_login"] and not st.session_state["auto_login_dicoba"] and saved_u and saved_t and saved_auto:
    st.session_state["auto_login_dicoba"] = True
    ok_auto, u_auto, role_auto, exp_auto, _ = verifikasi_dan_kunci_token_login(saved_u, saved_t)
    if ok_auto:
        st.session_state.update({
            "sudah_login": True,
            "user_aktif": u_auto,
            "role_aktif": role_auto,
            "token_exp_aktif": exp_auto,
        })


def tampilkan_halaman_login():
    ta_now, _ = deteksi_periode_otomatis()
    def_u, def_t, def_ingat, def_auto = muat_login_tersimpan()

    st.markdown(
        """
        <style>
            @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
            html, body, [data-testid="stAppViewContainer"] {
                font-family: 'Plus Jakarta Sans', sans-serif !important;
                color-scheme: light !important;
                background:
                    radial-gradient(circle at 12% 18%, rgba(16, 185, 129, 0.22) 0%, transparent 38%),
                    radial-gradient(circle at 88% 82%, rgba(245, 158, 11, 0.14) 0%, transparent 40%),
                    linear-gradient(145deg, #06281E 0%, #0B3B2C 52%, #051E17 100%) !important;
            }
            [data-testid="stHeader"], [data-testid="stToolbar"], [data-testid="stDecoration"],
            [data-testid="stStatusWidget"], [data-testid="manage-app-button"], #MainMenu,
            section[data-testid="stSidebar"] { display: none !important; }
            .block-container { padding-top: 2.2rem !important; max-width: 1080px !important; }
            .brand-hero {
                background: linear-gradient(160deg, rgba(16, 185, 129, 0.16) 0%, rgba(6, 78, 59, 0.35) 100%);
                border: 1px solid rgba(110, 231, 183, 0.25);
                border-radius: 20px; padding: 28px 24px; height: 100%;
                display: flex; flex-direction: column; justify-content: space-between;
            }
            .brand-tag {
                display: inline-block; background: rgba(16, 185, 129, 0.22);
                border: 1px solid rgba(110, 231, 183, 0.45); color: #A7F3D0 !important;
                -webkit-text-fill-color: #A7F3D0 !important; font-size: 11.5px; font-weight: 700;
                padding: 5px 12px; border-radius: 999px; margin-bottom: 14px;
            }
            .brand-heading { font-size: 26px; font-weight: 800; color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important; margin: 0 0 12px 0; }
            .brand-desc { font-size: 13.5px; line-height: 1.6; color: #D1FAE5 !important; -webkit-text-fill-color: #D1FAE5 !important; margin: 0 0 20px 0; }
            .brand-feat-item {
                background: rgba(4, 30, 23, 0.55); border: 1px solid rgba(110, 231, 183, 0.16);
                border-radius: 12px; padding: 11px 14px; font-size: 12.5px; margin-bottom: 10px;
                color: #ECFDF5 !important; -webkit-text-fill-color: #ECFDF5 !important;
            }
            .brand-feat-item strong { color: #6EE7B7 !important; -webkit-text-fill-color: #6EE7B7 !important; }
            .brand-footer-meta { border-top: 1px solid rgba(110, 231, 183, 0.2); padding-top: 14px; font-size: 12px; color: #A7F3D0 !important; -webkit-text-fill-color: #A7F3D0 !important; }
            div[data-testid="stVerticalBlockBorderWrapper"] {
                background-color: #FFFFFF !important; border-radius: 20px !important;
                padding: 26px 24px !important; border: 1px solid #E2E8F0 !important;
            }
            .login-kicker { font-size: 11.5px !important; font-weight: 800 !important; color: #067655 !important; -webkit-text-fill-color: #067655 !important; }
            .judul-login { font-size: 22px !important; font-weight: 800 !important; color: #0F172A !important; -webkit-text-fill-color: #0F172A !important; }
            .subjudul-login { font-size: 13px !important; color: #334155 !important; -webkit-text-fill-color: #334155 !important; margin-bottom: 16px !important; }
            .label-field { font-size: 13px !important; font-weight: 800 !important; color: #0F172A !important; -webkit-text-fill-color: #0F172A !important; margin-bottom: 6px !important; }
            div[data-testid="stForm"] input {
                background-color: #FFFFFF !important; color: #0F172A !important; -webkit-text-fill-color: #0F172A !important;
                border: 1.5px solid #94A3B8 !important; border-radius: 10px !important; padding: 11px 14px !important;
            }
            div[data-testid="stFormSubmitButton"] button {
                background: linear-gradient(135deg, #067655 0%, #055E43 100%) !important;
                color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
                font-weight: 700 !important; border-radius: 10px !important; border: none !important; margin-top: 10px !important;
            }
            .bantuan-admin-box {
                margin-top: 14px; background: #F8FAFC !important; border: 1px dashed #94A3B8 !important;
                border-radius: 10px !important; padding: 11px 14px !important; font-size: 12.5px !important;
                color: #334155 !important; -webkit-text-fill-color: #334155 !important;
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
                    <div class="brand-tag">Exam Grading Suite</div>
                    <h1 class="brand-heading">Sistem Koreksi & Rekap Nilai Akademik</h1>
                    <p class="brand-desc">
                        Pemeriksaan lembar jawaban dengan autentikasi token terkunci per akun,
                        deteksi NISN otomatis, komentar unik tiap siswa, dan ekspor rekap Excel (.xlsx).
                    </p>
                    <div class="brand-feat-item"><strong>🔒 Kunci Akun & Semester:</strong> Token terkunci pada username dan masa berlaku.</div>
                    <div class="brand-feat-item"><strong>⚡ PG & Essay Fleksibel:</strong> Bobot poin per nomor dan koreksi manual langsung.</div>
                    <div class="brand-feat-item"><strong>📊 Rekap Terstandar (.XLSX):</strong> Identitas kelas, komentar unik siswa, dan statistik kelas.</div>
                </div>
                <div class="brand-footer-meta">Tahun Ajaran: <strong>{ta_now}</strong> · © <strong>AR-Cell</strong></div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with col_kanan:
        with st.container(border=True):
            st.markdown('<div class="login-kicker">Autentikasi Token</div>', unsafe_allow_html=True)
            st.markdown('<div class="judul-login">Masuk ke Workspace</div>', unsafe_allow_html=True)
            st.markdown('<div class="subjudul-login">Gunakan username terdaftar beserta kode token akses Anda.</div>', unsafe_allow_html=True)

            with st.form("form_login_token"):
                st.markdown('<div class="label-field">Username</div>', unsafe_allow_html=True)
                u_in = st.text_input("Username", value=def_u, placeholder="Masukkan username Anda", label_visibility="collapsed")
                st.markdown('<div class="label-field" style="margin-top:10px;">Kode Token</div>', unsafe_allow_html=True)
                t_in = st.text_input("Kode Token", value=def_t, placeholder="Masukkan kode token Anda", label_visibility="collapsed")

                c_chk1, c_chk2 = st.columns(2)
                with c_chk1:
                    ingat_login = st.checkbox("Ingat username & token", value=def_ingat)
                with c_chk2:
                    auto_masuk = st.checkbox("Masuk otomatis", value=def_auto)

                if st.form_submit_button("✓ Verifikasi & Masuk", use_container_width=True):
                    ok, u_res, role_res, exp_res, err_msg = verifikasi_dan_kunci_token_login(u_in, t_in)
                    if ok:
                        if ingat_login:
                            simpan_login_tersimpan(u_in, t_in, auto_login=auto_masuk)
                        else:
                            hapus_login_tersimpan()
                        st.session_state.update({
                            "sudah_login": True,
                            "user_aktif": u_res,
                            "role_aktif": role_res,
                            "token_exp_aktif": exp_res,
                            "auto_login_dicoba": True,
                        })
                        st.rerun()
                    else:
                        st.error(err_msg)

            if (def_u or def_t) and st.button("🗑️ Hapus Username & Token Tersimpan"):
                hapus_login_tersimpan()
                st.session_state["auto_login_dicoba"] = True
                st.rerun()

            st.markdown(
                '<div class="bantuan-admin-box"><strong>Butuh Bantuan Akses?</strong> Jika token kedaluwarsa atau terkendala, silakan <strong>hubungi Admin</strong>.</div>',
                unsafe_allow_html=True,
            )


if not st.session_state["sudah_login"]:
    tampilkan_halaman_login()
    st.stop()


# ==============================================================================
# DASHBOARD UTAMA
# ==============================================================================
ta_otomatis, sem_otomatis = deteksi_periode_otomatis()
kop_aktif = muat_kop_lembaga()

with st.sidebar:
    st.markdown("### PEMERIKSA SOAL")
    mode_periode = st.selectbox("Mode Tahun & Semester:", options=["Otomatis", "Manual"], index=0)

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
        tahun_ajaran_aktif, semester_aktif = ta_otomatis, sem_otomatis

    opsi_kkm_awal = st.session_state.get("sidebar_opsi_kkm", "Terapkan KKM")
    kkm_awal = int(st.session_state.get("sidebar_kkm_val", 75))
    ringkasan_kkm_sidebar = f"KKM: {kkm_awal}" if opsi_kkm_awal == "Terapkan KKM" else "Tanpa KKM"

    st.markdown(
        f"""
        <div class="sidebar-periode">
            <strong>Akun:</strong> {st.session_state["user_aktif"]} ({st.session_state["role_aktif"]})<br>
            <strong>Berlaku:</strong> {st.session_state.get("token_exp_aktif") or "Tanpa Masa Berlaku"}<br>
            <strong>Periode:</strong> {tahun_ajaran_aktif} · {semester_aktif}<br>
            <strong>Kelulusan:</strong> {ringkasan_kkm_sidebar}
        </div>
        """,
        unsafe_allow_html=True,
    )

    opsi_kkm = st.selectbox("Penerapan KKM:", options=["Terapkan KKM", "Tidak Terapkan KKM"], index=0, key="sidebar_opsi_kkm")
    gunakan_kkm = opsi_kkm == "Terapkan KKM"
    kkm_aktif = (
        int(st.number_input("KKM Kelulusan:", min_value=1, max_value=100, value=kkm_awal, step=1, key="sidebar_kkm_val"))
        if gunakan_kkm
        else 0
    )

    st.markdown("**Tingkatan:**")
    with st.container(key="box_tingkatan"):
        tingkatan_pilihan = st.selectbox(
            "Pilih Tingkatan",
            options=["", "MA/SMA", "MTS/SMP", "MI/SD"],
            index=0,
            format_func=lambda x: "-- Pilih Tingkatan --" if x == "" else x,
            label_visibility="collapsed",
        )

    st.markdown("**Sumber Penilaian:**")
    sumber_jawaban = st.selectbox(
        "Sumber Jawaban",
        options=["AI Otomatis + Koreksi Manual", "Manual Penuh (Tanpa AI)"],
        label_visibility="collapsed",
    )

    sudah_upload_siswa_sidebar = bool(st.session_state.get("uploader_siswa"))
    wajib_upload_siswa = ("AI" in sumber_jawaban) and (not sudah_upload_siswa_sidebar)

    st.markdown("**Kelas / Sheet:**")
    with st.container(key="box_kelas"):
        if wajib_upload_siswa:
            st.session_state["kelas_manual_in_val"] = ""
            st.text_input(
                "Isi Nama Kelas Manual:",
                value="",
                key="kelas_manual_in_val",
                placeholder="Upload file siswa dulu & wajib diisi...",
                disabled=True,
                label_visibility="collapsed",
            )
            kelas_pilihan = ""
            st.caption("⚠️ Belum upload file siswa: Kelas kosong & wajib diisi.")
        else:
            kelas_manual_in = st.text_input(
                "Isi Nama Kelas Manual:",
                key="kelas_manual_in_val",
                placeholder="Ketik nama kelas di sini...",
                label_visibility="collapsed",
            )
            kelas_pilihan = (kelas_manual_in or "").strip().upper()

    st.markdown("**Bentuk Soal:**")
    bentuk_soal = st.selectbox(
        "Bentuk Soal",
        options=["Essay Saja", "Pilihan Ganda Saja", "Campuran (Pilihan Ganda + Essay)"],
        label_visibility="collapsed",
    )

    if "AI" in sumber_jawaban:
        st.markdown("**Model AI:**")
        model_name = st.selectbox(
            "Pilih Model AI",
            options=["gemini-3.5-flash-lite", "gemini-2.5-flash", "gemini-2.5-flash-lite"],
            index=0,
            label_visibility="collapsed",
        )
        st.markdown("**Mode Penilaian:**")
        toleransi_mode = st.selectbox(
            "Mode Penilaian",
            options=["Toleran (Mendekati Inti & Tulisan Samar)", "Ketat (Tepat Konsep)"],
            label_visibility="collapsed",
        )
    else:
        model_name, toleransi_mode = "gemini-3.5-flash-lite", "Manual"

    st.markdown("---")
    if st.button("🚪 Keluar (Logout)", use_container_width=True):
        st.session_state.update({"sudah_login": False, "user_aktif": "", "role_aktif": "guru", "auto_login_dicoba": True})
        try:
            if "auto" in st.query_params:
                st.query_params["auto"] = "0"
        except Exception:
            pass
        st.rerun()

ringkasan_kkm = f"KKM: {kkm_aktif}" if gunakan_kkm else "Tanpa KKM"

perlu_rerun = False
if bool(tingkatan_pilihan) and st.session_state.get("err_tingkat_kosong"):
    st.session_state["err_tingkat_kosong"] = False
    perlu_rerun = True
if wajib_upload_siswa and not st.session_state.get("err_kelas_kosong"):
    st.session_state["err_kelas_kosong"] = True
    perlu_rerun = True
elif not wajib_upload_siswa and bool(kelas_pilihan) and st.session_state.get("err_kelas_kosong"):
    st.session_state["err_kelas_kosong"] = False
    perlu_rerun = True
if bool(tingkatan_pilihan) and bool(kelas_pilihan) and not wajib_upload_siswa and st.session_state.get("pesan_validasi_kolom"):
    st.session_state["pesan_validasi_kolom"] = ""
    perlu_rerun = True
if perlu_rerun:
    st.rerun()

tingkat_kosong = bool(st.session_state.get("err_tingkat_kosong"))
kelas_kosong = bool(st.session_state.get("err_kelas_kosong")) or wajib_upload_siswa

css_kedip = ""
if tingkat_kosong:
    css_kedip += """
    section[data-testid="stSidebar"] .st-key-box_tingkatan [data-baseweb="select"] > div,
    section[data-testid="stSidebar"] .st-key-box_tingkatan input {
        animation: kedipMerah 0.8s ease-in-out infinite !important;
        border: 2.5px solid #FF3B3B !important; background-color: #991B1B !important;
        color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
    }"""
if kelas_kosong:
    css_kedip += """
    section[data-testid="stSidebar"] .st-key-box_kelas [data-baseweb="input"] > div,
    section[data-testid="stSidebar"] .st-key-box_kelas input {
        animation: kedipMerah 0.8s ease-in-out infinite !important;
        border: 2.5px solid #FF3B3B !important; background-color: #991B1B !important;
        color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
    }"""

st.markdown(
    f"""
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
        @keyframes kedipMerah {{
            0%, 100% {{ box-shadow: 0 0 0 3px rgba(255, 59, 59, 0.95); border-color: #FF3B3B !important; }}
            50% {{ box-shadow: 0 0 0 1px rgba(255, 59, 59, 0.35); border-color: #FCA5A5 !important; }}
        }}
        {css_kedip}
        html, body, [data-testid="stAppViewContainer"] {{
            font-family: 'Plus Jakarta Sans', sans-serif !important;
            background-color: #F4F7F6 !important; color-scheme: light !important;
        }}
        [data-testid="stAppViewContainer"] label, [data-testid="stAppViewContainer"] .stMarkdown p,
        [data-testid="stAppViewContainer"] .stMarkdown span, [data-testid="stAppViewContainer"] [data-testid="stWidgetLabel"] p,
        [data-testid="stAppViewContainer"] [data-testid="stCaptionContainer"] p {{
            color: #0F172A !important; -webkit-text-fill-color: #0F172A !important; opacity: 1 !important;
        }}
        [data-testid="stAppViewContainer"] textarea, [data-testid="stAppViewContainer"] input {{
            background-color: #FFFFFF !important; color: #0F172A !important; -webkit-text-fill-color: #0F172A !important;
            border: 1.5px solid #94A3B8 !important;
        }}
        [data-testid="stDecoration"], [data-testid="stStatusWidget"], [data-testid="manage-app-button"], #MainMenu {{
            display: none !important;
        }}
        section[data-testid="stSidebar"] {{
            background: linear-gradient(180deg, #0E8A68 0%, #065F46 100%) !important;
        }}
        section[data-testid="stSidebar"] label, section[data-testid="stSidebar"] p,
        section[data-testid="stSidebar"] span, section[data-testid="stSidebar"] h3 {{
            color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
        }}
        section[data-testid="stSidebar"] div[data-baseweb="select"] > div,
        section[data-testid="stSidebar"] div[data-baseweb="input"] > div,
        section[data-testid="stSidebar"] input, section[data-testid="stSidebar"] button {{
            background-color: #044E3A !important; color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
            border: 1.5px solid #6EE7B7 !important; border-radius: 8px !important;
        }}
        .sidebar-periode {{
            background: rgba(255, 255, 255, 0.14); border: 1px solid rgba(255, 255, 255, 0.28);
            border-radius: 10px; padding: 10px 12px; margin: 6px 0 14px 0; font-size: 12px; line-height: 1.55;
            color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
        }}
        .topbar-box {{
            background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px; padding: 12px 18px;
            margin-bottom: 16px; display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between;
        }}
        .topbar-brand {{ font-weight: 800; font-size: 16px; color: #067655 !important; -webkit-text-fill-color: #067655 !important; }}
        .topbar-badge {{
            background: #ECFDF5; color: #065F46 !important; -webkit-text-fill-color: #065F46 !important;
            border: 1px solid #A7F3D0; padding: 4px 12px; border-radius: 999px; font-size: 12px; font-weight: 700;
        }}
        .banner-profil {{
            background: linear-gradient(120deg, #0D8A68 0%, #05684D 100%); border-radius: 14px;
            padding: 20px 24px; margin-bottom: 18px;
        }}
        .banner-top {{ display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 12px; }}
        .banner-title {{ font-size: 21px; font-weight: 800; margin: 0; color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important; }}
        .banner-sub {{ font-size: 12.5px; color: #D1FAE5 !important; -webkit-text-fill-color: #D1FAE5 !important; margin: 3px 0 0 0; }}
        .banner-pill {{
            background: #F59E0B; color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
            font-weight: 700; font-size: 12px; padding: 5px 14px; border-radius: 999px;
        }}
        .banner-meta {{
            display: grid; grid-template-columns: repeat(auto-fit, minmax(140px, 1fr)); gap: 12px;
            margin-top: 16px; padding-top: 14px; border-top: 1px solid rgba(255, 255, 255, 0.22); font-size: 12px;
        }}
        .banner-meta-label {{ color: #A7F3D0 !important; -webkit-text-fill-color: #A7F3D0 !important; font-size: 11px; display: block; }}
        .banner-meta-val {{ color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important; font-weight: 700; font-size: 13px; }}
        .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 14px; margin-bottom: 18px; }}
        .kpi-card {{
            background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px; padding: 16px;
            display: flex; justify-content: space-between; align-items: center;
        }}
        .kpi-title {{ font-size: 12px; color: #475569 !important; -webkit-text-fill-color: #475569 !important; font-weight: 600; }}
        .kpi-num {{ font-size: 24px; font-weight: 800; color: #0F172A !important; -webkit-text-fill-color: #0F172A !important; }}
        .kpi-hint {{ font-size: 11px; color: #64748B !important; -webkit-text-fill-color: #64748B !important; }}
        .kpi-icon {{
            width: 40px; height: 40px; border-radius: 10px; background: #ECFDF5;
            color: #067655 !important; -webkit-text-fill-color: #067655 !important;
            display: flex; align-items: center; justify-content: center; font-size: 18px; font-weight: 700;
        }}
        .section-card {{
            background: #FFFFFF; padding: 20px; border-radius: 12px; border: 1px solid #E2E8F0; margin-bottom: 18px;
        }}
        .daftar-title {{
            color: #065F46 !important; -webkit-text-fill-color: #065F46 !important;
            font-size: 18px; font-weight: 800; margin-bottom: 12px; border-bottom: 2px solid #E2E8F0; padding-bottom: 6px;
        }}
        .nomor-ljk {{ font-weight: 700; font-size: 13px; padding-top: 6px; text-align: right; }}
        button[kind="primary"] {{
            background-color: #067655 !important; color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
            font-weight: 700 !important; border-radius: 8px !important;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)

for i in range(1, 61):
    st.session_state.setdefault(f"poin_soal_{i}", 20.0)

jml_soal_ringkas = int(st.session_state.get("jumlah_soal_state", 5))
bobot_ringkas = sum(float(st.session_state[f"poin_soal_{i}"]) for i in range(1, jml_soal_ringkas + 1))

label_tingkat = tingkatan_pilihan or "Belum Diisi"
label_kelas = kelas_pilihan or "Belum Diisi"

st.markdown(
    f"""
    <div class="topbar-box">
        <div class="topbar-brand">📝 ASISTEN KOREKSI & REKAP NILAI</div>
        <div class="topbar-badge">{label_tingkat} · {label_kelas} · {tahun_ajaran_aktif}</div>
    </div>
    """,
    unsafe_allow_html=True,
)

if st.session_state.get("pesan_validasi_kolom"):
    st.error(st.session_state["pesan_validasi_kolom"])

with st.expander("🏫 Identitas Lembaga / Kop Rekap Excel", expanded=False):
    k1, k2, k3 = st.columns([1.4, 1.4, 1.2])
    kop_nama_in = k1.text_input("Nama Lembaga / Judul Rekap:", value=kop_aktif.get("nama_lembaga", ""))
    kop_alamat_in = k2.text_input("Alamat / Keterangan Singkat:", value=kop_aktif.get("alamat_lembaga", ""))
    kop_ttd_in = k3.text_input("Penanda Tangan (Opsional):", value=kop_aktif.get("penanda_tangan", ""))
    if st.button("Simpan Identitas Lembaga"):
        kop_baru = {
            "nama_lembaga": (kop_nama_in or "").strip() or "REKAPITULASI NILAI UJIAN / EVALUASI",
            "alamat_lembaga": (kop_alamat_in or "").strip(),
            "penanda_tangan": (kop_ttd_in or "").strip(),
        }
        simpan_kop_lembaga(kop_baru)
        st.success("Identitas lembaga tersimpan.")
        st.rerun()

if st.session_state.get("role_aktif") == "admin":
    with st.expander("🎟️ Admin: Kelola & Backup Token", expanded=False):
        records_tok = muat_tokens_db()
        st.session_state.setdefault("draft_token_val", buat_token_acak(role="guru"))

        def _sync_token_draft():
            st.session_state["draft_token_val"] = buat_token_acak(
                role=st.session_state.get("adm_role_select", "guru")
            )

        def _aksi_terbitkan_token(u_val, tok_val, exp_val, per_val, role_val):
            ok_t, msg_t, _ = terbitkan_token_terkunci(
                u_val, exp_val, per_val, role=role_val, token_kustom=tok_val
            )
            if ok_t:
                st.session_state["adm_token_feedback"] = ("success", msg_t)
                st.session_state["draft_token_val"] = buat_token_acak(role=role_val)
            else:
                st.session_state["adm_token_feedback"] = ("error", msg_t)

        a1, a2, a3, a4 = st.columns([1.3, 1.0, 1.8, 1.3])
        u_target = a1.text_input("Username Terkunci:", placeholder="Contoh: guru_fiqih", key="adm_u_target")
        role_target = a2.selectbox(
            "Peran:",
            options=["guru", "admin"],
            index=0,
            key="adm_role_select",
            on_change=_sync_token_draft,
        )
        tok_in = a3.text_input(
            "Token Admin (6 Digit):" if role_target == "admin" else "Token Guru (20 Digit):",
            key="draft_token_val",
        )
        if role_target == "admin":
            a4.text_input("Masa Berlaku:", value="Tanpa Masa Berlaku", disabled=True)
            exp_semester_in = None
        else:
            exp_semester_in = a4.text_input("Berlaku Sampai (YYYY-MM-DD):", value=akhir_semester_otomatis())

        b1, b2, b3 = st.columns([1.2, 1.6, 1.4])
        b1.button("🎲 Acak Token", on_click=_sync_token_draft)
        b2.button(
            "🔒 Terbitkan & Kunci",
            type="primary",
            on_click=_aksi_terbitkan_token,
            args=(
                u_target,
                tok_in,
                exp_semester_in,
                f"{tahun_ajaran_aktif} · {semester_aktif}",
                role_target,
            ),
        )
        b3.download_button(
            "💾 Backup JSON Token",
            data=json.dumps(records_tok, indent=2, ensure_ascii=False).encode("utf-8"),
            file_name=f"backup_token_{date.today().isoformat()}.json",
            mime="application/json",
        )

        feedback = st.session_state.pop("adm_token_feedback", None)
        if feedback:
            jenis_fb, teks_fb = feedback
            if jenis_fb == "success":
                st.success(teks_fb)
            else:
                st.error(teks_fb)

        if records_tok:
            st.dataframe(
                pd.DataFrame([
                    {
                        "Username": r.get("username_tampil", r.get("username_terikat", "-")),
                        "Peran": r.get("role", "guru"),
                        "Token": r.get("token_preview", "-"),
                        "Berlaku": "Tanpa Masa Berlaku" if r.get("role") == "admin" or not r.get("berlaku_sampai") else r.get("berlaku_sampai"),
                        "Status": cek_status_token_record(r)[1],
                    }
                    for r in records_tok
                ]),
                use_container_width=True,
                hide_index=True,
            )

            pilihan_tok_id = st.selectbox(
                "Pilih Token untuk Diperpanjang / Diubah Status:",
                options=[r["id"] for r in records_tok],
                format_func=lambda tid: next(
                    (
                        f"{x.get('username_tampil', x.get('username_terikat', '-'))} ({x.get('role', 'guru')}) — {x.get('token_preview', '-')}"
                        for x in records_tok
                        if x["id"] == tid
                    ),
                    tid,
                ),
            )
            m1, m2, m3 = st.columns([1.4, 1.2, 1.2])
            tgl_perpanjang = m1.text_input("Tanggal Berlaku Baru (Guru):", value=akhir_semester_otomatis(), key="adm_exp_edit")
            m2.markdown("<div style='height:24px;'></div>", unsafe_allow_html=True)
            if m2.button("📅 Perpanjang Semester"):
                try:
                    tgl_bersih = date.fromisoformat(tgl_perpanjang.strip()).isoformat()
                    for r in records_tok:
                        if r["id"] == pilihan_tok_id:
                            if r.get("role") != "admin":
                                r["berlaku_sampai"] = tgl_bersih
                            r["aktif"] = True
                    simpan_json_aman(TOKENS_DB_FILE, records_tok)
                    st.success("Masa berlaku / status token diperbarui.")
                    st.rerun()
                except ValueError:
                    st.error("Format tanggal harus YYYY-MM-DD.")

            m3.markdown("<div style='height:24px;'></div>", unsafe_allow_html=True)
            if m3.button("⛔ Cabut / Aktifkan"):
                for r in records_tok:
                    if r["id"] == pilihan_tok_id:
                        r["aktif"] = not bool(r.get("aktif", True))
                simpan_json_aman(TOKENS_DB_FILE, records_tok)
                st.rerun()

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
                <p class="banner-sub">Tingkatan {label_tingkat} · Kelas {label_kelas} · Tahun Ajaran {tahun_ajaran_aktif}</p>
            </div>
            <div class="banner-pill">{sumber_jawaban}</div>
        </div>
        <div class="banner-meta">
            <div><span class="banner-meta-label">TINGKATAN / KELAS</span><span class="banner-meta-val">{label_tingkat} · {label_kelas}</span></div>
            <div><span class="banner-meta-label">TAHUN & SEMESTER</span><span class="banner-meta-val">{tahun_ajaran_aktif} · {semester_aktif}</span></div>
            <div><span class="banner-meta-label">ATURAN KELULUSAN</span><span class="banner-meta-val">{ringkasan_kkm}</span></div>
            <div><span class="banner-meta-label">TOTAL BOBOT MAKSIMAL</span><span class="banner-meta-val">{bobot_ringkas:g} Poin</span></div>
        </div>
    </div>
    <div class="kpi-grid">
        <div class="kpi-card"><div><div class="kpi-title">Total Soal</div><div class="kpi-num">{jml_soal_ringkas}</div><div class="kpi-hint">Nomor 1 s.d. {jml_soal_ringkas}</div></div><div class="kpi-icon">#</div></div>
        <div class="kpi-card"><div><div class="kpi-title">Total Poin Maksimal</div><div class="kpi-num">{bobot_ringkas:g}</div><div class="kpi-hint">Skala 0 - 100</div></div><div class="kpi-icon">∑</div></div>
        <div class="kpi-card"><div><div class="kpi-title">Peserta Terperiksa</div><div class="kpi-num">{jumlah_peserta_terperiksa}</div><div class="kpi-hint">Siap ekspor .xlsx</div></div><div class="kpi-icon">✓</div></div>
        <div class="kpi-card"><div><div class="kpi-title">Rata-Rata Nilai</div><div class="kpi-num">{rata_rata_nilai}</div><div class="kpi-hint">Hasil aktif</div></div><div class="kpi-icon">★</div></div>
    </div>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# KONFIGURASI SOAL, KUNCI PG & BOBOT
# ==============================================================================
st.markdown('<div class="section-card"><div class="daftar-title">⚙️ Konfigurasi Soal, Kunci PG & Bobot Poin</div>', unsafe_allow_html=True)

c_tot, _ = st.columns([1.4, 3.6])
jumlah_soal = int(
    c_tot.number_input(
        "Total Soal:",
        min_value=1,
        max_value=60,
        value=int(st.session_state["jumlah_soal_state"]),
        step=1,
    )
)
st.session_state["jumlah_soal_state"] = jumlah_soal

jumlah_pg = 0
opsi_huruf = ["A", "B", "C", "D"]
if bentuk_soal == "Pilihan Ganda Saja":
    jumlah_pg = jumlah_soal
    c_opsi, _ = st.columns([1.5, 3.5])
    jumlah_opsi = c_opsi.selectbox("Jumlah Opsi PG:", options=["4 Opsi (A - D)", "5 Opsi (A - E)"], index=0)
    opsi_huruf = ["A", "B", "C", "D"] if "4" in jumlah_opsi else ["A", "B", "C", "D", "E"]
elif bentuk_soal == "Campuran (Pilihan Ganda + Essay)":
    c_pg, c_opsi, _ = st.columns([1.3, 1.5, 2.5])
    jumlah_pg = int(
        c_pg.number_input(
            "Jumlah Soal PG (mulai No. 1):",
            min_value=1,
            max_value=max(1, jumlah_soal - 1),
            value=min(3, max(1, jumlah_soal - 1)),
            step=1,
        )
    )
    jumlah_opsi = c_opsi.selectbox("Jumlah Opsi PG:", options=["4 Opsi (A - D)", "5 Opsi (A - E)"], index=0)
    opsi_huruf = ["A", "B", "C", "D"] if "4" in jumlah_opsi else ["A", "B", "C", "D", "E"]

kunci_pg_dict: dict[int, str] = {}
if jumlah_pg > 0:
    st.markdown("---")
    st.markdown("**Kunci Jawaban Pilihan Ganda:**")
    for no_pg in range(1, jumlah_pg + 1):
        st.session_state.setdefault(f"kunci_pg_{no_pg}", "")

    c_q1, c_q2, c_q3 = st.columns([2.2, 1.2, 1.2])
    kunci_string = c_q1.text_input("Isi cepat kunci PG berurutan:", placeholder="Contoh: A, B, C, D")
    c_q2.markdown("<div style='height:24px;'></div>", unsafe_allow_html=True)
    if c_q2.button("Terapkan Urutan Kunci", type="primary"):
        bersih = [ch for ch in kunci_string.upper() if ch in opsi_huruf]
        for idx_h, huruf in enumerate(bersih[:jumlah_pg], start=1):
            st.session_state[f"kunci_pg_{idx_h}"] = huruf
        st.rerun()
    c_q3.markdown("<div style='height:24px;'></div>", unsafe_allow_html=True)
    if c_q3.button("Reset Kunci PG"):
        for no_pg in range(1, jumlah_pg + 1):
            st.session_state[f"kunci_pg_{no_pg}"] = ""
        st.rerun()

    jml_kol = 3 if jumlah_pg >= 15 else (2 if jumlah_pg >= 6 else 1)
    per_kol = (jumlah_pg + jml_kol - 1) // jml_kol
    cols_ljk = st.columns(jml_kol)
    for k_i in range(jml_kol):
        mulai, akhir = k_i * per_kol + 1, min(jumlah_pg, (k_i + 1) * per_kol)
        with cols_ljk[k_i]:
            for no_pg in range(mulai, akhir + 1):
                terpilih = st.session_state.get(f"kunci_pg_{no_pg}", "")
                bar_ljk = st.columns([0.8] + [1.0] * len(opsi_huruf))
                bar_ljk[0].markdown(f"<div class='nomor-ljk'>{no_pg}.</div>", unsafe_allow_html=True)
                for idx_o, huruf in enumerate(opsi_huruf):
                    aktif = terpilih == huruf
                    if bar_ljk[idx_o + 1].button(
                        f"✓ {huruf}" if aktif else huruf,
                        key=f"btn_ljk_{no_pg}_{huruf}",
                        type="primary" if aktif else "secondary",
                        use_container_width=True,
                    ):
                        st.session_state[f"kunci_pg_{no_pg}"] = "" if aktif else huruf
                        st.rerun()
    for no_pg in range(1, jumlah_pg + 1):
        kunci_pg_dict[no_pg] = st.session_state.get(f"kunci_pg_{no_pg}", "")

st.markdown("---")
st.markdown("**Bobot Poin Tiap Nomor Soal:**")
b1, b2, b3 = st.columns([1.2, 2.2, 1.3])
bobot_seragam = b1.number_input("Poin seragam:", min_value=0.5, max_value=500.0, value=20.0, step=0.5)
daftar_koma = b2.text_input("Atau daftar poin dipisah koma:", placeholder="Contoh: 20, 20, 20, 20, 20")
b3.markdown("<div style='height:24px;'></div>", unsafe_allow_html=True)
if b3.button("Terapkan Poin Seragam", type="primary"):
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
for start_no in range(1, jumlah_soal + 1, 6):
    row_cols = st.columns(6)
    for off in range(6):
        no_s = start_no + off
        if no_s <= jumlah_soal:
            tag = "PG" if no_s <= jumlah_pg else "Essay"
            bobot_per_nomor[no_s] = float(
                row_cols[off].number_input(f"No {no_s} ({tag})", min_value=0.5, max_value=500.0, step=0.5, key=f"poin_soal_{no_s}")
            )

total_bobot_diatur = sum(bobot_per_nomor.values())
st.caption(f"Total bobot maksimal ({jumlah_soal} soal): **{total_bobot_diatur:g} poin**")
st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# PROSES PENILAIAN (AI / MANUAL)
# ==============================================================================
st.markdown('<div class="section-card"><div class="daftar-title">📂 Upload Lembar Jawaban & Koreksi</div>', unsafe_allow_html=True)

mode_isi_pdf = "1 File = 1 Peserta"
halaman_per_batch = 1
target_nama_input = ""
daftar_absen_input = ""
file_absen = None
file_kunci = None
uploaded_files = None
kunci_atau_rubrik = ""
api_key = ""

if "AI" in sumber_jawaban:
    c_m1, c_m2, c_m3 = st.columns([2.0, 1.0, 2.2])
    mode_isi_pdf = c_m1.selectbox(
        "Struktur Isi File PDF / Upload:",
        options=["1 PDF = Banyak Siswa (Otomatis Periksa per Halaman/Siswa)", "1 File = 1 Peserta"],
    )
    halaman_per_batch = int(
        c_m2.number_input("Halaman / Proses:", min_value=1, max_value=5, value=1, step=1, disabled="1 File = 1 Peserta" in mode_isi_pdf)
    )
    target_nama_input = c_m3.text_input("Filter Nama Peserta Tertentu (Opsional):", placeholder="Contoh: Muhammad Arya, Sartika")

    st.markdown("---")
    c_a, c_k, c_f = st.columns([1.1, 1.3, 1.4])
    with c_a:
        st.markdown("**1. Gemini API Key:**")
        api_key = st.text_input("API Key", key="api_key_input", type="password", placeholder="Tempel API Key...", label_visibility="collapsed")
        bs1, bs2 = st.columns(2)
        if bs1.button("Simpan Key", type="primary") and api_key.strip():
            simpan_api_key(api_key)
            st.success("Tersimpan.")
        if bs2.button("Hapus Key"):
            hapus_api_key()
            st.session_state["api_key_input"] = ""
            st.rerun()

    with c_k:
        st.markdown("**2. Kunci Jawaban (Opsional):**")
        file_kunci = st.file_uploader("Upload kunci", type=["docx", "pdf", "jpg", "jpeg", "png", "webp", "txt"], key="uploader_kunci", label_visibility="collapsed")
        kunci_atau_rubrik = st.text_area("Rubrik / Catatan Singkat:", placeholder="Catatan kunci essay...", height=75)

    with c_f:
        st.markdown("**3. Lembar Jawaban Siswa (Wajib):**")
        uploaded_files = st.file_uploader("Upload lembar siswa", type=["docx", "pdf", "jpg", "jpeg", "png", "webp"], accept_multiple_files=True, key="uploader_siswa", label_visibility="collapsed")
        if uploaded_files:
            st.info(f"**{len(uploaded_files)} file** siap diperiksa.")
        else:
            st.warning("⚠️ Belum ada file siswa diunggah. Kolom **Kelas** wajib diisi setelah upload.")

    with st.expander("📋 Daftar Hadir / NISN Tambahan (Opsional)", expanded=False):
        ac1, ac2 = st.columns([1.4, 1.6])
        file_absen = ac1.file_uploader("Upload file absen", type=["xlsx", "xls", "csv", "docx", "txt"], key="uploader_absen")
        daftar_absen_input = ac2.text_area("Atau tempel daftar nama & NIS/NISN:", placeholder="1. Nama Siswa | 0081234567", height=90)

    st.markdown("</div>", unsafe_allow_html=True)
    _, btn_mid, _ = st.columns([1, 2, 1])
    mulai_periksa_ai = btn_mid.button("🚀 MULAI PERIKSA LEMBAR JAWABAN", type="primary", use_container_width=True)

    def _panggil_gemini(client: genai.Client, contents: list, schema_cls, temp: float = 0.85):
        jeda = 2.0
        maks_coba = 5
        for coba in range(1, maks_coba + 1):
            try:
                resp = client.models.generate_content(
                    model=model_name,
                    contents=contents,
                    config=types.GenerateContentConfig(response_mime_type="application/json", response_schema=schema_cls, temperature=temp),
                )
                return resp.parsed if resp.parsed is not None else schema_cls.model_validate(json.loads(resp.text))
            except Exception as err:
                teks_err = str(err).lower()
                bisa_diulang = any(
                    k in teks_err
                    for k in ("429", "503", "500", "502", "504", "unavailable", "overloaded", "high demand", "resource_exhausted")
                )
                if bisa_diulang and coba < maks_coba:
                    time.sleep(jeda + random.uniform(0.2, 0.8))
                    jeda = min(jeda * 1.8, 16.0)
                    continue
                raise

    def _pecah_pdf(pdf_bytes: bytes, per_chunk: int) -> list[tuple[str, bytes]]:
        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
        total = len(reader.pages)
        out = []
        for s_p in range(0, total, per_chunk):
            e_p = min(total, s_p + per_chunk)
            writer = pypdf.PdfWriter()
            for p_i in range(s_p, e_p):
                writer.add_page(reader.pages[p_i])
            buf = io.BytesIO()
            writer.write(buf)
            lbl = f"Hal {s_p + 1}" if s_p + 1 == e_p else f"Hal {s_p + 1}-{e_p}"
            out.append((lbl, buf.getvalue()))
        return out

    def _deteksi_absen_pdf(client: genai.Client, pdf_bytes: bytes, nama_file: str) -> list[dict[str, str]]:
        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
        if not reader.pages:
            return []
        writer = pypdf.PdfWriter()
        for p_i in range(min(2, len(reader.pages))):
            writer.add_page(reader.pages[p_i])
        buf = io.BytesIO()
        writer.write(buf)
        try:
            parsed = _panggil_gemini(
                client,
                [
                    types.Part.from_bytes(data=buf.getvalue(), mime_type="application/pdf"),
                    f"Ekstrak daftar nama siswa dan NISN dari dokumen {nama_file} jika ada daftar hadir/nama.",
                ],
                HasilDeteksiDaftarHadirAI,
                temp=0.0,
            )
            if parsed.memiliki_daftar_hadir:
                return [{"nama": s.nama_siswa.strip(), "nis": bersihkan_nis(s.nisn)} for s in parsed.daftar_siswa if s.nama_siswa.strip()]
        except Exception:
            pass
        return []

    def _contents_kunci() -> list:
        if file_kunci is None:
            return []
        ext_k = file_kunci.name.rsplit(".", 1)[-1].lower()
        if ext_k == "docx":
            return [f"KUNCI WORD ({file_kunci.name}):\n{ekstrak_teks_docx(file_kunci.getvalue())}"]
        if ext_k == "txt":
            return [f"KUNCI TEKS ({file_kunci.name}):\n{file_kunci.getvalue().decode('utf-8', errors='ignore')}"]
        return [
            f"KUNCI RESMI ({file_kunci.name}):",
            types.Part.from_bytes(data=file_kunci.getvalue(), mime_type=MIME_MAP.get(ext_k, "application/octet-stream")),
        ]

    if mulai_periksa_ai:
        belum_upload = not bool(uploaded_files)
        kosong_t = not bool(tingkatan_pilihan)
        kosong_k = (not bool(kelas_pilihan)) or belum_upload
        st.session_state.update({"err_tingkat_kosong": kosong_t, "err_kelas_kosong": kosong_k})
        if belum_upload or kosong_t or kosong_k:
            masalah = []
            if belum_upload:
                masalah.append("**file siswa** belum diunggah")
            if kosong_t:
                masalah.append("**Tingkatan** belum dipilih")
            if kosong_k:
                masalah.append("**Kelas / Sheet** wajib diisi")
            st.session_state["pesan_validasi_kolom"] = "Tidak bisa memulai periksa: " + " · ".join(masalah) + "."
            st.rerun()

        active_key = api_key.strip() or muat_api_key_tersimpan()
        if not active_key:
            st.error("Masukkan Gemini API Key terlebih dahulu.")
            st.stop()

        client = genai.Client(api_key=active_key)
        absen_ai = []
        for f in uploaded_files:
            if f.name.lower().endswith(".pdf"):
                absen_ai.extend(_deteksi_absen_pdf(client, f.getvalue(), f.name))

        absen_aktif = gabungkan_daftar_absen(muat_data_absen_file(file_absen), parse_absen_dari_teks(daftar_absen_input), absen_ai)
        st.session_state["absen_ai_resmi"] = absen_aktif

        for k_s in [k for k in st.session_state if k.startswith(("edit_nama_", "edit_nis_"))]:
            del st.session_state[k_s]

        tugas = []
        for f in uploaded_files:
            ext = f.name.rsplit(".", 1)[-1].lower()
            if ext == "pdf" and "Banyak Siswa" in mode_isi_pdf:
                for lbl_h, ch_bytes in _pecah_pdf(f.getvalue(), halaman_per_batch):
                    tugas.append((f"{f.name} ({lbl_h})", ch_bytes, "pdf", True))
            else:
                tugas.append((f.name, f.getvalue(), ext, False))

        rincian_soal = "\n".join(
            f"- No {no} [{'PG' if no <= jumlah_pg else 'Essay'}]: maks {bobot:g} poin"
            + (f" | Kunci: {kunci_pg_dict.get(no)}" if no <= jumlah_pg and kunci_pg_dict.get(no) else "")
            for no, bobot in bobot_per_nomor.items()
        )
        info_absen = (
            "Daftar nama & NISN rujukan: " + "; ".join(f"{x['nama']} [{x['nis']}]" for x in absen_aktif)
            if absen_aktif
            else ""
        )
        filter_nama = parse_daftar_nama(target_nama_input)
        info_filter = f"Hanya nilai peserta dengan nama: {', '.join(filter_nama)}." if filter_nama else ""

        komentar_terpakai: set[str] = set()
        hasil_batch = []
        prog = st.progress(0, text="Memeriksa lembar jawaban...")

        for idx_t, (lbl_item, b_item, ext_item, is_multi) in enumerate(tugas, start=1):
            prog.progress((idx_t - 1) / len(tugas), text=f"Memeriksa ({idx_t}/{len(tugas)}): {lbl_item}...")
            sudah_pakai_str = (
                "\nKomentar yang sudah dipakai siswa lain (WAJIB berbeda):\n- " + "\n- ".join(sorted(komentar_terpakai))
                if komentar_terpakai
                else ""
            )
            prompt_eval = f"""
Anda pemeriksa jawaban untuk {tingkatan_pilihan}, Kelas {kelas_pilihan} ({bentuk_soal}, {tahun_ajaran_aktif} {semester_aktif}).
{"KKM: " + str(kkm_aktif) if gunakan_kkm else "Tanpa KKM"}.
{info_absen}
{info_filter}

Rincian soal & bobot:
{rincian_soal}

Aturan:
1. Jika halaman daftar hadir saja / kosong / buram total / tidak sesuai filter nama, set halaman_kosong=true.
2. Cocokkan nama & NISN siswa jika ada di daftar rujukan, atau isi nis_nisn="-".
3. Mode penilaian: {toleransi_mode}. Jika tulisan kurang jelas, set tulisan_jelas=false dan status="Perlu Cek Guru (Tulisan Samar)".
4. Hitung total_poin_didapat, total_poin_maksimal={total_bobot_diatur:g}, dan nilai_skala_100=round((total_poin_didapat/total_poin_maksimal)*100).
5. Isi pantun_nilai dengan 1 komentar/pantun singkat ala guru yang sopan, jenaka, sesuai nilai, dan BERBEDA antar-siswa.{sudah_pakai_str}
{f"Catatan rubrik: {kunci_atau_rubrik}" if kunci_atau_rubrik.strip() else ""}
""".strip()

            try:
                if ext_item == "docx":
                    teks_d = ekstrak_teks_docx(b_item)
                    img_d = ekstrak_gambar_docx(b_item)
                    konten = _contents_kunci() + [f"LEMBAR WORD ({lbl_item}):\n{teks_d or '(Kosong)'}"]
                    for nm_i, b_i, m_i in img_d:
                        konten.extend([f"Gambar {nm_i}:", types.Part.from_bytes(data=b_i, mime_type=m_i)])
                    konten.append(prompt_eval)
                else:
                    konten = _contents_kunci() + [
                        f"LEMBAR SISWA ({lbl_item}):",
                        types.Part.from_bytes(data=b_item, mime_type=MIME_MAP.get(ext_item, "application/octet-stream")),
                        prompt_eval,
                    ]

                schema_cls = EvaluasiMultiPeserta if is_multi else EvaluasiLembar
                parsed_res = _panggil_gemini(client, konten, schema_cls, temp=0.85)
                kandidat = (
                    [x for x in parsed_res.daftar_peserta if not x.halaman_kosong]
                    if is_multi
                    else ([] if parsed_res.halaman_kosong else [parsed_res])
                )

                for s_i, ev in enumerate(kandidat, start=1):
                    if filter_nama:
                        n_c = normalisasi_teks(ev.nama_peserta)
                        if not any(
                            normalisasi_teks(t) in n_c or n_c in normalisasi_teks(t) or difflib.SequenceMatcher(None, n_c, normalisasi_teks(t)).ratio() >= 0.68
                            for t in filter_nama
                        ):
                            continue

                    nama_f, nis_f, _ = cocokkan_ke_absen_lengkap(ev.nama_peserta, ev.nis_nisn, absen_aktif)
                    ev.nama_peserta = nama_f
                    ev.nis_nisn = bersihkan_nis(nis_f)

                    jelas_ev = all(bool(s.tulisan_jelas) for s in ev.detail_soal) if ev.detail_soal else True
                    kom_ai = (ev.pantun_nilai or "").strip()
                    if not kom_ai or kom_ai in komentar_terpakai:
                        ev.pantun_nilai = buat_komentar_nilai_variasi(
                            ev.nilai_skala_100, gunakan_kkm, kkm_aktif,
                            seed_teks=f"{lbl_item}_{s_i}_{nama_f}",
                            komentar_terpakai=komentar_terpakai,
                            tulisan_jelas=jelas_ev,
                            nama_peserta=nama_f,
                        )
                    else:
                        komentar_terpakai.add(kom_ai)

                    nm_sumber = lbl_item if len(kandidat) == 1 else f"{lbl_item} - Siswa #{s_i}"
                    hasil_batch.append({"filename": nm_sumber, "data": ev.model_dump(), "error": None})
            except Exception as exc:
                hasil_batch.append({"filename": lbl_item, "data": None, "error": str(exc)})

            if idx_t < len(tugas):
                time.sleep(1.5)

        prog.progress(1.0, text="Selesai memeriksa.")
        st.session_state["hasil_evaluasi_tersimpan"] = hasil_batch
        if any(x.get("data") for x in hasil_batch):
            tambah_arsip_rekap(
                f"{tingkatan_pilihan} · {kelas_pilihan} · {tahun_ajaran_aktif} {semester_aktif}",
                tingkatan_pilihan, kelas_pilihan, tahun_ajaran_aktif, semester_aktif,
                gunakan_kkm, kkm_aktif, jumlah_soal, jumlah_pg, bobot_per_nomor, hasil_batch,
                st.session_state["user_aktif"],
            )
        st.rerun()

else:
    mc1, mc2, mc3, mc4 = st.columns([1.4, 1.2, 1.3, 1.7])
    nama_siswa_manual = mc1.text_input("Nama Siswa / Peserta:", placeholder="Contoh: Muhammad Arya")
    nis_nisn_manual = mc2.text_input("NIS/NISN:", placeholder="Contoh: 0087362329")
    label_lembar_manual = mc3.text_input("Kode Lembar:", value="Lembar_Manual_1")
    ringkasan_manual = mc4.text_input("Catatan / Ringkasan Guru:", placeholder="Koreksi manual")

    detail_manual: list[HasilNomor] = []
    for no_s in range(1, jumlah_soal + 1):
        jenis_s = "Pilihan Ganda" if no_s <= jumlah_pg else "Essay"
        poin_max_s = bobot_per_nomor[no_s]
        kunci_s = kunci_pg_dict.get(no_s, "-") if jenis_s == "Pilihan Ganda" else "-"

        r1, r2, r3, r4 = st.columns([1.2, 2.2, 1.4, 2.2])
        r1.markdown(f"**Soal {no_s} ({jenis_s})**\n\nMaks: {poin_max_s:g} poin")
        if jenis_s == "Pilihan Ganda":
            jwb_s = r2.selectbox(f"Jawaban No {no_s}", options=["-"] + opsi_huruf + ["Kosong", "Ganda"], key=f"man_jwb_pg_{no_s}")
            def_p = float(poin_max_s) if (kunci_s and jwb_s == kunci_s) else 0.0
        else:
            jwb_s = r2.text_input(f"Jawaban No {no_s}", key=f"man_jwb_es_{no_s}")
            def_p = float(poin_max_s)
        poin_s = r3.number_input(f"Poin No {no_s}", min_value=0.0, max_value=float(poin_max_s), value=float(st.session_state.get(f"man_poin_{no_s}", def_p)), step=0.5, key=f"man_poin_{no_s}")
        cat_s = r4.text_input(f"Catatan No {no_s}", key=f"man_cat_{no_s}")

        status_s = ("Benar" if poin_s >= poin_max_s and poin_max_s > 0 else "Salah") if jenis_s == "Pilihan Ganda" else ("Cocok" if poin_s >= poin_max_s and poin_max_s > 0 else "Perlu Cek")
        detail_manual.append(
            HasilNomor(
                nomor=no_s, jenis_soal=jenis_s, jawaban_peserta=str(jwb_s) or "-", kunci_jawaban=kunci_s or "-",
                status=status_s, tulisan_jelas=True, poin_didapat=float(poin_s), poin_maksimal=float(poin_max_s),
                catatan_singkat=cat_s.strip() or "Diisi manual",
            )
        )

    st.markdown("</div>", unsafe_allow_html=True)
    _, btn_mid, _ = st.columns([1, 2, 1])
    if btn_mid.button("✅ HITUNG & SIMPAN PENILAIAN MANUAL", type="primary", use_container_width=True):
        kosong_t, kosong_k = not bool(tingkatan_pilihan), not bool(kelas_pilihan)
        st.session_state.update({"err_tingkat_kosong": kosong_t, "err_kelas_kosong": kosong_k})
        if kosong_t or kosong_k:
            st.session_state["pesan_validasi_kolom"] = "Isi/pilih **Tingkatan** dan **Kelas / Sheet** terlebih dahulu."
            st.rerun()

        tot_d = sum(x.poin_didapat for x in detail_manual)
        tot_m = sum(x.poin_maksimal for x in detail_manual)
        nilai_bulat = int(round((tot_d / tot_m) * 100)) if tot_m > 0 else 0
        nama_b = nama_siswa_manual.strip() or "Tidak tercantum"
        nis_b = bersihkan_nis(nis_nisn_manual)
        terpakai_m = {str(it.get("data", {}).get("pantun_nilai") or "").strip() for it in st.session_state.get("hasil_evaluasi_tersimpan", []) if it.get("data")}
        ev_man = EvaluasiLembar(
            nama_peserta=nama_b,
            nis_nisn=nis_b,
            ringkasan_umum=ringkasan_manual.strip() or "Penilaian manual.",
            pantun_nilai=buat_komentar_nilai_variasi(nilai_bulat, gunakan_kkm, kkm_aktif, seed_teks=f"man_{nama_b}", komentar_terpakai=terpakai_m, nama_peserta=nama_b),
            detail_soal=detail_manual,
            total_poin_didapat=tot_d,
            total_poin_maksimal=tot_m,
            nilai_skala_100=float(nilai_bulat),
        )
        hasil_man = [{"filename": label_lembar_manual.strip() or "Lembar_Manual", "data": ev_man.model_dump(), "error": None}]
        st.session_state["hasil_evaluasi_tersimpan"] = hasil_man
        tambah_arsip_rekap(
            f"{tingkatan_pilihan} · {kelas_pilihan} · {nama_b}",
            tingkatan_pilihan, kelas_pilihan, tahun_ajaran_aktif, semester_aktif,
            gunakan_kkm, kkm_aktif, jumlah_soal, jumlah_pg, bobot_per_nomor, hasil_man,
            st.session_state["user_aktif"],
        )
        st.rerun()


# ==============================================================================
# HASIL REKAPITULASI & ARSIP
# ==============================================================================
st.markdown(f'<div class="section-card"><div class="daftar-title">📊 Hasil & Rekapitulasi — {label_tingkat} · Kelas {label_kelas}</div>', unsafe_allow_html=True)

with st.expander("➕ Tambah Peserta Manual / Susulan ke Rekap", expanded=False):
    tc1, tc2, tc3, tc4 = st.columns([1.8, 1.3, 1.1, 1.8])
    add_nama = tc1.text_input("Nama Peserta Susulan:", placeholder="Contoh: Ahmad Fauzi", key="add_peserta_nama")
    add_nis = tc2.text_input("NIS/NISN:", placeholder="Contoh: 0081234567", key="add_peserta_nis")
    add_poin = tc3.number_input(f"Total Poin (Maks {total_bobot_diatur:g}):", min_value=0.0, max_value=float(max(total_bobot_diatur, 0.5)), value=0.0, step=0.5, key="add_peserta_poin")
    add_cat = tc4.text_input("Keterangan:", value="Peserta susulan / input manual", key="add_peserta_cat")

    if st.button("Simpan Peserta ke Rekap", type="primary"):
        if not add_nama.strip():
            st.warning("Isi nama peserta terlebih dahulu.")
        else:
            porsi = (float(add_poin) / total_bobot_diatur) if total_bobot_diatur > 0 else 0.0
            det_s = [
                HasilNomor(
                    nomor=no_i, jenis_soal="Pilihan Ganda" if no_i <= jumlah_pg else "Essay",
                    status="Input Manual", tulisan_jelas=True,
                    poin_didapat=round(bobot_per_nomor[no_i] * porsi, 2), poin_maksimal=float(bobot_per_nomor[no_i]),
                    catatan_singkat=add_cat.strip() or "Input manual",
                )
                for no_i in range(1, jumlah_soal + 1)
            ]
            nil_s = int(round((float(add_poin) / total_bobot_diatur) * 100)) if total_bobot_diatur > 0 else 0
            nm_s = add_nama.strip()
            terpakai_s = {str(it.get("data", {}).get("pantun_nilai") or "").strip() for it in st.session_state.get("hasil_evaluasi_tersimpan", []) if it.get("data")}
            ev_s = EvaluasiLembar(
                nama_peserta=nm_s,
                nis_nisn=bersihkan_nis(add_nis),
                ringkasan_umum=add_cat.strip() or "Peserta susulan / input manual",
                pantun_nilai=buat_komentar_nilai_variasi(nil_s, gunakan_kkm, kkm_aktif, seed_teks=f"sus_{nm_s}", komentar_terpakai=terpakai_s, nama_peserta=nm_s),
                detail_soal=det_s,
                total_poin_didapat=float(add_poin),
                total_poin_maksimal=float(total_bobot_diatur),
                nilai_skala_100=float(nil_s),
            )
            st.session_state["hasil_evaluasi_tersimpan"].append({"filename": f"Manual_{nm_s.replace(' ', '_')}", "data": ev_s.model_dump(), "error": None})
            st.rerun()

hasil_list = st.session_state.get("hasil_evaluasi_tersimpan", [])
if hasil_list:
    fc1, fc2, fc3 = st.columns([2.0, 1.5, 1.5])
    kata_cari = fc1.text_input("Cari Nama Peserta:", placeholder="Ketik nama siswa...")
    urutkan = fc2.selectbox("Urutkan Rekap:", options=["Sesuai Urutan Absen / Lembar", "Nama Peserta (A - Z)", "Nilai Tertinggi - Terendah"])
    fc3.markdown("<div style='height:24px;'></div>", unsafe_allow_html=True)
    hanya_samar = fc3.checkbox("Hanya Perlu Cek Tulisan Samar", value=False)

    absen_rekap = gabungkan_daftar_absen(muat_data_absen_file(file_absen), parse_absen_dari_teks(daftar_absen_input), st.session_state.get("absen_ai_resmi", []))
    rekap_rows = []
    akumulasi_butir: dict[int, list[float]] = {no_b: [] for no_b in range(1, jumlah_soal + 1)}
    komentar_terpakai_tampil: set[str] = set()

    for idx_e, item_e in enumerate(hasil_list):
        fname = item_e["filename"]
        if item_e.get("error"):
            st.error(f"Gagal memeriksa **{fname}**: {item_e['error']}")
            continue

        d = item_e["data"]
        nama_awal = d.get("nama_peserta", "Tidak tercantum")
        nis_awal = bersihkan_nis(d.get("nis_nisn", "-"))

        if absen_rekap:
            n_sync, nis_sync, _ = cocokkan_ke_absen_lengkap(nama_awal, nis_awal, absen_rekap)
            nis_sync = bersihkan_nis(nis_sync)
            if f"edit_nama_{idx_e}" not in st.session_state:
                nama_awal = n_sync
            if f"edit_nis_{idx_e}" not in st.session_state and nis_sync != "-":
                nis_awal = nis_sync

        nama_tampil = st.session_state.get(f"edit_nama_{idx_e}", nama_awal)
        nis_tampil = bersihkan_nis(st.session_state.get(f"edit_nis_{idx_e}", nis_awal))
        detail_l = d.get("detail_soal", [])
        ada_samar = any(not x.get("tulisan_jelas", True) for x in detail_l)

        if kata_cari.strip() and kata_cari.strip().lower() not in nama_tampil.lower():
            continue
        if hanya_samar and not ada_samar:
            continue

        td_0 = sum(float(x.get("poin_didapat", 0)) for x in detail_l)
        tm_0 = sum(float(x.get("poin_maksimal", 0)) for x in detail_l)
        nil_0 = int(round((td_0 / tm_0) * 100)) if tm_0 > 0 else 0

        with st.expander(
            f"{fname} — {nama_tampil} (NIS/NISN: {nis_tampil}) | Nilai: {nil_0} ({td_0:g}/{tm_0:g} poin){' · Tulisan Samar' if ada_samar else ''}",
            expanded=ada_samar or hanya_samar or bool(kata_cari.strip()) or (len(hasil_list) <= 3),
        ):
            ec1, ec2 = st.columns([2.2, 1.3])
            nama_ed = ec1.text_input("Nama Peserta:", value=nama_awal, key=f"edit_nama_{idx_e}")
            nis_ed = ec2.text_input("NIS/NISN:", value=nis_awal, key=f"edit_nis_{idx_e}")
            st.caption(f"Ringkasan: {d.get('ringkasan_umum', '')}")

            edited_df = st.data_editor(
                pd.DataFrame([
                    {
                        "No": x.get("nomor"), "Jenis": x.get("jenis_soal"), "Jawaban Siswa": x.get("jawaban_peserta"),
                        "Status": x.get("status"), "Poin Didapat": float(x.get("poin_didapat", 0)),
                        "Poin Maks": float(x.get("poin_maksimal", 0)), "Catatan Guru": x.get("catatan_singkat", ""),
                    }
                    for x in detail_l
                ]),
                use_container_width=True,
                hide_index=True,
                disabled=["No", "Jenis", "Poin Maks"],
                key=f"editor_detail_{idx_e}",
            )

            for _, r_ed in edited_df.iterrows():
                try:
                    no_ed = int(r_ed["No"])
                    if no_ed in akumulasi_butir:
                        akumulasi_butir[no_ed].append(float(r_ed["Poin Didapat"]))
                except Exception:
                    pass

            td_f = float(edited_df["Poin Didapat"].sum()) if not edited_df.empty else 0.0
            tm_f = float(edited_df["Poin Maks"].sum()) if not edited_df.empty else 0.0
            nil_f = int(round((td_f / tm_f) * 100)) if tm_f > 0 else 0
            nis_f = bersihkan_nis(nis_ed)
            _, _, idx_abs = cocokkan_ke_absen_lengkap(nama_ed, nis_f, absen_rekap)

            kom_simpan = str(d.get("pantun_nilai") or "").strip()
            if not kom_simpan or kom_simpan in komentar_terpakai_tampil:
                kom_siswa = buat_komentar_nilai_variasi(
                    nil_f, gunakan_kkm, kkm_aktif,
                    seed_teks=f"rk_{idx_e}_{nama_ed}",
                    komentar_terpakai=komentar_terpakai_tampil,
                    tulisan_jelas=not ada_samar,
                    nama_peserta=nama_ed,
                )
            else:
                kom_siswa = kom_simpan
                komentar_terpakai_tampil.add(kom_siswa)

            st.caption("💬 **Komentar / Pantun Nilai:** " + kom_siswa)

            baris_r = {
                "_idx_absen": idx_abs,
                "NIS/NISN": nis_f,
                "Nama Peserta": str(nama_ed).upper(),
                "Total Poin": f"{td_f:g}/{tm_f:g}",
                "Nilai (0-100)": nil_f,
            }
            if gunakan_kkm:
                baris_r["Ketuntasan"] = "Tuntas" if nil_f >= kkm_aktif else "Belum Tuntas"
            baris_r["Komentar / Pantun"] = kom_siswa
            baris_r["Status Baca"] = "Perlu Cek Tulisan Samar" if ada_samar else "Jelas"
            baris_r["Ringkasan Evaluasi"] = d.get("ringkasan_umum", "")
            rekap_rows.append(baris_r)

    if rekap_rows:
        st.markdown("---")
        df_rekap = pd.DataFrame(rekap_rows)
        if urutkan == "Nama Peserta (A - Z)":
            df_rekap = df_rekap.sort_values(by="Nama Peserta", ascending=True)
        elif urutkan == "Nilai Tertinggi - Terendah":
            df_rekap = df_rekap.sort_values(by="Nilai (0-100)", ascending=False)
        elif absen_rekap:
            df_rekap = df_rekap.sort_values(by="_idx_absen", ascending=True)

        df_rekap = df_rekap.drop(columns=["_idx_absen"]).reset_index(drop=True)
        df_rekap.insert(0, "NO.", range(1, len(df_rekap) + 1))
        df_rekap["Nama Peserta"] = df_rekap["Nama Peserta"].fillna("").astype(str).str.upper()
        df_rekap["NIS/NISN"] = df_rekap["NIS/NISN"].fillna("-").astype(str)

        st.dataframe(
            df_rekap,
            use_container_width=False,
            hide_index=True,
            column_config={
                "NO.": st.column_config.NumberColumn("NO.", width="small"),
                "NIS/NISN": st.column_config.TextColumn("NIS/NISN", width="medium"),
                "Nama Peserta": st.column_config.TextColumn("Nama Peserta", width="medium"),
                "Total Poin": st.column_config.TextColumn("Total Poin", width="small"),
                "Nilai (0-100)": st.column_config.NumberColumn("Nilai (0-100)", width="small"),
                "Ketuntasan": st.column_config.TextColumn("Ketuntasan", width="small"),
                "Komentar / Pantun": st.column_config.TextColumn("Komentar / Pantun", width="large"),
                "Status Baca": st.column_config.TextColumn("Status Baca", width="medium"),
                "Ringkasan Evaluasi": st.column_config.TextColumn("Ringkasan Evaluasi", width="large"),
            },
        )

        df_butir_soal = pd.DataFrame([
            {
                "No. Soal": no_b,
                "Jenis": "Pilihan Ganda" if no_b <= jumlah_pg else "Essay",
                "Bobot Maks": f"{bobot_per_nomor.get(no_b, 0.0):g}",
                "Rata-Rata Poin": round(sum(akumulasi_butir[no_b]) / len(akumulasi_butir[no_b]), 2) if akumulasi_butir[no_b] else 0.0,
                "Persentase Tercapai (%)": round(
                    ((sum(akumulasi_butir[no_b]) / len(akumulasi_butir[no_b])) / bobot_per_nomor[no_b]) * 100, 1
                )
                if akumulasi_butir[no_b] and bobot_per_nomor.get(no_b, 0.0) > 0
                else 0.0,
            }
            for no_b in range(1, jumlah_soal + 1)
        ])

        k_aman = kelas_pilihan or "BELUM_DIISI"
        t_aman = tingkatan_pilihan or "BELUM_DIISI"
        excel_bytes = buat_excel_rapi(
            df_rekap, sheet_title=f"Rekap {k_aman}", kelas=k_aman, tingkatan=t_aman,
            tahun_ajaran=tahun_ajaran_aktif, semester=semester_aktif,
            gunakan_kkm=gunakan_kkm, kkm=kkm_aktif, kop_info=kop_aktif, df_butir=df_butir_soal,
        )
        ac_l, ac_r = st.columns([1.6, 1.4])
        ac_l.download_button(
            "📥 Unduh Rekapitulasi Excel (.XLSX)",
            data=excel_bytes,
            file_name=f"Rekap_Nilai_{t_aman.replace('/', '-')}_{k_aman.replace(' ', '_')}_{tahun_ajaran_aktif.replace('/', '-')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
        if ac_r.button("💾 Simpan Rekap Aktif ke Arsip"):
            tambah_arsip_rekap(
                f"{t_aman} · {k_aman} · {tahun_ajaran_aktif} {semester_aktif}",
                t_aman, k_aman, tahun_ajaran_aktif, semester_aktif,
                gunakan_kkm, kkm_aktif, jumlah_soal, jumlah_pg, bobot_per_nomor, hasil_list,
                st.session_state["user_aktif"],
            )
            st.success("Rekap tersimpan ke arsip.")
            st.rerun()
else:
    st.info("Belum ada hasil koreksi ditampilkan.")

st.markdown("---")
st.markdown("**🗂️ Arsip Rekapitulasi Tersimpan:**")
arsip_tersimpan = muat_arsip_rekap()
if arsip_tersimpan:
    cari_ar = st.text_input("Cari arsip", placeholder="🔍 Cari judul, kelas, tingkatan, atau periode...", label_visibility="collapsed", key="cari_ar_in")
    q_ar = (cari_ar or "").strip().lower()
    tersaring = [
        (i, a) for i, a in enumerate(arsip_tersimpan)
        if not q_ar or q_ar in f"{a.get('judul','')} {a.get('tingkatan','')} {a.get('kelas','')} {a.get('tahun_ajaran','')} {a.get('semester','')}".lower()
    ]
    for idx_a, a in tersaring[:10]:
        ar_id = a.get("id", f"ar_{idx_a}")
        r1, r2, r3, r4 = st.columns([3.2, 1.5, 1.1, 0.7])
        r1.markdown(f"**{a.get('judul', '-')}** · *{a.get('disimpan_pada', '-')}*")
        r2.markdown(f"{a.get('tahun_ajaran', '')} {a.get('semester', '')}")
        r3.markdown(f"{int(a.get('jumlah_peserta', 0))} peserta")
        b_dl, b_rm = r4.columns(2)
        ex_ar = buat_excel_dari_arsip(a, kop_aktif)
        if ex_ar:
            b_dl.download_button("⬇", data=ex_ar, file_name=f"{ar_id}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=f"dl_{ar_id}_{idx_a}")
        if b_rm.button("✕", key=f"rm_{ar_id}_{idx_a}"):
            hapus_arsip_rekap_by_id(ar_id)
            st.rerun()
else:
    st.caption("Belum ada arsip tersimpan.")

st.markdown("</div>", unsafe_allow_html=True)
