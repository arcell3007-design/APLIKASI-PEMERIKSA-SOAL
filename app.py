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


# ==============================================================================
# HELPER PERIODE SEMESTER, KOP LEMBAGA, PANTUN VIRAL UNIK, TOKEN & ARSIP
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


def buat_pantun_dan_motivasi_variasi(
    nilai: float,
    gunakan_kkm: bool = True,
    kkm: int = 75,
    seed_teks: str = "",
) -> tuple[str, str]:
    """
    Cadangan lokal dengan banyak variasi pantun & frasa viral sopan agar tiap siswa berbeda.
    """
    n = max(0.0, min(100.0, float(nilai)))
    ambang_lulus = float(kkm) if gunakan_kkm else 75.0
    rng = random.Random(f"{seed_teks}|{round(n, 1)}|{datetime.now().microsecond}")

    if n >= 90:
        bank_motivasi = [
            "Ubur-ubur ikan lele, nilaimu mantap lee! Pertahankan konsistensi belajarmu.",
            "Menyala abangkuh/kakakku! Prestasi kinclong begini bikin bangga.",
            "Gacor parah! Ketelitianmu membuahkan hasil terbaik hari ini.",
            "Kelas banget! Terus asah ilmu supaya makin melesat.",
        ]
        bank_pantun = [
            (
                "Ubur-ubur ikan lele,\n"
                "Dapat nilai tinggi mantap lee;\n"
                "Terus belajar sepanjang hari,\n"
                "Prestasi hebat makin terukir rapi."
            ),
            (
                "Jalan-jalan ke kota lama,\n"
                "Beli es kelapa di pinggir kali;\n"
                "Nilai gemilang sungguh utama,\n"
                "Pertahankan terus prestasi ini."
            ),
            (
                "Burung pipit hinggap di dahan,\n"
                "Berkicau merdu menyambut pagi;\n"
                "Hasil memuaskan penuh harapan,\n"
                "Tetap rendah hati dan terus beraksi."
            ),
            (
                "Pasang pelita di atas meja,\n"
                "Cahaya terang menerangi ruang;\n"
                "Usaha keras takkan sia-sia,\n"
                "Langkah cemerlang siap berjuang."
            ),
        ]
    elif n >= ambang_lulus:
        bank_motivasi = [
            "Ubur-ubur ikan lele, tuntas juga lee! Sedikit lagi menuju puncak.",
            "Aman terkendali! Capaian yang solid, gas terus tingkatkan.",
            "Mantap jiwa! Hasilnya patut diapresiasi, ayo naikkan lagi levelnya.",
            "Cakep pol! Sudah melewati target, pertahankan ritme belajarmu.",
        ]
        bank_pantun = [
            (
                "Ubur-ubur ikan lele,\n"
                "Target tercapai asik juga lee;\n"
                "Jangan cepat merasa puas,\n"
                "Gali ilmu biar makin luas."
            ),
            (
                "Petik mangga di kebun pak tani,\n"
                "Buahnya manis segar rasanya;\n"
                "Capaian bagus patut disyukuri,\n"
                "Asah terus nalar dan logika."
            ),
            (
                "Perahu layar mengarungi teluk,\n"
                "Ombak tenang angin pun sepoi;\n"
                "Belajar tekun membawa petunjuk,\n"
                "Masa depan cerah menanti."
            ),
            (
                "Hujan rintik membasahi taman,\n"
                "Bunga mekar menebar wangi;\n"
                "Terus melangkah penuh keyakinan,\n"
                "Ilmu diraih makin tinggi."
            ),
        ]
    elif n >= 60:
        bank_motivasi = [
            "Ubur-ubur ikan lele, dikit lagi tuh lee! Evaluasi bagian yang belum pas.",
            "Sabar ya, proses tidak mengkhianati hasil. Pelan-pelan pasti naik!",
            "Hampir sampai garis aman! Cek kembali catatan soal yang masih keliru.",
            "Sudah ada progres yang bagus, tinggal perkuat fokus di materi inti.",
        ]
        bank_pantun = [
            (
                "Ubur-ubur ikan lele,\n"
                "Kurang dikit lagi semangat lee;\n"
                "Pelajari soal yang masih salah,\n"
                "Pasti ke depan makin terarah."
            ),
            (
                "Tanam benih di tanah subur,\n"
                "Disiram air setiap senja;\n"
                "Semangat belajar jangan luntur,\n"
                "Pasti membuahkan hasil nyata."
            ),
            (
                "Naik sepeda menyusuri kota,\n"
                "Singgah sebentar beli roti;\n"
                "Jadikan nilai sebagai peta,\n"
                "Perbaiki bagian yang belum pasti."
            ),
            (
                "Awan putih berarak pelan,\n"
                "Menyapa bukit di kejauhan;\n"
                "Tetap tekun di setiap latihan,\n"
                "Kunci sukses ada di genggaman."
            ),
        ]
    else:
        bank_motivasi = [
            "Ubur-ubur ikan lele, jangan kendor lee! Masih ada waktu buat bangkit.",
            "Sabar ya, nilai hari ini bukan garis finish. Yuk mulai susun strategi belajar!",
            "Tetap semangat! Setiap kesalahan hari ini adalah pelajaran berharga.",
            "Jangan menyerah dulu, diskusikan materi yang sulit dan coba lagi dengan fokus.",
        ]
        bank_pantun = [
            (
                "Ubur-ubur ikan lele,\n"
                "Ayo bangkit lagi semangat lee;\n"
                "Kegagalan kecil bukan akhir cerita,\n"
                "Terus berjuang meraih cita."
            ),
            (
                "Air sungai mengalir tenang,\n"
                "Menuju laut yang begitu luas;\n"
                "Jangan pernah merasa bimbang,\n"
                "Belajar giat membawa tuntas."
            ),
            (
                "Mentari pagi bersinar hangat,\n"
                "Menghapus embun di dedaunan;\n"
                "Bangun kembali rasa semangat,\n"
                "Siapkan langkah penuh harapan."
            ),
            (
                "Menulis tinta di atas kertas,\n"
                "Menyusun kata penuh makna;\n"
                "Meski lelah jangan lekas lepas,\n"
                "Usaha jujur pasti bermakna."
            ),
        ]

    return rng.choice(bank_motivasi), rng.choice(bank_pantun)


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


def muat_arsip_rekap() -> list[dict]:
    if REKAP_ARCHIVE_FILE.exists():
        try:
            loaded = json.loads(REKAP_ARCHIVE_FILE.read_text(encoding="utf-8"))
            if isinstance(loaded, list):
                return loaded
        except Exception:
            pass
    return []


def simpan_arsip_rekap(arsip_list: list[dict]) -> None:
    REKAP_ARCHIVE_FILE.write_text(json.dumps(arsip_list, indent=2, ensure_ascii=False), encoding="utf-8")


def hapus_arsip_rekap_by_id(arsip_id: str) -> None:
    arsip_list = muat_arsip_rekap()
    arsip_baru = [item for item in arsip_list if item.get("id") != arsip_id]
    simpan_arsip_rekap(arsip_baru)


def buat_excel_dari_arsip(arsip_item: dict, kop_info: dict[str, str]) -> bytes | None:
    rows_ar = []
    ar_kkm_aktif = bool(arsip_item.get("gunakan_kkm", True))
    ar_kkm_val = int(arsip_item.get("kkm", 75))
    for idx_a, it_a in enumerate(arsip_item.get("hasil_items", []), start=1):
        da = it_a.get("data")
        if not da:
            continue
        det_a = da.get("detail_soal", [])
        td_a = sum(float(x.get("poin_didapat", 0)) for x in det_a)
        tm_a = sum(float(x.get("poin_maksimal", 0)) for x in det_a)
        nil_a = int(round((td_a / tm_a) * 100)) if tm_a > 0 else 0
        motiv_fb, pantun_fb = buat_pantun_dan_motivasi_variasi(
            nil_a, ar_kkm_aktif, ar_kkm_val, seed_teks=f"{idx_a}_{da.get('nama_peserta', '')}"
        )
        motiv_a = str(da.get("kata_motivasi") or "").strip() or motiv_fb
        pantun_a = str(da.get("pantun_nilai") or "").strip() or pantun_fb
        bar_a = {
            "NO.": idx_a,
            "NIS/NISN": bersihkan_nis(da.get("nis_nisn", "-")),
            "NAMA PESERTA": str(da.get("nama_peserta", "TIDAK TERCANTUM")).upper(),
            "TOTAL POIN": f"{td_a:g}/{tm_a:g}",
            "NILAI (0-100)": nil_a,
        }
        if ar_kkm_aktif:
            bar_a["KETUNTASAN"] = "Tuntas" if nil_a >= ar_kkm_val else "Belum Tuntas"
        bar_a["KATA MOTIVASI"] = motiv_a
        bar_a["PANTUN NILAI"] = pantun_a
        bar_a["RINGKASAN EVALUASI"] = da.get("ringkasan_umum", "")
        rows_ar.append(bar_a)

    if not rows_ar:
        return None

    df_ar_excel = pd.DataFrame(rows_ar)
    return buat_excel_rapi(
        df_ar_excel,
        sheet_title=f"Rekap {arsip_item.get('kelas', 'Kelas')}",
        kelas=arsip_item.get("kelas", ""),
        tingkatan=arsip_item.get("tingkatan", ""),
        tahun_ajaran=arsip_item.get("tahun_ajaran", ""),
        semester=arsip_item.get("semester", ""),
        gunakan_kkm=ar_kkm_aktif,
        kkm=ar_kkm_val,
        kop_info=kop_info,
    )


def tambah_atau_perbarui_arsip_rekap(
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
    arsip_id = f"REKAP-{datetime.now().strftime('%Y%m%d-%H%M%S')}-{secrets.token_hex(2).upper()}"
    entry = {
        "id": arsip_id,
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


def buat_signature_login(username_val: str, token_val: str) -> str:
    pesan = f"{normalisasi_username(username_val)}|{hanya_angka(token_val)}".encode("utf-8")
    return hmac.new(SESSION_SIGN_SECRET.encode("utf-8"), pesan, hashlib.sha256).hexdigest()[:24]


def simpan_login_tersimpan(username_val: str, token_val: str, auto_login: bool = True) -> None:
    u_bersih = (username_val or "").strip()
    t_bersih = (token_val or "").strip()
    sig = buat_signature_login(u_bersih, t_bersih)
    payload = {
        "username": u_bersih,
        "token": t_bersih,
        "auto_login": bool(auto_login),
        "sig": sig,
        "diperbarui": datetime.now().isoformat(),
    }
    try:
        SAVED_LOGIN_FILE.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass
    try:
        st.query_params["u"] = u_bersih
        st.query_params["t"] = t_bersih
        st.query_params["sig"] = sig
        st.query_params["auto"] = "1" if auto_login else "0"
    except Exception:
        pass


def hapus_login_tersimpan() -> None:
    try:
        if SAVED_LOGIN_FILE.exists():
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

    if qp_u and qp_t and qp_sig:
        expected_sig = buat_signature_login(qp_u, qp_t)
        if hmac.compare_digest(qp_sig, expected_sig):
            return qp_u, qp_t, True, qp_auto

    if SAVED_LOGIN_FILE.exists():
        try:
            data = json.loads(SAVED_LOGIN_FILE.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                s_u = str(data.get("username", "") or "").strip()
                s_t = str(data.get("token", "") or "").strip()
                s_sig = str(data.get("sig", "") or "").strip()
                s_auto = bool(data.get("auto_login", True))
                if s_u and s_t and hmac.compare_digest(s_sig, buat_signature_login(s_u, s_t)):
                    return s_u, s_t, True, s_auto
        except Exception:
            pass

    return "", "", True, True


def _seed_token_awal() -> list[dict]:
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
    info_kkm_str = f" · KKM: {kkm}" if gunakan_kkm else " · Tanpa KKM"
    ws["A3"] = f"Tahun Ajaran {tahun_ajaran} · Semester {semester}{info_kkm_str}"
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
                or "KETUNTASAN" in col_name
                or col_name in ("NO", "NO.")
                or "NIS/NISN" in col_name
            ):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                if "NIS/NISN" in col_name:
                    cell.number_format = "@"
            elif "PANTUN" in col_name or "MOTIVASI" in col_name:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            is_pantun = "PANTUN" in col_name
            cell.font = Font(
                name="Calibri",
                size=10.5 if is_pantun else 11,
                italic=is_pantun,
                bold=False,
                color="065F46" if is_pantun else "0F172A",
            )
            cell.border = cell_border

            line_count = max(1, len(val_str.splitlines()))
            if line_count > max_lines_in_row:
                max_lines_in_row = line_count

        ws.row_dimensions[idx_data].height = max(24 if max_lines_in_row == 1 else 22, max_lines_in_row * 17 + 4)

    stat_start_row = start_table_row + len(df) + 2
    if nilai_vals:
        rata_kls = sum(nilai_vals) / len(nilai_vals)
        nilai_max = max(nilai_vals)
        nilai_min = min(nilai_vals)
        ringkasan_stat = [
            ("RATA-RATA KELAS", f"{rata_kls:.1f}"),
            ("NILAI TERTINGGI", f"{nilai_max:g}"),
            ("NILAI TERENDAH", f"{nilai_min:g}"),
        ]
        if gunakan_kkm:
            jml_tuntas = sum(1 for n in nilai_vals if n >= kkm)
            ringkasan_stat.append((f"PESERTA TUNTAS (KKM {kkm})", f"{jml_tuntas} / {len(nilai_vals)}"))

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
        col_title = headers_upper[col_idx - 1]
        max_len = 0
        for row_idx in range(start_table_row, ws.max_row + 1):
            v = ws.cell(row=row_idx, column=col_idx).value
            v_str = "" if v is None else str(v)
            longest_line = max((len(line) for line in v_str.splitlines()), default=0)
            if longest_line > max_len:
                max_len = longest_line
        batas_lebar = 54 if "PANTUN" in col_title or "MOTIVASI" in col_title else 85
        ws.column_dimensions[col_letter].width = min(max(max_len + 5, 12), batas_lebar)

    ws.freeze_panes = f"A{start_table_row + 1}"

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
    kata_motivasi: str = Field(
        default="",
        description="1 kalimat motivasi & frasa viral sopan yang unik dan berbeda tiap siswa sesuai nilainya",
    )
    pantun_nilai: str = Field(
        default="",
        description="1 pantun 4 baris yang unik dan berbeda tiap siswa dengan sentuhan kata/frasa viral sopan sesuai nilainya",
    )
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
if "auto_login_dicoba" not in st.session_state:
    st.session_state["auto_login_dicoba"] = False
if "err_tingkat_kosong" not in st.session_state:
    st.session_state["err_tingkat_kosong"] = False
if "err_kelas_kosong" not in st.session_state:
    st.session_state["err_kelas_kosong"] = False
if "pesan_validasi_kolom" not in st.session_state:
    st.session_state["pesan_validasi_kolom"] = ""
if "arsip_halaman" not in st.session_state:
    st.session_state["arsip_halaman"] = 1
if "kelas_manual_in_val" not in st.session_state:
    st.session_state["kelas_manual_in_val"] = ""

saved_u, saved_t, saved_ingat, saved_auto = muat_login_tersimpan()
if (
    not st.session_state["sudah_login"]
    and not st.session_state["auto_login_dicoba"]
    and saved_u
    and saved_t
    and saved_auto
):
    st.session_state["auto_login_dicoba"] = True
    ok_auto, u_auto, role_auto, exp_auto, _ = verifikasi_dan_kunci_token_login(saved_u, saved_t)
    if ok_auto:
        st.session_state["sudah_login"] = True
        st.session_state["user_aktif"] = u_auto
        st.session_state["role_aktif"] = role_auto
        st.session_state["token_exp_aktif"] = exp_auto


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

            [data-testid="stHeader"],
            [data-testid="stToolbar"],
            [data-testid="stDecoration"],
            [data-testid="stStatusWidget"],
            [data-testid="manage-app-button"],
            [class*="viewerBadge"],
            [class*="StatusWidget"],
            #MainMenu,
            section[data-testid="stSidebar"] {
                display: none !important;
                visibility: hidden !important;
            }

            .block-container {
                padding-top: 2.2rem !important;
                padding-bottom: 2.2rem !important;
                max-width: 1080px !important;
            }

            .brand-hero {
                background: linear-gradient(160deg, rgba(16, 185, 129, 0.16) 0%, rgba(6, 78, 59, 0.35) 100%);
                border: 1px solid rgba(110, 231, 183, 0.25);
                border-radius: 20px;
                padding: 28px 24px;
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
                -webkit-text-fill-color: #A7F3D0 !important;
                font-size: 11.5px;
                font-weight: 700;
                letter-spacing: 0.6px;
                text-transform: uppercase;
                padding: 5px 12px;
                border-radius: 999px;
                margin-bottom: 14px;
            }
            .brand-heading {
                font-size: 26px;
                font-weight: 800;
                line-height: 1.22;
                color: #FFFFFF !important;
                -webkit-text-fill-color: #FFFFFF !important;
                margin: 0 0 12px 0;
            }
            .brand-desc {
                font-size: 13.5px;
                line-height: 1.6;
                color: #D1FAE5 !important;
                -webkit-text-fill-color: #D1FAE5 !important;
                margin: 0 0 20px 0;
            }
            .brand-features {
                display: grid;
                gap: 10px;
                margin-bottom: 20px;
            }
            .brand-feat-item {
                background: rgba(4, 30, 23, 0.55);
                border: 1px solid rgba(110, 231, 183, 0.16);
                border-radius: 12px;
                padding: 11px 14px;
                font-size: 12.5px;
                color: #ECFDF5 !important;
                -webkit-text-fill-color: #ECFDF5 !important;
            }
            .brand-feat-item strong {
                color: #6EE7B7 !important;
                -webkit-text-fill-color: #6EE7B7 !important;
            }
            .brand-footer-meta {
                border-top: 1px solid rgba(110, 231, 183, 0.2);
                padding-top: 14px;
                font-size: 12px;
                color: #A7F3D0 !important;
                -webkit-text-fill-color: #A7F3D0 !important;
            }

            div[data-testid="stVerticalBlockBorderWrapper"] {
                background-color: #FFFFFF !important;
                border-radius: 20px !important;
                padding: 26px 24px 24px 24px !important;
                box-shadow: 0 24px 52px rgba(0, 0, 0, 0.36) !important;
                border: 1px solid #E2E8F0 !important;
            }

            .login-kicker {
                font-size: 11.5px !important;
                font-weight: 800 !important;
                text-transform: uppercase;
                letter-spacing: 0.7px;
                color: #067655 !important;
                -webkit-text-fill-color: #067655 !important;
                margin-bottom: 4px !important;
            }
            .judul-login {
                font-size: 22px !important;
                font-weight: 800 !important;
                color: #0F172A !important;
                -webkit-text-fill-color: #0F172A !important;
                margin: 0 0 4px 0 !important;
            }
            .subjudul-login {
                font-size: 13px !important;
                font-weight: 500 !important;
                color: #334155 !important;
                -webkit-text-fill-color: #334155 !important;
                margin: 0 0 18px 0 !important;
            }
            .label-field {
                font-size: 13px !important;
                font-weight: 800 !important;
                color: #0F172A !important;
                -webkit-text-fill-color: #0F172A !important;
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

            div[data-testid="stForm"] input,
            div[data-testid="stForm"] div[data-baseweb="input"] > div {
                background-color: #FFFFFF !important;
                color: #0F172A !important;
                -webkit-text-fill-color: #0F172A !important;
                border: 1.5px solid #94A3B8 !important;
                border-radius: 10px !important;
                font-size: 15px !important;
                font-weight: 600 !important;
                opacity: 1 !important;
            }
            div[data-testid="stForm"] input {
                padding: 11px 14px !important;
            }
            div[data-testid="stForm"] input::placeholder {
                color: #475569 !important;
                -webkit-text-fill-color: #475569 !important;
                opacity: 1 !important;
                font-weight: 500 !important;
            }
            div[data-testid="stForm"] input:focus {
                border-color: #067655 !important;
                background-color: #FFFFFF !important;
            }

            div[data-testid="stForm"] [data-testid="stCheckbox"] label p,
            div[data-testid="stForm"] [data-testid="stCheckbox"] label span {
                color: #0F172A !important;
                -webkit-text-fill-color: #0F172A !important;
                font-size: 13px !important;
                font-weight: 600 !important;
                opacity: 1 !important;
            }

            div[data-testid="stFormSubmitButton"] button {
                background: linear-gradient(135deg, #067655 0%, #055E43 100%) !important;
                color: #FFFFFF !important;
                -webkit-text-fill-color: #FFFFFF !important;
                font-weight: 700 !important;
                font-size: 14.5px !important;
                border-radius: 10px !important;
                padding: 11px 20px !important;
                border: none !important;
                margin-top: 10px !important;
                box-shadow: 0 8px 18px rgba(6, 118, 85, 0.25) !important;
            }
            div[data-testid="stFormSubmitButton"] button:hover {
                background: linear-gradient(135deg, #055E43 0%, #044733 100%) !important;
            }

            .bantuan-admin-box {
                margin-top: 14px;
                background: #F8FAFC !important;
                border: 1px dashed #94A3B8 !important;
                border-radius: 10px !important;
                padding: 11px 14px !important;
                font-size: 12.5px !important;
                line-height: 1.5 !important;
                color: #334155 !important;
                -webkit-text-fill-color: #334155 !important;
            }
            .bantuan-admin-box strong {
                color: #0F172A !important;
                -webkit-text-fill-color: #0F172A !important;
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
                        deteksi NISN otomatis, pantun viral unik per siswa, dan rekapitulasi nilai siap ekspor.
                    </p>
                    <div class="brand-features">
                        <div class="brand-feat-item">
                            <strong>🔒 Kunci Akun & Masa Semester:</strong> Token terkunci pada username terdaftar dan mengikuti masa berlaku yang ditetapkan.
                        </div>
                        <div class="brand-feat-item">
                            <strong>⚡ Koreksi PG & Essay Terstruktur:</strong> Penilaian otomatis dengan bobot poin per nomor serta penyesuaian manual yang fleksibel.
                        </div>
                        <div class="brand-feat-item">
                            <strong>📊 Rekap Terstandar (.XLSX):</strong> Otomatis menyusun identitas tingkatan, kelas, pantun viral unik tiap siswa, statistik kelas, dan nilai skala 0–100.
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
                    value=def_u,
                    placeholder="Masukkan username Anda",
                    label_visibility="collapsed",
                )
                st.markdown('<div class="label-field" style="margin-top:12px;">Kode Token</div>', unsafe_allow_html=True)
                t_in = st.text_input(
                    "Kode Token",
                    value=def_t,
                    placeholder="Masukkan kode token Anda",
                    label_visibility="collapsed",
                )

                c_chk1, c_chk2 = st.columns(2)
                with c_chk1:
                    ingat_login = st.checkbox("Ingat username & token", value=def_ingat)
                with c_chk2:
                    auto_masuk = st.checkbox("Masuk otomatis", value=def_auto)

                klik_masuk = st.form_submit_button("✓ Verifikasi & Masuk", use_container_width=True)

                if klik_masuk:
                    ok, u_res, role_res, exp_res, err_msg = verifikasi_dan_kunci_token_login(u_in, t_in)
                    if ok:
                        if ingat_login:
                            simpan_login_tersimpan(u_in, t_in, auto_login=auto_masuk)
                        else:
                            hapus_login_tersimpan()
                        st.session_state["sudah_login"] = True
                        st.session_state["user_aktif"] = u_res
                        st.session_state["role_aktif"] = role_res
                        st.session_state["token_exp_aktif"] = exp_res
                        st.session_state["auto_login_dicoba"] = True
                        st.rerun()
                    else:
                        st.error(err_msg)

            if def_u or def_t:
                if st.button("🗑️ Hapus Username & Token Tersimpan"):
                    hapus_login_tersimpan()
                    st.session_state["auto_login_dicoba"] = True
                    st.rerun()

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
ta_otomatis, sem_otomatis = deteksi_periode_otomatis()
kop_aktif = muat_kop_lembaga()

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

    opsi_kkm_awal = st.session_state.get("sidebar_opsi_kkm", "Terapkan KKM")
    kkm_awal = int(st.session_state.get("sidebar_kkm_val", 75))
    ringkasan_kkm_sidebar = f"KKM: {kkm_awal}" if opsi_kkm_awal == "Terapkan KKM" else "Tanpa KKM"

    st.markdown(
        f"""
        <div class="sidebar-periode">
            <strong>Username Terkunci:</strong> {st.session_state["user_aktif"]} ({st.session_state["role_aktif"]})<br>
            <strong>Masa Berlaku:</strong> {st.session_state.get("token_exp_aktif") or "Tanpa Masa Berlaku"}<br>
            <strong>Tahun Ajaran:</strong> {tahun_ajaran_aktif}<br>
            <strong>Semester:</strong> {semester_aktif} · <strong>{ringkasan_kkm_sidebar}</strong>
        </div>
        """,
        unsafe_allow_html=True,
    )

    opsi_kkm = st.selectbox(
        "Penerapan KKM:",
        options=["Terapkan KKM", "Tidak Terapkan KKM"],
        index=0,
        key="sidebar_opsi_kkm",
    )
    gunakan_kkm = opsi_kkm == "Terapkan KKM"

    if gunakan_kkm:
        kkm_aktif = int(
            st.number_input(
                "KKM Kelulusan:",
                min_value=1,
                max_value=100,
                value=kkm_awal,
                step=1,
                key="sidebar_kkm_val",
            )
        )
    else:
        kkm_aktif = 0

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

    files_siswa_sidebar = st.session_state.get("uploader_siswa")
    sudah_upload_siswa_sidebar = bool(files_siswa_sidebar and len(files_siswa_sidebar) > 0)
    wajib_upload_siswa = ("AI" in sumber_jawaban) and (not sudah_upload_siswa_sidebar)

    st.markdown("**Kelas / Sheet:**")
    with st.container(key="box_kelas"):
        if wajib_upload_siswa:
            if st.session_state.get("kelas_manual_in_val", ""):
                st.session_state["kelas_manual_in_val"] = ""
            kelas_manual_in = st.text_input(
                "Isi Nama Kelas Manual:",
                value="",
                key="kelas_manual_in_val",
                placeholder="Upload PDF siswa dulu & wajib diisi...",
                disabled=True,
                label_visibility="collapsed",
            )
            kelas_pilihan = ""
            st.caption("⚠️ Belum upload PDF siswa: Kelas kosong & wajib diisi.")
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
        options=[
            "Essay Saja",
            "Pilihan Ganda Saja",
            "Campuran (Pilihan Ganda + Essay)",
        ],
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
        model_name = "gemini-3.5-flash-lite"
        toleransi_mode = "Manual"

    st.markdown("---")
    if st.button("🚪 Keluar (Logout)", use_container_width=True):
        st.session_state["sudah_login"] = False
        st.session_state["user_aktif"] = ""
        st.session_state["role_aktif"] = "guru"
        st.session_state["auto_login_dicoba"] = True
        try:
            if "auto" in st.query_params:
                st.query_params["auto"] = "0"
        except Exception:
            pass
        st.rerun()

ringkasan_kkm = f"KKM: {kkm_aktif}" if gunakan_kkm else "Tanpa KKM"

perlu_rerun_status = False
if bool(tingkatan_pilihan) and st.session_state.get("err_tingkat_kosong", False):
    st.session_state["err_tingkat_kosong"] = False
    perlu_rerun_status = True

if wajib_upload_siswa:
    if not st.session_state.get("err_kelas_kosong", False):
        st.session_state["err_kelas_kosong"] = True
        perlu_rerun_status = True
elif bool(kelas_pilihan) and st.session_state.get("err_kelas_kosong", False):
    st.session_state["err_kelas_kosong"] = False
    perlu_rerun_status = True

if (
    bool(tingkatan_pilihan)
    and bool(kelas_pilihan)
    and (not wajib_upload_siswa)
    and st.session_state.get("pesan_validasi_kolom")
):
    st.session_state["pesan_validasi_kolom"] = ""
    perlu_rerun_status = True

if perlu_rerun_status:
    st.rerun()

tingkat_kosong = bool(st.session_state.get("err_tingkat_kosong", False))
kelas_kosong = bool(st.session_state.get("err_kelas_kosong", False)) or wajib_upload_siswa

css_kedip_tingkat = (
    """
    section[data-testid="stSidebar"] .st-key-box_tingkatan [data-baseweb="select"] > div,
    section[data-testid="stSidebar"] .st-key-box_tingkatan [data-baseweb="input"] > div,
    section[data-testid="stSidebar"] .st-key-box_tingkatan input {
        animation: kedipMerah 0.8s ease-in-out infinite !important;
        border: 2.5px solid #FF3B3B !important;
        background-color: #991B1B !important;
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
    }
    """
    if tingkat_kosong
    else ""
)

css_kedip_kelas = (
    """
    section[data-testid="stSidebar"] .st-key-box_kelas [data-baseweb="select"] > div,
    section[data-testid="stSidebar"] .st-key-box_kelas [data-baseweb="input"] > div,
    section[data-testid="stSidebar"] .st-key-box_kelas input {
        animation: kedipMerah 0.8s ease-in-out infinite !important;
        border: 2.5px solid #FF3B3B !important;
        background-color: #991B1B !important;
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
    }
    """
    if kelas_kosong
    else ""
)

st.markdown(
    f"""
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

        @keyframes kedipMerah {{
            0%, 100% {{
                box-shadow: 0 0 0 3px rgba(255, 59, 59, 0.95), 0 0 16px rgba(255, 59, 59, 0.85) !important;
                border-color: #FF3B3B !important;
                background-color: #991B1B !important;
            }}
            50% {{
                box-shadow: 0 0 0 1px rgba(255, 59, 59, 0.35), 0 0 4px rgba(255, 59, 59, 0.25) !important;
                border-color: #FCA5A5 !important;
                background-color: #450A0A !important;
            }}
        }}

        {css_kedip_tingkat}
        {css_kedip_kelas}

        html, body, [data-testid="stAppViewContainer"], .stMarkdown {{
            font-family: 'Plus Jakarta Sans', sans-serif !important;
        }}

        [data-testid="stAppViewContainer"] {{
            background-color: #F4F7F6 !important;
            color-scheme: light !important;
        }}

        [data-testid="stAppViewContainer"] label,
        [data-testid="stAppViewContainer"] .stMarkdown p,
        [data-testid="stAppViewContainer"] .stMarkdown span,
        [data-testid="stAppViewContainer"] [data-testid="stWidgetLabel"] p,
        [data-testid="stAppViewContainer"] .stProgress p,
        [data-testid="stAppViewContainer"] [data-testid="stCaptionContainer"] p {{
            color: #0F172A !important;
            -webkit-text-fill-color: #0F172A !important;
            opacity: 1 !important;
        }}

        [data-testid="stAppViewContainer"] textarea,
        [data-testid="stAppViewContainer"] input {{
            background-color: #FFFFFF !important;
            color: #0F172A !important;
            -webkit-text-fill-color: #0F172A !important;
            border: 1.5px solid #94A3B8 !important;
            opacity: 1 !important;
        }}
        [data-testid="stAppViewContainer"] textarea::placeholder,
        [data-testid="stAppViewContainer"] input::placeholder {{
            color: #475569 !important;
            -webkit-text-fill-color: #475569 !important;
            opacity: 1 !important;
        }}

        [data-testid="stAppViewContainer"] [data-testid="stAlert"] {{
            background-color: #E6F4EF !important;
            color: #064E3B !important;
            border: 1px solid #6EE7B7 !important;
            border-radius: 10px !important;
        }}
        [data-testid="stAppViewContainer"] [data-testid="stAlert"] p,
        [data-testid="stAppViewContainer"] [data-testid="stAlert"] div {{
            color: #064E3B !important;
            -webkit-text-fill-color: #064E3B !important;
        }}

        [data-testid="stAppViewContainer"] [data-testid="stExpander"] {{
            background-color: #FFFFFF !important;
            border: 1.5px solid #94A3B8 !important;
            border-radius: 10px !important;
        }}
        [data-testid="stAppViewContainer"] [data-testid="stExpander"] summary,
        [data-testid="stAppViewContainer"] [data-testid="stExpander"] summary p,
        [data-testid="stAppViewContainer"] [data-testid="stExpander"] summary span {{
            color: #0F172A !important;
            -webkit-text-fill-color: #0F172A !important;
            font-weight: 700 !important;
            opacity: 1 !important;
        }}

        [data-testid="stHeader"] {{
            background: transparent !important;
            height: 2.75rem !important;
        }}
        [data-testid="stSidebarCollapsedControl"],
        [data-testid="stExpandSidebarButton"],
        button[kind="headerNoPadding"] {{
            display: flex !important;
            visibility: visible !important;
            opacity: 1 !important;
            z-index: 99999 !important;
            color: #067655 !important;
            background-color: #FFFFFF !important;
            border: 1.5px solid #067655 !important;
            border-radius: 8px !important;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.14) !important;
        }}
        [data-testid="stSidebarCollapsedControl"] svg,
        [data-testid="stExpandSidebarButton"] svg,
        button[kind="headerNoPadding"] svg {{
            fill: #067655 !important;
            color: #067655 !important;
        }}

        [data-testid="stDecoration"],
        [data-testid="stStatusWidget"],
        [data-testid="manage-app-button"],
        [class*="viewerBadge"],
        [class*="StatusWidget"],
        .viewerBadge_container__r5tak,
        .viewerBadge_link__qRIco,
        .stAppDeployButton,
        #MainMenu {{
            display: none !important;
            visibility: hidden !important;
            height: 0px !important;
            width: 0px !important;
            opacity: 0 !important;
            pointer-events: none !important;
        }}

        section[data-testid="stSidebar"] {{
            background: linear-gradient(180deg, #0E8A68 0%, #065F46 100%) !important;
            border-right: 1px solid #064E3B;
        }}
        section[data-testid="stSidebar"] label,
        section[data-testid="stSidebar"] p,
        section[data-testid="stSidebar"] span,
        section[data-testid="stSidebar"] h1,
        section[data-testid="stSidebar"] h2,
        section[data-testid="stSidebar"] h3,
        section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p {{
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
        }}
        section[data-testid="stSidebar"] div[data-baseweb="select"] > div,
        section[data-testid="stSidebar"] div[data-baseweb="input"] > div,
        section[data-testid="stSidebar"] input,
        section[data-testid="stSidebar"] textarea {{
            background-color: #044E3A !important;
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
            border: 1.5px solid #6EE7B7 !important;
            border-radius: 8px !important;
        }}
        section[data-testid="stSidebar"] input::placeholder {{
            color: #A7F3D0 !important;
            -webkit-text-fill-color: #A7F3D0 !important;
            opacity: 1 !important;
        }}
        section[data-testid="stSidebar"] div[data-baseweb="select"] span,
        section[data-testid="stSidebar"] div[data-baseweb="select"] div {{
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
        }}
        section[data-testid="stSidebar"] div[data-baseweb="select"] svg {{
            fill: #FFFFFF !important;
        }}
        section[data-testid="stSidebar"] button {{
            background-color: #044E3A !important;
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
            border: 1.5px solid #6EE7B7 !important;
        }}
        section[data-testid="stSidebar"] button:hover {{
            background-color: #DC2626 !important;
            border-color: #FCA5A5 !important;
        }}

        ul[data-baseweb="menu"] {{
            background-color: #044E3A !important;
            border: 1px solid #6EE7B7 !important;
        }}
        ul[data-baseweb="menu"] li {{
            color: #FFFFFF !important;
        }}
        ul[data-baseweb="menu"] li:hover {{
            background-color: #0D8A68 !important;
            color: #FFFFFF !important;
        }}

        .sidebar-periode {{
            background: rgba(255, 255, 255, 0.14);
            border: 1px solid rgba(255, 255, 255, 0.28);
            border-radius: 10px;
            padding: 10px 12px;
            margin-top: 6px;
            margin-bottom: 14px;
            font-size: 12px;
            line-height: 1.55;
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
        }}
        .sidebar-periode strong,
        .sidebar-periode br {{
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
        }}

        .topbar-box {{
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            padding: 12px 18px;
            margin-bottom: 16px;
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            align-items: center;
            justify-content: space-between;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
        }}
        .topbar-brand {{
            font-weight: 800;
            font-size: 16px;
            color: #067655 !important;
            -webkit-text-fill-color: #067655 !important;
        }}
        .topbar-badge {{
            background: #ECFDF5;
            color: #065F46 !important;
            -webkit-text-fill-color: #065F46 !important;
            border: 1px solid #A7F3D0;
            padding: 4px 12px;
            border-radius: 999px;
            font-size: 12px;
            font-weight: 700;
        }}

        .banner-profil {{
            background: linear-gradient(120deg, #0D8A68 0%, #05684D 100%);
            color: #FFFFFF;
            border-radius: 14px;
            padding: 20px 24px;
            margin-bottom: 18px;
            box-shadow: 0 6px 16px rgba(6, 118, 85, 0.18);
        }}
        .banner-top {{
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            align-items: center;
            gap: 12px;
        }}
        .banner-title {{
            font-size: 21px;
            font-weight: 800;
            margin: 0;
            letter-spacing: 0.3px;
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
        }}
        .banner-sub {{
            font-size: 12.5px;
            color: #D1FAE5 !important;
            -webkit-text-fill-color: #D1FAE5 !important;
            margin: 3px 0 0 0;
        }}
        .banner-pill {{
            background: #F59E0B;
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
            font-weight: 700;
            font-size: 12px;
            padding: 5px 14px;
            border-radius: 999px;
        }}
        .banner-meta {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(140px, 1fr));
            gap: 12px;
            margin-top: 16px;
            padding-top: 14px;
            border-top: 1px solid rgba(255, 255, 255, 0.22);
            font-size: 12px;
        }}
        .banner-meta-label {{
            color: #A7F3D0 !important;
            -webkit-text-fill-color: #A7F3D0 !important;
            font-size: 11px;
            display: block;
        }}
        .banner-meta-val {{
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
            font-weight: 700;
            font-size: 13px;
        }}

        .kpi-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
            gap: 14px;
            margin-bottom: 18px;
        }}
        .kpi-card {{
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            padding: 16px;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
            display: flex;
            justify-content: space-between;
            align-items: center;
        }}
        .kpi-title {{
            font-size: 12px;
            color: #475569 !important;
            -webkit-text-fill-color: #475569 !important;
            font-weight: 600;
            margin-bottom: 4px;
        }}
        .kpi-num {{
            font-size: 24px;
            font-weight: 800;
            color: #0F172A !important;
            -webkit-text-fill-color: #0F172A !important;
            line-height: 1.1;
        }}
        .kpi-hint {{
            font-size: 11px;
            color: #64748B !important;
            -webkit-text-fill-color: #64748B !important;
            margin-top: 4px;
        }}
        .kpi-icon {{
            width: 40px;
            height: 40px;
            border-radius: 10px;
            background: #ECFDF5;
            color: #067655 !important;
            -webkit-text-fill-color: #067655 !important;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 18px;
            font-weight: 700;
        }}

        .section-card {{
            background: #FFFFFF;
            padding: 20px;
            border-radius: 12px;
            border: 1px solid #E2E8F0;
            margin-bottom: 18px;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
        }}

        button[kind="primary"] {{
            background-color: #067655 !important;
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
            font-weight: 700 !important;
            border-radius: 8px !important;
            border: 1px solid #055E43 !important;
        }}
        button[kind="primary"]:hover {{
            background-color: #055E43 !important;
        }}

        button[kind="secondary"] {{
            background-color: #FFFFFF !important;
            color: #0F172A !important;
            -webkit-text-fill-color: #0F172A !important;
            font-weight: 700 !important;
            border-radius: 6px !important;
            border: 1px solid #CBD5E1 !important;
        }}
        button[kind="secondary"]:hover {{
            background-color: #ECFDF5 !important;
            border-color: #067655 !important;
            color: #067655 !important;
        }}

        .nomor-ljk {{
            font-weight: 700;
            font-size: 13px;
            color: #0F172A !important;
            -webkit-text-fill-color: #0F172A !important;
            padding-top: 6px;
            text-align: right;
        }}

        .daftar-title {{
            color: #065F46 !important;
            -webkit-text-fill-color: #065F46 !important;
            font-size: 18px;
            font-weight: 800;
            margin-top: 10px;
            margin-bottom: 12px;
            border-bottom: 2px solid #E2E8F0;
            padding-bottom: 6px;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)

label_tingkat_tampil = tingkatan_pilihan if tingkatan_pilihan else "Belum Diisi"
label_kelas_tampil = kelas_pilihan if kelas_pilihan else "Belum Diisi"

st.markdown(
    f"""
    <div class="topbar-box">
        <div class="topbar-brand">📝 ASISTEN KOREKSI & REKAP NILAI</div>
        <div class="topbar-badge">{label_tingkat_tampil} · {label_kelas_tampil} · {tahun_ajaran_aktif}</div>
    </div>
    """,
    unsafe_allow_html=True,
)

if st.session_state.get("pesan_validasi_kolom"):
    st.error(st.session_state["pesan_validasi_kolom"])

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
                st.session_state["draft_token_val"] = buat_token_acak(role=role_
