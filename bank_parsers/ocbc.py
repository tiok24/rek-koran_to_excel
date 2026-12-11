"""
Parser PDF "Rekening Koran Giro / Current Account Statement" OCBC (mis. Giro MCY Smart).

Kolom: Tgl Trans | Tgl Valuta | Uraian (bisa >1 baris) | Debet | Kredit | Saldo
Debet = uang keluar, Kredit = uang masuk. Angka gaya Inggris (1,234,567.89).

Satu rekening bisa berisi beberapa mata uang (CNH, IDR, USD, ...). Tiap bagian diawali
baris "Currency Code : XXX" lalu "Beginning Balance", dan bagian bisa berlanjut ke halaman
berikutnya. Semua mata uang masuk ke SATU file Excel, berurutan seperti di PDF:
  - kolom Bank berisi "OCBC <mata uang>",
  - saldo berjalan dimulai lagi dari Beginning Balance tiap mata uang (lihat saldo_awal_seksi).
Tabel ringkasan di halaman terakhir (tunggakan, saldo min/maks, kurs) tidak dibaca.

Hanya PDF digital (berteks); PDF berpassword harus disimpan ulang tanpa password dulu.
"""

import re
from datetime import datetime

import pdfplumber

from pdf_ke_rekor_bca import kelompok_baris, teks_baris
from .common import (RE_ANGKA, angka, buat_transaksi, kolom_terdekat, nomor_bulan,
                     pilih_arah, pusat_kolom, rapikan_nama, set_periode)

NAMA = "OCBC"
RE_TGL = re.compile(r"^\d{2}/\d{2}/\d{4}$")
RE_PERIODE = re.compile(r"(\d{1,2})\s+([A-Za-z]{3,9})\s+(\d{4})\s*-\s*(\d{1,2})\s+([A-Za-z]{3,9})\s+(\d{4})")
RE_MATA_UANG = re.compile(r"Currency\s*Code\s*[:.]?\s*([A-Z]{3})\b", re.I)
RE_SALDO_AWAL = re.compile(r"Beginning\s+Balance", re.I)
RE_BERITA_KOSONG = re.compile(r"^Berita\s*[:.]?\s*[-.]*\s*$", re.I)
X_KOLOM_KANAN = 275     # kolom kanan header (Nomor Rekening, Cabang, Periode) mulai ~283 pt
# akhir tabel transaksi: tabel ringkasan ("Mata Uang / Currency ...") atau teks syarat ("BILAMANA ...")
RE_AKHIR_TABEL = re.compile(r"^(Mata\s+Uang|BILAMANA|IN THE EVENT)\b", re.I)


def cocok(teks_halaman_1):
    t = teks_halaman_1.upper()
    return "OCBC" in t and ("CURRENT ACCOUNT STATEMENT" in t or "REKENING KORAN" in t)


def _header(page):
    teks = page.extract_text() or ""
    words = page.extract_words(x_tolerance=2)
    info = {"Cabang": None, "Nama": rapikan_nama(_nama_pemilik(words)),
            "No Rekening": None, "Periode": None, "Mata Uang": None}

    m = re.search(r"NOMOR\s+REKENING\s*/\s*:\s*(\d{6,})", teks, re.I)
    info["No Rekening"] = m.group(1) if m else None
    m = re.search(r"CABANG\s*/\s*BRANCH\s*:\s*([^\n]+)", teks, re.I)
    info["Cabang"] = m.group(1).strip() if m else None
    m = re.search(r"MATA\s+UANG\s*/\s*:\s*([A-Z]{3})\b", teks)
    info["Mata Uang"] = m.group(1) if m else None

    m = RE_PERIODE.search(teks[teks.upper().find("PERIOD"):] if "PERIOD" in teks.upper() else teks)
    if not m:
        raise ValueError("Periode tidak ditemukan di PDF OCBC.")
    d1, b1, y1, d2, b2, y2 = m.groups()
    if not (nomor_bulan(b1) and nomor_bulan(b2)):
        raise ValueError(f"Nama bulan periode tidak dikenali: {b1} / {b2}.")
    set_periode(info, datetime(int(y1), nomor_bulan(b1), int(d1)),
                datetime(int(y2), nomor_bulan(b2), int(d2)))
    return info


def _nama_pemilik(words):
    """Baris pertama di bawah 'Kepada Yth:' di kotak alamat kiri. Kolom kanan (Cabang, Periode,
    ...) dibuang dulu: baris "CABANG / BRANCH" letaknya sedikit lebih tinggi daripada nama."""
    k = [w for w in words if w["text"].startswith("Kepada") and w["x0"] < 120]
    if not k:
        return None
    k = min(k, key=lambda w: w["top"])
    kiri = [w for w in words if w["x1"] < X_KOLOM_KANAN and k["bottom"] - 1 < w["top"] < k["bottom"] + 40]
    baris = kelompok_baris(kiri)
    return teks_baris(baris[0]) if baris else None


def _nama_lawan(detail):
    """Pindah buku: 'JAYA RAYA/Debit 056800012181 Kredit ...' -> 'JAYA RAYA'."""
    for baris in detail:
        m = re.match(r"^(.+?)\s*/\s*Debit\b", baris, re.I)
        if m:
            return rapikan_nama(m.group(1))
    return None


def _halaman(page, st):
    """Baca transaksi satu halaman ke `st` (status berjalan antarhalaman)."""
    words = page.extract_words(x_tolerance=2)
    judul = [w for w in words if w["text"].upper().startswith("URAIAN")]
    if not judul:
        return                                  # halaman ringkasan saja
    h = min(judul, key=lambda w: w["top"])
    zona = [w for w in words if h["top"] - 25 <= w["top"] <= h["top"] + 40]
    pusat = pusat_kolom([dict(w, text=w["text"].upper().rstrip("/").strip()) for w in zona],
                        {"debit": "DEBET", "kredit": "KREDIT", "saldo": "SALDO"})
    if len(pusat) < 3:
        raise ValueError("Header kolom OCBC (Debet/Kredit/Saldo) tidak ditemukan.")
    bawah = [w["bottom"] for w in zona
             if w["text"].upper() in ("DESCRIPTION", "DEBIT", "CREDIT", "BALANCE", "DATE")]
    bawah_header = max(bawah) if bawah else h["bottom"] + 25
    # angka hanya di kolom Debet/Kredit/Saldo (bukan nomor di dalam uraian)
    batas_angka = pusat["debit"] - 35

    for b in kelompok_baris([w for w in words if w["top"] > bawah_header + 1]):
        t = teks_baris(b)
        if RE_AKHIR_TABEL.match(t):
            break
        m = RE_MATA_UANG.search(t)
        if m:
            st["mata_uang"], st["saldo_awal_seksi"] = m.group(1).upper(), None
            st["mata_uang_semua"].append(st["mata_uang"])
            continue
        angka_baris = [w for w in b if RE_ANGKA.match(w["text"])
                       and (w["x0"] + w["x1"]) / 2 > batas_angka]
        if RE_SALDO_AWAL.search(t):
            if angka_baris:
                st["saldo_awal_seksi"] = angka(angka_baris[-1]["text"])
            continue

        tgl = [w for w in b if RE_TGL.match(w["text"])]
        uraian = teks_baris([w for w in b if w not in tgl and w not in angka_baris]).strip()
        if tgl:
            nilai = {}
            for w in angka_baris:
                nilai[kolom_terdekat(w, pusat)] = angka(w["text"])
            st["baris"].append({
                "tanggal": datetime.strptime(tgl[0]["text"], "%d/%m/%Y"),
                "uraian": [uraian] if uraian else [],
                "nilai": nilai,
                "mata_uang": st["mata_uang"],
                # Beginning Balance hanya untuk transaksi pertama sesudahnya
                "saldo_awal_seksi": st["saldo_awal_seksi"],
            })
            st["saldo_awal_seksi"] = None
        elif uraian and st["baris"] and not RE_BERITA_KOSONG.match(uraian):
            st["baris"][-1]["uraian"].append(uraian)       # baris lanjutan uraian


def proses(file_obj):
    hasil = {"transaksi": [], "saldo_awal": None, "ringkasan": {}, "ringkasan_umum": {}}
    st = {"mata_uang": None, "saldo_awal_seksi": None, "mata_uang_semua": [], "baris": []}
    with pdfplumber.open(file_obj) as pdf:
        info = _header(pdf.pages[0])
        for page in pdf.pages:
            _halaman(page, st)

    for r in st["baris"]:
        ket_bank = r["uraian"][0] if r["uraian"] else ""
        detail = r["uraian"][1:]
        keluar, masuk = pilih_arah(r["nilai"].get("debit"), r["nilai"].get("kredit"))
        t = buat_transaksi(r["tanggal"], ket_bank, " ".join(detail) or None, _nama_lawan(detail),
                           keluar, masuk, r["nilai"].get("saldo"), detail=detail)
        t["mata_uang"] = r["mata_uang"]
        t["saldo_awal_seksi"] = r["saldo_awal_seksi"]
        hasil["transaksi"].append(t)

    if hasil["transaksi"]:
        hasil["saldo_awal"] = hasil["transaksi"][0]["saldo_awal_seksi"]
    if st["mata_uang_semua"]:
        info["Mata Uang"] = ", ".join(dict.fromkeys(st["mata_uang_semua"]))
    return info, hasil
