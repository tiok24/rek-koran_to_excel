"""
Parser CSV BCA "Account Portfolio - Transaction Inquiry" (KlikBCA Bisnis, file CorpAcctTrxn*.csv).

Ciri format:
    - Header: Account Number / Name / Period (dd/mm/yyyy - dd/mm/yyyy) / Currency Code.
    - Kolom: Transaction Date | Description | Branch | Amount | Balance
    - Tanggal "dd/mm" (tanpa tahun, tahun diambil dari Period); Amount "30,000.00 DB" / "1,000.00 CR".
    - Footer: Start Balance, Mutasi Debit (+jumlah), Mutasi Credit (+jumlah), Last Balance
      -> dipakai untuk memverifikasi hasil.

Isi keterangan memakai aturan yang sama dengan CSV BCA lain (bca_csv), karena teks transaksinya sama.
Konvensi: t["Debit"] = uang KELUAR (DB), t["Kredit"] = uang MASUK (CR).
"""

import csv
import re
from datetime import datetime

import pdf_ke_rekor_bca as bca
from . import bca_csv
from .common import buat_transaksi, set_periode, tahun_untuk_bulan
from .csv_parser import _decode

NAMA = "BCA CSV"
LABEL_EXCEL = "BCA"
RE_TGL = re.compile(r"^(\d{2})/(\d{2})(?:/(\d{4}))?$")
RE_JUMLAH = re.compile(r"^\s*(-?[\d,]*\d\.\d{2})\s*(DB|CR)\s*$", re.I)
RE_ANGKA = re.compile(r"^\s*-?[\d,]*\d\.\d{2}\s*$")
RE_TGL_PERIODE = re.compile(r"\d{1,2}/\d{1,2}/\d{4}")


def cocok(data):
    teks = _decode(data) if isinstance(data, (bytes, bytearray)) else str(data)
    kepala = teks[:2500]
    return ("Account Portfolio" in kepala or "Transaction Inquiry" in kepala) and \
        re.search(r"Transaction Date\W+Description\W+Branch\W+Amount\W+Balance", kepala) is not None


def _angka(teks):
    return float(teks.replace(",", "").strip())


def _meta(baris):
    m = {"nama": "", "no_rekening": "", "periode": None, "mata_uang": None,
         "saldo_awal": None, "saldo_akhir": None,
         "total_debit": None, "n_debit": None, "total_kredit": None, "n_kredit": None}
    for sel in baris:
        if not sel:
            continue
        t = sel[0].strip()
        kv = re.match(r"^([A-Za-z ]+?)\s*:\s*(.*)$", t)
        if not kv:
            continue
        k, v = kv.group(1).strip().lower(), kv.group(2).strip()
        if k == "account number":
            m["no_rekening"] = v
        elif k == "name":
            m["nama"] = v
        elif k == "period":
            p = RE_TGL_PERIODE.findall(v)
            if len(p) == 2:
                m["periode"] = tuple(datetime.strptime(x, "%d/%m/%Y") for x in p)
        elif k == "currency code":
            m["mata_uang"] = v
        elif k in ("start balance", "last balance") and RE_ANGKA.match(v):
            m["saldo_awal" if k == "start balance" else "saldo_akhir"] = _angka(v)
        elif k in ("mutasi debit", "mutasi credit") and RE_ANGKA.match(v):
            n = sel[1].strip() if len(sel) > 1 and sel[1].strip().isdigit() else None
            if k == "mutasi debit":
                m["total_debit"], m["n_debit"] = _angka(v), int(n) if n else None
            else:
                m["total_kredit"], m["n_kredit"] = _angka(v), int(n) if n else None
    return m


def proses_csv(data):
    teks = _decode(data) if isinstance(data, (bytes, bytearray)) else str(data)
    baris = [s for s in csv.reader(teks.splitlines())]
    meta = _meta(baris)
    if not meta["periode"]:
        raise ValueError("Baris 'Period' tidak ditemukan di CSV BCA.")
    awal, akhir = meta["periode"]

    transaksi, catatan, dilewati = [], [], 0
    for sel in baris:
        if len(sel) < 5:
            continue
        mt = RE_TGL.match(sel[0].strip())
        if not mt:
            continue
        mj = RE_JUMLAH.match(sel[3])
        if not mj:
            dilewati += 1
            catatan.append(f"Baris dilewati (jumlah tidak terbaca): {sel[0]} {sel[1].strip()[:40]}")
            continue
        d, bln = int(mt.group(1)), int(mt.group(2))
        thn = int(mt.group(3)) if mt.group(3) else tahun_untuk_bulan(bln, awal, akhir)
        try:
            tgl = datetime(thn, bln, d)
        except ValueError:
            dilewati += 1
            catatan.append(f"Baris dilewati (tanggal tidak valid): {sel[0]}")
            continue
        jumlah = abs(_angka(mj.group(1)))
        arah = mj.group(2).upper()
        saldo = _angka(sel[4]) if RE_ANGKA.match(sel[4]) else None
        jenis, detail = bca_csv._pecah_keterangan([sel[1]], jumlah)
        transaksi.append(buat_transaksi(
            tgl, bca.keterangan_bank(jenis, []), bca.keterangan_lengkap(detail),
            bca_csv._bersihkan_nama(bca_csv._nama_csv(jenis, detail)),
            jumlah if arah == "DB" else None, jumlah if arah == "CR" else None,
            saldo, detail=detail))

    if not transaksi:
        raise ValueError("Tidak ada transaksi yang terbaca dari CSV BCA.")

    info = {"Cabang": None, "Nama": meta["nama"], "No Rekening": meta["no_rekening"] or "BCA",
            "Periode": None, "Mata Uang": meta["mata_uang"]}
    set_periode(info, awal, akhir)

    ringkasan = {k: meta[k] for k in ("saldo_awal", "saldo_akhir", "total_debit", "total_kredit",
                                      "n_debit", "n_kredit")}
    saldo_awal = meta["saldo_awal"]
    if saldo_awal is None:
        t0 = transaksi[0]
        saldo_awal = (t0["Saldo"] - (t0["Kredit"] or 0) + (t0["Debit"] or 0)
                      if t0["Saldo"] is not None else 0.0)
    hasil = {"transaksi": transaksi, "saldo_awal": saldo_awal, "ringkasan": {},
             "ringkasan_umum": ringkasan, "dilewati": dilewati, "urutan_dibalik": False,
             "catatan": catatan}
    return info, hasil
