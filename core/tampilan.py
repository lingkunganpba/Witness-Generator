"""Penyusun tabel untuk ditampilkan. Hanya memakai pandas, tidak bergantung pada Streamlit,
sehingga bisa diuji sendiri dan dipakai ulang jika tampilan diganti di masa depan."""
from __future__ import annotations

import pandas as pd

from core.reader import (
    ALAT, JUDUL, KOSONG, PARAMETER, PERLU_REVIEW, SUBJUDUL, TIDAK_DIKENALI, ReadResult,
)

LABEL_JENIS = {
    PARAMETER: "Parameter",
    SUBJUDUL: "Subjudul",
    ALAT: "Alat",
    KOSONG: "Kosong",
    JUDUL: "Judul bidang/produk",
    TIDAK_DIKENALI: "Tidak dikenali",
}


def _t(teks: str) -> str:
    """Untuk tampilan: baris baru menjadi spasi. Data aslinya tidak diubah."""
    return " ".join(str(teks).split())


def _asal(teks: str, asal: str) -> str:
    return _t(teks) if asal == "asli" else f"↓ {_t(teks)}"


def tabel_butir(hasil: ReadResult, semua_kolom: bool = False) -> pd.DataFrame:
    nama_alat = {a.alat_id: _t(a.nama) for a in hasil.alat}
    baris = []
    for no, b in enumerate(hasil.butir, start=1):
        item = {
            "No": no,
            "Bidang": _asal(b.bidang, b.bidang_asal),
            "Produk": _asal(b.produk, b.produk_asal),
            "Parameter": b.parameter,
            "Metode asli": _asal(b.metode_asli, b.metode_asal),
            "Baris": b.baris_sumber,
        }
        if semua_kolom:
            item.update(
                {
                    "ID": b.scope_id,
                    "Teks parameter asli": _t(b.parameter_asli),
                    "Pecahan": f"{b.urutan_pecah} dari {b.jumlah_pecah}",
                    "Subjudul": _t(b.subjudul),
                    "Keterangan": _t(b.keterangan),
                    "Bukti verifikasi/validasi": _t(b.bukti_validasi),
                    "Jumlah pekerjaan": _t(b.jumlah_pekerjaan),
                    "Rentang ukur (baris parameter)": _t(b.rentang_ukur),
                    "Alat tertaut": "; ".join(nama_alat[i] for i in b.alat_ids),
                }
            )
        baris.append(item)
    return pd.DataFrame(baris)


def tabel_alat(hasil: ReadResult, hanya_review: bool = False) -> pd.DataFrame:
    baris = []
    for a in hasil.alat:
        if hanya_review and a.status != PERLU_REVIEW:
            continue
        baris.append(
            {
                "ID": a.alat_id,
                "Alat": _t(a.nama),
                "Rentang ukur": _t(a.rentang),
                "Ditautkan ke": a.ditautkan_ke,
                "Baris": str(a.baris) if a.baris_akhir == a.baris else f"{a.baris}–{a.baris_akhir}",
                "Status": a.status,
                "Catatan": a.catatan,
            }
        )
    return pd.DataFrame(baris, columns=["ID", "Alat", "Rentang ukur", "Ditautkan ke", "Baris", "Status", "Catatan"])


def tabel_baris(hasil: ReadResult) -> pd.DataFrame:
    baris = []
    for b in hasil.baris:
        label = LABEL_JENIS.get(b.klasifikasi, b.klasifikasi)
        if b.klasifikasi == PARAMETER and b.catatan.startswith("Metode (D) diwarisi"):
            label += " (metode diwarisi)"
        if b.ada_alat and b.klasifikasi in (PARAMETER, SUBJUDUL):
            label += " + alat"
        baris.append(
            {
                "Baris": b.baris,
                "Klasifikasi": label,
                "A: Bidang": _t(b.a),
                "B: Produk": _t(b.b),
                "C: Parameter": _t(b.c),
                "D: Metode": _t(b.d),
                "H: Alat": _t(b.h),
                "I: Rentang": _t(b.i),
                "Catatan": b.catatan,
            }
        )
    return pd.DataFrame(baris)


def tabel_peringatan(hasil: ReadResult, hanya_review: bool = False) -> pd.DataFrame:
    baris = []
    for p in hasil.peringatan:
        if hanya_review and p.tingkat != PERLU_REVIEW:
            continue
        baris.append({"Tingkat": p.tingkat, "Baris": "" if p.baris is None else str(p.baris), "Keterangan": p.pesan})
    return pd.DataFrame(baris, columns=["Tingkat", "Baris", "Keterangan"])


# ------------------------------------------------------------------ Tahap 2: klasifikasi
def tabel_klasifikasi(hasil, klas, status_dipilih=None) -> pd.DataFrame:
    """Hasil klasifikasi per butir. status_dipilih: daftar status yang ditampilkan (None = semua)."""
    butir = {b.scope_id: b for b in hasil.butir}
    baris = []
    for k in klas:
        if status_dipilih is not None and k.status not in status_dipilih:
            continue
        b = butir[k.scope_id]
        baris.append(
            {
                "ID": k.scope_id,
                "Bidang": _t(b.bidang),
                "Produk": _t(b.produk),
                "Parameter": b.parameter,
                "Metode asli": _t(b.metode_asli),
                "Teknik": "; ".join(k.teknik),
                "Status": k.status,
                "Aturan": ", ".join(k.aturan_id),
                "Usulan dari metode": "; ".join(k.usulan_metode),
                "Usulan dari alat": "; ".join(k.usulan_alat),
                "Catatan": k.catatan,
                "Baris": b.baris_sumber,
            }
        )
    return pd.DataFrame(baris)


KOLOM_KELOMPOK = [
    "Metode asli", "Jumlah butir", "Parameter berbeda", "Contoh parameter",
    "Usulan dari metode", "Usulan dari alat", "Konteks parameter (opsional)", "Teknik (pisahkan dengan ;)",
]


def tabel_kelompok(kelompok: list) -> pd.DataFrame:
    baris = [
        {
            "Metode asli": g["metode_asli"],
            "Jumlah butir": g["jumlah_butir"],
            "Parameter berbeda": g["parameter_berbeda"],
            "Contoh parameter": " | ".join(g["contoh_parameter"]),
            "Usulan dari metode": "; ".join(g["usulan_metode"]),
            "Usulan dari alat": "; ".join(g["usulan_alat"]),
            "Konteks parameter (opsional)": "",
            "Teknik (pisahkan dengan ;)": "",
        }
        for g in kelompok
    ]
    return pd.DataFrame(baris, columns=KOLOM_KELOMPOK)
