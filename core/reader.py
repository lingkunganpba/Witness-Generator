"""Tahap 1 - Excel Reader untuk Form A1.

Modul ini TIDAK bergantung pada Streamlit. Masukan: isi file .xlsx (bytes).
Keluaran: ReadResult, data terstruktur yang bisa diperiksa dan disimpan sebagai JSON.

Aturan baca yang disepakati dengan pengguna:
- Data berada di antara baris header dan baris yang diawali "Ketentuan :".
- Baris parameter  : kolom C (parameter) DAN kolom D (metode) terisi.
- Baris subjudul   : kolom C terisi, kolom D kosong (mis. "Penentuan Kadar:").
- Baris alat       : kolom H/I terisi (nama standar/alat dan rentang ukur).
- Bidang dan Produk (kolom A/B) hanya diisi di baris pertama; nilainya diteruskan
  ke baris di bawahnya sampai ada nilai baru.
- Parameter yang memuat beberapa analit dipecah per koma (di luar tanda kurung);
  teks asli sel tetap disimpan.
- Alat ditautkan ke parameter hanya jika jelas (blok bernomor 1., 2., ... yang
  memuat tepat satu baris parameter). Selain itu ditandai "Perlu review".
- Teks asli tidak diubah. Tidak ada klasifikasi teknik di tahap ini.
"""
from __future__ import annotations

import io
import re
from dataclasses import asdict, dataclass, field
from typing import Optional

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

NAMA_SHEET = "RL-Lab Uji"
KOLOM_UTAMA = 9  # kolom A sampai I
JARAK_KELOMPOK = 10  # baris kosong maksimal dalam satu kelompok isi di bawah area data

# Kata kunci header per kolom (A=1 ... I=9)
KATA_KUNCI_HEADER = {
    1: ("bidang",),
    2: ("bahan", "produk"),
    3: ("jenis", "sifat"),
    4: ("metode",),
    5: ("keterangan",),
    6: ("bukti",),
    7: ("jumlah",),
    8: ("standar", "alat"),
    9: ("rentang",),
}
NAMA_KOLOM = {
    1: "A (Bidang Pengujian)",
    2: "B (Bahan atau Produk)",
    3: "C (Jenis Pengujian/Parameter)",
    4: "D (Metode Pengujian)",
    5: "E (Keterangan)",
    6: "F (Bukti Verifikasi/Validasi)",
    7: "G (Jumlah Pekerjaan)",
    8: "H (Standar/Alat Ukur)",
    9: "I (Rentang Ukur)",
}

PARAMETER = "parameter"
SUBJUDUL = "subjudul"
ALAT = "alat"
KOSONG = "kosong"
JUDUL = "judul"
TIDAK_DIKENALI = "tidak_dikenali"

JELAS = "Jelas"
PERLU_REVIEW = "Perlu review"
INFO = "Info"

_POLA_NOMOR = re.compile(r"^\s*(\d+)\s*[.)]\s*")


class ReaderError(Exception):
    """Kesalahan yang pesannya aman ditampilkan langsung kepada pengguna."""


# --------------------------------------------------------------------------- data


@dataclass
class Peringatan:
    tingkat: str  # "Perlu review" atau "Info"
    baris: Optional[int]
    pesan: str


@dataclass
class BarisSumber:
    """Satu baris di Form A1 apa adanya (teks asli) beserta klasifikasinya."""

    baris: int
    klasifikasi: str
    ada_alat: bool
    a: str
    b: str
    c: str
    d: str
    e: str
    f: str
    g: str
    h: str
    i: str
    catatan: str = ""


@dataclass
class Alat:
    alat_id: str
    baris: int
    nomor: Optional[int]
    nama: str
    rentang: str
    span_akhir: int  # baris terakhir jika selnya digabung (sama dengan baris jika tidak)
    status: str = PERLU_REVIEW
    baris_parameter: Optional[int] = None
    ditautkan_ke: str = ""
    catatan: str = ""


@dataclass
class Butir:
    """Satu butir ruang lingkup (satu analit/parameter hasil pemecahan)."""

    scope_id: str
    baris_sumber: int
    bidang: str
    bidang_asal: str  # "asli", "gabungan", atau "diteruskan"
    produk: str
    produk_asal: str
    parameter: str
    parameter_asli: str
    urutan_pecah: int
    jumlah_pecah: int
    subjudul: str
    metode_asli: str
    keterangan: str
    bukti_validasi: str
    jumlah_pekerjaan: str
    alat_ids: list = field(default_factory=list)


@dataclass
class ReadResult:
    nama_sheet: str
    baris_header: int
    baris_awal: int
    baris_akhir: int
    baris_ketentuan: int
    baris: list
    butir: list
    alat: list
    peringatan: list

    def ringkasan(self) -> dict:
        jelas = sum(1 for a in self.alat if a.status == JELAS)
        return {
            "parameter_sumber": sum(1 for b in self.baris if b.klasifikasi == PARAMETER),
            "butir": len(self.butir),
            "alat": len(self.alat),
            "alat_jelas": jelas,
            "alat_review": len(self.alat) - jelas,
            "peringatan": len(self.peringatan),
            "peringatan_review": sum(1 for p in self.peringatan if p.tingkat == PERLU_REVIEW),
        }

    def to_dict(self) -> dict:
        return asdict(self)


# ------------------------------------------------------------------------ pembantu


def _teks(nilai) -> str:
    if nilai is None:
        return ""
    if isinstance(nilai, str):
        return nilai
    if isinstance(nilai, float) and nilai.is_integer():
        return str(int(nilai))
    return str(nilai)


def _kosong(teks: str) -> bool:
    return teks.strip() == ""


def _rapikan(teks: str) -> str:
    """Salinan rapi untuk tampilan/pencocokan: spasi ganda dan baris baru jadi satu spasi."""
    return re.sub(r"\s+", " ", teks).strip()


def pecah_analit(teks: str) -> list:
    """Pecah teks parameter per koma/titik koma di luar tanda kurung."""
    bagian, saat_ini, kedalaman = [], [], 0
    for ch in teks:
        if ch in "([{":
            kedalaman += 1
        elif ch in ")]}":
            kedalaman = max(0, kedalaman - 1)
        if ch in ",;" and kedalaman == 0:
            bagian.append("".join(saat_ini))
            saat_ini = []
        else:
            saat_ini.append(ch)
    bagian.append("".join(saat_ini))
    hasil = [_rapikan(p) for p in bagian]
    hasil = [p for p in hasil if p]
    return hasil or [_rapikan(teks)]


def _rentang_baris(daftar: list) -> str:
    daftar = sorted(daftar)
    return f"{daftar[0]}" if daftar[0] == daftar[-1] else f"{daftar[0]}–{daftar[-1]}"


def _gabung_berurutan(nomor: list) -> list:
    """[26,27,28,30] -> [(26,28),(30,30)]"""
    nomor = sorted(nomor)
    hasil = []
    for n in nomor:
        if hasil and n == hasil[-1][1] + 1:
            hasil[-1][1] = n
        else:
            hasil.append([n, n])
    return [(a, b) for a, b in hasil]


# --------------------------------------------------------------------- pembukaan


def _buka_sheet(data: bytes, nama_sheet: str):
    try:
        wb = load_workbook(io.BytesIO(data), data_only=True)
    except Exception as exc:  # file rusak, bukan xlsx, dsb.
        raise ReaderError(
            "File tidak dapat dibaca. Pastikan file berformat .xlsx dan tidak rusak."
        ) from exc
    if nama_sheet not in wb.sheetnames:
        daftar = ", ".join(f'"{n}"' for n in wb.sheetnames) or "(kosong)"
        raise ReaderError(
            f'Worksheet "{nama_sheet}" tidak ditemukan. Worksheet yang ada di file: {daftar}.'
        )
    return wb[nama_sheet]


def _cari_header(ws) -> int:
    batas = min(ws.max_row, 15)
    for r in range(1, batas + 1):
        a = _teks(ws.cell(r, 1).value).lower()
        d = _teks(ws.cell(r, 4).value).lower()
        if "bidang" in a and "metode" in d:
            baris_header = r
            break
    else:
        raise ReaderError(
            "Baris header Form A1 tidak ditemukan (kolom A harus memuat 'Bidang' dan "
            "kolom D memuat 'Metode') pada 15 baris pertama."
        )
    hilang = []
    for kol, kunci in KATA_KUNCI_HEADER.items():
        isi = _teks(ws.cell(baris_header, kol).value).lower()
        if not any(k in isi for k in kunci):
            hilang.append(NAMA_KOLOM[kol])
    if hilang:
        raise ReaderError(
            "Struktur kolom Form A1 tidak sesuai. Kolom berikut tidak dikenali pada baris "
            f"header (baris {baris_header}): " + "; ".join(hilang) + "."
        )
    return baris_header


def _cari_ketentuan(ws, mulai: int) -> int:
    for r in range(mulai, ws.max_row + 1):
        if _teks(ws.cell(r, 1).value).strip().lower().startswith("ketentuan"):
            return r
    raise ReaderError(
        'Baris yang diawali "Ketentuan :" tidak ditemukan di kolom A, sehingga batas '
        "area data tidak dapat ditentukan."
    )


# -------------------------------------------------------------------------- utama


def read_form_a1(data: bytes, nama_sheet: str = NAMA_SHEET) -> ReadResult:
    ws = _buka_sheet(data, nama_sheet)
    baris_header = _cari_header(ws)
    baris_awal = baris_header + 1
    baris_ketentuan = _cari_ketentuan(ws, baris_awal)
    baris_akhir = baris_ketentuan - 1
    if baris_akhir < baris_awal:
        raise ReaderError('Tidak ada baris data di antara header dan baris "Ketentuan :".')

    peringatan: list = []

    # --- sel gabungan di dalam area data
    gabungan_ab: dict = {}  # (baris, kolom) -> nilai sel kiri-atas
    span_alat: dict = {}  # (baris_anchor, kolom) -> baris_akhir
    baris_gabungan_alat: set = set()
    for rng in ws.merged_cells.ranges:
        if rng.max_row < baris_awal or rng.min_row > baris_akhir:
            continue
        for kol in range(rng.min_col, rng.max_col + 1):
            nilai = ws.cell(rng.min_row, kol).value
            if kol in (1, 2):
                for br in range(max(rng.min_row, baris_awal), min(rng.max_row, baris_akhir) + 1):
                    gabungan_ab[(br, kol)] = nilai
            elif kol in (8, 9):
                span_alat[(rng.min_row, kol)] = rng.max_row
                baris_gabungan_alat.update(range(rng.min_row, rng.max_row + 1))
            elif 3 <= kol <= 7 and not _kosong(_teks(nilai)):
                if rng.max_row > rng.min_row or rng.max_col > rng.min_col:
                    peringatan.append(
                        Peringatan(
                            PERLU_REVIEW,
                            rng.min_row,
                            f"Sel gabungan {rng.coord} di kolom C–G (parameter/metode). "
                            "Hanya sel kiri-atas yang berisi nilai; periksa hasil bacaannya.",
                        )
                    )
                break

    def nilai_ab(br: int, kol: int):
        sendiri = _teks(ws.cell(br, kol).value)
        if not _kosong(sendiri):
            return sendiri, "asli"
        g = _teks(gabungan_ab.get((br, kol)))
        if not _kosong(g):
            return g, "gabungan"
        return "", ""

    # --- baca baris per baris
    baris_sumber: list = []
    alat_list: list = []
    butir_list: list = []
    param_info: dict = {}  # baris -> list Butir

    konteks_bidang, konteks_produk = "", ""
    subjudul_tertunda = ""
    no_butir, no_alat = 0, 0

    for br in range(baris_awal, baris_akhir + 1):
        sel = {kol: _teks(ws.cell(br, kol).value) for kol in range(1, KOLOM_UTAMA + 1)}
        c, d, h, i = sel[3], sel[4], sel[8], sel[9]

        # konteks Bidang/Produk
        teks_a, asal_a = nilai_ab(br, 1)
        if not _kosong(teks_a):
            if _rapikan(teks_a) != _rapikan(konteks_bidang):
                konteks_bidang, konteks_produk = teks_a, ""
        teks_b, asal_b = nilai_ab(br, 2)
        if not _kosong(teks_b):
            konteks_produk = teks_b
        bidang_asal = asal_a or "diteruskan"
        produk_asal = asal_b or "diteruskan"

        ada_c, ada_d = not _kosong(c), not _kosong(d)
        ada_alat = not _kosong(h) or not _kosong(i)
        ada_ab = not _kosong(teks_a) or not _kosong(teks_b)
        ada_efg = any(not _kosong(sel[k]) for k in (5, 6, 7))

        if ada_c and ada_d:
            jenis = PARAMETER
        elif ada_c:
            jenis = SUBJUDUL
        elif ada_d:
            jenis = TIDAK_DIKENALI
        elif ada_alat:
            jenis = ALAT
        elif ada_ab:
            jenis = JUDUL
        elif ada_efg:
            jenis = TIDAK_DIKENALI
        else:
            jenis = KOSONG

        catatan = ""
        if jenis == KOSONG and br in baris_gabungan_alat:
            catatan = "Bagian dari sel gabungan alat (kolom H–I)"

        # kolom E–G pada baris yang bukan baris parameter
        if jenis not in (PARAMETER, KOSONG) and ada_efg:
            isi = "; ".join(
                f"{get_column_letter(k)}='{_rapikan(sel[k])}'" for k in (5, 6, 7) if not _kosong(sel[k])
            )
            peringatan.append(
                Peringatan(
                    PERLU_REVIEW,
                    br,
                    f"Kolom E–G terisi ({isi}) pada baris yang bukan baris parameter; "
                    "nilai ini tidak dipakai. Periksa apakah milik parameter di dekatnya.",
                )
            )
        if jenis == TIDAK_DIKENALI and not ada_efg:
            peringatan.append(
                Peringatan(
                    PERLU_REVIEW,
                    br,
                    "Baris tidak dikenali: kolom D (metode) terisi tetapi kolom C (parameter) kosong.",
                )
            )

        baris_sumber.append(
            BarisSumber(
                baris=br, klasifikasi=jenis, ada_alat=ada_alat,
                a=sel[1], b=sel[2], c=c, d=d, e=sel[5], f=sel[6], g=sel[7], h=h, i=i,
                catatan=catatan,
            )
        )

        # alat
        if ada_alat:
            no_alat += 1
            m = _POLA_NOMOR.match(h)
            alat_list.append(
                Alat(
                    alat_id=f"A{no_alat:02d}",
                    baris=br,
                    nomor=int(m.group(1)) if m else None,
                    nama=h,
                    rentang=i,
                    span_akhir=max(span_alat.get((br, 8), br), span_alat.get((br, 9), br)),
                )
            )

        if jenis == SUBJUDUL:
            subjudul_tertunda = c.strip()
            continue
        if jenis != PARAMETER:
            continue

        # parameter -> butir (dipecah per analit)
        if _kosong(konteks_bidang) or _kosong(konteks_produk):
            peringatan.append(
                Peringatan(
                    PERLU_REVIEW,
                    br,
                    "Bidang atau Produk belum ada nilainya untuk parameter ini "
                    "(tidak ada nilai di baris atasnya).",
                )
            )
        analit = pecah_analit(c)
        if len(analit) > 1:
            peringatan.append(
                Peringatan(
                    INFO,
                    br,
                    f"Parameter dipecah menjadi {len(analit)} butir: " + ", ".join(analit) + ". "
                    "Teks asli sel tetap disimpan.",
                )
            )
        daftar = []
        for urut, nama in enumerate(analit, start=1):
            no_butir += 1
            daftar.append(
                Butir(
                    scope_id=f"S{no_butir:03d}",
                    baris_sumber=br,
                    bidang=konteks_bidang,
                    bidang_asal=bidang_asal,
                    produk=konteks_produk,
                    produk_asal=produk_asal,
                    parameter=nama,
                    parameter_asli=c,
                    urutan_pecah=urut,
                    jumlah_pecah=len(analit),
                    subjudul=subjudul_tertunda,
                    metode_asli=d,
                    keterangan=sel[5],
                    bukti_validasi=sel[6],
                    jumlah_pekerjaan=sel[7],
                )
            )
        butir_list.extend(daftar)
        param_info[br] = daftar
        subjudul_tertunda = ""

    # --- tautkan alat ke parameter (hanya yang jelas)
    _tautkan_alat(alat_list, param_info, butir_list, peringatan)

    # --- baris kosong di dalam area data (di luar sel gabungan alat)
    kosong_murni = [b.baris for b in baris_sumber if b.klasifikasi == KOSONG and not b.catatan]
    for awal, akhir in _gabung_berurutan(kosong_murni):
        peringatan.append(
            Peringatan(INFO, awal, f"Baris {_rentang_baris([awal, akhir])} kosong dan diabaikan.")
        )

    # --- kolom di luar A–I di dalam area data
    luar = set()
    for br in range(baris_header, baris_akhir + 1):
        for kol in range(KOLOM_UTAMA + 1, ws.max_column + 1):
            if not _kosong(_teks(ws.cell(br, kol).value)):
                luar.add(get_column_letter(kol))
    if luar:
        peringatan.append(
            Peringatan(
                INFO, None,
                "Kolom di luar A–I berisi data (" + ", ".join(sorted(luar)) + ") dan tidak dibaca.",
            )
        )

    # --- isi di bawah "Ketentuan :" (catatan, pengesahan, sel nyasar)
    _laporkan_sisa(ws, baris_ketentuan, peringatan)

    urutan = {PERLU_REVIEW: 0, INFO: 1}
    peringatan.sort(key=lambda p: (urutan.get(p.tingkat, 9), p.baris if p.baris is not None else 10**9))

    return ReadResult(
        nama_sheet=nama_sheet,
        baris_header=baris_header,
        baris_awal=baris_awal,
        baris_akhir=baris_akhir,
        baris_ketentuan=baris_ketentuan,
        baris=baris_sumber,
        butir=butir_list,
        alat=alat_list,
        peringatan=peringatan,
    )


def _tautkan_alat(alat_list, param_info, butir_list, peringatan) -> None:
    """Bagi alat menjadi blok bernomor berurutan (1., 2., ...) lalu tautkan blok yang
    memuat tepat satu baris parameter. Sisanya ditandai Perlu review."""
    runs: list = []
    sekarang = None
    for a in alat_list:
        if a.nomor is None:
            runs.append([a])
            sekarang = None
        elif a.nomor == 1:
            sekarang = [a]
            runs.append(sekarang)
        elif sekarang is not None and a.nomor == sekarang[-1].nomor + 1:
            sekarang.append(a)
        else:
            runs.append([a])
            sekarang = None

    def nama_param(baris: int) -> str:
        return _rapikan(param_info[baris][0].parameter_asli)

    butir_menurut_id = {}
    for b in butir_list:
        butir_menurut_id.setdefault(b.baris_sumber, []).append(b)

    for run in runs:
        awal, akhir = run[0].baris, run[-1].baris
        bernomor_dari_satu = run[0].nomor == 1
        if bernomor_dari_satu:
            dalam = [p for p in param_info if awal <= p <= akhir]
            if len(dalam) == 1:
                p = dalam[0]
                for a in run:
                    a.status = JELAS
                    a.baris_parameter = p
                    a.ditautkan_ke = f"{nama_param(p)} (baris {p})"
                    a.catatan = ""
                    for b in butir_menurut_id.get(p, []):
                        b.alat_ids.append(a.alat_id)
                continue
            alasan = (
                "blok bernomor tidak memuat baris parameter"
                if not dalam
                else "blok bernomor memuat lebih dari satu baris parameter"
            )
        else:
            a0 = run[0]
            alasan = "baris alat tidak bernomor" if a0.nomor is None else "penomoran alat tidak berurutan"

        for a in run:
            kandidat = [p for p in param_info if a.baris <= p <= a.span_akhir] if a.span_akhir > a.baris else []
            a.status = PERLU_REVIEW
            a.catatan = alasan[0].upper() + alasan[1:] + "; tidak ditautkan otomatis."
            if kandidat:
                a.catatan += " Kandidat: " + ", ".join(f"{nama_param(p)} (baris {p})" for p in kandidat) + "."
            peringatan.append(
                Peringatan(PERLU_REVIEW, a.baris, f"Alat \"{_rapikan(a.nama)}\": {a.catatan}")
            )


def _laporkan_sisa(ws, baris_ketentuan: int, peringatan: list) -> None:
    baris_terisi = []
    for r in range(baris_ketentuan, ws.max_row + 1):
        n = sum(1 for k in range(1, ws.max_column + 1) if not _kosong(_teks(ws.cell(r, k).value)))
        if n:
            baris_terisi.append((r, n))
    if not baris_terisi:
        return
    kelompok: list = []
    for r, n in baris_terisi:
        if kelompok and r - kelompok[-1][1] <= JARAK_KELOMPOK:
            kelompok[-1][1] = r
            kelompok[-1][2] += n
        else:
            kelompok.append([r, r, n])
    for awal, akhir, jumlah in kelompok[:10]:
        if awal == baris_ketentuan:
            peringatan.append(
                Peringatan(
                    INFO, awal,
                    f"Baris {_rentang_baris([awal, akhir])} (mulai dari baris \"Ketentuan :\") dikenali sebagai "
                    f"catatan/pengesahan dan diabaikan ({jumlah} sel terisi).",
                )
            )
        else:
            contoh = ""
            for k in range(1, ws.max_column + 1):
                v = _rapikan(_teks(ws.cell(awal, k).value))
                if v:
                    contoh = f" (isi: '{v[:20]}')"
                    break
            peringatan.append(
                Peringatan(
                    INFO, awal,
                    f"Baris {_rentang_baris([awal, akhir])}: {jumlah} sel terisi di luar area data{contoh}; diabaikan.",
                )
            )
