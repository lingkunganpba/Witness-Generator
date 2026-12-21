"""Tahap 1 - Excel Reader untuk Form A1.

Modul ini TIDAK bergantung pada Streamlit. Masukan: isi file .xlsx (bytes).
Keluaran: ReadResult, data terstruktur yang bisa diperiksa dan disimpan sebagai JSON.

Aturan baca yang disepakati dengan pengguna:
- Hanya worksheet "RL-Lab Uji" yang dibaca (nama dicocokkan tanpa memperhatikan spasi,
  tanda hubung, atau huruf besar/kecil). Worksheet lain diabaikan.
- Baris header dicari otomatis (kolom A memuat "Bidang" dan kolom D memuat "Metode"),
  di baris mana pun pada 200 baris pertama.
- Data berada di antara baris header dan baris penutup: baris di kolom A yang diawali
  "Catatan" (jika ada) atau "Ketentuan :" (wajib ada), mana yang lebih dulu.
- Sel gabungan vertikal pada kolom A, B, D, E, F, G diteruskan ke baris yang dicakupnya.
  Kolom C (parameter) dan H-I (alat) tidak diteruskan.
- Baris parameter  : kolom C terisi DAN kolom D (metode, termasuk dari sel gabungan) terisi.
- Baris subjudul   : kolom C terisi, kolom D tetap kosong (mis. "Penentuan Kadar:").
- Baris alat       : kolom H (nama standar/alat) terisi; kolom I = rentang ukur.
- Bidang dan Produk (kolom A/B) yang kosong diteruskan dari baris di atasnya.
- Parameter yang memuat beberapa analit dipecah per koma (di luar tanda kurung);
  teks asli sel tetap disimpan.
- Alat ditautkan ke parameter hanya jika jelas: (a) blok bernomor 1., 2., ... yang memuat
  tepat satu baris parameter, atau (b) alat berada di dalam blok sel gabungan parameter/metode
  yang hanya memuat satu parameter. Selain itu ditandai "Perlu review".
- Teks asli tidak diubah. Tidak ada klasifikasi teknik di tahap ini.
"""
from __future__ import annotations

import io
import re
import warnings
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

_POLA_NOMOR = re.compile(r"^\s*(\d+)\s*[.)](?:\s+|$)")
_POLA_HURUF = re.compile(r"^\s*([A-Za-z])\s*[.)]\s+")
BATAS_CARI_HEADER = 200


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
    baris_akhir: int  # baris terakhir teks alat (jika teksnya berlanjut ke baris bawahnya)
    nomor: Optional[int]
    nama: str
    rentang: str
    span_akhir: int  # baris terakhir sel gabungan H/I (sama dengan baris_akhir jika tidak digabung)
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
    rentang_ukur: str = ""  # isi kolom I pada baris parameter ini
    metode_asal: str = "asli"  # "asli", "gabungan" (sel gabungan), atau "diwarisi" (dari baris parameter di atasnya)
    alat_ids: list = field(default_factory=list)


@dataclass
class ReadResult:
    nama_sheet: str
    sheet_lain: list
    baris_header: int
    baris_awal: int
    baris_akhir: int
    baris_penutup: int  # baris pertama setelah area data ("Catatan" atau "Ketentuan :")
    teks_penutup: str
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
    """Pecah teks parameter per koma/titik koma di luar tanda kurung.

    Koma yang merupakan penanda posisi dalam nama kimia TIDAK memisahkan, yaitu koma di antara
    angka/tanda aksen dan angka berikutnya tanpa spasi, mis. "2,3-Dichlorobiphenyl" atau
    "2,2',5-Trichlorobiphenyl".
    """
    bagian, saat_ini, kedalaman = [], [], 0
    for idx, ch in enumerate(teks):
        if ch in "([{":
            kedalaman += 1
        elif ch in ")]}":
            kedalaman = max(0, kedalaman - 1)
        posisi_kimia = (
            ch == ","
            and idx > 0 and idx + 1 < len(teks)
            and (teks[idx - 1].isdigit() or teks[idx - 1] in "'\u2032\u2019")
            and teks[idx + 1].isdigit()
        )
        if ch in ",;" and kedalaman == 0 and not posisi_kimia:
            bagian.append("".join(saat_ini))
            saat_ini = []
        else:
            saat_ini.append(ch)
    bagian.append("".join(saat_ini))
    hasil = [_rapikan(p) for p in bagian]
    hasil = [p for p in hasil if p]
    return hasil or [_rapikan(teks)]


def _rentang_baris(awal: int, akhir: int) -> str:
    return f"{awal}" if awal == akhir else f"{awal}–{akhir}"


def _gabung_berurutan(nomor: list) -> list:
    """[26,27,28,30] -> [(26,28),(30,30)]"""
    hasil: list = []
    for n in sorted(nomor):
        if hasil and n == hasil[-1][1] + 1:
            hasil[-1][1] = n
        else:
            hasil.append([n, n])
    return [(a, b) for a, b in hasil]


def _norm_nama_sheet(nama: str) -> str:
    return re.sub(r"[^a-z0-9]", "", nama.lower())


# --------------------------------------------------------------------- pembukaan


def _buka_sheet(data: bytes, nama_sheet: str):
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")  # mis. gambar .wmf yang tidak didukung; tidak relevan
            wb = load_workbook(io.BytesIO(data), data_only=True)
    except Exception as exc:  # file rusak, bukan xlsx, dsb.
        raise ReaderError(
            "File tidak dapat dibaca. Pastikan file berformat .xlsx dan tidak rusak."
        ) from exc
    target = _norm_nama_sheet(nama_sheet)
    cocok = [n for n in wb.sheetnames if _norm_nama_sheet(n) == target]
    if not cocok:
        daftar = ", ".join(f'"{n}"' for n in wb.sheetnames) or "(kosong)"
        raise ReaderError(
            f'Worksheet "{nama_sheet}" tidak ditemukan. Worksheet yang ada di file: {daftar}.'
        )
    if len(cocok) > 1:
        raise ReaderError(
            f'Ada lebih dari satu worksheet yang cocok dengan "{nama_sheet}": '
            + ", ".join(f'"{n}"' for n in cocok) + ". Sisakan satu saja."
        )
    return wb[cocok[0]], [n for n in wb.sheetnames if n != cocok[0]]


def _cari_header(ws) -> int:
    batas = min(ws.max_row, BATAS_CARI_HEADER)
    for r in range(1, batas + 1):
        a = _teks(ws.cell(r, 1).value).lower()
        d = _teks(ws.cell(r, 4).value).lower()
        if "bidang" in a and "metode" in d:
            baris_header = r
            break
    else:
        raise ReaderError(
            "Baris header Form A1 tidak ditemukan pada worksheet ini. Kolom A pada baris header "
            f"harus memuat 'Bidang' dan kolom D memuat 'Metode' (dicari sampai baris {batas})."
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


def _cari_batas(ws, mulai: int):
    """Kembalikan (baris_ketentuan, baris_penutup). Baris penutup = 'Catatan' bila ada
    sebelum 'Ketentuan :', jika tidak sama dengan baris 'Ketentuan :'."""
    catatan = None
    for r in range(mulai, ws.max_row + 1):
        a = _teks(ws.cell(r, 1).value).strip().lower()
        if catatan is None and a.startswith("catatan"):
            catatan = r
        if a.startswith("ketentuan"):
            return r, (catatan if catatan is not None else r)
    raise ReaderError(
        'Baris yang diawali "Ketentuan :" tidak ditemukan di kolom A, sehingga batas '
        "area data tidak dapat ditentukan."
    )


# -------------------------------------------------------------------------- utama


def read_form_a1(data: bytes, nama_sheet: str = NAMA_SHEET, pecah_multi_analit: bool = True) -> ReadResult:
    ws, sheet_lain = _buka_sheet(data, nama_sheet)
    baris_header = _cari_header(ws)
    baris_awal = baris_header + 1
    baris_ketentuan, baris_penutup = _cari_batas(ws, baris_awal)
    baris_akhir = baris_penutup - 1
    if baris_akhir < baris_awal:
        raise ReaderError("Tidak ada baris data di antara header dan baris penutup (\"Ketentuan :\").")
    teks_penutup = _rapikan(_teks(ws.cell(baris_penutup, 1).value))

    peringatan: list = []

    # --- sel gabungan di dalam area data
    gabungan: dict = {}  # (baris, kolom) -> nilai sel kiri-atas (kolom A, B, D, E, F, G)
    span_alat: dict = {}  # (baris_anchor, kolom) -> baris_akhir (kolom H, I)
    baris_gabungan: set = set()  # baris yang tercakup sel gabungan vertikal (kolom A–I)
    blok_cd: list = []  # (baris_awal, baris_akhir) gabungan vertikal pada kolom C atau D
    for rng in ws.merged_cells.ranges:
        if rng.max_row < baris_awal or rng.min_row > baris_akhir:
            continue
        vertikal = rng.max_row > rng.min_row
        for kol in range(max(rng.min_col, 1), min(rng.max_col, KOLOM_UTAMA) + 1):
            nilai_awal = ws.cell(rng.min_row, kol).value  # None untuk kolom non-anchor pada gabungan horizontal
            if kol in (1, 2, 4, 5, 6, 7):
                for br in range(max(rng.min_row, baris_awal), min(rng.max_row, baris_akhir) + 1):
                    gabungan[(br, kol)] = nilai_awal
            if kol in (8, 9) and vertikal:
                span_alat[(rng.min_row, kol)] = rng.max_row
            if vertikal:
                baris_gabungan.update(range(rng.min_row, rng.max_row + 1))
                if kol in (3, 4):
                    blok_cd.append((rng.min_row, min(rng.max_row, baris_akhir)))

    gabungan_dipakai = False

    def nilai(br: int, kol: int):
        """(teks, asal) dengan asal 'asli' / 'gabungan' / ''."""
        sendiri = _teks(ws.cell(br, kol).value)
        if not _kosong(sendiri):
            return sendiri, "asli"
        if kol in (1, 2, 4, 5, 6, 7):
            g = _teks(gabungan.get((br, kol)))
            if not _kosong(g):
                return g, "gabungan"
        return "", ""

    # --- baca baris per baris
    baris_sumber: list = []
    baris_alat_mentah: list = []  # (baris, teks H, teks I)
    butir_list: list = []
    param_info: dict = {}  # baris -> list Butir

    konteks_bidang, konteks_produk = "", ""
    subjudul_tertunda = ""
    no_butir = 0
    metode_terakhir, kepala_metode = "", None  # untuk baris parameter yang kolom D-nya tidak diulang
    kelompok_metode: dict = {}  # baris kepala -> baris terakhir kelompok
    diwarisi: list = []  # (baris, baris_kepala)

    for br in range(baris_awal, baris_akhir + 1):
        sendiri = {kol: _teks(ws.cell(br, kol).value) for kol in range(1, KOLOM_UTAMA + 1)}
        c, h, i = sendiri[3], sendiri[8], sendiri[9]
        d_efektif, asal_d = nilai(br, 4)
        e_ef, _ = nilai(br, 5)
        f_ef, _ = nilai(br, 6)
        g_ef, _ = nilai(br, 7)

        # konteks Bidang/Produk
        teks_a, asal_a = nilai(br, 1)
        if not _kosong(teks_a):
            if _rapikan(teks_a) != _rapikan(konteks_bidang):
                konteks_bidang, konteks_produk = teks_a, ""
                metode_terakhir, kepala_metode = "", None
        teks_b, asal_b = nilai(br, 2)
        if not _kosong(teks_b):
            if _rapikan(teks_b) != _rapikan(konteks_produk):
                metode_terakhir, kepala_metode = "", None
            konteks_produk = teks_b
        bidang_asal = asal_a or "diteruskan"
        produk_asal = asal_b or "diteruskan"

        ada_c = not _kosong(c)
        ada_d = not _kosong(d_efektif)
        ada_d_sendiri = not _kosong(sendiri[4])
        ada_h, ada_i = not _kosong(h), not _kosong(i)
        ada_ab = not _kosong(sendiri[1]) or not _kosong(sendiri[2])  # hanya isi sel itu sendiri
        ada_efg_sendiri = any(not _kosong(sendiri[k]) for k in (5, 6, 7))

        metode_dari = asal_d
        if ada_c and ada_d:
            jenis = PARAMETER
            gabungan_dipakai = gabungan_dipakai or asal_d == "gabungan"
        elif ada_c and not c.strip().endswith(":") and ada_i and metode_terakhir:
            # kolom D tidak diulang (kelompok parameter dengan metode yang sama): metode diwarisi
            jenis = PARAMETER
            d_efektif, metode_dari = metode_terakhir, "diwarisi"
        elif ada_c:
            jenis = SUBJUDUL
        elif ada_d_sendiri:
            jenis = TIDAK_DIKENALI
        elif ada_h:
            jenis = ALAT
        elif ada_i:
            jenis = TIDAK_DIKENALI
        elif ada_ab:
            jenis = JUDUL
        elif ada_efg_sendiri:
            jenis = TIDAK_DIKENALI
        else:
            jenis = KOSONG

        catatan = ""
        if jenis == KOSONG and br in baris_gabungan:
            catatan = "Bagian dari sel gabungan"
        if jenis == PARAMETER and metode_dari == "diwarisi":
            catatan = f"Metode (D) diwarisi dari baris {kepala_metode}"

        if jenis not in (PARAMETER, KOSONG) and ada_efg_sendiri:
            isi = "; ".join(
                f"{get_column_letter(k)}='{_rapikan(sendiri[k])}'" for k in (5, 6, 7) if not _kosong(sendiri[k])
            )
            peringatan.append(
                Peringatan(
                    PERLU_REVIEW, br,
                    f"Kolom E–G terisi ({isi}) pada baris yang bukan baris parameter; "
                    "nilai ini tidak dipakai. Periksa apakah milik parameter di dekatnya.",
                )
            )
        if jenis == TIDAK_DIKENALI and ada_d_sendiri:
            peringatan.append(
                Peringatan(PERLU_REVIEW, br, "Baris tidak dikenali: kolom D (metode) terisi tetapi kolom C (parameter) kosong.")
            )
        elif jenis == TIDAK_DIKENALI and ada_i:
            peringatan.append(
                Peringatan(PERLU_REVIEW, br, "Kolom I (rentang ukur) terisi tanpa kolom H (nama standar/alat) dan bukan baris parameter; nilai ini tidak dipakai.")
            )

        baris_sumber.append(
            BarisSumber(
                baris=br, klasifikasi=jenis, ada_alat=ada_h,
                a=sendiri[1], b=sendiri[2], c=c, d=sendiri[4], e=sendiri[5], f=sendiri[6],
                g=sendiri[7], h=h, i=i, catatan=catatan,
            )
        )

        if ada_h:
            baris_alat_mentah.append((br, h, i))

        if jenis == SUBJUDUL:
            subjudul_tertunda = c.strip()
            metode_terakhir, kepala_metode = "", None
            continue
        if jenis != PARAMETER:
            continue

        # parameter -> butir (dipecah per analit)
        if _kosong(konteks_bidang) or _kosong(konteks_produk):
            peringatan.append(
                Peringatan(PERLU_REVIEW, br, "Bidang atau Produk belum ada nilainya untuk parameter ini (tidak ada nilai di baris atasnya).")
            )
        analit = pecah_analit(c) if pecah_multi_analit else [_rapikan(c)]
        if len(analit) > 1:
            peringatan.append(
                Peringatan(
                    INFO, br,
                    f"Parameter dipecah menjadi {len(analit)} butir: " + ", ".join(analit) + ". Teks asli sel tetap disimpan.",
                )
            )
        daftar = []
        for urut, nama in enumerate(analit, start=1):
            no_butir += 1
            daftar.append(
                Butir(
                    scope_id=f"S{no_butir:03d}", baris_sumber=br,
                    bidang=konteks_bidang, bidang_asal=bidang_asal,
                    produk=konteks_produk, produk_asal=produk_asal,
                    parameter=nama, parameter_asli=c,
                    urutan_pecah=urut, jumlah_pecah=len(analit),
                    subjudul=subjudul_tertunda, metode_asli=d_efektif,
                    keterangan=e_ef, bukti_validasi=f_ef, jumlah_pekerjaan=g_ef,
                    rentang_ukur=i, metode_asal=metode_dari or "asli",
                )
            )
        if metode_dari == "diwarisi":
            diwarisi.append((br, kepala_metode))
            kelompok_metode[kepala_metode] = br
        else:
            metode_terakhir, kepala_metode = d_efektif, br
            kelompok_metode[br] = br
        butir_list.extend(daftar)
        param_info[br] = daftar
        subjudul_tertunda = ""

    alat_list = _susun_alat(baris_alat_mentah, span_alat, set(param_info))
    for kepala, terakhir in kelompok_metode.items():
        if terakhir > kepala:
            blok_cd.append((kepala, terakhir))

    # blok baris tiap parameter (diperluas oleh sel gabungan vertikal di kolom C/D)
    blok_param = {}
    for p in param_info:
        awal = akhir = p
        for s, e in blok_cd:
            if s <= p <= e:
                awal, akhir = min(awal, s), max(akhir, e)
        blok_param[p] = (awal, akhir)

    _tautkan_alat(alat_list, param_info, blok_param, butir_list, peringatan)

    kel: dict = {}
    for br_w, kepala in diwarisi:
        kel.setdefault(kepala, []).append(br_w)
    for kepala, daftar_baris in kel.items():
        peringatan.append(
            Peringatan(
                INFO, daftar_baris[0],
                f"Baris {', '.join(str(b) for b in daftar_baris)}: kolom D (metode) kosong, sehingga metode diwarisi dari "
                f"baris {kepala} (parameter di atasnya dalam kelompok yang sama). Kolom E–G tidak diwarisi.",
            )
        )

    if gabungan_dipakai:
        peringatan.append(
            Peringatan(
                INFO, None,
                "Ada sel gabungan vertikal pada kolom metode (D): nilainya diteruskan ke baris yang dicakupnya. "
                "Hal yang sama berlaku untuk kolom A, B, E, F, G. Kolom C (parameter) dan H–I (alat) tidak diteruskan.",
            )
        )

    # --- baris kosong di dalam area data (di luar sel gabungan)
    kosong_murni = [b.baris for b in baris_sumber if b.klasifikasi == KOSONG and not b.catatan]
    for awal, akhir in _gabung_berurutan(kosong_murni):
        peringatan.append(Peringatan(INFO, awal, f"Baris {_rentang_baris(awal, akhir)} kosong dan diabaikan."))

    # --- kolom di luar A–I di dalam area data
    luar = set()
    for br in range(baris_awal, baris_akhir + 1):
        for kol in range(KOLOM_UTAMA + 1, ws.max_column + 1):
            if not _kosong(_teks(ws.cell(br, kol).value)):
                luar.add(kol)
    if luar:
        nama = []
        for kol in sorted(luar):
            judul = _rapikan(_teks(ws.cell(baris_header, kol).value))
            nama.append(f"{get_column_letter(kol)} ({judul[:45]})" if judul else get_column_letter(kol))
        peringatan.append(
            Peringatan(
                INFO, None,
                "Kolom di luar A–I berisi data dan tidak dibaca (bukan bagian dari kolom utama ruang lingkup): "
                + "; ".join(nama) + ".",
            )
        )

    # --- isi di bawah area data (catatan, "Ketentuan :", pengesahan, sel nyasar)
    _laporkan_sisa(ws, baris_penutup, teks_penutup, peringatan)

    urutan = {PERLU_REVIEW: 0, INFO: 1}
    peringatan.sort(key=lambda p: (urutan.get(p.tingkat, 9), p.baris if p.baris is not None else 10**9))

    return ReadResult(
        nama_sheet=ws.title, sheet_lain=sheet_lain,
        baris_header=baris_header, baris_awal=baris_awal, baris_akhir=baris_akhir,
        baris_penutup=baris_penutup, teks_penutup=teks_penutup, baris_ketentuan=baris_ketentuan,
        baris=baris_sumber, butir=butir_list, alat=alat_list, peringatan=peringatan,
    )


def _susun_alat(mentah: list, span_alat: dict, baris_parameter: set) -> list:
    """Bentuk daftar Alat. Baris lanjutan tanpa penanda (mis. 'suhu 1030C - 1050C;') yang
    menyambung item berpenanda huruf ('a. oven ...') digabung ke item tersebut."""
    item: list = []
    for br, h, i in mentah:
        angka, huruf = _POLA_NOMOR.match(h), _POLA_HURUF.match(h)
        if (
            item and item[-1]["huruf"] and not angka and not huruf
            and br == item[-1]["akhir"] + 1 and br not in baris_parameter
        ):
            item[-1]["teks"].append(h)
            item[-1]["akhir"] = br
            if not _kosong(i):
                item[-1]["rentang"] = (item[-1]["rentang"] + "\n" + i) if item[-1]["rentang"] else i
            continue
        item.append(
            {"awal": br, "akhir": br, "teks": [h], "rentang": i,
             "nomor": int(angka.group(1)) if angka else None, "huruf": bool(huruf)}
        )
    hasil = []
    for n, it in enumerate(item, start=1):
        span = max(span_alat.get((it["awal"], 8), it["akhir"]), span_alat.get((it["awal"], 9), it["akhir"]), it["akhir"])
        hasil.append(
            Alat(
                alat_id=f"A{n:02d}", baris=it["awal"], baris_akhir=it["akhir"], nomor=it["nomor"],
                nama="\n".join(it["teks"]), rentang=it["rentang"], span_akhir=span,
            )
        )
    return hasil


def _tautkan_alat(alat_list, param_info, blok_param, butir_list, peringatan) -> None:
    """Tautkan alat ke parameter hanya jika jelas:
    (a) blok bernomor berurutan (1., 2., ...) yang memuat tepat satu baris parameter; atau
    (b) alat tidak bernomor yang berada di blok sel gabungan (kolom C/D) milik tepat satu parameter.
    Selain itu ditandai Perlu review dan tidak ditautkan."""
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

    def desk(baris: int) -> str:
        return f"{_rapikan(param_info[baris][0].parameter_asli)} (baris {baris})"

    butir_per_baris = {}
    for b in butir_list:
        butir_per_baris.setdefault(b.baris_sumber, []).append(b)

    def tautkan(a: Alat, p: int) -> None:
        a.status, a.baris_parameter, a.ditautkan_ke, a.catatan = JELAS, p, desk(p), ""
        for b in butir_per_baris.get(p, []):
            b.alat_ids.append(a.alat_id)

    def review(a: Alat, alasan: str, kandidat: list) -> None:
        a.status = PERLU_REVIEW
        a.catatan = alasan[0].upper() + alasan[1:] + "; tidak ditautkan otomatis."
        if kandidat:
            a.catatan += " Kandidat: " + ", ".join(desk(p) for p in kandidat) + "."
        peringatan.append(Peringatan(PERLU_REVIEW, a.baris, f"Alat \"{_rapikan(a.nama)}\": {a.catatan}"))

    for run in runs:
        awal, akhir = run[0].baris, run[-1].baris_akhir
        if run[0].nomor == 1:
            dalam = [p for p in param_info if awal <= p <= akhir]
            if len(dalam) == 1:
                for a in run:
                    tautkan(a, dalam[0])
                continue
            alasan = (
                "blok bernomor tidak memuat baris parameter" if not dalam
                else "blok bernomor memuat lebih dari satu baris parameter"
            )
            for a in run:
                review(a, alasan, dalam if dalam else [])
            continue

        for a in run:  # alat tanpa nomor 1., 2., ... (tidak bernomor, berhuruf, atau nomor tidak berurutan)
            kandidat_blok = [p for p, (s, e) in blok_param.items() if s <= a.baris <= e]
            if len(kandidat_blok) == 1:
                tautkan(a, kandidat_blok[0])
                continue
            if len(kandidat_blok) > 1:
                review(a, "alat berada di blok sel gabungan yang memuat lebih dari satu parameter", kandidat_blok)
                continue
            kandidat_span = [p for p in param_info if a.span_akhir > a.baris and a.baris <= p <= a.span_akhir]
            alasan = "baris alat tidak bernomor" if a.nomor is None else "penomoran alat tidak berurutan"
            review(a, alasan, kandidat_span)


def _laporkan_sisa(ws, baris_penutup: int, teks_penutup: str, peringatan: list) -> None:
    baris_terisi = []
    for r in range(baris_penutup, ws.max_row + 1):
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
        if awal == baris_penutup:
            peringatan.append(
                Peringatan(
                    INFO, awal,
                    f"Baris {_rentang_baris(awal, akhir)} (mulai dari baris \"{teks_penutup}\") dikenali sebagai "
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
                    f"Baris {_rentang_baris(awal, akhir)}: {jumlah} sel terisi di luar area data{contoh}; diabaikan.",
                )
            )
