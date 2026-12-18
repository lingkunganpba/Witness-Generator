"""Uji otomatis Tahap 1. Dijalankan oleh pengembang (bukan oleh pengguna).
Letakkan file contoh di salah satu lokasi yang dicari di bawah, atau set FORM_A1_CONTOH."""
import io
import os

import pytest
from openpyxl import Workbook, load_workbook

from core.reader import ReaderError, pecah_analit, read_form_a1
from core.tampilan import tabel_alat, tabel_baris, tabel_butir, tabel_peringatan

LOKASI = [os.environ.get("FORM_A1_CONTOH", ""), "contoh/form_A1.xlsx", "/mnt/project/form_A1.xlsx"]
CONTOH = next((p for p in LOKASI if p and os.path.exists(p)), None)
butuh_contoh = pytest.mark.skipif(CONTOH is None, reason="file contoh Form A1 tidak ada")


@pytest.fixture(scope="module")
def hasil():
    with open(CONTOH, "rb") as f:
        return read_form_a1(f.read())


@butuh_contoh
def test_area_data(hasil):
    assert (hasil.baris_header, hasil.baris_awal, hasil.baris_akhir, hasil.baris_ketentuan) == (1, 2, 32, 33)


@butuh_contoh
def test_klasifikasi_baris(hasil):
    jenis = {b.baris: b.klasifikasi for b in hasil.baris}
    assert [r for r, j in jenis.items() if j == "parameter"] == [2, 6, 10, 14, 19, 24]
    assert [r for r, j in jenis.items() if j == "subjudul"] == [5]
    assert jenis[13] == "alat"


@butuh_contoh
def test_butir_dan_forward_fill(hasil):
    assert len(hasil.butir) == 13
    assert {(b.bidang, b.produk) for b in hasil.butir} == {("Fisika/Kimia", "Nikel")}
    assert hasil.butir[0].bidang_asal == "asli" and hasil.butir[0].produk_asal == "asli"
    assert all(b.bidang_asal == "diteruskan" for b in hasil.butir[1:])
    xrf = [b for b in hasil.butir if b.baris_sumber == 6]
    assert [b.parameter for b in xrf] == ["Ni", "Co", "Fe", "CaO", "MgO", "SiO2", "Al2O3", "Cr2O3"]
    assert len({b.parameter_asli for b in xrf}) == 1 and "\n" in xrf[0].parameter_asli  # teks asli utuh
    assert xrf[0].metode_asli.startswith("IKL-7.2.1.1")
    assert xrf[0].subjudul == "Penentuan Kadar:"
    assert [b.parameter for b in hasil.butir if b.baris_sumber != 6] == [
        "Moisture Content (kadar Air)", "Lost on Ignition", "Sampling Mineral",
        "Preparasi Mineral", "Transportable Moisture Limit (TML)",
    ]


@butuh_contoh
def test_alat(hasil):
    assert len(hasil.alat) == 22
    review = [a for a in hasil.alat if a.status != "Jelas"]
    assert [(a.baris, a.nama.strip()) for a in review] == [(13, "Scoop 125D")]
    assert "Sampling Mineral" in review[0].catatan  # kandidat dari sel gabungan H13:H15
    tautan = {}
    for a in hasil.alat:
        tautan.setdefault(a.baris_parameter, []).append(a.baris)
    assert tautan[2] == [2, 3] and tautan[6] == [4, 5, 6, 7, 8] and tautan[10] == [9, 10, 11, 12]
    assert tautan[19] == [16, 17, 18, 19, 20, 21, 22] and tautan[24] == [23, 24, 25]


@butuh_contoh
def test_peringatan_dan_ringkasan(hasil):
    r = hasil.ringkasan()
    assert (r["parameter_sumber"], r["butir"], r["alat"], r["alat_jelas"], r["alat_review"]) == (6, 13, 22, 21, 1)
    pesan = " ".join(p.pesan for p in hasil.peringatan)
    assert "265" in pesan and "26–32" in pesan and "33–47" in pesan
    assert any(p.baris == 18 and p.tingkat == "Perlu review" for p in hasil.peringatan)


@butuh_contoh
def test_tabel_tampilan(hasil):
    assert len(tabel_butir(hasil)) == 13 and len(tabel_butir(hasil, True).columns) > 6
    assert len(tabel_alat(hasil)) == 22 and len(tabel_alat(hasil, True)) == 1
    assert len(tabel_baris(hasil)) == 31
    assert len(tabel_peringatan(hasil, True)) == 2
    hasil.to_dict()  # harus bisa diubah ke dict/JSON


def test_pecah_analit_mengabaikan_koma_dalam_kurung():
    assert pecah_analit("Kadar (Ni, Co), Fe") == ["Kadar (Ni, Co)", "Fe"]
    assert pecah_analit("Transportable Moisture\nLimit") == ["Transportable Moisture Limit"]


def _buat(sheet="RL-Lab Uji", ketentuan=True):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(["Bidang Pengujian", "Bahan atau Produk yang Diuji", "Jenis Pengujian atau Sifat-Sifat yang Diukur",
               "Metode Pengujian, Teknik yang Digunakan", "Keterangan", "Bukti Verifikasi/Validasi",
               "Jumlah Pekerjaan Pengujian Per Tahun", "Nama Standar/Alat Ukur", "Rentang Ukur"])
    ws.append(["Kimia", "Air", "pH", "SNI 06", "", "", "", "", ""])
    if ketentuan:
        ws.append(["Ketentuan :"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_file_sederhana_valid():
    r = read_form_a1(_buat())
    assert len(r.butir) == 1 and r.butir[0].produk == "Air"


def test_kesalahan_file_rusak():
    with pytest.raises(ReaderError, match="tidak dapat dibaca"):
        read_form_a1(b"bukan excel")


def test_kesalahan_sheet_tidak_ada():
    with pytest.raises(ReaderError, match="tidak ditemukan"):
        read_form_a1(_buat(sheet="Sheet1"))


def test_kesalahan_tanpa_ketentuan():
    with pytest.raises(ReaderError, match="Ketentuan"):
        read_form_a1(_buat(ketentuan=False))
