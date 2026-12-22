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


# ---------------------------------------------------------------- format lain (lab lingkungan)
LOKASI2 = [os.environ.get("FORM_A1_LINGKUNGAN", ""), "contoh/form_A1_lingkungan.xlsx",
           "/mnt/user-data/uploads/Test_UPT-Lab-DLH-Kab-Bogor.xlsx"]
CONTOH2 = next((p for p in LOKASI2 if p and os.path.exists(p)), None)
butuh_contoh2 = pytest.mark.skipif(CONTOH2 is None, reason="file contoh lingkungan tidak ada")


@pytest.fixture(scope="module")
def hasil2():
    with open(CONTOH2, "rb") as f:
        return read_form_a1(f.read())


@butuh_contoh2
def test_lingkungan_header_dan_batas(hasil2):
    assert hasil2.baris_header == 18 and hasil2.baris_awal == 19 and hasil2.baris_akhir == 91
    assert hasil2.baris_penutup == 92 and hasil2.baris_ketentuan == 97
    assert hasil2.nama_sheet == "RL-Lab Uji"
    assert "RL-LabLing" in hasil2.sheet_lain and "RL-Lab Uji" not in hasil2.sheet_lain


@butuh_contoh2
def test_lingkungan_parameter_dan_metode_diwarisi(hasil2):
    r = hasil2.ringkasan()
    assert r["parameter_sumber"] == 34 and r["butir"] == 34
    kimia = {b.baris_sumber: b for b in hasil2.butir}
    for br in (37, 38, 39, 40, 41):
        assert kimia[br].metode_asli == kimia[36].metode_asli == "SNI 6989.84-2019"
        assert kimia[br].metode_asal == "diwarisi"
    assert kimia[36].metode_asal == "asli" and kimia[54].metode_asal == "gabungan"
    assert {kimia[br].parameter for br in (37, 38, 39, 40, 41)} == {
        "Mn Terlarut", "Cu Terlarut", "Zn Terlarut", "Pb Terlarut", "Cd Terlarut"}


@butuh_contoh2
def test_lingkungan_bidang_produk(hasil2):
    kimia = {b.baris_sumber: b for b in hasil2.butir}
    assert kimia[19].bidang == "Fisika" and kimia[28].bidang == "Kimia"
    assert kimia[19].produk.startswith("Air permukaan") and kimia[57].produk.strip() == "Air limbah"
    assert kimia[37].bidang == "Kimia" and kimia[37].produk.startswith("Air permukaan")


@butuh_contoh2
def test_lingkungan_alat(hasil2):
    assert len(hasil2.alat) == 31
    review = sorted(a.baris for a in hasil2.alat if a.status != "Jelas")
    assert review == [36, 53, 54, 71]  # blok dengan lebih dari satu parameter
    tss = [a for a in hasil2.alat if a.baris_parameter == 19]
    assert [(a.baris, a.baris_akhir) for a in tss] == [(19, 20), (21, 22)]  # baris lanjutan digabung
    assert tss[0].nama.startswith("a. oven") and "suhu" in tss[0].nama
    suhu = next(a for a in hasil2.alat if a.baris == 23)
    assert suhu.nama == "termometer" and suhu.baris_parameter == 23  # tidak ikut item sebelumnya


@butuh_contoh2
def test_lingkungan_peringatan(hasil2):
    pesan = " ".join(p.pesan for p in hasil2.peringatan)
    assert "Lokasi Kegiatan Laboratorium" in pesan  # kolom di luar A–I dilaporkan, tidak dibaca
    assert "diwarisi dari baris 36" in pesan and "329" in pesan


def test_nama_sheet_toleran_dan_hanya_sheet_lab_uji():
    assert read_form_a1(_buat(sheet="RL-LabUji")).nama_sheet == "RL-LabUji"
    assert read_form_a1(_buat(sheet="rl lab uji")).nama_sheet == "rl lab uji"
    with pytest.raises(ReaderError, match="tidak ditemukan"):
        read_form_a1(_buat(sheet="RL-LabLing"))


def test_header_di_baris_jauh():
    wb = load_workbook(io.BytesIO(_buat()))
    ws = wb.active
    ws.insert_rows(1, amount=30)  # header turun ke baris 31
    buf = io.BytesIO()
    wb.save(buf)
    r = read_form_a1(buf.getvalue())
    assert r.baris_header == 31 and len(r.butir) == 1


def test_nama_kimia_dengan_koma_posisi_tidak_terpecah():
    assert pecah_analit("2,3-Dichlorobiphenyl") == ["2,3-Dichlorobiphenyl"]
    assert pecah_analit("2,2',5-Trichlorobiphenyl") == ["2,2',5-Trichlorobiphenyl"]
    assert pecah_analit("2,2',4,4',5-Pentachlorobiphenyl") == ["2,2',4,4',5-Pentachlorobiphenyl"]
    assert pecah_analit("2,3-Dichlorobiphenyl, 2,4-Dichlorobiphenyl") == ["2,3-Dichlorobiphenyl", "2,4-Dichlorobiphenyl"]
    assert pecah_analit("SiO2, Al2O3, Cr2O3") == ["SiO2", "Al2O3", "Cr2O3"]
    assert pecah_analit("Al2O3,Cr2O3") == ["Al2O3", "Cr2O3"]


@butuh_contoh
def test_pecah_dimatikan():
    with open(CONTOH, "rb") as f:
        r = read_form_a1(f.read(), pecah_multi_analit=False)
    assert len(r.butir) == 6 and r.ringkasan()["parameter_sumber"] == 6
    assert r.butir[1].parameter == "Ni, Co, Fe, CaO, MgO, SiO2, Al2O3, Cr2O3"
