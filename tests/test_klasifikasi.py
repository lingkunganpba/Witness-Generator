"""Uji Tahap 2 (klasifikasi teknik dan kamus)."""
import os

import pytest

from core.klasifikasi import (
    BELUM, PERLU_REVIEW, TERIDENTIFIKASI, Kamus, KamusError, aturan_dari_baris, klasifikasikan,
    kelompok_perlu_klasifikasi, pecah_teknik, ringkasan_klasifikasi, usulan_dari_alat, usulan_dari_metode,
)
from core.reader import read_form_a1
from core.tampilan import tabel_klasifikasi, tabel_kelompok

LOKASI = [os.environ.get("FORM_A1_CONTOH", ""), "contoh/form_A1.xlsx", "/mnt/project/form_A1.xlsx"]
CONTOH = next((p for p in LOKASI if p and os.path.exists(p)), None)
LOKASI2 = [os.environ.get("FORM_A1_LINGKUNGAN", ""), "contoh/form_A1_lingkungan.xlsx",
           "/mnt/user-data/uploads/Test_UPT-Lab-DLH-Kab-Bogor.xlsx"]
CONTOH2 = next((p for p in LOKASI2 if p and os.path.exists(p)), None)
butuh = pytest.mark.skipif(CONTOH is None, reason="file contoh tidak ada")


@pytest.fixture(scope="module")
def hasil():
    with open(CONTOH, "rb") as f:
        return read_form_a1(f.read())


def kamus_dari(*aturan):
    return aturan_dari_baris(list(aturan))[0]


XRF = "IKL-7.2.1.1 (XRF Press Pellet Method & Fuse Bead Method)"


def test_usulan_dari_metode():
    assert usulan_dari_metode(XRF) == ["XRF Press Pellet Method", "Fuse Bead Method"]
    assert usulan_dari_metode("IKL-7.2.1.2 (Gravimetri)") == ["Gravimetri"]
    assert usulan_dari_metode("US EPA Method 8082 A (2007)") == []
    assert usulan_dari_metode("JIS M 8109-1996") == []


def test_usulan_dari_alat():
    assert usulan_dari_alat("a. oven, untuk pengoperasian pada\nsuhu 1030C - 1050C;") == ["oven"]
    assert usulan_dari_alat("b. timbangan analitik dengan ketelitian\n0,1 mg;") == ["timbangan analitik"]
    assert usulan_dari_alat("Big Drying Oven & Medium Drying Oven") == ["Big Drying Oven", "Medium Drying Oven"]
    assert usulan_dari_alat("5. Press Pellet (Pressure Gauge)") == ["Press Pellet"]


def test_pecah_teknik():
    assert pecah_teknik("XRF Press Pellet; XRF Fuse Bead;; xrf press pellet") == ["XRF Press Pellet", "XRF Fuse Bead"]


@butuh
def test_kamus_kosong_tidak_mengarang_teknik(hasil):
    klas = klasifikasikan(hasil, Kamus())
    assert len(klas) == 13 and all(k.teknik == [] for k in klas)
    r = ringkasan_klasifikasi(klas)
    assert r["teridentifikasi"] == 0 and r["teknik_berbeda"] == []
    assert r["perlu_review"] + r["belum"] == 13
    xrf = [k for k in klas if k.baris_sumber == 6]
    assert xrf[0].status == PERLU_REVIEW and xrf[0].usulan_metode == ["XRF Press Pellet Method", "Fuse Bead Method"]
    moisture = klas[0]  # JIS M 8109-1996 tanpa kurung; usulan hanya dari alat
    assert moisture.usulan_metode == [] and "Precision Balance" in moisture.usulan_alat


@butuh
def test_konteks_parameter_ac06(hasil):
    kamus = kamus_dari(
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Moisture", "teknik": "Moisture Content"},
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Sampling", "teknik": "Sampling Mineral"},
        {"teks_metode": XRF, "teknik": "XRF Press Pellet; XRF Fuse Bead"},
    )
    klas = {k.baris_sumber: k for k in klasifikasikan(hasil, kamus)}
    assert klas[2].teknik == ["Moisture Content"] and klas[14].teknik == ["Sampling Mineral"]
    assert klas[19].status != TERIDENTIFIKASI  # Preparasi belum punya aturan: tidak ikut-ikutan
    assert klas[6].teknik == ["XRF Press Pellet", "XRF Fuse Bead"] and klas[6].status == TERIDENTIFIKASI
    assert ringkasan_klasifikasi(list(klas.values()))["teknik_berbeda"] == [
        "Moisture Content", "Sampling Mineral", "XRF Fuse Bead", "XRF Press Pellet"]
    # alur bertahap: yang tersisa pada metode JIS hanya Preparasi
    kel = kelompok_perlu_klasifikasi(hasil, list(klas.values()))
    jis = next(g for g in kel if g["metode_asli"] == "JIS M 8109-1996")
    assert jis["jumlah_butir"] == 1 and jis["contoh_parameter"] == ["Preparasi Mineral"]


@butuh
def test_aturan_spesifik_mengalahkan_umum_dan_konflik(hasil):
    kamus = kamus_dari(
        {"teks_metode": "JIS M 8109-1996", "teknik": "Teknik Umum"},
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Sampling", "teknik": "Sampling Mineral"},
    )
    klas = {k.baris_sumber: k for k in klasifikasikan(hasil, kamus)}
    assert klas[14].teknik == ["Sampling Mineral"] and klas[2].teknik == ["Teknik Umum"]
    konflik = kamus_dari(
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Mineral", "teknik": "A"},
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Sampling", "teknik": "B"},
    )
    k14 = {k.baris_sumber: k for k in klasifikasikan(hasil, konflik)}[14]
    assert k14.status == PERLU_REVIEW and k14.teknik == [] and "Perbaiki kamus" in k14.catatan


@butuh
def test_nonaktif_dan_mengandung(hasil):
    kamus = kamus_dari(
        {"teks_metode": "JIS M 8109", "cara_cocok": "mengandung", "teknik": "T1"},
        {"teks_metode": XRF, "teknik": "T2", "status": "Tidak Aktif"},
    )
    klas = {k.baris_sumber: k for k in klasifikasikan(hasil, kamus)}
    assert klas[2].teknik == ["T1"] and klas[6].status != TERIDENTIFIKASI


def test_aturan_dari_baris_dan_json():
    kamus, catatan = aturan_dari_baris([
        {"id": "", "teks_metode": " A  b ", "teknik": "X; Y", "konteks_parameter": None},
        {"teks_metode": "", "teknik": "Z"},
        {"teks_metode": "Tanpa teknik", "teknik": ""},
        {},
    ])
    assert len(kamus.aturan) == 1 and kamus.aturan[0].id == "K001" and kamus.aturan[0].teks_metode == "A b"
    assert kamus.aturan[0].teknik == ["X", "Y"] and len(catatan) == 2
    ulang = Kamus.dari_json(kamus.ke_json())
    assert ulang.ke_dict() == kamus.ke_dict()


def test_kamus_json_tidak_valid():
    with pytest.raises(KamusError):
        Kamus.dari_json("bukan json")
    with pytest.raises(KamusError):
        Kamus.dari_json('{"foo": []}')
    with pytest.raises(KamusError):
        Kamus.dari_json('{"aturan": [{"teks_metode": "A"}]}')


def test_berkas_kamus_awal_valid():
    with open("data/kamus_teknik.json", encoding="utf-8") as f:
        assert Kamus.dari_json(f.read()).aturan == []


@butuh
def test_tabel(hasil):
    klas = klasifikasikan(hasil, Kamus())
    assert len(tabel_klasifikasi(hasil, klas)) == 13
    assert len(tabel_klasifikasi(hasil, klas, [TERIDENTIFIKASI])) == 0
    assert list(tabel_kelompok(kelompok_perlu_klasifikasi(hasil, klas)).columns)[0] == "Metode asli"


@pytest.mark.skipif(CONTOH2 is None, reason="file contoh lingkungan tidak ada")
def test_lingkungan_skala_dan_petunjuk_alat():
    with open(CONTOH2, "rb") as f:
        h2 = read_form_a1(f.read())
    klas = klasifikasikan(h2, Kamus())
    assert len(klas) == 34 and all(k.status in (PERLU_REVIEW, BELUM) for k in klas)
    kel = kelompok_perlu_klasifikasi(h2, klas)
    assert sum(g["jumlah_butir"] for g in kel) == 34
    kamus = kamus_dari({"teks_metode": "SNI 6989.84-2019", "teknik": "SSA"})
    sesudah = klasifikasikan(h2, kamus)
    assert sum(1 for k in sesudah if k.status == TERIDENTIFIKASI) >= 6  # Fe, Mn, Cu, Zn, Pb, Cd terlarut
