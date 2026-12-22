"""Uji asap tampilan Streamlit tanpa membuka browser."""
import os
import pathlib

from streamlit.testing.v1 import AppTest

AKAR = pathlib.Path(__file__).resolve().parent.parent
CONTOH = next(
    (p for p in [os.environ.get("FORM_A1_CONTOH", ""), "contoh/form_A1.xlsx", "/mnt/project/form_A1.xlsx"]
     if p and os.path.exists(p)),
    None,
)

SKRIP = """
import sys
sys.path.insert(0, {akar!r})
import app

class F:
    name = {nama!r}
    def getvalue(self):
        {isi}

app.halaman(F())
"""


def test_halaman_awal_tanpa_file():
    at = AppTest.from_file(str(AKAR / "app.py")).run(timeout=30)
    assert not at.exception
    assert any("Unggah file Form A1" in i.value for i in at.info)


def test_tampilan_hasil():
    if CONTOH is None:
        return
    skrip = SKRIP.format(akar=str(AKAR), nama="form_A1.xlsx", isi=f"return open({CONTOH!r}, 'rb').read()")
    at = AppTest.from_string(skrip).run(timeout=60)
    assert not at.exception
    assert [m.value for m in at.metric][:4] == ["6", "13", "21 / 22", "6"]
    # Tahap 2 dengan kamus kosong: tidak ada yang Teridentifikasi dan tidak ada teknik yang dikarang
    assert [m.value for m in at.metric][4:9] == ["13", "0", "12", "1", "0"]
    assert any(b.label == "Tambahkan baris yang terisi ke kamus" for b in at.button)
    assert len(at.dataframe) >= 5


def test_tampilan_file_rusak():
    skrip = SKRIP.format(akar=str(AKAR), nama="rusak.xlsx", isi="return b'bukan excel'")
    at = AppTest.from_string(skrip).run(timeout=60)
    assert not at.exception
    assert any("tidak dapat dibaca" in e.value for e in at.error)
