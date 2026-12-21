"""Witness Program Generator - Tahap 1: Excel Reader (Upload & Pratinjau).

File ini hanya berisi tampilan. Logika membaca Form A1 ada di core/reader.py,
dan penyusun tabel di core/tampilan.py.
"""
import streamlit as st

from core.reader import ReaderError, read_form_a1
from core.tampilan import tabel_alat, tabel_baris, tabel_butir, tabel_peringatan


@st.cache_data(show_spinner=False)
def _baca(data: bytes, pecah: bool = True):
    try:
        return read_form_a1(data, pecah_multi_analit=pecah), None
    except ReaderError as exc:
        return None, str(exc)


def tampilkan(file) -> None:
    """Tampilkan hasil bacaan untuk file yang diunggah (objek dengan .name dan .getvalue())."""
    pecah = st.checkbox(
        "Pecah parameter yang memuat banyak analit (dipisah koma)",
        value=True,
        help="Contoh: 'Ni, Co, Fe' menjadi 3 butir. Koma penanda posisi dalam nama kimia "
        "(mis. 2,3-Dichlorobiphenyl) tidak pernah memisahkan. Matikan untuk menjadikan satu baris "
        "parameter di Form A1 sebagai satu butir.",
        key="pecah_analit",
    )
    hasil, galat = _baca(file.getvalue(), pecah)
    if galat:
        st.error(galat)
        return

    r = hasil.ringkasan()
    st.success(f"File terbaca: {file.name}")
    st.caption(
        f'Worksheet "{hasil.nama_sheet}" · header di baris {hasil.baris_header} · '
        f"area data baris {hasil.baris_awal}–{hasil.baris_akhir} "
        f'(berhenti sebelum baris {hasil.baris_penutup} "{hasil.teks_penutup}")'
    )
    if hasil.sheet_lain:
        st.caption(
            "Hanya worksheet di atas yang dibaca. Worksheet lain di file ini diabaikan: "
            + ", ".join(hasil.sheet_lain) + "."
        )

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Parameter di sumber", r["parameter_sumber"])
    k2.metric("Butir setelah pemecahan", r["butir"])
    k3.metric("Alat tertaut jelas", f'{r["alat_jelas"]} / {r["alat"]}')
    k4.metric("Peringatan", r["peringatan"], help=f'{r["peringatan_review"]} di antaranya perlu review')

    tab1, tab2, tab3, tab4 = st.tabs(
        ["Butir ruang lingkup", "Alat", "Pemeriksaan per baris", f'Peringatan ({r["peringatan"]})']
    )

    with tab1:
        semua = st.checkbox("Tampilkan semua kolom", key="semua_kolom")
        st.dataframe(tabel_butir(hasil, semua), hide_index=True, width="stretch")
        st.caption(
            "↓ = nilai diteruskan dari baris di atasnya atau dari sel gabungan (mis. Bidang/Produk/Metode tidak "
            "diulang di Form A1). Teks metode ditampilkan persis seperti di sumber."
        )

    with tab2:
        hanya = st.checkbox("Hanya yang perlu review", key="alat_review")
        st.dataframe(tabel_alat(hasil, hanya), hide_index=True, width="stretch")
        st.caption(
            "Alat ditautkan otomatis hanya jika jelas: blok bernomor 1., 2., ... yang memuat tepat satu baris "
            "parameter, atau alat yang berada dalam blok sel gabungan milik tepat satu parameter. "
            "Selebihnya ditandai Perlu review dan tidak ditautkan."
        )

    with tab3:
        st.dataframe(tabel_baris(hasil), hide_index=True, width="stretch")
        st.caption("Setiap baris sumber di area data beserta klasifikasinya, untuk dicocokkan dengan Form A1.")

    with tab4:
        hanya_p = st.checkbox("Hanya yang perlu review", key="peringatan_review")
        st.dataframe(tabel_peringatan(hasil, hanya_p), hide_index=True, width="stretch")


def utama() -> None:
    st.set_page_config(page_title="Witness Program Generator", layout="wide")
    st.title("Witness Program Generator")
    st.caption(
        "Tahap 1 – Excel Reader. Aplikasi ini hanya membaca Form A1 dan menampilkan hasilnya untuk "
        "Anda periksa. Klasifikasi teknik, distribusi witness, dan Form Witness dibuat pada tahap berikutnya. "
        "File diproses di memori dan tidak disimpan ke disk oleh aplikasi ini."
    )
    file = st.file_uploader("Unggah Form A1 (.xlsx)", type=["xlsx"])
    if file is None:
        st.info("Unggah file Form A1 (.xlsx) untuk memulai.")
        return
    tampilkan(file)


if __name__ == "__main__":
    utama()
