"""Witness Program Generator - Tahap 1 (Excel Reader) dan Tahap 2 (Klasifikasi Teknik).

File ini hanya berisi tampilan. Logika ada di core/reader.py (membaca Form A1) dan
core/klasifikasi.py (kamus dan klasifikasi teknik); penyusun tabel ada di core/tampilan.py.
"""
import hashlib
from pathlib import Path

import pandas as pd
import streamlit as st

from core.klasifikasi import (
    BELUM, KOLOM_KAMUS, PERLU_REVIEW, TERIDENTIFIKASI, Kamus, KamusError, aturan_dari_baris,
    klasifikasikan, kelompok_perlu_klasifikasi, ringkasan_klasifikasi,
)
from core.reader import ReaderError, read_form_a1
from core.tampilan import (
    KOLOM_KELOMPOK, tabel_alat, tabel_baris, tabel_butir, tabel_klasifikasi, tabel_kelompok,
    tabel_peringatan,
)

BERKAS_KAMUS = Path(__file__).parent / "data" / "kamus_teknik.json"


@st.cache_data(show_spinner=False)
def _baca(data: bytes, pecah: bool = True):
    try:
        return read_form_a1(data, pecah_multi_analit=pecah), None
    except ReaderError as exc:
        return None, str(exc)


def _s(nilai) -> str:
    """Teks aman dari sel tabel (None/NaN menjadi kosong)."""
    if nilai is None or (isinstance(nilai, float) and nilai != nilai):
        return ""
    return str(nilai).strip()


# ----------------------------------------------------------------------------- kamus


def _siapkan_kamus() -> None:
    if "kamus_acuan" in st.session_state:
        return
    kamus, pesan = Kamus(), ""
    try:
        kamus = Kamus.dari_json(BERKAS_KAMUS.read_text(encoding="utf-8"))
    except FileNotFoundError:
        pesan = "Berkas data/kamus_teknik.json tidak ditemukan di repositori; kamus dimulai kosong."
    except (KamusError, OSError, UnicodeDecodeError) as exc:
        pesan = f"Kamus di repositori tidak dapat dimuat ({exc}); kamus dimulai kosong."
    st.session_state.update(
        kamus_acuan=kamus.ke_json(),  # isi kamus yang tersimpan di repositori GitHub
        kamus_dasar=kamus.ke_baris(),  # data awal tabel editor
        kamus_versi=0,
        kamus_aktif=kamus,
        kamus_pesan=pesan,
        kamus_unggah_id=None,
    )


def _ganti_kamus(kamus: Kamus) -> None:
    st.session_state.update(
        kamus_dasar=kamus.ke_baris(), kamus_aktif=kamus, kamus_versi=st.session_state["kamus_versi"] + 1
    )


def _tampilkan_kamus() -> None:
    st.caption(
        "Kamus berisi aturan: teks metode (dan konteks parameter, bila perlu) menentukan teknik. "
        "Aplikasi tidak membuat nama teknik sendiri; kamus dibangun bertahap dari keputusan Anda."
    )
    if st.session_state["kamus_pesan"]:
        st.warning(st.session_state["kamus_pesan"])

    dasar = pd.DataFrame(st.session_state["kamus_dasar"], columns=KOLOM_KAMUS)
    konfigurasi = {
        "id": st.column_config.TextColumn("ID", disabled=True, help="Dibuat otomatis"),
        "teks_metode": st.column_config.TextColumn("Teks metode (seperti di Form A1)", width="large"),
        "konteks_parameter": st.column_config.TextColumn(
            "Konteks parameter (opsional)",
            help="Aturan hanya berlaku bila nama parameter memuat teks ini. Kosong = berlaku untuk semua parameter. "
            "Aturan dengan konteks lebih diutamakan.",
        ),
        "teknik": st.column_config.TextColumn("Teknik (pisahkan dengan ;)", width="medium"),
        "cara_cocok": st.column_config.SelectboxColumn(
            "Cara cocok", options=["persis", "mengandung"], default="persis",
            help="persis: teks metode harus sama; mengandung: cukup memuat teks ini.",
        ),
        "status": st.column_config.SelectboxColumn("Status", options=["Aktif", "Tidak Aktif"], default="Aktif"),
        "catatan": st.column_config.TextColumn("Catatan"),
    }
    diedit = st.data_editor(
        dasar, num_rows="dynamic", hide_index=True, width="stretch", column_config=konfigurasi,
        key=f"kamus_editor_{st.session_state['kamus_versi']}",
    )
    kamus, masalah = aturan_dari_baris(diedit.to_dict("records"))
    st.session_state["kamus_aktif"] = kamus
    for m in masalah:
        st.warning(m)

    if kamus.ke_json() != st.session_state["kamus_acuan"]:
        st.warning(
            "Ada perubahan kamus yang belum disimpan ke GitHub. Unduh kamus di bawah, lalu ganti file "
            "data/kamus_teknik.json di repositori (lihat petunjuk). Tanpa itu, perubahan hilang saat aplikasi dimuat ulang."
        )
    else:
        st.caption(f"Kamus sama dengan versi di GitHub ({len(kamus.aturan)} aturan).")

    k1, k2 = st.columns(2)
    k1.download_button(
        "Unduh kamus (kamus_teknik.json)", data=kamus.ke_json(), file_name="kamus_teknik.json",
        mime="application/json",
    )
    unggah = k2.file_uploader("Muat kamus dari file JSON", type=["json"], key="unggah_kamus")
    if unggah is not None and st.session_state["kamus_unggah_id"] != unggah.file_id:
        st.session_state["kamus_unggah_id"] = unggah.file_id
        try:
            baru = Kamus.dari_json(unggah.getvalue().decode("utf-8"))
        except (KamusError, UnicodeDecodeError) as exc:
            st.error(f"Kamus tidak dapat dimuat: {exc}")
        else:
            _ganti_kamus(baru)
            st.rerun()

    with st.expander("Cara menyimpan kamus ke GitHub"):
        st.markdown(
            "1. Klik **Unduh kamus** di atas.\n"
            "2. Buka repositori di github.com, masuk ke folder `data`, klik `kamus_teknik.json`.\n"
            "3. Klik ikon pensil, ganti seluruh isinya dengan isi file hasil unduhan (atau gunakan **Add file**, "
            "**Upload files** di folder `data` untuk menimpa), lalu **Commit changes**.\n"
            "4. Streamlit memuat ulang aplikasi; kamus baru dipakai pada sesi berikutnya."
        )


# ---------------------------------------------------------------- klasifikasi teknik


def _tampilkan_klasifikasi(hasil) -> None:
    kamus = st.session_state["kamus_aktif"]
    klas = klasifikasikan(hasil, kamus)
    r = ringkasan_klasifikasi(klas)

    k = st.columns(5)
    k[0].metric("Butir", r["butir"])
    k[1].metric("Teridentifikasi", r["teridentifikasi"])
    k[2].metric("Perlu review", r["perlu_review"])
    k[3].metric("Belum teridentifikasi", r["belum"])
    k[4].metric("Teknik berbeda", len(r["teknik_berbeda"]))
    if r["teknik_berbeda"]:
        st.caption("Teknik yang sudah ditetapkan: " + "; ".join(r["teknik_berbeda"]))

    pesan = st.session_state.pop("pesan_klasifikasi", "")
    if pesan:
        st.info(pesan)

    sub1, sub2 = st.tabs(["Perlu klasifikasi (per metode)", "Hasil per butir"])
    with sub1:
        kelompok = kelompok_perlu_klasifikasi(hasil, klas)
        if not kelompok:
            st.success("Semua butir sudah teridentifikasi.")
        else:
            st.caption(
                "Satu baris = satu teks metode yang belum tuntas. Isi kolom Teknik (boleh lebih dari satu, pisahkan dengan ;) "
                "lalu tekan tombol di bawah tabel. Jika metode yang sama dipakai untuk parameter yang tekniknya berbeda "
                "(kolom Parameter berbeda lebih dari 1), isi Konteks parameter dengan kata kunci nama parameter, "
                "lalu tambahkan aturan berikutnya untuk parameter lainnya; baris ini akan muncul lagi selama masih ada sisa. "
                "Usulan hanya petunjuk, bukan keputusan."
            )
            tabel = tabel_kelompok(kelompok)
            sidik = hashlib.md5(tabel.iloc[:, :6].to_json().encode("utf-8")).hexdigest()[:10]
            diedit = st.data_editor(
                tabel, hide_index=True, width="stretch", disabled=KOLOM_KELOMPOK[:6], key=f"kelompok_{sidik}",
            )
            if st.button("Tambahkan baris yang terisi ke kamus", type="primary"):
                baru, umum = [], []
                for _, b in diedit.iterrows():
                    teknik = _s(b[KOLOM_KELOMPOK[7]])
                    if not teknik:
                        continue
                    konteks = _s(b[KOLOM_KELOMPOK[6]])
                    baru.append(
                        {"id": "", "teks_metode": _s(b["Metode asli"]), "konteks_parameter": konteks,
                         "teknik": teknik, "cara_cocok": "persis", "status": "Aktif", "catatan": ""}
                    )
                    if not konteks and int(b["Parameter berbeda"]) > 1:
                        umum.append(_s(b["Metode asli"]))
                if not baru:
                    st.info("Belum ada baris dengan kolom Teknik terisi.")
                else:
                    gabung, _ = aturan_dari_baris(kamus.ke_baris() + baru)
                    _ganti_kamus(gabung)
                    teks = f"{len(baru)} aturan ditambahkan ke kamus (belum tersimpan ke GitHub)."
                    if umum:
                        teks += (
                            " Perhatian: aturan tanpa konteks parameter berlaku untuk semua parameter pada metode itu: "
                            + "; ".join(umum[:5]) + ". Tambahkan konteks bila tekniknya berbeda menurut parameter."
                        )
                    st.session_state["pesan_klasifikasi"] = teks
                    st.rerun()
    with sub2:
        pilihan = st.multiselect(
            "Tampilkan status", [TERIDENTIFIKASI, PERLU_REVIEW, BELUM],
            default=[TERIDENTIFIKASI, PERLU_REVIEW, BELUM], key="filter_status",
        )
        st.dataframe(tabel_klasifikasi(hasil, klas, pilihan), hide_index=True, width="stretch")
        st.caption(
            "Untuk mengoreksi hasil, ubah atau tambahkan aturan di tab Kamus Teknik (gunakan konteks parameter untuk satu "
            "parameter tertentu). Teks metode asli tidak diubah dan selalu disimpan terpisah dari teknik."
        )


# ------------------------------------------------------------------ pratinjau Tahap 1


def _tampilkan_pratinjau(hasil, nama_file: str) -> None:
    r = hasil.ringkasan()
    st.success(f"File terbaca: {nama_file}")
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


# ------------------------------------------------------------------------------ halaman


def halaman(file) -> None:
    """Susun seluruh halaman. file: objek dengan .name dan .getvalue(), atau None."""
    _siapkan_kamus()
    pecah = True
    if file is not None:
        pecah = st.checkbox(
            "Pecah parameter yang memuat banyak analit (dipisah koma)",
            value=True,
            help="Contoh: 'Ni, Co, Fe' menjadi 3 butir. Koma penanda posisi dalam nama kimia "
            "(mis. 2,3-Dichlorobiphenyl) tidak pernah memisahkan. Matikan untuk menjadikan satu baris "
            "parameter di Form A1 sebagai satu butir.",
            key="pecah_analit",
        )
    hasil, galat = (None, None)
    if file is not None:
        hasil, galat = _baca(file.getvalue(), pecah)

    tab_pratinjau, tab_klasifikasi, tab_kamus = st.tabs(["Upload & Pratinjau", "Klasifikasi Teknik", "Kamus Teknik"])

    with tab_kamus:  # dirender lebih dulu agar klasifikasi memakai kamus terbaru
        _tampilkan_kamus()
    with tab_pratinjau:
        if file is None:
            st.info("Unggah file Form A1 (.xlsx) untuk memulai.")
        elif galat:
            st.error(galat)
        else:
            _tampilkan_pratinjau(hasil, file.name)
    with tab_klasifikasi:
        if file is None:
            st.info("Unggah file Form A1 (.xlsx) terlebih dahulu.")
        elif galat:
            st.error(galat)
        else:
            _tampilkan_klasifikasi(hasil)


def utama() -> None:
    st.set_page_config(page_title="Witness Program Generator", layout="wide")
    st.title("Witness Program Generator")
    st.caption(
        "Tahap 1 – Excel Reader dan Tahap 2 – Klasifikasi Teknik. Distribusi witness dan Form Witness dibuat pada "
        "tahap berikutnya. File Form A1 diproses di memori dan tidak disimpan ke disk oleh aplikasi ini."
    )
    file = st.file_uploader("Unggah Form A1 (.xlsx)", type=["xlsx"])
    halaman(file)


if __name__ == "__main__":
    utama()
