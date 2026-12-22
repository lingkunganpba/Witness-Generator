"""Tahap 2 - Technique Classifier.

Modul ini TIDAK bergantung pada Streamlit. Masukan: ReadResult dari core.reader dan sebuah Kamus.
Keluaran: daftar Klasifikasi (satu per butir ruang lingkup).

Aturan yang disepakati dengan pengguna:
- Teknik hanya berasal dari KAMUS buatan pengguna (dibangun bertahap dari koreksi pengguna).
  Aplikasi tidak membuat nama teknik sendiri.
- Satu aturan kamus = teks metode + (opsional) konteks parameter -> satu atau lebih teknik.
  Aturan dengan konteks parameter lebih diutamakan daripada aturan tanpa konteks, sehingga satu
  standar (mis. JIS M 8109-1996) bisa berbeda teknik menurut parameter/aktivitasnya.
- Teks metode asli selalu disimpan terpisah dari teknik hasil klasifikasi.
- Status: Teridentifikasi (cocok dengan aturan kamus), Perlu Review (aturan bertentangan, atau
  hanya ada petunjuk), Belum Teridentifikasi (tidak ada aturan maupun petunjuk).
- Petunjuk (bukan klasifikasi): teks dalam tanda kurung pada kolom D dan nama alat (kolom H) yang
  tertaut jelas. Petunjuk hanya usulan dan tidak pernah membuat status menjadi Teridentifikasi.
"""
from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, field

TERIDENTIFIKASI = "Teridentifikasi"
PERLU_REVIEW = "Perlu Review"
BELUM = "Belum Teridentifikasi"

AKTIF = "Aktif"
TIDAK_AKTIF = "Tidak Aktif"
PERSIS = "persis"
MENGANDUNG = "mengandung"

KOLOM_KAMUS = ["id", "teks_metode", "konteks_parameter", "teknik", "cara_cocok", "status", "catatan"]
MAKS_USULAN = 6


class KamusError(Exception):
    """Kesalahan format kamus; pesannya aman ditampilkan kepada pengguna."""


# --------------------------------------------------------------------------- pembantu


def norm(teks) -> str:
    """Bentuk pembanding: spasi dirapikan, huruf kecil."""
    return " ".join(str(teks or "").split()).casefold()


def rapikan(teks) -> str:
    return " ".join(str(teks or "").split())


def pecah_teknik(teks) -> list:
    """'XRF Press Pellet; XRF Fuse Bead' -> ['XRF Press Pellet', 'XRF Fuse Bead']"""
    if isinstance(teks, (list, tuple)):
        bagian = [str(t) for t in teks]
    else:
        bagian = re.split(r"[;\n]", str(teks or ""))
    return _tanpa_duplikat([rapikan(b) for b in bagian])


def _tanpa_duplikat(daftar) -> list:
    hasil, terlihat = [], set()
    for x in daftar:
        k = norm(x)
        if k and k not in terlihat:
            terlihat.add(k)
            hasil.append(x)
    return hasil


# ------------------------------------------------------------------------------ kamus


@dataclass
class Aturan:
    id: str
    teks_metode: str
    konteks_parameter: str = ""
    teknik: list = field(default_factory=list)
    cara_cocok: str = PERSIS
    status: str = AKTIF
    catatan: str = ""

    def ke_baris(self) -> dict:
        return {
            "id": self.id,
            "teks_metode": self.teks_metode,
            "konteks_parameter": self.konteks_parameter,
            "teknik": "; ".join(self.teknik),
            "cara_cocok": self.cara_cocok,
            "status": self.status,
            "catatan": self.catatan,
        }


@dataclass
class Kamus:
    aturan: list = field(default_factory=list)

    def ke_dict(self) -> dict:
        return {"versi": 1, "aturan": [asdict(a) for a in self.aturan]}

    def ke_json(self) -> str:
        return json.dumps(self.ke_dict(), ensure_ascii=False, indent=2) + "\n"

    def ke_baris(self) -> list:
        return [a.ke_baris() for a in self.aturan]

    @classmethod
    def dari_json(cls, teks: str) -> "Kamus":
        try:
            data = json.loads(teks)
        except (ValueError, TypeError) as exc:
            raise KamusError("File kamus bukan JSON yang valid.") from exc
        if not isinstance(data, dict) or not isinstance(data.get("aturan"), list):
            raise KamusError("Format kamus tidak sesuai: harus berupa objek JSON dengan daftar 'aturan'.")
        baris = []
        for item in data["aturan"]:
            if not isinstance(item, dict):
                raise KamusError("Format kamus tidak sesuai: setiap aturan harus berupa objek JSON.")
            baris.append(item)
        kamus, catatan = aturan_dari_baris(baris)
        if catatan:
            raise KamusError("Kamus berisi aturan yang tidak lengkap. " + " ".join(catatan[:3]))
        return kamus


def aturan_dari_baris(baris: list):
    """Ubah baris tabel/JSON menjadi Kamus. Mengembalikan (Kamus, catatan_masalah).
    Baris kosong dilewati; baris tanpa teks metode atau tanpa teknik diabaikan dengan catatan."""

    def ambil(r: dict, kunci: str) -> str:
        v = r.get(kunci)
        if v is None or (isinstance(v, float) and v != v):
            return ""
        return "; ".join(str(x) for x in v) if isinstance(v, (list, tuple)) else str(v)

    id_dipakai = {ambil(r, "id").strip() for r in baris if ambil(r, "id").strip()}
    nomor = 0
    for i in id_dipakai:
        m = re.fullmatch(r"K(\d+)", i)
        if m:
            nomor = max(nomor, int(m.group(1)))

    aturan, catatan, terpakai = [], [], set()
    for n, r in enumerate(baris, start=1):
        metode, konteks = ambil(r, "teks_metode"), ambil(r, "konteks_parameter")
        teknik = pecah_teknik(r.get("teknik") if isinstance(r.get("teknik"), (list, tuple)) else ambil(r, "teknik"))
        if not (metode.strip() or konteks.strip() or teknik or ambil(r, "catatan").strip()):
            continue
        if not metode.strip():
            catatan.append(f"Baris {n}: teks metode kosong, aturan diabaikan.")
            continue
        if not teknik:
            catatan.append(f"Baris {n} ({rapikan(metode)[:35]}): teknik kosong, aturan diabaikan.")
            continue
        id_ = ambil(r, "id").strip()
        if not id_ or id_ in terpakai:
            nomor += 1
            id_ = f"K{nomor:03d}"
        terpakai.add(id_)
        cara = MENGANDUNG if ambil(r, "cara_cocok").strip().lower() == MENGANDUNG else PERSIS
        status = TIDAK_AKTIF if norm(ambil(r, "status")).replace(" ", "") in ("tidakaktif", "nonaktif") else AKTIF
        aturan.append(
            Aturan(
                id=id_, teks_metode=rapikan(metode), konteks_parameter=rapikan(konteks), teknik=teknik,
                cara_cocok=cara, status=status, catatan=ambil(r, "catatan").strip(),
            )
        )
    return Kamus(aturan), catatan


# ------------------------------------------------------------------------ klasifikasi


@dataclass
class Klasifikasi:
    classification_id: str
    scope_id: str
    baris_sumber: int
    teknik: list  # teknik yang ditetapkan (kosong jika belum)
    status: str
    sumber: str  # "kamus" atau "" (belum ada)
    aturan_id: list
    usulan_metode: list
    usulan_alat: list
    catatan: str = ""


def usulan_dari_metode(metode: str) -> list:
    """Teks dalam tanda kurung pada teks metode, mis. '... (Gravimetri)' atau
    '(XRF Press Pellet Method & Fuse Bead Method)' (dipecah di '&', ';', 'dan')."""
    hasil = []
    for dalam in re.findall(r"\(([^()]*)\)", metode or ""):
        for bagian in re.split(r"\s*(?:&|;|\bdan\b|\band\b)\s*", dalam):
            t = rapikan(bagian).strip(" .,:-")
            if len(re.findall(r"[A-Za-z]", t)) >= 3:
                hasil.append(t)
    return _tanpa_duplikat(hasil)


def usulan_dari_alat(nama_alat: str) -> list:
    """Nama alat dari kolom H, dipotong sebelum keterangan tambahan. 'a. oven, untuk ...' -> 'oven'."""
    t = rapikan(nama_alat)
    t = re.sub(r"^(?:\d+|[A-Za-z])\s*[.)]\s+", "", t)
    t = re.split(r",|;|\sdengan\s|\suntuk\s|\(", t, maxsplit=1)[0]
    hasil = []
    for bagian in re.split(r"\s*&\s*", t):
        b = bagian.strip(" .:-")
        if len(re.findall(r"[A-Za-z]", b)) >= 3:
            hasil.append(b)
    return _tanpa_duplikat(hasil)


def klasifikasikan(hasil, kamus: Kamus) -> list:
    """Klasifikasikan setiap butir (hasil.butir) berdasarkan kamus."""
    alat_menurut_id = {a.alat_id: a for a in hasil.alat}
    aktif = [a for a in kamus.aturan if a.status == AKTIF and a.teks_metode.strip() and a.teknik]
    persis: dict = {}
    mengandung: list = []
    for a in aktif:
        if a.cara_cocok == MENGANDUNG:
            mengandung.append(a)
        else:
            persis.setdefault(norm(a.teks_metode), []).append(a)

    keluaran = []
    for n, b in enumerate(hasil.butir, start=1):
        m, p1, p2 = norm(b.metode_asli), norm(b.parameter), norm(b.parameter_asli)
        kandidat = list(persis.get(m, [])) + [a for a in mengandung if norm(a.teks_metode) in m]

        def konteks_cocok(a: Aturan) -> bool:
            k = norm(a.konteks_parameter)
            return (not k) or k in p1 or k in p2

        kandidat = [a for a in kandidat if konteks_cocok(a)]
        spesifik = [a for a in kandidat if norm(a.konteks_parameter)]
        tingkat = spesifik or [a for a in kandidat if not norm(a.konteks_parameter)]

        usulan_m = usulan_dari_metode(b.metode_asli)
        usulan_a = _tanpa_duplikat(
            [u for i in b.alat_ids if i in alat_menurut_id for u in usulan_dari_alat(alat_menurut_id[i].nama)]
        )

        status, teknik, sumber, aturan_id, catatan = BELUM, [], "", [], ""
        if tingkat:
            himpunan: dict = {}
            for a in tingkat:
                himpunan.setdefault(frozenset(norm(t) for t in a.teknik), []).append(a)
            if len(himpunan) == 1:
                aturan_cocok = next(iter(himpunan.values()))
                status, sumber = TERIDENTIFIKASI, "kamus"
                teknik = list(aturan_cocok[0].teknik)
                aturan_id = [a.id for a in aturan_cocok]
            else:
                status = PERLU_REVIEW
                aturan_id = [a.id for a in tingkat]
                usulan_m = _tanpa_duplikat([t for a in tingkat for t in a.teknik])
                catatan = (
                    "Lebih dari satu aturan kamus cocok dengan teknik berbeda ("
                    + ", ".join(aturan_id) + "). Perbaiki kamus agar satu aturan yang berlaku."
                )
        elif usulan_m or usulan_a:
            status = PERLU_REVIEW
            catatan = "Belum ada aturan kamus; hanya ada petunjuk dari teks metode/alat."

        keluaran.append(
            Klasifikasi(
                classification_id=f"C{n:04d}", scope_id=b.scope_id, baris_sumber=b.baris_sumber,
                teknik=teknik, status=status, sumber=sumber, aturan_id=aturan_id,
                usulan_metode=usulan_m[:MAKS_USULAN], usulan_alat=usulan_a[:MAKS_USULAN], catatan=catatan,
            )
        )
    return keluaran


def ringkasan_klasifikasi(klas: list) -> dict:
    jumlah = {TERIDENTIFIKASI: 0, PERLU_REVIEW: 0, BELUM: 0}
    teknik: dict = {}
    for k in klas:
        jumlah[k.status] += 1
        for t in k.teknik:
            teknik.setdefault(norm(t), t)
    return {
        "butir": len(klas),
        "teridentifikasi": jumlah[TERIDENTIFIKASI],
        "perlu_review": jumlah[PERLU_REVIEW],
        "belum": jumlah[BELUM],
        "teknik_berbeda": sorted(teknik.values(), key=norm),
    }


def kelompok_perlu_klasifikasi(hasil, klas: list) -> list:
    """Kelompokkan butir yang belum Teridentifikasi menurut teks metode (untuk membangun kamus)."""
    butir_menurut_id = {b.scope_id: b for b in hasil.butir}
    kelompok: dict = {}
    for k in klas:
        if k.status == TERIDENTIFIKASI:
            continue
        b = butir_menurut_id[k.scope_id]
        g = kelompok.setdefault(
            norm(b.metode_asli),
            {"metode_asli": rapikan(b.metode_asli), "jumlah_butir": 0, "parameter": [], "usulan_metode": [], "usulan_alat": []},
        )
        g["jumlah_butir"] += 1
        g["parameter"].append(rapikan(b.parameter_asli))
        g["usulan_metode"] += k.usulan_metode
        g["usulan_alat"] += k.usulan_alat
    hasil_kelompok = []
    for g in kelompok.values():
        parameter = _tanpa_duplikat(g["parameter"])
        hasil_kelompok.append(
            {
                "metode_asli": g["metode_asli"],
                "jumlah_butir": g["jumlah_butir"],
                "parameter_berbeda": len(parameter),
                "contoh_parameter": parameter[:3],
                "usulan_metode": _tanpa_duplikat(g["usulan_metode"])[:MAKS_USULAN],
                "usulan_alat": _tanpa_duplikat(g["usulan_alat"])[:MAKS_USULAN],
            }
        )
    hasil_kelompok.sort(key=lambda g: (-g["jumlah_butir"], norm(g["metode_asli"])))
    return hasil_kelompok
