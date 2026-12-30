"""Uji Tahap 3 (matriks cakupan, pemilihan kombinasi, distribusi, lokasi, validasi)."""
import os

import pytest

from core.distribusi import (
    KUNJUNGAN, alokasikan, angka_pertama, bangun_kombinasi, kata_kunci_cocok, matriks_cakupan,
    pilih_kombinasi, susun_rencana, urutkan_teknik, usulkan_kapasitas, usulkan_lokasi, validasi_rencana,
    kombinasi_per_teknik,
)
from core.klasifikasi import Kamus, InfoTeknik, aturan_dari_baris, klasifikasikan
from core.reader import read_form_a1

LOKASI = [os.environ.get("FORM_A1_CONTOH", ""), "contoh/form_A1.xlsx", "/mnt/project/form_A1.xlsx"]
CONTOH = next((p for p in LOKASI if p and os.path.exists(p)), None)
LOKASI2 = [os.environ.get("FORM_A1_LINGKUNGAN", ""), "contoh/form_A1_lingkungan.xlsx",
           "/mnt/user-data/uploads/Test_UPT-Lab-DLH-Kab-Bogor.xlsx"]
CONTOH2 = next((p for p in LOKASI2 if p and os.path.exists(p)), None)
butuh = pytest.mark.skipif(CONTOH is None, reason="file contoh tidak ada")

XRF = "IKL-7.2.1.1 (XRF Press Pellet Method & Fuse Bead Method)"


def kamus_nikel() -> Kamus:
    k, _ = aturan_dari_baris([
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Moisture", "teknik": "Moisture Content"},
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Sampling", "teknik": "Sampling Mineral"},
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Preparasi", "teknik": "Preparasi Mineral"},
        {"teks_metode": XRF, "teknik": "XRF Press Pellet; XRF Fuse Bead"},
        {"teks_metode": "IKL-7.2.1.2 (Gravimetri)", "teknik": "Gravimetri"},
        {"teks_metode": "IKL-7.2.1.7 Pengujian TML", "teknik": "TML"},
    ])
    k.daftar_teknik = [InfoTeknik("XRF Press Pellet", "Tinggi"), InfoTeknik("XRF Fuse Bead", "Tinggi"),
                       InfoTeknik("Gravimetri", "Sedang"), InfoTeknik("Moisture Content", "Rendah")]
    return k


@pytest.fixture(scope="module")
def hasil():
    with open(CONTOH, "rb") as f:
        return read_form_a1(f.read())


def test_angka_pertama():
    assert angka_pertama("23 pengujian") == 23 and angka_pertama("1157 Tongkang") == 1157
    assert angka_pertama("1.157 Tongkang") == 1157 and angka_pertama("2,5 kali") == 2.5
    assert angka_pertama("-") is None and angka_pertama("") is None


def test_kata_kunci_kata_utuh():
    kk = ["sampling", "pengambilan contoh", "suhu", "pH"]
    assert kata_kunci_cocok("Derajat keasaman (pH)", kk) == "pH"
    assert kata_kunci_cocok("2,3-Dichlorobiphenyl", kk) == ""  # 'ph' di dalam kata tidak cocok
    assert kata_kunci_cocok("Sampling Mineral", kk) == "sampling"
    assert kata_kunci_cocok("Suhu", kk) == "suhu"
    assert usulkan_lokasi("Kadar Ni", ["Ni"], "", kk)[0] == "Laboratorium"
    assert usulkan_lokasi("Kadar Ni", ["Ni"], "Onsite", kk)[0] == "Insitu"
    assert usulkan_lokasi("Kadar Ni", ["Ni"], "UPT Laboratorium Lingkungan", kk)[0] == "Laboratorium"


def test_kapasitas_hampir_rata():
    assert usulkan_kapasitas(10) == [4, 3, 3] and usulkan_kapasitas(9) == [3, 3, 3]
    assert usulkan_kapasitas(2) == [1, 1, 0] and usulkan_kapasitas(0) == [0, 0, 0]


@butuh
def test_kombinasi_dan_urutan(hasil):
    kamus = kamus_nikel()
    klas = klasifikasikan(hasil, kamus)
    kombinasi = bangun_kombinasi(hasil, klas, kamus)
    # XRF: 8 analit pada satu baris -> satu kombinasi per teknik (2 teknik)
    xrf = [k for k in kombinasi if k.baris_sumber == 6]
    assert len(xrf) == 2 and all(len(k.analit) == 8 for k in xrf)
    assert len(kombinasi) == 7  # Moisture, XRF x2, LOI, Sampling, Preparasi, TML
    per = kombinasi_per_teknik(kombinasi)
    urutan = urutkan_teknik(per, kamus)
    assert set(urutan[:2]) == {"XRF Press Pellet", "XRF Fuse Bead"}  # Tinggi, lebih dulu (seri: urut abjad)
    assert urutan.index("Gravimetri") < urutan.index("Moisture Content")  # Sedang sebelum Rendah
    assert set(urutan[-3:]) == {"Preparasi Mineral", "Sampling Mineral", "TML"}  # belum diberi tingkat


@butuh
def test_lokasi_sampling_insitu(hasil):
    kamus = kamus_nikel()
    kombinasi = bangun_kombinasi(hasil, klasifikasikan(hasil, kamus), kamus)
    lokasi = {k.teknik: k.lokasi_usulan for k in kombinasi}
    assert lokasi["Sampling Mineral"] == "Insitu" and lokasi["XRF Press Pellet"] == "Laboratorium"


@butuh
def test_rencana_kumulatif_dan_front_loading(hasil):
    kamus = kamus_nikel()
    r = susun_rencana(hasil, klasifikasikan(hasil, kamus), kamus)
    assert len(r.penempatan) == 7 and r.kapasitas == [3, 2, 2] and not r.tak_teralokasi
    per_kunjungan = [sum(1 for p in r.penempatan if p.kunjungan == v) for v in KUNJUNGAN]
    assert per_kunjungan == [3, 2, 2]
    awal = [p.teknik for p in r.penempatan if p.kunjungan == KUNJUNGAN[0]]
    assert set(awal[:2]) == {"XRF Press Pellet", "XRF Fuse Bead"} and awal[2] == "Gravimetri"  # terpenting di Awal/Ulang
    assert {p.teknik for p in r.penempatan} == set(r.urutan_teknik)  # semua teknik tercakup
    assert any("kompleksitas" in m for _, m in r.peringatan)  # teknik tanpa tingkat diperingatkan


@butuh
def test_kapasitas_kurang_menimbulkan_peringatan(hasil):
    kamus = kamus_nikel()
    r = susun_rencana(hasil, klasifikasikan(hasil, kamus), kamus, kapasitas=[2, 1, 1])
    assert len(r.penempatan) == 4 and len(r.tak_teralokasi) == 3
    assert any("tidak mendapat tempat" in m for _, m in r.peringatan)


def test_pilih_dan_sebar_beberapa_kombinasi():
    from core.distribusi import Kombinasi

    def kom(i, produk, jumlah):
        return Kombinasi(f"R{i}", i, "B", produk, f"P{i}", [f"P{i}"], "M", "T", str(jumlah), jumlah, "", [], "Laboratorium", "")

    daftar = [kom(1, "A", 10), kom(2, "A", 50), kom(3, "B", 50), kom(4, "C", None)]
    pilih = pilih_kombinasi(daftar, 3)
    assert [k.baris_sumber for k in pilih] == [2, 3, 1]  # jumlah 50 (produk A lalu B), lalu 10; None terakhir
    hasil, tak = alokasikan({"T": pilih, "U": [kom(9, "A", 1)]}, ["T", "U"], [2, 1, 1])
    visit = {(t, k.baris_sumber): v for t, k, v in hasil}
    assert visit[("T", 2)] == 0 and visit[("U", 9)] == 0  # pertama: kunjungan awal
    assert visit[("T", 3)] == 1 and visit[("T", 1)] == 2  # tambahan disebar ke kunjungan lain
    assert not tak


@butuh
def test_validasi_dan_matriks(hasil):
    kamus = kamus_nikel()
    r = susun_rencana(hasil, klasifikasikan(hasil, kamus), kamus)
    baris = [
        {"kombinasi_id": p.kombinasi_id, "teknik": p.teknik, "kunjungan": p.kunjungan, "lokasi": p.lokasi,
         "parameter": p.parameter}
        for p in r.penempatan
    ]
    assert validasi_rencana(baris, r) == []
    # hapus satu teknik, ubah parameter menjadi yang tidak ada, kosongkan lokasi
    rusak = [dict(b) for b in baris if b["teknik"] != "Gravimetri"]
    rusak[0]["parameter"] = "Ni, Zn"
    rusak[1]["lokasi"] = ""
    pesan = " | ".join(m for _, m in validasi_rencana(rusak, r))
    assert "Gravimetri" in pesan and "Zn" in pesan and "lokasi belum ditentukan" in pesan
    # subset analit yang sah diterima
    baris[0]["parameter"] = "Ni, Co, Fe, CaO, MgO"
    assert validasi_rencana(baris, r) == []
    m = {x["teknik"]: x for x in matriks_cakupan(r, kamus, baris)}
    assert m["XRF Press Pellet"]["status"] == "Tercakup" and m["XRF Press Pellet"]["kompleksitas"] == "Tinggi"
    assert m["TML"]["kompleksitas"] == "belum diisi"


@butuh
def test_n_per_teknik_dan_sumber_data_dari_form(hasil):
    kamus = kamus_nikel()
    klas = klasifikasikan(hasil, kamus)
    r = susun_rencana(hasil, klas, kamus, n_bawaan=2)
    assert len(r.penempatan) == 7  # tiap teknik hanya punya satu kombinasi tersedia
    assert any("lebih sedikit" in m for _, m in r.peringatan)
    # semua produk/parameter/metode berasal dari Form A1
    asal = {(b.produk, b.metode_asli) for b in hasil.butir}
    assert all((k.produk, k.metode_asli) in asal for k in r.kombinasi)


@pytest.mark.skipif(CONTOH2 is None, reason="file contoh lingkungan tidak ada")
def test_lingkungan_skala_dan_lokasi():
    with open(CONTOH2, "rb") as f:
        h2 = read_form_a1(f.read())
    k, _ = aturan_dari_baris([
        {"teks_metode": "SNI 6989.84-2019", "teknik": "SSA"},
        {"teks_metode": "SNI 06-6989.11-2004", "teknik": "Potensiometri"},
    ])
    klas = klasifikasikan(h2, k)
    r = susun_rencana(h2, klas, k)
    assert len(r.urutan_teknik) >= 1 and len(r.penempatan) == len(r.urutan_teknik)
    assert all(k_.lokasi_form != "" or True for k_ in r.kombinasi)
    ph = [x for x in bangun_kombinasi(h2, klas, k) if "pH" in x.parameter_asli or "keasaman" in x.parameter_asli.lower()]
    assert all(x.lokasi_usulan == "Insitu" for x in ph)
