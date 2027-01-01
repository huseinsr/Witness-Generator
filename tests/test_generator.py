"""Uji Tahap 4 (pengisi template Form Witness)."""
import io
import os
import shutil
import subprocess

import pytest
from openpyxl import Workbook, load_workbook

from core.distribusi import KUNJUNGAN, susun_rencana
from core.generator import GeneratorError, buat_form_witness, siapkan_baris_cetak, teks_tanggal
from core.klasifikasi import InfoTeknik, aturan_dari_baris, klasifikasikan
from core.reader import read_form_a1

TEMPLATE = "data/Form_Witness.xlsx"
LOKASI = [os.environ.get("FORM_A1_CONTOH", ""), "contoh/form_A1.xlsx", "/mnt/project/form_A1.xlsx"]
CONTOH = next((p for p in LOKASI if p and os.path.exists(p)), None)
butuh = pytest.mark.skipif(CONTOH is None, reason="file contoh tidak ada")
XRF = "IKL-7.2.1.1 (XRF Press Pellet Method & Fuse Bead Method)"


def baris(kunjungan, parameter="P", metode="M", lokasi="Laboratorium", bidang="Kimia", produk="Air", teknik="T"):
    return {"kunjungan": kunjungan, "bidang": bidang, "produk": produk, "lokasi": lokasi, "parameter": parameter,
            "metode": metode, "teknik": teknik, "baris_sumber": 1}


def muat(data):
    return load_workbook(io.BytesIO(data)).active


def template_bytes():
    with open(TEMPLATE, "rb") as f:
        return f.read()


def bagian(ws):
    """{label bagian: [baris data]} dan {label: baris band}."""
    hasil, band = {}, {}
    kini = None
    for r in range(6, ws.max_row + 1):
        b = ws.cell(r, 2).value
        if b and str(b).strip().lower().startswith(("asesmen", "survailen", "witness tambahan")):
            kini = str(b).strip()
            hasil[kini], band[kini] = [], r
        elif kini and ws.cell(r, 3).value is not None and ws.cell(r, 1).value in (None, ""):
            hasil[kini].append(r)
    return hasil, band


def test_struktur_dan_isi():
    data = [baris(KUNJUNGAN[0], "Sampling Mineral", "JIS", "Insitu", "Sampling", "Mineral/Nikel"),
            baris(KUNJUNGAN[0], "Ni, Co", "XRF"), baris(KUNJUNGAN[1], "LOI", "Grav"),
            baris(KUNJUNGAN[2], "TML", "TML"), baris(KUNJUNGAN[2], "Moisture", "JIS")]
    ws = muat(buat_form_witness(template_bytes(), data, "Desember 2026"))
    asli = load_workbook(TEMPLATE).active
    for r in range(1, 4):  # header tidak berubah
        assert [ws.cell(r, c).value for c in range(1, 15)] == [asli.cell(r, c).value for c in range(1, 15)]
    assert ws["A4"].value == "Tanggal perencanaan program : Desember 2026"
    teks = {str(c.value).strip() for row in ws.iter_rows() for c in row if c.value}
    assert "Kesimpulan" in teks and any(t.startswith("Untuk siklus selanjutnya") for t in teks)
    isi, band = bagian(ws)
    kunci = list(isi)
    assert [len(isi[k]) for k in kunci] == [2, 0, 1, 0, 2, 0]
    assert [int(ws.cell(band[k], 1).value) for k in kunci] == [1, 2, 3, 4, 5, 6]
    r1 = isi[kunci[0]]
    assert [ws.cell(r1[0], c).value for c in range(3, 8)] == ["Sampling", "Mineral/Nikel", "Insitu", "Sampling Mineral", "JIS"]
    for k in isi:  # realisasi H-N kosong
        for r in isi[k]:
            assert all(ws.cell(r, c).value is None for c in range(8, 15))
    semua = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    assert "Moisture Content (kadar Air)" not in semua and "Insitu/lab" not in semua  # baris contoh lama hilang


def test_gabungan_dropdown_dan_posisi():
    data = [baris(KUNJUNGAN[0]) for _ in range(7)] + [baris(KUNJUNGAN[1])] * 3
    ws = muat(buat_form_witness(template_bytes(), data, "Januari 2027"))
    isi, band = bagian(ws)
    kunci = list(isi)
    gabungan = {str(m) for m in ws.merged_cells.ranges}
    a0 = band[kunci[0]]
    assert f"A{a0}:A{a0 + 7}" in gabungan and f"B{a0}:N{a0}" in gabungan
    tambahan = band[kunci[1]]
    assert f"B{tambahan}:M{tambahan}" in gabungan and tambahan == a0 + 8
    dv = ws.data_validations.dataValidation
    assert len(dv) == 1
    sel = {f"E{r}" for rng in dv[0].sqref.ranges for r, c in rng.cells if c == 5}
    for k in isi:
        for r in isi[k]:
            assert f"E{r}" in sel
    kes = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "Kesimpulan")
    assert f"A{kes}:N{kes}" in gabungan and kes > band[kunci[-1]]
    assert all(ws.row_dimensions[r].height >= 50 for k in isi for r in isi[k])


def test_kunjungan_kosong_dan_jumlah_besar():
    ws = muat(buat_form_witness(template_bytes(), [baris(KUNJUNGAN[2])] * 40, "Maret 2027"))
    isi, _ = bagian(ws)
    assert [len(isi[k]) for k in isi] == [0, 0, 0, 0, 40, 0]
    ws2 = muat(buat_form_witness(template_bytes(), [], "Maret 2027"))  # tanpa witness tetap valid
    assert [len(v) for v in bagian(ws2)[0].values()] == [0] * 6


def test_label_asesmen():
    ws = muat(buat_form_witness(template_bytes(), [baris(KUNJUNGAN[0])], "X", label_asesmen="Asesmen Awal/Ulang"))
    assert ws["B6"].value == "Asesmen Awal/Ulang"


def test_pesan_galat_template():
    with pytest.raises(GeneratorError, match="tidak dapat dibaca"):
        buat_form_witness(b"bukan excel", [], "X")
    wb = Workbook()
    wb.active.title = "Form Witness"
    buf = io.BytesIO()
    wb.save(buf)
    with pytest.raises(GeneratorError, match="tidak dikenali"):
        buat_form_witness(buf.getvalue(), [], "X")


def test_teks_tanggal():
    assert teks_tanggal(12, 2026) == "Desember 2026" and teks_tanggal(1, 2027) == "Januari 2027"


@butuh
def test_alur_penuh_dengan_aturan_bidang_dan_teknik_ganda():
    kamus, _ = aturan_dari_baris([
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Moisture", "teknik": "Moisture Content"},
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Sampling", "teknik": "Sampling Mineral"},
        {"teks_metode": "JIS M 8109-1996", "konteks_parameter": "Preparasi", "teknik": "Preparasi Mineral"},
        {"teks_metode": XRF, "teknik": "XRF Press Pellet; XRF Fuse Bead"},
        {"teks_metode": "IKL-7.2.1.2 (Gravimetri)", "teknik": "Gravimetri"},
        {"teks_metode": "IKL-7.2.1.7 Pengujian TML", "teknik": "TML"},
    ])
    kamus.daftar_teknik = [InfoTeknik("XRF Press Pellet", "Tinggi"), InfoTeknik("XRF Fuse Bead", "Tinggi")]
    with open(CONTOH, "rb") as f:
        hasil = read_form_a1(f.read())
    klas = klasifikasikan(hasil, kamus)
    r = susun_rencana(hasil, klas, kamus)
    kom = {(k.kombinasi_id, k.teknik.casefold()): k for k in r.kombinasi}
    akhir = [{"kombinasi_id": p.kombinasi_id, "teknik": p.teknik, "kunjungan": p.kunjungan, "lokasi": p.lokasi,
              "parameter": p.parameter} for p in r.penempatan]
    cetak = siapkan_baris_cetak(akhir, kom)
    per = {c["teknik"]: c for c in cetak}
    assert per["Sampling Mineral"]["bidang"] == "Sampling" and per["Preparasi Mineral"]["bidang"] == "Preparasi"
    assert per["Moisture Content"]["bidang"] == "Fisika/Kimia" and per["Moisture Content"]["produk"] == "Nikel"
    assert per["XRF Press Pellet"]["metode"].endswith("[Teknik: XRF Press Pellet]")
    assert per["XRF Fuse Bead"]["metode"].endswith("[Teknik: XRF Fuse Bead]")
    assert "[Teknik" not in per["Gravimetri"]["metode"]  # hanya bila ada witness lain dari baris yang sama
    ws = muat(buat_form_witness(template_bytes(), cetak, "Desember 2026"))
    isi, _ = bagian(ws)
    assert sum(len(v) for v in isi.values()) == len(r.penempatan) == 7
    produk = {ws.cell(rr, 4).value for v in isi.values() for rr in v}
    assert produk == {b.produk for b in hasil.butir}  # produk hanya dari Form A1


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice tidak ada")
def test_file_bisa_dibuka_libreoffice(tmp_path):
    data = [baris(KUNJUNGAN[i % 3], parameter="Ni, Co, Fe, CaO, MgO, SiO2, Al2O3, Cr2O3", metode=XRF) for i in range(12)]
    berkas = tmp_path / "keluaran.xlsx"
    berkas.write_bytes(buat_form_witness(template_bytes(), data, "Desember 2026"))
    hasil = subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(tmp_path), str(berkas)],
                           capture_output=True, timeout=180)
    assert (tmp_path / "keluaran.pdf").exists(), hasil.stderr


def test_teks_panjang_dibungkus():
    panjang = "Air Sungai dan sejenisnya (Air Muara, Mata Air, Air Danau, dan sejenisnya) " * 2
    ws = muat(buat_form_witness(template_bytes(), [baris(KUNJUNGAN[0], produk=panjang, parameter="A, " * 30)], "X"))
    isi, _ = bagian(ws)
    r = next(iter(isi.values()))[0]
    assert all(ws.cell(r, c).alignment.wrap_text for c in range(3, 8))
    assert ws.row_dimensions[r].height > 50.5  # teks panjang -> baris lebih tinggi


def test_paket_tidak_memuat_tautan_eksternal_dan_nama_sisa():
    """Penyebab file tidak bisa dibuka di Excel: tautan eksternal sisa template dan definedNames bermasalah."""
    from core.generator import periksa_paket
    data = buat_form_witness(template_bytes(), [baris(KUNJUNGAN[0]), baris(KUNJUNGAN[1])], "Desember 2026")
    assert periksa_paket(data) == []
    import zipfile
    z = zipfile.ZipFile(io.BytesIO(data))
    assert not [n for n in z.namelist() if "externalLink" in n]
    wbx = z.read("xl/workbook.xml").decode("utf-8")
    assert "externalReference" not in wbx and "definedName" not in wbx and "#REF!" not in wbx


def test_kotak_teks_petunjuk_template_dipertahankan_dan_ikut_bergeser():
    import re
    import zipfile
    from core.generator import periksa_paket

    def baris_kotak(data):
        z = zipfile.ZipFile(io.BytesIO(data))
        nama = [n for n in z.namelist() if n.startswith("xl/drawings/") and n.endswith(".xml")]
        assert len(nama) == 1
        xml = z.read(nama[0]).decode("utf-8")
        assert "Petunjuk pengisian witness Plan" in xml and "<xdr:sp" in xml
        return int(re.search(r"<xdr:from>.*?<xdr:row>(\d+)</xdr:row>", xml, re.S).group(1))

    sedikit = buat_form_witness(template_bytes(), [baris(KUNJUNGAN[0])], "X")
    banyak = buat_form_witness(template_bytes(), [baris(KUNJUNGAN[i % 3]) for i in range(30)], "X")
    assert periksa_paket(sedikit) == [] and periksa_paket(banyak) == []
    # kotak teks berada di bawah blok Kesimpulan; makin banyak baris data, makin ke bawah posisinya
    assert baris_kotak(banyak) - baris_kotak(sedikit) == 29 and baris_kotak(sedikit) >= 13
    ws = muat(banyak)
    kes = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "Kesimpulan")
    assert baris_kotak(banyak) + 1 > kes  # tetap di bawah judul Kesimpulan


def test_periksa_paket_menangkap_masalah():
    from core.generator import periksa_paket
    assert periksa_paket(b"bukan zip")  # arsip rusak
    assert periksa_paket(template_bytes())  # template asli memuat tautan eksternal sehingga ditandai
