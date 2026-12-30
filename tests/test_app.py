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


def test_tampilan_distribusi_dengan_kamus(tmp_path):
    """Kamus berisi aturan dan tingkat kompleksitas -> tab Distribusi Witness menampilkan rencana."""
    if CONTOH is None:
        return
    import json
    kamus = {
        "versi": 2,
        "aturan": [
            {"id": "K001", "teks_metode": "JIS M 8109-1996", "konteks_parameter": "Moisture", "teknik": ["Moisture Content"]},
            {"id": "K002", "teks_metode": "JIS M 8109-1996", "konteks_parameter": "Sampling", "teknik": ["Sampling Mineral"]},
            {"id": "K003", "teks_metode": "JIS M 8109-1996", "konteks_parameter": "Preparasi", "teknik": ["Preparasi Mineral"]},
            {"id": "K004", "teks_metode": "IKL-7.2.1.1 (XRF Press Pellet Method & Fuse Bead Method)",
             "teknik": ["XRF Press Pellet", "XRF Fuse Bead"]},
            {"id": "K005", "teks_metode": "IKL-7.2.1.2 (Gravimetri)", "teknik": ["Gravimetri"]},
            {"id": "K006", "teks_metode": "IKL-7.2.1.7 Pengujian TML", "teknik": ["TML"]},
        ],
        "daftar_teknik": [{"nama": "XRF Press Pellet", "kompleksitas": "Tinggi"},
                          {"nama": "XRF Fuse Bead", "kompleksitas": "Tinggi"}],
        "kata_kunci_insitu": ["sampling", "suhu", "pH"],
    }
    berkas = tmp_path / "kamus.json"
    berkas.write_text(json.dumps(kamus), encoding="utf-8")
    skrip = SKRIP.format(akar=str(AKAR), nama="form_A1.xlsx", isi=f"return open({CONTOH!r}, 'rb').read()")
    skrip = skrip.replace("import app\n", f"import app\nfrom pathlib import Path\napp.BERKAS_KAMUS = Path({str(berkas)!r})\n")
    at = AppTest.from_string(skrip).run(timeout=90)
    assert not at.exception, at.exception
    nilai = [m.value for m in at.metric]
    assert nilai[4:9] == ["13", "13", "0", "0", "7"]  # semua butir Teridentifikasi, 7 teknik berbeda
    # metrik distribusi: 3 kunjungan + teknik tercakup (7 witness: 3, 2, 2)
    assert nilai[9:13] == ["3", "2", "2", "7 / 7"]
    assert any("disetujui" in b.label.lower() or "Setujui" in b.label for b in at.button)
    assert any("Pemeriksaan lolos" in s.value for s in at.success)
