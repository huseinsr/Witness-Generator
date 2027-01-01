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


def test_tab_buat_form_witness(tmp_path):
    """Setelah rencana disetujui, tab Buat Form Witness menampilkan pratinjau dan tombol unduh."""
    if CONTOH is None:
        return
    import json
    from core.distribusi import susun_rencana
    from core.klasifikasi import Kamus, klasifikasikan
    from core.reader import read_form_a1

    kamus_json = {
        "versi": 2,
        "aturan": [
            {"id": "K001", "teks_metode": "JIS M 8109-1996", "konteks_parameter": "Moisture", "teknik": ["Moisture Content"]},
            {"id": "K002", "teks_metode": "JIS M 8109-1996", "konteks_parameter": "Sampling", "teknik": ["Sampling Mineral"]},
            {"id": "K003", "teks_metode": "IKL-7.2.1.1 (XRF Press Pellet Method & Fuse Bead Method)",
             "teknik": ["XRF Press Pellet", "XRF Fuse Bead"]},
        ],
        "daftar_teknik": [], "kata_kunci_insitu": ["sampling"],
    }
    berkas = tmp_path / "kamus.json"
    berkas.write_text(json.dumps(kamus_json), encoding="utf-8")
    skrip = SKRIP.format(akar=str(AKAR), nama="form_A1.xlsx", isi=f"return open({CONTOH!r}, 'rb').read()")
    skrip = skrip.replace("import app\n", f"import app\nfrom pathlib import Path\napp.BERKAS_KAMUS = Path({str(berkas)!r})\n")
    at = AppTest.from_string(skrip).run(timeout=90)
    assert not at.exception, at.exception
    assert any("Rencana belum disetujui" in i.value for i in at.info)  # belum ada persetujuan

    # siapkan rencana yang sama seperti yang akan dibuat aplikasi, lalu setujui
    kamus = Kamus.dari_json(berkas.read_text(encoding="utf-8"))
    hasil = read_form_a1(open(CONTOH, "rb").read())
    rencana = susun_rencana(hasil, klasifikasikan(hasil, kamus), kamus)
    akhir = [{"kombinasi_id": p.kombinasi_id, "teknik": p.teknik, "kunjungan": p.kunjungan, "lokasi": p.lokasi,
              "parameter": p.parameter} for p in rencana.penempatan]
    at.session_state["rencana_disetujui"] = {"cuplikan": "x", "baris": akhir, "kapasitas": [0, 0, 0]}
    at.run(timeout=90)
    assert not at.exception, at.exception
    assert not any("Rencana belum disetujui" in i.value for i in at.info)
    assert [b.label for b in at.get("download_button")].count("Unduh Form Witness (.xlsx)") == 1
    assert not at.error, [e.value for e in at.error]


def _app_dengan_kamus(tmp_path):
    import json
    kamus = {
        "versi": 2,
        "aturan": [
            {"id": "K001", "teks_metode": "JIS M 8109-1996", "konteks_parameter": "Moisture", "teknik": ["Moisture Content"]},
            {"id": "K002", "teks_metode": "JIS M 8109-1996", "konteks_parameter": "Sampling", "teknik": ["Sampling Mineral"]},
            {"id": "K003", "teks_metode": "IKL-7.2.1.1 (XRF Press Pellet Method & Fuse Bead Method)",
             "teknik": ["XRF Press Pellet", "XRF Fuse Bead"]},
            {"id": "K004", "teks_metode": "IKL-7.2.1.2 (Gravimetri)", "teknik": ["Gravimetri"]},
        ],
        "daftar_teknik": [], "kata_kunci_insitu": ["sampling"],
    }
    berkas = tmp_path / "kamus.json"
    berkas.write_text(json.dumps(kamus), encoding="utf-8")
    skrip = SKRIP.format(akar=str(AKAR), nama="form_A1.xlsx", isi=f"return open({CONTOH!r}, 'rb').read()")
    skrip = skrip.replace("import app\n", f"import app\nfrom pathlib import Path\napp.BERKAS_KAMUS = Path({str(berkas)!r})\n")
    return AppTest.from_string(skrip)


def test_pindah_witness_antar_kunjungan(tmp_path):
    """Panel 'Pindahkan witness' memindahkan witness dari Asesmen Awal/Ulang ke Survailen 2."""
    if CONTOH is None:
        return
    at = _app_dengan_kamus(tmp_path).run(timeout=90)
    assert not at.exception, at.exception

    def per_kunjungan():
        nilai = {m.label: m.value for m in at.metric if m.label in ("Asesmen Awal/Ulang", "Survailen 1", "Survailen 2")}
        return [int(nilai["Asesmen Awal/Ulang"]), int(nilai["Survailen 1"]), int(nilai["Survailen 2"])]

    sebelum = per_kunjungan()
    pilih = at.multiselect(key="pindah_pilih_0")
    awal = [o for o in pilih.options if o.startswith("Asesmen Awal/Ulang")]
    assert awal, pilih.options
    pilih.set_value([awal[0]])
    at.selectbox(key="pindah_tujuan").set_value("Survailen 2")
    at.run(timeout=90)  # memilih witness memicu rerun sehingga tombol Pindahkan aktif
    at.button(key="pindah_tombol").click()
    at.run(timeout=90)
    assert not at.exception, at.exception
    sesudah = per_kunjungan()
    assert sesudah[0] == sebelum[0] - 1 and sesudah[2] == sebelum[2] + 1 and sum(sesudah) == sum(sebelum)
    assert any("dipindahkan ke Survailen 2" in s.value for s in at.success)
    assert at.session_state["rencana_koreksi"]  # tersimpan sebagai koreksi pengguna
