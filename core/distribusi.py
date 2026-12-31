"""Tahap 3 - Witness Distribution Engine.

Modul ini TIDAK bergantung pada Streamlit.

Keputusan yang disepakati dengan pengguna (semuanya usulan yang dapat diubah di layar review):
- Hanya butir berstatus Teridentifikasi (Tahap 2) yang didistribusikan. Satu "kombinasi" adalah
  satu baris parameter di Form A1 (produk + parameter + metode) untuk satu teknik; analit hasil
  pemecahan dari baris yang sama dan teknik yang sama digabung dalam satu kombinasi.
- Per teknik dipilih sejumlah kombinasi wakil (bawaan 1, dapat diatur per teknik). Prioritas pemilihan:
  jumlah pekerjaan per tahun terbanyak, lalu variasi produk/matriks; sisanya dipilih manual.
- Urutan teknik: kompleksitas yang diisi pengguna di kamus (Tinggi > Sedang > Rendah > belum diisi),
  lalu total jumlah pekerjaan. Teknik terpenting ditempatkan lebih dulu di Asesmen Awal/Ulang.
- Jumlah witness per kunjungan diusulkan hampir rata (sisa ke kunjungan lebih awal); dapat diubah.
- Beberapa kombinasi dari satu teknik diusulkan tersebar ke kunjungan yang berbeda.
- Lokasi: Insitu bila nama parameter memuat kata kunci Insitu di kamus (mis. sampling) atau kolom lokasi
  di Form A1 menyebut insitu/onsite/lapangan; selain itu Laboratorium.
- Witness tambahan TIDAK dibuat otomatis (diisi manual oleh pengguna).
"""
from __future__ import annotations

import hashlib
import re
from dataclasses import dataclass, field
from typing import Optional

from core.klasifikasi import TERIDENTIFIKASI, TINGKAT_KOMPLEKSITAS, Kamus, norm, rapikan
from core.reader import pecah_analit

KUNJUNGAN = ["Asesmen Awal/Ulang", "Survailen 1", "Survailen 2"]
LOKASI = ["Laboratorium", "Insitu"]
POLA_LOKASI_FORM = re.compile(r"in\s*-?\s*situ|on\s*-?\s*site|lapangan", re.IGNORECASE)

PERLU_REVIEW = "Perlu review"
INFO = "Info"
GALAT = "Galat"  # menghalangi persetujuan dan pembuatan file


# ------------------------------------------------------------------------- pembantu


def angka_pertama(teks: str) -> Optional[float]:
    """Angka pertama pada teks jumlah pekerjaan ('23 pengujian' -> 23, '1.157 Tongkang' -> 1157)."""
    m = re.search(r"\d+(?:[.,]\d+)*", teks or "")
    if not m:
        return None
    token = m.group(0)
    if re.fullmatch(r"\d{1,3}(?:\.\d{3})+", token):  # pemisah ribuan gaya Indonesia
        token = token.replace(".", "")
    elif re.fullmatch(r"\d{1,3}(?:,\d{3})+", token):
        token = token.replace(",", "")
    else:
        token = token.replace(",", ".")
    try:
        return float(token)
    except ValueError:
        return None


def kata_kunci_cocok(teks: str, kata_kunci: list) -> str:
    """Kata kunci pertama yang muncul sebagai kata utuh (tanpa membedakan huruf besar/kecil), atau ''."""
    for kk in kata_kunci:
        kk = rapikan(kk)
        if kk and re.search(r"(?<!\w)" + re.escape(kk) + r"(?!\w)", teks or "", flags=re.IGNORECASE):
            return kk
    return ""


def usulkan_lokasi(parameter_asli: str, analit: list, lokasi_form: str, kata_kunci: list):
    """Kembalikan (lokasi, alasan)."""
    for teks in [parameter_asli] + list(analit):
        kk = kata_kunci_cocok(teks, kata_kunci)
        if kk:
            return "Insitu", f'parameter memuat kata kunci "{kk}"'
    if lokasi_form and POLA_LOKASI_FORM.search(lokasi_form):
        return "Insitu", f'kolom lokasi di Form A1: "{rapikan(lokasi_form)[:60]}"'
    return "Laboratorium", "bawaan (tidak ada kata kunci Insitu)"


# ------------------------------------------------------------------------ kombinasi


@dataclass
class Kombinasi:
    kombinasi_id: str
    baris_sumber: int
    bidang: str
    produk: str
    parameter_asli: str
    analit: list
    metode_asli: str
    teknik: str
    jumlah_teks: str
    jumlah: Optional[float]
    lokasi_form: str
    scope_ids: list
    lokasi_usulan: str
    alasan_lokasi: str


def id_kombinasi(baris_sumber: int, teknik: str) -> str:
    return f"R{baris_sumber}-{hashlib.md5(norm(teknik).encode('utf-8')).hexdigest()[:6]}"


def bangun_kombinasi(hasil, klas: list, kamus: Kamus) -> list:
    """Satu Kombinasi per (baris parameter di Form A1, teknik) untuk butir yang Teridentifikasi."""
    butir_menurut_id = {b.scope_id: b for b in hasil.butir}
    kelompok: dict = {}
    for k in klas:
        if k.status != TERIDENTIFIKASI:
            continue
        b = butir_menurut_id[k.scope_id]
        for t in k.teknik:
            kunci = (b.baris_sumber, norm(t))
            kom = kelompok.get(kunci)
            if kom is None:
                lokasi, alasan = "", ""
                kom = Kombinasi(
                    kombinasi_id=id_kombinasi(b.baris_sumber, t), baris_sumber=b.baris_sumber, bidang=b.bidang,
                    produk=b.produk, parameter_asli=b.parameter_asli, analit=[], metode_asli=b.metode_asli, teknik=t,
                    jumlah_teks=b.jumlah_pekerjaan, jumlah=angka_pertama(b.jumlah_pekerjaan),
                    lokasi_form=b.lokasi_form, scope_ids=[], lokasi_usulan=lokasi, alasan_lokasi=alasan,
                )
                kelompok[kunci] = kom
            kom.analit.append(b.parameter)
            kom.scope_ids.append(b.scope_id)
    hasil_kombinasi = list(kelompok.values())
    for kom in hasil_kombinasi:
        kom.lokasi_usulan, kom.alasan_lokasi = usulkan_lokasi(
            kom.parameter_asli, kom.analit, kom.lokasi_form, kamus.kata_kunci_insitu
        )
    return hasil_kombinasi


def kombinasi_per_teknik(kombinasi: list) -> dict:
    """{nama teknik (tampilan): [Kombinasi]} menurut urutan kemunculan."""
    hasil: dict = {}
    nama_tampilan: dict = {}
    for k in kombinasi:
        kunci = norm(k.teknik)
        nama = nama_tampilan.setdefault(kunci, k.teknik)
        hasil.setdefault(nama, []).append(k)
    return hasil


def urutkan_teknik(per_teknik: dict, kamus: Kamus) -> list:
    """Urutan prioritas teknik: kompleksitas (Tinggi, Sedang, Rendah, belum diisi), lalu total jumlah pekerjaan."""
    urutan_tingkat = {t: i for i, t in enumerate(TINGKAT_KOMPLEKSITAS)}

    def kunci(nama: str):
        tingkat = kamus.tingkat(nama)
        total = sum(k.jumlah for k in per_teknik[nama] if k.jumlah is not None)
        return (urutan_tingkat.get(tingkat, len(urutan_tingkat)), -total, norm(nama))

    return sorted(per_teknik, key=kunci)


def pilih_kombinasi(daftar: list, n: int) -> list:
    """Pilih n kombinasi wakil: jumlah pekerjaan terbanyak lebih dulu (yang tidak diketahui di akhir);
    pada jumlah yang sama, produk yang belum terpilih diutamakan (variasi produk)."""
    sisa, terpilih, produk_dipilih = list(daftar), [], set()
    while sisa and len(terpilih) < max(0, n):
        sisa.sort(
            key=lambda k: (k.jumlah is None, -(k.jumlah or 0), norm(k.produk) in produk_dipilih, k.baris_sumber)
        )
        pilihan = sisa.pop(0)
        terpilih.append(pilihan)
        produk_dipilih.add(norm(pilihan.produk))
    return terpilih


def usulkan_kapasitas(total: int) -> list:
    """Hampir rata; sisa pembagian ke kunjungan yang lebih awal (10 -> [4, 3, 3])."""
    dasar, sisa = divmod(max(0, total), len(KUNJUNGAN))
    return [dasar + (1 if i < sisa else 0) for i in range(len(KUNJUNGAN))]


# ---------------------------------------------------------------------- distribusi


@dataclass
class Penempatan:
    kombinasi_id: str
    teknik: str
    kunjungan: str
    lokasi: str
    alasan_lokasi: str
    parameter: str
    sumber: str = "otomatis"  # "otomatis" atau "manual"


@dataclass
class Rencana:
    kombinasi: list
    per_teknik: dict
    urutan_teknik: list
    terpilih: dict  # {teknik: [Kombinasi]}
    kapasitas: list
    penempatan: list
    tak_teralokasi: list  # [(teknik, Kombinasi)]
    peringatan: list = field(default_factory=list)  # [(tingkat, pesan)]


def alokasikan(terpilih: dict, urutan: list, kapasitas: list):
    """Tempatkan witness ke kunjungan. Teknik terpenting lebih dulu di kunjungan paling awal yang masih punya
    kapasitas; kombinasi tambahan dari teknik yang sama diusahakan di kunjungan yang berbeda.
    Mengembalikan (daftar (teknik, Kombinasi, indeks_kunjungan), tak_teralokasi)."""
    sisa = list(kapasitas)
    dipakai = {t: set() for t in urutan}
    hasil, tak = [], []
    ronde = 0
    while True:
        ada = False
        for t in urutan:
            daftar = terpilih.get(t, [])
            if ronde >= len(daftar):
                continue
            ada = True
            kom = daftar[ronde]
            tersedia = [i for i in range(len(sisa)) if sisa[i] > 0]
            if not tersedia:
                tak.append((t, kom))
                continue
            pilihan = [i for i in tersedia if i not in dipakai[t]] or tersedia
            v = pilihan[0]
            sisa[v] -= 1
            dipakai[t].add(v)
            hasil.append((t, kom, v))
        if not ada:
            break
        ronde += 1
    posisi = {t: i for i, t in enumerate(urutan)}
    hasil.sort(key=lambda x: (x[2], posisi[x[0]]))
    return hasil, tak


def susun_rencana(hasil, klas: list, kamus: Kamus, n_bawaan: int = 1, n_khusus: Optional[dict] = None,
                  kapasitas: Optional[list] = None) -> Rencana:
    n_khusus = {norm(k): v for k, v in (n_khusus or {}).items() if v}
    kombinasi = bangun_kombinasi(hasil, klas, kamus)
    per_teknik = kombinasi_per_teknik(kombinasi)
    urutan = urutkan_teknik(per_teknik, kamus)
    terpilih = {t: pilih_kombinasi(per_teknik[t], n_khusus.get(norm(t), n_bawaan)) for t in urutan}
    total = sum(len(v) for v in terpilih.values())
    kap = list(kapasitas) if kapasitas is not None else usulkan_kapasitas(total)
    tempat, tak = alokasikan(terpilih, urutan, kap)

    peringatan = []
    belum_tingkat = [t for t in urutan if not kamus.tingkat(t)]
    if belum_tingkat:
        peringatan.append(
            (PERLU_REVIEW, "Teknik belum diberi tingkat kompleksitas (ditempatkan setelah yang sudah diberi tingkat): "
             + "; ".join(belum_tingkat))
        )
    tanpa_jumlah = [t for t in urutan if any(k.jumlah is None for k in terpilih[t])]
    if tanpa_jumlah:
        peringatan.append(
            (INFO, "Jumlah pekerjaan per tahun tidak terbaca sebagai angka pada kombinasi terpilih untuk teknik: "
             + "; ".join(tanpa_jumlah))
        )
    kurang = [t for t in urutan if len(terpilih[t]) < n_khusus.get(norm(t), n_bawaan)]
    if kurang:
        peringatan.append(
            (INFO, "Kombinasi tersedia lebih sedikit dari jumlah yang diminta untuk teknik: " + "; ".join(kurang))
        )
    if tak:
        peringatan.append(
            (PERLU_REVIEW, f"{len(tak)} witness tidak mendapat tempat karena kapasitas kunjungan kurang; "
             "tambah kapasitas atau kurangi jumlah kombinasi.")
        )
    tidak_dialokasikan = sum(1 for k in klas if k.status != TERIDENTIFIKASI)
    if tidak_dialokasikan:
        peringatan.append(
            (PERLU_REVIEW, f"{tidak_dialokasikan} butir belum Teridentifikasi dan tidak ikut didistribusikan "
             "(selesaikan di tab Klasifikasi Teknik).")
        )

    penempatan = [
        Penempatan(
            kombinasi_id=kom.kombinasi_id, teknik=t, kunjungan=KUNJUNGAN[v], lokasi=kom.lokasi_usulan,
            alasan_lokasi=kom.alasan_lokasi, parameter=", ".join(kom.analit),
        )
        for t, kom, v in tempat
    ]
    return Rencana(kombinasi, per_teknik, urutan, terpilih, kap, penempatan, tak, peringatan)


# ----------------------------------------------------------------- validasi dan matriks


def validasi_rencana(baris: list, rencana: Rencana) -> list:
    """Periksa rencana akhir (baris: dict dengan kombinasi_id, teknik, kunjungan, lokasi, parameter).
    Mengembalikan [(tingkat, pesan)]."""
    masalah = []
    kombinasi = {(k.kombinasi_id, norm(k.teknik)): k for k in rencana.kombinasi}

    terwakili = {norm(b["teknik"]) for b in baris}
    hilang = [t for t in rencana.urutan_teknik if norm(t) not in terwakili]
    if hilang:
        masalah.append((PERLU_REVIEW, "Teknik belum terwakili di ketiga kunjungan: " + "; ".join(hilang)))

    terlihat = set()
    for n, b in enumerate(baris, start=1):
        kunci = (b["kombinasi_id"], norm(b["teknik"]))
        kom = kombinasi.get(kunci)
        label = f'{rapikan(b.get("parameter", ""))[:40]} ({b["teknik"]})'
        if kom is None:
            masalah.append((GALAT, f"{label}: kombinasi tidak ditemukan di Form A1 hasil klasifikasi."))
            continue
        if kunci in terlihat:
            masalah.append((INFO, f"{label}: kombinasi yang sama muncul lebih dari sekali dalam rencana."))
        terlihat.add(kunci)
        if b.get("kunjungan") not in KUNJUNGAN:
            masalah.append((GALAT, f"{label}: kunjungan belum ditentukan."))
        if b.get("lokasi") not in LOKASI:
            masalah.append((GALAT, f"{label}: lokasi belum ditentukan (pilih Laboratorium atau Insitu)."))
        param = rapikan(b.get("parameter", ""))
        if not param:
            masalah.append((GALAT, f"{label}: parameter kosong."))
        else:
            sah = {norm(a) for a in kom.analit} | {norm(kom.parameter_asli)}
            asing = [x for x in pecah_analit(param) if norm(x) not in sah]
            if asing:
                masalah.append(
                    (GALAT, f"{label}: bagian parameter tidak ditemukan pada baris {kom.baris_sumber} Form A1: "
                     + "; ".join(asing))
                )
    return masalah


def matriks_cakupan(rencana: Rencana, kamus: Kamus, baris: list) -> list:
    """Ringkasan per teknik: ketersediaan di Form A1 dan penempatan pada rencana akhir."""
    keluaran = []
    for t in rencana.urutan_teknik:
        kom = rencana.per_teknik[t]
        penempatan = [b for b in baris if norm(b["teknik"]) == norm(t)]
        kunjungan = [kj for kj in KUNJUNGAN if any(b["kunjungan"] == kj for b in penempatan)]
        keluaran.append(
            {
                "teknik": t,
                "kompleksitas": kamus.tingkat(t) or "belum diisi",
                "kombinasi_tersedia": len(kom),
                "produk_berbeda": len({norm(k.produk) for k in kom}),
                "total_pekerjaan": sum(k.jumlah for k in kom if k.jumlah is not None),
                "contoh_parameter": [rapikan(k.parameter_asli)[:40] for k in kom[:2]],
                "terpilih": len(penempatan),
                "kunjungan": kunjungan,
                "status": "Tercakup" if penempatan else "Belum tercakup",
            }
        )
    return keluaran
