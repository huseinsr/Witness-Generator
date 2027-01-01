"""Witness Program Generator - Tahap 1 (Excel Reader) dan Tahap 2 (Klasifikasi Teknik).

File ini hanya berisi tampilan. Logika ada di core/reader.py (membaca Form A1) dan
core/klasifikasi.py (kamus dan klasifikasi teknik); penyusun tabel ada di core/tampilan.py.
"""
import datetime
import hashlib
import json
from pathlib import Path

import pandas as pd
import streamlit as st

from core.distribusi import (
    KUNJUNGAN, LOKASI, bangun_kombinasi, kombinasi_per_teknik, matriks_cakupan, susun_rencana,
    urutkan_teknik, validasi_rencana,
)
from core.generator import (
    PILIHAN_LABEL_ASESMEN, GeneratorError, buat_form_witness, siapkan_baris_cetak, teks_tanggal,
)
from core.klasifikasi import (
    BELUM, KOLOM_KAMUS, PERLU_REVIEW, TERIDENTIFIKASI, TINGKAT_KOMPLEKSITAS, Kamus, KamusError,
    aturan_dari_baris, daftar_teknik_dari_baris, kata_kunci_dari_teks, klasifikasikan,
    kelompok_perlu_klasifikasi, norm, ringkasan_klasifikasi,
)
from core.reader import ReaderError, read_form_a1
from core.tampilan import (
    KOLOM_KELOMPOK, tabel_alat, tabel_baris, tabel_butir, tabel_klasifikasi, tabel_kelompok,
    tabel_matriks, tabel_peringatan,
)

BERKAS_KAMUS = Path(__file__).parent / "data" / "kamus_teknik.json"
BERKAS_TEMPLATE = Path(__file__).parent / "data" / "Form_Witness.xlsx"


@st.cache_data(show_spinner=False)
def _baca(data: bytes, pecah: bool = True):
    try:
        return read_form_a1(data, pecah_multi_analit=pecah), None
    except ReaderError as exc:
        return None, str(exc)


def _tampil_masalah(tingkat: str, pesan: str) -> None:
    {"Galat": st.error, "Perlu review": st.warning}.get(tingkat, st.info)(pesan)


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
        tingkat_teknik=_baris_tingkat(kamus),
        kata_kunci_teks="\n".join(kamus.kata_kunci_insitu),
    )


def _baris_tingkat(kamus: Kamus) -> list:
    return [{"nama": t.nama, "kompleksitas": t.kompleksitas, "catatan": t.catatan} for t in kamus.daftar_teknik]


def _ganti_kamus(kamus: Kamus) -> None:
    """Terapkan kamus baru (hasil unggah atau penambahan aturan) dan reset semua editor kamus."""
    st.session_state.update(
        kamus_dasar=kamus.ke_baris(), kamus_aktif=kamus, kamus_versi=st.session_state["kamus_versi"] + 1,
        tingkat_teknik=_baris_tingkat(kamus), kata_kunci_teks="\n".join(kamus.kata_kunci_insitu),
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
    for m in masalah:
        st.warning(m)

    # tingkat kompleksitas per teknik (dipakai Tahap 3 untuk urutan prioritas)
    pakai = []
    for a in kamus.aturan:
        for t in a.teknik:
            if norm(t) not in {norm(x) for x in pakai}:
                pakai.append(t)
    tersimpan = {norm(r["nama"]): r for r in st.session_state["tingkat_teknik"]}
    dasar_tingkat = [
        {"nama": t, "kompleksitas": tersimpan.get(norm(t), {}).get("kompleksitas", ""),
         "catatan": tersimpan.get(norm(t), {}).get("catatan", "")}
        for t in pakai
    ]
    st.markdown("**Tingkat kompleksitas per teknik**")
    st.caption(
        "Diisi oleh Anda (Tinggi, Sedang, atau Rendah). Dipakai di Distribusi Witness: teknik dengan kompleksitas "
        "lebih tinggi ditempatkan lebih dulu di Asesmen Awal/Ulang. Daftar nama teknik mengikuti aturan di atas."
    )
    sidik_tingkat = hashlib.md5(json.dumps(dasar_tingkat, ensure_ascii=False).encode("utf-8")).hexdigest()[:10]
    tingkat_df = st.data_editor(
        pd.DataFrame(dasar_tingkat, columns=["nama", "kompleksitas", "catatan"]),
        hide_index=True, width="stretch", disabled=["nama"],
        column_config={
            "nama": st.column_config.TextColumn("Teknik"),
            "kompleksitas": st.column_config.SelectboxColumn(
                "Kompleksitas", options=TINGKAT_KOMPLEKSITAS, required=False
            ),
            "catatan": st.column_config.TextColumn("Catatan"),
        },
        key=f"tingkat_{st.session_state['kamus_versi']}_{sidik_tingkat}",
    )
    baris_tingkat = [
        {"nama": _s(r["nama"]), "kompleksitas": _s(r["kompleksitas"]), "catatan": _s(r["catatan"])}
        for r in tingkat_df.to_dict("records")
    ]
    st.session_state["tingkat_teknik"] = baris_tingkat
    kamus.daftar_teknik = [t for t in daftar_teknik_dari_baris(baris_tingkat) if t.kompleksitas or t.catatan]

    st.markdown("**Kata kunci lokasi Insitu**")
    st.caption(
        "Satu kata kunci per baris. Jika nama parameter memuat kata kunci ini (kata utuh, huruf besar/kecil tidak "
        "dibedakan), lokasi witness diusulkan Insitu; selain itu Laboratorium. Hanya usulan, bisa diubah di review."
    )
    teks_kata = st.text_area(
        "Kata kunci Insitu", value=st.session_state["kata_kunci_teks"], height=110,
        key=f"kata_kunci_{st.session_state['kamus_versi']}", label_visibility="collapsed",
    )
    st.session_state["kata_kunci_teks"] = teks_kata
    kamus.kata_kunci_insitu = kata_kunci_dari_teks(teks_kata)
    st.session_state["kamus_aktif"] = kamus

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


def _tampilkan_klasifikasi(hasil, klas) -> None:
    kamus = st.session_state["kamus_aktif"]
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
                    gabung.daftar_teknik = kamus.daftar_teknik
                    gabung.kata_kunci_insitu = kamus.kata_kunci_insitu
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



# ---------------------------------------------------------------- distribusi witness

KOLOM_EDIT = {"Kunjungan": "kunjungan", "Lokasi": "lokasi", "Parameter": "parameter", "Hapus": "hapus"}


def _kunci_witness(kombinasi_id: str, teknik: str) -> str:
    return f"{kombinasi_id}|{norm(teknik)}"


def _editor_n_khusus(per_teknik: dict, urutan: list, kamus: Kamus) -> dict:
    tersimpan = st.session_state["n_khusus"]
    kolom_n = "Jumlah (kosong = bawaan)"
    dasar = pd.DataFrame(
        [
            {"Teknik": t, "Kompleksitas": kamus.tingkat(t) or "belum diisi",
             "Kombinasi tersedia": len(per_teknik[t]), kolom_n: tersimpan.get(norm(t))}
            for t in urutan
        ]
    )
    sidik = hashlib.md5(dasar.to_json().encode("utf-8")).hexdigest()[:10]
    with st.expander("Jumlah kombinasi khusus per teknik (opsional)"):
        diedit = st.data_editor(
            dasar, hide_index=True, width="stretch", disabled=["Teknik", "Kompleksitas", "Kombinasi tersedia"],
            column_config={kolom_n: st.column_config.NumberColumn(kolom_n, min_value=1, max_value=50, step=1)},
            key=f"n_khusus_{sidik}",
        )
    hasil = {}
    for _, r in diedit.iterrows():
        v = r[kolom_n]
        if not pd.isna(v):
            hasil[norm(r["Teknik"])] = int(v)
    st.session_state["n_khusus"] = hasil
    return hasil


def _baris_dasar(rencana, kom_idx: dict, manual: list, koreksi: dict) -> list:
    baris = []
    for p in rencana.penempatan:
        kom = kom_idx[(p.kombinasi_id, norm(p.teknik))]
        baris.append(
            {"kunci": _kunci_witness(p.kombinasi_id, p.teknik), "kombinasi_id": p.kombinasi_id, "teknik": p.teknik,
             "kunjungan": p.kunjungan, "parameter": p.parameter, "lokasi": p.lokasi, "alasan": p.alasan_lokasi,
             "sumber": "otomatis", "hapus": False, "kom": kom}
        )
    ada = {b["kunci"] for b in baris}
    for m in manual:
        kunci = _kunci_witness(m["kombinasi_id"], m["teknik"])
        kom = kom_idx.get((m["kombinasi_id"], norm(m["teknik"])))
        if kom is None or kunci in ada:
            continue
        ada.add(kunci)
        baris.append(
            {"kunci": kunci, "kombinasi_id": m["kombinasi_id"], "teknik": kom.teknik, "kunjungan": m["kunjungan"],
             "parameter": ", ".join(kom.analit), "lokasi": kom.lokasi_usulan, "alasan": kom.alasan_lokasi,
             "sumber": "manual", "hapus": False, "kom": kom}
        )
    for b in baris:
        b.update(koreksi.get(b["kunci"], {}))
    baris.sort(key=lambda b: KUNJUNGAN.index(b["kunjungan"]) if b["kunjungan"] in KUNJUNGAN else len(KUNJUNGAN))
    return baris


def _tampilkan_distribusi(hasil, klas) -> None:
    kamus = st.session_state["kamus_aktif"]
    kombinasi = bangun_kombinasi(hasil, klas, kamus)
    if not kombinasi:
        st.info("Belum ada butir berstatus Teridentifikasi. Lengkapi dulu di tab Klasifikasi Teknik dan Kamus Teknik.")
        return
    per_teknik = kombinasi_per_teknik(kombinasi)
    urutan = urutkan_teknik(per_teknik, kamus)

    st.markdown("**1. Pengaturan**")
    st.caption(
        "Semua isian di bawah adalah usulan yang bisa Anda ubah. Teknik diurutkan menurut kompleksitas (Kamus Teknik) "
        "lalu jumlah pekerjaan; teknik terpenting ditempatkan lebih dulu di Asesmen Awal/Ulang. Witness tambahan "
        "tidak dibuat otomatis."
    )
    n_bawaan = int(st.number_input("Jumlah kombinasi wakil per teknik (bawaan)", min_value=1, max_value=50, value=1, step=1, key="n_bawaan"))
    n_khusus = _editor_n_khusus(per_teknik, urutan, kamus)
    r0 = susun_rencana(hasil, klas, kamus, n_bawaan, n_khusus)
    total = sum(len(v) for v in r0.terpilih.values())
    kol = st.columns(3)
    kapasitas = [
        int(kol[i].number_input(f"Jumlah witness: {KUNJUNGAN[i]}", min_value=0, max_value=1000,
                                value=r0.kapasitas[i], step=1, key=f"kap_{i}_{total}"))
        for i in range(3)
    ]
    rencana = susun_rencana(hasil, klas, kamus, n_bawaan, n_khusus, kapasitas)
    for tingkat, pesan in rencana.peringatan:
        _tampil_masalah(tingkat, pesan)

    kom_idx = {(k.kombinasi_id, norm(k.teknik)): k for k in rencana.kombinasi}
    koreksi = st.session_state["rencana_koreksi"]
    dasar = _baris_dasar(rencana, kom_idx, st.session_state["witness_manual"], koreksi)

    st.markdown("**2. Rencana witness**")
    st.caption(
        "Tabel diurutkan menurut kunjungan. Untuk memindahkan witness ke kunjungan lain, pakai panel 'Pindahkan witness "
        "ke kunjungan lain' di bawah tabel (atau klik dua kali sel Kunjungan). Parameter boleh dikurangi menjadi sebagian "
        "analit dari baris yang sama; Lokasi bisa diubah; centang Hapus untuk mengeluarkan satu witness. "
        "Perubahan Anda tetap tersimpan selama file yang sama dipakai."
    )
    df = pd.DataFrame(
        [
            {"Kunjungan": b["kunjungan"], "Teknik": b["teknik"], "Bidang": b["kom"].bidang, "Produk": b["kom"].produk,
             "Parameter": b["parameter"], "Metode asli": " ".join(b["kom"].metode_asli.split()), "Lokasi": b["lokasi"],
             "Alasan lokasi": b["alasan"], "Kolom lokasi Form A1": b["kom"].lokasi_form,
             "Jumlah pekerjaan": " ".join(b["kom"].jumlah_teks.split()), "Sumber": b["sumber"],
             "Hapus": bool(b["hapus"]), "Kunci": b["kunci"]}
            for b in dasar
        ]
    )
    if df.empty:
        st.info("Rencana kosong. Naikkan jumlah witness per kunjungan di atas.")
        return
    sidik = hashlib.md5(df.to_json().encode("utf-8")).hexdigest()[:10]
    boleh_ubah = list(KOLOM_EDIT)
    diedit = st.data_editor(
        df, hide_index=True, width="stretch", key=f"rencana_{sidik}",
        disabled=[c for c in df.columns if c not in boleh_ubah],
        column_config={
            "Kunjungan": st.column_config.SelectboxColumn("Kunjungan", options=KUNJUNGAN, required=True),
            "Lokasi": st.column_config.SelectboxColumn("Lokasi", options=LOKASI, required=True),
            "Hapus": st.column_config.CheckboxColumn("Hapus"),
            "Kunci": None,
        },
    )
    for i in range(len(df)):  # simpan hanya sel yang Anda ubah (yang lain tetap mengikuti usulan terbaru)
        for kolom, medan in KOLOM_EDIT.items():
            baru, lama = diedit.iloc[i][kolom], df.iloc[i][kolom]
            nb, lm = (bool(baru), bool(lama)) if kolom == "Hapus" else (_s(baru), _s(lama))
            if nb != lm:
                koreksi.setdefault(df.iloc[i]["Kunci"], {})[medan] = nb

    akhir = [
        {"kombinasi_id": r["Kunci"].split("|")[0], "teknik": r["Teknik"], "kunjungan": _s(r["Kunjungan"]),
         "lokasi": _s(r["Lokasi"]), "parameter": _s(r["Parameter"])}
        for _, r in diedit.iterrows() if not bool(r["Hapus"])
    ]

    pesan_pindah = st.session_state.pop("pesan_pindah", "")
    if pesan_pindah:
        st.success(pesan_pindah)
    with st.expander("Pindahkan witness ke kunjungan lain", expanded=True):
        opsi_pindah = {}
        for _, rr in diedit.iterrows():
            if bool(rr["Hapus"]):
                continue
            label = f'{rr["Kunjungan"]} | {rr["Teknik"]} | {_s(rr["Parameter"])[:35]} | {_s(rr["Produk"])[:25]}'
            while label in opsi_pindah:
                label += " ·"
            opsi_pindah[label] = rr["Kunci"]
        versi_pindah = st.session_state.get("pindah_versi", 0)
        dipilih = st.multiselect(
            "Witness yang dipindahkan (boleh lebih dari satu)", list(opsi_pindah), key=f"pindah_pilih_{versi_pindah}"
        )
        tujuan = st.selectbox("Pindahkan ke kunjungan", KUNJUNGAN, key="pindah_tujuan")
        if st.button("Pindahkan", key="pindah_tombol", disabled=not dipilih):
            for label in dipilih:
                koreksi.setdefault(opsi_pindah[label], {})["kunjungan"] = tujuan
            st.session_state["pindah_versi"] = versi_pindah + 1
            st.session_state["pesan_pindah"] = f"{len(dipilih)} witness dipindahkan ke {tujuan}."
            st.rerun()

    with st.expander("Tambah witness manual (menambah atau mengganti kombinasi)"):
        t_pilih = st.selectbox("Teknik", urutan, key="man_teknik")
        opsi = {
            f'{k.produk.strip()} | {" ".join(k.parameter_asli.split())[:60]} | baris {k.baris_sumber}': k
            for k in per_teknik[t_pilih]
        }
        label = st.selectbox("Kombinasi produk dan parameter (dari Form A1)", list(opsi), key=f"man_kom_{norm(t_pilih)}")
        kunj = st.selectbox("Kunjungan", KUNJUNGAN, key="man_kunjungan")
        if st.button("Tambahkan ke rencana"):
            kom = opsi[label]
            kunci = _kunci_witness(kom.kombinasi_id, kom.teknik)
            if kunci in {b["kunci"] for b in dasar}:
                st.info("Kombinasi itu sudah ada di rencana. Hilangkan centang Hapus jika sebelumnya dikeluarkan.")
            else:
                st.session_state["witness_manual"].append(
                    {"kombinasi_id": kom.kombinasi_id, "teknik": kom.teknik, "kunjungan": kunj}
                )
                st.rerun()
        st.caption("Untuk mengganti kombinasi: centang Hapus pada baris lama, lalu tambahkan kombinasi baru di sini.")

    st.markdown("**3. Cakupan teknik dan pemeriksaan**")
    per_kunjungan = [sum(1 for b in akhir if b["kunjungan"] == v) for v in KUNJUNGAN]
    kk = st.columns(4)
    for i in range(3):
        kk[i].metric(KUNJUNGAN[i], per_kunjungan[i])
    kk[3].metric("Teknik tercakup", f"{len({norm(b['teknik']) for b in akhir})} / {len(urutan)}")
    st.dataframe(tabel_matriks(matriks_cakupan(rencana, kamus, akhir)), hide_index=True, width="stretch")
    masalah = validasi_rencana(akhir, rencana)
    if not masalah:
        st.success("Pemeriksaan lolos: semua teknik terwakili, lokasi terisi, dan parameter berasal dari Form A1.")
    for tingkat, pesan in masalah:
        _tampil_masalah(tingkat, pesan)
    ada_galat = any(t == "Galat" for t, _ in masalah)

    st.markdown("**4. Persetujuan**")
    cuplikan = json.dumps(akhir, sort_keys=True, ensure_ascii=False)
    disetujui = st.session_state.get("rencana_disetujui")
    if ada_galat:
        st.caption("Perbaiki dulu pesan berwarna merah di atas sebelum rencana bisa disetujui.")
    if st.button("Setujui rencana ini", type="primary", disabled=ada_galat):
        st.session_state["rencana_disetujui"] = {"cuplikan": cuplikan, "baris": akhir, "kapasitas": per_kunjungan}
        disetujui = st.session_state["rencana_disetujui"]
    if disetujui and disetujui["cuplikan"] == cuplikan:
        st.success(f"Rencana disetujui ({len(akhir)} witness). Lanjutkan di tab Buat Form Witness untuk mengunduh Excel.")
    elif disetujui:
        st.warning("Rencana berubah sejak disetujui. Tekan 'Setujui rencana ini' lagi bila sudah final.")
    if per_kunjungan and sum(per_kunjungan) and masalah:
        st.caption("Peringatan di atas tidak menghalangi persetujuan, tetapi sebaiknya ditinjau lebih dulu.")


# ------------------------------------------------------------------- buat Form Witness


def _tampilkan_pembuat(hasil, klas) -> None:
    kamus = st.session_state["kamus_aktif"]
    disetujui = st.session_state.get("rencana_disetujui")
    if not disetujui:
        st.info(
            "Rencana belum disetujui. Buka tab Distribusi Witness, periksa rencananya, lalu tekan "
            "'Setujui rencana ini'. File Form Witness hanya dibuat dari rencana yang sudah disetujui."
        )
        return
    baris = disetujui["baris"]
    st.caption(
        f"Rencana yang disetujui: {len(baris)} witness. Aplikasi mengisi hanya kolom Rencana (Bidang, Produk, Lokasi, "
        "Parameter, Metode uji). Kolom Realisasi, Witness tambahan, dan Kesimpulan dibiarkan seperti template."
    )

    rencana = susun_rencana(hasil, klas, kamus)  # hanya untuk daftar kombinasi dan teknik yang berlaku saat ini
    kom_idx = {(k.kombinasi_id, norm(k.teknik)): k for k in rencana.kombinasi}
    masalah = validasi_rencana(baris, rencana)
    for tingkat, pesan in masalah:
        _tampil_masalah(tingkat, pesan)
    if any(t == "Galat" for t, _ in masalah):
        st.error(
            "File belum bisa dibuat karena rencana tidak lagi sesuai dengan Form A1/kamus saat ini. "
            "Kembali ke tab Distribusi Witness, perbaiki, lalu setujui ulang."
        )
        return
    try:
        cetak = siapkan_baris_cetak(baris, kom_idx)
    except GeneratorError as exc:
        st.error(str(exc))
        return

    st.markdown("**Pratinjau isi Form Witness**")
    st.dataframe(
        pd.DataFrame(
            [{"Kunjungan": c["kunjungan"], "Bidang": c["bidang"], "Produk": " ".join(c["produk"].split()),
              "Lokasi": c["lokasi"], "Parameter": c["parameter"], "Metode uji": " ".join(c["metode"].split())}
             for c in cetak]
        ),
        hide_index=True, width="stretch",
    )

    k1, k2 = st.columns(2)
    hari_ini = datetime.date.today()
    tanggal = k1.text_input(
        "Tanggal perencanaan program (kapan witness plan dibuat)", value=teks_tanggal(hari_ini.month, hari_ini.year),
        key="tanggal_perencanaan",
    )
    label = k2.selectbox(
        "Label kunjungan pertama", PILIHAN_LABEL_ASESMEN, key="label_asesmen",
        help="Asesmen Awal dan Asesmen Ulang diperlakukan sama. 'Ikut template' mempertahankan tulisan di template.",
    )
    template_unggah = st.file_uploader(
        "Gunakan template Form Witness lain (opsional)", type=["xlsx"], key="template_witness",
        help="Tanpa ini, aplikasi memakai data/Form_Witness.xlsx dari repositori.",
    )
    try:
        template = template_unggah.getvalue() if template_unggah is not None else BERKAS_TEMPLATE.read_bytes()
    except OSError:
        st.error(
            "Template Form Witness tidak ditemukan di repositori (data/Form_Witness.xlsx). "
            "Unggah templatenya pada isian di atas atau tambahkan ke folder data di GitHub."
        )
        return
    try:
        data = buat_form_witness(template, cetak, tanggal.strip() or teks_tanggal(hari_ini.month, hari_ini.year), label)
    except GeneratorError as exc:
        st.error(str(exc))
        return
    st.download_button(
        "Unduh Form Witness (.xlsx)", data=data, type="primary",
        file_name=f"Form_Witness_{hari_ini.isoformat()}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.caption(
        "Bagian Witness tambahan dikosongkan untuk Anda isi manual. Periksa hasilnya di Excel sebelum dipakai, "
        "terutama tinggi baris pada teks yang panjang."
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
    for kunci, awal in (("rencana_koreksi", {}), ("witness_manual", []), ("n_khusus", {}), ("rencana_disetujui", None)):
        st.session_state.setdefault(kunci, awal)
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
        isi = file.getvalue()
        hasil, galat = _baca(isi, pecah)
        fid = hashlib.md5(isi).hexdigest() + str(pecah)
        if st.session_state.get("rencana_file_id") != fid:  # file/pengaturan baru: koreksi rencana lama tidak berlaku
            st.session_state.update(
                rencana_file_id=fid, rencana_koreksi={}, witness_manual=[], n_khusus={}, rencana_disetujui=None
            )

    tab_pratinjau, tab_klasifikasi, tab_distribusi, tab_pembuat, tab_kamus = st.tabs(
        ["Upload & Pratinjau", "Klasifikasi Teknik", "Distribusi Witness", "Buat Form Witness", "Kamus Teknik"]
    )

    with tab_kamus:  # dirender lebih dulu agar klasifikasi memakai kamus terbaru
        _tampilkan_kamus()
    klas = klasifikasikan(hasil, st.session_state["kamus_aktif"]) if hasil is not None else None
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
            _tampilkan_klasifikasi(hasil, klas)
    with tab_distribusi:
        if file is None:
            st.info("Unggah file Form A1 (.xlsx) terlebih dahulu.")
        elif galat:
            st.error(galat)
        else:
            _tampilkan_distribusi(hasil, klas)
    with tab_pembuat:
        if file is None:
            st.info("Unggah file Form A1 (.xlsx) terlebih dahulu.")
        elif galat:
            st.error(galat)
        else:
            _tampilkan_pembuat(hasil, klas)


def utama() -> None:
    st.set_page_config(page_title="Witness Program Generator", layout="wide")
    st.title("Witness Program Generator")
    st.caption(
        "Alur: unggah Form A1, klasifikasikan teknik (Kamus Teknik), atur dan setujui distribusi witness, lalu unduh "
        "Form Witness. File diproses di memori dan tidak disimpan ke disk oleh aplikasi ini."
    )
    file = st.file_uploader("Unggah Form A1 (.xlsx)", type=["xlsx"])
    halaman(file)


if __name__ == "__main__":
    utama()
