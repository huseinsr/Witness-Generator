"""Tahap 4 - Excel Generator.

Mengisi template Form Witness (bagian Rencana/Planning, kolom C-G) dari rencana witness yang sudah
disetujui. Modul ini TIDAK bergantung pada Streamlit.

Aturan yang disepakati dengan pengguna:
- Template asli dipakai sebagai dasar; header (baris di atas bagian pertama) dan blok Kesimpulan tidak diubah.
- Hanya kolom C-G (Bidang, Produk, Lokasi, Parameter, Metode uji) yang diisi. Kolom H-N (Realisasi) kosong.
- Baris contoh pada template diganti oleh rencana; jumlah baris tiap kunjungan mengikuti rencana.
- Bagian Witness tambahan dibiarkan kosong (diisi manual oleh pengguna).
- Bidang untuk teknik yang namanya diawali "Sampling" atau "Preparasi" adalah kata itu; Produk dari Form A1.
- Bila beberapa witness berasal dari baris Form A1 yang sama (beda teknik), nama teknik ditambahkan di akhir
  kolom Metode uji: "[Teknik: ...]".
"""
from __future__ import annotations

import io
import math
import posixpath
import re
import zipfile
from copy import copy
from xml.etree import ElementTree

from openpyxl import load_workbook
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.styles import Alignment, Border
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.cell_range import MultiCellRange

KUNJUNGAN = ["Asesmen Awal/Ulang", "Survailen 1", "Survailen 2"]
BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober",
         "November", "Desember"]
KOLOM_AKHIR = 14  # kolom N
TINGGI_MINIMAL = 50.5
TINGGI_MAKSIMAL = 400.0
PILIHAN_LABEL_ASESMEN = ["Ikut template", "Asesmen Awal", "Asesmen Ulang", "Asesmen Awal/Ulang"]


class GeneratorError(Exception):
    """Kesalahan yang pesannya aman ditampilkan kepada pengguna."""


def _teks(v) -> str:
    return "" if v is None else str(v)


def _norm(v) -> str:
    return " ".join(_teks(v).split()).casefold()


def teks_tanggal(bulan: int, tahun: int) -> str:
    return f"{BULAN[bulan - 1]} {tahun}"


# ------------------------------------------------------- kotak teks/gambar pada template
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
TIPE_DRAWING = NS_REL + "/drawing"
CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"


def _ambil_drawing_template(template_bytes: bytes):
    """Kembalikan isi XML drawing (kotak teks 'Petunjuk pengisian', dsb.) pada sheet pertama template, atau None.
    openpyxl membuang kotak teks saat menyimpan, jadi bagian ini disisipkan kembali setelah penyimpanan."""
    try:
        z = zipfile.ZipFile(io.BytesIO(template_bytes))
        sheet_rels = z.read("xl/worksheets/_rels/sheet1.xml.rels").decode("utf-8")
    except (KeyError, zipfile.BadZipFile):
        return None
    m = re.search(r'<Relationship[^>]*Type="[^"]*/drawing"[^>]*Target="([^"]+)"', sheet_rels) or re.search(
        r'<Relationship[^>]*Target="([^"]+)"[^>]*Type="[^"]*/drawing"', sheet_rels)
    if not m:
        return None
    path = posixpath.normpath(posixpath.join("xl/worksheets", m.group(1)))
    rels = posixpath.join(posixpath.dirname(path), "_rels", posixpath.basename(path) + ".rels")
    if rels in z.namelist():  # drawing dengan gambar/tautan lain: tidak disalin agar tidak rusak
        return None
    try:
        return z.read(path).decode("utf-8")
    except KeyError:
        return None


def _geser_drawing(xml: str, ambang_baris0: int, selisih: int) -> str:
    """Geser jangkar yang berada di blok bawah (baris >= ambang, indeks nol) sebanyak selisih baris."""
    def geser(m):
        blok = m.group(0)
        dari = re.search(r"<xdr:from>.*?<xdr:row>(\d+)</xdr:row>", blok, re.S)
        if not dari or int(dari.group(1)) < ambang_baris0:
            return blok
        return re.sub(r"(<xdr:row>)(\d+)(</xdr:row>)", lambda x: f"{x.group(1)}{int(x.group(2)) + selisih}{x.group(3)}", blok)

    return re.sub(r"<xdr:(oneCellAnchor|twoCellAnchor|absoluteAnchor)\b.*?</xdr:\1>", geser, xml, flags=re.S)


def _pasca_proses(isi_xlsx: bytes, drawing_xml) -> bytes:
    """Rapikan paket hasil openpyxl: buang elemen definedNames kosong (tidak sah menurut skema) dan, bila ada,
    sisipkan kembali kotak teks bawaan template."""
    z = zipfile.ZipFile(io.BytesIO(isi_xlsx))
    bagian = {i.filename: z.read(i.filename) for i in z.infolist()}
    urutan = [i.filename for i in z.infolist()]
    wbx = bagian["xl/workbook.xml"].decode("utf-8")
    wbx = re.sub(r"<definedNames\s*/>|<definedNames>\s*</definedNames>", "", wbx)
    bagian["xl/workbook.xml"] = wbx.encode("utf-8")
    sheet_path = "xl/worksheets/sheet1.xml"
    sheet = bagian[sheet_path].decode("utf-8")
    if not drawing_xml or "<drawing " in sheet or "<legacyDrawing" in sheet:
        keluar = io.BytesIO()
        with zipfile.ZipFile(keluar, "w", zipfile.ZIP_DEFLATED) as zo:
            for nama in urutan:
                zo.writestr(nama, bagian[nama])
        return keluar.getvalue()
    nama_drawing = "xl/drawings/drawing_template.xml"
    rels_path = "xl/worksheets/_rels/sheet1.xml.rels"
    id_rel = "rIdTemplateDrawing"
    relasi = f'<Relationship Id="{id_rel}" Type="{TIPE_DRAWING}" Target="../drawings/drawing_template.xml"/>'
    if rels_path in bagian:
        teks = bagian[rels_path].decode("utf-8")
        teks = teks.replace("</Relationships>", relasi + "</Relationships>")
    else:
        teks = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + relasi + "</Relationships>")
        urutan.append(rels_path)
    bagian[rels_path] = teks.encode("utf-8")
    elemen = f'<drawing xmlns:r="{NS_REL}" r:id="{id_rel}"/>'
    posisi = [sheet.find(t) for t in ("<legacyDrawing", "<tableParts", "<extLst") if sheet.find(t) != -1]
    titik = min(posisi) if posisi else sheet.rfind("</worksheet>")
    bagian[sheet_path] = (sheet[:titik] + elemen + sheet[titik:]).encode("utf-8")
    bagian[nama_drawing] = drawing_xml.encode("utf-8")
    urutan.append(nama_drawing)
    tipe = bagian["[Content_Types].xml"].decode("utf-8")
    if "/xl/drawings/drawing_template.xml" not in tipe:
        tipe = tipe.replace(
            "</Types>", f'<Override PartName="/xl/drawings/drawing_template.xml" ContentType="{CT_DRAWING}"/></Types>')
    bagian["[Content_Types].xml"] = tipe.encode("utf-8")
    keluar = io.BytesIO()
    with zipfile.ZipFile(keluar, "w", zipfile.ZIP_DEFLATED) as zo:
        for nama in urutan:
            zo.writestr(nama, bagian[nama])
    return keluar.getvalue()


def periksa_paket(isi_xlsx: bytes) -> list:
    """Pemeriksaan struktural file .xlsx hasil: kembalikan daftar masalah (kosong = baik).
    Memeriksa hal-hal yang biasa membuat Excel menolak membuka file: XML rusak, relasi menunjuk bagian yang tidak ada,
    tautan eksternal/nama terdefinisi sisa, dan sel gabungan yang saling tumpang tindih."""
    masalah = []
    try:
        z = zipfile.ZipFile(io.BytesIO(isi_xlsx))
    except zipfile.BadZipFile:
        return ["File bukan arsip xlsx yang valid."]
    nama = set(z.namelist())
    for n in nama:
        if n.endswith((".xml", ".rels")):
            try:
                ElementTree.fromstring(z.read(n))
            except ElementTree.ParseError as exc:
                masalah.append(f"XML rusak pada {n}: {exc}")
    for n in nama:
        if n.endswith(".rels"):
            dasar = posixpath.dirname(posixpath.dirname(n))
            for m in re.finditer(r"<Relationship\b[^>]*>", z.read(n).decode("utf-8")):
                tag = m.group(0)
                if 'TargetMode="External"' in tag:
                    masalah.append(f"Tautan eksternal tersisa pada {n}")
                    continue
                t = re.search(r'Target="([^"]+)"', tag)
                if t:
                    tujuan = t.group(1)
                    path = tujuan.lstrip("/") if tujuan.startswith("/") else posixpath.normpath(posixpath.join(dasar, tujuan))
                    if path not in nama:
                        masalah.append(f"Relasi di {n} menunjuk bagian yang tidak ada: {tujuan}")
    wbx = z.read("xl/workbook.xml").decode("utf-8") if "xl/workbook.xml" in nama else ""
    if "<externalReference" in wbx:
        masalah.append("workbook.xml masih memuat externalReference")
    if re.search(r"<definedNames\s*/>|<definedNames>\s*</definedNames>", wbx):
        masalah.append("workbook.xml memuat elemen definedNames kosong (tidak sah menurut skema)")
    if "<definedName" in wbx and re.search(r"<definedName[^>]*>[^<]*(\[\d+\]|#REF!)", wbx):
        masalah.append("workbook.xml masih memuat nama terdefinisi yang merujuk tautan eksternal atau #REF!")
    tipe = z.read("[Content_Types].xml").decode("utf-8")
    for n in nama:
        if n.endswith(".xml") and n != "[Content_Types].xml" and f'PartName="/{n}"' not in tipe and "Extension=\"xml\"" not in tipe:
            masalah.append(f"Tipe konten tidak terdaftar untuk {n}")
    for n in nama:
        if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n):
            sheet = z.read(n).decode("utf-8")
            kotak = []
            for ref in re.findall(r'<mergeCell ref="([A-Z]+\d+:[A-Z]+\d+)"', sheet):
                kotak.append(range_boundaries(ref))
            for i, a in enumerate(kotak):
                for b in kotak[i + 1:]:
                    if not (a[2] < b[0] or b[2] < a[0] or a[3] < b[1] or b[3] < a[1]):
                        masalah.append(f"Sel gabungan saling tumpang tindih pada {n}")
    return masalah


# --------------------------------------------------------------------- baris cetak


def siapkan_baris_cetak(baris_rencana: list, kombinasi_menurut_id: dict) -> list:
    """Ubah baris rencana akhir (dict: kombinasi_id, teknik, kunjungan, lokasi, parameter) menjadi baris
    yang siap dicetak ke Form Witness. kombinasi_menurut_id: {(kombinasi_id, teknik_norm): Kombinasi}."""
    hasil = []
    for b in baris_rencana:
        kom = kombinasi_menurut_id.get((b["kombinasi_id"], _norm(b["teknik"])))
        if kom is None:
            raise GeneratorError(f'Kombinasi untuk teknik "{b["teknik"]}" tidak ditemukan di Form A1 yang dibaca.')
        awal = _norm(b["teknik"])
        bidang = kom.bidang
        if awal.startswith("sampling"):
            bidang = "Sampling"
        elif awal.startswith("preparasi"):
            bidang = "Preparasi"
        hasil.append(
            {
                "kunjungan": b["kunjungan"], "bidang": bidang, "produk": kom.produk, "lokasi": b["lokasi"],
                "parameter": b["parameter"], "metode": kom.metode_asli.strip(), "teknik": b["teknik"],
                "baris_sumber": kom.baris_sumber,
            }
        )
    per_sumber: dict = {}
    for h in hasil:
        per_sumber.setdefault(h["baris_sumber"], set()).add(_norm(h["teknik"]))
    for h in hasil:  # witness dari baris Form A1 yang sama tetapi beda teknik dibedakan lewat nama teknik
        if len(per_sumber[h["baris_sumber"]]) > 1:
            h["metode"] = f'{h["metode"]} [Teknik: {h["teknik"]}]'
    return hasil


# ------------------------------------------------------------------------- template


def _jenis_band(label: str):
    n = _norm(label)
    if n.startswith("asesmen"):
        return ("asesmen", 0)
    if n.startswith("witness tambahan"):
        return ("tambahan", 0)
    m = re.match(r"survailen\s*(\d+)", n)
    if m:
        return ("survailen", int(m.group(1)))
    return None


def _baca_template(ws) -> dict:
    """Kenali struktur template: baris band tiap bagian, baris data, dan blok bawah (Kesimpulan)."""
    judul = [_norm(ws.cell(2, c).value) for c in range(3, 8)]
    harapan = ["bidang", "produk", "lokasi", "parameter", "metode"]
    if not _norm(ws.cell(1, 3).value).startswith("rencana") or any(h not in j for h, j in zip(harapan, judul)):
        raise GeneratorError(
            "Template Form Witness tidak dikenali: judul kolom Rencana (Bidang, Produk, Lokasi, Parameter, "
            "Metode uji) pada baris 1-2 tidak ditemukan."
        )
    band = []
    for r in range(3, ws.max_row + 1):
        jenis = _jenis_band(ws.cell(r, 2).value)
        if jenis:
            band.append({"baris": r, "label": _teks(ws.cell(r, 2).value), "jenis": jenis[0], "nomor": jenis[1]})
    if not band or band[0]["jenis"] != "asesmen":
        raise GeneratorError("Template Form Witness tidak dikenali: bagian 'Asesmen' tidak ditemukan.")
    nomor = {b["nomor"] for b in band if b["jenis"] == "survailen"}
    if not {1, 2} <= nomor:
        raise GeneratorError("Template Form Witness tidak dikenali: bagian 'Survailen 1' dan 'Survailen 2' harus ada.")

    for i, b in enumerate(band):
        berikut = band[i + 1]["baris"] if i + 1 < len(band) else None
        if b["jenis"] == "tambahan" or berikut is None:
            b["data"] = []
        else:
            b["data"] = list(range(b["baris"] + 1, berikut))
    baris_awal = band[0]["baris"]
    bawah_mulai = band[-1]["baris"] + 1 + len(band[-1]["data"])
    contoh = next((b["data"][0] for b in band if b["data"]), None)
    if contoh is None:
        raise GeneratorError("Template Form Witness tidak dikenali: tidak ada baris data contoh untuk ditiru formatnya.")
    return {"band": band, "baris_awal": baris_awal, "bawah_mulai": bawah_mulai, "contoh": contoh}


def _snapshot_baris(ws, r: int, lebar: int = KOLOM_AKHIR) -> dict:
    return {
        "nilai": [ws.cell(r, c).value for c in range(1, lebar + 1)],
        "gaya": [copy(ws.cell(r, c)._style) for c in range(1, lebar + 1)],
        "tinggi": ws.row_dimensions[r].height,
    }


def _tulis_snapshot(ws, r: int, snap: dict, nilai: bool = True) -> None:
    for c, gaya in enumerate(snap["gaya"], start=1):
        sel = ws.cell(r, c)
        sel._style = copy(gaya)
        if nilai:
            sel.value = snap["nilai"][c - 1]
    ws.row_dimensions[r].height = snap["tinggi"]


def _perkirakan_tinggi(ws, teks_per_kolom: dict) -> float:
    garis = 1
    for kol, teks in teks_per_kolom.items():
        lebar = ws.column_dimensions[get_column_letter(kol)].width or 10
        per_baris = max(4, int(lebar * 1.15))
        n = sum(max(1, math.ceil(len(p) / per_baris)) for p in _teks(teks).split("\n"))
        garis = max(garis, n)
    return min(TINGGI_MAKSIMAL, max(TINGGI_MINIMAL, garis * 13.2 + 6))


def _border_gabungan_a(ws, awal: int, akhir: int) -> None:
    """Border luar sel gabungan kolom A: kiri/kanan di semua baris, atas di baris pertama, bawah di baris terakhir."""
    sisi = ws.cell(awal, 1).border.left
    for rr in range(awal, akhir + 1):
        sel = ws.cell(rr, 1)
        lama = sel.border
        sel.border = Border(
            left=copy(sisi), right=copy(sisi),
            top=copy(sisi) if rr == awal else copy(lama.top),
            bottom=copy(sisi) if rr == akhir else copy(lama.bottom),
        )


def _geser_rentang(rentang: str, selisih: int) -> str:
    awal_kol, awal_baris, akhir_kol, akhir_baris = range_boundaries(rentang)
    return f"{get_column_letter(awal_kol)}{awal_baris + selisih}:{get_column_letter(akhir_kol)}{akhir_baris + selisih}"


# ----------------------------------------------------------------------- pembuatan


def buat_form_witness(template_bytes: bytes, baris_cetak: list, teks_tanggal_perencanaan: str,
                      label_asesmen: str = "Ikut template") -> bytes:
    """Isi template dengan baris_cetak (hasil siapkan_baris_cetak) dan kembalikan isi file .xlsx."""
    try:
        wb = load_workbook(io.BytesIO(template_bytes))
    except Exception as exc:
        raise GeneratorError("Template Form Witness tidak dapat dibaca. Pastikan berformat .xlsx dan tidak rusak.") from exc
    if not wb.worksheets:
        raise GeneratorError("Template Form Witness tidak memiliki worksheet.")
    ws = wb["Form Witness"] if "Form Witness" in wb.sheetnames else wb.worksheets[0]
    struktur = _baca_template(ws)
    drawing_template = _ambil_drawing_template(template_bytes)
    # tautan ke file Excel lain dan nama terdefinisi yang merujuknya (sisa file lama) dibuang agar Excel tidak menolak file
    wb._external_links = []
    for nama_def in list(wb.defined_names):
        del wb.defined_names[nama_def]
    band, baris_awal, bawah_mulai = struktur["band"], struktur["baris_awal"], struktur["bawah_mulai"]
    max_lama = ws.max_row

    # --- salinan bagian yang akan ditiru atau dipindahkan
    snap_band = [_snapshot_baris(ws, b["baris"]) for b in band]
    snap_data = _snapshot_baris(ws, struktur["contoh"])
    snap_data_a = {}  # gaya kolom A untuk baris data pertama/tengah/terakhir menurut bagian template
    for b in band:
        if b["data"]:
            snap_data_a[b["jenis"] + str(b["nomor"])] = {
                "awal": copy(ws.cell(b["data"][0], 1)._style),
                "tengah": copy(ws.cell(b["data"][min(1, len(b["data"]) - 1)], 1)._style),
                "akhir": copy(ws.cell(b["data"][-1], 1)._style),
            }
    gaya_a_umum = next(iter(snap_data_a.values()))
    band_merge = []
    for b in band:
        band_merge.append(
            [(r.min_col, r.max_col) for r in ws.merged_cells.ranges
             if r.min_row == r.max_row == b["baris"] and r.min_col >= 2]
        )
    bawah = [_snapshot_baris(ws, r) for r in range(bawah_mulai, max_lama + 1)]
    bawah_merge = [
        (r.min_col, r.min_row - bawah_mulai, r.max_col, r.max_row - bawah_mulai)
        for r in ws.merged_cells.ranges if r.min_row >= bawah_mulai
    ]
    validasi = list(ws.data_validations.dataValidation)
    dv_contoh = validasi[0] if validasi else None
    cf_lama = [(str(rng.sqref), list(aturan)) for rng, aturan in ws.conditional_formatting._cf_rules.items()]
    header_a4 = _teks(ws["A4"].value)

    # --- bersihkan area dari baris band pertama ke bawah
    for r in [r for r in ws.merged_cells.ranges if r.min_row >= baris_awal]:
        ws.unmerge_cells(str(r))
    for r in range(baris_awal, max_lama + 1):
        for c in range(1, KOLOM_AKHIR + 1):
            sel = ws.cell(r, c)
            sel.value = None
            sel._style = StyleArray()
        ws.row_dimensions[r].height = None

    # --- susun ulang bagian demi bagian
    per_kunjungan = {v: [h for h in baris_cetak if h["kunjungan"] == v] for v in KUNJUNGAN}
    r = baris_awal
    baris_e = []
    for b, sb, merges in zip(band, snap_band, band_merge):
        _tulis_snapshot(ws, r, sb)
        if b["jenis"] == "asesmen" and label_asesmen != "Ikut template":
            ws.cell(r, 2).value = label_asesmen
        for kol_awal, kol_akhir in merges:
            if kol_akhir > kol_awal:
                ws.merge_cells(start_row=r, start_column=kol_awal, end_row=r, end_column=kol_akhir)
        pasang = []
        if b["jenis"] == "asesmen":
            pasang = per_kunjungan[KUNJUNGAN[0]]
        elif b["jenis"] == "survailen":
            pasang = per_kunjungan[KUNJUNGAN[b["nomor"]]]
        band_baris = r
        r += 1
        for i, h in enumerate(pasang):
            _tulis_snapshot(ws, r, snap_data, nilai=False)
            ws.cell(r, 1).value = None
            ws.cell(r, 3).value = h["bidang"]
            ws.cell(r, 4).value = h["produk"]
            ws.cell(r, 5).value = h["lokasi"]
            ws.cell(r, 6).value = h["parameter"]
            ws.cell(r, 7).value = h["metode"]
            for kol in range(3, 8):  # teks panjang harus terbaca: bungkus baris pada kolom isian
                a = ws.cell(r, kol).alignment
                ws.cell(r, kol).alignment = Alignment(
                    horizontal=a.horizontal, vertical=a.vertical or "top", wrap_text=True, indent=a.indent
                )
            ws.row_dimensions[r].height = _perkirakan_tinggi(
                ws, {3: h["bidang"], 4: h["produk"], 6: h["parameter"], 7: h["metode"]}
            )
            gaya = snap_data_a.get(b["jenis"] + str(b["nomor"]), gaya_a_umum)
            ws.cell(r, 1)._style = copy(gaya["akhir"] if i == len(pasang) - 1 else gaya["tengah"] if i else gaya["awal"])
            baris_e.append(r)
            r += 1
        if pasang:  # nomor bagian pada kolom A digabung dari baris band sampai baris data terakhir
            ws.merge_cells(start_row=band_baris, start_column=1, end_row=r - 1, end_column=1)
            _border_gabungan_a(ws, band_baris, r - 1)

    # --- blok bawah (Kesimpulan dst.) dipindahkan apa adanya
    bawah_baru = r
    for i, sn in enumerate(bawah):
        _tulis_snapshot(ws, bawah_baru + i, sn)
    for kol_awal, baris_awal_rel, kol_akhir, baris_akhir_rel in bawah_merge:
        ws.merge_cells(start_row=bawah_baru + baris_awal_rel, start_column=kol_awal,
                       end_row=bawah_baru + baris_akhir_rel, end_column=kol_akhir)

    # --- validasi data lokasi (dropdown) untuk semua baris data
    ws.data_validations.dataValidation = []
    if dv_contoh is not None and baris_e:
        baru = copy(dv_contoh)
        baru.sqref = MultiCellRange(" ".join(f"E{x}" for x in baris_e))
        ws.add_data_validation(baru)

    # --- format bersyarat yang ada di blok bawah ikut bergeser
    selisih = bawah_baru - bawah_mulai
    ws.conditional_formatting = ConditionalFormattingList()
    for sqref, aturan_cf in cf_lama:
        geser = " ".join(_geser_rentang(x, selisih) if range_boundaries(x)[1] >= bawah_mulai else x for x in sqref.split())
        for a in aturan_cf:
            ws.conditional_formatting.add(geser, a)

    # --- tanggal perencanaan (A4)
    awalan = header_a4.split(":")[0].strip() if ":" in header_a4 else "Tanggal perencanaan program"
    ws["A4"].value = f"{awalan} : {teks_tanggal_perencanaan}"

    ws.sheet_view.topLeftCell = "A1"
    keluaran = io.BytesIO()
    wb.save(keluaran)
    hasil = keluaran.getvalue()
    # kotak teks "Petunjuk pengisian" (jika ada) disisipkan kembali dan ikut digeser bersama blok bawah
    hasil = _pasca_proses(
        hasil, _geser_drawing(drawing_template, bawah_mulai - 1, selisih) if drawing_template else None
    )
    masalah = periksa_paket(hasil)
    if masalah:
        raise GeneratorError("File hasil tidak lolos pemeriksaan internal: " + "; ".join(masalah[:3]))
    return hasil
