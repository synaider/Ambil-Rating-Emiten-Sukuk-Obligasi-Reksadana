"""
Baca file Excel limit (format asli) dan tulis ulang dengan nilai periode baru.

Yang diubah hanya:
  * tanggal laporan ("Usulan Limit ... per tanggal :")
  * rating di kolom Rating (counterparty Non Manajer Investasi)
  * (bila daftar counterparty diubah) baris counterparty Non MI yang ditambah / dihapus;
    baris baru memakai rumus limit yang sama dengan baris lain
  * Total Aset Investasi & tanggal posisinya (jika diisi)
  * (opsional) rentang rumus SUM total agar mencakup semua baris
Format, rumus limit, catatan, dan bagian Manajer Investasi tidak diubah (hanya bergeser bila jumlah baris berubah).
"""
from __future__ import annotations

import re
from collections import Counter
from copy import copy
from datetime import date, datetime
from io import BytesIO

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter

from .baris_excel import geser_baris, salin_gaya_baris
from .engine import KAT_NON_MI, P_NONMI_A, excel_round, norm_key, tier_eksternal
from .importer import parse_snapshot

KOLOM_BLOK = range(1, 8)        # A:G = No, Nama, Limit, Aktual, Rating, tanda aktif (per counterparty)

RE_REF = re.compile(r"^=\s*\$?([A-Z]{1,3})\$?(\d+)\s*$")
RE_SUM = re.compile(r"^=\s*SUM\(\s*([A-Z]{1,3})(\d+)\s*:\s*([A-Z]{1,3})(\d+)\s*\)\s*$", re.I)


def baca_template(data: bytes, nama_file: str = "") -> dict:
    snap = parse_snapshot(data, nama_file)
    snap["nonmi"] = [r for r in snap["rows"] if r["Kategori"] == KAT_NON_MI]
    return snap


def hitung_limit(snap: dict, rating: dict[str, str | None], total_aset: float | None = None) -> dict[str, float | None]:
    """Limit Nominal per counterparty Non MI dengan rumus yang sama seperti di file.
    Baris yang di file berisi angka tetap (bukan rumus) memakai angka itu."""
    ta = total_aset if total_aset is not None else snap["total_aset"]
    a = snap["params"].get(P_NONMI_A)
    tiers = snap["bobot"].get("Eksternal") or []
    tlist = [t for t, _ in tiers]
    bobot = dict(tiers)
    out = {}
    for r in snap["nonmi"]:
        if r["Limit"] is not None:                       # angka tetap di file
            out[r["Nama"]] = float(r["Limit"])
            continue
        t = tier_eksternal(rating.get(r["Nama"]), tlist)
        out[r["Nama"]] = excel_round((a * bobot[t]) * ta, 0) if (t and a is not None and ta is not None) else None
    return out


def _pindah_rumus(v, dari: str, ke: str):
    if isinstance(v, str) and v.startswith("=") and dari != ke:
        return Translator(v, dari).translate_formula(ke)
    return v


def _rumus_standar(ws, baris: list[int]) -> str | None:
    """Rumus limit (kolom D) yang paling banyak dipakai, dinyatakan untuk baris pertama blok."""
    r0 = baris[0]
    hitung = Counter(_pindah_rumus(ws.cell(r, 4).value, f"D{r}", f"D{r0}") for r in baris
                     if isinstance(ws.cell(r, 4).value, str) and str(ws.cell(r, 4).value).startswith("="))
    return hitung.most_common(1)[0][0] if hitung else None


def _ada_isi_luar_blok(ws, r: int, kolom_maks: int) -> bool:
    return any(ws._cells.get((r, c)) is not None and ws._cells[(r, c)].value not in (None, "")
               for c in range(KOLOM_BLOK.stop, kolom_maks + 1))


def _perluas_format(ws, r_awal: int, akhir_lama: int, akhir_baru: int) -> None:
    """Format bersyarat / validasi yang mencakup tepat sampai baris terakhir blok ikut mencakup baris baru."""
    from openpyxl.formatting.formatting import ConditionalFormattingList
    from openpyxl.worksheet.cell_range import CellRange, MultiCellRange

    def perluas(sqref) -> str:
        out = []
        for cr in sqref.ranges:
            if cr.min_row is not None and r_awal <= cr.min_row <= akhir_lama and cr.max_row == akhir_lama:
                cr = CellRange(min_row=cr.min_row, min_col=cr.min_col, max_row=akhir_baru, max_col=cr.max_col)
            out.append(cr.coord)
        return " ".join(out)

    cf_baru = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            cf_baru.add(perluas(cf.sqref), rule)
    ws.conditional_formatting = cf_baru
    if ws.data_validations is not None:
        for dv in ws.data_validations.dataValidation:
            dv.sqref = MultiCellRange(perluas(dv.sqref))


def susun_ulang_nonmi(ws, snap: dict, daftar: list[dict]) -> tuple[dict[str, int], int]:
    """Tulis ulang blok counterparty Non MI (kolom A:G) sesuai `daftar`.

    daftar: [{"Nama": nama di kolom C, "Baris": baris asal di file (None = counterparty baru)}, ...] sesuai urutan.
    * baris lama dibawa beserta isinya (rumus/angka limit, aktual, rating, tanda 'v', format);
    * baris baru: rumus limit standar, tanda 'v', format seperti baris terakhir;
    * kalau jumlah baris bertambah, baris disisipkan setelah baris counterparty terakhir (bagian bawah ikut
      bergeser beserta rumusnya); kalau berkurang, baris sisa dihapus.
    Return ({Nama: baris baru}, pergeseran baris untuk bagian di bawah blok)."""
    asal = [r["Baris"] for r in snap["nonmi"]]
    if not asal:
        raise ValueError("Blok counterparty Non MI tidak ditemukan di file.")
    if not daftar:
        raise ValueError("Daftar counterparty kosong.")
    r1, r_akhir = min(asal), max(asal)
    m, n = len(asal), len(daftar)
    kolom_maks = max(ws.max_column, KOLOM_BLOK.stop - 1)
    rumus_std = _rumus_standar(ws, asal)
    nama_asal = {r["Baris"]: r["Nama"] for r in snap["nonmi"]}
    geser = 0

    # baris bekas counterparty yang dikosongkan karena berbagi baris dengan tabel parameter (sisa penghapusan
    # sebelumnya): dipakai dulu, dan baris baru disisipkan SETELAH area itu agar tabel parameter tidak terbelah.
    r, kosong = r_akhir + 1, 0
    while r <= ws.max_row and all(ws.cell(r, c).value in (None, "") for c in KOLOM_BLOK):
        if _ada_isi_luar_blok(ws, r, kolom_maks):
            kosong = r - r_akhir
        r += 1
    if n > m + kosong:                           # sisipkan baris setelah counterparty terakhir
        geser = n - m - kosong
        mulai = r_akhir + kosong + 1
        geser_baris(ws, mulai, geser)
        for r in range(mulai, mulai + geser):
            salin_gaya_baris(ws, r_akhir, r, kolom_maks)
        _perluas_format(ws, r1, mulai - 1, mulai - 1 + geser)

    simpan = {}
    for r in asal:
        simpan[r] = {}
        for c in KOLOM_BLOK:
            sel = ws.cell(r, c)
            simpan[r][c] = (sel.value, copy(sel._style), copy(sel.comment) if sel.comment else None,
                            copy(sel.hyperlink) if sel.hyperlink else None)

    posisi = {}
    for i, item in enumerate(daftar):
        r = r1 + i
        src = item.get("Baris")
        for c in KOLOM_BLOK:
            sel = ws.cell(r, c)
            sel.comment = None
            sel.hyperlink = None
            if src in simpan:
                v, gaya, kom, link = simpan[src][c]
                col = get_column_letter(c)
                sel.value = _pindah_rumus(v, f"{col}{src}", f"{col}{r}")
                sel._style = copy(gaya)
                if kom is not None:
                    sel.comment = kom
                if link is not None:
                    sel.hyperlink = link
            else:                                # counterparty baru
                sel.value = None
                sel._style = copy(simpan[r_akhir][c][1])
        if src not in simpan:
            ws.cell(r, 4).value = _pindah_rumus(rumus_std, f"D{r1}", f"D{r}") if rumus_std else None
            ws.cell(r, 7).value = "v"
        ws.cell(r, 2).value = i + 1
        if nama_asal.get(src) != item["Nama"]:   # nama tidak diubah → tulisan asli di sel dipertahankan
            ws.cell(r, 3).value = item["Nama"]
        posisi[item["Nama"]] = r

    if n < m:                                    # baris sisa: hapus (atau kosongkan bila berbagi baris)
        sisa = r1 + n
        batas = r_akhir
        while batas >= sisa and not _ada_isi_luar_blok(ws, batas, kolom_maks):
            batas -= 1
        for r in range(sisa, batas + 1):         # baris ini juga berisi tabel parameter → hanya dikosongkan
            for c in KOLOM_BLOK:
                ws.cell(r, c).value = None
        if batas < r_akhir:
            geser = -(r_akhir - batas)
            geser_baris(ws, batas + 1, geser)
    return posisi, geser


def _sheet_utama(wb):
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_col=2, max_col=2):
            if norm_key(row[0].value) == "TOTAL NON MANAJER INVESTASI":
                return ws
    raise ValueError("Format file tidak dikenali (baris 'TOTAL NON MANAJER INVESTASI' tidak ada).")


def tulis_template(data: bytes, snap: dict, tanggal: date, rating_baru: dict[str, str | None],
                   total_aset: float | None = None, tgl_aset: date | None = None,
                   perbaiki_total: bool = True, daftar: list[dict] | None = None,
                   sumber_rating: list[dict] | None = None) -> bytes:
    """daftar (opsional): susunan baru counterparty Non MI — [{"Nama", "Baris" (None = baru)}, ...].
    None = daftar sama seperti di file."""
    wb = load_workbook(BytesIO(data))
    ws = _sheet_utama(wb)
    maxc = min(ws.max_column, 20)

    # 0) tambah / hapus counterparty
    posisi = {r["Nama"]: r["Baris"] for r in snap["nonmi"]}
    geser = 0
    if daftar is not None:
        posisi, geser = susun_ulang_nonmi(ws, snap, daftar)

    # 1) tanggal laporan
    ditulis = False
    for r in range(1, 6):
        for c in range(1, maxc + 1):
            if "PER TANGGAL" in norm_key(ws.cell(r, c).value):
                for c2 in range(c + 1, maxc + 1):
                    if isinstance(ws.cell(r, c2).value, (datetime, date)):
                        ws.cell(r, c2).value = datetime(tanggal.year, tanggal.month, tanggal.day)
                        ditulis = True
                        break
                if not ditulis:
                    cell = ws.cell(r, max(c + 3, 5))
                    cell.value = datetime(tanggal.year, tanggal.month, tanggal.day)
                    cell.number_format = "dd mmmm yyyy"
                    ditulis = True
                break
        if ditulis:
            break

    # 2) rating Non MI (kolom F)
    for nama, baris in posisi.items():
        baru = rating_baru.get(nama)
        if baru:
            ws.cell(baris, 6).value = baru

    # 3) Total Aset Investasi
    if total_aset is not None:
        for rr in range(1, ws.max_row + 1):
            if norm_key(ws.cell(rr, 8).value).startswith("(D) TOTAL ASET INVESTASI"):
                target = ws.cell(rr, 9)
                m = RE_REF.match(str(target.value or ""))
                if m:
                    target = ws[f"{m.group(1)}{m.group(2)}"]
                target.value = float(total_aset)
                if tgl_aset:
                    tc = ws.cell(target.row, target.column + 1)
                    if tc.value is None or isinstance(tc.value, (datetime, date)):
                        tc.value = datetime(tgl_aset.year, tgl_aset.month, tgl_aset.day)
                        tc.number_format = "dd/mm/yyyy"
                break

    # 4) rumus total mencakup semua baris
    if perbaiki_total:
        for kat, judul in ((KAT_NON_MI, "TOTAL NON MANAJER INVESTASI"), ("MI", "TOTAL MANAJER INVESTASI")):
            if kat == KAT_NON_MI:
                baris = list(posisi.values())
            else:
                baris = [r["Baris"] + geser for r in snap["rows"] if r["Kategori"] == kat]
            if not baris:
                continue
            akhir = max(baris)
            for rr in range(1, ws.max_row + 1):
                if norm_key(ws.cell(rr, 2).value) == judul:
                    for c in (4, 5):
                        m = RE_SUM.match(str(ws.cell(rr, c).value or ""))
                        if m and int(m.group(4)) < akhir:
                            ws.cell(rr, c).value = f"=SUM({m.group(1)}{m.group(2)}:{m.group(3)}{akhir})"
                    break

    if sumber_rating is not None:
        from .export_sumber import tulis_sheet_sumber
        tulis_sheet_sumber(wb, ws, tanggal, sumber_rating, rating_baru, posisi)

    wb.calculation.fullCalcOnLoad = True
    bio = BytesIO()
    wb.save(bio)
    return bio.getvalue()
