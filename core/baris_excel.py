"""
Sisip / hapus baris di worksheet openpyxl seperti yang dilakukan Excel.

openpyxl.insert_rows / delete_rows hanya memindahkan isi sel. Rumus, sel gabungan (merge), format bersyarat,
validasi data, tinggi baris, dan area cetak TIDAK ikut disesuaikan, sehingga rumus di bawah baris yang
disisipkan akan menunjuk ke sel yang salah. Modul ini melengkapi bagian-bagian itu.
"""
from __future__ import annotations

import re
from copy import copy

from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.merge import MergedCellRange

RE_SHEET_REF = re.compile(r"^(?:(?P<sheet>'(?:[^']|'')+'|[^'!]+)!)?(?P<ref>[^!]+)$")
RE_CELL = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
RE_ROW = re.compile(r"^(\$?)(\d+)$")


def _baris(r: int, mulai: int, jumlah: int, ujung: str) -> int | None:
    """Posisi baru baris r.
    jumlah > 0 : `jumlah` baris disisipkan sebelum baris `mulai`.
    jumlah < 0 : baris mulai .. mulai+|jumlah|-1 dihapus.
    ujung: 'sel' (sel tunggal → None bila terhapus), 'awal' / 'akhir' (ujung sebuah rentang)."""
    if jumlah > 0:
        return r + jumlah if r >= mulai else r
    k = -jumlah
    akhir = mulai + k - 1
    if r < mulai:
        return r
    if r > akhir:
        return r - k
    if ujung == "awal":
        return mulai
    if ujung == "akhir":
        return mulai - 1
    return None


def geser_ref(ref: str, mulai: int, jumlah: int) -> str | None:
    """Sesuaikan satu referensi ('A1', '$A$1:B5', '3:5'). None = referensi terhapus (#REF!).
    Selain alamat sel/baris (nama range, 'A:A', dll.) dikembalikan apa adanya."""
    bagian = ref.split(":")
    if len(bagian) == 1:
        m = RE_CELL.match(bagian[0])
        if not m:
            return ref
        r = _baris(int(m.group(4)), mulai, jumlah, "sel")
        return None if r is None else f"{m.group(1)}{m.group(2)}{m.group(3)}{r}"
    if len(bagian) != 2:
        return ref
    a, b = bagian
    for pola, ke_str in ((RE_CELL, lambda m, r: f"{m.group(1)}{m.group(2)}{m.group(3)}{r}"),
                         (RE_ROW, lambda m, r: f"{m.group(1)}{r}")):
        ma, mb = pola.match(a), pola.match(b)
        if ma and mb:
            ia, ib = int(ma.group(ma.lastindex)), int(mb.group(mb.lastindex))
            if ia > ib:
                ma, mb, ia, ib = mb, ma, ib, ia
            ra, rb = _baris(ia, mulai, jumlah, "awal"), _baris(ib, mulai, jumlah, "akhir")
            if ra > rb:
                return None
            return f"{ke_str(ma, ra)}:{ke_str(mb, rb)}"
    return ref


def geser_rumus(rumus, mulai: int, jumlah: int, judul: str, judul_sendiri: str | None):
    """Sesuaikan semua referensi ke sheet `judul` di dalam rumus.
    judul_sendiri = nama sheet tempat rumus berada (referensi tanpa nama sheet menunjuk ke sheet ini)."""
    if not isinstance(rumus, str) or not rumus.startswith("="):
        return rumus
    try:
        token = Tokenizer(rumus).items
    except Exception:  # noqa: BLE001 - rumus aneh: biarkan
        return rumus
    out, ubah = ["="], False
    for t in token:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            m = RE_SHEET_REF.match(t.value)
            if m:
                sh = m.group("sheet")
                nama = sh.strip("'").replace("''", "'") if sh else judul_sendiri
                if nama is not None and nama.lower() == judul.lower():
                    baru = geser_ref(m.group("ref"), mulai, jumlah)
                    baru = (f"{sh}!" if sh else "") + ("#REF!" if baru is None else baru)
                    if baru != t.value:
                        ubah = True
                    out.append(baru)
                    continue
        out.append(t.value)
    return "".join(out) if ubah else rumus


def _rentang_baru(cr: CellRange, mulai: int, jumlah: int) -> CellRange | None:
    if cr.min_row is None or cr.max_row is None:
        return cr
    a, b = _baris(cr.min_row, mulai, jumlah, "awal"), _baris(cr.max_row, mulai, jumlah, "akhir")
    if a > b:
        return None
    return CellRange(min_row=a, min_col=cr.min_col, max_row=b, max_col=cr.max_col)


def _sqref_baru(sqref: MultiCellRange, mulai: int, jumlah: int) -> str:
    out = []
    for cr in sqref.ranges:
        try:
            n = _rentang_baru(cr, mulai, jumlah)
        except Exception:  # noqa: BLE001
            n = cr
        if n is not None:
            out.append(n.coord)
    return " ".join(out)


def geser_baris(ws, mulai: int, jumlah: int) -> None:
    """jumlah > 0: sisipkan `jumlah` baris kosong sebelum baris `mulai`.
    jumlah < 0: hapus baris mulai .. mulai+|jumlah|-1.
    Rumus (semua sheet), merge, format bersyarat, validasi data, tinggi baris, area cetak ikut disesuaikan."""
    if not jumlah:
        return
    wb, judul = ws.parent, ws.title
    merge_lama = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges]

    # 1) pindahkan isi sel
    if jumlah > 0:
        ws.insert_rows(mulai, jumlah)
    else:
        ws.delete_rows(mulai, -jumlah)

    # 2) rumus di semua sheet yang menunjuk ke sheet ini
    for s in wb.worksheets:
        for c in list(s._cells.values()):
            v = c.value
            if isinstance(v, ArrayFormula):
                v.text = geser_rumus(v.text, mulai, jumlah, judul, s.title)
                if s is ws and v.ref:
                    v.ref = geser_ref(str(v.ref), mulai, jumlah) or v.ref
            elif c.data_type == "f" and isinstance(v, str):
                c.value = geser_rumus(v, mulai, jumlah, judul, s.title)

    # 3) sel gabungan (merge)
    ws.merged_cells = MultiCellRange()
    for r1, c1, r2, c2 in merge_lama:
        a, b = _baris(r1, mulai, jumlah, "awal"), _baris(r2, mulai, jumlah, "akhir")
        if a > b:
            continue
        if isinstance(ws._cells.get((a, c1)), MergedCell):
            ws._cells[(a, c1)] = Cell(ws, row=a, column=c1)
        ws.merged_cells.add(MergedCellRange(ws, CellRange(min_row=a, min_col=c1, max_row=b, max_col=c2).coord))

    # 4) format bersyarat
    cf_baru = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        sq = _sqref_baru(cf.sqref, mulai, jumlah)
        if not sq:
            continue
        for rule in cf.rules:
            if rule.formula:
                rule.formula = [geser_rumus("=" + f, mulai, jumlah, judul, judul)[1:] for f in rule.formula]
            cf_baru.add(sq, rule)
    ws.conditional_formatting = cf_baru

    # 5) validasi data
    if ws.data_validations is not None:
        tetap = []
        for dv in ws.data_validations.dataValidation:
            sq = _sqref_baru(dv.sqref, mulai, jumlah)
            if not sq:
                continue
            dv.sqref = MultiCellRange(sq)
            for f in ("formula1", "formula2"):
                v = getattr(dv, f, None)
                if v:
                    setattr(dv, f, geser_rumus("=" + v, mulai, jumlah, judul, judul)[1:])
            tetap.append(dv)
        ws.data_validations.dataValidation = tetap

    # 6) tinggi baris & properti baris lain
    rd = ws.row_dimensions
    lama = sorted(rd.items())
    rd.clear()
    for r, d in lama:
        nr = _baris(r, mulai, jumlah, "sel")
        if nr is None:
            continue
        d.index = nr
        rd[nr] = d

    # 7) area cetak, judul cetak, autofilter, nama yang didefinisikan
    if ws.print_area:
        bagian = []
        for p in str(ws.print_area).split(","):
            m = RE_SHEET_REF.match(p.strip())
            ref = geser_ref(m.group("ref"), mulai, jumlah) if m else None
            if ref:
                bagian.append(ref)
        ws.print_area = bagian or None
    if ws.print_title_rows:
        ref = geser_ref(str(ws.print_title_rows), mulai, jumlah)
        ws.print_title_rows = ref
    if ws.auto_filter is not None and ws.auto_filter.ref:
        ws.auto_filter.ref = geser_ref(ws.auto_filter.ref, mulai, jumlah) or None
    for nama_dict, sendiri in ((wb.defined_names, None), (ws.defined_names, judul)):
        for dn in list(nama_dict.values()):
            if dn.attr_text:
                dn.attr_text = geser_rumus("=" + dn.attr_text, mulai, jumlah, judul, sendiri)[1:]


def salin_gaya_baris(ws, dari: int, ke: int, kolom_maks: int) -> None:
    """Salin format (bukan isi) satu baris ke baris lain, termasuk tinggi baris."""
    for c in range(1, kolom_maks + 1):
        src = ws._cells.get((dari, c))
        if src is not None and src.has_style:
            ws.cell(ke, c)._style = copy(src._style)
    h = ws.row_dimensions[dari].height if dari in ws.row_dimensions else None
    if h:
        ws.row_dimensions[ke].height = h
