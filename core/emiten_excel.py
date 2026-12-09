"""
Excel "Limit Counterparty Emiten" (penilaian laporan keuangan emiten, mis. Limit_Countreparty_Emiten_09122026.xlsx).

Sheet penilaian (Non Perbankan, Perbankan, dan salinannya) punya kolom "Group" (nama counterparty seperti di Excel
limit berdasarkan rating, mis. "BRI GROUP+)") dan kolom "Limit Group (Milyar Rp)" yang diisi angka limit group dari
Excel limit tersebut. Kolom "Limit Emiten" memakai rumus dari Limit Group (mis. =50%*(1/2)*U4).

Modul ini hanya mengganti angka di kolom Limit Group dengan limit hasil cek rating. Sel lain (nilai, rumus, format),
urutan baris, dan sheet lain tidak diubah; Excel menghitung ulang Limit Emiten saat file dibuka.
"""
from __future__ import annotations

import re
from io import BytesIO

import pandas as pd
from openpyxl import load_workbook

from .defaults import key_group
from .engine import norm_key

TIDAK_DIUBAH = "(tidak diubah)"


def sheet_awal(df: pd.DataFrame) -> list[str]:
    """Sheet yang diperbarui secara bawaan: sheet yang tampil (tidak di-hide). Bila semua tersembunyi: semua."""
    semua = list(dict.fromkeys(df["Sheet"]))
    tampil = list(dict.fromkeys(df.loc[~df["Tersembunyi"], "Sheet"]))
    return tampil or semua
_KATA_UMUM = {"GROUP", "GRUP", "PT", "TBK", "PERSERO", "PERSERODA", "THE", "LIMITED", "LTD", "F"}
RE_SALINAN = re.compile(r"\(\d+\)\s*$")          # sheet salinan Excel, mis. "Perbankan (2)"


def _teks(v) -> str:
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""


def _angka(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    return None


def baca_emiten(data: bytes) -> pd.DataFrame:
    """Baris emiten dari semua sheet yang punya kolom 'Limit Group'.
    Kolom: Sheet, Baris, Kolom, Sel, No, Perusahaan, Group, Limit Lama, Rumus (True bila sel Limit Group berisi rumus),
    Salinan (nama sheet salinan, mis. '(2)'), Tersembunyi (sheet di-hide = biasanya arsip)."""
    wb = load_workbook(BytesIO(data), data_only=False)
    rows = []
    for ws in wb.worksheets:
        kol = {}
        baris_judul = None
        for r in range(1, min(ws.max_row, 8) + 1):
            for c in ws[r]:
                t = norm_key(c.value)
                if not t:
                    continue
                if "LIMIT GROUP" in t and "limit" not in kol:
                    kol["limit"], baris_judul = c.column, r
                elif t == "GROUP" and "group" not in kol:
                    kol["group"] = c.column
                elif t.startswith("PERUSAHAAN") and "perusahaan" not in kol:
                    kol["perusahaan"] = c.column
                elif t.startswith("NO") and len(t) <= 4 and "no" not in kol:
                    kol["no"] = c.column
        if "limit" not in kol or "group" not in kol:
            continue
        for r in range(baris_judul + 1, ws.max_row + 1):
            grup = _teks(ws.cell(r, kol["group"]).value)
            nama = _teks(ws.cell(r, kol["perusahaan"]).value) if "perusahaan" in kol else ""
            sel = ws.cell(r, kol["limit"])
            if not grup or not (nama or sel.value is not None):
                continue
            rumus = isinstance(sel.value, str) and sel.value.startswith("=")
            rows.append({"Sheet": ws.title, "Baris": r, "Kolom": kol["limit"], "Sel": sel.coordinate,
                         "No": ws.cell(r, kol["no"]).value if "no" in kol else None, "Perusahaan": nama,
                         "Group": grup, "Limit Lama": None if rumus else _angka(sel.value),
                         "Rumus": rumus, "Salinan": bool(RE_SALINAN.search(ws.title)),
                         "Tersembunyi": ws.sheet_state != "visible"})
    df = pd.DataFrame(rows, columns=["Sheet", "Baris", "Kolom", "Sel", "No", "Perusahaan", "Group", "Limit Lama",
                                     "Rumus", "Salinan", "Tersembunyi"])
    if df.empty:
        raise ValueError("Tidak ada sheet dengan kolom 'Limit Group' dan 'Group'. Pastikan file adalah Excel "
                         "Limit Counterparty Emiten.")
    return df


def _token(nama: str) -> set[str]:
    s = re.sub(r"\([^)]*\)", " ", key_group(nama))          # buang (Persero), +), -)
    s = re.sub(r"[^A-Z0-9 ]+", " ", s)
    return {t for t in s.split() if t not in _KATA_UMUM}


def petakan(grup: str, nama_limit: list[str], ent: pd.DataFrame | None = None,
            manual: dict[str, str] | None = None) -> tuple[str | None, str]:
    """Counterparty di Excel limit untuk 'Group' di Excel emiten → (nama, cara).
    Urutan: pilihan manual → nama sama → kata kunci mirip (mis. CIMB GROUP ↔ CIMB NIAGA GROUP) → nama entitas
    di tab Sumber Rating (mis. PT Sarana Multi Infrastruktur ↔ SMI GROUP)."""
    k = key_group(grup)
    if manual and k in manual:
        pil = manual[k]
        if pil == TIDAK_DIUBAH:
            return None, "manual: tidak diubah"
        if pil in nama_limit:
            return pil, "manual"
    per_kunci = {}
    for n in nama_limit:
        per_kunci.setdefault(key_group(n), n)
    if k in per_kunci:
        return per_kunci[k], "nama sama"
    tg = _token(grup)
    if tg:
        cocok = []
        for n in nama_limit:
            tn = _token(n)
            if tn and (tg <= tn or tn <= tg):
                cocok.append((len(tg & tn) / len(tg | tn), n))
        cocok.sort(reverse=True)
        if cocok and (len(cocok) == 1 or cocok[0][0] > cocok[1][0]):
            return cocok[0][1], "nama mirip"
    if ent is not None and not ent.empty:
        tg_ent = _token(re.sub(r"\b(GROUP|GRUP)\b", " ", grup, flags=re.I))
        if tg_ent:
            for _, e in ent.iterrows():
                kandidat = [e["Entitas"]] + [a for a in str(e.get("Alias") or "").split(";") if a.strip()]
                if any(_token(x) == tg_ent for x in kandidat) and key_group(e["Group"]) in per_kunci:
                    return per_kunci[key_group(e["Group"])], f"lewat entitas {e['Entitas']}"
    return None, "tidak ditemukan"


def rencana(df: pd.DataFrame, limit_baru: dict[str, float | None], peta: dict[str, str | None],
            sheet: list[str]) -> pd.DataFrame:
    """Baris yang akan diganti. peta: Group (teks di Excel emiten) → counterparty Excel limit (None = tidak diubah)."""
    out = []
    for _, r in df[df["Sheet"].isin(sheet)].iterrows():
        cp = peta.get(r["Group"])
        baru = limit_baru.get(cp) if cp else None
        if r["Rumus"]:
            ket = "sel berisi rumus — tidak diubah"
        elif cp is None:
            ket = "tidak dipetakan — tidak diubah"
        elif baru is None:
            ket = f"limit {cp} tidak terhitung (rating di luar tabel bobot) — tidak diubah"
        elif r["Limit Lama"] is not None and abs(float(baru) - r["Limit Lama"]) < 1e-9:
            ket = "sama"
        else:
            ket = "diganti"
        out.append({**r.to_dict(), "Counterparty": cp, "Limit Baru": baru if ket in ("diganti", "sama") else None,
                    "Keterangan": ket})
    return pd.DataFrame(out, columns=list(df.columns) + ["Counterparty", "Limit Baru", "Keterangan"])


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


def _kolom_ke_angka(huruf: str) -> int:
    n = 0
    for ch in huruf:
        n = n * 26 + ord(ch) - 64
    return n


def _path_sheet(z) -> dict[str, str]:
    """Nama sheet → path XML di dalam paket xlsx."""
    from lxml import etree

    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    target = {r.get("Id"): r.get("Target") for r in rels.findall(f"{{{NS_PKG}}}Relationship")}
    out = {}
    for sh in wb.find(f"{{{NS_MAIN}}}sheets"):
        t = target.get(sh.get(f"{{{NS_REL}}}id"), "")
        out[sh.get("name")] = t.lstrip("/") if t.startswith("/") else "xl/" + t
    return out


def _isi_sel(root, ref: str, nilai: float) -> None:
    """Set nilai angka sel `ref` pada XML sheet (atribut gaya 's' dipertahankan; sel/baris dibuat bila belum ada)."""
    from lxml import etree

    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    kol, no = _kolom_ke_angka(m.group(1)), int(m.group(2))
    data = root.find(f"{{{NS_MAIN}}}sheetData")
    row = next((r for r in data.findall(f"{{{NS_MAIN}}}row") if int(r.get("r")) == no), None)
    if row is None:
        row = etree.Element(f"{{{NS_MAIN}}}row", r=str(no))
        sesudah = [r for r in data.findall(f"{{{NS_MAIN}}}row") if int(r.get("r")) < no]
        data.insert(data.index(sesudah[-1]) + 1 if sesudah else 0, row)
    sel = next((c for c in row.findall(f"{{{NS_MAIN}}}c") if c.get("r") == ref), None)
    if sel is None:
        sel = etree.Element(f"{{{NS_MAIN}}}c", r=ref)
        sebelum = [c for c in row.findall(f"{{{NS_MAIN}}}c")
                   if _kolom_ke_angka(re.match(r"[A-Z]+", c.get("r")).group()) < kol]
        row.insert(row.index(sebelum[-1]) + 1 if sebelum else 0, sel)
    for anak in list(sel):
        if etree.QName(anak).localname in ("f", "v", "is"):
            sel.remove(anak)
    sel.attrib.pop("t", None)
    v = etree.SubElement(sel, f"{{{NS_MAIN}}}v")
    v.text = str(int(nilai)) if float(nilai).is_integer() else repr(float(nilai))


def _hitung_ulang_saat_dibuka(xml: bytes) -> bytes:
    from lxml import etree

    root = etree.fromstring(xml)
    calc = root.find(f"{{{NS_MAIN}}}calcPr")
    if calc is None:
        calc = etree.Element(f"{{{NS_MAIN}}}calcPr")
        posisi = [i for i, el in enumerate(root) if etree.QName(el).localname in
                  ("sheets", "functionGroups", "externalReferences", "definedNames")]
        root.insert(posisi[-1] + 1 if posisi else len(root), calc)
    calc.set("fullCalcOnLoad", "1")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _shared_strings(z) -> list[str]:
    from lxml import etree

    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = etree.fromstring(z.read("xl/sharedStrings.xml"))
    return ["".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t")) for si in root.findall(f"{{{NS_MAIN}}}si")]


def tulis_emiten_lengkap(data: bytes, ubah: pd.DataFrame) -> tuple[bytes, int, list[str]]:
    """Ganti hanya sel Limit Group pada baris 'diganti', lalu perbarui hasil tersimpan rumus turunannya (mis. Limit
    Emiten, Check, rujukan antar-sheet). Bagian lain file (nilai, rumus, format, urutan, sheet lain, makro) disalin
    apa adanya; workbook juga diberi tanda hitung ulang penuh saat dibuka di Excel.
    Return (isi file, jumlah rumus turunan yang diperbarui, catatan)."""
    import zipfile

    from lxml import etree

    from .hitung_ulang import perbarui_turunan

    ganti = ubah[ubah["Keterangan"] == "diganti"]
    zin = zipfile.ZipFile(BytesIO(data))
    if ganti.empty:
        return data, 0, []
    path = _path_sheet(zin)
    roots = {nm: etree.fromstring(zin.read(p)) for nm, p in path.items() if p in zin.namelist()}
    diganti = {}
    for _, r in ganti.iterrows():
        _isi_sel(roots[r["Sheet"]], r["Sel"], float(r["Limit Baru"]))
        diganti[(r["Sheet"], r["Sel"])] = float(r["Limit Baru"])
    terdampak, catatan = perbarui_turunan(roots, _shared_strings(zin), diganti)
    berubah = {sh for sh, _ in diganti} | {sh for sh, _ in terdampak}
    baru = {path[sh]: etree.tostring(roots[sh], xml_declaration=True, encoding="UTF-8", standalone=True)
            for sh in berubah}
    baru["xl/workbook.xml"] = _hitung_ulang_saat_dibuka(zin.read("xl/workbook.xml"))
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w") as zout:
        for info in zin.infolist():
            isi = baru.get(info.filename)
            zout.writestr(info, isi if isi is not None else zin.read(info.filename))
    return buf.getvalue(), len(terdampak), catatan


def tulis_emiten(data: bytes, ubah: pd.DataFrame, nama_file: str = "") -> bytes:
    """Seperti tulis_emiten_lengkap, hanya isi file."""
    return tulis_emiten_lengkap(data, ubah)[0]
