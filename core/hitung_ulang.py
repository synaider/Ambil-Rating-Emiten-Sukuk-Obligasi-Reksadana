"""
Perbarui hasil tersimpan (cached value) rumus yang bergantung pada sel yang diganti di file xlsx.

Excel menyimpan hasil terakhir setiap rumus. Bila sel input diganti tanpa membuka Excel, rumus turunannya (mis. Limit
Emiten = 50%*(1/2)*U4) masih menampilkan hasil lama di Protected View, LibreOffice, Google Sheets pratinjau, dll.
Modul ini menghitung ulang HANYA rumus yang (langsung / tidak langsung, termasuk antar-sheet) memakai sel yang diganti,
dengan evaluator aritmetika kecil yang aman (angka, %, + - * / ^, perbandingan, IF/AND/OR/NOT/MIN/MAX/SUM/AVERAGE/
ROUND/ABS). Rumus yang tidak didukung: hasil tersimpannya dihapus supaya Excel menghitungnya saat file dibuka.
"""
from __future__ import annotations

import ast
import math
import re
from decimal import ROUND_HALF_UP, Decimal

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RE_TOKEN = re.compile(r"""
    (?P<str>"(?:[^"]|"")*")
  | (?P<ref>(?:(?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)
  | (?P<num>\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)
  | (?P<func>[A-Z][A-Z0-9.]*)(?=\()
  | (?P<bool>TRUE|FALSE)\b
  | (?P<op><>|<=|>=|[-+*/^&=<>%(),])
  | (?P<ws>\s+)
""", re.X)
FUNGSI = {"IF", "AND", "OR", "NOT", "MIN", "MAX", "SUM", "AVERAGE", "ROUND", "ABS"}


class TidakDidukung(Exception):
    pass


def _round_excel(x, n=0):
    q = Decimal(1).scaleb(-int(n))
    return float(Decimal(repr(float(x))).quantize(q, rounding=ROUND_HALF_UP))


def _angka(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return float(v)
    raise TidakDidukung(f"bukan angka: {v!r}")


_FN = {
    "AND": lambda *a: all(bool(x) for x in a), "OR": lambda *a: any(bool(x) for x in a), "NOT": lambda a: not a,
    "MIN": lambda *a: min(_angka(x) for x in a), "MAX": lambda *a: max(_angka(x) for x in a),
    "SUM": lambda *a: sum(_angka(x) for x in a), "AVERAGE": lambda *a: sum(_angka(x) for x in a) / len(a),
    "ROUND": _round_excel, "ABS": lambda a: abs(_angka(a)),
}


def _ke_python(rumus: str, sheet: str) -> tuple[str, list[tuple[str, str]]]:
    """Rumus Excel → ekspresi Python; ref sel → _r[i]. Return (ekspresi, daftar (sheet, sel))."""
    out, refs, pos = [], [], 0
    rumus = rumus.lstrip("=")
    while pos < len(rumus):
        m = RE_TOKEN.match(rumus, pos)
        if not m:
            raise TidakDidukung(f"token tidak dikenal di {rumus[pos:pos + 10]!r}")
        pos = m.end()
        jenis, t = m.lastgroup, m.group()
        if jenis == "ws":
            continue
        if jenis == "str":
            out.append(repr(t[1:-1].replace('""', '"')))
        elif jenis == "num":
            out.append(t)
        elif jenis == "bool":
            out.append("True" if t == "TRUE" else "False")
        elif jenis == "ref":
            if ":" in t:
                raise TidakDidukung("rentang sel")
            sh, sel = (t.rsplit("!", 1) if "!" in t else (sheet, t))
            sh = sh[1:-1].replace("''", "'") if sh.startswith("'") else sh
            refs.append((sh, sel.replace("$", "")))
            out.append(f"_r[{len(refs) - 1}]")
        elif jenis == "func":
            if t not in FUNGSI:
                raise TidakDidukung(f"fungsi {t}")
            out.append(t)
        else:
            out.append({"%": "*0.01", "^": "**", "=": "==", "<>": "!=", "&": None}.get(t, t))
            if out[-1] is None:
                raise TidakDidukung("operator &")
    return " ".join(out), refs


class _IfKeEkspresi(ast.NodeTransformer):
    def visit_Call(self, node):
        self.generic_visit(node)
        if isinstance(node.func, ast.Name) and node.func.id == "IF":
            a = node.args + [ast.Constant(False)] * (3 - len(node.args))
            return ast.copy_location(ast.IfExp(test=a[0], body=a[1], orelse=a[2]), node)
        return node


_AMAN = (ast.Expression, ast.BinOp, ast.UnaryOp, ast.Compare, ast.Call, ast.Constant, ast.Name, ast.Load,
         ast.Subscript, ast.IfExp, ast.Add, ast.Sub, ast.Mult, ast.Div, ast.Pow, ast.USub, ast.UAdd, ast.Eq, ast.NotEq,
         ast.Lt, ast.LtE, ast.Gt, ast.GtE)


def evaluasi(rumus: str, sheet: str, nilai) -> object:
    """Hitung rumus; nilai(sheet, sel) → nilai sel saat ini. TidakDidukung bila rumus di luar kemampuan evaluator."""
    expr, refs = _ke_python(rumus, sheet)
    try:
        tree = ast.parse(expr, mode="eval")
    except SyntaxError as e:
        raise TidakDidukung(str(e)) from e
    tree = ast.fix_missing_locations(_IfKeEkspresi().visit(tree))
    for n in ast.walk(tree):
        if not isinstance(n, _AMAN):
            raise TidakDidukung(type(n).__name__)
        if isinstance(n, ast.Name) and n.id not in _FN and n.id != "_r":
            raise TidakDidukung(n.id)
    vals = [nilai(sh, sel) for sh, sel in refs]
    vals = [0.0 if v is None else v for v in vals]          # sel kosong = 0 (seperti Excel)
    try:
        hasil = eval(compile(tree, "<rumus>", "eval"), {"__builtins__": {}}, {"_r": vals, **_FN})  # noqa: S307
    except TidakDidukung:
        raise
    except Exception as e:  # noqa: BLE001 — pembagian nol, teks dalam aritmetika, dll.
        raise TidakDidukung(f"{type(e).__name__}: {e}") from e
    if isinstance(hasil, float) and (math.isnan(hasil) or math.isinf(hasil)):
        raise TidakDidukung("hasil tidak valid")
    return hasil


# ----------------------------------------------------------------------------
# Lembar kerja (XML) → sel
# ----------------------------------------------------------------------------
def _baca_sel(root, shared_strings: list[str]) -> dict[str, dict]:
    """ref → {el, rumus, nilai}. Rumus bersama (shared formula) diterjemahkan ke posisi masing-masing sel."""
    from openpyxl.formula.translate import Translator

    master = {}
    sel = {}
    for c in root.iter(f"{{{NS}}}c"):
        f = c.find(f"{{{NS}}}f")
        v = c.find(f"{{{NS}}}v")
        t = c.get("t")
        raw = v.text if v is not None else None
        if raw is None:
            nilai = None
        elif t == "s":
            nilai = shared_strings[int(raw)]
        elif t in ("str", "inlineStr", "e"):
            nilai = raw
        elif t == "b":
            nilai = raw == "1"
        else:
            nilai = float(raw)
        rumus = None
        if f is not None:
            if f.get("t") == "shared":
                if f.text:
                    master[f.get("si")] = (c.get("r"), f.text)
                    rumus = f.text
                elif f.get("si") in master:
                    asal, teks = master[f.get("si")]
                    rumus = Translator("=" + teks, origin=asal).translate_formula(c.get("r")).lstrip("=")
            else:
                rumus = f.text
        sel[c.get("r")] = {"el": c, "rumus": rumus, "nilai": nilai}
    return sel


def _tulis_nilai(el, nilai) -> None:
    v = el.find(f"{{{NS}}}v")
    if nilai is None:                         # hasil tidak bisa dihitung → kosongkan, Excel menghitung saat dibuka
        if v is not None:
            el.remove(v)
        el.attrib.pop("t", None)
        return
    if v is None:
        from lxml import etree
        v = etree.SubElement(el, f"{{{NS}}}v")
    if isinstance(nilai, bool):
        el.set("t", "b")
        v.text = "1" if nilai else "0"
    elif isinstance(nilai, (int, float)):
        el.attrib.pop("t", None)
        x = float(nilai)
        v.text = str(int(x)) if x.is_integer() and abs(x) < 1e15 else repr(x)
    else:
        el.set("t", "str")
        v.text = str(nilai)


def perbarui_turunan(roots: dict[str, object], shared_strings: list[str],
                     diganti: dict[tuple[str, str], float]) -> tuple[set[tuple[str, str]], list[str]]:
    """roots: nama sheet → root XML (lxml). diganti: {(sheet, sel): nilai baru} yang sudah ditulis.
    Return (sel rumus yang diperbarui / dikosongkan, catatan)."""
    sel = {sh: _baca_sel(r, shared_strings) for sh, r in roots.items()}
    nilai_baru = dict(diganti)

    def nilai(sh, ref):
        if (sh, ref) in nilai_baru:
            return nilai_baru[(sh, ref)]
        c = sel.get(sh, {}).get(ref)
        return None if c is None else c["nilai"]

    # dependensi: sel rumus → sel yang dirujuk
    rujuk = {}
    for sh, cells in sel.items():
        for ref, c in cells.items():
            if not c["rumus"]:
                continue
            try:
                _, refs = _ke_python(c["rumus"], sh)
                rujuk[(sh, ref)] = set(refs)
            except TidakDidukung:
                # rumus tak terbaca: anggap bergantung pada semua sel yang namanya muncul di teks
                rujuk[(sh, ref)] = {(sh, m) for m in re.findall(r"\$?([A-Z]{1,3}\$?\d+)", c["rumus"])}
    # semua rumus yang terdampak (langsung / tidak langsung)
    pengguna: dict[tuple[str, str], set] = {}
    for k, deps in rujuk.items():
        for d in deps:
            pengguna.setdefault(d, set()).add(k)
    terdampak, antre = set(), list(diganti)
    while antre:
        for k in pengguna.get(antre.pop(), ()):
            if k not in terdampak:
                terdampak.add(k)
                antre.append(k)
    # urutan topologis: hitung yang dirujuk lebih dulu
    urut, status = [], {}

    def kunjungi(k):
        if status.get(k) == 2:
            return
        if status.get(k) == 1:          # referensi melingkar
            return
        status[k] = 1
        for d in sorted(rujuk.get(k, ())):
            if d in terdampak:
                kunjungi(d)
        status[k] = 2
        urut.append(k)

    for k in sorted(terdampak):
        kunjungi(k)
    catatan = []
    for sh, ref in urut:
        c = sel[sh][ref]
        try:
            hasil = evaluasi(c["rumus"], sh, nilai)
        except TidakDidukung as e:
            hasil = None
            catatan.append(f"{sh}!{ref}: hasil dikosongkan ({e}), dihitung Excel saat dibuka")
        _tulis_nilai(c["el"], hasil)
        nilai_baru[(sh, ref)] = hasil
    return terdampak, catatan
