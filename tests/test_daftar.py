"""Uji tambah / hapus counterparty di file Excel limit (tanpa internet).
Jalankan:  python -m pytest -q   (atau python tests/test_daftar.py)"""
import sys
from datetime import date
from io import BytesIO
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import pandas as pd  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

from core.baris_excel import geser_ref, geser_rumus  # noqa: E402
from core.daftar import baca_daftar, daftar_awal, daftarkan, perlu_didaftarkan, segarkan_kode  # noqa: E402
from core.sumber import entitas_default, rapikan_entitas  # noqa: E402
from core.template_excel import baca_template, hitung_limit, tulis_template  # noqa: E402

CONTOH = Path(__file__).resolve().parents[1] / "data" / "contoh" / "Limit_Countreparty_09102026.xlsx"
DATA = CONTOH.read_bytes()
SNAP = baca_template(DATA, CONTOH.name)
ASAL = [{"Nama": r["Nama"], "Baris": r["Baris"]} for r in SNAP["nonmi"]]
RATING = {r["Nama"]: r["Rating"] for r in SNAP["nonmi"]}
MI = [(r["Nama"], r["Rating"]) for r in SNAP["rows"] if r["Kategori"] == "MI"]


def _tulis(daftar, rating=None):
    xls = tulis_template(DATA, SNAP, date(2026, 11, 30), rating or RATING, daftar=daftar)
    return baca_template(xls, "hasil.xlsx"), load_workbook(BytesIO(xls)).active


def _cek_umum(s2, ws, daftar):
    assert [r["Nama"] for r in s2["nonmi"]] == [d["Nama"] for d in daftar]
    assert [ws.cell(r["Baris"], 2).value for r in s2["nonmi"]] == list(range(1, len(daftar) + 1))
    for r in s2["nonmi"]:                                   # rumus limit menunjuk ke baris sendiri
        d = ws.cell(r["Baris"], 4).value
        if isinstance(d, str) and d.startswith("="):
            assert f"IF(F{r['Baris']}=$I$5,I$12" in d
    assert [(r["Nama"], r["Rating"]) for r in s2["rows"] if r["Kategori"] == "MI"] == MI
    assert s2["params"] == SNAP["params"] and s2["bobot"] == SNAP["bobot"] and s2["total_aset"] == SNAP["total_aset"]


def _cek_mi(ws, geser):
    """Rumus bagian Manajer Investasi ikut bergeser."""
    r = 58 + geser
    assert ws.cell(r, 4).value.startswith(f"=IF(F{r}=$I${r},I${68 + geser}")
    assert ws.cell(57 + geser, 4).value == f"=SUM(D{r}:D{68 + geser})"
    assert ws.cell(63 + geser, 9).value == f"=I{60 + geser}*I{62 + geser}"
    assert ws.cell(62 + geser, 9).value == "=I8"              # referensi ke atas blok tidak berubah


def test_geser_ref():
    assert geser_ref("A10", 5, 2) == "A12"
    assert geser_ref("$A$4", 5, 2) == "$A$4"
    assert geser_ref("$I$58:I68", 51, 3) == "$I$61:I71"
    assert geser_ref("D7:D47", 51, 3) == "D7:D47"
    assert geser_ref("D7:D47", 45, -6) == "D7:D44"            # hapus 45..50: ujung terhapus → menyusut
    assert geser_ref("F46", 45, -6) is None                   # sel terhapus → #REF!
    assert geser_ref("A:A", 5, 2) == "A:A"
    assert geser_ref("3:7", 5, 2) == "3:9"
    assert geser_rumus("=SUM(Sheet1!D58:D68)+I8", 51, 2, "Sheet1", "Lain") == "=SUM(Sheet1!D60:D70)+I8"
    assert geser_rumus("=SUM(D58:D68)+'Sheet 2'!A60", 51, 2, "Sheet1", "Sheet1") == "=SUM(D60:D70)+'Sheet 2'!A60"


def test_daftar_sama_tidak_mengubah_file():
    a = load_workbook(BytesIO(tulis_template(DATA, SNAP, date(2026, 11, 30), RATING, daftar=ASAL))).active
    b = load_workbook(BytesIO(tulis_template(DATA, SNAP, date(2026, 11, 30), RATING))).active
    assert [c.value for row in a.iter_rows() for c in row] == [c.value for row in b.iter_rows() for c in row]


def test_tambah_counterparty():
    daftar = ASAL + [{"Nama": "BSI GROUP", "Baris": None}, {"Nama": "PEGADAIAN GROUP", "Baris": None}]
    s2, ws = _tulis(daftar, {**RATING, "BSI GROUP": "idAA+", "PEGADAIAN GROUP": "AA(idn)"})
    _cek_umum(s2, ws, daftar)
    _cek_mi(ws, 2)
    baru = s2["nonmi"][-2:]
    assert [(r["Baris"], r["Rating"]) for r in baru] == [(51, "idAA+"), (52, "AA(idn)")]
    assert all(ws.cell(r["Baris"], 7).value == "v" for r in baru)
    assert ws["D6"].value == "=SUM(D7:D52)"
    assert [str(c.sqref) for c in ws.conditional_formatting] == ["C7:C52"]
    assert "C53:F54" in {str(m) for m in ws.merged_cells.ranges}   # catatan ikut turun
    assert ws.row_dimensions[57].height == 36.75                   # tinggi baris ikut turun
    lim = hitung_limit(dict(SNAP, nonmi=SNAP["nonmi"] + [{"Nama": "BSI GROUP", "Limit": None}]), {"BSI GROUP": "idAA+"})
    assert lim["BSI GROUP"] == 525


def test_hapus_counterparty():
    hapus = {"MITSUBISHI UFJ F.GROUP", "PTPP GROUP -)", "Bank BTPN Group"}
    daftar = [d for d in ASAL if d["Nama"] not in hapus]
    s2, ws = _tulis(daftar)
    _cek_umum(s2, ws, daftar)
    _cek_mi(ws, -3)
    assert ws["D6"].value == "=SUM(D7:D47)" and ws["E6"].value == "=SUM(E7:E47)"
    assert ws.cell(20, 3).value == "SUMITOMO MITSUI FINANCIAL GROUP"       # naik menggantikan MITSUBISHI
    assert ws.cell(20, 4).value == 0 or str(ws.cell(20, 4).value).startswith("=IF(F20=")


def test_hapus_dan_tambah_jumlah_sama():
    daftar = [d for d in ASAL if d["Nama"] not in {"KAI GROUP", "WASKITA GROUP"}]
    daftar += [{"Nama": "BSI GROUP", "Baris": None}, {"Nama": "XYZ GROUP", "Baris": None}]
    s2, ws = _tulis(daftar, {**RATING, "BSI GROUP": "idAAA"})
    _cek_umum(s2, ws, daftar)
    _cek_mi(ws, 0)
    assert ws.cell(s2["nonmi"][-1]["Baris"], 6).value is None              # tanpa rating → sel kosong


def test_susut_lalu_tambah_tidak_membelah_tabel_parameter():
    xls = tulis_template(DATA, SNAP, date(2026, 11, 30), RATING, daftar=ASAL[:5])
    s5 = baca_template(xls, "s5.xlsx")
    ws = load_workbook(BytesIO(xls)).active
    assert len(s5["nonmi"]) == 5 and ws["H12"].value.startswith("(L)") and ws["K19"].value.startswith("Besarnya")
    for tambah in (3, 12):
        daftar = [{"Nama": r["Nama"], "Baris": r["Baris"]} for r in s5["nonmi"]]
        daftar += [{"Nama": f"BARU {i} GROUP", "Baris": None} for i in range(tambah)]
        x2 = tulis_template(xls, s5, date(2026, 11, 30), {}, daftar=daftar)
        s6, w6 = baca_template(x2, "s6.xlsx"), load_workbook(BytesIO(x2)).active
        assert [r["Nama"] for r in s6["nonmi"]] == [d["Nama"] for d in daftar]
        assert w6["H12"].value.startswith("(L)") and w6["K19"].value.startswith("Besarnya")
        assert s6["params"] == SNAP["params"] and s6["bobot"] == SNAP["bobot"]


def test_tabel_daftar_dan_pendaftaran_kode():
    ent = rapikan_entitas(entitas_default())
    df = daftar_awal(SNAP, ent)
    assert len(df) == len(SNAP["nonmi"]) and df.iloc[0]["Kode PEFINDO"] == "BBRI"
    df = df[df["Counterparty"] != "KAI GROUP"]
    df = pd.concat([df, pd.DataFrame([{"Counterparty": "BSI  Group", "Kode PEFINDO": " bris"},
                                      {"Counterparty": None, "Kode PEFINDO": None},
                                      {"Counterparty": "bri group", "Kode PEFINDO": None}])], ignore_index=True)
    items, masalah = baca_daftar(df, SNAP)
    assert len(items) == len(SNAP["nonmi"]) + 1                      # baris kosong dilewati
    assert any("ganda" in m and "bri group" in m for m in masalah)   # sama dengan 'BRI GROUP+)'
    items = [it for it in items if it["Nama"] != "bri group"]
    bsi = items[-1]
    assert (bsi["Nama"], bsi["Kode"], bsi["Baris"]) == ("BSI Group", "BRIS", None)
    assert perlu_didaftarkan(items) == [bsi]
    ent2, pesan = daftarkan(ent, [bsi], {"BRIS": "PT Bank Syariah Indonesia Tbk"})
    g = ent2[ent2["Group"] == "BSI GROUP"]
    assert g.iloc[0][["Urutan", "Entitas", "Kode PEFINDO"]].tolist() == [1, "PT Bank Syariah Indonesia Tbk", "BRIS"]
    # kode yang sudah ada di group dipindah ke urutan 1 (atribut lain tetap)
    ent3, _ = daftarkan(ent, [{"Nama": "SALIM GROUP", "Kode": "SIMP"}], {})
    assert ent3[ent3["Group"] == "SALIM GROUP"]["Kode PEFINDO"].tolist() == ["SIMP", "INDF"]
    # setelah pengaturan berubah, kode yang tidak diubah pengguna ikut pengaturan baru
    seg = segarkan_kode(df, ent3)
    assert seg[seg["Counterparty"] == "SALIM GROUP"]["Kode PEFINDO"].iloc[0] == "SIMP"
    assert seg[seg["Counterparty"] == "BSI  Group"]["Kode PEFINDO"].iloc[0] == " bris"   # isian pengguna tetap


if __name__ == "__main__":
    for nama, fn in list(globals().items()):
        if nama.startswith("test_"):
            fn()
            print("ok", nama)
