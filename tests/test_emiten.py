"""Uji pengisian kolom Limit Group di Excel Limit Counterparty Emiten dari limit hasil rating."""
import sys
from io import BytesIO
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from core import emiten_excel as em  # noqa: E402
from core.sumber import entitas_default, rapikan_entitas  # noqa: E402
from core.template_excel import baca_template, hitung_limit  # noqa: E402

EMITEN = ROOT / "data" / "contoh" / "Limit_Countreparty_Emiten_09122026.xlsx"
LIMIT = ROOT / "data" / "contoh" / "Limit_Countreparty_09102026.xlsx"


def _limit_template():
    snap = baca_template(LIMIT.read_bytes(), LIMIT.name)
    nama = [r["Nama"] for r in snap["nonmi"]]
    return nama, hitung_limit(snap, {r["Nama"]: r["Rating"] for r in snap["nonmi"]})


def _isi(data):
    wb = load_workbook(BytesIO(data))
    return {ws.title: {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None}
            for ws in wb.worksheets}, wb.sheetnames


def test_baca_emiten():
    df = em.baca_emiten(EMITEN.read_bytes())
    assert df.groupby("Sheet").size().to_dict() == {"Non Perbankan": 22, "Non Perbankan (2)": 20, "Perbankan": 33,
                                                    "Perbankan (2)": 33}
    r = df[(df["Sheet"] == "Non Perbankan") & (df["Baris"] == 4)].iloc[0]
    assert (r["Sel"], r["Perusahaan"], r["Group"], r["Limit Lama"]) == ("U4", "PT Barito Pacific Tbk",
                                                                       "BARITO PACIFIC GROUP", 245.0)
    r = df[(df["Sheet"] == "Perbankan") & (df["Perusahaan"] == "Bank Raya Indonesia")].iloc[0]
    assert (r["Sel"], r["Group"], r["Limit Lama"]) == ("AA18", "BRI GROUP+)", 725.0)
    assert df["Salinan"].tolist().count(True) == 53                       # sheet "(2)" dikenali sebagai salinan
    assert not df["Perusahaan"].str.contains("Memo|Keterangan|mendapatkan").any()   # baris catatan tidak ikut


def test_petakan_semua_group():
    nama, _ = _limit_template()
    ent = rapikan_entitas(entitas_default())
    df = em.baca_emiten(EMITEN.read_bytes())
    hasil = {g: em.petakan(g, nama, ent) for g in df["Group"].unique()}
    assert all(cp for cp, _ in hasil.values()), {g: h for g, h in hasil.items() if not h[0]}
    assert hasil["CIMB GROUP"] == ("CIMB NIAGA GROUP", "nama mirip")
    assert hasil["BTPN GROUP"] == ("Bank BTPN Group", "nama mirip")
    assert hasil["PT Sarana Multi Infrastruktur"][0] == "SMI GROUP"
    assert hasil["BANK JATENG GROUP"][0] == "BANK JATENG GROUP"         # spasi ganda di file emiten
    assert hasil["WASKITA GROUP -)"][0] == "WASKITA GROUP" and hasil["BRI GROUP+)"][0] == "BRI GROUP+)"
    # pilihan manual menang
    assert em.petakan("CIMB GROUP", nama, ent, {"CIMB GROUP": "DBS GROUP"}) == ("DBS GROUP", "manual")
    assert em.petakan("CIMB GROUP", nama, ent, {"CIMB GROUP": em.TIDAK_DIUBAH})[0] is None
    assert em.petakan("GROUP ASING", nama, ent) == (None, "tidak ditemukan")


def test_tulis_hanya_limit_group():
    nama, lim = _limit_template()
    lim["BARITO PACIFIC GROUP"] = 433.0                                  # mis. rating naik
    ent = rapikan_entitas(entitas_default())
    data = EMITEN.read_bytes()
    df = em.baca_emiten(data)
    peta = {g: em.petakan(g, nama, ent)[0] for g in df["Group"].unique()}
    sheet = ["Non Perbankan", "Perbankan"]
    rc = em.rencana(df, lim, peta, sheet)
    assert set(rc["Sheet"]) == set(sheet) and len(rc) == 55
    ganti = rc[rc["Keterangan"] == "diganti"]
    out = em.tulis_emiten(data, rc, EMITEN.name)
    awal, urut_awal = _isi(data)
    akhir, urut_akhir = _isi(out)
    assert urut_awal == urut_akhir                                        # urutan sheet tetap
    berubah = {(s, k) for s in awal for k in set(awal[s]) | set(akhir[s]) if awal[s].get(k) != akhir[s].get(k)}
    assert berubah == {(r["Sheet"], r["Sel"]) for _, r in ganti.iterrows()}   # hanya sel Limit Group
    ws = load_workbook(BytesIO(out))
    assert ws["Non Perbankan"]["U4"].value == 433 and ws["Non Perbankan"]["U15"].value == 433   # Barito & Chandra Asri
    assert ws["Non Perbankan"]["T4"].value == "=50%*(1/2)*U4"            # rumus Limit Emiten tetap
    assert ws["Non Perbankan"]["U5"].value == 618                        # INJOURNEY idAAA (613 → 618)
    assert ws["Perbankan"]["AA14"].value == 725 and ws["Perbankan"]["AA18"].value == 725   # BRI tetap 725 (khusus)
    assert ws["Non Perbankan"]["U9"].value == 5 and ws["Non Perbankan"]["U10"].value == 0  # KAI override, PTPP non-aktif
    assert ws["Perbankan (2)"]["AA4"].value == 613                       # sheet salinan tidak disentuh
    assert ws.calculation.fullCalcOnLoad
    # urutan baris tiap sheet sama (kolom Perusahaan)
    for s in sheet:
        assert [akhir[s].get(f"B{r}") for r in range(4, 37)] == [awal[s].get(f"B{r}") for r in range(4, 37)]


def test_rencana_rumus_dan_tidak_dipetakan():
    wb = Workbook()
    ws = wb.active
    ws.title = "Perbankan"
    ws.append([None])
    ws.append(["No.", "Perusahaan", "Group", "Limit Emiten (Milyar Rp)", "Limit Group (Milyar Rp)"])
    ws.append([None])
    ws.append([1, "Bank A", "A GROUP", "=50%*E4", 100])
    ws.append([2, "Bank B", "B GROUP", "=50%*E5", "=E4"])
    ws.append([3, "Bank C", "C GROUP", "=50%*E6", 300])
    ws.append([None, "*) catatan kaki"])
    buf = BytesIO()
    wb.save(buf)
    df = em.baca_emiten(buf.getvalue())
    assert df["Perusahaan"].tolist() == ["Bank A", "Bank B", "Bank C"] and df["Rumus"].tolist() == [False, True, False]
    rc = em.rencana(df, {"A GROUP": 150.0, "B GROUP": 200.0, "C GROUP": None},
                    {"A GROUP": "A GROUP", "B GROUP": "B GROUP", "C GROUP": "C GROUP"}, ["Perbankan"])
    assert rc["Keterangan"].tolist()[0] == "diganti"
    assert "rumus" in rc["Keterangan"].tolist()[1] and "tidak terhitung" in rc["Keterangan"].tolist()[2]
    out = load_workbook(BytesIO(em.tulis_emiten(buf.getvalue(), rc)))["Perbankan"]
    assert (out["E4"].value, out["E5"].value, out["E6"].value) == (150, "=E4", 300)
    assert pd.isna(em.rencana(df, {}, {"A GROUP": None}, ["Perbankan"])["Limit Baru"]).all()


def test_sheet_awal_ikut_yang_tampil():
    df = em.baca_emiten(EMITEN.read_bytes())
    # di file ini "Perbankan" & "Non Perbankan (2)" di-hide; yang tampil: Non Perbankan & Perbankan (2)
    assert em.sheet_awal(df) == ["Non Perbankan", "Perbankan (2)"]


def test_hasil_rumus_turunan_ikut_diperbarui():
    nama, lim = _limit_template()
    lim["BARITO PACIFIC GROUP"] = 433.0
    lim["BRI GROUP+)"] = 800.0
    ent = rapikan_entitas(entitas_default())
    data = EMITEN.read_bytes()
    df = em.baca_emiten(data)
    peta = {g: em.petakan(g, nama, ent)[0] for g in df["Group"].unique()}
    rc = em.rencana(df, lim, peta, em.sheet_awal(df))
    out, n_rumus, catatan = em.tulis_emiten_lengkap(data, rc)
    assert n_rumus > 0 and catatan == []
    v = load_workbook(BytesIO(out), data_only=True)                      # hasil tersimpan (tanpa Excel)
    np_, pb = v["Non Perbankan"], v["Perbankan (2)"]
    assert np_["T4"].value == 0.5 * 0.5 * 433                            # =50%*(1/2)*U4
    assert np_["T21"].value == 0.5 * (1 / 3) * 800                       # Pegadaian =(50%*(1/3)*U21)
    assert np_["S4"].value in ("Benar", "Salah")
    assert pb["Z14"].value == 2 * (1 / 3) * 800                          # BRI =200%*(1/3)*AA14
    assert pb["AD17"].value == np_["T21"].value                          # rujukan antar-sheet ='Non Perbankan'!T21
    asli = load_workbook(BytesIO(data), data_only=True)
    assert v["Perbandingan"]["M4"].value == asli["Perbandingan"]["M4"].value   # nilai lain identik
    assert v["Perbankan"]["Z14"].value == asli["Perbankan"]["Z14"].value       # sheet tersembunyi tidak disentuh
    assert v["Non Perbankan"]["D4"].value == asli["Non Perbankan"]["D4"].value  # rumus lain tidak dihitung ulang
