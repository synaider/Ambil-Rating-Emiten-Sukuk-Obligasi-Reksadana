"""Uji pembacaan halaman PEFINDO dengan struktur seperti situs asli + data asli Des 2026 (tanpa internet).
Di situs asli "id" dan "AAA" ada di elemen terpisah → teks hasil ekstraksi menjadi "id AAA"."""
import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import pandas as pd  # noqa: E402

from core.pefindo import parse_halaman_emiten  # noqa: E402
from core.sumber import (cek_group, keterangan, rapikan_entitas, rapikan_fitch, status_temuan)  # noqa: E402
from core.teks_rating import cari_tanggal  # noqa: E402
from core.teks_rating import baca_judul  # noqa: E402
from data_pefindo_des2026 import HARAPAN, JUDUL, KOTAK, NAMA, RILIS, TGL  # noqa: E402


def halaman(kode: str) -> str:
    kotak = KOTAK.get(kode)
    if kotak:
        rating, outlook, upd = kotak
        huruf = rating[2:]
        box = (f'<div class="rating-box"><p class="label">Corporate Rating/Outlook</p>'
               f'<p class="rating"><span class="small">id</span><span class="big">{huruf}</span></p>'
               f'<p class="outlook">{outlook}</p><p class="upd">Updated on {upd}</p></div>')
    else:
        box = ""
    baris = "".join(f"<tr><td>{t}</td><td>{j}</td></tr>" for t, j in RILIS.get(kode, []))
    return f"""<html><head><title>PEFINDO</title><script>var x = "Corporate Rating/Outlook idD";</script></head><body>
<nav><a>Home</a><a>Rating Action Reports</a></nav>
<div class="container"><h3>Ratings Report</h3><a class="btn">Back to Rating History</a>
<div class="card"><div class="left"><h2>{NAMA.get(kode, 'Perusahaan ' + kode)}</h2><h2>({kode})</h2></div>{box}</div>
<h2>Press Release</h2><div><span>Search</span><input placeholder="Select Date"><span>To</span></div>
<table><thead><tr><th>Release Date</th><th>Title</th></tr></thead><tbody>{baris}</tbody></table>
<h2>Rating Rationale</h2><table><thead><tr><th>Release Date</th><th>Title</th></tr></thead>
<tbody><tr><td>1 Jan 2026</td><td>Rationale idD for {kode} (harus diabaikan)</td></tr></tbody></table>
</div></body></html>"""


class PefPalsu:
    def ambil(self, kode):
        if kode not in KOTAK:
            return None, f"kode {kode} tidak ada di pefindo.com"
        return parse_halaman_emiten(halaman(kode), kode, f"https://www.pefindo.com/x/{kode}"), ""


def _ent(rows):
    return rapikan_entitas(pd.DataFrame(rows))


FIT0 = rapikan_fitch(pd.DataFrame(columns=["Entitas", "Tanggal", "Rating"]))


def test_kotak_rating_terpecah_dan_nama():
    d = parse_halaman_emiten(halaman("ISAT"), "ISAT")
    assert (d.rating, d.outlook, d.tgl_update) == ("idAAA", "Stable", date(2026, 5, 12))
    assert d.nama == "Indosat Tbk."
    d = parse_halaman_emiten(halaman("BRPT"), "BRPT")
    assert (d.rating, d.nama) == ("idA+", "Barito Pacific Tbk.")
    d = parse_halaman_emiten(halaman("PTPP"), "PTPP")             # "idSD -" → outlook kosong, bukan "idSD-"
    assert (d.rating, d.outlook) == ("idSD", None)
    d = parse_halaman_emiten(halaman("AGRO"), "AGRO")
    assert d.rating is None and d.nama == "Bank Raya Indonesia, Tbk."
    assert len(d.rilis) == 11                                   # tabel Rating Rationale tidak ikut


def test_klasifikasi_judul_asli():
    salah = [(k, baca_judul(j, "PEFINDO")["tingkat"], harap, j) for k, j, harap in JUDUL
             if not (baca_judul(j, "PEFINDO")["tingkat"] == harap
                     or (harap == "lain" and baca_judul(j, "PEFINDO")["tingkat"] != "perusahaan"))]
    assert not salah, salah
    assert len(JUDUL) >= 60


def test_semua_emiten_des_2026():
    salah = []
    for kode, (rating, tgl, lama) in HARAPAN.items():
        ent = _ent([{"Group": f"G {kode}", "Urutan": 1, "Entitas": NAMA.get(kode, kode), "Kode PEFINDO": kode}])
        tm = cek_group(f"G {kode}", ent, FIT0, TGL, PefPalsu())
        dapat = (tm.rating, tm.tanggal, tm.lama)
        harap = (rating, cari_tanggal(tgl)[0], lama)
        if dapat != harap:
            salah.append((kode, dapat, harap, keterangan(tm)))
    assert not salah, salah


def test_bank_raya_pakai_rating_terakhir():
    ent = _ent([{"Group": "BANK RAYA INDONESIA", "Urutan": 1, "Entitas": "PT Bank Raya Indonesia Tbk", "Kode PEFINDO": "AGRO"}])
    tm = cek_group("BANK RAYA INDONESIA", ent, FIT0, TGL, PefPalsu())
    assert (tm.rating, tm.lembaga, tm.lama) == ("idAA", "PEFINDO", True)
    k = keterangan(tm)
    assert "rating terakhir yang tersedia" in k and "Fitch PT Bank Raya Indonesia Tbk: belum ada di tabel Fitch" in k
    assert status_temuan(tm) == "⚠️ Rating lama" and "fitchratings.com" in tm.url_fitch


def test_group_astra_turun_ke_anggota_bukan_rating_lama():
    ent = _ent([{"Group": "ASTRA GROUP", "Urutan": 1, "Entitas": "PT Astra International Tbk", "Kode PEFINDO": "ASII"},
                {"Group": "ASTRA GROUP", "Urutan": 2, "Entitas": "PT Astra Sedaya Finance", "Kode PEFINDO": "ASDF"}])
    tm = cek_group("ASTRA GROUP", ent, FIT0, TGL, PefPalsu())
    assert (tm.rating, tm.entitas, tm.lama) == ("idAAA", "PT Astra Sedaya Finance", False)


def test_rating_lama_kalah_dari_fitch_yang_berlaku():
    ent = _ent([{"Group": "OCBC GROUP", "Urutan": 1, "Entitas": "PT Bank OCBC NISP Tbk", "Kode PEFINDO": "NISP"}])
    fit = rapikan_fitch(pd.DataFrame([{"Entitas": "PT Bank OCBC NISP Tbk", "Tanggal": "2026-03-12", "Rating": "AAA(idn)"}]))
    tm = cek_group("OCBC GROUP", ent, fit, TGL, PefPalsu())
    assert (tm.rating, tm.lembaga, tm.lama) == ("AAA(idn)", "Fitch", False)


def test_jpfa_fitch_nasional_dipakai_internasional_tidak():
    ent = _ent([{"Group": "JAPFA", "Urutan": 1, "Entitas": "Japfa Comfeed Indonesia, Tbk.", "Kode PEFINDO": "JPFA"}])
    fit = rapikan_fitch(pd.DataFrame([
        {"Entitas": "Japfa Comfeed Indonesia, Tbk.", "Tanggal": "2026-04-23", "Rating": "B+", "Keterangan": "LT IDR"},
        {"Entitas": "Japfa Comfeed Indonesia, Tbk.", "Tanggal": "2026-04-23", "Rating": "A(idn)", "Outlook": "Rating Watch Positive"}]))
    tm = cek_group("JAPFA", ent, fit, TGL, PefPalsu())
    assert (tm.rating, tm.lembaga, tm.lama) == ("A(idn)", "Fitch", False)


def test_bangkok_bank_bbb_internasional_dikonversi_idAAA():
    ent = _ent([{"Group": "BANGKOK BANK PC LIMITED", "Urutan": 1, "Entitas": "Bangkok Bank Public Company Limited"}])
    fit = rapikan_fitch(pd.DataFrame([
        {"Entitas": "Bangkok Bank Public Company Limited", "Tanggal": "2026-09-22", "Rating": "BBB", "Outlook": "Stable"},
        {"Entitas": "Bangkok Bank Public Company Limited", "Tanggal": "2026-09-22", "Rating": "AA+(tha)"}]))
    tm = cek_group("BANGKOK BANK PC LIMITED", ent, fit, TGL, PefPalsu())
    assert (tm.rating, tm.lembaga, tm.tanggal, tm.lama) == ("idAAA", "Fitch", date(2026, 9, 22), False)
    assert status_temuan(tm) == "✅ Fitch (konversi)" and "BBB (internasional) → idAAA" in keterangan(tm)
    # di bawah rating negara (BBB-) → tidak dikonversi, rating file dipertahankan + info
    fit2 = rapikan_fitch(pd.DataFrame([{"Entitas": "Bangkok Bank Public Company Limited", "Tanggal": "2026-09-22",
                                        "Rating": "BBB-"}]))
    tm = cek_group("BANGKOK BANK PC LIMITED", ent, fit2, TGL, PefPalsu())
    assert tm.rating is None and "BBB- (22/09/2026)" in keterangan(tm)
    # rating nasional (idn) selalu didahulukan
    fit3 = rapikan_fitch(pd.concat([fit, pd.DataFrame([{"Entitas": "Bangkok Bank Public Company Limited",
                                                         "Tanggal": "2026-08-01", "Rating": "AA(idn)"}])]))
    assert cek_group("BANGKOK BANK PC LIMITED", ent, fit3, TGL, PefPalsu()).rating == "AA(idn)"


def test_data_fitch_awal_bangkok():
    from core.sumber import muat_pengaturan
    _, fit, _ = muat_pengaturan(Path("/tidak/ada/pengaturan.xlsx"))
    bb = fit[fit["Entitas"] == "Bangkok Bank Public Company Limited"]
    assert set(bb["Rating"]) == {"BBB", "AA+(tha)"} and bb["Tanggal"].dt.date.eq(date(2026, 9, 22)).all()


def test_kode_di_kolom_counterparty_dianggap_kode():
    from core.daftar import baca_daftar
    snap = {"nonmi": [{"Nama": "BRI GROUP+)", "Baris": 7, "Rating": "idAAA"}]}
    ent = _ent([{"Group": "BRI GROUP", "Urutan": 1, "Entitas": "PT BRI", "Kode PEFINDO": "BBRI"}])
    df = pd.DataFrame([{"Counterparty": "BRI GROUP+)", "Kode PEFINDO": "BBRI", "_baris": 7},
                       {"Counterparty": "JPFA", "Kode PEFINDO": None, "_baris": None},
                       {"Counterparty": "Japfa Group", "Kode PEFINDO": None, "_baris": None}])
    items, masalah = baca_daftar(df, snap, ent)
    assert not masalah
    assert [(it["Nama"], it["Kode"]) for it in items] == [("BRI GROUP+)", "BBRI"), ("", "JPFA"), ("Japfa Group", None)]


def test_tempel_tabel_ratings_fitch():
    from core.teks_rating import parse_tabel_fitch
    teks = ("01 Ratings\nRATING\tACTION\tDATE\tTYPE\nBBB\tAffirmed\t22-Sep-2026\tLong Term Issuer Default Rating\n"
            "F2\tAffirmed\t22-Sep-2026\tShort Term Issuer Default Rating\n"
            "AA+(tha)\tAffirmed\t22-Sep-2026\tNational Long Term Rating\nbbb\tAffirmed\t22-Sep-2026\tViability Rating")
    p = parse_tabel_fitch(teks, "Bangkok Bank Public Company Limited")
    assert list(zip(p["Rating"], p["Skala"])) == [("BBB", "Internasional"), ("AA+(tha)", "Nasional negara lain")]
    assert p["Tanggal"].dt.date.tolist() == [date(2026, 9, 22)] * 2 and p["Simpan"].all()
    p = parse_tabel_fitch("A(idn)\nRating Watch On\n23-Apr-2026\nNational Long Term Rating", "Japfa")
    assert (p.iloc[0]["Rating"], p.iloc[0]["Skala"]) == ("A(idn)", "Nasional Indonesia")
