"""Uji pembaca PDF Rating Announcement PEFINDO (kata tiruan dengan posisi seperti PDF asli Nov 2026)."""
import os
import sys
from datetime import date
from io import BytesIO
from pathlib import Path

import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from core import ra_pefindo as ra  # noqa: E402


def w(text, x0, top, x1=None, size=5.5, font="ABCDEF+ArialMT"):
    x1 = x0 + len(text) * 2.6 if x1 is None else x1
    return {"text": text, "x0": x0, "x1": x1, "top": top, "bottom": top + size, "size": size, "fontname": font}


def header(geser=0.0):
    kata = [w("PEFINDO", 11.6, 38.1, size=6.5, font="X+Tahoma"), w("30", 941.5, 39.0, size=6.5, font="X+Tahoma"),
            w("November", 950.5, 39.0, size=6.5, font="X+Tahoma"), w("2026", 981.6, 39.0, size=6.5, font="X+Tahoma"),
            w("Sektor", 16.4, 56.7, size=6.5, font="X+Arial-Black")]
    for t, x in zip(["Nilai", "Tanggal", "Tanggal", "Jadwal", "Wali", "Peringkat", "Tanggal", "Peringkat", "Tanggal",
                     "Tanggal", "Outlook", "Status"], ra._JUDUL_X0):
        kata.append(w(t, x + geser, 56.7, size=6.5, font="X+Arial-Black"))
    kata.append(w("Berakhir", 797.6 + geser, 97.2, size=6.5, font="X+Arial-Black"))
    return kata


def rating(teks, x0, top, akhiran=None):
    """'id' kecil (3.7 pt, sedikit lebih rendah) + huruf rating + akhiran kecil — seperti di PDF asli."""
    kata = [w("id", x0, top + 2.4, x1=x0 + 2.9, size=3.7), w(teks, x0 + 2.9, top, x1=x0 + 2.9 + len(teks) * 3.7)]
    if akhiran:
        kata.append(w(akhiran, kata[-1]["x1"] - 0.2, top + 2.4, size=3.7))
    return kata


def baris_efek(top, nama, emisi, jt, kupon, jadwal, wali, prev, tgl_prev, cur, tgl, akhir, outlook="-", status="-",
               akhiran=None, x_nama=41.0):
    kata = [w(nama, x_nama, top)]
    for t, x in ((emisi, 314.3), (jt, 346.0), (kupon, 397.4), (jadwal, 450.1), (wali, 480.1)):
        if t:
            kata.append(w(t, x, top))
    kata += rating(prev, 614.0, top, akhiran) if prev != "N.A." else [w("N.A.", 615.0, top)]
    kata.append(w(tgl_prev, 670.6, top))
    kata += rating(cur, 723.0, top, akhiran)
    kata += [w(tgl, 758.5, top), w(akhir, 801.7, top), w(outlook, 862.8, top), w(status, 948.8, top)]
    return kata


def halaman_tiruan(geser=0.0):
    """geser: seluruh kolom data (dan judulnya) bergeser ke kanan → batas kolom harus ikut menyesuaikan."""
    k = header(geser)
    k += [w("Konstruksi dan Rekayasa", 16.3, 105.8, size=6.5, font="X+Arial-BoldItalicMT"),
          w("Adhi Karya (Persero) Tbk.", 16.2, 121.5)]
    # "Peringkat perusahaan idCCC/CreditWatch | dengan Implikasi Negatif" terbungkus ke baris berikutnya
    k += [w("Peringkat perusahaan", 41.0, 129.1), w("id", 597.2, 131.5, x1=600.1, size=3.7),
          w("CCC/", 600.1, 129.0, x1=613.5), w("CreditWatch", 613.5, 129.0, x1=644.0), w("24-Agu-26", 670.6, 129.1),
          *rating("SD", 724.8, 129.0), w("15-Sep-26", 758.5, 129.1), w("1-Mar-27", 801.7, 129.1),
          w("-", 868.5, 129.1), w("-", 948.8, 129.1),
          w("dengan", 590.6, 136.6, x1=609.2), w("Implikasi", 610.8, 136.6, x1=632.2),
          w("Negatif", 633.7, 136.6, x1=651.3)]
    k += baris_efek(151.8, "Obligasi Berkelanjutan III Tahap III Tahun 2022 Seri B", "667,50", "24-Mei-27", "24-Nov-26",
                    "Q", "Bank Mega Tbk", "CCC", "24-Agu-26", "D", "15-Sep-26", "1-Mar-27")
    # status terbungkus: "Telah Dilunasi & Peringkat | Ditarik"
    k += baris_efek(159.3, "Sukuk Ijarah I Tahun 2016 Seri C", "96,00", "22-Nov-26", "22-Nov-26", "Q",
                    "Bank Mega Tbk", "AAA", "10-Sep-25", "AAA", "8-Sep-26", "22-Nov-26", akhiran="(sy)",
                    status="Telah Dilunasi & Peringkat")
    k[-1]["x0"], k[-1]["x1"] = 914.8, 984.2
    k += [w("Ditarik", 941.0, 166.2)]
    k += [w("Asuransi dan Penjaminan", 16.3, 175.0, size=6.5, font="X+Arial-BoldItalicMT"),
          w("Asuransi Central Asia - Peringkat perusahaan", 16.2, 182.6), w("N.A.", 615.0, 182.6),
          w("N.A.", 675.0, 182.6), *rating("AA-", 723.0, 182.6), w("12-Feb-26", 758.5, 182.6),
          w("1-Feb-27", 801.7, 182.6), w("Stabil", 862.8, 182.6), w("-", 948.8, 182.6)]
    k += [w("Reasuransi Indonesia Utama (Persero)", 16.2, 190.0)]
    k += baris_efek(197.5, "Obligasi Wajib Konversi I Tahun 2014", "900,00", "CNVD", "CNVD", "Q", "Mandiri Sekuritas",
                    "A-", "2-Des-24", "A-", "3-Des-25", "1-Des-26", status="Dalam Proses Peninjauan")
    k += [w("CNVD = Tanggal Konversi = 31 Des 2027", 41.0, 205.0)]
    k += [w("Bank Muamalat Indonesia Tbk.", 16.2, 212.5)]
    # tanpa wali amanat, angka emisi terpecah ("2.44" + "0,86") seperti teks tebal di PDF asli
    k += baris_efek(220.0, "Sukuk Mudharabah Tahun 2021", None, "15-Nov-41", "15-Nov-26", "A", None, "A+", "4-Agu-25",
                    "A+", "10-Agu-26", "1-Agu-27", akhiran="(sy)")
    k += [w("2.44", 309.6, 220.0, x1=320.0), w("0,86", 320.0, 220.0, x1=331.4)]
    k += [w("Penawaran Umum Berkelanjutan (PUB)", 16.2, 243.0, size=5.0, font="X+Arial-BoldMT"),
          w("Suatu jenis penawaran umum", 16.2, 250.0, size=5.0), w("29/29", 981.0, 571.0, size=5.5, font="X+Tahoma")]
    for x in k:
        if x["x0"] > 280 and x["top"] > 100:
            x["x0"] += geser
            x["x1"] += geser
    return k


def test_helper():
    assert ra.ke_tanggal("5-Mei-25") == pd.Timestamp(2025, 5, 5)
    assert ra.ke_tanggal("29-Des-26") == pd.Timestamp(2026, 12, 29)
    assert ra.ke_tanggal("1-Agu-27") == pd.Timestamp(2027, 8, 1)
    assert ra.ke_tanggal("CNVD") is None and ra.ke_tanggal("N.A.") is None
    assert ra.ke_angka("1.200,00") == 1200.0 and ra.ke_angka("40,00") == 40.0 and ra.ke_angka("USD12.31 jt") is None
    assert ra.pisah_outlook("idAA+/Stabil") == ("idAA+", "Stabil")
    assert ra.pisah_outlook("idCCC/CreditWatch dengan Implikasi Negatif") == ("idCCC", "CreditWatch dengan Implikasi Negatif")
    assert ra.pisah_outlook("N.A.") == (None, None)
    jenis = {"Peringkat perusahaan": "Peringkat Perusahaan", "Sukuk Ijarah Berkelanjutan II Tahap I Tahun 2017 Seri D": "Sukuk",
             "Sukuk Wakalah Bi Al-Istitsmar Subordinasi I Tahun 2025 Seri A": "Sukuk",
             "Obligasi Subordinasi Berkelanjutan IV Tahap I Tahun 2024": "Obligasi Subordinasi",
             "Obligasi Berwawasan Lingkungan I Tahun 2022 Seri B": "Obligasi",
             "Obligasi USD Berkelanjutan I Tahap I Tahun 2023 Seri B": "Obligasi",
             "Obligasi Wajib Konversi I Tahun 2014": "Obligasi Wajib Konversi", "MTN VIII Seri A": "MTN / LTN / Surat Utang",
             "LTN I Tahun 2024 Tahap I": "MTN / LTN / Surat Utang",
             "Surat Utang Jangka Panjang Tahun 2020 Seri A": "MTN / LTN / Surat Utang",
             "Surat Berharga Komersial Berkelanjutan I Tahap I Tahun 2025 Seri D": "Surat Berharga Komersial",
             "Surat Berharga Perpetual Berkelanjutan I Tahap I Tahun 2024": "Surat Berharga Perpetual",
             "EBA-SP SMF-BTN05 Kelas A Seri A2": "EBA", "EBAS-SP SMF-BRIS01 Kelas A": "EBA",
             "KIK EBA Syariah BRI-MI PT Jakarta Lingkar Baratsatu Kelas A": "EBA", "Project Rating": "Project Rating"}
    for n, j in jenis.items():
        assert ra.jenis_efek(n) == j, n
    assert ra.tanggal_dari_nama_file("90f3268b-RA-2026-11-30-id.pdf") == date(2026, 11, 30)
    assert ra.tanggal_laporan("PEFINDO 30 November 2026 Credit") == date(2026, 11, 30)
    assert ra.arti_akhiran("idAAA(sy)(cg)") == ["(sy) = memenuhi prinsip Syariah", "(cg) = dijamin pihak ketiga"]


@pytest.mark.parametrize("geser", [0.0, 12.0])
def test_susun_tabel(geser):
    lap = ra.susun_tabel([halaman_tiruan(geser)], "RA-2026-11-30-id.pdf")
    d = lap.data.set_index("Efek")
    assert lap.tanggal == date(2026, 11, 30) and len(d) == 6, d
    adhi = lap.data.iloc[0]
    assert (adhi["Sektor"], adhi["Perusahaan"], adhi["Efek"]) == ("Konstruksi dan Rekayasa", "Adhi Karya (Persero) Tbk.",
                                                                  "Peringkat perusahaan")
    assert (adhi["Peringkat Sebelumnya"], adhi["Outlook Sebelumnya"], adhi["Peringkat"]) == \
        ("idCCC", "CreditWatch dengan Implikasi Negatif", "idSD")
    ob = d.loc["Obligasi Berkelanjutan III Tahap III Tahun 2022 Seri B"]
    assert (ob["Jenis"], ob["Nilai Emisi (Rp miliar)"], ob["Wali Amanat"], ob["Peringkat"]) == \
        ("Obligasi", 667.5, "Bank Mega Tbk", "idD")
    assert ob["Jatuh Tempo"] == pd.Timestamp(2027, 5, 24) and ob["Jadwal Kupon"] == "Q"
    sk = d.loc["Sukuk Ijarah I Tahun 2016 Seri C"]
    assert (sk["Jenis"], sk["Peringkat"], sk["Status"]) == ("Sukuk", "idAAA(sy)", "Telah Dilunasi & Peringkat Ditarik")
    assert ra.tidak_aktif(sk["Status"])
    aca = d.loc["Peringkat perusahaan"].iloc[-1]
    assert (aca["Perusahaan"], aca["Peringkat"], aca["Outlook"], aca["Sektor"]) == \
        ("Asuransi Central Asia", "idAA-", "Stabil", "Asuransi dan Penjaminan")
    owk = d.loc["Obligasi Wajib Konversi I Tahun 2014"]
    assert owk["Perusahaan"] == "Reasuransi Indonesia Utama (Persero)" and pd.isna(owk["Jatuh Tempo"])
    assert "CNVD = Tanggal Konversi" in owk["Catatan"] and owk["Status"] == "Dalam Proses Peninjauan"
    mua = d.loc["Sukuk Mudharabah Tahun 2021"]
    assert (mua["Nilai Emisi"], mua["Nilai Emisi (Rp miliar)"], mua["Peringkat"]) == ("2.440,86", 2440.86, "idA+(sy)")
    assert pd.isna(mua["Wali Amanat"])
    # legenda di akhir PDF tidak ikut terbaca sebagai perusahaan
    assert not lap.data["Perusahaan"].str.contains("Penawaran").any()


def test_cari():
    df = ra.susun_tabel([halaman_tiruan()]).data
    assert list(ra.cari(df, "adhi obligasi")["Efek"]) == ["Obligasi Berkelanjutan III Tahap III Tahun 2022 Seri B"]
    assert len(ra.cari(df, "PT Adhi Karya Tbk")) == 3                  # PT/Tbk diabaikan
    assert list(ra.cari(df, "sukuk tahun 2016 seri c")["Efek"]) == ["Sukuk Ijarah I Tahun 2016 Seri C"]
    assert ra.cari(df, "berkelanjutan II").empty                       # "II" tidak cocok dengan "III"
    assert set(ra.cari(df, "", ["Sukuk"])["Efek"]) == {"Sukuk Ijarah I Tahun 2016 Seri C", "Sukuk Mudharabah Tahun 2021"}
    assert list(ra.cari(df, "", ["Sukuk"], aktif_saja=True)["Efek"]) == ["Sukuk Mudharabah Tahun 2021"]
    assert len(ra.cari(df, "mega")) == 2                                # wali amanat ikut dicari
    assert len(ra.cari(df, "mand")) == 1                               # awalan kata cukup (Mandiri Sekuritas)


def test_potong_pdf_dan_excel():
    from pypdf import PdfReader, PdfWriter

    wr = PdfWriter()
    for _ in range(3):
        wr.add_blank_page(width=1008, height=612)
    buf = BytesIO()
    wr.write(buf)
    out = ra.potong_pdf(buf.getvalue(), [3, 2, 3], [(2, 41.0, 151.8, 980.0, 157.3)])
    rd = PdfReader(BytesIO(out))
    assert len(rd.pages) == 2
    ann = rd.pages[0].get("/Annots")
    assert ann and ann[0].get_object()["/Subtype"] == "/Highlight"
    rect = [float(v) for v in ann[0].get_object()["/Rect"]]
    assert rect[1] < 612 - 157.3 < 612 - 151.8 < rect[3]               # koordinat PDF dihitung dari bawah
    xls = ra.ke_excel(ra.susun_tabel([halaman_tiruan()]).data)
    x = pd.read_excel(BytesIO(xls))
    assert "Efek" in x.columns and "_kotak" not in x.columns and len(x) == 6


def test_nama_file_standar():
    assert ra.nama_file_standar(date(2026, 11, 30)) == "RA-2026-11-30-id.pdf"
    assert ra.tanggal_dari_nama_file(ra.nama_file_standar(date(2026, 10, 31))) == date(2026, 10, 31)


@pytest.mark.skipif(not os.getenv("RA_PDF"), reason="set RA_PDF=path PDF Rating Announcement asli untuk uji ini")
def test_pdf_asli():
    data = Path(os.environ["RA_PDF"]).read_bytes()
    lap = ra.baca_pdf(data, Path(os.environ["RA_PDF"]).name)
    d = lap.data
    assert len(d) > 500 and d["Peringkat"].notna().mean() > 0.99
    assert d["Perusahaan"].notna().all() and d["Tgl Peringkat"].notna().mean() > 0.99
    if lap.tanggal == date(2026, 11, 30):
        assert len(d) == 1377 and d["Perusahaan"].nunique() == 229
        bbri = ra.cari(d, "bank rakyat indonesia persero peringkat perusahaan").iloc[0]
        assert (bbri["Peringkat"], bbri["Tgl Peringkat"]) == ("idAAA", pd.Timestamp(2026, 9, 1))
        ikp = ra.cari(d, "indah kiat")
        ikp = ikp[ikp["Efek"] == "Sukuk Mudharabah Berkelanjutan II Tahap II Tahun 2022 Seri C"].iloc[0]
        assert (ikp["Peringkat"], ikp["Halaman"], ikp["Nilai Emisi"]) == ("idA+(sy)", 17, "69,38")
