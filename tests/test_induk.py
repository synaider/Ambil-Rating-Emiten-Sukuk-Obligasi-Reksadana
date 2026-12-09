"""Uji 'ikut induk group': entitas yang ratingnya >= 3 tahun tidak diperbarui mengikuti rating induk group-nya
(mis. Bank Raya → BRI GROUP)."""
import sys
from datetime import date
from io import BytesIO
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from core.export_sumber import tulis_sheet_sumber  # noqa: E402
from core.pefindo import DataEmiten  # noqa: E402
from core.sumber import (KOLOM_FITCH, cek_group, entitas_default, grup_induk, keterangan, rapikan_entitas,  # noqa: E402
                         rapikan_fitch, status_temuan)


def emiten(kode, rilis, rating=None, upd=None):
    return DataEmiten(kode=kode, url=f"https://www.pefindo.com/rating-action-reports/rating-report/{kode}",
                      rating=rating, outlook="Stable" if rating else None, tgl_update=upd, rilis=rilis)


class PefindoPalsu:
    def __init__(self, data):
        self.data = data

    def ambil(self, kode):
        return (self.data[kode], "") if kode in self.data else (None, f"kode {kode} tidak ada di pefindo.com")


# Data seperti halaman PEFINDO asli: Bank Raya (AGRO) terakhir diperingkat Maret 2022, tanpa kotak rating terkini.
AGRO = emiten("AGRO", [(date(2021, 3, 8), 'BRI Agro\'s rating affirmed at "idAA" with stable outlook'),
                       (date(2022, 3, 7), 'PT Bank Raya Indonesia Tbk rated "idAA"'),
                       (date(2022, 5, 9), 'Bank Raya\'s maturing bond rated "idAA"')])
BBRI = emiten("BBRI", [(date(2025, 9, 17), "PEFINDO has affirmed its idAAA ratings to PT Bank Rakyat Indonesia "
                                           "(Persero) Tbk (BBRI) and its outstanding bonds"),
                       (date(2026, 9, 3), "PEFINDO has affirmed its idAAA ratings to PT Bank Rakyat Indonesia "
                                          "(Persero) Tbk (BBRI) and its outstanding bonds")], "idAAA", date(2026, 9, 3))
# anggota group dengan rating lama tetapi belum 3 tahun
LAMA = emiten("LAMA", [(date(2025, 3, 1), 'PEFINDO assigns "idA" rating to PT Lama Sekali Tbk')])
PEF = PefindoPalsu({"AGRO": AGRO, "BBRI": BBRI, "LAMA": LAMA})
FIT = rapikan_fitch(pd.DataFrame(columns=KOLOM_FITCH))
ENT = rapikan_entitas(pd.DataFrame([
    {"Group": "BRI GROUP", "Urutan": 1, "Entitas": "PT Bank Rakyat Indonesia (Persero) Tbk", "Kode PEFINDO": "BBRI"},
    {"Group": "BRI GROUP", "Urutan": 2, "Entitas": "PT Bank Raya Indonesia Tbk", "Kode PEFINDO": "AGRO"},
    {"Group": "BRI GROUP", "Urutan": 3, "Entitas": "PT Lama Sekali Tbk", "Kode PEFINDO": "LAMA"},
    {"Group": "BANK RAYA INDONESIA", "Urutan": 1, "Entitas": "PT Bank Raya Indonesia Tbk", "Kode PEFINDO": "AGRO"},
    {"Group": "LAMA GROUP", "Urutan": 1, "Entitas": "PT Lama Sekali Tbk", "Kode PEFINDO": "LAMA"},
    {"Group": "SENDIRI GROUP", "Urutan": 1, "Entitas": "PT Sendiri", "Kode PEFINDO": "AGRO"},
]))


def test_grup_induk():
    assert grup_induk("BANK RAYA INDONESIA", ENT) == ["BRI GROUP"]
    assert grup_induk("BRI GROUP", ENT) == []                   # entitas utama, bukan anggota group lain
    assert grup_induk("GROUP TIDAK ADA", ENT) == []
    # pengaturan bawaan aplikasi: Bank Raya tercatat sebagai anggota BRI GROUP
    assert grup_induk("BANK RAYA INDONESIA", rapikan_entitas(entitas_default())) == ["BRI GROUP"]


def test_bank_raya_ikut_bri():
    tm = cek_group("BANK RAYA INDONESIA", ENT, FIT, date(2026, 12, 9), PEF)
    assert (tm.rating, tm.lembaga, tm.induk, tm.lama) == ("idAAA", "PEFINDO", "BRI GROUP", False), tm
    assert tm.entitas == "PT Bank Rakyat Indonesia (Persero) Tbk" and tm.tanggal == date(2026, 9, 3)
    assert status_temuan(tm) == "✅ PEFINDO (ikut induk)"
    ket = keterangan(tm)
    assert "idAA (PEFINDO 07/03/2022)" in ket and "induk group BRI GROUP" in ket and "anggota group" not in ket
    # tanpa aturan induk (perilaku lama) → rating lama idAA
    lama = cek_group("BANK RAYA INDONESIA", ENT, FIT, date(2026, 12, 9), PEF, ikut_induk=False)
    assert (lama.rating, lama.lama) == ("idAA", True)


def test_belum_3_tahun_tetap_rating_lama():
    # rating terakhir 1 Mar 2025: per 9 Des 2026 sudah > 13 bulan tetapi < 3 tahun → ⚠️ rating lama, tidak ikut induk
    tm = cek_group("LAMA GROUP", ENT, FIT, date(2026, 12, 9), PEF)
    assert (tm.rating, tm.lama, tm.induk) == ("idA", True, None)
    assert status_temuan(tm) == "⚠️ Rating lama"


def test_tepat_3_tahun_dan_tanggal_periode():
    ent = ENT[ENT["Kode PEFINDO"] != "LAMA"]
    # 3 tahun sejak 7/3/2022 = 6/3/2025 (3 x 365 hari)
    assert cek_group("BANK RAYA INDONESIA", ent, FIT, date(2025, 3, 5), PEF).induk is None
    tm = cek_group("BANK RAYA INDONESIA", ent, FIT, date(2025, 3, 6), PEF)   # BRI belum punya rilis → rating lama
    assert (tm.rating, tm.lama, tm.induk) == ("idAA", True, None)
    assert any("induk group BRI GROUP" in j for j in tm.jejak)
    tm = cek_group("BANK RAYA INDONESIA", ent, FIT, date(2025, 9, 17), PEF)                   # BRI terbit 17/9/2025
    assert (tm.rating, tm.induk, tm.tanggal) == ("idAAA", "BRI GROUP", date(2025, 9, 17))


def test_tidak_punya_induk_tetap_seperti_biasa():
    # entitas sama (AGRO) tetapi sebagai entitas utama group tersendiri yang tidak tercatat sebagai anggota → rating lama
    ent = ENT[ENT["Group"] != "BANK RAYA INDONESIA"]
    tm = cek_group("SENDIRI GROUP", ent[ent["Group"] != "BRI GROUP"], FIT, date(2026, 12, 9), PEF)
    assert (tm.rating, tm.lama, tm.induk) == ("idAA", True, None)


def test_status_di_sheet_sumber():
    wb = Workbook()
    ws = wb.active
    ws.cell(5, 6, "idAAA")
    tulis_sheet_sumber(wb, ws, date(2026, 12, 9), [{"Counterparty": "BANK RAYA INDONESIA", "_ok": True,
                                                    "Rating periode ini": "idAAA", "Lembaga": "PEFINDO",
                                                    "_induk": "BRI GROUP", "_lama": False}],
                       {"BANK RAYA INDONESIA": "idAAA"}, {"BANK RAYA INDONESIA": 5})
    buf = BytesIO()
    wb.save(buf)
    assert wb["Sumber Rating"]["J5"].value.startswith("Mengikuti induk group BRI GROUP (PEFINDO)")
