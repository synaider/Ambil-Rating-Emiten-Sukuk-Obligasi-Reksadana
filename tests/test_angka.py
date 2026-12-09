"""Uji angka format Indonesia untuk Total Aset Investasi (desimal tidak dibatasi)."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from core.angka import format_id, parse_id  # noqa: E402


def test_parse_id():
    kasus = {"6182,063121329": 6182.063121329, "6.182,063121329": 6182.063121329, "6182.063121329": 6182.063121329,
             "6,182.063121329": 6182.063121329, "6182,06": 6182.06, "6182": 6182.0, "6.182": 6182.0,
             "1.234.567,5": 1234567.5, " 6 182,5 ": 6182.5, "0,000000001": 1e-9, "6182,0631213290001": 6182.0631213290001}
    for teks, nilai in kasus.items():
        assert parse_id(teks) == nilai, teks
    for salah in ("", "abc", "6182,06x", "1,2,3", "--1"):
        assert parse_id(salah) is None, salah


def test_format_id_bolak_balik():
    assert format_id(6182.063121329) == "6.182,063121329"
    assert format_id(6182.063121329, ribuan=False) == "6182,063121329"
    assert format_id(6182.0) == "6.182" and format_id(0.5) == "0,5" and format_id(None) == ""
    for v in (6182.063121329, 6182.06, 1234567.891011, 0.1 + 0.2, 618.2063121329):
        assert parse_id(format_id(v)) == v and parse_id(format_id(v, ribuan=False)) == v
