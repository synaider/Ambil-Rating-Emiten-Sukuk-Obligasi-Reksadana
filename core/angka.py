"""Angka format Indonesia (koma desimal, titik ribuan) tanpa membatasi jumlah desimal."""
from __future__ import annotations

import re


def format_id(v, ribuan: bool = True) -> str:
    """6182.063121329 → '6.182,063121329' (semua desimal yang tersimpan; tanpa nol berlebih)."""
    if v is None:
        return ""
    x = float(v)
    t = repr(x)
    if "e" in t or "E" in t:                      # angka sangat besar/kecil
        t = f"{x:.15f}".rstrip("0")
    bulat, _, des = t.partition(".")
    des = des.rstrip("0")
    neg = bulat.startswith("-")
    bulat = bulat.lstrip("-")
    if ribuan:
        bulat = f"{int(bulat):,}".replace(",", ".")
    return ("-" if neg else "") + bulat + ("," + des if des else "")


def parse_id(teks) -> float | None:
    """Teks angka → float. Menerima '6182,063121329', '6.182,063121329', '6182.063121329', '6,182.06', '6182'.
    Aturan: bila ada titik dan koma, tanda yang terakhir adalah desimal; koma saja = desimal; titik saja = desimal,
    kecuali polanya ribuan (mis. '6.182' atau '1.234.567'). None bila tidak terbaca."""
    t = str(teks or "").strip().replace(" ", "").replace(" ", "")
    if not t:
        return None
    if not re.fullmatch(r"-?[\d.,]+", t) or not re.search(r"\d", t):
        return None
    if "," in t and "." in t:
        if t.rfind(",") > t.rfind("."):
            t = t.replace(".", "").replace(",", ".")
        else:
            t = t.replace(",", "")
    elif "," in t:
        if t.count(",") > 1:
            if not re.fullmatch(r"-?\d{1,3}(,\d{3})+", t):
                return None
            t = t.replace(",", "")
        else:
            t = t.replace(",", ".")
    elif "." in t:
        if re.fullmatch(r"-?\d{1,3}(\.\d{3})+", t):    # titik ribuan gaya Indonesia
            t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        return None
