"""
Daftar counterparty Non MI yang bisa diubah di aplikasi sebelum cek rating (tambah baris / hapus baris).

* Isi awal = counterparty di file Excel (urutan sama).
* Kolom "Kode PEFINDO" = entitas utama group yang dicek pertama. Untuk group yang sudah terdaftar di tab
  Sumber Rating, kolom ini terisi otomatis. Kode yang diisi / diubah di tabel didaftarkan sebagai entitas utama
  group itu saat cek rating (group baru langsung terdaftar).
* Kolom tersembunyi: _baris (baris asal di Excel; kosong = counterparty baru), _kode_awal (kode saat tabel dibuat,
  untuk mengetahui apakah kode diubah pengguna).
"""
from __future__ import annotations

import re

import pandas as pd

from .defaults import key_group
from .sumber import rapikan_entitas

KOLOM_DAFTAR = ["Counterparty", "Kode PEFINDO", "Rating di file", "_baris", "_kode_awal"]
RE_KODE = re.compile(r"[A-Z][A-Z0-9]{2,5}")      # kode emiten / PEFINDO, mis. JPFA, BBCA


def _kode(v) -> str | None:
    return v.strip().upper() if isinstance(v, str) and v.strip() else None


def _nama(v) -> str:
    return re.sub(r"\s+", " ", v).strip() if isinstance(v, str) else ""


def _baris(v) -> int | None:
    try:
        return None if v is None or pd.isna(v) else int(float(v))
    except (TypeError, ValueError):
        return None


def kode_utama(ent: pd.DataFrame, nama: str) -> str | None:
    """Kode PEFINDO entitas urutan 1 dari group counterparty ini (None bila belum terdaftar / tanpa kode)."""
    rows = ent[ent["Group"] == key_group(nama)].sort_values("Urutan")
    return None if rows.empty else _kode(rows.iloc[0]["Kode PEFINDO"])


def daftar_awal(snap: dict, ent: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for r in snap["nonmi"]:
        k = kode_utama(ent, r["Nama"])
        rows.append({"Counterparty": r["Nama"], "Kode PEFINDO": k, "Rating di file": r["Rating"],
                     "_baris": r["Baris"], "_kode_awal": k})
    return pd.DataFrame(rows, columns=KOLOM_DAFTAR)


def cek_ganda(items: list[dict]) -> list[str]:
    """Nama yang merujuk ke group yang sama (mis. 'BRI GROUP' dan 'BRI Group+)')."""
    per_group: dict[str, list[str]] = {}
    for it in items:
        if it["Nama"]:
            per_group.setdefault(key_group(it["Nama"]), []).append(it["Nama"])
    return [f"Counterparty ganda: {' / '.join(v)}" for v in per_group.values() if len(v) > 1]


def baca_daftar(df: pd.DataFrame, snap: dict, ent: pd.DataFrame | None = None) -> tuple[list[dict], list[str]]:
    """Tabel hasil edit → (items, masalah).
    item: {"Nama", "Kode", "Baris" (None = baru), "KodeAwal", "RatingFile"}. Baris yang kosong seluruhnya dilewati.
    Nama boleh kosong bila Kode diisi (nama diambil dari PEFINDO saat cek rating).
    Counterparty baru yang ditulis berupa kode (mis. "JPFA") tanpa Kode PEFINDO dan group-nya belum terdaftar
    dianggap Kode PEFINDO (bila `ent` diberikan)."""
    rating_file = {r["Baris"]: r["Rating"] for r in snap["nonmi"]}
    items, dipakai = [], set()
    for _, r in df.iterrows():
        nama, kode = _nama(r.get("Counterparty")), _kode(r.get("Kode PEFINDO"))
        if not nama and not kode:
            continue
        b = _baris(r.get("_baris"))
        if b not in rating_file or b in dipakai:     # baris yang tidak dikenal → dianggap baru
            b = None
        if (b is None and not kode and ent is not None and RE_KODE.fullmatch(nama)
                and ent[ent["Group"] == key_group(nama)].empty):
            kode, nama = nama, ""
        if b is not None:
            dipakai.add(b)
        items.append({"Nama": nama, "Kode": kode, "Baris": b, "KodeAwal": _kode(r.get("_kode_awal")),
                      "RatingFile": rating_file.get(b)})
    masalah = [] if items else ["Daftar counterparty kosong — minimal satu counterparty."]
    return items, masalah + cek_ganda(items)


def tanda_daftar(items: list[dict]) -> tuple:
    return tuple((it["Nama"], it["Kode"], it["Baris"]) for it in items)


def daftar_berubah(items: list[dict], snap: dict) -> bool:
    return [(it["Nama"], it["Baris"]) for it in items] != [(r["Nama"], r["Baris"]) for r in snap["nonmi"]]


def dihapus(items: list[dict], snap: dict) -> list[str]:
    ada = {it["Baris"] for it in items}
    return [r["Nama"] for r in snap["nonmi"] if r["Baris"] not in ada]


def baris_untuk_limit(items: list[dict], snap: dict) -> list[dict]:
    """Baris counterparty versi daftar baru (format snap['nonmi']) untuk hitung_limit."""
    asal = {r["Baris"]: r for r in snap["nonmi"]}
    out = []
    for it in items:
        if it["Baris"] in asal:
            out.append({**asal[it["Baris"]], "Nama": it["Nama"]})
        else:
            out.append({"Nama": it["Nama"], "Rating": None, "Limit": None, "Baris": None})
    return out


def perlu_didaftarkan(items: list[dict]) -> list[dict]:
    """Item yang Kode PEFINDO-nya diisi / diubah di tabel."""
    return [it for it in items if it["Kode"] and it["Kode"] != it["KodeAwal"]]


def daftarkan(ent: pd.DataFrame, items: list[dict], nama_pefindo: dict[str, str | None]) -> tuple[pd.DataFrame, list[str]]:
    """Jadikan Kode PEFINDO tiap item entitas utama (urutan 1) group-nya.
    Group baru langsung dibuat; kalau kode sudah ada di group itu, barisnya dipindah ke urutan 1."""
    e = ent.copy()
    pesan = []
    for it in items:
        g, kode = key_group(it["Nama"]), it["Kode"]
        grp = e[e["Group"] == g].sort_values("Urutan")
        if not grp.empty and _kode(grp.iloc[0]["Kode PEFINDO"]) == kode:
            continue
        sama = grp[grp["Kode PEFINDO"].map(_kode) == kode]
        if not sama.empty:
            baru = sama.iloc[[0]].copy()
            e = e.drop(index=sama.index[0])
        else:
            baru = pd.DataFrame([{"Group": g, "Entitas": nama_pefindo.get(kode) or it["Nama"], "Kode PEFINDO": kode,
                                  "Lembaga": "Otomatis", "Alias": None}])
        baru["Urutan"] = 0
        e = pd.concat([baru, e], ignore_index=True)
        ent_nama = baru.iloc[0]["Entitas"]
        pesan.append(f"{g} → {kode} ({ent_nama})" + (" · group baru" if grp.empty else " · jadi entitas utama"))
    return rapikan_entitas(e), pesan


def ke_tabel(items: list[dict], kode_awal: dict[int, str | None] | None = None) -> pd.DataFrame:
    """items → tabel untuk editor. kode_awal: {index item: kode awal} untuk item yang kodenya belum terdaftar."""
    kode_awal = kode_awal or {}
    rows = [{"Counterparty": it["Nama"], "Kode PEFINDO": it["Kode"], "Rating di file": it["RatingFile"],
             "_baris": it["Baris"], "_kode_awal": kode_awal.get(i, it["Kode"])} for i, it in enumerate(items)]
    return pd.DataFrame(rows, columns=KOLOM_DAFTAR)


def segarkan_kode(df: pd.DataFrame, ent: pd.DataFrame) -> pd.DataFrame:
    """Setelah pengaturan entitas diubah: kolom Kode PEFINDO yang tidak diubah pengguna mengikuti pengaturan baru."""
    d = df.reindex(columns=KOLOM_DAFTAR).copy()
    for i, r in d.iterrows():
        if _kode(r["Kode PEFINDO"]) == _kode(r["_kode_awal"]) and _nama(r["Counterparty"]):
            k = kode_utama(ent, r["Counterparty"])
            d.at[i, "Kode PEFINDO"] = k
            d.at[i, "_kode_awal"] = k
    return d.reset_index(drop=True)
