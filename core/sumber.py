"""
Cek rating per tanggal: PEFINDO → Fitch → perusahaan anggota group.

Aturan untuk tiap counterparty (group) pada tanggal T:
  untuk tiap entitas group sesuai Urutan (1 = entitas utama, 2.. = anggota group):
      1. PEFINDO : rating perusahaan terakhir dengan tanggal rilis <= T
      2. Fitch   : rating terakhir di tabel Rating_Fitch dengan tanggal <= T
  rating pertama yang ditemukan dipakai.
Rating yang sudah ditarik (NR) atau yang aksi terakhirnya lebih dari ±13 bulan sebelum T
(rating tidak lagi diperbarui lembaga) dianggap tidak ada, lalu dicari ke sumber berikutnya.

Ikut induk group: bila semua entitas counterparty tidak punya rating yang masih berlaku DAN rating terakhirnya
sudah >= 3 tahun tidak diperbarui (atau tidak ada sama sekali), sedangkan entitasnya tercatat sebagai anggota
group lain (Urutan > 1, mis. Bank Raya di BRI GROUP), rating induk group itu yang dipakai.
"""
from __future__ import annotations

import json
import re
from urllib.parse import urlparse
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import pandas as pd

from .defaults import ENTITAS_GROUP, FITCH_AWAL, KONVERSI_INTERNASIONAL, SUMBER_DITETAPKAN, key_group
from .engine import L_FITCH, L_PEFINDO, norm_key, parse_rating
from .pefindo import URL_EMITEN, VERSI_PARSER, DataEmiten, ambil_emiten, riwayat_dari_emiten
from .teks_rating import parse_tanggal, skala_rating

URL_FITCH_CARI = "https://www.fitchratings.com/search/?query={q}"

MASA_BERLAKU_HARI = 400   # rating tahunan + toleransi; lebih lama dari ini = tidak berlaku lagi
MASA_IKUT_INDUK_HARI = 3 * 365   # rating sendiri tidak diperbarui >= 3 tahun → ikut rating induk group

KOLOM_ENTITAS = ["Group", "Urutan", "Entitas", "Kode PEFINDO", "Lembaga", "Alias"]
LEMBAGA_PILIHAN = ["Otomatis", "PEFINDO", "Fitch"]
KOLOM_FITCH = ["Entitas", "Tanggal", "Rating", "Outlook", "Keterangan", "Link Rilis"]


# ----------------------------------------------------------------------------
# Pengaturan (data/pengaturan.xlsx)
# ----------------------------------------------------------------------------
def entitas_default() -> pd.DataFrame:
    rows = []
    for g, ents in ENTITAS_GROUP:
        for i, t in enumerate(ents, start=1):
            e, kode, alias = t[:3]
            lem = t[3] if len(t) > 3 else "Otomatis"
            rows.append({"Group": g, "Urutan": i, "Entitas": e, "Kode PEFINDO": kode or None, "Lembaga": lem,
                         "Alias": alias or None})
    return pd.DataFrame(rows, columns=KOLOM_ENTITAS)


def _norm_lembaga_pilihan(v) -> str:
    t = str(v or "").strip().upper()
    if "FITCH" in t:
        return "Fitch"
    if "PEFINDO" in t:
        return "PEFINDO"
    return "Otomatis"


def rapikan_entitas(df: pd.DataFrame) -> pd.DataFrame:
    d = df.copy()
    for c in KOLOM_ENTITAS:
        if c not in d.columns:
            d[c] = None
    d = d[KOLOM_ENTITAS]
    d = d[d["Group"].notna() & d["Entitas"].notna()]
    d["Group"] = d["Group"].map(key_group)
    d["Urutan"] = pd.to_numeric(d["Urutan"], errors="coerce")
    d["Kode PEFINDO"] = d["Kode PEFINDO"].map(lambda v: str(v).strip().upper() if isinstance(v, str) and v.strip()
                                              else None)
    d["Entitas"] = d["Entitas"].astype(str).str.strip()
    d["Alias"] = d["Alias"].map(lambda v: v if isinstance(v, str) and v.strip() else None)
    d["Lembaga"] = d["Lembaga"].map(_norm_lembaga_pilihan)
    d["_i"] = range(len(d))
    d = d.sort_values(["Group", "Urutan", "_i"], na_position="last").drop(columns="_i")
    d["Urutan"] = d.groupby("Group").cumcount() + 1
    return d.reset_index(drop=True)


def ke_tanggal(v):
    """Tanggal dari sel Excel / teks (2026-11-05, 05/11/2026, 5 Nov 2026, 5 November 2026)."""
    if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NaT:
        return None
    if isinstance(v, (datetime, date, pd.Timestamp)):
        return pd.Timestamp(v).normalize()
    d = parse_tanggal(str(v))
    return pd.Timestamp(d) if d else None


def rapikan_fitch(df: pd.DataFrame) -> pd.DataFrame:
    d = df.copy()
    for c in KOLOM_FITCH:
        if c not in d.columns:
            d[c] = None
    d = d[KOLOM_FITCH]
    d = d[d["Entitas"].notna() & d["Rating"].notna()]
    d["Tanggal"] = pd.to_datetime(d["Tanggal"].map(ke_tanggal), errors="coerce").astype("datetime64[ns]")
    d["Rating"] = d["Rating"].astype(str).str.strip()
    d["Entitas"] = d["Entitas"].astype(str).str.strip()
    # kolom teks harus bertipe teks walau kosong semua (dibaca dari Excel jadi float NaN → editor Streamlit menolak)
    for c in ("Outlook", "Keterangan", "Link Rilis"):
        d[c] = d[c].map(lambda v: str(v).strip() if isinstance(v, str) and v.strip() else None).astype(object)
    return d.sort_values(["Entitas", "Tanggal"], kind="stable").reset_index(drop=True)


def fitch_dari_template(rows: list[dict], tanggal: date, entitas: pd.DataFrame, nama_file: str) -> pd.DataFrame:
    """Rating '(idn)' yang tertulis di file Excel dijadikan data Fitch awal (tanggal = tanggal laporan)."""
    out = []
    for r in rows:
        p = parse_rating(r.get("Rating"))
        if not p or not p["idn"]:
            continue
        ent = entitas[entitas["Group"] == key_group(r["Nama"])]
        if ent.empty:
            continue
        out.append({"Entitas": ent.iloc[0]["Entitas"], "Tanggal": pd.Timestamp(tanggal), "Rating": r["Rating"],
                    "Outlook": None, "Keterangan": f"Dari file {nama_file}"})
    return pd.DataFrame(out, columns=KOLOM_FITCH)


def sesuaikan_versi_lama(ent: pd.DataFrame) -> pd.DataFrame:
    """Pengaturan dari versi sebelumnya (tanpa kolom Lembaga): tambahkan kolom Lembaga dan terapkan
    sumber yang sudah ditetapkan pengguna untuk group di SUMBER_DITETAPKAN."""
    e = ent.copy()
    if "Lembaga" not in e.columns:
        e["Lembaga"] = "Otomatis"
    e["_g"] = e["Group"].map(key_group)
    d = entitas_default()
    e = pd.concat([e[~e["_g"].isin(SUMBER_DITETAPKAN)].drop(columns="_g"),
                   d[d["Group"].isin(SUMBER_DITETAPKAN)]], ignore_index=True)
    return e


def tambah_fitch_awal(fit: pd.DataFrame) -> tuple[pd.DataFrame, bool]:
    """Tambahkan FITCH_AWAL untuk entitas yang belum punya data sama sekali di tabel Fitch."""
    ada = set(fit["Entitas"].map(norm_key)) if not fit.empty else set()
    baru = [dict(zip(["Entitas", "Tanggal", "Rating", "Outlook", "Keterangan"], r)) for r in FITCH_AWAL
            if norm_key(r[0]) not in ada]
    if not baru:
        return fit, False
    return rapikan_fitch(pd.concat([fit, pd.DataFrame(baru)], ignore_index=True)), True


def muat_pengaturan(path: Path) -> tuple[pd.DataFrame, pd.DataFrame, bool]:
    """Return (entitas, fitch, disesuaikan). disesuaikan=True bila pengaturan versi lama diperbarui."""
    if path.exists():
        xls = pd.ExcelFile(path)
        ent = pd.read_excel(xls, "Entitas_Group") if "Entitas_Group" in xls.sheet_names else entitas_default()
        fit = pd.read_excel(xls, "Rating_Fitch") if "Rating_Fitch" in xls.sheet_names else pd.DataFrame(columns=KOLOM_FITCH)
        lama = "Lembaga" not in ent.columns
        if lama:
            ent = sesuaikan_versi_lama(ent)
        fit, ditambah = tambah_fitch_awal(rapikan_fitch(fit))
        return rapikan_entitas(ent), fit, lama or ditambah
    fit, _ = tambah_fitch_awal(rapikan_fitch(pd.DataFrame(columns=KOLOM_FITCH)))
    return rapikan_entitas(entitas_default()), fit, False


def simpan_pengaturan(path: Path, ent: pd.DataFrame, fit: pd.DataFrame) -> None:
    from openpyxl.styles import Font, PatternFill
    path.parent.mkdir(parents=True, exist_ok=True)
    f2 = rapikan_fitch(fit).copy()
    f2["Tanggal"] = f2["Tanggal"].dt.date
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        rapikan_entitas(ent).to_excel(xw, sheet_name="Entitas_Group", index=False)
        f2.to_excel(xw, sheet_name="Rating_Fitch", index=False)
        for ws in xw.book.worksheets:
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F4E78")
            ws.freeze_panes = "A2"
            for col, w in zip("ABCDEF", (34, 12, 48, 14, 12, 50)):
                ws.column_dimensions[col].width = w
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    if isinstance(c.value, (date, datetime)):
                        c.number_format = "dd/mm/yyyy"


# ----------------------------------------------------------------------------
# Cache halaman PEFINDO (data/cache_pefindo/KODE.json)
# ----------------------------------------------------------------------------
def _ke_json(d: DataEmiten) -> dict:
    return {"kode": d.kode, "url": d.url, "nama": d.nama, "rating": d.rating, "outlook": d.outlook,
            "tgl_update": d.tgl_update.isoformat() if d.tgl_update else None,
            "rilis": [[t.isoformat(), j] for t, j in d.rilis], "peringatan": d.peringatan,
            "diambil": datetime.now().isoformat(timespec="seconds"), "versi": VERSI_PARSER}


def _dari_json(js: dict) -> DataEmiten:
    return DataEmiten(kode=js["kode"], url=js.get("url") or URL_EMITEN.format(kode=js["kode"]), nama=js.get("nama"),
                      rating=js.get("rating"), outlook=js.get("outlook"),
                      tgl_update=date.fromisoformat(js["tgl_update"]) if js.get("tgl_update") else None,
                      rilis=[(date.fromisoformat(t), j) for t, j in js.get("rilis", [])],
                      peringatan=js.get("peringatan", []))


class SumberPefindo:
    """Mengambil halaman emiten PEFINDO dengan cache harian di disk.
    Jika pefindo.com tidak bisa diakses, memakai cache terakhir yang ada (berapa pun umurnya)."""

    def __init__(self, cache_dir: Path, paksa_ulang: bool = False, jeda: float = 0.5):
        self.dir = cache_dir
        self.dir.mkdir(parents=True, exist_ok=True)
        self.paksa = paksa_ulang
        self.jeda = jeda
        self.mem: dict[str, tuple[DataEmiten | None, str]] = {}
        self.gagal_koneksi = 0
        self.sukses = 0
        self._sesi = None
        self._terakhir = 0.0

    def _cache(self, kode: str) -> tuple[DataEmiten | None, datetime | None, bool]:
        """(data, waktu diambil, versi parser sama dengan sekarang)."""
        f = self.dir / f"{kode}.json"
        if not f.exists():
            return None, None, False
        try:
            js = json.loads(f.read_text(encoding="utf-8"))
            return _dari_json(js), datetime.fromisoformat(js["diambil"]), js.get("versi") == VERSI_PARSER
        except Exception:  # noqa: BLE001
            return None, None, False

    def ambil(self, kode: str) -> tuple[DataEmiten | None, str]:
        """Return (data, catatan). catatan kosong = data segar dari pefindo.com / cache hari ini."""
        import time

        kode = kode.strip().upper()
        if not re.fullmatch(r"[A-Z0-9_-]{1,20}", kode):
            return None, "kode PEFINDO tidak valid"
        if kode in self.mem:
            return self.mem[kode]
        cache, waktu, versi_sama = self._cache(kode)
        if cache is not None and not self.paksa and versi_sama and waktu and waktu.date() == date.today():
            self.mem[kode] = (cache, "")
            return self.mem[kode]
        offline = self.gagal_koneksi >= 2 and self.sukses == 0
        hasil: tuple[DataEmiten | None, str]
        if offline:
            hasil = (cache, f"pakai data tersimpan {waktu:%d/%m/%Y}" if cache else "pefindo.com tidak bisa diakses")
        else:
            try:
                if self._sesi is None:
                    import requests
                    self._sesi = requests.Session()
                tunggu = self.jeda - (time.time() - self._terakhir)
                if tunggu > 0:
                    time.sleep(tunggu)
                d = ambil_emiten(kode, sesi=self._sesi)
                self._terakhir = time.time()
                (self.dir / f"{kode}.json").write_text(json.dumps(_ke_json(d), ensure_ascii=False, indent=1),
                                                       encoding="utf-8")
                self.sukses += 1
                hasil = (d, "")
            except LookupError:
                hasil = (None, f"kode {kode} tidak ada di pefindo.com")
            except Exception as e:  # noqa: BLE001
                if isinstance(e, ConnectionError):
                    self.gagal_koneksi += 1
                hasil = (cache, f"pakai data tersimpan {waktu:%d/%m/%Y}" if cache else f"gagal akses pefindo.com")
        self.mem[kode] = hasil
        return hasil


# ----------------------------------------------------------------------------
# Rating pada tanggal tertentu
# ----------------------------------------------------------------------------
@dataclass
class Temuan:
    rating: str | None = None
    lembaga: str | None = None
    entitas: str | None = None
    tanggal: date | None = None
    outlook: str | None = None
    urutan: int | None = None
    url: str | None = None
    jenis_link: str | None = None
    bukti: str | None = None
    lama: bool = False                            # rating terakhir yang tersedia, tetapi sudah > masa berlaku
    induk: str | None = None                      # group induk yang ratingnya dipakai (mis. "BRI GROUP")
    asal: str | None = None                       # rating sendiri yang terakhir (keterangan saat ikut induk)
    konversi: str | None = None                   # mis. "BBB (internasional) → idAAA"
    url_fitch: str | None = None                  # link pencarian Fitch (selalu ada, untuk cek manual)
    info: list = field(default_factory=list)      # rating Fitch skala internasional / negara lain (tidak dipakai)
    jejak: list = field(default_factory=list)     # catatan pencarian


def skala_nasional_id(rating) -> bool:
    """True untuk skala nasional Indonesia (idAA, idAA(sy), AA(idn)) — satu-satunya skala di tabel bobot Excel."""
    p = parse_rating(rating)
    return bool(p and (p["id"] or p["idn"]))


def _ditarik(rating) -> bool:
    return norm_key(rating) in ("NR", "WD") or not parse_rating(rating)


def rating_pefindo_pada(d: DataEmiten, tgl: date) -> tuple[dict | None, str]:
    rows, _ = riwayat_dari_emiten(d)
    t = pd.Timestamp(tgl)
    valid = [r for r in rows if r["Tanggal Efektif"] <= t]
    if not valid:
        return None, "belum ada rating s.d. tanggal ini"
    r = valid[-1]
    if _ditarik(r["Rating"]):
        return None, f"rating ditarik ({r['Tanggal Efektif']:%d/%m/%Y})"
    if (t - r["Tanggal Efektif"]).days > MASA_BERLAKU_HARI:
        return None, f"rating terakhir {r['Rating']} {r['Tanggal Efektif']:%d/%m/%Y} sudah > 13 bulan"
    return r, ""


def pefindo_terakhir(d: DataEmiten, tgl: date) -> dict | None:
    """Rating perusahaan terakhir s.d. tanggal (berapa pun umurnya); None bila ditarik / tidak ada."""
    rows, _ = riwayat_dari_emiten(d)
    valid = [r for r in rows if r["Tanggal Efektif"] <= pd.Timestamp(tgl)]
    return None if not valid or _ditarik(valid[-1]["Rating"]) else valid[-1]


def _fitch_entitas(fit: pd.DataFrame, entitas: str, tgl: date, skala: str) -> pd.DataFrame:
    if fit.empty:
        return fit
    d = fit[(fit["Entitas"].map(norm_key) == norm_key(entitas)) & fit["Tanggal"].notna()]
    if d.empty:
        return d
    nasional = d["Rating"].map(lambda r: skala_nasional_id(r) or _ditarik(r)).astype(bool)
    d = d[nasional] if skala == "nasional" else d[~nasional]
    return d[d["Tanggal"] <= pd.Timestamp(tgl)]


def rating_fitch_pada(fit: pd.DataFrame, entitas: str, tgl: date, skala: str = "nasional") -> tuple[pd.Series | None, str]:
    """skala='nasional' → AA(idn) dsb. (dipakai untuk Excel); skala='lain' → BBB internasional, AA+(tha), dll."""
    if fit.empty or not (fit["Entitas"].map(norm_key) == norm_key(entitas)).any():
        return None, "belum ada di tabel Fitch"
    d = _fitch_entitas(fit, entitas, tgl, skala)
    if d.empty:
        return None, ("belum ada rating skala nasional (idn) s.d. tanggal ini" if skala == "nasional"
                      else "tidak ada")
    r = d.iloc[-1]
    if _ditarik(r["Rating"]):
        return None, f"rating ditarik ({r['Tanggal']:%d/%m/%Y})"
    if (pd.Timestamp(tgl) - r["Tanggal"]).days > MASA_BERLAKU_HARI:
        return None, f"rating terakhir {r['Rating']} {r['Tanggal']:%d/%m/%Y} sudah > 13 bulan"
    return r, ""


def fitch_internasional(fit: pd.DataFrame, entitas: str, tgl: date) -> tuple[pd.Series | None, str | None]:
    """Rating Fitch skala internasional yang masih berlaku + setara nasionalnya (None bila tidak dikonversi)."""
    d = _fitch_entitas(fit, entitas, tgl, "lain")
    if d.empty:
        return None, None
    d = d[d["Rating"].map(lambda r: skala_rating(r) == "Internasional").astype(bool)]
    if d.empty:
        return None, None
    r = d.iloc[-1]
    if _ditarik(r["Rating"]) or (pd.Timestamp(tgl) - r["Tanggal"]).days > MASA_BERLAKU_HARI:
        return None, None
    return r, KONVERSI_INTERNASIONAL.get(str(r["Rating"]).strip().upper())


def fitch_terakhir(fit: pd.DataFrame, entitas: str, tgl: date) -> pd.Series | None:
    d = _fitch_entitas(fit, entitas, tgl, "nasional")
    return None if d.empty or _ditarik(d.iloc[-1]["Rating"]) else d.iloc[-1]


def link_rilis_fitch(v) -> str | None:
    """Hanya URL HTTPS pada domain Fitch Ratings, bukan URL sembarang."""
    if not isinstance(v, str):
        return None
    try:
        p = urlparse(v.strip())
        if p.scheme == "https" and p.hostname in ("fitchratings.com", "www.fitchratings.com") and not p.username and not p.password and p.path.startswith("/research/"):
            return v.strip()
    except ValueError:
        pass
    return None


def url_fitch(nama: str) -> str:
    """Link pencarian di situs Fitch Ratings untuk nama entitas (tanpa PT/Tbk/(Persero))."""
    from urllib.parse import quote_plus
    import re
    q = re.sub(r"\b(PT|Tbk|Persero|Perseroda)\b\.?|[()]", " ", str(nama or ""), flags=re.I)
    return URL_FITCH_CARI.format(q=quote_plus(re.sub(r"\s+", " ", q).strip()))


def url_pefindo(kode: str) -> str:
    return URL_EMITEN.format(kode=str(kode).strip().upper())


def grup_induk(group: str, ent: pd.DataFrame) -> list[str]:
    """Group lain yang mencantumkan entitas group ini sebagai anggota (Urutan > 1), dicocokkan lewat Kode PEFINDO
    atau nama entitas. Mis. BANK RAYA INDONESIA (AGRO) → ["BRI GROUP"]."""
    g = key_group(group)
    sendiri = ent[ent["Group"] == g]
    if sendiri.empty:
        return []
    kode = {k.strip().upper() for k in sendiri["Kode PEFINDO"] if isinstance(k, str) and k.strip()}
    nama = {norm_key(n) for n in sendiri["Entitas"]}
    lain = ent[(ent["Group"] != g) & (pd.to_numeric(ent["Urutan"], errors="coerce") > 1)]
    kode_lain = lain["Kode PEFINDO"].map(lambda k: k.strip().upper() if isinstance(k, str) else "")
    cocok = lain[kode_lain.isin(kode) | lain["Entitas"].map(norm_key).isin(nama)]
    return list(dict.fromkeys(cocok["Group"]))


def cek_group(group: str, ent: pd.DataFrame, fit: pd.DataFrame, tgl: date, pef: SumberPefindo,
              ikut_induk: bool = True) -> Temuan:
    """Urutan: tiap entitas group sesuai Urutan → PEFINDO (yang masih berlaku) → Fitch skala nasional (idn).
    Bila semuanya tidak punya rating yang masih berlaku:
      * rating terakhir sudah >= 3 tahun (atau tidak ada) dan entitasnya anggota group lain → rating induk group;
      * selain itu rating terakhir yang tersedia (paling baru) dipakai dan ditandai 'lama'.
    Rating Fitch skala internasional / negara lain hanya dicatat (tidak dipakai untuk Excel)."""
    rows = ent[ent["Group"] == key_group(group)].sort_values("Urutan")
    tm = Temuan(url_fitch=url_fitch(group))
    if rows.empty:
        tm.jejak.append("belum ada entitas untuk group ini (isi Kode PEFINDO di tabel daftar / tab Sumber Rating)")
        return tm
    tm.url_fitch = url_fitch(rows.iloc[0]["Entitas"])
    cadangan = []      # (tanggal, -prioritas, lembaga, rating, outlook, entitas, urutan, url, bukti)
    for prior, (_, e) in enumerate(rows.iterrows()):
        nama = e["Entitas"]
        kode = e["Kode PEFINDO"] if isinstance(e["Kode PEFINDO"], str) else ""
        kode = kode.strip().upper()
        pilihan = e["Lembaga"] if isinstance(e.get("Lembaga"), str) else "Otomatis"
        if pilihan == "Fitch":
            tm.jejak.append(f"{nama}: diatur pakai Fitch")
        if kode and pilihan != "Fitch":
            d, cat = pef.ambil(kode)
            if d is not None:
                r, why = rating_pefindo_pada(d, tgl)
                if r is not None:
                    tm.rating, tm.lembaga, tm.entitas = r["Rating"], L_PEFINDO, nama
                    tm.tanggal, tm.outlook, tm.urutan, tm.url = r["Tanggal Efektif"].date(), r["Outlook"], \
                        int(e["Urutan"]), d.url
                    tm.jenis_link = "Halaman emiten PEFINDO"
                    tm.bukti = r.get("Keterangan")
                    if cat:
                        tm.jejak.append(cat)
                    return tm
                tm.jejak.append(f"PEFINDO {kode}: {why}")
                lama = pefindo_terakhir(d, tgl)
                if lama is not None:
                    cadangan.append((lama["Tanggal Efektif"], -prior, L_PEFINDO, lama["Rating"], lama["Outlook"], nama,
                                     int(e["Urutan"]), d.url, lama.get("Keterangan")))
            else:
                tm.jejak.append(f"PEFINDO {kode}: {cat}")
        if pilihan == "PEFINDO":
            continue
        r, why = rating_fitch_pada(fit, nama, tgl)
        if r is not None:
            tm.rating, tm.lembaga, tm.entitas = r["Rating"], L_FITCH, nama
            tm.tanggal, tm.outlook, tm.urutan = r["Tanggal"].date(), r["Outlook"] if pd.notna(r["Outlook"]) else None, \
                int(e["Urutan"])
            tm.url = link_rilis_fitch(r.get("Link Rilis")) or url_fitch(nama)
            tm.jenis_link = "URL rilis Fitch (input pengguna)" if link_rilis_fitch(r.get("Link Rilis")) else "Pencarian Fitch (bukan tautan rilis)"
            tm.bukti = str(r["Keterangan"]) if pd.notna(r["Keterangan"]) else None
            return tm
        tm.jejak.append(f"Fitch {nama}: {why}")
        lama = fitch_terakhir(fit, nama, tgl)
        if lama is not None:
            cadangan.append((lama["Tanggal"], -prior, L_FITCH, lama["Rating"],
                             lama["Outlook"] if pd.notna(lama["Outlook"]) else None, nama, int(e["Urutan"]),
                             link_rilis_fitch(lama.get("Link Rilis")) or url_fitch(nama),
                             str(lama["Keterangan"]) if pd.notna(lama["Keterangan"]) else None))
        intl, setara = fitch_internasional(fit, nama, tgl)
        if intl is not None and setara:          # rating internasional ≥ BBB → setara idAAA
            tm.rating, tm.lembaga, tm.entitas = setara, L_FITCH, nama
            tm.tanggal, tm.urutan = intl["Tanggal"].date(), int(e["Urutan"])
            tm.outlook = intl["Outlook"] if pd.notna(intl["Outlook"]) else None
            tm.konversi = f"{intl['Rating']} (internasional) → {setara}"
            tm.url = link_rilis_fitch(intl.get("Link Rilis")) or url_fitch(nama)
            tm.jenis_link = "Pencarian Fitch (bukan tautan rilis)" if not link_rilis_fitch(intl.get("Link Rilis")) \
                else "URL rilis Fitch (input pengguna)"
            tm.bukti = str(intl["Keterangan"]) if pd.notna(intl["Keterangan"]) else None
            return tm
        lain = _fitch_entitas(fit, nama, tgl, "lain")
        if not lain.empty:
            t_akhir = lain["Tanggal"].max()
            rr = ", ".join(dict.fromkeys(lain[lain["Tanggal"] == t_akhir]["Rating"]))
            tm.info.append(f"Fitch {nama}: {rr} ({t_akhir:%d/%m/%Y}) — skala internasional / negara lain, tidak ada "
                           f"di tabel bobot Excel sehingga tidak dipakai otomatis (ubah manual bila perlu)")
    terbaru = max(cadangan, key=lambda c: (c[0], c[1])) if cadangan else None
    if ikut_induk:                                 # rating sendiri sudah lama sekali / tidak ada → ikut induk group
        umur = (pd.Timestamp(tgl) - pd.Timestamp(terbaru[0])).days if terbaru else None
        if umur is None or umur >= MASA_IKUT_INDUK_HARI:
            for g in grup_induk(group, ent):
                ti = cek_group(g, ent, fit, tgl, pef, ikut_induk=False)
                if ti.rating is None or ti.lama:
                    tm.jejak.append(f"induk group {g}: tidak ada rating yang masih berlaku")
                    continue
                ti.induk = g
                ti.asal = (f"{terbaru[5]} terakhir {terbaru[3]} ({terbaru[2]} {pd.Timestamp(terbaru[0]):%d/%m/%Y})"
                           if terbaru else f"{rows.iloc[0]['Entitas']} tidak punya rating")
                ti.jejak = tm.jejak + ti.jejak
                ti.info = tm.info + ti.info
                return ti
    if cadangan:                                   # rating terakhir yang tersedia (paling baru)
        tg, _, lem, rat, ol, nama, urut, url, bukti = terbaru
        tm.rating, tm.lembaga, tm.entitas, tm.tanggal = rat, lem, nama, pd.Timestamp(tg).date()
        tm.outlook, tm.urutan, tm.url, tm.bukti, tm.lama = ol, urut, url, bukti, True
        tm.jenis_link = "Halaman emiten PEFINDO" if lem == L_PEFINDO else "Pencarian Fitch (bukan tautan rilis)"
        return tm
    # tidak ditemukan: link ke halaman PEFINDO entitas pertama yang punya kode, atau pencarian Fitch
    e0 = rows.iloc[0]
    if e0.get("Lembaga") == "Fitch" or not (isinstance(e0["Kode PEFINDO"], str) and e0["Kode PEFINDO"].strip()):
        tm.url = url_fitch(e0["Entitas"])
    else:
        tm.url = url_pefindo(e0["Kode PEFINDO"])
    tm.jenis_link = "Tautan pencarian/halaman untuk pengecekan; rating tidak ditemukan"
    return tm


def status_temuan(tm: Temuan) -> str:
    if tm.rating is None:
        return "❌ Tidak ditemukan"
    if tm.lama:
        return "⚠️ Rating lama"
    if tm.induk:
        return f"✅ {tm.lembaga} (ikut induk)"
    if tm.konversi:
        return f"✅ {tm.lembaga} (konversi)"
    return f"✅ {tm.lembaga}"


def keterangan(tm: Temuan) -> str:
    info = tm.info
    if tm.rating is None:
        return "; ".join(["Tidak ditemukan → tetap pakai rating di file (" + "; ".join(tm.jejak) + ")"] + info)
    bagian = []
    if tm.induk:
        bagian.append(f"Rating sendiri ({tm.asal}) sudah >= 3 tahun tidak diperbarui → mengikuti rating induk "
                      f"group {tm.induk}: {tm.entitas} {tm.rating} ({tm.lembaga} {tm.tanggal:%d/%m/%Y})")
    elif tm.lama:
        bagian.append(f"Tidak ada rating yang masih berlaku → dipakai rating terakhir yang tersedia "
                      f"({tm.lembaga} {tm.entitas}, {tm.tanggal:%d/%m/%Y}, > 13 bulan) — mohon dicek")
    elif tm.urutan and tm.urutan > 1:
        bagian.append(f"dari anggota group: {tm.entitas}")
    if tm.konversi:
        bagian.append(f"Fitch {tm.konversi}: tidak ada rating skala nasional (idn); rating internasional "
                      f"setara/di atas rating negara Indonesia (BBB) dikonversi ke peringkat nasional tertinggi")
    if not tm.lama and tm.lembaga == L_FITCH and any("diatur pakai Fitch" in j for j in tm.jejak):
        bagian.append("sumber diatur: Fitch")
    elif not tm.lama and tm.lembaga == L_FITCH and any(j.startswith("PEFINDO") for j in tm.jejak):
        bagian.append("PEFINDO tidak ada → Fitch")
    if tm.lama:
        bagian += [j for j in tm.jejak if not j.endswith("diatur pakai Fitch")]
    bagian += [j for j in tm.jejak if "data tersimpan" in j and not tm.lama]
    return "; ".join(bagian + info)
