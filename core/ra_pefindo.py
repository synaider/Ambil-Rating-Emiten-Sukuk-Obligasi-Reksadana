"""
Rating Announcement Report PEFINDO (PDF bulanan, mis. RA-2026-11-30-id.pdf).

PDF berisi semua perusahaan yang diperingkat PEFINDO per akhir bulan beserta efeknya: obligasi, sukuk, MTN,
obligasi subordinasi, surat berharga komersial/perpetual, EBA, dll. Modul ini:

  * membaca PDF menjadi tabel (satu baris = satu efek / peringkat perusahaan), memakai posisi kata pada halaman
    sehingga sel yang terbungkus ke baris berikutnya (mis. "CreditWatch dengan Implikasi Negatif",
    "Telah Dilunasi & Peringkat Ditarik") tetap terbaca utuh;
  * mencari efek berdasarkan nama perusahaan / nama efek / wali amanat;
  * membuat potongan PDF (hanya halaman perusahaan yang dipilih, baris efeknya ditandai).

PDF diunduh pengguna dari kartu "Rating Announcement Report" di URL_HALAMAN_RA (pilih Year & Month → Download),
lalu diunggah ke aplikasi. Tombol Download di situs PEFINDO memakai skrip, jadi tidak diambil otomatis.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from io import BytesIO

import pandas as pd

BASE = "https://www.pefindo.com"
URL_HALAMAN_RA = BASE + "/rating-action-reports/rating-report"     # kartu "Rating Announcement Report"

BULAN_ID = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "mei": 5, "may": 5, "jun": 6, "jul": 7, "agu": 8, "agt": 8,
            "aug": 8, "sep": 9, "okt": 10, "oct": 10, "nov": 11, "des": 12, "dec": 12}
NAMA_BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober",
              "November", "Desember"]
BULAN_EN = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october",
            "november", "december"]

JADWAL_KUPON = {"A": "Tahunan", "SA": "Enam bulanan", "Q": "Kuartalan", "M": "Bulanan", "Z": "Tanpa kupon",
                "SPD": "Tanggal spesifik", "UCD": "Pada tanggal konversi", "N.A.": "Tidak ada"}
AKHIRAN = {"(sy)": "memenuhi prinsip Syariah", "(bg)": "dijamin bank garansi", "(cg)": "dijamin pihak ketiga",
           "(gg)": "dijamin pemerintah", "(fg)": "dijamin penuh", "(pg)": "dijamin sebagian",
           "(ba)": "penugasan pihak ketiga", "(pi)": "unsolicited (penugasan internal PEFINDO)",
           "(sf)": "keuangan terstruktur", "(f)": "reksa dana", "(sa)": "peringkat mandiri (stand-alone)"}

JENIS_EFEK = ["Peringkat Perusahaan", "Obligasi", "Obligasi Subordinasi", "Obligasi Wajib Konversi", "Sukuk",
              "MTN / LTN / Surat Utang", "Surat Berharga Komersial", "Surat Berharga Perpetual", "EBA",
              "Project Rating", "Lainnya"]
STATUS_TIDAK_AKTIF = ("Telah Dilunasi", "Peringkat Kadaluwarsa", "Ditarik")

KOLOM = ["Sektor", "Sub Sektor", "Perusahaan", "Efek", "Jenis", "Nilai Emisi", "Nilai Emisi (Rp miliar)",
         "Jatuh Tempo", "Kupon Berikutnya", "Jadwal Kupon", "Wali Amanat", "Peringkat Sebelumnya",
         "Outlook Sebelumnya", "Tgl Peringkat Sebelumnya", "Peringkat", "Tgl Peringkat", "Berlaku s.d.",
         "Outlook", "Status", "Catatan", "Halaman", "_kotak"]

# Kolom data (urutan kiri → kanan) dan batas-x bawaan (tengah kata) dari tata letak PDF Nov 2026 (lebar 1008 pt).
_KOL = ["emisi", "jt", "kupon", "jadwal", "wali", "prev", "tgl_prev", "cur", "tgl", "akhir", "outlook", "status"]
_BATAS = [290.0, 337.0, 383.0, 431.0, 476.0, 584.0, 660.0, 708.0, 750.5, 792.0, 842.0, 905.0]
# Kata pertama judul kolom (baris pertama header) untuk menyesuaikan batas bila tata letak bergeser.
_JUDUL = ["nilai", "tanggal", "tanggal", "jadwal", "wali", "peringkat", "tanggal", "peringkat", "tanggal",
          "tanggal", "outlook", "status"]
_JUDUL_X0 = [293.9, 343.2, 395.2, 439.1, 480.3, 603.9, 669.2, 712.8, 757.1, 798.5, 854.5, 937.9]

RE_TGL = re.compile(r"^(\d{1,2})-([A-Za-z]{3})-(\d{2,4})$")
RE_TGL_LAPORAN = re.compile(r"(\d{1,2})\s+(" + "|".join(NAMA_BULAN + [b.title() for b in BULAN_EN]) + r")\s+(\d{4})",
                            re.I)
RE_CATATAN = re.compile(r"^[A-Z]{2,6}\s*=")
RE_RA_FILE = re.compile(r"RA-(\d{4})-(\d{2})-(\d{2})-(id|en)\.pdf", re.I)


@dataclass
class Laporan:
    """Hasil baca satu PDF Rating Announcement."""
    tanggal: date | None
    data: pd.DataFrame
    halaman: int
    nama_file: str = ""
    peringatan: list = field(default_factory=list)


# ----------------------------------------------------------------------------
# Nilai sel
# ----------------------------------------------------------------------------
def ke_tanggal(teks) -> pd.Timestamp | None:
    """'5-Mei-25' / '29-Des-26' / '1-Agu-27' → Timestamp; 'N.A.' / '-' / 'CNVD' → None."""
    m = RE_TGL.match(str(teks or "").strip())
    if not m:
        return None
    b = BULAN_ID.get(m.group(2).lower())
    if not b:
        return None
    th = int(m.group(3))
    th = th + 2000 if th < 100 else th
    try:
        return pd.Timestamp(year=th, month=b, day=int(m.group(1)))
    except ValueError:
        return None


def ke_angka(teks) -> float | None:
    """'1.200,00' → 1200.0 (format Indonesia). Teks lain (mis. 'USD12.31 jt') → None."""
    t = str(teks or "").replace(" ", "")
    if not re.fullmatch(r"\d{1,3}(?:\.\d{3})*(?:,\d+)?", t):
        return None
    return float(t.replace(".", "").replace(",", "."))


def kosong(v) -> bool:
    return v is None or str(v).strip() in ("", "-", "N.A.", "N.A", "NA")


def pisah_outlook(teks) -> tuple[str | None, str | None]:
    """'idAA+/Stabil' → ('idAA+', 'Stabil'); 'idCCC/CreditWatch dengan Implikasi Negatif' → (...); 'idSD' → ('idSD', None)."""
    t = str(teks or "").strip()
    if kosong(t):
        return None, None
    if "/" in t:
        r, o = t.split("/", 1)
        return r.strip() or None, o.strip() or None
    return t, None


def jenis_efek(nama: str) -> str:
    n = re.sub(r"\s+", " ", str(nama or "")).strip().lower()
    if n.startswith("peringkat perusahaan"):
        return "Peringkat Perusahaan"
    if n.startswith("project rating"):
        return "Project Rating"
    if "sukuk" in n:
        return "Sukuk"
    if "wajib konversi" in n:
        return "Obligasi Wajib Konversi"
    if n.startswith("obligasi") and "subordinasi" in n:
        return "Obligasi Subordinasi"
    if n.startswith("obligasi"):
        return "Obligasi"
    if n.startswith(("mtn", "ltn", "surat utang")):
        return "MTN / LTN / Surat Utang"
    if "surat berharga komersial" in n:
        return "Surat Berharga Komersial"
    if "perpetual" in n:
        return "Surat Berharga Perpetual"
    if re.match(r"^(kik\s+)?ebas?(\b|-)", n):
        return "EBA"
    return "Lainnya"


def tidak_aktif(status) -> bool:
    s = str(status or "")
    return any(k.lower() in s.lower() for k in STATUS_TIDAK_AKTIF)


def arti_akhiran(rating) -> list[str]:
    r = str(rating or "")
    return [f"{k} = {v}" for k, v in AKHIRAN.items() if k in r]


# ----------------------------------------------------------------------------
# Baca PDF
# ----------------------------------------------------------------------------
def _gabung(kata: list[dict]) -> str:
    """Gabungkan kata dalam satu sel. Kata yang menempel (mis. 'id' kecil + 'AAA' + '(sy)') tanpa spasi."""
    if not kata:
        return ""
    kata = sorted(kata, key=lambda w: w["x0"])       # satu baris fisik; 'id' kecil sedikit lebih rendah
    out = kata[0]["text"]
    for a, b in zip(kata, kata[1:]):
        sambung = b["x0"] - a["x1"] < 0.8
        out += ("" if sambung else " ") + b["text"]
    return out.strip()


def _batas_halaman(kata: list[dict]) -> tuple[list[float], float]:
    """Batas kolom (disesuaikan dengan posisi judul kolom di halaman ini) dan batas bawah header."""
    judul = [w for w in kata if "Black" in w.get("fontname", "")]
    if not judul:
        return list(_BATAS), 104.0
    bawah = max(w["bottom"] for w in judul) + 1
    atas = min(w["top"] for w in judul)
    baris1 = sorted([w for w in judul if abs(w["top"] - atas) < 2 and w["x0"] > 280], key=lambda w: w["x0"])
    # baris pertama header: Nilai, Tanggal, Tanggal, Jadwal, Wali, Peringkat, Tanggal, Peringkat, Tanggal, Tanggal,
    # Outlook, Status  (kata lain seperti "Emisi" dilewati)
    x0 = []
    i = 0
    for w in baris1:
        if i < len(_JUDUL) and w["text"].lower().startswith(_JUDUL[i]):
            x0.append(w["x0"])
            i += 1
    if len(x0) != len(_JUDUL):
        return list(_BATAS), bawah
    geser = [a - b for a, b in zip(x0, _JUDUL_X0)]
    if max(abs(g) for g in geser) > 80:            # tata letak sangat berbeda → pakai bawaan
        return list(_BATAS), bawah
    return [b + g for b, g in zip(_BATAS, geser)], bawah


def _kolom(xc: float, batas: list[float]) -> str:
    if xc < batas[0]:
        return "nama"
    for i in range(len(batas) - 1, -1, -1):
        if xc >= batas[i]:
            return _KOL[i]
    return "nama"


def tanggal_laporan(teks: str) -> date | None:
    m = RE_TGL_LAPORAN.search(teks or "")
    if not m:
        return None
    nm = m.group(2).lower()
    b = next((i + 1 for i, n in enumerate(NAMA_BULAN) if n.lower() == nm), None) or \
        next((i + 1 for i, n in enumerate(BULAN_EN) if n == nm), None)
    try:
        return date(int(m.group(3)), b, int(m.group(1)))
    except (TypeError, ValueError):
        return None


def tanggal_dari_nama_file(nama: str) -> date | None:
    m = RE_RA_FILE.search(nama or "")
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def susun_tabel(halaman: list[list[dict]], nama_file: str = "") -> Laporan:
    """Kata per halaman (format pdfplumber extract_words + fontname/size) → Laporan."""
    rows: list[dict] = []
    peringatan: list[str] = []
    sektor = sub = perusahaan = None
    tgl_lap = None
    for no, kata in enumerate(halaman, start=1):
        if tgl_lap is None:
            tgl_lap = tanggal_laporan(" ".join(w["text"] for w in kata if w["top"] < 50))
        batas, bawah_header = _batas_halaman(kata)
        isi = [w for w in kata if w["top"] > bawah_header and "Tahoma" not in w.get("fontname", "")
               and "Narrow" not in w.get("fontname", "") and not re.fullmatch(r"\d+/\d+", w["text"])]
        # kelompokkan per baris (kata kecil 'id'/'(sy)' sedikit lebih rendah → toleransi 4 pt)
        isi.sort(key=lambda w: (w["top"], w["x0"]))
        baris: list[list[dict]] = []
        for w in isi:
            if baris and abs(w["top"] - baris[-1][0]["top"]) < 4:
                baris[-1].append(w)
            else:
                baris.append([w])
        selesai = False
        for bw in baris:
            sel: dict[str, list[dict]] = {}
            for w in bw:
                sel.setdefault(_kolom((w["x0"] + w["x1"]) / 2, batas), []).append(w)
            nama_w = sel.get("nama", [])
            if nama_w and min(w["size"] for w in nama_w) < 5.2:      # legenda di halaman terakhir
                selesai = True
                break
            teks = {k: _gabung(v) for k, v in sel.items()}
            kotak = (no, min(w["x0"] for w in bw), min(w["top"] for w in bw), max(w["x1"] for w in bw),
                     max(w["bottom"] for w in bw))
            ada_data = any(k != "nama" and not kosong(v) for k, v in teks.items())
            if not nama_w:
                # lanjutan sel yang terbungkus (mis. "dengan Implikasi Negatif", "Ditarik")
                if rows:
                    r = rows[-1]
                    for k, v in teks.items():
                        r["_sel"][k] = (r["_sel"].get(k, "") + " " + v).strip()
                    if r["_kotak"][0] == no:
                        r["_kotak"] = (no, min(r["_kotak"][1], kotak[1]), r["_kotak"][2],
                                       max(r["_kotak"][3], kotak[3]), max(r["_kotak"][4], kotak[4]))
                continue
            x_nama = min(w["x0"] for w in nama_w)
            nama = teks.get("nama", "")
            miring = all("Italic" in w.get("fontname", "") for w in nama_w)
            if miring and not ada_data:
                if x_nama < 25:
                    sektor, sub = nama, None
                else:
                    sub = nama
                continue
            if RE_CATATAN.match(nama) and not ada_data:
                if rows:
                    rows[-1]["Catatan"] = "; ".join(x for x in (rows[-1].get("Catatan"), nama) if x)
                continue
            if x_nama < 30:                                  # baris nama perusahaan
                m = re.match(r"^(.*?)\s+-\s+(Peringkat perusahaan|Project Rating)$", nama, re.I)
                if m and ada_data:                          # "Asuransi Central Asia - Peringkat perusahaan …"
                    perusahaan, nama = m.group(1).strip(), m.group(2)
                else:
                    perusahaan = re.sub(r"\s+-$", "", nama).strip()
                    if not ada_data:
                        continue
                    nama = "Peringkat perusahaan"
            elif not ada_data:
                # nama efek terbungkus ke baris berikutnya
                if rows and rows[-1]["Perusahaan"] == perusahaan:
                    rows[-1]["Efek"] = f"{rows[-1]['Efek']} {nama}".strip()
                continue
            rows.append({"Sektor": sektor, "Sub Sektor": sub, "Perusahaan": perusahaan, "Efek": nama,
                         "_sel": {k: v for k, v in teks.items() if k != "nama"}, "Halaman": no,
                         "_kotak": kotak, "Catatan": None})
        if selesai:
            break
    if not rows:
        raise ValueError("Tidak ada data efek yang terbaca. Pastikan file adalah PDF Rating Announcement PEFINDO.")
    tgl_lap = tgl_lap or tanggal_dari_nama_file(nama_file)
    out = []
    for r in rows:
        s = r.pop("_sel")
        prev, ol_prev = pisah_outlook(s.get("prev"))
        cur = s.get("cur")
        emisi = s.get("emisi")
        if emisi and ke_angka(re.sub(r"\s+", "", emisi)) is not None:      # "1 9,83" (angka terpisah) → "19,83"
            emisi = re.sub(r"\s+", "", emisi)
        catatan = [r.get("Catatan")] if r.get("Catatan") else []
        for k, lab in (("jt", "Jatuh tempo"), ("kupon", "Kupon berikutnya")):
            v = s.get(k)
            if v and not kosong(v) and ke_tanggal(v.replace(" ", "")) is None:
                catatan.append(f"{lab}: {v}")
        out.append({
            "Sektor": r["Sektor"], "Sub Sektor": r["Sub Sektor"], "Perusahaan": r["Perusahaan"],
            "Efek": re.sub(r"\s+", " ", r["Efek"]).strip(), "Jenis": jenis_efek(r["Efek"]),
            "Nilai Emisi": None if kosong(emisi) else emisi, "Nilai Emisi (Rp miliar)": ke_angka(emisi),
            "Jatuh Tempo": ke_tanggal((s.get("jt") or "").replace(" ", "")),
            "Kupon Berikutnya": ke_tanggal((s.get("kupon") or "").replace(" ", "")),
            "Jadwal Kupon": None if kosong(s.get("jadwal")) else s.get("jadwal"),
            "Wali Amanat": None if kosong(s.get("wali")) else s.get("wali"),
            "Peringkat Sebelumnya": prev, "Outlook Sebelumnya": ol_prev,
            "Tgl Peringkat Sebelumnya": ke_tanggal((s.get("tgl_prev") or "").replace(" ", "")),
            "Peringkat": None if kosong(cur) else re.sub(r"\s+", "", cur),
            "Tgl Peringkat": ke_tanggal((s.get("tgl") or "").replace(" ", "")),
            "Berlaku s.d.": ke_tanggal((s.get("akhir") or "").replace(" ", "")),
            "Outlook": None if kosong(s.get("outlook")) else s.get("outlook"),
            "Status": None if kosong(s.get("status")) else s.get("status"),
            "Catatan": "; ".join(catatan) or None, "Halaman": r["Halaman"], "_kotak": r["_kotak"],
        })
    df = pd.DataFrame(out, columns=KOLOM)
    for c in ("Jatuh Tempo", "Kupon Berikutnya", "Tgl Peringkat Sebelumnya", "Tgl Peringkat", "Berlaku s.d."):
        df[c] = pd.to_datetime(df[c]).astype("datetime64[ns]")
    tanpa = df[df["Peringkat"].isna()]
    if len(tanpa):
        peringatan.append(f"{len(tanpa)} baris tanpa peringkat saat ini — periksa di PDF.")
    return Laporan(tanggal=tgl_lap, data=df, halaman=len(halaman), nama_file=nama_file, peringatan=peringatan)


def baca_pdf(data: bytes, nama_file: str = "") -> Laporan:
    """PDF Rating Announcement → Laporan (DataFrame satu baris per efek / peringkat perusahaan)."""
    import pdfplumber

    if not data[:5].startswith(b"%PDF"):
        raise ValueError("File bukan PDF.")
    with pdfplumber.open(BytesIO(data)) as pdf:
        halaman = [p.extract_words(extra_attrs=["fontname", "size"], keep_blank_chars=False) for p in pdf.pages]
    lap = susun_tabel(halaman, nama_file)
    return lap


# ----------------------------------------------------------------------------
# Pencarian
# ----------------------------------------------------------------------------
def _norm(s) -> str:
    s = str(s or "").lower()
    s = re.sub(r"\b(pt|tbk|persero|perseroda)\b\.?", " ", s)
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def cari(df: pd.DataFrame, kata: str = "", jenis: list[str] | None = None, aktif_saja: bool = False) -> pd.DataFrame:
    """Semua kata kunci harus ada di gabungan Perusahaan + Efek + Wali Amanat + Sektor (tanpa PT/Tbk/Persero)."""
    d = df
    if jenis:
        d = d[d["Jenis"].isin(jenis)]
    if aktif_saja:
        d = d[~d["Status"].map(tidak_aktif)]
    q = _norm(kata).split()
    if q:
        teks = (d["Perusahaan"].map(_norm) + " | " + d["Efek"].map(_norm) + " | " + d["Wali Amanat"].map(_norm)
                + " | " + d["Sektor"].map(_norm) + " | " + d["Sub Sektor"].map(_norm))
        cocok = pd.Series(True, index=d.index)
        for k in q:
            # angka, angka romawi (II vs III) dan kata sangat pendek (Seri A) harus utuh; kata lain cukup awalannya
            utuh = k.isdigit() or len(k) <= 2 or re.fullmatch(r"[ivxl]+", k) is not None
            cocok &= teks.str.contains(rf"\b{re.escape(k)}\b" if utuh else rf"\b{re.escape(k)}", regex=True)
        d = d[cocok]
    return d


def label_efek(r) -> str:
    rt = r["Peringkat"] if isinstance(r["Peringkat"], str) and r["Peringkat"] else "—"
    return f"{r['Perusahaan']} — {r['Efek']} ({rt})"


# ----------------------------------------------------------------------------
# Potongan PDF & ekspor
# ----------------------------------------------------------------------------
def potong_pdf(data: bytes, halaman: list[int], tandai: list[tuple] | None = None) -> bytes:
    """PDF baru berisi halaman tertentu (nomor mulai 1). tandai = [(hal, x0, top, x1, bottom), …] → disorot."""
    from pypdf import PdfReader, PdfWriter

    rd = PdfReader(BytesIO(data))
    wr = PdfWriter()
    peta = {}
    for h in sorted(dict.fromkeys(halaman)):
        if 1 <= h <= len(rd.pages):
            wr.add_page(rd.pages[h - 1])
            peta[h] = len(wr.pages) - 1
    for k in tandai or []:
        h, x0, top, x1, bottom = k
        if h not in peta:
            continue
        try:
            from pypdf.annotations import Highlight
            from pypdf.generic import ArrayObject, FloatObject

            pg = wr.pages[peta[h]]
            mb = pg.mediabox
            tinggi, kiri, bawah = float(mb.height), float(mb.left), float(mb.bottom)
            x0, x1 = kiri + x0 - 1.5, kiri + x1 + 1.5
            y_atas, y_bawah = bawah + tinggi - top + 1.5, bawah + tinggi - bottom - 1.5
            quad = ArrayObject([FloatObject(v) for v in (x0, y_atas, x1, y_atas, x0, y_bawah, x1, y_bawah)])
            wr.add_annotation(peta[h], Highlight(rect=(x0, y_bawah, x1, y_atas), quad_points=quad,
                                                 highlight_color="ffe066"))
        except Exception:  # noqa: BLE001 — penanda hanya pelengkap
            pass
    buf = BytesIO()
    wr.write(buf)
    return buf.getvalue()


def ke_excel(df: pd.DataFrame, judul: str = "Rating Announcement") -> bytes:
    from openpyxl.styles import Font, PatternFill

    d = df.drop(columns=[c for c in df.columns if c.startswith("_")]).copy()
    for c in d.columns:
        if pd.api.types.is_datetime64_any_dtype(d[c]):
            d[c] = d[c].dt.date
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        d.to_excel(xw, sheet_name=judul[:31], index=False)
        ws = xw.book.worksheets[0]
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E78")
        ws.freeze_panes = "A2"
        lebar = {"Sektor": 26, "Sub Sektor": 22, "Perusahaan": 36, "Efek": 58, "Jenis": 20, "Wali Amanat": 34,
                 "Status": 26, "Catatan": 30, "Outlook": 14, "Outlook Sebelumnya": 18}
        for j, nm in enumerate(d.columns, start=1):
            ws.column_dimensions[ws.cell(1, j).column_letter].width = lebar.get(nm, 14)
            for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                for c in row:
                    if isinstance(c.value, date):
                        c.number_format = "dd/mm/yyyy"
    return buf.getvalue()


# ----------------------------------------------------------------------------
# Nama file
# ----------------------------------------------------------------------------
def nama_file_standar(tgl: date, bahasa: str = "id") -> str:
    return f"RA-{tgl:%Y-%m-%d}-{bahasa}.pdf"
