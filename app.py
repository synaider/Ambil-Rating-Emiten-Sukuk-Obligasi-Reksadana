"""
Cek Rating & Update Limit Counterparty (Streamlit)

Alur: pilih tanggal → (opsional) tambah / hapus counterparty → cek rating pada tanggal itu
      (PEFINDO → Fitch → perusahaan anggota group) → download file Excel limit Anda dengan rating & tanggal
      yang sudah diganti (baris counterparty ikut ditambah / dihapus).

Jalankan:  streamlit run app.py
"""
from __future__ import annotations

import hashlib
import inspect
import json
import os
import tempfile
from io import BytesIO
import re
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

from core import emiten_excel, pefindo, ra_pefindo
from core.angka import format_id, parse_id
from core.daftar import (baca_daftar, baris_untuk_limit, cek_ganda, daftar_awal, daftar_berubah, daftarkan, dihapus,
                         ke_tabel, perlu_didaftarkan, segarkan_kode, tanda_daftar)
from core.defaults import key_group
from core.engine import L_FITCH, parse_rating, tier_eksternal
from core.pefindo import riwayat_dari_emiten
from core.sumber import (KOLOM_FITCH, LEMBAGA_PILIHAN, SumberPefindo, cek_group, fitch_dari_template, keterangan, muat_pengaturan,
                         status_temuan,
                         rapikan_entitas, rapikan_fitch, rating_fitch_pada, rating_pefindo_pada, simpan_pengaturan,
                         url_fitch, url_pefindo)
from core.teks_rating import parse_tabel_fitch, parse_teks_bebas, skala_rating
from core.template_excel import baca_template, hitung_limit, tulis_template

APP_DIR = Path(__file__).resolve().parent
DATA = APP_DIR / "data"
CONTOH = DATA / "contoh" / "Limit_Countreparty_09102026.xlsx"   # template bawaan (nama emiten asli)
LOKAL = os.getenv("RATING_MODE", "cloud").lower() == "local"
TPL_FILE = DATA / "template_terakhir.xlsx"
TPL_NAMA = DATA / "template_terakhir.txt"
PENGATURAN = DATA / "pengaturan.xlsx"
CONTOH_EMITEN = DATA / "contoh" / "Limit_Countreparty_Emiten_09122026.xlsx"   # Excel emiten bawaan
EMT_FILE = DATA / "emiten_terakhir.xlsx"
EMT_NAMA = DATA / "emiten_terakhir.txt"
PETA_EMITEN = DATA / "peta_emiten.json"        # pilihan manual Group (Excel emiten) → counterparty (Excel limit)
BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober",
         "November", "Desember"]

st.set_page_config(page_title="Cek Rating Counterparty", page_icon="📊", layout="wide",
                   initial_sidebar_state="collapsed")


# Cloud: cache publik PEFINDO dipisahkan per sesi; tidak menyimpan file upload di server.
if LOKAL:
    CACHE = DATA / "cache_pefindo"
else:
    if "cache_dir_rating" not in st.session_state:
        st.session_state.cache_dir_rating = tempfile.TemporaryDirectory(prefix="rating_pefindo_")
    CACHE = Path(st.session_state.cache_dir_rating.name)


# ----------------------------------------------------------------------------
# Kompatibilitas versi Streamlit (parameter yang belum dikenal versi lama diabaikan)
# ----------------------------------------------------------------------------
def _params(fn) -> set:
    try:
        return set(inspect.signature(fn).parameters)
    except (TypeError, ValueError):
        return set()


def kol(jenis: str, **kw):
    fn = getattr(st.column_config, jenis)
    p = _params(fn)
    return fn(**{k: v for k, v in kw.items() if k in p})


LEBAR = {"width": "stretch"} if "width" in _params(st.download_button) else {"use_container_width": True}


def tgl_id(d) -> str:
    if d is None or (not isinstance(d, date) and pd.isna(d)):
        return "—"
    d = pd.Timestamp(d)
    return f"{d.day} {BULAN[d.month - 1]} {d.year}"


def angka2(v) -> str:
    """6182.063 → '6.182,06' (format Indonesia)."""
    return f"{float(v or 0):,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")


def angka(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "NA"
    return f"{v:,.0f}".replace(",", ".")


# ----------------------------------------------------------------------------
# Data: file Excel template & pengaturan sumber
# ----------------------------------------------------------------------------
def template() -> tuple[bytes, str]:
    if "template_bytes" in st.session_state:
        return st.session_state.template_bytes, st.session_state.template_name
    if LOKAL and TPL_FILE.exists():
        nama = TPL_NAMA.read_text(encoding="utf-8").strip() if TPL_NAMA.exists() else TPL_FILE.name
        return TPL_FILE.read_bytes(), nama
    return CONTOH.read_bytes(), CONTOH.name


def simpan_template(data: bytes, nama: str):
    st.session_state.template_bytes, st.session_state.template_name = data, nama
    if LOKAL:
        DATA.mkdir(parents=True, exist_ok=True)
        TPL_FILE.write_bytes(data)
        TPL_NAMA.write_text(nama, encoding="utf-8")


def pengaturan() -> tuple[pd.DataFrame, pd.DataFrame]:
    if "ent" not in st.session_state:
        baru = not LOKAL or not PENGATURAN.exists()
        ent, fit, disesuaikan = muat_pengaturan(PENGATURAN if LOKAL else CACHE / "pengaturan_tidak_ada.xlsx")
        if LOKAL and disesuaikan:   # pengaturan versi lama → simpan versi yang sudah disesuaikan
            simpan_pengaturan(PENGATURAN, ent, fit)
        if baru:     # data Fitch awal = rating (idn) di file (file terakhir / template bawaan)
            data, nama = template()
            s = baca_template(data, nama)
            fit = rapikan_fitch(pd.concat([fitch_dari_template(s["nonmi"], s["tanggal"], ent, nama), fit],
                                          ignore_index=True))
            if LOKAL:
                simpan_pengaturan(PENGATURAN, ent, fit)
        st.session_state.ent, st.session_state.fit = ent, fit
    return st.session_state.ent, st.session_state.fit


def simpan_set(ent=None, fit=None, pesan="Tersimpan."):
    e = rapikan_entitas(ent if ent is not None else st.session_state.ent)
    f = rapikan_fitch(fit if fit is not None else st.session_state.fit)
    if LOKAL:
        simpan_pengaturan(PENGATURAN, e, f)
    st.session_state.ent, st.session_state.fit = e, f
    st.session_state.pop("hasil", None)
    st.session_state.flash = pesan
    # kolom Kode PEFINDO di daftar counterparty ikut pengaturan baru (isi daftar yang sedang diedit tetap)
    db, skrg = st.session_state.get("daftar_base"), st.session_state.get("daftar_skrg")
    if db is not None and skrg is not None:
        db.update(df=segarkan_kode(skrg, e), versi=db["versi"] + 1)


def set_daftar(df: pd.DataFrame, tpl: str):
    """Ganti isi tabel daftar counterparty (editor dibuat ulang dengan key baru)."""
    lama = st.session_state.get("daftar_base") or {}
    st.session_state.daftar_base = {"tpl": tpl, "df": df, "versi": lama.get("versi", 0) + 1}


@st.cache_data(ttl=6 * 3600, show_spinner=False)
def daftar_pefindo() -> pd.DataFrame:
    return pefindo.ambil_daftar_emiten()


# ----------------------------------------------------------------------------
# Rating Announcement PEFINDO (PDF bulanan: sukuk, obligasi, MTN, dll.)
# ----------------------------------------------------------------------------
RA_DIR = (DATA if LOKAL else CACHE) / "ra_pefindo"


@st.cache_data(show_spinner=False, max_entries=6)
def baca_ra(data: bytes, nama: str) -> ra_pefindo.Laporan:
    return ra_pefindo.baca_pdf(data, nama)


def ra_tersimpan() -> list[Path]:
    """PDF Rating Announcement yang sudah pernah diambil / diunggah (terbaru dulu)."""
    if not RA_DIR.exists():
        return []
    return sorted(RA_DIR.glob("*.pdf"), key=lambda f: f.name, reverse=True)


def pakai_ra(data: bytes, nama: str, sumber: str) -> ra_pefindo.Laporan:
    """Baca PDF, simpan (lokal: data/ra_pefindo; cloud: folder sementara sesi) dan jadikan laporan aktif."""
    lap = baca_ra(data, nama)
    nama_std = ra_pefindo.nama_file_standar(lap.tanggal) if lap.tanggal else Path(nama).name
    nama_std = re.sub(r"[^\w .-]", "", nama_std) or "rating_announcement.pdf"
    RA_DIR.mkdir(parents=True, exist_ok=True)
    (RA_DIR / nama_std).write_bytes(data)
    st.session_state.ra = {"data": data, "nama": nama_std, "sumber": sumber, "md5": hashlib.md5(data).hexdigest()}
    return lap


def ra_aktif() -> ra_pefindo.Laporan | None:
    ra = st.session_state.get("ra")
    if not ra:
        return None
    try:
        return baca_ra(ra["data"], ra["nama"])
    except Exception:  # noqa: BLE001
        return None


def nama_file_aman(teks: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[^\w .-]", "", str(teks or ""))).strip()[:80] or "efek"


def baris_bersih(r: pd.Series) -> dict:
    """Baris DataFrame → dict dengan NaN/NaT menjadi None (aman untuk `or` dan penggabungan teks)."""
    out = {}
    for k, v in r.items():
        try:
            out[k] = None if not isinstance(v, (tuple, list)) and pd.isna(v) else v
        except (TypeError, ValueError):
            out[k] = v
    return out


def tgl_pendek(v) -> str:
    return "—" if v is None or pd.isna(v) else pd.Timestamp(v).strftime("%d/%m/%Y")


def halaman_efek():
    """Sub-tab Cari Rating: cari rating sukuk / obligasi / MTN / efek lain dari Rating Announcement PEFINDO."""
    st.markdown("#### Cari rating sukuk, obligasi & efek lain")
    st.caption("Sumber: **Rating Announcement Report** PEFINDO — PDF bulanan berisi semua perusahaan yang diperingkat "
               "beserta obligasi, sukuk, MTN, obligasi subordinasi, EBA, dll. Unduh PDF bulan yang diinginkan dari "
               "situs PEFINDO, unggah di sini, cari, lalu pilih satu efek: ratingnya tampil tanpa perlu membaca seluruh "
               "PDF, dan halaman PDF-nya bisa diunduh dengan baris efek yang sudah ditandai.")
    hari_ini = date.today()
    lalu = date(hari_ini.year - (hari_ini.month == 1), (hari_ini.month - 2) % 12 + 1, 1)   # bulan lalu
    k1, k2 = st.columns([1, 1], gap="large")
    with k1:
        st.markdown("**① Unduh PDF dari situs PEFINDO**")
        tombol = {k: v for k, v in {**LEBAR, "type": "primary"}.items() if k in _params(st.link_button)}
        st.link_button("🔗 Buka PEFINDO — Rating Announcement Report", ra_pefindo.URL_HALAMAN_RA, **tombol)
        st.info(
            "**Cara mengambil datanya:**\n"
            "1. Klik tombol di atas — halaman PEFINDO terbuka di tab baru.\n"
            "2. Gulir ke kartu **Rating Announcement Report** (kanan bawah).\n"
            f"3. Pilih **Year** dan **Month**, mis. *{lalu.year}* dan *{ra_pefindo.BULAN_EN[lalu.month - 1].title()}* "
            f"untuk laporan {BULAN[lalu.month - 1]} {lalu.year}.\n"
            "4. Klik **Download** dan simpan file PDF-nya (namanya seperti `RA-2026-11-30-id.pdf`).\n"
            "5. Kembali ke aplikasi ini, unggah PDF tersebut di kotak **②**.\n\n"
            "Laporan suatu bulan biasanya terbit awal bulan berikutnya. Bila PEFINDO menampilkan *File not found!*, "
            "laporan bulan itu belum terbit — pilih bulan sebelumnya.")
    with k2:
        st.markdown("**② Unggah PDF di sini**")
        up_ra = st.file_uploader("PDF Rating Announcement (RA-YYYY-MM-DD-id.pdf)", type=["pdf"], key="up_ra")
        st.caption("PDF yang sudah diunggah disimpan " + ("di folder `data/ra_pefindo` dan" if LOKAL else "selama sesi ini dan")
                   + " bisa dipilih lagi di **Laporan tersimpan** tanpa mengunggah ulang.")

    if up_ra is not None and hashlib.md5(up_ra.getvalue()).hexdigest() != st.session_state.get("ra_up_md5"):
        st.session_state.ra_up_md5 = hashlib.md5(up_ra.getvalue()).hexdigest()
        try:
            with st.spinner("Membaca PDF…"):
                lap_up = pakai_ra(up_ra.getvalue(), up_ra.name, "unggahan")
            st.session_state.flash_ra = ("ok", f"PDF terbaca: {len(lap_up.data)} baris efek.")
        except Exception as e:  # noqa: BLE001
            st.session_state.flash_ra = ("err", f"File tidak bisa dibaca sebagai Rating Announcement PEFINDO: {e}")

    simpan = ra_tersimpan()
    if len(simpan) > 1 or (simpan and not st.session_state.get("ra")):
        aktif_nama = (st.session_state.get("ra") or {}).get("nama")
        nama_opsi = [f.name for f in simpan]
        pil = st.selectbox("Laporan tersimpan", nama_opsi,
                           index=nama_opsi.index(aktif_nama) if aktif_nama in nama_opsi else 0,
                           help="PDF yang sudah pernah diunggah" + (" (tersimpan di data/ra_pefindo)."
                                                                    if LOKAL else " di sesi ini."))
        if pil != aktif_nama:
            try:
                pakai_ra((RA_DIR / pil).read_bytes(), pil, "tersimpan")
            except Exception as e:  # noqa: BLE001
                st.error(f"{pil} tidak bisa dibaca: {e}")

    if st.session_state.get("flash_ra"):
        jenis, pesan = st.session_state.pop("flash_ra")
        {"ok": st.success, "warn": st.warning, "err": st.error}[jenis](pesan)

    ra = st.session_state.get("ra")
    lap = ra_aktif()
    if lap is None:
        st.info("Belum ada PDF Rating Announcement. Ikuti langkah **①** untuk mengunduhnya dari PEFINDO, lalu unggah di "
                "kotak **②**.")
        return
    df = lap.data
    st.divider()
    i1, i2 = st.columns([3, 1])
    i1.markdown(f"📄 **Rating Announcement per {tgl_id(lap.tanggal)}** · {lap.halaman} halaman · "
                f"{df['Perusahaan'].nunique()} perusahaan · {int((df['Jenis'] != 'Peringkat Perusahaan').sum())} efek")
    i2.download_button("⬇️ PDF lengkap", ra["data"], file_name=ra["nama"], mime="application/pdf", **LEBAR)
    if lap.tanggal and (hari_ini - lap.tanggal).days > 45:
        st.warning(f"Laporan ini per {tgl_id(lap.tanggal)} — rating bisa sudah berubah. Unduh laporan bulan "
                   "terbaru dari PEFINDO (langkah ①) atau cek perusahaannya di sub-tab Rating emiten.")
    for p_ in lap.peringatan:
        st.caption("⚠️ " + p_)

    awal_q = (st.session_state.get("cari") or {}).get("q", "")
    s1, s2, s3 = st.columns([3, 2.2, 1.3])
    q_ra = s1.text_input("Cari perusahaan / nama efek / wali amanat", value=awal_q, key="q_ra",
                         placeholder="mis. Indah Kiat sukuk, Pegadaian obligasi, Bank Mega")
    jenis_ada = [j for j in ra_pefindo.JENIS_EFEK if j in set(df["Jenis"])]
    jenis_pil = s2.multiselect("Jenis efek", jenis_ada, placeholder="Semua jenis")
    s3.write("")
    aktif_saja = s3.checkbox("Hanya rating aktif", value=True,
                             help="Sembunyikan efek yang sudah dilunasi / peringkatnya ditarik / kedaluwarsa")
    hasil = ra_pefindo.cari(df, q_ra, jenis_pil, aktif_saja)
    if hasil.empty:
        st.info("Tidak ada efek yang cocok. Coba kata kunci lain (mis. tanpa PT/Tbk) atau kosongkan filter jenis.")
        return
    kol_tampil = ["Perusahaan", "Efek", "Jenis", "Peringkat", "Tgl Peringkat", "Berlaku s.d.", "Outlook",
                  "Jatuh Tempo", "Nilai Emisi", "Wali Amanat", "Status", "Halaman"]
    st.caption(f"{len(hasil)} baris cocok" + (" — ketik kata kunci untuk mempersempit" if len(hasil) > 300 else ""))
    tampil_ra = hasil[kol_tampil].copy()
    for c_ in ("Outlook", "Nilai Emisi", "Wali Amanat", "Status"):
        tampil_ra[c_] = tampil_ra[c_].fillna("")
    st.dataframe(tampil_ra, hide_index=True, height=min(40 + 35 * len(hasil), 360),
                 column_config={"Perusahaan": kol("TextColumn", width="medium"),
                                "Efek": kol("TextColumn", width="large"),
                                "Tgl Peringkat": kol("DateColumn", format="DD/MM/YYYY"),
                                "Berlaku s.d.": kol("DateColumn", format="DD/MM/YYYY"),
                                "Jatuh Tempo": kol("DateColumn", format="DD/MM/YYYY"),
                                "Nilai Emisi": kol("TextColumn", help="Rp miliar, kecuali tertulis lain (mis. USD)"),
                                "Halaman": kol("NumberColumn", width="small", help="Halaman di PDF")})
    opsi = list(hasil.index[:500])
    idx = st.selectbox("Pilih satu efek untuk melihat detail", opsi,
                       format_func=lambda i: ra_pefindo.label_efek(df.loc[i]), key="pil_efek")
    r = baris_bersih(df.loc[idx])
    sepr = df[df["Perusahaan"] == r["Perusahaan"]]
    korp = sepr[sepr["Jenis"] == "Peringkat Perusahaan"]

    st.markdown(f"##### {r['Efek']}")
    st.caption(" · ".join(x for x in (r["Perusahaan"], r["Sektor"], r["Sub Sektor"], r["Jenis"],
                                       f"halaman {r['Halaman']} di PDF") if isinstance(x, str) and x))
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Peringkat saat ini", r["Peringkat"] or "—", help=f"Tanggal peringkat {tgl_pendek(r['Tgl Peringkat'])}")
    m2.metric("Peringkat sebelumnya", r["Peringkat Sebelumnya"] or "—",
              help=f"Tanggal penetapan sebelumnya {tgl_pendek(r['Tgl Peringkat Sebelumnya'])}")
    ol = r["Outlook"] or (baris_bersih(korp.iloc[0])["Outlook"] if not korp.empty else None)
    m3.metric("Outlook", ol or "—", help=None if r["Outlook"] else "Outlook peringkat perusahaan")
    m4.metric("Berlaku s.d.", tgl_pendek(r["Berlaku s.d."]))
    if ra_pefindo.tidak_aktif(r["Status"]):
        st.warning(f"Status: **{r['Status']}** — rating ini tidak lagi aktif.")
    elif pd.notna(r["Berlaku s.d."]) and r["Berlaku s.d."] < pd.Timestamp(hari_ini):
        st.warning(f"Periode peringkat berakhir {tgl_pendek(r['Berlaku s.d.'])}"
                   + (f" · status: {r['Status']}" if r["Status"] else "") + " — cek pembaruan di sub-tab Rating emiten.")
    elif r["Status"]:
        st.info(f"Status: **{r['Status']}**")
    if r["Jenis"] != "Peringkat Perusahaan" and not korp.empty:
        kr = baris_bersih(korp.iloc[0])
        st.caption(f"Peringkat perusahaan {r['Perusahaan']}: **{kr['Peringkat'] or '—'}**"
                   + (f" / {kr['Outlook']}" if kr["Outlook"] else "") + f" (tanggal {tgl_pendek(kr['Tgl Peringkat'])})")
    rinci = {
        "Nilai emisi": (r["Nilai Emisi"] + (" (Rp miliar)" if pd.notna(r["Nilai Emisi (Rp miliar)"]) else ""))
        if isinstance(r["Nilai Emisi"], str) else None,
        "Tanggal jatuh tempo": tgl_pendek(r["Jatuh Tempo"]) if pd.notna(r["Jatuh Tempo"]) else None,
        "Jatuh tempo kupon berikutnya": tgl_pendek(r["Kupon Berikutnya"]) if pd.notna(r["Kupon Berikutnya"]) else None,
        "Jadwal kupon": (f"{r['Jadwal Kupon']} ({ra_pefindo.JADWAL_KUPON.get(r['Jadwal Kupon'], '')})".replace(" ()", "")
                         if isinstance(r["Jadwal Kupon"], str) else None),
        "Wali amanat": r["Wali Amanat"],
        "Tanggal peringkat": tgl_pendek(r["Tgl Peringkat"]),
        "Peringkat sebelumnya": " · ".join(x for x in (r["Peringkat Sebelumnya"], r["Outlook Sebelumnya"],
                                                        tgl_pendek(r["Tgl Peringkat Sebelumnya"])
                                                        if pd.notna(r["Tgl Peringkat Sebelumnya"]) else None) if x),
        "Status": r["Status"] or "—",
        "Arti akhiran rating": "; ".join(ra_pefindo.arti_akhiran(r["Peringkat"])) or None,
        "Catatan": r["Catatan"],
    }
    st.dataframe(pd.DataFrame([{"Keterangan": k, "Nilai": v} for k, v in rinci.items() if v]), hide_index=True,
                 column_config={"Keterangan": kol("TextColumn", width="medium"),
                                "Nilai": kol("TextColumn", width="large")})
    tgl_f = f"{lap.tanggal:%Y-%m-%d}" if lap.tanggal else "RA"
    d1, d2 = st.columns(2)
    try:
        potongan = ra_pefindo.potong_pdf(ra["data"], sepr["Halaman"].tolist(), [r["_kotak"]])
        d1.download_button(f"⬇️ PDF halaman {r['Perusahaan']} (baris ini ditandai)", potongan,
                           file_name=f"RA-{tgl_f}-{nama_file_aman(r['Perusahaan'])}.pdf", mime="application/pdf",
                           **LEBAR)
    except Exception as e:  # noqa: BLE001
        d1.caption(f"Potongan PDF tidak bisa dibuat: {e}")
    d2.download_button(f"⬇️ Hasil pencarian ({len(hasil)} baris) — Excel", ra_pefindo.ke_excel(hasil),
                       file_name=f"RA-{tgl_f}-hasil-pencarian.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **LEBAR)
    if len(sepr) > 1:
        with st.expander(f"Semua efek {r['Perusahaan']} ({len(sepr)} baris)"):
            st.dataframe(sepr[["Efek", "Jenis", "Peringkat", "Tgl Peringkat", "Jatuh Tempo", "Nilai Emisi", "Status"]],
                         hide_index=True, column_config={
                             "Efek": kol("TextColumn", width="large"),
                             "Tgl Peringkat": kol("DateColumn", format="DD/MM/YYYY"),
                             "Jatuh Tempo": kol("DateColumn", format="DD/MM/YYYY")})


# ----------------------------------------------------------------------------
# Excel Limit Counterparty Emiten (kolom Limit Group diisi limit hasil rating)
# ----------------------------------------------------------------------------
def excel_emiten() -> tuple[bytes, str]:
    """File emiten yang dipakai: unggahan sesi ini → file terakhir (mode lokal) → file bawaan."""
    if "emiten_bytes" in st.session_state:
        return st.session_state.emiten_bytes, st.session_state.emiten_nama
    if LOKAL and EMT_FILE.exists():
        nama = EMT_NAMA.read_text(encoding="utf-8").strip() if EMT_NAMA.exists() else EMT_FILE.name
        return EMT_FILE.read_bytes(), nama
    return CONTOH_EMITEN.read_bytes(), CONTOH_EMITEN.name


def simpan_excel_emiten(data: bytes, nama: str):
    st.session_state.emiten_bytes, st.session_state.emiten_nama = data, nama
    if LOKAL:
        DATA.mkdir(parents=True, exist_ok=True)
        EMT_FILE.write_bytes(data)
        EMT_NAMA.write_text(nama, encoding="utf-8")


def peta_manual() -> dict:
    if "peta_emiten" not in st.session_state:
        try:
            st.session_state.peta_emiten = (json.loads(PETA_EMITEN.read_text(encoding="utf-8"))
                                            if LOKAL and PETA_EMITEN.exists() else {})
        except (OSError, ValueError):
            st.session_state.peta_emiten = {}
    return st.session_state.peta_emiten


def simpan_peta(peta: dict):
    st.session_state.peta_emiten = peta
    st.session_state.peta_versi = st.session_state.get("peta_versi", 0) + 1
    if LOKAL:
        DATA.mkdir(parents=True, exist_ok=True)
        PETA_EMITEN.write_text(json.dumps(peta, ensure_ascii=False, indent=1), encoding="utf-8")


@st.cache_data(show_spinner=False, max_entries=4)
def baca_emiten(data: bytes) -> pd.DataFrame:
    return emiten_excel.baca_emiten(data)


@st.cache_data(show_spinner=False, max_entries=4)
def tulis_emiten_cache(data: bytes, rc: pd.DataFrame) -> tuple[bytes, int, list[str]]:
    return emiten_excel.tulis_emiten_lengkap(data, rc)


def bagian_emiten(lim_baru: dict, nama_limit: list[str], tgl: date):
    """Langkah 6 tab Cek: limit hasil rating → kolom Limit Group di Excel Limit Counterparty Emiten."""
    st.divider()
    st.markdown("**6️⃣ Masukkan limit ke Excel Limit Counterparty Emiten**")
    st.caption("Limit per group hasil langkah di atas dimasukkan ke kolom **Limit Group (Milyar Rp)** di sheet "
               "penilaian (Non Perbankan, Perbankan). Hanya sel itu yang berubah: nilai lain, rumus (mis. Limit "
               "Emiten), format, sheet lain, dan urutan baris tetap seperti file — Limit Emiten dihitung ulang "
               "otomatis saat file dibuka di Excel.")
    up_e = st.file_uploader("Excel Limit Counterparty Emiten (kosongkan = pakai file terakhir)", type=["xlsx", "xlsm"],
                            key="up_emiten")
    if up_e is not None and hashlib.md5(up_e.getvalue()).hexdigest() != st.session_state.get("emiten_md5_up"):
        try:
            baca_emiten(up_e.getvalue())
            simpan_excel_emiten(up_e.getvalue(), up_e.name)
            st.session_state.emiten_md5_up = hashlib.md5(up_e.getvalue()).hexdigest()
        except Exception as e:  # noqa: BLE001
            st.error(f"File tidak bisa dibaca sebagai Excel Limit Counterparty Emiten: {e}")
    data_e, nama_e = excel_emiten()
    try:
        df_e = baca_emiten(data_e)
    except Exception as e:  # noqa: BLE001
        st.error(f"{nama_e} tidak bisa dibaca: {e}")
        return
    kunci_e = hashlib.md5(data_e).hexdigest()[:10]
    bawaan = nama_e == CONTOH_EMITEN.name and "emiten_bytes" not in st.session_state and not (LOKAL and EMT_FILE.exists())
    st.caption(f"File dipakai: **{nama_e}**" + (" (file bawaan)" if bawaan else "") + f" · "
               f"{df_e['Sheet'].nunique()} sheet dengan kolom Limit Group · {len(df_e)} baris emiten")
    semua = list(dict.fromkeys(df_e["Sheet"]))
    sembunyi = set(df_e.loc[df_e["Tersembunyi"], "Sheet"])
    sheet = st.multiselect("Sheet yang diperbarui", semua, default=emiten_excel.sheet_awal(df_e),
                           key=f"sheet_emiten_{kunci_e}",
                           format_func=lambda x: x + (" (tersembunyi)" if x in sembunyi else ""),
                           help="Bawaan: sheet yang tampil di Excel. Sheet yang di-hide (biasanya arsip periode lalu) "
                                "tidak dipilih otomatis; tambahkan bila ingin ikut diperbarui.")
    if not sheet:
        st.info("Pilih minimal satu sheet.")
        return

    manual = peta_manual()
    baris = []
    for g, sub in df_e[df_e["Sheet"].isin(sheet)].groupby("Group", sort=False):
        cp, cara = emiten_excel.petakan(g, nama_limit, st.session_state.ent, manual)
        lama = sorted({v for v in sub["Limit Lama"] if pd.notna(v)})
        prs = list(dict.fromkeys(sub["Perusahaan"]))
        baris.append({"Group (Excel emiten)": g,
                      "Emiten": ", ".join(prs[:3]) + (f" +{len(prs) - 3}" if len(prs) > 3 else ""),
                      "Counterparty (Excel limit)": cp or emiten_excel.TIDAK_DIUBAH, "Cara cocok": cara,
                      "Limit Group lama": " / ".join(angka(v) for v in lama) or "—",
                      "Limit baru": angka(lim_baru.get(cp)) if cp and lim_baru.get(cp) is not None else "—"})
    tabel = pd.DataFrame(baris)
    st.caption("Kolom **Counterparty (Excel limit)** dicocokkan otomatis dari nama group; bisa diganti bila "
               "kurang tepat (pilihan disimpan" + (" di data/peta_emiten.json)." if LOKAL else " selama sesi ini)."))
    ed_e = st.data_editor(
        tabel, hide_index=True, key=f"peta_emiten_{kunci_e}_{st.session_state.get('peta_versi', 0)}",
        disabled=[c for c in tabel.columns if c != "Counterparty (Excel limit)"],
        height=min(40 + 35 * len(tabel), 420),
        column_config={"Group (Excel emiten)": kol("TextColumn", width="medium"),
                       "Emiten": kol("TextColumn", width="large"),
                       "Counterparty (Excel limit)": kol("SelectboxColumn", width="medium", required=True,
                                                         options=[emiten_excel.TIDAK_DIUBAH] + list(nama_limit)),
                       "Cara cocok": kol("TextColumn", width="medium"),
                       "Limit Group lama": kol("TextColumn", width="small"),
                       "Limit baru": kol("TextColumn", width="small")})
    diubah = {g: v for g, v, a in zip(ed_e["Group (Excel emiten)"], ed_e["Counterparty (Excel limit)"],
                                      tabel["Counterparty (Excel limit)"]) if v != a}
    if diubah:
        simpan_peta({**manual, **{key_group(g): v for g, v in diubah.items()}})
        st.rerun()
    peta = {g: (None if v == emiten_excel.TIDAK_DIUBAH else v)
            for g, v in zip(ed_e["Group (Excel emiten)"], ed_e["Counterparty (Excel limit)"])}
    rc = emiten_excel.rencana(df_e, lim_baru, peta, sheet)
    n_ganti = int((rc["Keterangan"] == "diganti").sum())
    n_sama = int((rc["Keterangan"] == "sama").sum())
    lewat = rc[~rc["Keterangan"].isin(["diganti", "sama"])]
    st.markdown(f"**{n_ganti}** sel Limit Group berubah · {n_sama} sama dengan sebelumnya · "
                f"{len(lewat)} tidak diubah")
    if len(lewat):
        st.warning("Tidak diubah: " + "; ".join(f"{r['Sheet']}!{r['Sel']} {r['Perusahaan']} ({r['Keterangan']})"
                                               for _, r in lewat.head(8).iterrows())
                   + (" …" if len(lewat) > 8 else ""))
    with st.expander(f"Rincian per baris ({len(rc)} baris, urutan sesuai file)"):
        st.dataframe(rc[["Sheet", "Sel", "Perusahaan", "Group", "Counterparty", "Limit Lama", "Limit Baru",
                         "Keterangan"]], hide_index=True,
                     column_config={"Perusahaan": kol("TextColumn", width="large")})
    nama_out = f"Limit_Countreparty_Emiten_{tgl:%d%m%Y}.xlsx"
    try:
        out_e, n_rumus, cat_rumus = tulis_emiten_cache(data_e, rc)
        st.download_button(f"⬇️ Download Excel Emiten — {nama_out}", out_e, file_name=nama_out, type="primary",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **LEBAR)
        if n_ganti:
            st.caption(f"{n_rumus} rumus turunan (mis. Limit Emiten, Check) ikut diperbarui hasilnya, sehingga angka "
                       "baru langsung tampil walau file dibuka di Protected View.")
        for c_ in cat_rumus[:5]:
            st.caption("⚠️ " + c_)
    except Exception as e:  # noqa: BLE001
        st.error(f"Excel emiten tidak bisa ditulis: {e}")
    st.caption("💡 Periode berikutnya, unggah file hasil ini di langkah 6 (atau biarkan kosong untuk memakai file "
               "terakhir) supaya isinya mengikuti versi terbaru.")


ent, fit = pengaturan()
if st.session_state.get("flash"):
    st.success(st.session_state.pop("flash"))
if st.session_state.get("flash_warn"):
    st.warning(st.session_state.pop("flash_warn"))

st.title("Cek Rating & Update Limit Counterparty")
st.caption("Mode lokal — pengaturan disimpan di komputer" if LOKAL else "Mode cloud — file dan pengaturan hanya untuk sesi ini; unduh cadangan sebelum menutup halaman. Gunakan data yang diizinkan untuk cloud.")
st.caption("Pilih tanggal → cek rating pada tanggal itu (PEFINDO → Fitch → perusahaan anggota group) → "
           "download file Excel limit dengan rating yang sudah diperbarui.")

tab_cek, tab_cari, tab_sumber, tab_panduan = st.tabs(
    ["📋 Cek & Update Rating", "🔎 Cari Rating", "⚙️ Sumber Rating", "❓ Panduan"])

# ============================================================================
# TAB 1
# ============================================================================
with tab_cek:
    c1, c2 = st.columns([1, 2])
    tgl = c1.date_input("1️⃣ Tanggal periode", value=date.today(), format="DD/MM/YYYY",
                        help="Rating yang diambil = rating terakhir yang terbit PADA atau SEBELUM tanggal ini.")
    up = c2.file_uploader("2️⃣ File Excel limit (kosongkan = pakai file terakhir)", type=["xlsx", "xlsm"])
    if up is not None:
        data_up = up.getvalue()
        try:
            snap_up = baca_template(data_up, up.name)
            if not snap_up["nonmi"]:
                raise ValueError("Daftar counterparty Non MI kosong.")
            if hashlib.md5(data_up).hexdigest() != st.session_state.get("tpl_md5_up"):
                simpan_template(data_up, up.name)
                # Impor rating Fitch dari file sebagai referensi, bukan tanggal rilis terverifikasi.
                if snap_up["tanggal"]:
                    awal = fitch_dari_template(snap_up["nonmi"], snap_up["tanggal"], ent, up.name)
                    if not awal.empty:
                        fit = rapikan_fitch(pd.concat([awal, fit], ignore_index=True)).drop_duplicates(["Entitas", "Tanggal"], keep="last").reset_index(drop=True)
                        st.session_state.fit = fit
                        if LOKAL:
                            simpan_pengaturan(PENGATURAN, ent, fit)
                st.session_state.tpl_md5_up = hashlib.md5(data_up).hexdigest()
                st.session_state.pop("hasil", None)
        except Exception as e:  # noqa: BLE001
            st.error(f"File tidak bisa dibaca sebagai file limit counterparty: {e}")
    data_tpl, nama_tpl = template()
    snap = baca_template(data_tpl, nama_tpl)
    kunci_tpl = hashlib.md5(data_tpl).hexdigest()
    if nama_tpl == CONTOH.name and "template_bytes" not in st.session_state and not (LOKAL and TPL_FILE.exists()):
        st.info(f"Memakai file bawaan **{CONTOH.name}** (posisi {tgl_id(snap['tanggal'])}). Unggah file limit "
                "terbaru di langkah 2 untuk periode berjalan.")
    c2.caption(f"File dipakai: **{nama_tpl}** · tanggal di file {tgl_id(snap['tanggal'])} · "
               f"{len(snap['nonmi'])} counterparty Non MI")

    # ------------------------------------------------------------------ Total Aset Investasi (sel kuning di Excel)
    ta_file = float(snap["total_aset"] or 0.0)
    c1.markdown("**💰 Total Aset Investasi** — sel kuning di file Excel")
    t1, t2 = c1.columns([1.3, 1])
    ta_teks = t1.text_input("Nilai (miliar Rp)", value=format_id(ta_file, ribuan=False), key=f"ta_{kunci_tpl}",
                            help="Desimal boleh sepanjang apa pun, pakai koma (mis. 6182,063121329). Dipakai "
                                 "menghitung limit Non MI: (L) = (C) × (D). Ganti bila ada posisi terbaru.")
    tgl_ta = t2.date_input("Posisi tanggal", value=snap["total_aset_tgl"] or tgl, format="DD/MM/YYYY",
                           key=f"tgl_ta_{kunci_tpl}")
    ta = parse_id(ta_teks)
    if ta is None or ta < 0:
        c1.error(f"“{ta_teks}” bukan angka yang valid — dipakai nilai di file ({format_id(ta_file)}).")
        ta = ta_file
    ta_berubah = ta != ta_file or tgl_ta != snap["total_aset_tgl"]
    c1.caption(f"Di file: {format_id(ta_file)} per {tgl_id(snap['total_aset_tgl'])}"
               + (f" → **diganti menjadi {format_id(ta)}** di Excel hasil" if ta_berubah else " (tidak diubah)"))

    # ------------------------------------------------------------------ 3) daftar counterparty (tambah / hapus)
    db = st.session_state.get("daftar_base")
    if db is None or db["tpl"] != kunci_tpl:
        set_daftar(daftar_awal(snap, ent), kunci_tpl)
        db = st.session_state.daftar_base
    h1, h2 = st.columns([4, 1])
    h1.markdown("**3️⃣ Daftar counterparty Non MI** — isi awal sesuai file Excel")
    if h2.button("↺ Kembalikan sesuai file", help="Buang semua tambahan / penghapusan di tabel ini", **LEBAR):
        set_daftar(daftar_awal(snap, ent), kunci_tpl)
        db = st.session_state.daftar_base
    st.caption("**Tambah**: klik **＋** (baris kosong paling bawah tabel, atau ikon ＋ di kanan atas tabel), ketik "
               "nama counterparty dan Kode PEFINDO entitas utamanya (mis. BRIS) — boleh hanya kode, nama diambil dari "
               "PEFINDO. **Hapus**: centang kotak di kiri baris, lalu klik ikon 🗑️ di kanan atas tabel. Kode PEFINDO "
               "yang diisi/diubah didaftarkan ke tab Sumber Rating saat cek rating.")
    daftar_df = st.data_editor(
        db["df"], num_rows="dynamic", hide_index=True, key=f"daftar_{kunci_tpl}_{db['versi']}",
        disabled=["Rating di file"], height=min(40 + 35 * (len(db["df"]) + 1), 330),
        column_config={"Counterparty": kol("TextColumn", width="large",
                                           help="Nama seperti di kolom Instrumen file Excel"),
                       "Kode PEFINDO": kol("TextColumn", width="small",
                                           help="Kode PEFINDO entitas utama group (dicek pertama). Kosong = pakai "
                                                "pengaturan di tab Sumber Rating."),
                       "Rating di file": kol("TextColumn", width="small"),
                       "_baris": None, "_kode_awal": None})
    st.session_state.daftar_skrg = daftar_df
    items, masalah = baca_daftar(daftar_df, snap, ent)
    n_baru = sum(it["Baris"] is None for it in items)
    hapus = dihapus(items, snap)
    st.caption(f"{len(items)} counterparty · **{n_baru}** baru · **{len(hapus)}** dihapus dari file"
               + (f" ({', '.join(hapus)})" if hapus else ""))
    for m_ in masalah:
        st.error(m_)
    sig = tanda_daftar(items)


    b1, b2 = st.columns([1, 2])
    cek = b1.button(f"4️⃣ 🔍 Cek rating per {tgl:%d/%m/%Y}", type="primary", disabled=bool(masalah), **LEBAR)
    paksa = b2.checkbox("Ambil ulang dari PEFINDO (abaikan data yang sudah diambil hari ini)")

    if cek and not masalah:
        pef = SumberPefindo(CACHE, paksa_ulang=paksa)
        # a) Kode PEFINDO yang diisi / diubah di tabel → nama dari PEFINDO, daftarkan sebagai entitas utama group
        isi_kode = [it for it in items if it["Kode"] and (it["Kode"] != it["KodeAwal"] or not it["Nama"])]
        nama_pef, kode_salah = {}, []
        if isi_kode:
            with st.spinner("Memeriksa Kode PEFINDO yang baru diisi…"):
                for it in isi_kode:
                    d, cat = pef.ambil(it["Kode"])
                    nama_pef[it["Kode"]] = d.nama if d is not None else None
                    if d is None and "tidak ada" in (cat or ""):
                        kode_salah.append(it["Kode"])
        nama_diisi = False
        for it in items:
            if not it["Nama"]:
                it["Nama"] = nama_pef.get(it["Kode"]) or it["Kode"]
                nama_diisi = True
        ganda = cek_ganda(items)
        if ganda:
            for m_ in ganda:
                st.error(m_ + " — ubah salah satu nama di tabel.")
        else:
            daftar_kode = [it for it in perlu_didaftarkan(items) if it["Kode"] not in kode_salah]
            ent_baru, pesan_daftar = daftarkan(ent, daftar_kode, nama_pef)
            if pesan_daftar:
                if LOKAL:
                    simpan_pengaturan(PENGATURAN, ent_baru, fit)
                st.session_state.ent = ent = ent_baru

            # b) cek rating tiap counterparty di daftar
            rows = []
            bar = st.progress(0.0, text="Memulai…")
            n = len(items)
            for i, it in enumerate(items, start=1):
                bar.progress(i / n, text=f"{i}/{n} · {it['Nama']}")
                tm = cek_group(it["Nama"], ent, fit, tgl, pef)
                lama = it["RatingFile"] or ""
                baru = tm.rating or lama
                rows.append({"No": i, "Counterparty": it["Nama"], "Status": status_temuan(tm),
                             "Rating di file": lama, "Rating periode ini": baru,
                             "Berubah": "baru" if it["Baris"] is None else ("✔" if lama != (baru or "") else ""),
                             "Lembaga": tm.lembaga or "—",
                             "Tgl rating": tm.tanggal.strftime("%d/%m/%Y") if tm.tanggal else "",
                             "Keterangan": keterangan(tm), "Entitas sumber": tm.entitas or "—",
                             "Outlook": tm.outlook or "", "Link": tm.url or tm.url_fitch,
                             "Cek Fitch": tm.url_fitch, "_ok": tm.rating is not None,
                             "_lama": tm.lama, "_induk": tm.induk, "_jenis_link": tm.jenis_link, "_bukti": tm.bukti})
            bar.empty()

            # c) isi tabel daftar disamakan dengan yang dipakai (nama dari PEFINDO, kode yang sudah terdaftar)
            kode_awal = {i: it["KodeAwal"] for i, it in enumerate(items) if it["Kode"] in kode_salah}
            tabel_baru = ke_tabel(items, kode_awal)
            sig = tanda_daftar(items)
            st.session_state.hasil = {"tgl": tgl, "tpl": kunci_tpl, "sig": sig, "items": items,
                                      "df": pd.DataFrame(rows), "offline": pef.gagal_koneksi >= 2 and pef.sukses == 0}
            if kode_salah:
                st.session_state.flash_warn = ("Kode tidak ditemukan di pefindo.com (tidak didaftarkan, periksa "
                                               "kodenya): " + ", ".join(kode_salah))
            if pesan_daftar:
                st.session_state.flash = "Didaftarkan di tab Sumber Rating: " + "; ".join(pesan_daftar)
            if nama_diisi or pesan_daftar or len(daftar_df) != len(items):
                set_daftar(tabel_baru, kunci_tpl)
            st.rerun()

    hasil = st.session_state.get("hasil")
    if hasil and (hasil["tgl"] != tgl or hasil["tpl"] != kunci_tpl):
        st.info("Tanggal atau file berubah — klik **Cek rating** lagi.")
    elif hasil and hasil.get("sig") != sig:
        st.info("Daftar counterparty berubah — klik **Cek rating** lagi.")
    elif hasil:
        df = hasil["df"]
        it_h = hasil["items"]
        if hasil["offline"]:
            st.warning("pefindo.com tidak bisa diakses dari komputer ini (cek internet / jaringan kantor). "
                       "Rating PEFINDO memakai data tersimpan terakhir bila ada; sisanya tetap memakai rating di file.")
        ok = df["_ok"]
        n_pef = int((df["Lembaga"] == "PEFINDO").sum())
        n_fit = int((df["Lembaga"] == L_FITCH).sum())
        n_ang = int(df["Keterangan"].str.contains("anggota group").sum())
        n_tdk = int((~ok).sum())
        n_lama = int(df["_lama"].sum()) if "_lama" in df else 0
        induk = df["_induk"].notna() if "_induk" in df else pd.Series(False, index=df.index)
        n_induk = int(induk.sum())
        n_pef -= int(((df["_lama"] | induk) & (df["Lembaga"] == "PEFINDO")).sum()) if "_lama" in df else 0
        n_fit -= int(((df["_lama"] | induk) & (df["Lembaga"] == L_FITCH)).sum()) if "_lama" in df else 0
        n_ubah = int((df["Berubah"] == "✔").sum())
        n_bru = int((df["Berubah"] == "baru").sum())
        hps = dihapus(it_h, snap)
        st.markdown(f"**Rating per {tgl_id(tgl)}** — PEFINDO **{n_pef}** · Fitch **{n_fit}** · "
                    f"dari anggota group **{n_ang}** · ikut induk group **{n_induk}** · ⚠️ rating lama **{n_lama}** · "
                    f"tidak ditemukan **{n_tdk}** · "
                    f"berubah dari file **{n_ubah}**"
                    + (f" · counterparty baru **{n_bru}**" if n_bru else "")
                    + (f" · dihapus **{len(hps)}**" if hps else ""))
        st.caption("Kolom *Rating periode ini* bisa diedit sebelum download. **❌ Tidak ditemukan** = tetap memakai rating "
                   "di file. **⚠️ Rating lama** = tidak ada rating yang masih berlaku (> 13 bulan) di PEFINDO maupun "
                   "tabel Fitch, jadi dipakai rating terakhir yang tersedia — mohon dicek. **(ikut induk)** = rating "
                   "sendiri sudah ≥ 3 tahun tidak diperbarui dan entitasnya anggota group lain (mis. Bank Raya di BRI "
                   "GROUP), jadi dipakai rating induk group itu. Situs Fitch tidak bisa dibaca "
                   "otomatis: klik **Cek Fitch**, lalu tempel tabel *Ratings*-nya di tab Sumber Rating.")
        tampil = df.drop(columns=[c for c in df.columns if c.startswith("_")])
        ed = st.data_editor(
            tampil, hide_index=True, key=f"ed_{hasil['tgl']}_{hasil['tpl']}_{hash(hasil['sig'])}",
            disabled=[c for c in tampil.columns if c != "Rating periode ini"],
            height=min(40 + 35 * len(tampil), 760),
            column_config={
                "No": kol("NumberColumn", width="small"),
                "Counterparty": kol("TextColumn", width="medium"),
                "Rating di file": kol("TextColumn", width="small"),
                "Rating periode ini": kol("TextColumn", width="medium", help="Bisa diedit"),
                "Status": kol("TextColumn", width="medium"),
                "Berubah": kol("TextColumn", width="small"),
                "Lembaga": kol("TextColumn", width="small"),
                "Link": kol("LinkColumn", width="small", display_text=r"https?://(?:www\.)?([a-z]+)\.",
                            help="Halaman sumber: PEFINDO (halaman emiten) atau pencarian di situs Fitch"),
                "Cek Fitch": kol("LinkColumn", width="small", display_text="Cek Fitch",
                                 help="Pencarian entitas ini di fitchratings.com (untuk cek manual)"),
                "Entitas sumber": kol("TextColumn", width="medium"),
                "Tgl rating": kol("TextColumn", width="small"),
                "Keterangan": kol("TextColumn", width="large"),
            })
        rating_akhir = {it["Nama"]: (v.strip() or None if isinstance(v, str) else None)
                        for it, v in zip(it_h, ed["Rating periode ini"])}
        salah = [k for k, v in rating_akhir.items() if v and not parse_rating(v)]
        if salah:
            st.warning("Format rating tidak dikenali (limit akan NA): " + ", ".join(salah))
        tanpa = [it["Nama"] for it in it_h if it["Baris"] is None and not rating_akhir.get(it["Nama"])]
        if tanpa:
            st.warning("Counterparty baru tanpa rating (limit di Excel akan NA): " + ", ".join(tanpa) +
                       " — isi kolom *Rating periode ini*, mis. idAA atau AA(idn).")
        snap_baru = dict(snap, nonmi=baris_untuk_limit(it_h, snap))
        tiers = [t for t, _ in (snap["bobot"].get("Eksternal") or [])]
        luar = [f"{r['Nama']} ({rating_akhir[r['Nama']]})" for r in snap_baru["nonmi"]
                if r["Limit"] is None and rating_akhir.get(r["Nama"]) and parse_rating(rating_akhir[r["Nama"]])
                and tiers and tier_eksternal(rating_akhir[r["Nama"]], tiers) is None]
        if luar:
            st.warning("Rating di luar tabel bobot Excel (idAAA…idBBB / AAA(idn)…BBB(idn)) → limit di Excel akan NA: "
                       + ", ".join(luar) + ". Ubah di kolom *Rating periode ini* bila perlu.")
        lim_baru = hitung_limit(snap_baru, rating_akhir, ta)
        lim_lama = hitung_limit(snap, {r["Nama"]: r["Rating"] for r in snap["nonmi"]})
        tot_baru = sum(v or 0 for v in lim_baru.values())
        tot_lama = sum(v or 0 for v in lim_lama.values())
        m1, m2, m3 = st.columns(3)
        m1.metric("Total limit Non MI (periode ini)", angka(tot_baru), delta=angka(tot_baru - tot_lama)
                  if tot_baru != tot_lama else None)
        m2.metric("Total limit Non MI (file)", angka(tot_lama))
        m3.metric("Total Aset Investasi", angka2(ta), help=f"Nilai lengkap: {format_id(ta)} miliar Rp")

        perbaiki = st.checkbox("Perbaiki rumus total agar menjumlah semua baris counterparty", value=True,
                               help="Di file contoh, TOTAL NON MANAJER INVESTASI memakai SUM(D7:D47) sehingga 3 baris "
                                    "terakhir tidak ikut terjumlah. Counterparty baru hanya ikut terjumlah bila "
                                    "opsi ini aktif.")
        ubah_daftar = daftar_berubah(it_h, snap)
        xls = tulis_template(data_tpl, snap, tgl, rating_akhir,
                             total_aset=ta if ta_berubah else None, tgl_aset=tgl_ta if ta_berubah else None,
                             perbaiki_total=perbaiki,
                             daftar=[{"Nama": it["Nama"], "Baris": it["Baris"]} for it in it_h] if ubah_daftar else None,
                             sumber_rating=df.to_dict("records"))
        st.caption("Sheet 2 — Sumber Rating: tautan yang dapat diklik, rating akhir, status pengecekan, dan bukti sumber.")
        st.download_button(f"5️⃣ ⬇️ Download Excel — Limit_Countreparty_{tgl:%d%m%Y}.xlsx", data=xls,
                           file_name=f"Limit_Countreparty_{tgl:%d%m%Y}.xlsx", type="primary",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **LEBAR)
        ket_daftar = ""
        if ubah_daftar:
            ket_daftar = f", baris counterparty ({n_bru} ditambah, {len(hps)} dihapus, nomor urut disusun ulang)"
        st.caption("Yang diganti di file: tanggal laporan, kolom Rating (Non MI)" + ket_daftar +
                   (", Total Aset Investasi" if ta_berubah else "") +
                   ". Format, rumus limit, dan bagian Manajer Investasi tetap seperti file asli; "
                   "limit otomatis dihitung ulang saat file dibuka di Excel.")
        if ubah_daftar:
            st.caption("💡 Periode berikutnya, unggah file hasil ini di langkah 2 supaya daftar counterparty "
                       "yang baru ikut terbawa.")
        bagian_emiten(lim_baru, [it["Nama"] for it in it_h], tgl)

# ============================================================================
# TAB 2 – CARI RATING (perusahaan di luar daftar default)
# ============================================================================
with tab_cari:
    sub_emiten, sub_efek = st.tabs(["🏢 Rating emiten (PEFINDO & Fitch)", "📄 Sukuk, obligasi & efek lain"])
    with sub_emiten:
        st.markdown("#### Cari rating perusahaan lain")
        st.caption("Untuk perusahaan yang tidak ada di daftar default: aplikasi memindai daftar emiten PEFINDO lalu "
                   "menampilkan rating pada tanggal yang dipilih beserta riwayatnya. Untuk Fitch disediakan link "
                   "pencarian langsung ke situs Fitch.")
        with st.form("form_cari"):
            f1, f2 = st.columns([3, 1])
            q_in = f1.text_input("Nama perusahaan atau kode PEFINDO", placeholder="mis. Indofood CBP, Pupuk, BTPN")
            tgl_c_in = f2.date_input("Rating per tanggal", value=tgl, format="DD/MM/YYYY")
            scan = st.form_submit_button("🔍 Scan PEFINDO & Fitch", type="primary")
        if scan and q_in.strip():
            q0 = q_in.strip()
            err = None
            try:
                hasil_c = pefindo.cari_kode(daftar_pefindo(), q0, n=10)
                hasil_c = hasil_c[hasil_c["Skor"] >= 0.45].drop(columns="Skor")
            except Exception as e:  # noqa: BLE001
                hasil_c = pd.DataFrame(columns=["Nama Perusahaan", "Kode", "Jenis Rating", "Industri"])
                err = str(e)
            if re.fullmatch(r"[A-Za-z0-9]{3,6}", q0) and q0.upper() not in set(hasil_c["Kode"]):
                hasil_c = pd.concat([pd.DataFrame([{"Nama Perusahaan": f"(kode {q0.upper()})", "Kode": q0.upper()}]),
                                     hasil_c], ignore_index=True)
            hasil_c["Link"] = hasil_c["Kode"].map(url_pefindo)
            st.session_state.cari = {"q": q0, "tgl": tgl_c_in, "hasil": hasil_c.reset_index(drop=True), "err": err,
                                     "data": None}
        cr = st.session_state.get("cari")
        if cr:
            q0, tgl_c = cr["q"], cr["tgl"]
            kiri, kanan = st.columns([3, 2], gap="large")
            with kiri:
                st.markdown(f"##### PEFINDO — “{q0}”")
                if cr["err"]:
                    st.warning(f"Daftar emiten PEFINDO tidak bisa diambil ({cr['err'][:120]}). "
                               "Jika tahu kodenya, ketik kode PEFINDO langsung (mis. ICBP).")
                hc = cr["hasil"]
                if hc.empty:
                    st.info("Tidak ditemukan di daftar emiten PEFINDO.")
                else:
                    st.dataframe(hc.fillna(""), hide_index=True,
                                 column_config={"Link": kol("LinkColumn", display_text="Buka PEFINDO", width="small")})
                    p1, p2 = st.columns([3, 1])
                    nama_kode = dict(zip(hc["Kode"], hc["Nama Perusahaan"]))
                    kode_pil = p1.selectbox("Pilih perusahaan", list(nama_kode),
                                            format_func=lambda k: f"{k} — {nama_kode.get(k, '')}")
                    p2.write("")
                    if p2.button("Ambil rating", type="primary", **LEBAR):
                        with st.spinner(f"Mengambil {kode_pil} dari pefindo.com…"):
                            d, cat = SumberPefindo(CACHE).ambil(kode_pil)
                        cr["data"], cr["cat"], cr["kode"] = d, cat, kode_pil
                d = cr.get("data")
                if cr.get("kode"):
                    kd = cr["kode"]
                    if d is None:
                        st.error(f"Data {kd} tidak bisa diambil: {cr.get('cat')}")
                    else:
                        r, why = rating_pefindo_pada(d, tgl_c)
                        nm = d.nama or kd
                        st.markdown(f"**{nm}** ({kd})")
                        m1, m2 = st.columns(2)
                        m1.metric(f"Rating per {tgl_c:%d/%m/%Y}", r["Rating"] if r is not None else "—",
                                  help=None if r is not None else why)
                        m2.metric("Rating terkini di PEFINDO", f"{d.rating or '—'} {d.outlook or ''}".strip(),
                                  help=f"Updated on {d.tgl_update:%d/%m/%Y}" if d.tgl_update else None)
                        if r is not None:
                            st.caption(f"Dari rilis {r['Tanggal Efektif']:%d/%m/%Y}" +
                                       (f" · outlook {r['Outlook']}" if r["Outlook"] else ""))
                        else:
                            st.caption(f"Tidak ada rating berlaku per {tgl_c:%d/%m/%Y}: {why}")
                        if cr.get("cat"):
                            st.caption(cr["cat"])
                        st.link_button(f"🔗 Buka halaman {kd} di PEFINDO", d.url)
                        rw, _ = riwayat_dari_emiten(d)
                        if rw:
                            rwd = pd.DataFrame(rw)[["Tanggal Efektif", "Rating", "Outlook", "Keterangan"]].iloc[::-1]
                            rwd["Tanggal Efektif"] = rwd["Tanggal Efektif"].dt.strftime("%d/%m/%Y")
                            st.dataframe(rwd.fillna(""), hide_index=True, height=min(40 + 35 * len(rwd), 320),
                                         column_config={"Keterangan": kol("TextColumn", width="large")})
                        lap_ra = ra_aktif()
                        if lap_ra is not None:
                            efek_ra = ra_pefindo.cari(lap_ra.data, nm)
                            with st.expander(f"📄 Efek di Rating Announcement per {tgl_id(lap_ra.tanggal)} "
                                             f"({len(efek_ra)} baris)"):
                                if efek_ra.empty:
                                    st.caption("Tidak ditemukan dengan nama ini — cari manual di sub-tab "
                                               "*Sukuk, obligasi & efek lain*.")
                                else:
                                    st.dataframe(efek_ra[["Efek", "Jenis", "Peringkat", "Tgl Peringkat", "Status"]],
                                                 hide_index=True, column_config={
                                                     "Efek": kol("TextColumn", width="large"),
                                                     "Tgl Peringkat": kol("DateColumn", format="DD/MM/YYYY")})
                        with st.form("tambah_ke_group"):
                            st.markdown("**Tambahkan ke daftar entitas group** (supaya ikut dicek otomatis)")
                            g1, g2 = st.columns(2)
                            grup_ada = sorted(ent["Group"].unique())
                            g_pil = g1.selectbox("Group", ["(group baru)"] + grup_ada)
                            g_baru = g2.text_input("Nama group baru (jika group baru)", placeholder="mis. INDOFOOD GROUP")
                            posisi = st.radio("Posisi", ["Anggota group (urutan terakhir)", "Entitas utama (urutan 1)"],
                                              horizontal=True)
                            if st.form_submit_button("➕ Tambahkan"):
                                grup = key_group(g_baru) if g_pil == "(group baru)" else g_pil
                                if not grup:
                                    st.error("Isi nama group baru.")
                                else:
                                    urut = 0 if posisi.startswith("Entitas utama") else 999
                                    e_baru = pd.concat([ent, pd.DataFrame([{
                                        "Group": grup, "Urutan": urut, "Entitas": nm, "Kode PEFINDO": kd,
                                        "Lembaga": "Otomatis", "Alias": None}])], ignore_index=True)
                                    simpan_set(ent=e_baru, pesan=f"{nm} ({kd}) ditambahkan ke {grup}.")
                                    st.rerun()
            with kanan:
                st.markdown(f"##### Fitch Ratings — “{q0}”")
                st.link_button(f"🔗 Cari “{q0}” di situs Fitch", url_fitch(q0))
                st.caption("Situs Fitch tidak bisa dipindai otomatis. Buka link di atas, lalu catat ratingnya di bawah "
                           "(atau tempel judul rilisnya di tab Sumber Rating).")
                cocok = fit[fit["Entitas"].str.contains(re.escape(q0), case=False, na=False)]
                if not cocok.empty:
                    st.markdown("Sudah ada di tabel Fitch:")
                    for nm_f in cocok["Entitas"].unique():
                        rf, whyf = rating_fitch_pada(fit, nm_f, tgl_c)
                        st.write(f"• {nm_f}: **{rf['Rating'] if rf is not None else '—'}** per {tgl_c:%d/%m/%Y}"
                                 + ("" if rf is not None else f" ({whyf})"))
                with st.form("tambah_fitch_cepat"):
                    st.markdown("**Catat rating Fitch**")
                    fa, fb, fc = st.columns([3, 1.4, 1.2])
                    f_ent = fa.text_input("Entitas", value=q0)
                    f_tgl = fb.date_input("Tanggal rilis", value=tgl_c, format="DD/MM/YYYY")
                    f_rat = fc.text_input("Rating", placeholder="AA+(idn)")
                    f_ket = st.text_input("Keterangan / judul rilis", placeholder="Fitch Affirms ... ; Outlook Stable")
                    f_link = st.text_input("Link rilis resmi Fitch (opsional)", placeholder="https://www.fitchratings.com/research/...")
                    f_skala = st.radio("Skala", ["Nasional Indonesia (idn)", "Internasional / negara lain"],
                                       horizontal=True,
                                       help="Rating internasional BBB ke atas dikonversi ke idAAA bila tidak ada rating "
                                            "(idn); di bawah BBB dan skala negara lain hanya disimpan sebagai informasi.")
                    if st.form_submit_button("➕ Simpan ke tabel Fitch"):
                        rr = re.sub(r"\s+", "", f_rat)
                        if f_skala.startswith("Nasional") and not rr.endswith(")") and parse_rating(rr + "(idn)"):
                            rr += "(idn)"
                        if not parse_rating(rr):
                            st.error("Format rating tidak dikenali. Contoh: AAA(idn), AA-(idn), BBB.")
                        else:
                            f_baru = pd.concat([fit, pd.DataFrame([{"Entitas": f_ent.strip(), "Tanggal": pd.Timestamp(f_tgl),
                                                                   "Rating": rr, "Outlook": None,
                                                                   "Link Rilis": f_link.strip() or None, "Keterangan": f_ket or "Input dari tab Cari Rating"}])],
                                               ignore_index=True)
                            simpan_set(fit=f_baru, pesan=f"Rating Fitch {rr} untuk {f_ent} tersimpan. Agar ikut dicek "
                                                          f"otomatis, pastikan nama entitas ini ada di daftar Entitas group.")
                            st.rerun()

    with sub_efek:
        halaman_efek()

# ============================================================================
# TAB 3 – SUMBER RATING
# ============================================================================
with tab_sumber:
    st.markdown("#### Cadangan pengaturan")
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        ent.to_excel(xw, sheet_name="Entitas_Group", index=False)
        fit.to_excel(xw, sheet_name="Rating_Fitch", index=False)
    st.download_button("Unduh pengaturan entitas & Fitch", buf.getvalue(), "pengaturan.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    cadangan = st.file_uploader("Pulihkan pengaturan dari Excel", type=["xlsx"], key="restore_settings")
    if st.button("Pulihkan pengaturan", disabled=cadangan is None):
        try:
            e = pd.read_excel(BytesIO(cadangan.getvalue()), sheet_name="Entitas_Group")
            f = pd.read_excel(BytesIO(cadangan.getvalue()), sheet_name="Rating_Fitch")
            if not {"Group", "Entitas"}.issubset(e.columns) or not {"Entitas", "Tanggal", "Rating"}.issubset(f.columns):
                raise ValueError("Kolom pengaturan tidak lengkap.")
            simpan_set(ent=e, fit=f, pesan="Pengaturan berhasil dipulihkan.")
            st.rerun()
        except Exception as e:
            st.error(f"Gagal memulihkan pengaturan: {e}")
    st.markdown("#### Entitas per group")
    st.caption("Urutan 1 = entitas utama. Kolom Lembaga: Otomatis = cek PEFINDO dulu lalu Fitch; PEFINDO / Fitch = "
               "hanya lembaga itu. Kalau tidak ada, lanjut ke urutan berikutnya (perusahaan anggota group). "
               "Kode PEFINDO = kode di pefindo.com.")
    belum = sorted({key_group(it["Nama"]) for it in items if it["Nama"]} - set(ent["Group"]))
    if belum:
        st.warning("Group di daftar counterparty yang belum punya entitas: " + ", ".join(belum))
    ed_ent = st.data_editor(ent, num_rows="dynamic", hide_index=True, key="ed_ent",
                            height=min(40 + 35 * (len(ent) + 2), 520),
                            column_config={"Group": kol("TextColumn", width="medium"),
                                           "Urutan": kol("NumberColumn", width="small", step=1),
                                           "Entitas": kol("TextColumn", width="large"),
                                           "Kode PEFINDO": kol("TextColumn", width="small"),
                                           "Lembaga": kol("SelectboxColumn", options=LEMBAGA_PILIHAN, width="small",
                                                          help="Otomatis = PEFINDO dulu lalu Fitch; PEFINDO/Fitch = "
                                                               "hanya lembaga itu"),
                                           "Alias": kol("TextColumn", width="large",
                                                        help="Nama lain untuk mengenali teks rilis Fitch (pisah ;)")})
    if st.button("💾 Simpan entitas group"):
        simpan_set(ent=ed_ent, pesan="Entitas group tersimpan.")
        st.rerun()

    with st.expander("🔎 Cari Kode PEFINDO"):
        with st.form("cari_kode"):
            q = st.text_input("Nama perusahaan / kode", placeholder="mis. Indofood, Sinar Mas, Pegadaian")
            cari = st.form_submit_button("Cari")
        if cari and q:
            try:
                h = pefindo.cari_kode(daftar_pefindo(), q)
                if h.empty:
                    st.info("Tidak ditemukan.")
                else:
                    st.dataframe(h.drop(columns="Skor"), hide_index=True)
            except Exception as e:  # noqa: BLE001
                st.error(f"Gagal mengambil daftar emiten dari pefindo.com: {e}")

    st.divider()
    st.markdown("#### Rating Fitch")
    st.info("Situs Fitch memblokir pembacaan otomatis, jadi rating Fitch dicatat dengan menempel teks. Dua cara: "
            "**(1)** buka halaman entitas di fitchratings.com (link *Cek Fitch* di hasil cek), blok tabel **Ratings** "
            "(RATING · ACTION · DATE · TYPE), salin, tempel di bawah, lalu pilih entitasnya; atau **(2)** tempel judul "
            "rilis Fitch (nama entitas dibaca otomatis). Yang dipakai untuk Excel hanya rating skala nasional Indonesia "
            "`(idn)`. Bila tidak ada, rating **internasional BBB ke atas dikonversi ke idAAA** (setara/di atas rating "
            "negara Indonesia); internasional di bawah BBB dan skala negara lain (mis. AA+(tha)) hanya sebagai informasi.")
    with st.form("form_fitch"):
        teks = st.text_area("Teks dari Fitch", height=140, placeholder=(
            "Tabel Ratings halaman entitas, mis.:\nBBB   Affirmed   22-Sep-2026   Long Term Issuer Default Rating\n"
            "AA+(tha)   Affirmed   22-Sep-2026   National Long Term Rating\n\natau judul rilis, mis.:\n"
            "12 Mar 2026  Fitch Affirms Bank OCBC NISP at 'AAA(idn)'; Outlook Stable"))
        ent_tempel = st.selectbox("Entitas (untuk tabel Ratings — namanya tidak tercantum di tabel)",
                                  ["(baca dari teks)"] + sorted(ent["Entitas"].unique()))
        baca = st.form_submit_button("Baca teks")
    if baca and teks.strip():
        pil = None if ent_tempel == "(baca dari teks)" else ent_tempel
        p = parse_tabel_fitch(teks, pil)
        if p.empty:
            cp = pd.DataFrame({"Nama": ent["Entitas"], "Nama Entitas": ent["Entitas"], "Alias": ent["Alias"],
                               "Kode PEFINDO": ent["Kode PEFINDO"]}).drop_duplicates("Nama")
            p = parse_teks_bebas(teks, cp, tgl, L_FITCH)
            p = p[p["Rating"].fillna("").str.contains(r"\(idn\)", regex=True)].copy()
            if pil:
                p["Nama"] = p["Nama"].fillna(pil)
                p["Simpan"] = p["Tingkat"].eq("perusahaan") & p["Tanggal"].notna()
            p["Skala"] = p["Rating"].map(skala_rating)
        st.session_state.parsed_fitch = p
    pf = st.session_state.get("parsed_fitch")
    if pf is not None:
        if pf.empty:
            st.warning("Tidak ada rating Fitch yang terbaca. Untuk tabel Ratings, pastikan baris berisi rating, "
                       "tanggal (mis. 22-Sep-2026) dan jenis rating (mis. Long Term Issuer Default Rating).")
        else:
            st.caption("Periksa hasil baca, pilih entitas bila kosong. Baris 'instrumen' (obligasi/sukuk) tidak "
                       "dicentang. Internasional BBB ke atas dikonversi ke idAAA saat cek rating (bila tidak ada (idn)).")
            edp = st.data_editor(pf[["Simpan", "Tanggal", "Nama", "Rating", "Skala", "Outlook", "Tingkat", "Teks"]],
                                 hide_index=True, key="ed_pf",
                                 column_config={"Simpan": kol("CheckboxColumn", width="small"),
                                                "Tanggal": kol("DateColumn", format="DD/MM/YYYY"),
                                                "Nama": kol("SelectboxColumn", options=sorted(ent["Entitas"].unique()),
                                                            width="large"),
                                                "Skala": kol("TextColumn", width="small", disabled=True),
                                                "Teks": kol("TextColumn", width="large", disabled=True)})
            if st.button("➕ Tambahkan ke tabel Fitch"):
                sel = edp[edp["Simpan"].fillna(False) & edp["Nama"].notna() & edp["Tanggal"].notna()]
                tambah = pd.DataFrame({"Entitas": sel["Nama"], "Tanggal": sel["Tanggal"], "Rating": sel["Rating"],
                                       "Outlook": sel["Outlook"],
                                       "Keterangan": [f"{t} [{sk}]" for t, sk in zip(sel["Teks"], sel["Skala"])]},
                                      columns=KOLOM_FITCH)
                st.session_state.parsed_fitch = None
                simpan_set(fit=pd.concat([fit, tambah], ignore_index=True), pesan=f"{len(tambah)} rating Fitch ditambahkan.")
                st.rerun()
    ed_fit = st.data_editor(fit, num_rows="dynamic", hide_index=True, key="ed_fit",
                            height=min(40 + 35 * (len(fit) + 2), 420),
                            column_config={"Entitas": kol("SelectboxColumn", options=sorted(ent["Entitas"].unique()),
                                                          width="large"),
                                           "Tanggal": kol("DateColumn", format="DD/MM/YYYY"),
                                           "Rating": kol("TextColumn", width="small", help="Contoh: AAA(idn), AA-(idn). "
                                                         "Rating tanpa (idn), mis. BBB, = skala internasional (BBB ke atas → idAAA)"),
                                           "Keterangan": kol("TextColumn", width="large"),
                                           "Link Rilis": kol("TextColumn", width="large", help="Tempel URL rilis resmi Fitch. Bila kosong, ekspor memakai link pencarian.")})
    if st.button("💾 Simpan tabel Fitch"):
        simpan_set(fit=ed_fit, pesan="Tabel Fitch tersimpan.")
        st.rerun()

# ============================================================================
# TAB 4 – PANDUAN
# ============================================================================
with tab_panduan:
    st.markdown("""
**Cara pakai**
1. Pilih **tanggal periode**.
2. (Opsional) unggah file Excel limit terbaru. Kalau tidak, dipakai file terakhir yang pernah diunggah.
   **Total Aset Investasi** (sel kuning di Excel) ada tepat di bawah Tanggal periode: isi nilai (miliar Rp) dan
   posisi tanggalnya bila ada angka terbaru — limit dihitung ulang dan sel itu diganti di Excel hasil. Nilainya
   tampil lengkap seperti di file (mis. 6182,063121329); desimal boleh sepanjang apa pun, pakai koma.
3. (Opsional) ubah **daftar counterparty** — isi awalnya sama dengan counterparty di file Excel:
   - **tambah**: klik **＋** (baris kosong paling bawah / ikon ＋ di kanan atas tabel), ketik nama counterparty
     (seperti di kolom Instrumen) dan Kode PEFINDO
     entitas utamanya. Boleh hanya mengisi kode (di kolom mana pun, mis. `JPFA`) — nama diambil dari PEFINDO;
   - **hapus**: centang kotak di kiri baris lalu klik ikon 🗑️;
   - **↺ Kembalikan sesuai file** membatalkan semua perubahan daftar.
   Kode PEFINDO yang diisi/diubah otomatis didaftarkan sebagai entitas utama group di tab Sumber Rating.
4. Klik **Cek rating**. Untuk tiap counterparty:
   - entitas utama → **PEFINDO** (kotak *Corporate Rating/Outlook* + riwayat press release, rating terakhir ≤ tanggal
     periode);
   - kalau tidak ada yang masih berlaku → **Fitch** skala nasional `(idn)` dari tabel Rating Fitch;
   - kalau dua-duanya tidak ada → **perusahaan anggota group** berikutnya (mis. Salim Group → Indofood → Salim Ivomas);
   - kalau rating terakhirnya sudah **≥ 3 tahun** tidak diperbarui (atau tidak ada sama sekali) dan entitasnya
     tercatat sebagai **anggota group lain** di tab Sumber Rating (Urutan > 1) → dipakai **rating induk group** itu,
     status **✅ … (ikut induk)**. Contoh: Bank Raya (rating PEFINDO terakhir idAA, Maret 2022) adalah anggota BRI GROUP
     → mengikuti rating BRI (idAAA);
   - kalau semua sumber hanya punya rating lama (> 13 bulan tetapi < 3 tahun, atau tidak punya induk group) → dipakai
     **rating terakhir yang tersedia**, ditandai **⚠️ Rating lama** supaya dicek;
   - kalau tetap tidak ada → **❌ Tidak ditemukan**, rating di file tidak diubah (counterparty baru: isi manual).
5. Periksa hasilnya (kolom *Rating periode ini* bisa diedit), lalu **Download Excel**. Counterparty baru ditambahkan
   di bawah counterparty terakhir dengan rumus limit yang sama dan tanda `v`; yang dihapus dibuang, nomor urut
   disusun ulang, dan bagian catatan & Manajer Investasi ikut bergeser (rumusnya tetap benar). Periode berikutnya,
   unggah file hasil ini supaya daftar barunya ikut terbawa.
6. (Opsional) **Masukkan limit ke Excel Limit Counterparty Emiten**: limit per group hasil langkah 5 dimasukkan ke kolom
   **Limit Group (Milyar Rp)** di sheet penilaian (Non Perbankan / Perbankan). Pakai file terakhir / file bawaan
   `Limit_Countreparty_Emiten_09122026.xlsx`, atau unggah file emiten terbaru — hasilnya mengikuti file yang dipakai.
   - Group di file emiten dicocokkan otomatis ke counterparty Excel limit (nama sama, nama mirip seperti
     *CIMB GROUP* ↔ *CIMB NIAGA GROUP*, atau lewat nama entitas seperti *PT Sarana Multi Infrastruktur* ↔ *SMI GROUP*);
     pilihan bisa diganti di tabel dan disimpan untuk periode berikutnya.
   - Bawaan yang diperbarui: sheet yang **tampil** di Excel (sheet yang di-hide biasanya arsip); bisa ditambah/dikurangi.
   - Hanya sel Limit Group yang berubah. Nilai lain (termasuk sheet Perbandingan), rumus, format, sheet lain, dan
     **urutan baris tetap** seperti file. Hasil rumus turunannya (Limit Emiten, Check, rujukan antar-sheet) ikut
     diperbarui sehingga angka baru langsung tampil.

**Cari Rating** (tab kedua) punya dua sub-tab:
- **🏢 Rating emiten** — untuk perusahaan di luar daftar default. Ketik nama/kode → aplikasi memindai daftar emiten
  PEFINDO → pilih → tampil rating pada tanggal yang dipilih, rating terkini, riwayat, dan link ke halaman PEFINDO.
  Hasilnya bisa langsung ditambahkan ke daftar entitas sebuah group. Untuk Fitch tersedia link pencarian ke situs
  Fitch dan form untuk mencatat ratingnya.
- **📄 Sukuk, obligasi & efek lain** — dari **Rating Announcement Report** PEFINDO (PDF bulanan semua perusahaan &
  efek yang diperingkat). Klik **Buka PEFINDO — Rating Announcement Report**, di kartu *Rating Announcement Report*
  pilih Year & Month lalu **Download**, kemudian **unggah PDF**-nya di aplikasi. Ketik nama perusahaan / efek / wali amanat,
  saring jenis efek (Obligasi, Sukuk, MTN, Obligasi Subordinasi, EBA, …), lalu **pilih satu efek**: tampil peringkat
  saat ini & sebelumnya, outlook, masa berlaku, jatuh tempo, kupon, wali amanat, status. Bisa unduh **PDF halaman
  perusahaan itu saja (baris efek ditandai kuning)**, PDF lengkap, atau hasil pencarian ke Excel. PDF yang sudah
  diunggah disimpan (`data/ra_pefindo/` di mode lokal; per sesi di mode cloud) sehingga tidak perlu diunggah ulang.

**Contoh tanggal**: PEFINDO menerbitkan rating baru 9/11/2026. Jika Anda memilih 8/11/2026, yang diambil adalah
rating sebelum 9/11/2026.

**Catatan**
- Rating PEFINDO diambil dari halaman publik pefindo.com dan disimpan sementara per sesi cloud (atau di `data/cache_pefindo/` untuk mode lokal), dipakai ulang
  di hari yang sama, dan sebagai cadangan bila internet terputus.
- Rating yang sudah ditarik, atau yang terakhir diperbarui lebih dari ±13 bulan sebelum tanggal periode, dianggap
  tidak berlaku → aplikasi mencari ke sumber berikutnya; bila tak ada satu pun yang berlaku, rating terakhir dipakai
  dengan tanda ⚠️.
- **Fitch** tidak bisa dibaca otomatis (situs memblokir akses program). Klik *Cek Fitch* di hasil cek, salin tabel
  *Ratings* halaman entitasnya, tempel di tab Sumber Rating. Rating `(idn)` didahulukan; bila tidak ada, rating
  **internasional BBB ke atas dikonversi ke `idAAA`** (setara/di atas rating negara Indonesia), mis. Bangkok Bank
  `BBB` → `idAAA` (status ✅ Fitch (konversi)). Internasional di bawah BBB dan skala negara lain (`AA+(tha)`) hanya
  tampil di Keterangan sebagai informasi.
- Rating di luar tabel bobot Excel (mis. `idBBB+`, `idSD`, `BBB`) diberi peringatan sebelum download.
- Mode cloud: pengaturan entitas & rating Fitch hanya disimpan selama sesi; unduh/pulihkan cadangan pada tab Sumber Rating. Mode lokal: tersimpan di `data/pengaturan.xlsx`.
- Sheet kedua **Sumber Rating** berisi audit rating Non MI, link PEFINDO, URL rilis Fitch jika diisi atau link pencarian, dan penanda rating manual.
""")
