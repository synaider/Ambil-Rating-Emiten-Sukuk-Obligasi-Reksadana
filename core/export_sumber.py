"""Audit trail rating Non MI pada worksheet kedua; tidak mengubah rumus limit."""
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from urllib.parse import urlparse

JUDUL = "SUMBER RATING | AUDIT COUNTERPARTY"


def _teks(ws, row, col, value):
    c = ws.cell(row, col)
    if value is not None:
        c.value = str(value)
        c.data_type = "s"  # teks sumber tidak boleh dieksekusi sebagai formula
    return c


def _url(v):
    if not isinstance(v, str):
        return None
    try:
        p = urlparse(v)
        if p.scheme == "https" and p.hostname in ("pefindo.com", "www.pefindo.com", "fitchratings.com", "www.fitchratings.com") and not p.username and not p.password:
            return v
    except ValueError:
        pass
    return None


def tulis_sheet_sumber(wb, utama, tanggal, sumber, rating_baru, posisi):
    # Ganti hanya sheet audit buatan aplikasi, bukan sheet pengguna dengan nama sama.
    for old in list(wb.worksheets):
        if old is not utama and old.title.startswith("Sumber Rating") and old["A1"].value == JUDUL:
            wb.remove(old)
    if wb.index(utama) != 0:
        wb.move_sheet(utama, offset=-wb.index(utama))
    ws = wb.create_sheet("Sumber Rating", index=1)
    headers = ["No", "Counterparty", "Rating di file", "Rating sumber", "Rating akhir (Excel)",
               "Lembaga", "Entitas sumber", "Tanggal rating / referensi", "Outlook", "Status", "Jenis tautan", "Link sumber", "Bukti / keterangan", "Baris Sheet 1"]
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    ws["A1"] = JUDUL
    ws["A1"].font = Font(bold=True, color="FFFFFF", size=15)
    ws["A1"].fill = PatternFill("solid", fgColor="17365D")
    ws.row_dimensions[1].height = 26
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=len(headers))
    ws["A2"] = f"Periode {tanggal:%d/%m/%Y} | Non MI | Tautan pencarian bukan bukti rating; Fitch input manual belum diverifikasi otomatis."
    ws["A2"].font = Font(italic=True, color="475569")
    ws.merge_cells(start_row=3,start_column=1,end_row=3,end_column=len(headers))
    ws["A3"] = "Rating akhir mengikuti sel rating pada laporan. Rating yang diedit manual atau dipertahankan dari file tidak diklaim berasal dari tautan."
    for j,h in enumerate(headers,1):
        c=ws.cell(4,j,h); c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="1F4E78"); c.alignment=Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[4].height=32
    for i, item in enumerate(sumber, 1):
        name=item["Counterparty"]; row=4+i; baris=posisi[name]
        found=bool(item.get("_ok")); hasil=item.get("Rating periode ini") or ""; akhir=utama.cell(baris,6).value or ""
        manual=str(akhir).strip()!=str(hasil).strip()
        lembaga=item.get("Lembaga") or "—"; link=_url(item.get("Link")); jenis=item.get("_jenis_link") or "Tidak ada tautan"
        if manual: status="Diubah manual; sumber tidak membuktikan rating akhir"
        elif not found: status="Rating file dipertahankan" if akhir else "Rating tidak ditemukan"
        elif item.get("_induk"): status=f"Mengikuti induk group {item['_induk']} ({lembaga}); rating sendiri >= 3 tahun tidak diperbarui"
        elif item.get("_lama"): status=f"Rating lama {lembaga} (terakhir tersedia, > 13 bulan) — perlu dicek"
        elif lembaga=="Fitch": status="Fitch: data input pengguna / file (belum diverifikasi otomatis)"
        else: status="Ditemukan PEFINDO"
        bukti=" | ".join(str(x) for x in (item.get("_bukti"),item.get("Keterangan")) if x)
        vals=[i,name,item.get("Rating di file"),hasil if found else None,akhir,lembaga,item.get("Entitas sumber"),item.get("Tgl rating"),item.get("Outlook"),status,jenis,link,bukti,baris]
        for j,v in enumerate(vals,1):
            c=ws.cell(row,j,v) if j in (1,14) else _teks(ws,row,j,v)
            c.alignment=Alignment(vertical="top",wrap_text=True)
            if i%2==0: c.fill=PatternFill("solid",fgColor="F0F5FA")
        if link:
            c=ws.cell(row,12); c.hyperlink=link; c.font=Font(color="0563C1",underline="single")
        ws.row_dimensions[row].height=54
    ws.freeze_panes="C5"; ws.auto_filter.ref=f"A4:N{max(4,4+len(sumber))}"
    for j,w in enumerate([7,33,16,16,18,14,36,19,14,38,35,55,65,12],1): ws.column_dimensions[get_column_letter(j)].width=w
    wb.active=0
