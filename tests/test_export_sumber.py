from datetime import date
from io import BytesIO
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from core.sumber import cek_group, rapikan_entitas, rapikan_fitch, url_fitch
from core.template_excel import baca_template, tulis_template

ROOT = Path(__file__).resolve().parents[1]


def test_sheet_sumber_hyperlink_manual_dan_ulang():
    data = (ROOT / 'data/contoh/Limit_Countreparty_09102026.xlsx').read_bytes()
    snap = baca_template(data)
    nama = [r['Nama'] for r in snap['nonmi'][:3]]
    daftar = [{'Nama': r['Nama'], 'Baris': r['Baris']} for r in snap['nonmi'][:3]]
    link_pef = 'https://www.pefindo.com/rating-action-reports/rating-report/TEST'
    link_fit = 'https://www.fitchratings.com/research/example-test'
    rows = [
        {'Counterparty': nama[0], 'Rating di file': 'idAAA', 'Rating periode ini': 'idAA', 'Lembaga': 'PEFINDO', 'Link': link_pef, '_ok': True, '_jenis_link': 'Halaman emiten PEFINDO', '_bukti': '=TEST()'},
        {'Counterparty': nama[1], 'Rating di file': 'idAA+', 'Rating periode ini': 'AA(idn)', 'Lembaga': 'Fitch', 'Link': link_fit, '_ok': True, '_jenis_link': 'URL rilis Fitch (input pengguna)'},
        {'Counterparty': nama[2], 'Rating di file': 'idAA', 'Rating periode ini': 'idAA', 'Lembaga': '—', 'Link': url_fitch('Example'), '_ok': False},
    ]
    ratings = {nama[0]: 'idAA', nama[1]: 'A(idn)', nama[2]: 'idAA'}
    out = tulis_template(data, snap, date(2026,12,7), ratings, daftar=daftar, sumber_rating=rows)
    wb = load_workbook(BytesIO(out)); ws = wb.worksheets[1]
    assert wb.sheetnames == ['Sheet1','Sumber Rating']
    assert ws['L5'].hyperlink.target == link_pef and ws['L6'].hyperlink.target == link_fit
    assert ws['E6'].value == 'A(idn)' and 'Diubah manual' in ws['J6'].value
    assert ws['D7'].value is None and 'dipertahankan' in ws['J7'].value
    assert ws['M5'].data_type == 's' and wb.active['F8'].value == 'A(idn)'
    out2 = tulis_template(out, baca_template(out), date(2026,12,8), ratings, sumber_rating=rows)
    assert load_workbook(BytesIO(out2)).sheetnames == ['Sheet1','Sumber Rating']


def test_fitch_link_rilis_dan_fallback():
    class Pef:
        def ambil(self, kode):
            raise AssertionError('Fitch only')
    e = rapikan_entitas(pd.DataFrame([{'Group':'TEST','Urutan':1,'Entitas':'PT Contoh','Lembaga':'Fitch'}]))
    def check(link):
        f = rapikan_fitch(pd.DataFrame([{'Entitas':'PT Contoh','Tanggal':'2026-12-01','Rating':'AA(idn)','Link Rilis':link}]))
        return cek_group('TEST',e,f,date(2026,12,7),Pef())
    valid='https://www.fitchratings.com/research/test'
    assert check(valid).url == valid
    for link in [None, 'https://fitchratings.com.evil.example/research/test', 'javascript:alert(1)']:
        t=check(link)
        assert t.url == url_fitch('PT Contoh') and 'Pencarian' in t.jenis_link
