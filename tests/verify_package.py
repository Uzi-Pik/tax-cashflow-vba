"""Independent ledger math and macro container checks (not an Excel VBA test)."""
import json
from collections import defaultdict
from datetime import date
from math import isclose
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from openpyxl import load_workbook

root = Path(__file__).resolve().parents[1]
expected = json.loads((root/'tests'/'expected.json').read_text())
wb = load_workbook(root/'Tax-Cashflow-Preview.xlsx',data_only=True)
records = list(wb['Ledger'].values)[1:]
assert len(records) == expected['rows']
assert len({r[0] for r in records}) == len(records)
assert len({r[1] for r in records}) == 8
bucket = defaultdict(float)
for _, cid, when, kind, currency, amount, booked_rate, booked_ils in records:
    assert cid.startswith('C') and amount > 0 and currency in {'ILS','USD'}
    assert isclose(amount * booked_rate, booked_ils)
    bucket[(when.year,when.month,kind,currency)] += amount
    bucket[(when.year,when.month,kind,'BOOKED')] += booked_ils
base=low=high=reserve=exposure=0.0
for y,m in [(2025,12),*((2026,m) for m in range(1,6))]:
    r_us = bucket[(y,m,'RECEIPT','USD')]*1.08
    s_us = bucket[(y,m,'SPEND','USD')]*1.06
    r = bucket[(y,m,'RECEIPT','ILS')]*1.08 + r_us*3.45
    s = bucket[(y,m,'SPEND','ILS')]*1.06 + s_us*3.45
    base += r-s; low += .88*r - 1.06*s; high += 1.12*r - .94*s
    reserve += max(r-s,0)*.25; exposure += r_us-s_us
actual = [bucket[(2026,m,'RECEIPT','BOOKED')] for m in range(6,12)]
last_year = [bucket[(2025,m,'RECEIPT','BOOKED')] for m in range(6,12)]
for key,value in [('base',base),('low',low),('high',high),('reserve',reserve),('wape',sum(abs(a-b) for a,b in zip(actual,last_year))/sum(actual)),('net_usd',exposure)]:
    assert isclose(expected[key], value), (key,value)
D=wb['Dashboard']
for location,value in [('B9',base),('E9',low),('H9',reserve),('K9',base-reserve),('L31',base)]:
    assert isclose(D[location].value,value), location
with ZipFile(root/'Tax-Cashflow.xlsm') as native, ZipFile(root/'Tax-Cashflow-Preview.xlsx') as preview:
    assert native.testzip() is None and preview.testzip() is None
    assert 'xl/vbaProject.bin' in native.namelist() and 'xl/vbaProject.bin' not in preview.namelist()
    assert 'application/vnd.ms-excel.sheet.macroEnabled.main+xml' in native.read('[Content_Types].xml').decode()
    assert 'relationships/vbaProject' in native.read('xl/_rels/workbook.xml.rels').decode()
    assert 'OpenTaxWorkbench' in native.read('xl/drawings/vmlDrawing1.vml').decode()
    for i in range(1,8):
        props = ET.fromstring(native.read(f'xl/worksheets/sheet{i}.xml')).find('{*}sheetPr')
        assert props.attrib.get('codeName') == f'Sheet{i}'
    assert native.read('xl/worksheets/sheet6.xml') != b''
    assert not any('externalLinks/' in n or 'connections.xml' in n for n in native.namelist())
print('Ledger totals, worksheet caches, sensitivity center and OOXML macro structure pass.')
