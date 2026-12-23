"""Regression checks for workbook structure, ABI boundaries and safe text."""

from __future__ import annotations

import io
import os
import runpy
import sys
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from types import SimpleNamespace

import pytest
from defusedxml.ElementTree import fromstring

from pyfastexcel import StreamWriter, Workbook, driver
from pyfastexcel.chart import Chart, ChartSeries
from pyfastexcel.enums import ChartType
from pyfastexcel.utils import cell_reference_to_index


def read_xlsx(source):
    return pytest.importorskip('openpyxl').load_workbook(source, data_only=False)


@pytest.mark.parametrize('engine', ['NormalWriter', 'StreamWriter'])
@pytest.mark.parametrize('wire', ['json', 'pfx2'])
@pytest.mark.parametrize('mode', ['auto', 'literal'])
def test_formulas_and_plain_data(tmp_path, monkeypatch, engine, wire, mode):
    monkeypatch.setenv('PYFASTEXCEL_WIRE', wire)
    w = StreamWriter()
    if mode == 'literal':
        w.set_formula_mode(mode)
    w.ws._writer_engine = engine
    w.append_row(['=1+2', ' x\n', 'a&b<字>', '@a', '+1', '-1', 4, True])
    w.create_sheet('資料', plain_data=[['=1+2']])
    w.ws._writer_engine = engine
    path = tmp_path / '報表.xlsx'
    w.save(str(path))
    exported = read_xlsx(path)
    for sheet in exported:
        assert sheet['A1'].data_type == ('s' if mode == 'literal' or sheet.title == '資料' else 'f')
        assert sheet['A1'].value == '=1+2'
    first = exported.worksheets[0]
    assert [c.value for c in first[1][1:]] == [' x\n', 'a&b<字>', '@a', '+1', '-1', 4, True]


@pytest.mark.parametrize('disabled', ['', '1'])
def test_literal_bulk_and_cache(tmp_path, monkeypatch, disabled):
    monkeypatch.setenv('PYFASTEXCEL_DISABLE_DIRECT', disabled)
    w = StreamWriter()
    w.append_rows([['=1+2', 'x' * 70]] * 1040)
    data = w.read_lib_and_create_excel()
    assert read_xlsx(io.BytesIO(data)).active['A1'].data_type == 'f'
    w.set_formula_mode('auto')
    assert w.decoded_bytes is data
    w.set_formula_mode('literal')
    path = tmp_path / 'literal.xlsx'
    w.save(str(path))
    with zipfile.ZipFile(path) as z:
        root = fromstring(z.read('xl/worksheets/sheet1.xml'))
        assert not root.findall('.//{*}f')
    sheet = read_xlsx(path).active
    assert sheet['A1040'].value == '=1+2'
    assert sheet['A1040'].data_type == 's'
    assert w.ws.data[0][0][0] == '=1+2'
    w.set_formula_mode('auto')
    buf = io.BytesIO()
    w.save(buf)
    assert read_xlsx(buf).active['A1040'].data_type == 'f'


def test_formula_mode_is_workbook_local():
    def export(literal):
        w = StreamWriter()
        w.append_row(['=1+2'])
        if literal:
            w.set_formula_mode('literal')
        with zipfile.ZipFile(io.BytesIO(w.read_lib_and_create_excel())) as z:
            root = fromstring(z.read('xl/worksheets/sheet1.xml'))
            return len(root.findall('.//{*}f'))

    with ThreadPoolExecutor(4) as pool:
        assert list(pool.map(export, [True, False] * 8)) == [0, 1] * 8


def test_formula_feature_check(monkeypatch):
    w = Workbook()
    with pytest.raises(ValueError):
        w.set_formula_mode('other')
    w.set_formula_mode('literal')
    old = SimpleNamespace(FreeCPointer=lambda *args: None)
    monkeypatch.setattr(w, '_read_lib', lambda _path: old)
    with pytest.raises(RuntimeError, match='lacks literal'):
        w.read_lib_and_create_excel()
    old.SupportsLiteralStrings = lambda: 0
    with pytest.raises(RuntimeError, match='lacks literal'):
        w.read_lib_and_create_excel()


def test_only_load_named_native_file(monkeypatch, tmp_path):
    w = Workbook()
    monkeypatch.setattr(driver, 'BASE_DIR', tmp_path)
    monkeypatch.setattr(driver.ctypes, 'CDLL', Path)
    ext = {'linux': '.so', 'win32': '.dll', 'darwin': '.dylib'}[sys.platform]
    name = 'pyfastexcel' + ext
    decoy = tmp_path / ('other' + ext)
    decoy.touch()
    (tmp_path / 'other').mkdir()
    (tmp_path / 'other' / name).touch()
    with pytest.raises(OSError):
        w._read_lib(None)
    if sys.platform != 'win32':
        (tmp_path / name).symlink_to(decoy)
        with pytest.raises(OSError):
            w._read_lib(None)
        (tmp_path / name).unlink()
    (tmp_path / name).touch()
    assert w._read_lib(None) == tmp_path.resolve() / name
    assert w._read_lib(decoy) == decoy.absolute()
    with pytest.raises(ValueError):
        w._read_lib('abc\x00xyz')


def test_export_path_guard(tmp_path):
    w = Workbook()
    path = tmp_path / 'report.xlsx'
    malformed = str(path) + '\x00.xlsx'
    with pytest.raises(ValueError, match='null'):
        w.save(malformed)
    client = driver.NativeExcelClient(w._read_lib(None))
    with pytest.raises(ValueError, match='null'):
        client.export_to_file(b'', malformed, 1)
    assert not path.exists()


@pytest.mark.parametrize('bad', ['A0', 'A1048577', 'XFE1', 'A-1', 'A1B2', 'A1\n'])
def test_invalid_address(bad):
    with pytest.raises(ValueError):
        cell_reference_to_index(bad)


def test_ranges_and_budget(monkeypatch):
    assert cell_reference_to_index('$XFD$1048576') == (1048575, 16383)
    monkeypatch.setenv('PYFASTEXCEL_MAX_PREALLOC_CELLS', '6')
    Workbook(pre_allocate={'n_rows': 2, 'n_cols': 3})
    for h, w in [(2, 4), (0, 16385), (1048577, 0), (-1, 1)]:
        with pytest.raises(ValueError):
            Workbook(pre_allocate={'n_rows': h, 'n_cols': w})
    w = Workbook()
    sheet = w['Sheet1']
    sheet.cell(1, 1, 'first')
    sheet.cell(101, 11000, 'last')
    assert sheet.data[0][0][0] == 'first'
    assert sheet.data[100][10999][0] == 'last'
    assert sum(map(len, sheet.data)) < 12000
    sheet.cell(100, 3, 'between')
    assert sheet.data[99][2][0] == 'between'


def test_comment_replacement_and_one_based_cell():
    w = Workbook()
    sheet = w['Sheet1']
    sheet.cell(1, 1, 'first')
    sheet.add_comment('A1', 'user', 'first comment')
    sheet.add_comment('A1', 'editor', 'updated')
    saved = read_xlsx(io.BytesIO(w.read_lib_and_create_excel())).active
    assert saved['A1'].value == 'first'
    assert saved['A1'].comment.text == 'updated'
    assert saved['A1'].comment.author == 'editor'


def test_chart_types_generate_series():
    w = Workbook()
    ws = w['Sheet1']
    ws[0] = ['x', 'y', 'size']
    ws[1] = [1, 3, 7]
    ws[2] = [2, 4, 8]
    for i, kind in enumerate(ChartType):
        series = ChartSeries(
            name='Sheet1!B1',
            categories='Sheet1!A2:A3',
            values='Sheet1!B2:B3',
            sizes='Sheet1!C2:C3',
        )
        ws.add_chart('E' + str(1 + i * 20), [Chart(chart_type=kind, series=[series])])
    with zipfile.ZipFile(io.BytesIO(w.read_lib_and_create_excel())) as z:
        for i, kind in enumerate(ChartType, start=1):
            chart = fromstring(z.read(f'xl/charts/chart{i}.xml'))
            assert chart.find('.//{*}ser') is not None, kind
            assert 'Sheet1!B2:B3' in [n.text for n in chart.findall('.//{*}f')], kind


@pytest.mark.parametrize('script', ['example.py', 'examples/full_examples.py'])
def test_public_examples(tmp_path, script, monkeypatch):
    root = Path(__file__).resolve().parents[1]
    monkeypatch.chdir(tmp_path)
    runpy.run_path(str(root / script), run_name='__main__')
    paths = sorted(tmp_path.glob('*.xlsx'))
    assert len(paths) == 2
    for path in paths:
        with zipfile.ZipFile(path) as z:
            assert z.testzip() is None
            for part in z.namelist():
                if part.endswith(('.xml', '.rels', '.vml')):
                    fromstring(z.read(part))
        wb = read_xlsx(path)
        if script == 'example.py':
            assert len(wb.worksheets) == (2 if 'stream' in path.name else 1)
            continue
        normal = 'NormalWriter' in path.name
        assert len(wb.worksheets) == (10 if normal else 9)
        assert wb['SetStyle']['B2'].alignment.vertical == 'top'
        assert len(wb['MergeCells'].merged_cells.ranges) == (3 if normal else 2)
        assert wb['SetPanes'].freeze_panes == 'L30'
        assert wb['FreezePanes'].freeze_panes == 'A34'
        assert len(wb['DataValidation'].data_validations.dataValidation) == 2
        assert sum(c.comment is not None for c in wb['Comment']._cells.values()) == 5
        assert len(wb['Table'].tables) == 1
        assert len(wb['Chart']._charts[0]._charts) == 2
        assert len(wb['PivotTable']._pivots) == 1
        assert ('GroupColumnAndRows' in wb.sheetnames) == normal


@pytest.mark.skipif(os.name != 'posix', reason='POSIX file permissions')
@pytest.mark.parametrize('cached', [True, False])
def test_private_output_file(tmp_path, cached):
    path = tmp_path / 'private.xlsx'
    w = Workbook(plain_data=[['data']])
    if cached:
        w.read_lib_and_create_excel()
    w.save(str(path))
    assert path.stat().st_mode & 0o077 == 0
    path.chmod(0o640)
    w.save(str(path))
    assert path.stat().st_mode & 0o777 == 0o640


@pytest.mark.parametrize('wire', ['json', 'pfx2'])
def test_structure_protection_metadata(monkeypatch, wire):
    monkeypatch.setenv('PYFASTEXCEL_WIRE', wire)
    w = Workbook(plain_data=[['value']])
    w.protect_workbook('SHA-512', 'example-only', lock_structure=True)
    with zipfile.ZipFile(io.BytesIO(w.read_lib_and_create_excel())) as z:
        xml = z.read('xl/workbook.xml')
        meta = fromstring(xml).find('{*}workbookProtection')
        assert meta is not None and meta.get('lockStructure') in ('true', '1')
        assert meta.get('workbookAlgorithmName') == 'SHA-512'
        assert meta.get('workbookHashValue') and meta.get('workbookSaltValue')
        assert b'example-only' not in xml


def test_range_rejected_before_padding(monkeypatch):
    w = Workbook()
    ws = w['Sheet1']
    ws['A1'] = 'keep'
    before = [row[:] for row in ws.data]
    with pytest.raises(ValueError):
        ws['B5:E10'] = [['x']]
    with pytest.raises(ValueError):
        _ = ws['A0:B2']
    with pytest.raises(ValueError):
        ws['D1:B2'] = [[1]]
    with pytest.raises(ValueError, match='Too many columns'):
        ws[0] = [1] * (ws.MAX_COL + 1)
    with pytest.raises(ValueError, match='outside Excel'):
        ws._expand_row_and_cols(ws.MAX_ROW, 0)
    monkeypatch.setenv('PYFASTEXCEL_MAX_PREALLOC_CELLS', '6')
    with pytest.raises(ValueError):
        ws['C2:D3'] = [[1, 2], [3, 4]]
    assert ws.data == before
    ws['B2:C3'] = [[1, 2], [3, 4]]
    assert ws['B2'][0] == 1
    assert ws['C3'][0] == 4
