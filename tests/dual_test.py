"""Exercise old mutation and export semantics as well as the Go fast path."""

from __future__ import annotations

import io
import zipfile

import pytest

from pyfastexcel import CustomStyle, StreamWriter, Workbook, wire


class Report(StreamWriter):
    red = CustomStyle(font_color='FF0000')
    blue = CustomStyle(font_color='0000FF')


def members(raw):
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        assert z.testzip() is None
        return {name: z.read(name) for name in z.namelist()}


def test_pending_alias_and_old_mutations():
    w = Report()
    w.row_append(1, 'blue')
    alias = w._row_list
    w.row_append('字', 'red')
    w.create_row()
    alias[0] = ('edited', 'blue')
    w.row_append_list([True, None], 'red', create_row=False)
    w.row_append(-1)
    w.create_row()
    assert w.ws.data[0] is alias
    assert w.ws.data == [
        [('edited', 'blue'), ('字', 'red')],
        [(True, 'red'), ('None', 'red'), (-1, 'DEFAULT_STYLE')],
    ]


def test_plan_cache_is_immutable_and_overrides_are_visible():
    w = Report()
    names = ('blue', 'red')
    w.append_row([1, 2], names)
    w.append_row([3, 4], names)
    mutable = list(names)
    w.append_row([5, 6], mutable)
    mutable.reverse()
    w.append_row([7, 8], mutable)
    mutable[0] = 'missing'
    with pytest.raises(ValueError):
        w.append_row([84, 85], mutable)
    assert [r[0][1] for r in w.ws.data] == ['blue', 'blue', 'blue', 'red']


@pytest.mark.parametrize('value', [2**64, -(2**63) - 1, float('inf'), float('nan')])
def test_numeric_fallback_only_when_needed(value):
    w = Report()
    for number in (1, value, 3):
        w.row_append(number, 'red')
        w.create_row()
    w.append_row([value], 'blue')
    w.append_row(range(200, 170, -1))
    assembled = w._collect_export(compact=True)
    encoded = wire.encode_payload(assembled)
    assert encoded == wire.encode_payload(w._build_export_data())
    assert encoded.startswith(b'PFX2') == isinstance(value, float)


@pytest.mark.parametrize('plain', [True, False])
def test_direct_mixed_sheet_types_and_worksheet_options(monkeypatch, tmp_path, plain):
    w = Report()
    w.append_rows((range(i, i + 16) for i in range(2400)), style='blue')
    w.ws.set_cell_width('B', 17)
    w.ws.set_panes(freeze=True, y_split=1, top_left_cell='A2', active_pane='bottomLeft')
    w.ws.auto_filter('A1:P2400')
    w.ws.merge_cell('A1:B1')
    other = [['=A1', 7.5, True, '臺灣 & ✨', '', ' x ']] * 310
    w.create_sheet('摘要', plain_data=other if plain else None)
    if not plain:
        w.append_rows(other, style='red')
    w.create_sheet('空白')
    w.file_props.update(Created='2026-01-01T00:00:00Z', Modified='2026-01-01T00:00:00Z')
    monkeypatch.setenv('PYFASTEXCEL_DISABLE_DIRECT', '1')
    original = members(w.read_lib_and_create_excel())
    monkeypatch.delenv('PYFASTEXCEL_DISABLE_DIRECT')
    target = tmp_path / '報表.xlsx'
    w.save(str(target))
    assert original == members(target.read_bytes())
    assert original == members(w.read_lib_and_create_excel())
    assert b'<mergeCell ' in original['xl/worksheets/sheet1.xml']
    assert b'<autoFilter ' in original['xl/worksheets/sheet1.xml']
    assert b'<pane ' in original['xl/worksheets/sheet1.xml']


@pytest.mark.parametrize(
    's',
    [
        '_x0044_',
        pytest.param('台' * 33000, id='long-unicode'),
        '=&<"\'>',
        '\x00\t\n\r',
        '\ufeff',
        '',
    ],
)
def test_direct_text_edge_cases(tmp_path, monkeypatch, s):
    w = Report()
    w.append_rows((range(36) for _ in range(1100)), style='red')
    w.append_row([s], style='blue')
    monkeypatch.setenv('PYFASTEXCEL_DISABLE_DIRECT', '1')
    expected = members(w.read_lib_and_create_excel())
    monkeypatch.delenv('PYFASTEXCEL_DISABLE_DIRECT')
    assert members(w.read_lib_and_create_excel()) == expected


def test_plain_data_edits_are_live():
    row = [1, 'x', True]
    rows = [row]
    w = Workbook(plain_data=rows)
    before = w.read_lib_and_create_excel()
    row[1] = 'edited'
    assert members(before) != members(w.read_lib_and_create_excel())
    assert w['Sheet1'].data is rows
