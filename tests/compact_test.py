"""Behavior of compact Python row storage, fallback and list ownership."""

from __future__ import annotations

import io
import zipfile

import msgspec
import pytest

from pyfastexcel import CustomStyle, StreamWriter, Workbook, wire

DEFAULT = 'DEFAULT_STYLE'


class Report(StreamWriter):
    bold = CustomStyle(font_bold=True)
    red = CustomStyle(font_color='FE0000')


def assert_matches_python(wb, monkeypatch, *, success=True):
    monkeypatch.delenv(wire.WIRE_ENV_VAR, raising=False)
    loaded = wb._collect_export(compact=True)
    actual = wire.encode_payload(loaded)
    assert actual.startswith(b'PFX2') == success
    assert actual == wire.encode_payload(wb._build_export_data())
    return actual


def test_complete_public_file_and_bytes(tmp_path, monkeypatch):
    w = Report()
    w.append_rows((range(i, i + 3) for i in range(5)), style=['bold', 'red', DEFAULT])
    w.append_row(['台中', True, '=A1+42'])
    w.create_sheet('第二頁', plain_data=[['abc', False, 0, None]])
    w.create_sheet('empty')
    target = tmp_path / '範例.xlsx'
    seen = []
    original = wire._encode_compact

    def spy(rows, *args):
        seen.append(len(rows))
        return original(rows, *args)

    monkeypatch.delenv(wire.WIRE_ENV_VAR, raising=False)
    monkeypatch.setattr(wire, '_encode_compact', spy)
    w.save(str(target))
    assert not hasattr(w, 'decoded_bytes')
    output = io.BytesIO()
    w.save(output)
    assert seen == [6, 6]
    with zipfile.ZipFile(target) as z1, zipfile.ZipFile(output) as z2:
        assert z1.testzip() is None and z2.testzip() is None
        assert set(z1.namelist()) == set(z2.namelist())
        for name in z1.namelist():
            assert z1.read(name) == z2.read(name)
        assert b'<f>A1+42</f>' in z1.read('xl/worksheets/sheet1.xml')
    assert w._dict_wb['Sheet1']['Data'] is w['Sheet1'].data


def test_compact_boundaries_and_multiple_style_plans(monkeypatch):
    w = Report()
    numbers = [
        -(1 << 63),
        -(1 << 31) - 1,
        -(1 << 31),
        -32769,
        -32768,
        -129,
        -128,
        -33,
        -32,
        -1,
        0,
        127,
        128,
        255,
        256,
        65535,
        65536,
        2**32 - 1,
        2**32,
        2**63 - 1,
        2**63,
        2**64 - 1,
        1.75,
        -0.0,
        True,
        False,
        float('nan'),
        float('inf'),
        float('-inf'),
    ]
    w.append_rows([numbers, numbers[::-1]], style=['red', 'bold'] * 14 + [DEFAULT])
    w.append_row(['x' * n for n in (0, 31, 32, 255, 256, 65535, 65536)])
    w.append_rows([['中文🍍', '=1+2'], ['<x&y>', 'abc']], style=['bold', 'red'])
    w.row_append_list([None, b'x', 1.5], create_row=True)
    w.append_row([], style=[])
    w.create_row()
    w.append_row(range(15), style='bold')
    w.append_row(range(16), style='red')
    w.create_sheet('Plain', plain_data=[[None, float('nan'), 2**63, '臺灣']])
    w.create_sheet('Third')
    w.row_append(1, 'bold')
    w.create_row()
    w.create_sheet('Last')
    assert assert_matches_python(w, monkeypatch).startswith(b'PFX2')


def test_snapshot_and_list_identity():
    w = Report()
    vals, styles = [1, 2], ['red', 'bold']
    w.append_rows([vals], style=styles)
    vals[0], styles[0] = 10, 'bold'
    w.append_row(vals, style=styles)
    w.row_append('value', 'bold')
    w.create_row()
    w.create_row()
    ref = w.ws.sheet['Data']
    assert ref is w.ws.data
    assert ref == [
        ((1, 'red'), (2, 'bold')),
        ((10, 'bold'), (2, 'bold')),
        [('value', 'bold')],
        [],
    ]
    assert w.ws[0] is ref[0]
    ref[2][0] = ('edited', 'red')
    w.append_row([4], 'red')
    assert w.ws['A3'] == ('edited', 'red')
    assert w.ws.data is ref and ref[-1] == ((4, 'red'),)


def test_data_escapes_mid_generator():
    w = Report()
    escaped = []

    def rows():
        yield [1]
        escaped.append(w.ws.data)
        w.create_sheet('Elsewhere')
        yield [2]

    w.append_rows(rows(), style=['bold'])
    assert escaped[0] is w['Sheet1'].data
    assert escaped[0] == [((1, 'bold'),), ((2, 'bold'),)]
    assert w.ws.data == []


def test_generator_errors_preserve_partial_progress():
    w = Report()
    events = []

    def values():
        events.append(1)
        yield 11
        yield 12

    with pytest.raises(ValueError, match='Row has 1 values but 2 styles were given'):
        w.append_rows([values(), [1]], style=['red', 'bold'])
    assert events == [1]
    assert w.ws.data == [((11, 'red'), (12, 'bold'))]
    with pytest.raises(ValueError, match='not found'):
        w.append_row([3], style=['unknown'])


def test_single_conversion_and_pending_cells(monkeypatch):
    w = Report()
    calls = []

    class Fancy:
        def __str__(self):
            calls.append(1)
            return 'a'

    w.row_append('pending')
    w.append_rows([[Fancy(), None], (v for v in [0, 1])], style=['red', 'bold'])
    w.row_append_list([False, 2], create_row=False)
    w.create_row()
    assert_matches_python(w, monkeypatch)
    assert calls == [1]
    assert w.ws.data[0] == (('a', 'red'), ('None', 'bold'))
    assert w.ws.data[-1] == [('pending', DEFAULT), (False, DEFAULT), (2, DEFAULT)]


@pytest.mark.parametrize('value', [2**64, -(2**63) - 1, b'abc', {'k': 7}])
def test_whole_book_legacy_fallback(value, monkeypatch):
    w = Report()
    w.append_row(['一般', 2], style=['red', 'bold'])
    w.create_sheet('plain', plain_data=[[value]])
    assert not assert_matches_python(w, monkeypatch, success=False).startswith(b'PFX2')


def test_explicit_json_and_late_style(monkeypatch):
    w = Report()
    w.append_row([1, 2], style='bold')
    w.style.register_style('late', CustomStyle(font_size=23))
    w.append_row(['中文'], style=['late'])
    content = w._collect_export(compact=True)
    monkeypatch.setenv(wire.WIRE_ENV_VAR, 'json')
    result = wire.encode_payload(content)
    assert result == msgspec.json.encode(w._build_export_data())
    assert msgspec.json.decode(result)['content']['Sheet1']['Data'][-1] == [['中文', 'late']]


def test_mutable_rows_and_repeated_exports(tmp_path):
    w = Report()
    w.row_append(2)
    w.create_row()
    w.save(str(tmp_path / 'first.xlsx'))
    w.ws['A1'] = ('changed', 'red')
    w.append_row([8])
    path = tmp_path / 'after.xlsx'
    w.save(str(path))
    with zipfile.ZipFile(path) as z:
        sheet = z.read('xl/worksheets/sheet1.xml')
        assert b'changed' in sheet and b'r="A2"' in sheet
    assert w._dict_wb['Sheet1']['Data'] is w.ws.data


def test_plain_reference_is_preserved(monkeypatch):
    cells = [[1, False]]
    w = Workbook(plain_data=cells)
    cells[0][0] = -32768
    assert w['Sheet1'].data is cells
    assert_matches_python(w, monkeypatch)


@pytest.mark.parametrize('bad', [2**64, -(2**63) - 1])
def test_late_json_after_generator_consumed(bad, monkeypatch):
    w = Report()
    xs = (x for x in [10, 11, bad])
    w.append_rows(([x] for x in xs), style=['red'])
    assert list(xs) == []
    result = assert_matches_python(w, monkeypatch, success=False)
    rows = msgspec.json.decode(result)['content']['Sheet1']['Data']
    assert [r[0][0] for r in rows] == [10, 11, bad]


def test_reused_list_and_row_specific_style(monkeypatch):
    w = Report()

    def rows():
        values = [0, 'v']
        for n in range(10):
            values[0] = n
            yield values

    w.append_rows(rows(), style=['red', 'bold'])
    w.append_row([10, 'v'], style=['bold', 'red'])
    w.append_row([11], style='red')
    assert_matches_python(w, monkeypatch)
    assert [row[0][0] for row in w.ws.data] == list(range(12))


def test_no_native_row_extension():
    import sys

    assert 'pyfastexcel._pfx_rows' not in sys.modules
    assert not hasattr(wire, '_pfx_rows')


def test_legacy_pending_pairs_and_subclasses():
    class Price(float):
        pass

    class Column(str):
        pass

    w = Report()
    w.row_append('discarded')
    pending = [('kept', DEFAULT)]
    w._row_list = pending
    w.row_append(Price(1.25), Column('bold'))
    w.row_append(float('inf'))
    w.row_append(None)
    w.create_row()
    assert w.ws.data[0] is pending
    assert pending == [
        ('kept', DEFAULT),
        (1.25, 'bold'),
        (float('inf'), DEFAULT),
        ('None', DEFAULT),
    ]
    w.append_row(range(2), style=('red', 'bold'))
    assert w.ws.data[1] == ((0, 'red'), (1, 'bold'))
    w.row_append_list([2], Column('red'), create_row=True)
    assert w.ws.data[2] == ((2, 'red'),)


def test_compact_uses_only_styles_referenced_by_cells():
    w = Report()
    w.append_row([], style='bold')
    w.append_row([1], style='red')
    payload = w._collect_export(compact=True)
    del payload['style']['bold']
    assert wire.encode_v2_payload(payload).startswith(b'PFX2')
    del payload['style']['red']
    with pytest.raises(ValueError, match="Style 'red' is not registered"):
        wire.encode_v2_payload(payload)


def test_compact_plain_override_matches_expanded_rows():
    w = Report()
    w.append_row([1], style='red')
    payload = w._collect_export(compact=True)
    sheet = payload['content']['Sheet1']
    sheet['NoStyle'] = True
    expected = w._build_export_data()
    expected['content']['Sheet1']['NoStyle'] = True
    assert wire.encode_payload(payload) == wire.encode_payload(expected)
