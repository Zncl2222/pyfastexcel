from __future__ import annotations

import math
import os
import struct
from itertools import repeat
from typing import Any

import msgspec

WIRE_MAGIC = b'PFX2'
WIRE_VERSION = 2
WIRE_ENV_VAR = 'PYFASTEXCEL_WIRE'
MAX_WIRE_METADATA_BYTES = 64 << 20
_MSGPACK_MIN_INT = -(1 << 63)
_MSGPACK_MAX_INT = (1 << 64) - 1


_PLAIN_TYPES = {int, str, bool, type(None)}


class _CompactRows:
    """Keep immutable row snapshots and share style names until public access."""

    def __init__(self) -> None:
        self.rows: list[tuple[tuple | range, str | tuple, bool]] = []
        self.needs_check: set[int] = set()

    def __len__(self) -> int:
        return len(self.rows)

    def stage(self, values, styles) -> bool:
        # Never consume a one-shot iterator while probing the fast path.
        if type(values) not in (tuple, list, range) or type(styles) not in (str, tuple):
            return False
        if isinstance(styles, tuple) and len(values) != len(styles):
            return False
        # A range is already an immutable snapshot. Materializing it here
        # would create a Python int object for every cell.
        if isinstance(values, range):
            snapshot = values
        else:
            snapshot = tuple(values)
            for value in snapshot:
                kind = type(value)
                if kind is int or kind is str or kind is bool:
                    continue
                if kind is not float or not math.isfinite(value):
                    return False
        # msgspec enforces the PFX2 integer bounds at encode time.
        self.rows.append((snapshot, styles, False))
        return True

    def expand(self) -> list:
        result = []
        for values, styles, mutable in self.rows:
            names = repeat(styles) if isinstance(styles, str) else styles
            pairs = zip(values, names)
            result.append(list(pairs) if mutable else tuple(pairs))
        return result


def _expanded(export_data):
    """Provide the original wire representation without mutating the worksheet."""
    content = export_data.get('content', {})
    updates = {}
    for name, sheet in content.items():
        rows = sheet.get('Data')
        if isinstance(rows, _CompactRows):
            updates[name] = dict(sheet, Data=rows.expand())
    if not updates:
        return export_data
    return dict(export_data, content={**content, **updates})


# D203 conflicts with Ruff's formatter, which removes this blank line.
class _UseLegacyJSON(Exception):  # noqa: D203
    """Signal that a cell needs the legacy JSON value semantics."""


class _RowNeedsCare(Exception):  # noqa: D203
    """Signal that a row cannot take the fast encode path."""


def use_json_wire() -> bool:
    """Return whether the human-readable legacy wire was explicitly requested."""
    return os.getenv(WIRE_ENV_VAR, '').strip().lower() in {'json', 'v1-json'}


def encode_json_payload(export_data: dict[str, Any]) -> bytes:
    """Encode the complete legacy payload."""
    return msgspec.json.encode(_expanded(export_data))


def _normalize_scalar(value: Any) -> Any:
    """Normalize the scalar subset shared exactly by JSON and PFX2."""
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if isinstance(value, int):
        if _MSGPACK_MIN_INT <= value <= _MSGPACK_MAX_INT:
            return value
        raise _UseLegacyJSON
    if value is None or isinstance(value, (bool, float, str)):
        return value

    # msgspec JSON has established public behavior for values such as bytes
    # (base64), dates and container objects. Fall back as one complete payload
    # instead of maintaining a second, subtly different conversion table.
    raise _UseLegacyJSON


def _encode_no_style_row(row: Any) -> Any:
    """Copy only rows that contain a non-finite float."""
    for index, value in enumerate(row):
        normalized = _normalize_scalar(value)
        if normalized is value:
            continue
        encoded_row = list(row)
        encoded_row[index] = normalized
        for tail_index in range(index + 1, len(encoded_row)):
            encoded_row[tail_index] = _normalize_scalar(encoded_row[tail_index])
        return encoded_row
    return row


def _fast_no_style_row(row: Any) -> Any:  # noqa: D213
    """Pass through a row of plain scalars without per-value function calls.

    Raises _RowNeedsCare for anything the tight type dispatch does not cover,
    so ``_encode_no_style_row`` keeps the exact legacy semantics for rare rows.
    """
    if type(row) in (list, tuple):
        try:
            if set(map(type, row)) <= _PLAIN_TYPES:
                return row
        except TypeError:
            # Custom metaclasses need not be hashable.
            pass
    isfinite = math.isfinite
    for value in row:
        value_type = type(value)
        if value_type is int:
            if _MSGPACK_MIN_INT <= value <= _MSGPACK_MAX_INT:
                continue
            raise _UseLegacyJSON
        if value_type is str or value is None or value_type is bool:
            continue
        if value_type is float:
            if isfinite(value):
                continue
            raise _RowNeedsCare
        raise _RowNeedsCare
    return row


def _fast_styled_row(row: Any, style_ids: dict[str, int]) -> list[Any]:  # noqa: D213
    """Encode the common case of a row of well-formed ``(value, style)`` cells.

    Exact-type dispatch keeps this loop cheap; any irregular cell shape,
    subclassed value, unknown style, or out-of-range integer raises so the
    caller can retry with ``_encode_styled_row`` and preserve its exact error
    and fallback behavior.
    """
    encoded_row = []
    append = encoded_row.append
    isfinite = math.isfinite
    for cell in row:
        cell_type = type(cell)
        if cell_type is not tuple and cell_type is not list:
            raise _RowNeedsCare
        value, style_name = cell
        value_type = type(value)
        if value_type is int:
            if not (_MSGPACK_MIN_INT <= value <= _MSGPACK_MAX_INT):
                raise _UseLegacyJSON
        elif value_type is float:
            if not isfinite(value):
                value = None
        elif value_type is not str and value is not None and value_type is not bool:
            raise _RowNeedsCare
        append((value, style_ids[style_name]))
    return encoded_row


def _encode_styled_row(row: Any, style_ids: dict[str, int]) -> list[Any]:
    encoded_row = []
    for cell in row:
        if cell is None:
            encoded_row.append(None)
            continue
        if not isinstance(cell, (list, tuple)):
            raise TypeError('Styled cell data should be a two-element list or tuple.')
        if len(cell) == 0:
            encoded_row.append(())
            continue
        if len(cell) != 2:
            raise ValueError('Styled cell data should contain exactly value and style.')

        style_name = cell[1]
        try:
            style_id = style_ids[style_name]
        except (KeyError, TypeError) as exc:
            raise ValueError(f'Style {style_name!r} is not registered in this workbook.') from exc
        encoded_row.append((_normalize_scalar(cell[0]), style_id))
    return encoded_row


def _encode_compact(rows, style_ids, encode_into, stream):
    """Resolve a shared immutable style plan once, at export time."""
    previous = object()
    ids = ()
    for index, (values, names, _) in enumerate(rows.rows):
        if names is not previous:
            try:
                if isinstance(names, str):
                    ids = style_ids[names]
                else:
                    ids = tuple(style_ids[name] for name in names)
            except (TypeError, KeyError):
                # Keep public errors and JSON decisions in the original encoder.
                seq = repeat(names) if isinstance(names, str) else names
                encoded = _encode_styled_row(zip(values, seq), style_ids)
                encode_into(encoded, stream, -1)
                continue
            previous = names
        if index in rows.needs_check:
            try:
                values = _fast_no_style_row(values)
            except _RowNeedsCare:
                values = _encode_no_style_row(values)
        columns = repeat(ids) if isinstance(ids, int) else ids
        try:
            encode_into(tuple(zip(values, columns)), stream, -1)
        except OverflowError as exc:
            raise _UseLegacyJSON from exc


def encode_v2_payload(export_data: dict[str, Any]) -> bytes:  # noqa: D213
    """Encode the version-2 metadata + row-stream framing.

    Layout::

        PFX2 | uint64(metadata length, big endian) | metadata JSON | msgpack rows...

    Each row is one complete msgpack object. ``row_counts`` and ``sheet_order``
    make additional per-row framing unnecessary.
    """
    sheet_order = list(export_data['sheet_order'])
    style_names = list(export_data['style'])
    style_ids = {name: index for index, name in enumerate(style_names)}

    metadata = dict(export_data)
    metadata_content: dict[str, Any] = {}
    row_counts: list[int] = []

    for sheet_name in sheet_order:
        sheet = export_data['content'][sheet_name]
        sheet_metadata = dict(sheet)
        rows = sheet.get('Data', [])
        sheet_metadata['Data'] = []
        metadata_content[sheet_name] = sheet_metadata
        row_counts.append(len(rows))

    # Rows are encoded before the metadata so each sheet's byte offset into
    # the row stream can ride along; Go uses the offsets to decode and write
    # multiple sheets concurrently.
    row_stream = bytearray()
    sheet_offsets: list[int] = []
    encoder = msgspec.msgpack.Encoder()
    encode_into = encoder.encode_into
    for sheet_name in sheet_order:
        sheet_offsets.append(len(row_stream))
        sheet = export_data['content'][sheet_name]
        no_style = bool(sheet.get('NoStyle', False))
        rows = sheet.get('Data', [])
        if isinstance(rows, _CompactRows):
            if not no_style:
                _encode_compact(rows, style_ids, encode_into, row_stream)
                continue
            rows = rows.expand()
        for row in rows:
            # The tight loops cover well-formed scalar rows; anything unusual
            # retries through the careful encoders, which own the exact error
            # messages and the legacy-JSON fallback semantics.
            if no_style:
                try:
                    encoded_row = _fast_no_style_row(row)
                except _RowNeedsCare:
                    encoded_row = _encode_no_style_row(row)
            else:
                try:
                    encoded_row = _fast_styled_row(row, style_ids)
                except (_RowNeedsCare, TypeError, ValueError, KeyError):
                    encoded_row = _encode_styled_row(row, style_ids)
            try:
                encode_into(encoded_row, row_stream, -1)
            except OverflowError as exc:
                raise _UseLegacyJSON from exc

    metadata['content'] = metadata_content
    metadata['_pyfastexcel_wire'] = {
        'version': WIRE_VERSION,
        'style_names': style_names,
        'row_counts': row_counts,
        'sheet_offsets': sheet_offsets,
    }
    metadata_bytes = msgspec.json.encode(metadata)
    if len(metadata_bytes) > MAX_WIRE_METADATA_BYTES:
        raise _UseLegacyJSON

    return b''.join(
        (WIRE_MAGIC, struct.pack('>Q', len(metadata_bytes)), metadata_bytes, row_stream)
    )


def encode_payload(export_data: dict[str, Any], *, force_json: bool = False) -> bytes:
    """Encode an export payload, honoring the JSON debugging escape hatch."""
    if force_json or use_json_wire():
        return encode_json_payload(export_data)
    try:
        return encode_v2_payload(export_data)
    except _UseLegacyJSON:
        return encode_json_payload(export_data)
