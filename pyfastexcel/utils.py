from __future__ import annotations

import logging
import re
import string
import warnings
from typing import Any, Literal

# from dataclasses import dataclass
from pydantic.dataclasses import dataclass

from .style import CustomStyle

warnings.simplefilter('always', DeprecationWarning)


@dataclass
class CommentText:
    text: str
    size: int | None = None
    name: str | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: Literal['single', 'double'] | None = None
    strike: bool | None = None
    vert_align: str | None = None
    color: str | None = None

    def to_dict(self):
        result = {
            k[0].upper() + k[1:]: v
            for k, v in self.__dict__.items()
            if v is not None and k != 'text'
        }
        if result.get('Vert_align') is not None:
            result['VertAlign'] = result['Vert_align']
        result['text'] = self.text
        return result


@dataclass
class Selection:
    sq_ref: str
    active_cell: str
    pane: str

    def to_dict(self):
        return {
            'sq_ref': self.sq_ref,
            'active_cell': self.active_cell,
            'pane': self.pane,
        }


def set_debug_level(level: int):
    logging.basicConfig(level=level)


def set_zip_compression_level(level: int | None) -> None:  # noqa: D213
    """Choose the DEFLATE speed/size trade-off for native workbook exports.

    Levels 1-9 switch the native library to klauspost/compress: 1 is fastest,
    9 is smallest. Level 6 writes the reference 1.5M-cell workload about 3x
    faster than the default for roughly 20% larger files. ``None`` keeps the
    Go standard library compressor, which produces the same archives as
    previous releases.

    The native library reads this setting once, at the first export of the
    process, so call this before the first ``save()``.

    Parameters
    ----------
    level : int | None
        Compression level from 1 to 9, or None for the backward-compatible
        default.

    Raises
    ------
    ValueError
        If level is not None and not an integer from 1 to 9.
    RuntimeError
        If a workbook was already exported in this process, because the
        setting can no longer take effect.

    """
    import os

    from . import driver

    if level is not None and (not isinstance(level, int) or not 1 <= level <= 9):
        raise ValueError(f'Invalid zip compression level ({level!r}). Expected 1-9 or None.')
    if driver.native_export_started():
        raise RuntimeError(
            'set_zip_compression_level must be called before the first workbook '
            'export; the native library has already locked in its compression setting.',
        )
    if level is None:
        os.environ.pop('PYFASTEXCEL_ZIP_LEVEL', None)
    else:
        os.environ['PYFASTEXCEL_ZIP_LEVEL'] = str(level)


def deprecated_warning(msg: str):
    warnings.warn(
        msg,
        DeprecationWarning,
        stacklevel=2,
    )


def set_custom_style(style_name: str, style: CustomStyle) -> None:
    from .manager import StyleManager

    StyleManager.set_custom_style(style_name, style)


def validate_and_register_style(style: CustomStyle, style_manager=None) -> str:
    from .manager import StyleManager

    if not isinstance(style, CustomStyle):
        raise TypeError(
            f'Invalid type ({type(style)}). Style should be a CustomStyle object.',
        )
    if style_manager is not None:
        return style_manager.register_generated_style(style)

    # Preserve the historical standalone helper behavior: without a workbook
    # manager the generated style is a process default.
    return StyleManager.register_generated_default_style(style)


def validate_and_format_value(
    value: Any,
    set_default_style: bool = True,
) -> tuple[Any, Literal['DEFAULT_STYLE']] | Any:
    # Convert non-numeric value to string
    value = f'{value}' if not isinstance(value, (int, float, str)) else value
    # msgpec does not support np.float64, so we should convert
    # it to python float.
    value = float(value) if isinstance(value, float) else value

    return (value, 'DEFAULT_STYLE') if set_default_style else value


def transfer_string_slice_to_slice(string_slice: str) -> slice:
    '''
    Transfer a string slice to a slice object.
    For example, 'A1:B2' will be transfered to slice(1, 2, 1).
    '''
    start, end = string_slice.split(':')
    alpha_start, row_start = _separate_alpha_numeric(start)
    alpha_end, row_end = _separate_alpha_numeric(end)
    return slice(f'{alpha_start}{row_start}', f'{alpha_end}{row_end}')


def _separate_alpha_numeric(input_string: str) -> tuple[str, int]:
    '''
    Separate the alpha and numeric part of a string.
    Return alpha_part at first index and num_part at second index.
    '''
    alpha_part = re.findall(r'[a-zA-Z]+', input_string)
    num_part = re.findall(r'[0-9]+', input_string)
    if len(alpha_part) == 0 or len(num_part) == 0:
        raise ValueError(f'Invalid input string {input_string}.')
    return alpha_part[0], int(num_part[0])


def _is_valid_column(column: str) -> bool:
    """
    Validate the alphabet part of the column.
    """
    column = column.upper()
    index = 0
    for c in column:
        index = index * 26 + (ord(c) - ord('A')) + 1
    return 1 <= index <= 16384


def column_to_index(column: str) -> int:
    """
    Translate the column name to the column index.
    """
    if not isinstance(column, str):
        raise TypeError(f'Invalid type ({type(column)}). Column should be a string.')
    if len(column) > 3:
        raise ValueError(f"Invalid column ({column}). Maximum Column is 'XFD'.")
    if not all(c in string.ascii_uppercase for c in column):
        raise ValueError(f'Invalid column ({column}). Column should be in uppercase.')
    if not _is_valid_column(column):
        raise ValueError(f"Invalid column ({column}). Maximum Column is 'XFD'.")
    column = column.upper()
    index = 0
    for c in column:
        index = index * 26 + (ord(c) - ord('A')) + 1
    return index


def index_to_column(index: int) -> str:
    """
    Translate the index to the column name.
    """
    if not isinstance(index, int):
        raise TypeError(f'Invalid type ({type(index)}). Index should be a string.')
    if index < 1 or index > 16384:
        raise ValueError(f'Invalid index ({index}). Index should less and equal to 16384.')
    name = ''
    while index > 0:
        index, r = divmod(index - 1, 26)
        name = chr(r + ord('A')) + name
    return name


def cell_reference_to_index(index: str) -> tuple[int, int]:
    """
    Return the row and column index of the given Excel cell reference.
    """
    match = re.fullmatch(r'\$?([A-Z]{1,3})\$?([0-9]{1,7})', index)
    if not match:
        raise ValueError('Invalid cell reference.')
    column = column_to_index(match[1])
    row = int(match[2])
    if not 1 <= row <= 1_048_576:
        raise ValueError(f'Invalid row index: {row}')
    return row - 1, column - 1


def _validate_cell_reference(index: str) -> bool:
    alpha, num = _separate_alpha_numeric(index)
    num = int(num)
    if not all(c in string.ascii_uppercase for c in alpha):
        raise ValueError(f'Invalid column ({alpha}). Column should be in uppercase.')
    if not _is_valid_column(alpha):
        raise ValueError(f"Invalid column ({alpha}). Maximum Column is 'XFD'.")
    if num < 1 or num > 16384:
        raise ValueError(f'Invalid index ({num}). Index should less and equal to 16384.')
    return True
