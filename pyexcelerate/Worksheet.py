# -*- coding: utf-8 -*-

import collections
import copy
import itertools
import math
import operator
import re
import sys
from datetime import datetime
from xml.sax.saxutils import escape

import six
from typing import (
    TYPE_CHECKING,
    Any,
    Callable,
    Dict,
    ItemsView,
    Iterable,
    Iterator,
    List,
    NamedTuple,
    Optional,
    Tuple,
    Union,
    cast,
)

from . import Range
from .Color import Color
from .DataTypes import DataTypes
from .Format import Format
from .Panes import Panes
from .Style import Style
from .Utility import to_unicode

if TYPE_CHECKING:
    from .Panes import Panes as PanesType
    from .Range import Range as RangeType
    from .Style import Style as StyleType
    from .Workbook import Workbook

# From https://stackoverflow.com/a/22273639/86433
_illegal_unichrs = [
    (0x00, 0x08),
    (0x0B, 0x0C),
    (0x0E, 0x1F),
    (0x7F, 0x84),
    (0x86, 0x9F),
    (0xFDD0, 0xFDDF),
    (0xFFFE, 0xFFFF),
]
if sys.maxunicode >= 0x10000:  # not narrow build
    _illegal_unichrs.extend(
        [
            (0x1FFFE, 0x1FFFF),
            (0x2FFFE, 0x2FFFF),
            (0x3FFFE, 0x3FFFF),
            (0x4FFFE, 0x4FFFF),
            (0x5FFFE, 0x5FFFF),
            (0x6FFFE, 0x6FFFF),
            (0x7FFFE, 0x7FFFF),
            (0x8FFFE, 0x8FFFF),
            (0x9FFFE, 0x9FFFF),
            (0xAFFFE, 0xAFFFF),
            (0xBFFFE, 0xBFFFF),
            (0xCFFFE, 0xCFFFF),
            (0xDFFFE, 0xDFFFF),
            (0xEFFFE, 0xEFFFF),
            (0xFFFFE, 0xFFFFF),
            (0x10FFFE, 0x10FFFF),
        ]
    )
_illegal_ranges = [
    "%s-%s" % (six.unichr(low), six.unichr(high)) for (low, high) in _illegal_unichrs
]
_illegal_xml_chars_RE = re.compile(u"[%s]" % u"".join(_illegal_ranges))


INVALID_NAME_CHARACTERS = frozenset("\\/?*:[]")


class _RowStream(NamedTuple):
    factory: Callable[[], Iterable[Iterable[Any]]]
    start: int
    height: int
    width: int


class Worksheet(object):
    __slots__ = (
        "_columns",
        "_name",
        "_dense_cells",
        "_sparse_cells",
        "_row_stream",
        "_styles",
        "_date_styles",
        "_row_styles",
        "_col_styles",
        "_parent",
        "_merges",
        "_attributes",
        "_panes",
        "_show_grid_lines",
        "_tab_color",
        "hidden",
        "auto_filter",
    )

    def __init__(
        self,
        name: str,
        workbook: "Workbook",
        data: Optional[Iterable[Any]] = None,
        force_name: bool = False,
        hidden: bool = False,
    ) -> None:
        self._columns: int = 0  # cache this for speed
        if len(name) > 31 and not force_name:
            # http://stackoverflow.com/questions/3681868/is-there-a-limit-on-an-excel-worksheets-name-length
            raise Exception(
                "Excel does not permit worksheet names longer than 31 characters. Set force_name=True to disable this restriction."
            )
        if not force_name and any(char in name for char in INVALID_NAME_CHARACTERS):
            # Excel cannot open a workbook with these characters in a sheet name
            raise Exception(
                "Excel does not permit the characters \\ / ? * : [ ] in worksheet names. Set force_name=True to disable this restriction."
            )
        self._name = name
        self._dense_cells: List[List[Any]] = [[]]
        self._row_stream: Optional[_RowStream] = None
        self._sparse_cells: Dict[int, Dict[int, Any]] = collections.defaultdict(dict)
        self._styles: Dict[int, Dict[int, "StyleType"]] = collections.defaultdict(dict)
        self._date_styles: Dict[int, Tuple["StyleType", "StyleType"]] = {}
        self._row_styles: Dict[int, "StyleType"] = {}
        self._col_styles: Dict[int, "StyleType"] = {}
        self._parent = workbook
        self._merges: List["RangeType"] = []  # list of Range objects
        self._attributes: Dict[str, Any] = {}
        self._panes = Panes()
        self._show_grid_lines = True
        self._tab_color: Optional[Color] = None
        self.hidden = hidden
        self.auto_filter = False
        if data is not None:
            # Iterate over the data to ensure we receive a copy of immutables.
            if isinstance(data, list):
                self._dense_cells = [[] for i in range(len(data) + 1)]
            for x, row in enumerate(data, 1):
                if isinstance(row, list) and x < len(self._dense_cells):
                    self._dense_cells[x] = [None] + row[:]
                    self._columns = max(self._columns, len(row))
                else:
                    for y, cell in enumerate(row, 1):
                        self._sparse_cells[x][y] = cell
                        self._columns = max(self._columns, y)

    def __getitem__(self, key: Union[int, slice]) -> "RangeType":
        if isinstance(key, slice):
            if key.step is not None and key.step > 1:
                raise Exception("PyExcelerate doesn't support slicing with steps")
            else:
                return Range.Range(
                    (key.start or 1, 1), (key.stop or float("inf"), float("inf")), self
                )
        else:
            return Range.Range(
                (key, 1), (key, float("inf")), self
            )  # return a row range

    @property
    def panes(self) -> "PanesType":
        return self._panes

    @panes.setter
    def panes(self, panes: Any) -> None:  # validated at runtime
        if not isinstance(panes, Panes):
            raise TypeError("Worksheet.panes must be of type Panes")
        self._panes = panes

    @property
    def col_styles(self) -> ItemsView[int, "StyleType"]:
        return self._col_styles.items()

    @property
    def name(self) -> str:
        return self._name

    @property
    def merges(self) -> List["RangeType"]:
        return self._merges

    def stream_rows(
        self,
        row_factory: Callable[[], Iterable[Iterable[Any]]],
        row_count: int,
        column_count: int,
    ) -> None:
        """Append rows below the editable cells on each save, one row at a time.

        The factory must yield exactly row_count rows of at most column_count
        cells. The worksheet dimension is written before the first row.
        """
        if self._row_stream is not None:
            raise ValueError("This worksheet already has a row stream")
        if not callable(row_factory):
            raise TypeError("Pass a function that returns the rows for each save")
        row_count = operator.index(row_count)
        column_count = operator.index(column_count)
        start = self.num_rows + 1
        if row_count < 0 or start + row_count - 1 > 1048576:
            raise ValueError("Row count outside worksheet limits")
        if not 1 <= column_count <= 16384:
            raise ValueError("Column count outside worksheet limits")
        self._row_stream = _RowStream(row_factory, start, row_count, column_count)
        self._columns = max(self._columns, column_count)

    @property
    def num_rows(self) -> int:
        if self._row_stream:
            return self._row_stream.start - 1 + self._row_stream.height
        return max(
            len(self._dense_cells) - 1,
            max(six.iterkeys(self._sparse_cells)) if len(self._sparse_cells) > 0 else 0,
        )

    @property
    def num_columns(self) -> int:
        return self._columns

    @property
    def show_grid_lines(self) -> bool:
        return self._show_grid_lines

    @show_grid_lines.setter
    def show_grid_lines(self, show_grid_lines: bool) -> None:
        self._show_grid_lines = show_grid_lines

    @property
    def tab_color(self) -> Optional[Color]:
        return self._tab_color

    @tab_color.setter
    def tab_color(self, tab_color: Any) -> None:  # validated at runtime
        if tab_color is not None and not isinstance(tab_color, Color):
            raise TypeError("Worksheet.tab_color must be of type Color or None")
        self._tab_color = tab_color

    def cell(self, name: str) -> "RangeType":
        # convenience method
        return self.range(name, name)

    def range(self, start: str, end: str) -> "RangeType":
        # convenience method
        return Range.Range(start, end, self)

    def add_merge(self, range: "RangeType") -> None:
        for merge in self._merges:
            if range.intersects(merge):
                raise Exception("Invalid merge, intersects existing")
        self._merges.append(range)

    def get_cell_value(self, x: int, y: int) -> Any:
        if self._row_stream and x >= self._row_stream.start:
            raise ValueError("Streamed cells are not stored in the worksheet")
        if x < len(self._dense_cells) and y < len(self._dense_cells[x]):
            return self._dense_cells[x][y]
        # Fallback to sparse cells
        return self._sparse_cells[x].get(y)

    def set_cell_value(self, x: int, y: int, value: Any) -> None:
        if self._row_stream and x >= self._row_stream.start:
            raise ValueError("Streamed rows are read-only")
        if DataTypes.get_type(value) == DataTypes.DATE:
            style = self._styles[x].get(y)
            if style is None:
                self.set_cell_style(x, y, Style(format=Format("yyyy-mm-dd")))
            elif style._format is None:
                # the style may be shared with other cells, so use a copy
                # with the date format, one per style to keep dedup fast
                cached = self._date_styles.get(id(style))
                if cached is None:
                    date_style = copy.copy(style)
                    date_style.format = Format("yyyy-mm-dd")
                    # keep style alive so its id is not reused
                    cached = self._date_styles[id(style)] = (style, date_style)
                self.set_cell_style(x, y, cached[1])
        if x < len(self._dense_cells) and y < len(self._dense_cells[x]):
            self._dense_cells[x][y] = value
        else:
            self._sparse_cells[x][y] = value
        self._columns = max(self._columns, y)

    def get_cell_style(self, x: int, y: int) -> "StyleType":
        if y not in self._styles[x]:
            self.set_cell_style(x, y, Style())
        return self._styles[x][y]

    def set_cell_style(self, x: int, y: int, value: "StyleType") -> None:
        stream = self._row_stream
        if stream and x >= stream.start and (
            x >= stream.start + stream.height or not 1 <= y <= stream.width
        ):
            raise IndexError("Cell outside the row stream")
        self._styles[x][y] = value
        self._parent.add_style(value)
        if (not stream or x < stream.start) and self.get_cell_value(x, y) is None:
            self.set_cell_value(x, y, "")

    def get_row_style(self, row: int) -> "StyleType":
        if row not in self._row_styles:
            self.set_row_style(row, Style())
        return self._row_styles[row]

    def set_row_style(
        self, row: Union[int, Iterable[int]], value: "StyleType"
    ) -> None:
        if hasattr(row, "__iter__"):
            for r in cast(Iterable[int], row):
                self.set_row_style(r, value)
        else:
            self._row_styles[row] = value
            self.workbook.add_style(value)

    def get_col_style(self, col: int) -> "StyleType":
        if col not in self._col_styles:
            self.set_col_style(col, Style())
        return self._col_styles[col]

    def set_col_style(
        self, col: Union[int, Iterable[int]], value: "StyleType"
    ) -> None:
        if hasattr(col, "__iter__"):
            for c in cast(Iterable[int], col):
                self.set_col_style(c, value)
        else:
            self._col_styles[col] = value
            self.workbook.add_style(value)

    @property
    def workbook(self) -> "Workbook":
        return self._parent

    def __get_cell_data(
        self, cell: Any, x: int, y: int, style: Optional["StyleType"]
    ) -> str:
        if cell is None:
            return ""  # no cell data
        # boolean values are treated oddly in dictionaries, manually override

        if style and style.data_type is not None:
            type = style.data_type
        else:
            type = DataTypes.get_type(cell)
            
        if type == DataTypes.NUMBER:
            if math.isnan(cell):
                z = '" t="e"><v>#NUM!</v></c>'
            elif math.isinf(cell):
                z = '" t="e"><v>#DIV/0!</v></c>'
            else:
                z = '"><v>%.15g</v></c>' % (cell)
        elif type == DataTypes.INLINE_STRING or type == DataTypes.ERROR:
            # XML readers normalize literal CR and CRLF to LF. Encode CR
            # after escaping so user text such as "&#13;" stays literal.
            # Also serialize errors to string, we'll try our best...
            z = '" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % escape(
                _illegal_xml_chars_RE.sub(u"\uFFFD", to_unicode(cell if isinstance(cell, six.string_types) else str(cell)))
            ).replace("\r", "&#13;")
        elif type == DataTypes.DATE:
            serial = DataTypes.to_excel_date(cell)
            if math.isnan(serial):  # pandas.NaT is a datetime with a nan serial
                z = '" t="e"><v>#NUM!</v></c>'
            else:
                z = '"><v>%s</v></c>' % (serial)
        elif type == DataTypes.FORMULA:
            z = '"><f>%s</f></c>' % escape(
                # Remove equals sign.
                _illegal_xml_chars_RE.sub(u"\uFFFD", cell[1:])
            ).replace("\r", "&#13;")
        elif type == DataTypes.BOOLEAN:
            z = '" t="b"><v>%d</v></c>' % (cell)

        if style and hasattr(style, "id"):
            return '<c r="%s" s="%d%s' % (
                Range.Range.coordinate_to_string((x, y)),
                style.id,
                z,
            )
        else:
            return '<c r="%s%s' % (Range.Range.coordinate_to_string((x, y)), z)

    def get_col_xml_string(self, col: int) -> str:
        if col not in self._col_styles or self._col_styles[col].is_default:
            return '<col min="%d" max="%d">' % (col, col)
        style = self._col_styles[col]
        if style.size == -1:
            if self._row_stream:
                raise ValueError("Set an explicit column width when streaming rows")
            size = 0

            def get_size(v: Any) -> float:
                if isinstance(v, six.string_types):
                    v = to_unicode(v)
                else:
                    v = six.text_type(v)
                return (len(v) * 7 + 5) / 7

            for row in self._dense_cells[1:]:
                if col < len(row):
                    size = max(get_size(row[col]), size)
            for row in six.itervalues(self._sparse_cells):
                if col in row:
                    size = max(get_size(row[col]), size)
        elif DataTypes.get_type(style.size) == DataTypes.NUMBER:
            size = style.size
        else:
            return '<col min="%d" max="%d" hidden="0" width="9.2" style="%d">' % (
                col,
                col,
                style.id,
            )
        return (
            '<col min="%d" max="%d" hidden="%d" bestFit="%d" customWidth="%d" width="%f" style="%d">'
            % (
                col,
                col,
                1 if style.size == 0 else 0,  # hidden
                1 if style.size == -1 else 0,  # best fit
                1 if style.size is not None else 0,  # customWidth
                size,
                style.id,
            )
        )

    def get_row_xml_string(self, row: int) -> str:
        if row in self._row_styles and not self._row_styles[row].is_default:
            style = self._row_styles[row]
            if style.size == -1:
                if self._row_stream and row >= self._row_stream.start:
                    raise ValueError("Set an explicit height for streamed rows")
                size = 0
                dense_rows = (
                    enumerate(self._dense_cells[row][1:], 1)
                    if row < len(self._dense_cells)
                    else []
                )
                for y, cell in itertools.chain(
                    dense_rows,
                    six.iteritems(self._sparse_cells[row])
                    if row in self._sparse_cells
                    else [],
                ):
                    try:
                        font_size = self._styles[row][y].font.size
                    except:
                        font_size = 11
                    lines = (
                        cell.count("\n") + 1
                        if isinstance(cell, six.string_types)
                        else 1
                    )
                    size = max(font_size * lines * 4 / 3, size)
            else:
                size = style.size if style.size else 15
            return (
                '<row r="%d" s="%d" customFormat="1" hidden="%d" customHeight="%d" ht="%f">'
                % (
                    row,
                    style.id,
                    1 if style.size == 0 else 0,  # hidden
                    1 if style.size is not None else 0,  # customHeight
                    size,
                )
            )
        else:
            return '<row r="%d">' % row

    def _iter_rows(self) -> Iterator[Tuple[int, Iterable[Tuple[int, Any]]]]:
        sparse_rows = sorted(
            filter(
                lambda x: x[0] >= len(self._dense_cells),
                six.iteritems(self._sparse_cells),
            )
        )
        for x, row in itertools.chain(enumerate(self._dense_cells[1:], 1), sparse_rows):
            dense_columns = enumerate(row[1:], 1) if x < len(self._dense_cells) else []
            sparse_columns = sorted(
                six.iteritems(self._sparse_cells[x]) if x in self._sparse_cells else []
            )
            yield x, itertools.chain(dense_columns, sparse_columns)

        stream = self._row_stream
        if not stream:
            return

        count = 0
        for count, values in enumerate(stream.factory(), 1):
            if count > stream.height:
                raise ValueError("Row stream exceeded the declared row count")
            x = stream.start + count - 1
            cells = list(itertools.islice(values, stream.width + 1))
            if len(cells) > stream.width:
                raise ValueError("Row %d exceeds the declared column count" % x)
            # Like set_cell_style, emit an empty cell to carry an explicit style.
            for y in self._styles.get(x, {}):
                if y > len(cells):
                    cells.extend([None] * (y - len(cells)))
                if cells[y - 1] is None:
                    cells[y - 1] = ""
            yield x, enumerate(cells, 1)
        if count < stream.height:
            raise ValueError("Row stream ended before the declared row count")

    def get_xml_data(self) -> Iterator[Tuple[int, List[str]]]:
        for x, columns in self._iter_rows():
            row_data = []
            for y, cell in columns:
                if x in self._styles and y in self._styles[x]:
                    style = self._styles[x][y]
                elif x in self._row_styles:
                    style = self._row_styles[x]
                elif y in self._col_styles:
                    style = self._col_styles[y]
                else:
                    style = None
                row_data.append(self.__get_cell_data(cell, x, y, style))
            yield x, row_data

    def get_dimension_xml_string(self) -> str:
        if self.num_rows == 0 or self.num_columns == 0:
            ref = "A1"
        else:
            ref = Range.Range((1, 1), (self.num_rows, self.num_columns), self)
        return '<dimension ref="{}"/>'.format(ref)

    def get_auto_filter_xml_string(self) -> Optional[str]:
        if self.auto_filter:
            rows, columns = self.num_rows, self.num_columns
            if not rows or not columns:
                return ""
            return '<autoFilter ref="{}"/>'.format(
                Range.Range((1, 1), (rows, columns), self)
            )
