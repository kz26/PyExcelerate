import itertools
import re
import string
from collections import OrderedDict

import six
from . import Font, Fill, Format, DataTypes
from .Style import Style
from six.moves import reduce
from typing import TYPE_CHECKING, Any, Callable, Iterator, Optional, Tuple, Union, cast

if TYPE_CHECKING:
    from .Worksheet import Worksheet

# A position is a (row, column) tuple; a whole row/column uses float("inf") for the open end
Coordinate = Tuple[Any, Any]

#
# Kevin and Kevin's fair warning: this class has been insanely optimized for speed. It is intended
# to be immutable. Please don't modify attributes after instantiation. :)
#

# generate the list of columns name from "A" to "ZZZ" => mapping such that COORD2COLUMN[1] => "A"
COORD2COLUMN = (
    # remove duplicates in collection by taking list(dict.fromkeys( collection ))
    list(
        OrderedDict.fromkeys(
            # joined the items together so that ["","","A"] => "A", ["","R","Z"] => "RZ", ...
            map(
                "".join,
                # build iterator with all combination of 3 items in the list ["", "A", "B", ..., "Z"]
                itertools.product([""] + list(string.ascii_uppercase), repeat=3),
            )
        )
    )
)
# reverse the previous mapping COORD2COLUMN to go from "A" to 1
COLUMN2COORD = {col: i for i, col in enumerate(COORD2COLUMN)}
# regexp that splits an excel reference (e.g. "B23") into row/col
RE_COLUMN_ROW = re.compile(r"([A-Z]+)(\d*)")


class Range(object):
    __slots__ = (
        "_start",
        "_end",
        "worksheet",
        "is_cell",
        "is_row",
        "is_column",
        "x",
        "y",
        "height",
        "width",
    )

    def __init__(
        self,
        start: Union[str, Coordinate],
        end: Union[str, Coordinate],
        worksheet: "Worksheet",
        validate: bool = True,
    ) -> None:
        self._start = cast(
            Coordinate,
            Range.string_to_coordinate(start)
            if validate and isinstance(start, six.string_types)
            else start,
        )
        self._end = cast(
            Coordinate,
            Range.string_to_coordinate(end)
            if validate and isinstance(end, six.string_types)
            else end,
        )
        # Following http://office.microsoft.com/en-ca/excel-help/excel-specifications-and-limits-HA103980614.aspx
        if (
            not (1 <= self._start[0] <= 1048576) and self._start[0] != float("inf")
        ) or (not (1 <= self._end[0] <= 1048576) and self._end[0] != float("inf")):
            raise IndexError("Row index out of bounds")
        if (not (1 <= self._start[1] <= 16384) and self._start[1] != float("inf")) or (
            not (1 <= self._end[1] <= 16384) and self._end[1] != float("inf")
        ):
            raise IndexError("Column index out of bounds")
        self.worksheet = worksheet
        self.is_cell = self._start == self._end

        self.is_row = (
            self._end[1] == float("inf")
            and self._start[0] == self._end[0]
            and self._start[1] == 1
        )
        self.is_column = (
            self._end[0] == float("inf")
            and self._start[1] == self._end[1]
            and self._start[0] == 1
        )

        # None unless the range is a single row/column/cell
        self.x: Any = self._start[0] if self.is_row or self.is_cell else None
        self.y: Any = self._start[1] if self.is_column or self.is_cell else None
        self.height = self._end[0] - self._start[0] + 1
        self.width = self._end[1] - self._start[1] + 1
        if self.is_cell:
            worksheet._columns = max(worksheet._columns, self.y)

    @property
    def coordinate(self) -> Coordinate:
        if self.is_cell:
            return self._start
        else:
            raise Exception("Non-singleton range selected")

    @property
    def style(self) -> Any:
        if self.is_row:
            return self.__get_attr(
                self.worksheet.get_cell_style,
                Range.AttributeInterceptor(self.worksheet.get_row_style(self.x), ""),
            )
        return self.__get_attr(
            self.worksheet.get_cell_style, Range.AttributeInterceptor(self, "style")
        )

    @style.setter
    def style(self, data: Any) -> None:
        self.__set_attr(self.worksheet.set_cell_style, data)

    @property
    def value(self) -> Any:
        return self.__get_attr(self.worksheet.get_cell_value)

    @value.setter
    def value(self, data: Any) -> None:
        # A rectangular write can shrink to one cell. Pass the element to
        # the normal cell writer so it keeps its type, not the block's repr.
        if self.is_cell:
            if (
                isinstance(data, (list, tuple))
                and len(data) == 1
                and isinstance(data[0], (list, tuple))
                and len(data[0]) == 1
            ):
                data = data[0][0]
            elif (
                DataTypes.HAS_NUMPY
                and isinstance(data, DataTypes.np.ndarray)
                and data.shape == (1, 1)
            ):
                data = data[0, 0]
        self.__set_attr(self.worksheet.set_cell_value, data)

    # this class permits doing things like range().style.font.bold = True
    class AttributeInterceptor(object):
        def __init__(self, parent: Any, attribute: str = "") -> None:
            self.__dict__["_parent"] = parent
            self.__dict__["_attribute"] = attribute

        def __getattr__(self, name: str) -> Any:
            if self._attribute == "":
                return Range.AttributeInterceptor(self._parent, name)
            return Range.AttributeInterceptor(
                self._parent, "%s.%s" % (self._attribute, name)
            )

        def __setattr__(self, name: str, value: Any) -> None:
            if isinstance(self._parent, Style):
                setattr(
                    reduce(getattr, self._attribute.split("."), self._parent),
                    name,
                    value,
                )
            else:
                for cell in self._parent:
                    setattr(
                        reduce(getattr, self._attribute.split("."), cell), name, value
                    )

    # note that these are not the python __getattr__/__setattr__
    def __get_attr(self, method: Callable[..., Any], default: Any = None) -> Any:
        if self.is_cell:
            for merge in self.worksheet.merges:
                if self in merge:
                    return method(merge._start[0], merge._start[1])
            return method(self.x, self.y)
        elif default:
            return default
        else:
            raise Exception("Non-singleton range selected")

    def __set_attr(self, method: Callable[..., Any], data: Any) -> None:
        if self.is_cell:
            for merge in self.worksheet.merges:
                if self in merge:
                    method(merge._start[0], merge._start[1], data)
                    return
            method(self.x, self.y, data)
        elif self.is_row and isinstance(data, Style):
            # Applying a row style
            self.worksheet.set_row_style(self.x, data)
        elif DataTypes.DataTypes.get_type(data) != DataTypes.DataTypes.ERROR:
            # Attempt to apply in batch
            for cell in self:
                cell.__set_attr(method, data)
        else:
            if len(data) <= self.height:
                for row in data:
                    if len(row) > self.width:
                        raise Exception(
                            "Row too large for range, row has %s columns, but range only has %s"
                            % (len(row), self.width)
                        )
                for x, row in enumerate(data):
                    for y, value in enumerate(row):
                        method(x + self._start[0], y + self._start[1], value)
            else:
                raise Exception(
                    "Too many rows for range, data has %s rows, but range only has %s"
                    % (len(data), self.height)
                )

    def intersection(self, range: "Range") -> Optional["Range"]:
        """
		Calculates the intersection with another range object
		"""
        if self.worksheet != range.worksheet:
            # Different worksheet
            return None
        start = (
            max(self._start[0], range._start[0]),
            max(self._start[1], range._start[1]),
        )
        end = (min(self._end[0], range._end[0]), min(self._end[1], range._end[1]))
        if end[0] < start[0] or end[1] < start[1]:
            return None
        return Range(start, end, self.worksheet, validate=False)

    __and__ = intersection

    def intersects(self, range: "Range") -> bool:
        return self.intersection(range) is not None

    def merge(self) -> None:
        self.worksheet.add_merge(self)

    def __iter__(self) -> Iterator["Range"]:
        if self.is_row or self.is_column:
            raise Exception("Can't iterate over an infinite row/column")
        for x in range(self._start[0], self._end[0] + 1):
            for y in range(self._start[1], self._end[1] + 1):
                yield Range((x, y), (x, y), self.worksheet, validate=False)

    def __contains__(self, item: "Range") -> bool:
        return self.intersection(item) == item

    def __hash__(self) -> int:
        return hash((self._start, self._end))

    def __str__(self) -> str:
        return (
            Range.coordinate_to_string(self._start)
            + ":"
            + Range.coordinate_to_string(self._end)
        )

    def __len__(self) -> int:
        if self._start[0] == self._end[0]:
            return self.width
        else:
            return self.height

    def __eq__(self, other: object) -> bool:
        if other is None:
            return False
        other = cast(Range, other)
        return self._start == other._start and self._end == other._end

    def __ne__(self, other: object) -> bool:
        return not (self == other)

    def __getitem__(self, key: Union[int, str]) -> "Range":
        if self.is_row:
            # return the key'th column
            if isinstance(key, six.string_types):
                key = Range.string_to_coordinate(key)
            return Range((self.x, key), (self.x, key), self.worksheet, validate=False)
        elif self.is_column:
            # return the key'th row
            return Range((key, self.y), (key, self.y), self.worksheet, validate=False)
        else:
            raise Exception("Selection not valid")

    def __setitem__(self, key: int, value: Any) -> None:
        if self.is_row:
            self.worksheet.set_cell_value(self.x, key, value)
        else:
            raise Exception("Couldn't set that")

    @staticmethod
    def string_to_coordinate(s: str) -> Any:
        # Convert a base-26 name to a coordinate (or integer if column)
        col, num = cast("re.Match[str]", RE_COLUMN_ROW.match(s)).groups()
        if num:
            return (int(num), COLUMN2COORD[col])
        else:
            return COLUMN2COORD[col]

    @staticmethod
    def coordinate_to_string(coord: Coordinate) -> str:
        # Convert a coordinate to a base-26 name
        row, col = coord
        try:
            return "%s%s" % (COORD2COLUMN[col], row)
        except (IndexError, TypeError):
            return "%s%s" % (COORD2COLUMN[256], row)
