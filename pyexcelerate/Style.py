from . import Borders
from .Font import Font
from .Fill import Fill
from .Format import Format
from .Alignment import Alignment
from . import Utility
import six
from typing import Any, Callable, List, Optional, Tuple, cast


class Style(object):
    __slots__ = ("_font", "_fill", "_format", "_alignment", "_borders", "_size", "_data_type", "_quote_prefix", "id")

    def __init__(
        self,
        font: Optional[Font] = None,
        fill: Optional[Fill] = None,
        format: Optional[Format] = None,
        alignment: Optional[Alignment] = None,
        borders: Optional[Borders.Borders] = None,
        size: Optional[float] = None,
        data_type: Optional[int] = None,
        quote_prefix: Optional[bool] = None,
    ) -> None:
        self._font = font  # type: Optional[Font]
        self._fill = fill  # type: Optional[Fill]
        self._format = format  # type: Optional[Format]
        self._alignment = alignment  # type: Optional[Alignment]
        self._borders = borders  # type: Optional[Borders.Borders]
        self._size = size  # type: Optional[float]
        self._data_type = data_type  # type: Optional[int]
        self._quote_prefix = quote_prefix  # type: Optional[bool]

    @property
    def data_type(self) -> Optional[int]:
        return self._data_type
    
    @data_type.setter
    def data_type(self, value: Optional[int]) -> None:
        Utility.lazy_set(self, "_data_type", None, value)
    
    @property
    def quote_prefix(self) -> Optional[bool]:
        return self._quote_prefix
    
    @quote_prefix.setter
    def quote_prefix(self, value: Optional[bool]) -> None:
        if value not in (True, False):
            raise TypeError(
                "Invalid quote prefix value. Expects either True or False."
            )
        Utility.lazy_set(self, "_quote_prefix", None, value)
    
    @property
    def size(self) -> Optional[float]:
        return self._size
    
    @size.setter
    def size(self, value: Optional[float]) -> None:
        Utility.lazy_set(self, "_size", None, value)

    @property
    def is_default(self) -> bool:
        return not (
            self._font
            or self._fill
            or self._format
            or self._alignment
            or self._borders
            or self._size is not None
            or self._data_type is not None
            or self._quote_prefix is not None
        )

    @property
    def borders(self) -> Borders.Borders:
        return Utility.lazy_get(self, "_borders", Borders.Borders())

    @borders.setter
    def borders(self, value: Optional[Borders.Borders]) -> None:
        Utility.lazy_set(self, "_borders", None, value)

    @property
    def alignment(self) -> Alignment:
        return Utility.lazy_get(self, "_alignment", Alignment())

    @alignment.setter
    def alignment(self, value: Optional[Alignment]) -> None:
        Utility.lazy_set(self, "_alignment", None, value)

    @property
    def format(self) -> Format:
        # don't use default because default should be const
        return Utility.lazy_get(self, "_format", Format())

    @format.setter
    def format(self, value: Optional[Format]) -> None:
        Utility.lazy_set(self, "_format", None, value)

    @property
    def font(self) -> Font:
        return Utility.lazy_get(self, "_font", Font())

    @font.setter
    def font(self, value: Optional[Font]) -> None:
        Utility.lazy_set(self, "_font", None, value)

    @property
    def fill(self) -> Fill:
        return Utility.lazy_get(self, "_fill", Fill())

    @fill.setter
    def fill(self, value: Optional[Fill]) -> None:
        Utility.lazy_set(self, "_fill", None, value)

    def get_xml_string(self) -> str:
        # Precondition: Workbook._align_styles has been run.
        # Be careful when using this function as id's may be inaccurate if precondition not met.
        # Reading style.font, for example, creates a default font. Default attributes have no id.
        tag = []  # type: List[str]
        if not self._format is None:
            tag.append('numFmtId="%d"' % self._format.id)
        if not (self._font is None or self._font.is_default):
            tag.append('applyFont="1" fontId="%d"' % (self._font.id))  # type: ignore[attr-defined]
        if not (self._fill is None or self._fill.is_default):
            tag.append('applyFill="1" fillId="%d"' % (self._fill.id + 1))  # type: ignore[attr-defined]
        if not (self._borders is None or self._borders.is_default):
            tag.append('applyBorder="1" borderId="%d"' % (self._borders.id))  # type: ignore[attr-defined]
        if not self._quote_prefix is None:
            tag.append('quotePrefix="%d"' % (1 if self._quote_prefix else 0))
        if self._alignment is None:
            return '<xf xfId="0" %s/>' % (" ".join(tag))
        else:
            return '<xf xfId="0"  %s applyAlignment="1">%s</xf>' % (
                " ".join(tag),
                self._alignment.get_xml_string(),
            )

    def __hash__(self) -> int:
        return hash((self._font, self._fill, self._format, self._alignment, 
                     self._borders, self._size, self._data_type, self._quote_prefix))

    def __eq__(self, other: object) -> bool:
        if other is None:
            return self.is_default
        return self._to_tuple() == cast("Style", other)._to_tuple()

    def __or__(self, other: "Style") -> "Style":
        return self._binary_operation(other, Utility.nonboolean_or)

    def __and__(self, other: "Style") -> "Style":
        return self._binary_operation(other, Utility.nonboolean_and)

    def __xor__(self, other: "Style") -> "Style":
        return self._binary_operation(other, Utility.nonboolean_xor)

    def _binary_operation(
        self, other: "Style", operation: Callable[..., Any]
    ) -> "Style":
        return Style(
            font=operation(self.font, other.font),
            fill=operation(self.fill, other.fill),
            format=operation(self.format, other.format),
            alignment=operation(self.alignment, other.alignment),
            borders=operation(self.borders, other.borders),
            size=operation(self.size, other.size, None),
            data_type=operation(self.data_type, other.data_type, None),
            quote_prefix=operation(self.quote_prefix, other.quote_prefix, None),
        )

    def _to_tuple(self) -> Tuple[Any, ...]:
        return (
            self._font,
            self._fill,
            self._format,
            self._alignment,
            self._borders,
            self._size,
            self._data_type,
            self._quote_prefix,
        )

    def __str__(self) -> str:
        return "%s %s %s %s" % (self.font, self.fill, self.format, self.alignment)

    def __repr__(self) -> str:
        return "<%s>" % self.__str__()
