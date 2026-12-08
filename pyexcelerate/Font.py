from xml.sax.saxutils import escape

import six
from . import Utility
from . import Color
from typing import TYPE_CHECKING, Any, Callable, Optional, Tuple, cast

if TYPE_CHECKING:
    from .Color import Color as ColorType


class Font(object):
    __slots__ = (
        "bold",
        "italic",
        "underline",
        "strikethrough",
        "family",
        "size",
        "_color",
        "id",
    )

    def __init__(
        self,
        bold: bool = False,
        italic: bool = False,
        underline: bool = False,
        strikethrough: bool = False,
        family: str = "Calibri",
        size: float = 11,
        color: Optional["ColorType"] = None,
    ) -> None:
        self.bold = bold
        self.italic = italic
        self.underline = underline
        self.strikethrough = strikethrough
        self.family = family
        self.size = size
        self._color = color

    def get_xml_string(self) -> str:
        tokens = [
            '<sz val="%g"/><name val="%s"/>'
            % (self.size, escape(self.family, {'"': "&quot;"}))
        ]
        # sure, we could do this with an enum, but this is faster :D
        if self.bold:
            tokens.append("<b/>")
        if self.italic:
            tokens.append("<i/>")
        if self.underline:
            tokens.append("<u/>")
        if self.strikethrough:
            tokens.append("<strike/>")
        if self._color:
            tokens.append('<color rgb="%s"/>' % self._color.hex)
        return "<font>%s</font>" % "".join(tokens)

    @property
    def color(self) -> "ColorType":
        return Utility.lazy_get(self, "_color", Color.Color())

    @color.setter
    def color(self, value: Optional["ColorType"]) -> None:
        Utility.lazy_set(self, "_color", None, value)

    @property
    def is_default(self) -> bool:
        return self._to_tuple() == Font()._to_tuple()

    def __or__(self, other: "Font") -> "Font":
        return self._binary_operation(other, Utility.nonboolean_or)

    def __and__(self, other: "Font") -> "Font":
        return self._binary_operation(other, Utility.nonboolean_and)

    def __xor__(self, other: "Font") -> "Font":
        return self._binary_operation(other, Utility.nonboolean_xor)

    def _binary_operation(
        self, other: "Font", operation: Callable[..., Any]
    ) -> "Font":
        return Font(
            bold=operation(self.bold, other.bold),
            italic=operation(self.italic, other.italic),
            underline=operation(self.underline, other.underline),
            strikethrough=operation(self.strikethrough, other.strikethrough),
            family=operation(self.family, other.family, "Calibri"),
            size=operation(self.size, other.size, 11),
            color=operation(self._color, other._color, None),
        )

    def __eq__(self, other: object) -> bool:
        if other is None:
            return self.is_default
        other = cast(Font, other)
        if Utility.YOLO:
            return (self.family, self.size, self._color) == (
                other.family,
                other.size,
                other._color,
            )
        else:
            return self._to_tuple() == other._to_tuple()

    def __hash__(self) -> int:
        return hash((self.bold, self.italic, self.underline, self.strikethrough))

    def _to_tuple(self) -> Tuple[Any, ...]:
        return (
            self.bold,
            self.italic,
            self.underline,
            self.strikethrough,
            self.family,
            self.size,
            self._color,
        )

    def __str__(self) -> str:
        tokens = ["%s, %gpt" % (self.family, self.size)]
        # sure, we could do this with an enum, but this is faster :D
        if self.bold:
            tokens.append("b")
        if self.italic:
            tokens.append("i")
        if self.underline:
            tokens.append("u")
        if self.strikethrough:
            tokens.append("s")
        return "Font: %s" % " ".join(tokens)

    def __repr__(self) -> str:
        return "<%s>" % self.__str__()
