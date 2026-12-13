import six
from . import Utility
from . import Border
from typing import TYPE_CHECKING, Any, Callable, Optional, cast

if TYPE_CHECKING:
    from .Border import Border as BorderType


class Borders(object):
    __slots__ = ("_left", "_right", "_top", "_bottom", "id")

    def __init__(
        self,
        left: Optional["BorderType"] = None,
        right: Optional["BorderType"] = None,
        top: Optional["BorderType"] = None,
        bottom: Optional["BorderType"] = None,
    ) -> None:
        self._left = left
        self._right = right
        self._top = top
        self._bottom = bottom

    @property
    def left(self) -> "BorderType":
        return Utility.lazy_get(self, "_left", Border.Border())

    @left.setter
    def left(self, value: Optional["BorderType"]) -> None:
        Utility.lazy_set(self, "_left", None, value)

    @property
    def right(self) -> "BorderType":
        return Utility.lazy_get(self, "_right", Border.Border())

    @right.setter
    def right(self, value: Optional["BorderType"]) -> None:
        Utility.lazy_set(self, "_right", None, value)

    @property
    def top(self) -> "BorderType":
        return Utility.lazy_get(self, "_top", Border.Border())

    @top.setter
    def top(self, value: Optional["BorderType"]) -> None:
        Utility.lazy_set(self, "_top", None, value)

    @property
    def bottom(self) -> "BorderType":
        return Utility.lazy_get(self, "_bottom", Border.Border())

    @bottom.setter
    def bottom(self, value: Optional["BorderType"]) -> None:
        Utility.lazy_set(self, "_bottom", None, value)

    @property
    def is_default(self) -> bool:
        return not (self._left or self._right or self._top or self._bottom)

    def get_xml_string(self) -> str:
        tokens = ["<border>"]
        if self._left:
            tokens.append(
                '<left style="%s"><color rgb="%s"/></left>'
                % (self._left.style, self._left.color.hex)
            )
        else:
            tokens.append("<left/>")
        if self._right:
            tokens.append(
                '<right style="%s"><color rgb="%s"/></right>'
                % (self._right.style, self._right.color.hex)
            )
        else:
            tokens.append("<right/>")
        if self._top:
            tokens.append(
                '<top style="%s"><color rgb="%s"/></top>'
                % (self._top.style, self._top.color.hex)
            )
        else:
            tokens.append("<top/>")
        if self._bottom:
            tokens.append(
                '<bottom style="%s"><color rgb="%s"/></bottom>'
                % (self._bottom.style, self._bottom.color.hex)
            )
        else:
            tokens.append("<bottom/>")
        tokens.append("</border>")
        return "".join(tokens)

    def __or__(self, other: "Borders") -> "Borders":
        return self._binary_operation(other, Utility.nonboolean_or)

    def __and__(self, other: "Borders") -> "Borders":
        return self._binary_operation(other, Utility.nonboolean_and)

    def __xor__(self, other: "Borders") -> "Borders":
        return self._binary_operation(other, Utility.nonboolean_xor)

    def _binary_operation(
        self, other: "Borders", operation: Callable[..., Any]
    ) -> "Borders":
        return Borders(
            top=operation(self._top, other._top, None),
            left=operation(self._left, other._left, None),
            right=operation(self._right, other._right, None),
            bottom=operation(self._bottom, other._bottom, None),
        )

    def __eq__(self, other: object) -> bool:
        if other is None:
            return self.is_default
        other = cast(Borders, other)
        return (
            self._right == other._right
            and self._bottom == other._bottom
            and self._top == other._top
            and self._left == other._left
        )

    def __hash__(self) -> int:
        # Border.__eq__ skips the border style while styles are aligned,
        # so every side has to be hashed; empty borders equal None
        if self.is_default:
            return hash(None)
        return hash((self._top, self._left, self._bottom, self._right))
