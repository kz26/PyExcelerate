from . import Utility
from . import Color
from typing import TYPE_CHECKING, Optional, cast

if TYPE_CHECKING:
    from .Color import Color as ColorType


class Fill(object):
    __slots__ = ("_background", "id")

    def __init__(self, background: Optional["ColorType"] = None) -> None:
        self._background = background

    @property
    def background(self) -> "ColorType":
        return Utility.lazy_get(self, "_background", Color.Color())

    @background.setter
    def background(self, value: Optional["ColorType"]) -> None:
        Utility.lazy_set(self, "_background", None, value)

    @property
    def is_default(self) -> bool:
        return self == Fill()

    def __eq__(self, other: object) -> bool:
        if other is None:
            return self.is_default
        return self._background == cast(Fill, other)._background

    def __hash__(self) -> int:
        # not self.background, which would set a default background
        return hash(self._background)

    def get_xml_string(self) -> str:
        if not self.background:
            return '<fill><patternFill patternType="none"/></fill>'
        else:
            return (
                '<fill><patternFill patternType="solid"><fgColor rgb="%s"/></patternFill></fill>'
                % self.background.hex
            )

    def __or__(self, other: "Fill") -> "Fill":
        return Fill(
            background=Utility.nonboolean_or(self._background, other._background, None)
        )

    def __and__(self, other: "Fill") -> "Fill":
        return Fill(
            background=Utility.nonboolean_and(self._background, other._background, None)
        )

    def __xor__(self, other: "Fill") -> "Fill":
        return Fill(
            background=Utility.nonboolean_xor(self._background, other._background, None)
        )

    def __str__(self) -> str:
        return "Fill: #%s" % self.background.hex

    def __repr__(self) -> str:
        return "<%s>" % self.__str__()
