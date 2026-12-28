from . import Utility
from . import Color
from typing import TYPE_CHECKING, Dict, Optional, Tuple, Union, cast

if TYPE_CHECKING:
    from .Color import Color as ColorType


#
# An object representing a single border
#
class Border(object):
    STYLE_MAPPING: Dict[str, Union[str, Tuple[str, ...]]] = {
        "dashDot": (".-", "-.", "dash dot"),
        "dashDotDot": ("..-", "-..", "dash dot dot"),
        "dashed": ("--"),
        "dotted": ("..", ":"),
        "double": ("="),
        "hair": ("hairline", "."),
        "medium": (),
        "mediumDashDot": ("medium dash dot", "medium -.", "medium .-"),
        "mediumDashDotDot": ("medium dash dot dot", "medium -..", "medium ..-"),
        "mediumDashed": ("medium dashed", "medium --"),
        "slantDashDot": ("/-.", "slant dash dot"),
        "thick": (),
        "thin": ("_"),
    }

    __slots__ = ("_color", "_style", "id")

    def __init__(self, color: Optional["ColorType"] = None, style: str = "thin") -> None:
        self._color = color
        self._style = Border.get_style_name(style)

    @property
    def color(self) -> "ColorType":
        return Utility.lazy_get(self, "_color", Color.Color(0, 0, 0))

    @color.setter
    def color(self, value: Optional["ColorType"]) -> None:
        Utility.lazy_set(self, "_color", None, value)

    @property
    def color_hex(self) -> str:
        # Unlike color, this doesn't store the default: a border that changes
        # while the workbook is saved would end up with another id.
        return self._color.hex if self._color else "FF000000"

    @property
    def style(self) -> str:
        return self._style

    @style.setter
    def style(self, value: str) -> None:
        self._style = Border.get_style_name(value)

    @staticmethod
    def get_style_name(style: str) -> str:
        for key, values in Border.STYLE_MAPPING.items():
            if style == key or style in values:
                return key
        # TODO: warn the user?
        return "thin"

    @property
    def is_default(self) -> bool:
        return self._color is None and self._style == "thin"

    def __eq__(self, other: object) -> bool:
        if other is None:
            return self.is_default
        other = cast(Border, other)
        if Utility.YOLO:
            return self._color == other._color
        else:
            return self._color == other._color and self._style == other._style

    def __hash__(self) -> int:
        return hash(self._style)
