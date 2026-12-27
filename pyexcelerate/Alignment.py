import six
from . import Utility
from . import Color
from typing import Any, Callable, Union, cast


class Alignment(object):
    __slots__ = ("_horizontal", "_vertical", "_rotation", "_wrap_text", "id")

    def __init__(
        self,
        horizontal: str = "left",
        vertical: str = "bottom",
        rotation: Union[int, float] = 0,
        wrap_text: bool = False,
    ) -> None:
        self._horizontal = horizontal
        self._vertical = vertical
        self._rotation = rotation
        self._wrap_text = wrap_text

    @property
    def wrap_text(self) -> bool:
        return self._wrap_text

    @wrap_text.setter
    def wrap_text(self, value: Any) -> None:  # validated at runtime
        if value not in (True, False):
            raise TypeError(
                "Invalid wrap text alignment value. Expects either True or False."
            )
        self._wrap_text = value

    @property
    def horizontal(self) -> str:
        return self._horizontal

    @horizontal.setter
    def horizontal(self, value: str) -> None:
        if value not in ("left", "center", "right"):
            raise ValueError(
                "Invalid horizontal alignment value. Expects either 'left', 'center', or 'right'."
            )
        self._horizontal = value

    @property
    def vertical(self) -> str:
        return self._vertical

    @vertical.setter
    def vertical(self, value: str) -> None:
        if value not in ("top", "center", "bottom"):
            raise ValueError(
                "Invalid vertical alignment value. Expects either 'top', 'center', or 'bottom'."
            )
        self._vertical = value

    @property
    def rotation(self) -> Union[int, float]:
        return self._rotation

    @rotation.setter
    def rotation(self, value: Union[int, float]) -> None:
        self._rotation = value % 360

    @property
    def is_default(self) -> bool:
        return (
            self._horizontal == "left"
            and self._vertical == "bottom"
            and self._rotation == 0
            and not self._wrap_text
        )

    def get_xml_string(self) -> str:
        # textRotation is 0-90 counterclockwise, 91-180 for 1-90 degrees
        # clockwise, and 255 for stacked text, so -45 (315) is written as 135
        rotation = self._rotation % 360
        if rotation >= 270:
            rotation = 450 - rotation
        return (
            '<alignment horizontal="%s" vertical="%s" textRotation="%.15g" wrapText="%d"/>'
            % (
                self._horizontal,
                self._vertical,
                rotation,
                1 if self._wrap_text else 0,
            )
        )

    def __or__(self, other: "Alignment") -> "Alignment":
        return self._binary_operation(other, Utility.nonboolean_or)

    def __and__(self, other: "Alignment") -> "Alignment":
        return self._binary_operation(other, Utility.nonboolean_and)

    def __xor__(self, other: "Alignment") -> "Alignment":
        return self._binary_operation(other, Utility.nonboolean_xor)

    def _binary_operation(
        self, other: "Alignment", operation: Callable[..., Any]
    ) -> "Alignment":
        return Alignment(
            horizontal=operation(self._horizontal, other._horizontal, "left"),
            vertical=operation(self._vertical, other._vertical, "bottom"),
            rotation=operation(self._rotation, other._rotation, 0),
            wrap_text=operation(self._wrap_text, other._wrap_text, False),
        )

    def __eq__(self, other: object) -> bool:
        if other is None:
            return self.is_default
        other = cast(Alignment, other)
        if Utility.YOLO:
            return (
                self._vertical == other._vertical and self._rotation == other._rotation
            )
        else:
            return (
                self._vertical == other._vertical
                and self._rotation == other._rotation
                and self._horizontal == other._horizontal
                and self._wrap_text == other._wrap_text
            )

    def __hash__(self) -> int:
        return hash((self._horizontal, self._wrap_text))

    def __str__(self) -> str:
        return "Align: %s %s %s" % (self._horizontal, self._vertical, self._rotation)
