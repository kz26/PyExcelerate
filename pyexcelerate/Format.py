from xml.sax.saxutils import escape

from . import Utility
import six
from typing import Optional, cast


class Format(object):
    __slots__ = ("_id", "format")

    def __init__(self, format: Optional[str] = None) -> None:
        self._id: int = 0  # autopopulated by workbook.py
        self.format = format

    def __eq__(self, other: object) -> bool:
        if other is None:
            return self.is_default
        return self.format == cast(Format, other).format

    def __or__(self, other: "Format") -> "Format":
        return Format(format=Utility.nonboolean_or(self.format, other.format, None))

    def __and__(self, other: "Format") -> "Format":
        return Format(format=Utility.nonboolean_and(self.format, other.format, None))

    def __xor__(self, other: "Format") -> "Format":
        return Format(format=Utility.nonboolean_xor(self.format, other.format, None))

    def __hash__(self) -> int:
        return hash(self.format)

    @property
    def is_default(self) -> bool:
        return self == Format()

    @property
    def id(self) -> int:
        return self._id

    @id.setter
    def id(self, value: int) -> None:
        self._id = value + 1000

    def get_xml_string(self) -> str:
        return '<numFmt numFmtId="%d" formatCode="%s"/>' % (
            self.id,
            escape(cast(str, self.format), {'"': "&quot;"}),
        )

    def __str__(self) -> str:
        return "Format: %s" % self.format
