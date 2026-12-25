from . import Worksheet
from .Writer import Writer
from . import Utility
import six
import time
from typing import (
    TYPE_CHECKING,
    Any,
    Dict,
    IO,
    Iterable,
    Iterator,
    List,
    Optional,
    Tuple,
    Union,
    cast,
)

if TYPE_CHECKING:
    from .Style import Style


class Workbook(object):
    # map for attribute sets => style attribute id's
    STYLE_ATTRIBUTE_MAP = {
        "fonts": "_font",
        "fills": "_fill",
        "num_fmts": "_format",
        "borders": "_borders",
    }
    STYLE_ID_ATTRIBUTE = "id"
    __slots__ = ("_worksheets", "_styles", "_items", "_has_macros", "_encoding", "_writer", "_creator")

    def __init__(self, encoding: str = "utf-8", creator: str = "PyExcelerate") -> None:
        self._worksheets = []  # type: List[Worksheet.Worksheet]
        self._styles = []  # type: List[Style]
        self._items = {}  # type: Dict[str, List[Any]]  # lists of fonts, fills, etc.
        self._has_macros = False
        self._encoding = encoding
        self._writer = Writer(self)
        self._creator = creator

    def add_sheet(self, worksheet: Worksheet.Worksheet) -> None:
        name_lower = worksheet.name.lower()
        for sheet in self._worksheets:
            if sheet.name.lower() == name_lower:
                raise Exception(
                    "There is already a worksheet with the name '%s'. Duplicate worksheet names are not permitted."
                    % worksheet.name
                )
        self._worksheets.append(worksheet)

    def new_sheet(
        self,
        sheet_name: str,
        data: Optional[Iterable[Iterable[Any]]] = None,
        force_name: bool = False,
        hidden: bool = False,
    ) -> Worksheet.Worksheet:
        worksheet = Worksheet.Worksheet(sheet_name, self, data, force_name, hidden)
        self.add_sheet(worksheet)
        return worksheet

    def add_style(self, style: "Style") -> None:
        # keep them all, even if they're deleted. compress later.
        self._styles.append(style)

    @property
    def has_styles(self) -> bool:
        return len(self._styles) > 0

    @property
    def styles(self) -> List["Style"]:
        self._align_styles()
        return self._styles
    
    @property
    def has_macros(self) -> bool:
        return self._has_macros

    def get_xml_data(self) -> Iterator[Tuple[int, Worksheet.Worksheet]]:
        self._align_styles()  # because it will be used by the worksheets later
        for index, ws in enumerate(self._worksheets, start=1):
            yield (index, ws)

    def _align_styles(self) -> None:
        Utility.YOLO = True
        items: Dict[str, Any] = dict(
            [(x, {}) for x in Workbook.STYLE_ATTRIBUTE_MAP.keys()]
        )
        styles = {}  # type: Dict[Style, int]
        for index, style in enumerate(self._styles):
            # compress style
            if not style.is_default:
                styles[style] = styles.get(style, len(styles) + 1)
                setattr(style, Workbook.STYLE_ID_ATTRIBUTE, styles[style])
            elif hasattr(style, Workbook.STYLE_ID_ATTRIBUTE):
                # the style was reset after an earlier save, so its id is stale
                delattr(style, Workbook.STYLE_ID_ATTRIBUTE)
        for style in styles.keys():
            # compress individual attributes
            for attr, attr_id in Workbook.STYLE_ATTRIBUTE_MAP.items():
                obj = getattr(style, attr_id)
                if (
                    obj and not obj.is_default
                ):  # we only care about it if it's not default
                    items[attr][obj] = items[attr].get(obj, len(items[attr]) + 1)
                    obj.id = items[attr][obj]  # apply
        for k, v in items.items():
            # ensure it's sorted properly
            items[k] = [tup[0] for tup in sorted(v.items(), key=lambda x: x[1])]
        self._items = items
        self._styles = [tup[0] for tup in sorted(styles.items(), key=lambda x: x[1])]
        Utility.YOLO = False

    def __getattr__(self, name: str) -> List[Any]:
        self._align_styles()
        return cast(List[Any], self._items[name])

    def __len__(self) -> int:
        return len(self._worksheets)

    def _save(self, file_handle: IO[bytes]) -> None:
        # _align_styles only keeps one of each style. Restore the full list
        # afterwards, so a style can still be changed before the next save.
        styles = self._styles
        try:
            self._align_styles()
            self._writer.save(file_handle)
        finally:
            self._styles = styles

    def save(
        self, filename_or_filehandle: Union[str, IO[bytes]], has_macros: bool = False
    ) -> None:
        self._has_macros = has_macros
        if isinstance(filename_or_filehandle, six.string_types):
            with open(filename_or_filehandle, "wb") as fp:
                self._save(fp)
        else:
            self._save(cast(IO[bytes], filename_or_filehandle))
