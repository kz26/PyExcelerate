import html
import os
import re
import sys
import tempfile
from zipfile import ZipFile, ZIP_DEFLATED
from datetime import datetime
import time
from jinja2 import Environment, FileSystemLoader
from . import Color
from typing import IO, TYPE_CHECKING, Any, Dict, Optional, Union

if TYPE_CHECKING:
    from .Workbook import Workbook
    from jinja2 import Template

if getattr(sys, "frozen", False):
    _basedir = os.path.join(sys._MEIPASS, "pyexcelerate")
else:
    _basedir = os.path.dirname(__file__)
_TEMPLATE_PATH = os.path.join(_basedir, "templates")

# Characters that XML does not allow. Worksheets are not checked for them: their
# text is in cells, and Worksheet.py cleans it with _illegal_xml_chars_RE.
_illegal_xml_RE = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


class Writer(object):
    env = Environment(loader=FileSystemLoader(_TEMPLATE_PATH), auto_reload=False)
    _docProps_app_template = env.get_template("docProps/app.xml")
    _docProps_core_template = env.get_template("docProps/core.xml")
    _content_types_template = env.get_template("[Content_Types].xml")
    _rels_template = env.get_template("_rels/.rels")
    _styles_template = env.get_template("xl/styles.xml")
    _empty_styles_template = env.get_template("xl/styles.empty.xml")
    _workbook_template = env.get_template("xl/workbook.xml")
    _workbook_rels_template = env.get_template("xl/_rels/workbook.xml.rels")
    _worksheet_template = env.get_template("xl/worksheets/sheet.xml")
    _vbaProject_bin_file = os.path.join(_TEMPLATE_PATH, "xl/vbaProject.bin")
    __slots__ = ("workbook",)

    def __init__(self, workbook: "Workbook") -> None:
        self.workbook = workbook

    def _render_template_wb(
        self, template: "Template", extra_context: Optional[Dict[str, Any]] = None
    ) -> bytes:
        context: Dict[str, Any] = {"workbook": self.workbook}
        if extra_context:
            context.update(extra_context)
        xml = template.render(context)
        illegal = _illegal_xml_RE.search(xml)
        if illegal:
            # show the whole name, number format or font that has the character
            before = re.split('[<>"]', xml[: illegal.start()])[-1]
            after = re.split('[<>"]', xml[illegal.start() :])[0]
            raise Exception(
                "XML does not permit the character U+%04X. It is in the text %r in %s."
                % (ord(illegal.group()), html.unescape(before + after), template.name)
            )
        return xml.encode("utf-8")

    def _get_utc_now(self) -> str:
        now = datetime.utcnow()
        return now.strftime("%Y-%m-%dT%H:%M:00Z")

    def save(self, file: Union[str, IO[bytes]], **kwargs: Any) -> None:
        zf = ZipFile(file, "w", ZIP_DEFLATED, **kwargs)
        zf.writestr(
            "docProps/app.xml", self._render_template_wb(self._docProps_app_template)
        )
        zf.writestr(
            "docProps/core.xml",
            self._render_template_wb(
                self._docProps_core_template, {"date": self._get_utc_now()}
            ),
        )
        zf.writestr(
            "[Content_Types].xml",
            self._render_template_wb(self._content_types_template),
        )
        zf.writestr("_rels/.rels", self._rels_template.render().encode("utf-8"))
        if self.workbook.has_styles:
            zf.writestr(
                "xl/styles.xml", self._render_template_wb(self._styles_template)
            )
        else:
            zf.writestr(
                "xl/styles.xml", self._render_template_wb(self._empty_styles_template)
            )
        if self.workbook.has_macros:
            zf.write(self._vbaProject_bin_file, "xl/vbaProject.bin")
        zf.writestr(
            "xl/workbook.xml", self._render_template_wb(self._workbook_template)
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            self._render_template_wb(self._workbook_rels_template),
        )
        for index, sheet in self.workbook.get_xml_data():
            sheetStream = self._worksheet_template.generate({"worksheet": sheet})
            try:
                with zf.open("xl/worksheets/sheet%s.xml" % (index), mode="w", force_zip64=True) as f:
                    for s in sheetStream:
                        f.write(s.encode("utf-8"))
            except RuntimeError as e:
                print("received error when writing zip file", e)
                tfd, tfn = tempfile.mkstemp()
                tf = os.fdopen(tfd, "wb")
                for s in sheetStream:
                    tf.write(s.encode("utf-8"))
                tf.close()
                zf.write(tfn, "xl/worksheets/sheet%s.xml" % (index))
                os.remove(tfn)
        zf.close()
