"""Open the merge template, reusing only parts independent of a slip batch."""
from datetime import datetime, timezone
from functools import cached_property
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl.packaging.relationship import get_rels_path
from openpyxl.reader.excel import ExcelReader
from openpyxl.writer.excel import ExcelWriter


class _WorkbookParts:
    """openpyxl 3.1.5 requests the same pivot cache definitions once per sheet."""

    def __init__(self, parser):
        self.parser = parser

    def __getattr__(self, name):
        return getattr(self.parser, name)

    @cached_property
    def pivot_caches(self):
        return self.parser.pivot_caches


class _TemplateReader(ExcelReader):
    def read_workbook(self):
        super().read_workbook()
        self.parser = _WorkbookParts(self.parser)


def read_template(data):
    reader = _TemplateReader(BytesIO(data), rich_text=True)
    try:
        reader.read()
        return reader.wb
    finally:
        reader.archive.close()


class _ReportWriter(ExcelWriter):
    """Write data sheets directly to disk, without a second in-memory report."""

    def __init__(self, wb, archive, sheets):
        super().__init__(wb, archive)
        self.pending = dict(sheets)

    def write_worksheet(self, ws):
        path = ws.path[1:]
        if path not in self.pending:
            return super().write_worksheet(ws)
        title, payload = self.pending.pop(path)
        if ws.title != title or ws._rels:
            raise ValueError("Cấu trúc trang tính đã thay đổi. Hãy kiểm tra mẫu tổng.")
        self._archive.writestr(path, payload)
        self.manifest.append(ws)


class ReportTemplate:
    """A pristine workbook with the two static, large worksheets stored separately."""

    def __init__(self, wb):
        # Normalize once through the same writer used for reports. This resolves
        # shared strings, rich text, merged borders and their workbook style IDs.
        full = BytesIO()
        with ZipFile(full, "w") as archive:
            ExcelWriter(wb, archive).write_data()
        static = {ws.path[1:]: ws.title for ws in wb.worksheets if ws.title in ("Sheet2", "Phan nhom")}
        self._sheets = {}
        slim = BytesIO()
        with ZipFile(full) as source, ZipFile(slim, "w") as target:
            paths = source.namelist()
            for path in paths:
                content = source.read(path)
                # Sheets with links, drawings or tables have to be rewritten
                # together with their relationships by the standard writer.
                if path in static and get_rels_path(path) not in paths:
                    # Keep the sheet, filters and print settings in the template.
                    # Only drop rows emitted by openpyxl itself, never raw input XML.
                    start = content.find(b"<sheetData>")
                    end = content.find(b"</sheetData>")
                    if 0 < start < end:
                        self._sheets[path] = (static[path], content)
                        content = content[:start] + b"<sheetData/>" + content[end + len(b"</sheetData>"):]
                target.writestr(path, content)
        self._data = slim.getvalue()

    def open(self):
        return read_template(self._data)

    def save(self, wb, destination):
        wb.properties.modified = datetime.now(timezone.utc).replace(tzinfo=None)
        with ZipFile(destination, "w", ZIP_DEFLATED, allowZip64=True) as archive:
            writer = _ReportWriter(wb, archive, self._sheets)
            writer.write_data()
            if writer.pending:
                raise ValueError("Thiếu trang tính của mẫu tổng.")
