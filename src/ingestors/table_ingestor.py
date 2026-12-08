"""Read spreadsheets and summarize large tables without retaining all rows."""

from __future__ import annotations

import csv
import re
from collections import Counter
from collections.abc import Iterable, Iterator
from dataclasses import dataclass
from datetime import date, datetime, time
from decimal import Decimal, InvalidOperation
from pathlib import Path

import xlrd
from charset_normalizer import from_bytes
from openpyxl import load_workbook

from .base import BaseIngestor, IngestContext

FULL_TABLE_ROWS = 30
LARGE_TABLE_SAMPLE_ROWS = 20
NUMERIC = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")
THOUSANDS = re.compile(r"^([+-]?\d{1,3}(?:,\d{3})+)(\.\d+)?$")
PERCENT_FORMAT = re.compile(r"[#0]+(?:\.([#0]+))?%")


def _cell_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.isoformat(sep=" ") if value.time() != time() else value.date().isoformat()
    if isinstance(value, (date, time)):
        return value.isoformat()
    return str(value)


def _numeric(value: str) -> tuple[Decimal, str] | None:
    number = value.strip()
    unit = "%" if number.endswith(("%", "％")) else ""
    number = number[:-1].rstrip() if unit else number
    if THOUSANDS.fullmatch(number):
        number = number.replace(",", "")
    if not NUMERIC.fullmatch(number):
        return None
    try:
        decimal = Decimal(number)
    except InvalidOperation:
        return None
    # Bound extreme exponents so an arbitrary text cell cannot expand into a huge decimal.
    if decimal.is_finite() and abs(decimal.adjusted()) <= 100:
        return decimal, unit
    return None


def _decimal_text(number: Decimal) -> str:
    value = format(number, "f")
    if "." in value:
        value = value.rstrip("0").rstrip(".")
    return value


@dataclass
class _Statistics:
    count: int
    total: Decimal
    minimum: Decimal
    maximum: Decimal

    def add(self, number: Decimal) -> None:
        self.count += 1
        self.total += number
        self.minimum = min(self.minimum, number)
        self.maximum = max(self.maximum, number)

    def describe(self, label: str, unit: str) -> str:
        total = _decimal_text(self.total) + unit
        average = _decimal_text(self.total / self.count) + unit
        minimum = _decimal_text(self.minimum) + unit
        maximum = _decimal_text(self.maximum) + unit
        return f"{label}（{self.count} 个值）总和 {total}，均值 {average}，最小值 {minimum}，最大值 {maximum}"


def _markdown(headers: list[str], rows: list[list[str]]) -> str:
    def line(cells: list[str]) -> str:
        escaped = [cell.replace("|", r"\|").replace("\r\n", "<br>").replace("\n", "<br>") for cell in cells]
        return "| " + " | ".join(escaped) + " |"

    return "\n".join([line(headers), line(["---"] * len(headers)), *(line(row) for row in rows)])


def _xlsx_rows(sheet) -> Iterator[list[object]]:
    for cells in sheet.iter_rows():
        row = []
        for cell in cells:
            value = cell.value
            if type(value) in (float, int):
                percent = PERCENT_FORMAT.search(cell.number_format.split(";")[0])
                if percent:
                    places = len(percent[1] or "")
                    value = format(Decimal(str(value)) * 100, f".{places}f") + "%"
            row.append(value)
        yield row


def _xls_rows(sheet: xlrd.sheet.Sheet, datemode: int) -> Iterator[list[object]]:
    for index in range(sheet.nrows):
        row = []
        for cell in sheet.row(index):
            if cell.ctype == xlrd.XL_CELL_DATE:
                value = xlrd.xldate_as_datetime(cell.value, datemode)
            elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                value = bool(cell.value)
            elif cell.ctype == xlrd.XL_CELL_ERROR:
                value = xlrd.error_text_from_code.get(cell.value, f"#ERROR {cell.value}")
            elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                value = None
            else:
                value = cell.value
            row.append(value)
        yield row


class TableIngestor(BaseIngestor):
    source_type = "spreadsheet"

    def ingest(self, source: Path | str, ctx: IngestContext) -> None:
        path = Path(source)
        match path.suffix.lower():
            case ".xlsx":
                workbook = load_workbook(path, read_only=True, data_only=True)
                try:
                    for sheet in workbook.worksheets:
                        self._add_sheet(sheet.title, _xlsx_rows(sheet), ctx)
                finally:
                    workbook.close()
            case ".xls":
                workbook = xlrd.open_workbook(str(path), on_demand=True)
                try:
                    for name in workbook.sheet_names():
                        sheet = workbook.sheet_by_name(name)
                        self._add_sheet(name, _xls_rows(sheet, workbook.datemode), ctx)
                        workbook.unload_sheet(name)
                finally:
                    workbook.release_resources()
            case ".csv":
                with path.open("rb") as stream:
                    sample = stream.read(64 * 1024)
                detected = from_bytes(sample).best()
                encoding = detected.encoding if detected and detected.encoding != "ascii" else "utf-8-sig"
                with path.open(encoding=encoding, newline="") as stream:
                    preview = stream.read(4096)
                    stream.seek(0)
                    try:
                        dialect = csv.Sniffer().sniff(preview, delimiters=",;\t")
                    except csv.Error:
                        try:
                            header = next((line for line in preview.splitlines() if line.strip()), "")
                            dialect = csv.Sniffer().sniff(header, delimiters=",;\t")
                        except csv.Error:
                            dialect = csv.excel
                    self._add_sheet(path.stem, csv.reader(stream, dialect), ctx)
            case _:
                raise ValueError(f"不支持的电子表格格式 {path.suffix}")

    def _add_sheet(self, title: str, raw_rows: Iterable[Iterable[object]], ctx: IngestContext) -> None:
        headers: list[str] | None = None
        sample: list[list[str]] = []
        statistics: dict[tuple[int, str], _Statistics] = {}
        count = 0
        width = 0
        for raw_row in raw_rows:
            row = [_cell_text(value) for value in raw_row]
            while row and not row[-1].strip():
                row.pop()
            if not row:
                continue
            width = max(width, len(row))
            if headers is None:
                headers = row
                continue
            count += 1
            if count <= FULL_TABLE_ROWS:
                sample.append(row)
            for index, value in enumerate(row):
                parsed = _numeric(value)
                if parsed is None:
                    continue
                number, unit = parsed
                key = (index, unit)
                if key in statistics:
                    statistics[key].add(number)
                else:
                    statistics[key] = _Statistics(1, number, number, number)

        if headers is None:
            ctx.warn(f"跳过空白工作表 {title}")
            return

        headers += [""] * (width - len(headers))
        for index, header in enumerate(headers):
            headers[index] = header.strip() or f"列 {index + 1}"
        summary = f"共 {count} 行数据"
        if count > FULL_TABLE_ROWS:
            sample = sample[:LARGE_TABLE_SAMPLE_ROWS]
            descriptions = []
            header_counts = Counter(headers)
            for (index, unit), column in sorted(statistics.items()):
                header = headers[index]
                if header_counts[header] > 1:
                    header = f"{header}（列 {index + 1}）"
                descriptions.append(column.describe(header, unit))
            summary += f"，展示前 {len(sample)} 行样例。"
            if descriptions:
                summary += "\n\n" + "\n".join(f"- {item}" for item in descriptions)
        sample = [row + [""] * (width - len(row)) for row in sample]
        table_id = ctx.add_table(title, headers, sample, summary)
        ctx.add_section(title, f"{summary}\n\n{_markdown(headers, sample)}", table_ids=[table_id])
