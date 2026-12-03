"""Читает CRM через Calamine, сохраняя текст как в openpyxl."""

import re
from os import PathLike
from pathlib import Path
from shutil import copyfileobj
from tempfile import SpooledTemporaryFile
from typing import BinaryIO
from xml.etree import ElementTree
from xml.parsers.expat import ExpatError, ParserCreate
from zipfile import BadZipFile, ZipFile

import pandas as pd

_TEXT_NODE = "http://schemas.openxmlformats.org/spreadsheetml/2006/main t"
_XML_SPACE = "http://www.w3.org/XML/1998/namespace space"
_OPENING_TAG = re.compile(rb"<[a-zA-Z_][\w:.-]*")


class UnsupportedTextMarkup(ValueError):
    """Разметку текста нельзя сохранить при быстром чтении."""


def _preserve_excel_text(xml: bytes) -> bytes:
    """Добавляет xml:space без пересборки XML и смены префиксов."""
    offsets = []
    parser = ParserCreate(namespace_separator=" ")

    def mark_text(tag: str, attributes: dict[str, str]) -> None:
        if tag != _TEXT_NODE or attributes.get(_XML_SPACE) == "preserve":
            return
        opening = _OPENING_TAG.match(xml, parser.CurrentByteIndex)
        if (_XML_SPACE in attributes or opening is None
                or xml[opening.end():opening.end() + 1] not in {b" ", b"\t", b"\r", b"\n", b">", b"/"}):
            raise UnsupportedTextMarkup
        offsets.append(opening.end())

    parser.StartElementHandler = mark_text
    parser.Parse(xml, True)
    if not offsets:
        return xml

    chunks = []
    start = 0
    for offset in offsets:
        chunks.extend((xml[start:offset], b' xml:space="preserve"'))
        start = offset
    chunks.append(xml[start:])
    return b"".join(chunks)


def _spreadsheet_text_parts(source: ZipFile) -> list[str]:
    """Возвращает части книги, в которых может храниться текст ячеек."""
    tags = ElementTree.fromstring(source.read("[Content_Types].xml"))
    workbook_parts = ("application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
                      "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml")
    return [tag.attrib["PartName"].lstrip("/") for tag in tags if tag.get("ContentType") in workbook_parts]


def _write_compatible_copy(original: BinaryIO, output: BinaryIO) -> bool:
    """Подготавливает временную копию, если движок может обрезать пробелы."""
    with ZipFile(original) as source:
        edits = {}
        for name in _spreadsheet_text_parts(source):
            xml = source.read(name)
            updated = _preserve_excel_text(xml)
            if updated is not xml:
                edits[name] = updated
        if not edits:
            return False

        with ZipFile(output, "w") as compatible:
            for name in source.namelist():
                if name in edits:
                    compatible.writestr(name, edits[name])
                else:
                    with source.open(name) as part, compatible.open(name, "w") as target:
                        copyfileobj(part, target)
        return True


def read_crm_excel(path: str | PathLike[str]) -> pd.DataFrame:
    """Использует быстрый движок для XLSX с запасным чтением через openpyxl."""
    if Path(path).suffix.casefold() != ".xlsx":
        return pd.read_excel(path, dtype=object)

    try:
        from python_calamine import CalamineError
    except ImportError:
        return pd.read_excel(path, engine="openpyxl", dtype=object)

    try:
        with open(path, "rb") as original, SpooledTemporaryFile(max_size=16 * 1024 * 1024) as compatible:
            if _write_compatible_copy(original, compatible):
                compatible.seek(0)
                return pd.read_excel(compatible, engine="calamine", dtype=object)
            original.seek(0)
            return pd.read_excel(original, engine="calamine", dtype=object)
    except (CalamineError, BadZipFile, ExpatError, ElementTree.ParseError, KeyError, UnsupportedTextMarkup, ImportError):
        return pd.read_excel(path, engine="openpyxl", dtype=object)
