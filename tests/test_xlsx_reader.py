"""Проверки совместимости ускоренного чтения Excel."""

import unittest
from importlib.util import find_spec
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

import pandas as pd
from openpyxl import Workbook
from pandas.testing import assert_frame_equal

from xlsx_reader import read_crm_excel


def write_unmarked_excel_text(path: Path) -> None:
    """Создаёт XLSX с пробелами без отметки xml:space, как в выгрузке CRM."""
    book = Workbook()
    book.active.append(['Заказ', 'Номенклатура', 'Выручка без НДС'])
    book.active.append(['  А-1', 'Размещение  ', 120.5])
    book.active.append(['А-1', 'Размещение', 100])
    buffer = BytesIO()
    book.save(buffer)
    book.close()
    with ZipFile(buffer) as original, ZipFile(path, 'w') as changed:
        for name in original.namelist():
            data = original.read(name)
            if name == 'xl/worksheets/sheet1.xml':
                data = data.replace(b' xml:space="preserve"', b'')
            changed.writestr(name, data)


class XlsxReaderTests(unittest.TestCase):
    @unittest.skipUnless(find_spec('python_calamine'), 'Calamine недоступен')
    def test_fast_reader_preserves_unmarked_excel_spaces(self) -> None:
        """Пробелы остаются значимыми, а исходная книга сохраняет свои байты."""
        with TemporaryDirectory() as directory:
            path = Path(directory) / 'crm.XLSX'
            write_unmarked_excel_text(path)
            original_bytes = path.read_bytes()
            expected = pd.read_excel(path, engine='openpyxl', dtype=object)
            with patch('xlsx_reader.pd.read_excel', wraps=pd.read_excel) as reader:
                actual = read_crm_excel(path)
            self.assertEqual(reader.call_args.kwargs['engine'], 'calamine')
            assert_frame_equal(actual, expected, check_exact=True)
            self.assertEqual(path.read_bytes(), original_bytes)

    @unittest.skipUnless(find_spec('python_calamine'), 'Calamine недоступен')
    def test_reader_falls_back_to_openpyxl_on_calamine_error(self) -> None:
        """При ошибке быстрого движка тот же файл читает прежний движок."""
        from python_calamine import CalamineError

        with TemporaryDirectory() as directory:
            path = Path(directory) / 'crm.xlsx'
            write_unmarked_excel_text(path)
            expected = pd.read_excel(path, engine='openpyxl', dtype=object)
            with patch('xlsx_reader.pd.read_excel', side_effect=[CalamineError('test error'), expected]) as reader:
                result = read_crm_excel(path)
            self.assertIs(result, expected)
            self.assertEqual([call.kwargs['engine'] for call in reader.call_args_list], ['calamine', 'openpyxl'])
