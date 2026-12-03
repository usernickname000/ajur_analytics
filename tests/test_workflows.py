"""Проверки расчётов на небольших выгрузках без рабочих данных."""

import json
import os
import unittest
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from analytics import run_analytics
from app_info import APP_NAME, APP_VERSION, VERSION_PARTS
from build import DIST_DIR, PROJECT_DIR, build_command
from comparison import run_comparison
from dashboard import generate_dashboard
from dohody_import import apply_to_external_income, build_crm_reference, parse_workbook


def write_crm(path: Path, second_period: bool = False) -> None:
    """Создаёт выгрузку с оплатами, дублем позиции и исключаемыми строками."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.append([
        'Месяц', 'Заказ', 'Позиция заказа', 'Дата заказа', 'Менеджер', 'Клиент',
        'Проект', 'Выручка без НДС', 'Выручка без НДС опл', 'ДатаСуммаОплаты_',
        'Бартер', 'Это выручка', 'Номенклатура', 'Скидка, %', 'Отрасли Клиента',
    ])
    banner = 'Фонтанка.ру: Баннерная реклама'
    event = 'Мероприятия (городские)'
    rows = [
        ('01.25', 'З-1', 'П-1', 'Клиент А', banner, '100 000,00', 80_000,
         '20.01.2025 50000\n05.01.2026 50000', 'Нет', 'Да'),
        ('02.25', 'З-1', 'П-1', 'Клиент А', banner, 30_000, None, None, 'Нет', 'Да'),
        ('02.25', 'З-2', 'П-2', 'Клиент события', event, 20_000, None, None, 'Нет', 'Да'),
        ('02.25', 'З-3', 'П-3', 'Клиент Б', 'Новый проект', -5_000, None, None, 'Нет', 'Да'),
        ('02.25', 'З-4', 'П-4', 'ФОНТАНКА ФЕСТ', event, 50_000, None, None, 'Нет', 'Да'),
        ('02.25', 'З-5', 'П-5', 'Клиент В', banner, 10_000, None, None, 'Да', 'Да'),
        ('02.25', 'З-6', 'П-6', 'Клиент Г', banner, None, None, None, 'Нет', 'Нет'),
        ('02.25', 'З-7', 'П-7', 'Клиент Д', banner, None, None, None, 'Нет', 'Да'),
        ('12.24', 'З-8', 'П-8', 'Клиент Е', banner, 15_000, None, None, 'Нет', 'Да'),
    ]
    if second_period:
        rows = [rows[1], rows[2], rows[5], rows[7]]
    for month, order, position, client, project, revenue, paid, dates, barter, is_revenue in rows:
        sheet.append([month, order, position, '15.12.2024', 'Иванов И.', client, project,
                      revenue, paid, dates, barter, is_revenue, 'Размещение', 10, 'Банки'])
    sheet.append(['Итого', None, None, None, None, None, None, 1_000_000])
    workbook.save(path)


def write_accounting(path: Path) -> None:
    """Создаёт файл «Доходы» с CRM-строкой, внешней статьёй и итогами."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'ДОХОДЫ 2025'
    sheet.append(['SALES', *(datetime(2025, month, 1) for month in range(1, 13)), 'Total'])
    for label, amount in [
        ('Fontanka.ru - баннерная реклама', 100_000),
        ('Программатик ФОНТАНКА', 20_000),
        ('Total Ads Sales', 120_000),
        ('Total Commercial Sales', 120_000),
    ]:
        sheet.append([label, amount, *([None] * 11), amount])
    workbook.save(path)


def read_dashboard(path: Path) -> dict:
    """Читает данные, которые HTML передаёт графикам и показателям."""
    html = path.read_text(encoding='utf-8')
    raw_payload = html.split('const DATA = ', 1)[1]
    return json.JSONDecoder().raw_decode(raw_payload)[0]


class BuildTests(unittest.TestCase):
    def test_build_paths_and_dashboard_template(self) -> None:
        """Шаблон попадает в exe, а рабочие файлы сборки идут во временную папку."""
        with TemporaryDirectory() as directory:
            staging_dir = Path(directory)
            command = build_command(staging_dir)

        self.assertEqual(Path(command[command.index('--specpath') + 1]), staging_dir)
        self.assertEqual(Path(command[command.index('--workpath') + 1]), staging_dir / 'work')
        self.assertEqual(Path(command[command.index('--distpath') + 1]), DIST_DIR)
        self.assertIn(f'{PROJECT_DIR / "dashboard.html"}{os.pathsep}.', command)

    def test_build_uses_the_same_version_as_the_interface(self) -> None:
        """Сборка берёт название и версию из общего источника."""
        with TemporaryDirectory() as directory:
            staging_dir = Path(directory)
            command = build_command(staging_dir)
            resource = Path(command[command.index('--version-file') + 1])
            self.assertEqual(resource.parent, staging_dir)
            contents = resource.read_text(encoding='utf-8')
            self.assertIn(f"FileVersion', {APP_VERSION!r}", contents)
            self.assertIn(f"ProductVersion', {APP_VERSION!r}", contents)
            self.assertIn(f"ProductName', {APP_NAME!r}", contents)
            self.assertIn(f"filevers={(*VERSION_PARTS, 0)}", contents)


class WorkflowTests(unittest.TestCase):
    def setUp(self) -> None:
        """Создаёт входные файлы в отдельной временной папке."""
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)
        self.crm = self.directory / 'crm.xlsx'
        self.verified = self.directory / 'verified_figures.json'
        self.external = self.directory / 'external_income.json'
        write_crm(self.crm)
        self.verified.write_text(json.dumps({'_год': 2025, 'total_with_prog': 175_000}), encoding='utf-8')
        self.external.write_text(json.dumps({
            '_год': 2025, 'Программатик ФОНТАНКА': {'01': 20_000},
        }), encoding='utf-8')

    def analyze(self, date_by: str) -> tuple[dict, list[str], Path]:
        """Запускает анализ через ту же функцию, что и интерфейс."""
        output = self.directory / f'{date_by}.xlsx'
        messages = []
        result = run_analytics(
            str(self.crm), str(output), log=messages.append, date_by=date_by,
            manager_plan={'Иванов И.': 100_000}, verified_path=str(self.verified),
            external_path=str(self.external),
        )
        return result, messages, output

    def test_analysis_by_order_and_payment(self) -> None:
        """Сохраняются год сверки, оплата вне периода и итог для интерфейса."""
        for date_by, grand_total in [('order', 175), ('payment', 110)]:
            with self.subTest(date_by=date_by):
                result, messages, output = self.analyze(date_by)
                self.assertEqual(result['crm_raw_total'], 220)
                self.assertEqual(result['crm_total'], 145)
                self.assertEqual(result['crm_paydate_total'], 80)
                self.assertEqual(result['grand_total'], grand_total)
                self.assertIn('Графики добавлены ✅', messages)
                workbook = load_workbook(output)
                try:
                    self.assertIn('📊 Графики', workbook.sheetnames)
                    quality = dict(workbook['00_Data_Quality'].values)
                    self.assertEqual(quality['Дубликатов позиций заказа'], 1)
                    self.assertEqual(quality['Пропущенная выручка'], 1)
                finally:
                    workbook.close()

    def test_analysis_with_mismatched_year(self) -> None:
        """Отклонение отсутствует, когда год справочников вне выгрузки."""
        self.verified.write_text(json.dumps({'_год': 2026, 'total_with_prog': 175_000}), encoding='utf-8')
        self.external.write_text(json.dumps({'_год': 2026}), encoding='utf-8')
        result, messages, _ = self.analyze('order')
        self.assertIsNone(result['deviation_pct'])
        self.assertTrue(any('сверка с бухгалтерией сравнивает разные годы' in line for line in messages))

    def test_comparison(self) -> None:
        """Сравнение сохраняет отчёт и включает клиентов мероприятий."""
        second = self.directory / 'crm_second.xlsx'
        output = self.directory / 'comparison.xlsx'
        write_crm(second, second_period=True)
        self.assertEqual(run_comparison(str(self.crm), str(second), str(output), log=lambda _: None), str(output))
        workbook = load_workbook(output)
        try:
            summary = {row[0]: row[1:3] for row in workbook['01_Сводка'].values}
            self.assertEqual(summary['Выручка, тыс. руб.'], (160, 50))
            clients = {row[0] for row in workbook['03_Клиенты'].values}
            self.assertIn('Клиент события', clients)
        finally:
            workbook.close()

    def test_dashboard(self) -> None:
        """Дашборд сохраняет показатели, порядок месяцев и правила топа."""
        with patch('dashboard.webbrowser.open') as open_browser:
            output = generate_dashboard(str(self.crm), log=lambda _: None)
        open_browser.assert_called_once()
        data = read_dashboard(Path(output))
        self.assertEqual(data['kpi']['revenue'], 160)
        self.assertEqual(data['kpi']['orders'], 4)
        self.assertEqual([row['month'] for row in data['monthly']], ['12.2024', '01.2025', '02.2025'])
        self.assertNotIn('Клиент события', {row['name'] for row in data['top_clients']})

    def test_former_manager_is_excluded_from_rankings_but_revenue_is_counted(self) -> None:
        """Строка бывшего менеджера входит в выручку трёх отчётов."""
        former = '[УВ] Борисенко Е.'
        workbook = load_workbook(self.crm)
        workbook.active['E2'] = former
        workbook.save(self.crm)
        workbook.close()

        result, _, report = self.analyze('order')
        self.assertEqual(result['crm_total'], 145)
        workbook = load_workbook(report, read_only=True)
        try:
            names = [row[0] for row in workbook['03_Топ_менеджеров'].values]
            self.assertNotIn(former, names)
            self.assertIn('Иванов И.', names)
        finally:
            workbook.close()

        comparison = self.directory / 'comparison.xlsx'
        run_comparison(str(self.crm), str(self.crm), str(comparison), log=lambda _: None)
        workbook = load_workbook(comparison, read_only=True)
        try:
            self.assertNotIn(former, [row[0] for row in workbook['02_Менеджеры'].values])
            summary = {row[0]: row[1:3] for row in workbook['01_Сводка'].values}
            self.assertEqual(summary['Выручка, тыс. руб.'], (160, 160))
        finally:
            workbook.close()

        with patch('dashboard.webbrowser.open'):
            data = read_dashboard(Path(generate_dashboard(str(self.crm), log=lambda _: None)))
        self.assertEqual(data['kpi']['revenue'], 160)
        self.assertNotIn(former, [row['name'] for row in data['top_managers']])

    def test_accounting_import_with_year_change(self) -> None:
        """Импорт сохраняет старый год и пишет только внешние статьи."""
        source = self.directory / 'dohody.xlsx'
        write_accounting(source)
        original = {'_год': 2024, 'Программатик ФОНТАНКА': {'02': 100}}
        self.external.write_text(json.dumps(original), encoding='utf-8')
        parsed = parse_workbook(source)
        self.assertIn('Fontanka.ru - баннерная реклама', build_crm_reference(parsed))
        apply_to_external_income(str(self.external), parsed)
        data = json.loads(self.external.read_text(encoding='utf-8'))
        backup = json.loads((self.directory / 'external_income_2024_backup.json').read_text(encoding='utf-8'))
        self.assertEqual(backup, original)
        self.assertEqual(data['_год'], 2025)
        self.assertEqual(data['Программатик ФОНТАНКА']['01'], 20_000)
        self.assertEqual(data['Программатик ФОНТАНКА']['02'], 0)
        self.assertNotIn('Fontanka.ru - баннерная реклама', data)

    def test_comparison_rejects_missing_required_columns(self) -> None:
        """Некорректная выгрузка вызывает ошибку до записи отчёта."""
        invalid = self.directory / 'invalid.xlsx'
        workbook = Workbook()
        workbook.active.append(['Заказ'])
        workbook.save(invalid)
        output = self.directory / 'comparison.xlsx'
        with self.assertRaisesRegex(ValueError, 'Отсутствуют обязательные колонки'):
            run_comparison(str(invalid), str(self.crm), str(output), log=lambda _: None)
        self.assertFalse(output.exists())
