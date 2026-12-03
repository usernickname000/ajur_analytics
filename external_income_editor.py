# ============================================================
# external_income_editor.py — Редактор external_income.json
# Открывается как модальное окно из основного app.py
# ============================================================

import json
import os
import tkinter as tk
from tkinter import messagebox, ttk

import ui_theme as ui
from crm_data import parse_money
from jsonio import save_json_atomic
from ui_theme import px

MONTHS = [f"{m:02d}" for m in range(1, 13)]
MONTH_LABELS = ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн',
                'Июл', 'Авг', 'Сен', 'Окт', 'Ноя', 'Дек']


class ExternalIncomeEditor(ui.Dialog):
    """Список статей и поля для редактирования выбранной строки."""

    def __init__(self, parent, json_path, **_):
        self.json_path = json_path
        self.data = {}
        self.entries: dict[str, dict[str, str]] = {}
        self.included: dict[str, bool] = {}
        self.plan_entries: dict[str, str] = {}
        self._item_names: dict[str, str | None] = {}
        self._active_item: str | None = None
        super().__init__(parent, "Внешние доходы",
                         "Суммы в рублях. «В аналитике» — строка добавляется к CRM-выручке "
                         "в месячной статистике (обычно только программатик).",
                         size=(850, 580), minsize=(680, 460))
        # При ошибке чтения окно уже уничтожено — UI не строим
        if not self._load_data():
            return
        self._build_ui()
        self.show_modal(parent)

    # ── Загрузка JSON ────────────────────────────────────────
    def _load_data(self):
        try:
            with open(self.json_path, 'r', encoding='utf-8') as f:
                self.data = json.load(f)
            return True
        except Exception as e:
            messagebox.showerror("Ошибка чтения JSON", f"Не удалось прочитать файл:\n{e}", parent=self.master)
            self.destroy()
            return False

    # ── Построение интерфейса ────────────────────────────────
    def _build_ui(self) -> None:
        """Создаёт одну таблицу и один набор полей на 12 месяцев."""
        self._build_month_editor()
        self._build_income_table()
        include_list = set(self.data.get('_включать_в_аналитику', []))
        for name, monthly in self.data.items():
            if not name.startswith('_') and isinstance(monthly, dict):
                values = self._month_text(monthly)
                self.entries[name] = values
                self.included[name] = name in include_list
                self._add_income_item(name, name, values, self.included[name])
        self.plan_entries = self._month_text(self.data.get('_план_группы_по_месяцам_руб', {}))
        self._add_income_item('План группы', None, self.plan_entries, False)
        first = self._table.get_children()[0]
        self._table.selection_set(first)
        self._table.focus(first)
        self._select_income()
        self.add_button("Отмена", self.destroy)
        self.add_button("Сохранить", self._save)

    def _build_month_editor(self) -> None:
        """Размещает поля выбранной статьи или плана группы."""
        editor = ttk.LabelFrame(self.body, text='Выбранная строка', padding=px(8))
        editor.pack(fill='x', side='bottom', pady=(px(8), 0))
        self._include = tk.BooleanVar()
        self._include_check = ttk.Checkbutton(editor, text='В аналитике', variable=self._include,
                                              command=self._edit_inclusion)
        self._include_check.grid(row=0, column=0, columnspan=6, sticky='w', pady=(0, px(4)))
        self._month_vars = {}
        for index, (month, caption) in enumerate(zip(MONTHS, MONTH_LABELS)):
            row, column = divmod(index, 6)
            editor.columnconfigure(column, weight=1)
            ttk.Label(editor, text=caption).grid(row=row * 2 + 1, column=column, sticky='w')
            value = tk.StringVar()
            value.trace_add('write', lambda *_args, key=month: self._edit_amount(key))
            self._month_vars[month] = value
            ttk.Entry(editor, textvariable=value, width=9, justify='right').grid(
                row=row * 2 + 2, column=column, sticky='ew', padx=(0, px(6)), pady=(0, px(4)))

    def _build_income_table(self) -> None:
        """Показывает статьи, признаки включения и годовые суммы."""
        table = self._table = ttk.Treeview(self.body, columns=('include', 'total'), selectmode='browse')
        table.heading('#0', text='Статья дохода', anchor='w')
        table.heading('include', text='В аналитике')
        table.heading('total', text='Итого, ₽', anchor='e')
        table.column('include', width=px(100), stretch=False, anchor='center')
        table.column('total', width=px(120), stretch=False, anchor='e')
        scrollbar = ttk.Scrollbar(self.body, orient='vertical', command=table.yview)
        table.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side='right', fill='y')
        table.pack(fill='both', expand=True)
        table.bind('<<TreeviewSelect>>', self._select_income)

    def _month_text(self, monthly: dict) -> dict[str, str]:
        """Готовит значения месяцев в формате редактора."""
        return {key: self._fmt(monthly.get(key, 0) or 0) for key in MONTHS}

    def _total_text(self, values: dict[str, str]) -> str:
        """Форматирует годовой итог введённых сумм."""
        return self._fmt(sum(self._parse(value) or 0.0 for value in values.values()))

    def _add_income_item(self, title: str, name: str | None, months: dict[str, str], included: bool) -> None:
        """Добавляет статью или план группы в таблицу."""
        flag = 'Да' if included else 'Нет' if name is not None else '—'
        item = self._table.insert('', 'end', text=title, values=(flag, self._total_text(months)))
        self._item_names[item] = name

    def _active_months(self, item: str) -> dict[str, str]:
        """Возвращает суммы статьи или плана группы."""
        name = self._item_names[item]
        return self.plan_entries if name is None else self.entries[name]

    def _select_income(self, _event: tk.Event | None = None) -> None:
        """Загружает значения выбранной строки без записи в модель."""
        selection = self._table.selection()
        if not selection:
            return
        item = selection[0]
        self._active_item = None
        name = self._item_names[item]
        self._include.set(self.included.get(name, False))
        self._include_check.configure(state='normal' if name is not None else 'disabled')
        values = self._active_months(item)
        for month, var in self._month_vars.items():
            var.set(values[month])
        self._active_item = item

    def _edit_amount(self, month: str) -> None:
        """Сохраняет ввод в выбранной строке и обновляет её итог."""
        item = self._active_item
        if item is not None:
            values = self._active_months(item)
            values[month] = self._month_vars[month].get()
            self._table.set(item, 'total', self._total_text(values))

    def _edit_inclusion(self) -> None:
        """Меняет участие текущей статьи в аналитике."""
        item = self._active_item
        if item is not None and (name := self._item_names[item]) is not None:
            included = self._include.get()
            self.included[name] = included
            self._table.set(item, 'include', 'Да' if included else 'Нет')

    # ── Парсинг/форматирование ──────────────────────────────
    def _parse(self, s):
        """Число из ячейки; None — если не распозналось (пустая ячейка = 0)."""
        if not str(s).strip():
            return 0.0
        # parse_money понимает неразрывные пробелы и разные разделители,
        # которые приходят при копировании из Excel
        return parse_money(s)

    def _fmt(self, v):
        try:
            v = float(v)
        except Exception:
            return '0'
        if v == 0:
            return '0'
        # Копейки показываем всегда, когда они есть: _save читает значение
        # обратно из поля, и округление при показе тихо портило данные.
        if v == round(v):
            return f"{v:,.0f}".replace(',', ' ')
        return f"{v:,.2f}".replace(',', ' ')

    # ── Сохранение ───────────────────────────────────────────
    def _save(self):
        new_data = dict(self.data)  # копия с _описание, _год, служебными
        bad_cells = []

        def read(text: str, where: str) -> float | None:
            v = self._parse(text)
            if v is None:
                bad_cells.append(f"{where}: «{text}»")
            return v

        for name, months in self.entries.items():
            new_data[name] = {m: read(value, f"{name}, {MONTH_LABELS[int(m) - 1]}") for m, value in months.items()}
        new_data['_включать_в_аналитику'] = [name for name, included in self.included.items() if included]
        new_data['_план_группы_по_месяцам_руб'] = {
            m: read(value, f"План группы, {MONTH_LABELS[int(m) - 1]}") for m, value in self.plan_entries.items()}

        # Нераспознанные числа не превращаем молча в 0 — просим исправить
        if bad_cells:
            messagebox.showerror(
                "Не сохранено",
                "Не удалось распознать числа:\n\n" + "\n".join(bad_cells[:15]) +
                ("\n…" if len(bad_cells) > 15 else ""), parent=self)
            return

        try:
            save_json_atomic(self.json_path, new_data)
        except Exception as e:
            messagebox.showerror("Ошибка сохранения", str(e), parent=self)
            return

        messagebox.showinfo("Сохранено", "Данные сохранены. Запустите анализ заново, "
                                         "чтобы новые цифры попали в отчёт.", parent=self)
        self.destroy()


if __name__ == '__main__':
    root = tk.Tk()
    ui.init(root)
    root.withdraw()
    ExternalIncomeEditor(root, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'external_income.json'))
    root.mainloop()
