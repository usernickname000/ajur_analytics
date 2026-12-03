# ============================================================
# app.py — AJUR Analytics (Фонтанка.ру, коммерческий отдел)
# Интерфейс на стандартных виджетах Tk/ttk
# ============================================================

import sys
import os
_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import json
import queue
import threading
import tkinter as tk
from collections.abc import Callable
from datetime import datetime
from importlib import import_module
from importlib.util import find_spec
from tkinter import filedialog, messagebox, ttk

import ui_theme as ui
from app_info import APP_DESCRIPTION, APP_NAME, APP_VERSION
from manager_roster import DEFAULT_MANAGERS, FORMER_MANAGERS
from ui_theme import T, px
from paths import app_dir, bundle_dir, data_path

# Настройки и JSON лежат в app_dir(): из исходников — папка проекта, в
# собранном .exe — рядом с .exe (не во временной папке распаковки, которая
# удаляется при закрытии). При первом запуске exe data_path() копирует туда
# вшитые значения по умолчанию. Иконка — из папки распаковки.
APP_DIR              = app_dir()
CONFIG_PATH          = os.path.join(APP_DIR, "config.json")
ICON_PATH            = os.path.join(bundle_dir(), "icon.ico")
EXTERNAL_INCOME_PATH = data_path("external_income.json")
VERIFIED_PATH        = data_path("verified_figures.json")
ALIASES_PATH         = data_path("client_aliases.json")

DEFAULT_VERIFIED = {
    "_описание": "Верифицированные годовые итоги из бухгалтерии.",
    "_год": 2025,
    "total_with_prog": 482404000,
    "total_with_barter_no_prog": 363000166,
    "advertising_no_events": 243005820,
    "programmatic_external": 119403897,
    "other_external_income": 41057102,
}


def load_config():
    try:
        if os.path.exists(CONFIG_PATH):
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                settings = json.load(f)
                if isinstance(settings, dict):
                    return settings
    except Exception:
        pass
    return {}


def save_config(cfg):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _read_json(path: str) -> dict:
    """Читает справочник для подписей в разделе «Данные»."""
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def _fmt_k(v):
    return f"{v:,.0f}".replace(",", " ")


def _data_captions() -> dict[str, str]:
    """Готовит подписи по текущему содержимому справочников."""
    captions = {"import": "Обновить внешние доходы из мастер-файла бухгалтерии"}
    verified = _read_json(VERIFIED_PATH)
    if verified:
        total = verified.get('total_with_prog', 0)
        formatted = f"{_fmt_k(total)} ₽" if isinstance(total, (int, float)) else "—"
        captions["verified"] = (f"Годовые итоги · {verified.get('_год', '—')} · "
                                f"всего с программатиком {formatted}")
    external = _read_json(EXTERNAL_INCOME_PATH)
    if external:
        count = sum(1 for key, value in external.items() if not key.startswith('_') and isinstance(value, dict))
        captions["external"] = f"Помесячно · {external.get('_год', '—')} · статей: {count}"
    groups = _read_json(ALIASES_PATH).get('groups')
    captions["aliases"] = (f"Групп: {len(groups)} — объединение написаний клиентов"
                           if isinstance(groups, list) else "Объединение написаний клиентов")
    return captions


class App(tk.Tk):
    TABS = (("analysis", "Анализ"), ("compare", "Сравнение"), ("plan", "Планы"), ("data", "Данные"))

    # Шаги прогресса анализа: ключевое слово из лога → номер шага
    STEPS = {
        "загрузк": 1, "качеств": 2, "клиент": 3, "менеджер": 4,
        "отрасл": 5, "сезонн": 6, "rfm": 7, "лояльн": 8,
        "план": 9, "номенклатур": 10, "сигнал": 11,
        "бухгалт": 12, "сохран": 13, "граф": 14,
    }

    def __init__(self):
        super().__init__()
        ui.init(self)
        self.title(APP_NAME)
        self.geometry(f"{px(900)}x{px(560)}")
        self.minsize(px(700), px(480))
        if os.path.exists(ICON_PATH):
            try:
                self.iconbitmap(default=ICON_PATH)
            except Exception:
                pass

        self._cfg = load_config()
        self._date_by = tk.StringVar(value=self._cfg.get("date_by", "order"))
        self._plans: dict[str, str] = {}
        self._selected_manager: str | None = None
        self._plan_job: str | None = None
        self._tasks = 0
        self._data_refresh_pending = False
        self._data_refresh_running = False
        self._log_messages: list[tuple[str, str, str]] = []
        self._log_box: tk.Text | None = None
        self._last_folder = None
        self._ui_queue = queue.Queue()

        self._build_help_menu()
        self._build()
        self._drain_ui_queue()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _on_close(self):
        if self._plan_job is not None:
            self.after_cancel(self._plan_job)
            self._save_plans()
        self._cfg["date_by"] = self._date_by.get()
        save_config(self._cfg)
        self.destroy()

    # ── Вызовы из рабочих потоков ────────────────────────────
    # Tk можно трогать только из главного потока, а after() из чужого потока
    # ненадёжен. Потоки кладут задание в очередь, главный поток разбирает её.
    def _ui(self, fn, *args):
        if threading.current_thread() is threading.main_thread():
            fn(*args)
        else:
            self._ui_queue.put((fn, args))

    def _drain_ui_queue(self) -> None:
        """Передаёт управление Tk между порциями фоновых событий."""
        for _ in range(20):
            try:
                fn, args = self._ui_queue.get_nowait()
            except queue.Empty:
                self.after(50, self._drain_ui_queue)
                return
            try:
                fn(*args)
            except Exception as error:
                self.report_callback_exception(type(error), error, error.__traceback__)
        self.after(10, self._drain_ui_queue)

    def _build_help_menu(self) -> None:
        """Добавляет стандартное меню справки и клавишу F1."""
        menu = tk.Menu(self)
        help_menu = tk.Menu(menu, tearoff=False)
        help_menu.add_command(label="Быстрый старт", accelerator="F1", command=self._show_quick_start)
        help_menu.add_command(label="О программе", command=self._show_about)
        menu.add_cascade(label="Справка", menu=help_menu, underline=0)
        self.configure(menu=menu)
        self.bind("<F1>", self._show_quick_start)

    def _show_quick_start(self, _event: tk.Event | None = None) -> None:
        """Показывает короткие инструкции для основных действий."""
        if self.grab_current() is not None:
            return
        dialog = ui.Dialog(self, "Быстрый старт", size=(520, 390), minsize=(520, 390))
        steps = (
            ("Анализ", "Выберите выгрузку CRM «Заказы за период» в формате .xlsx и папку отчёта. "
             "Нажмите «Запустить анализ» для Excel или «Открыть дашборд» для просмотра в браузере."),
            ("Сравнение", "Выберите выгрузки за два периода и папку отчёта. Нажмите «Сравнить»."),
            ("Планы", "Выберите менеджера и введите план в тысячах рублей под таблицей. "
             "Значение сохранится автоматически."),
            ("Данные", "Здесь можно обновить справочники или импортировать файл «Доходы ГГГГ.xlsx»."),
        )
        for title, description in steps:
            ttk.Label(dialog.body, text=title, style="Strong.TLabel").pack(anchor="w")
            ttk.Label(dialog.body, text=description, wraplength=px(480), justify="left").pack(
                anchor="w", pady=(px(2), px(8)))
        ttk.Label(dialog.body, text="Сообщения о работе и ошибках доступны в журнале внизу окна.",
                  wraplength=px(480), justify="left").pack(anchor="w")
        dialog.add_button("Закрыть", dialog.destroy)
        dialog.show_modal(self)

    def _show_about(self) -> None:
        """Показывает назначение программы и версию установленной сборки."""
        if self.grab_current() is not None:
            return
        dialog = ui.Dialog(self, "О программе", size=(430, 200), minsize=(430, 200))
        ttk.Label(dialog.body, text=APP_NAME, style="Strong.TLabel").pack(anchor="w")
        ttk.Label(dialog.body, text=f"Версия {APP_VERSION}").pack(anchor="w", pady=(px(4), px(12)))
        ttk.Label(dialog.body, text=f"{APP_DESCRIPTION} для коммерческого отдела Фонтанки.",
                  wraplength=px(390), justify="left").pack(anchor="w")

        def copy_version() -> None:
            """Копирует название и версию для сообщения о проблеме."""
            self.clipboard_clear()
            self.clipboard_append(f"{APP_NAME} {APP_VERSION}")
            dialog.hint.configure(text="Скопировано")

        dialog.add_button("Закрыть", dialog.destroy)
        dialog.add_button("Скопировать версию", copy_version)
        dialog.show_modal(self)

    def _build(self) -> None:
        """Создаёт вкладки, строку состояния и сворачиваемый журнал."""
        self._notebook = ttk.Notebook(self)
        self._pages = {key: ttk.Frame(self._notebook, padding=px(12)) for key, _ in self.TABS}
        for key, title in self.TABS:
            self._notebook.add(self._pages[key], text=title)
        self._build_page_analysis()
        self._build_page_compare()
        self._build_page_plan()
        self._build_page_data()
        self._notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)
        self._notebook.enable_traversal()

        self._log_panel = ttk.Frame(self, padding=(px(10), 0))
        footer = ttk.Frame(self, padding=px(10))
        footer.pack(fill="x", side="bottom")
        self._notebook.pack(fill="both", expand=True, padx=px(10), pady=(px(10), 0))
        self._log_button = ttk.Button(footer, text="Журнал", command=self._toggle_log)
        self._log_button.pack(side="left")
        self._status = ttk.Label(footer, width=1, anchor="w")
        self._status.pack(side="left", fill="x", expand=True, padx=px(10))
        self._open_folder_btn = ttk.Button(footer, text="Открыть папку", command=self._open_last_folder,
                                           state="disabled")
        self._open_folder_btn.pack(side="right")
        self._progress = ttk.Progressbar(footer, length=px(85), mode="determinate", maximum=100)

    def _on_tab_changed(self, _event: tk.Event) -> None:
        """Обновляет подписи при открытии вкладки «Данные»."""
        if self._notebook.select() == str(self._pages["data"]):
            self._refresh_data_page()

    def _path_row(self, parent: ttk.Frame, row: int, caption: str, var: tk.StringVar,
                  command: Callable[[], None]) -> None:
        """Добавляет поле выбора файла или папки."""
        ttk.Label(parent, text=caption).grid(row=row, column=0, sticky="w", padx=(0, px(12)))
        ttk.Entry(parent, textvariable=var, state="readonly").grid(row=row, column=1, sticky="ew", pady=px(3))
        ttk.Button(parent, text="Обзор…", command=command).grid(row=row, column=2, padx=(px(6), 0))
        parent.columnconfigure(1, weight=1)

    def _build_log(self) -> None:
        """Создаёт текстовый журнал при первом открытии."""
        box = self._log_box = tk.Text(self._log_panel, height=7, font="TkFixedFont", wrap="word")
        scrollbar = ttk.Scrollbar(self._log_panel, orient="vertical", command=box.yview)
        box.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        box.pack(side="left", fill="both", expand=True)
        for tag in ("ok", "err", "warn"):
            box.tag_configure(tag, foreground=T[tag])
        box.tag_configure("ts", foreground=T["text2"])
        for timestamp, message, tag in self._log_messages:
            box.insert("end", timestamp, "ts", message + "\n", tag)
        self._log_messages.clear()
        box.configure(state="disabled")

    def _toggle_log(self) -> None:
        """Показывает или скрывает журнал под вкладками."""
        if self._log_panel.winfo_manager():
            self._log_panel.pack_forget()
            self._log_button.configure(text="Журнал")
        else:
            if self._log_box is None:
                self._build_log()
            self._log_panel.pack(side="bottom", fill="x", pady=(px(6), 0), before=self._notebook)
            self._log_box.see("end")
            self._log_button.configure(text="Скрыть журнал")

    def _log(self, message: str) -> None:
        """Записывает сообщение и показывает последнее состояние операции."""
        if threading.current_thread() is not threading.main_thread():
            self._ui(self._log, message)
            return
        tag = ("ok" if "✅" in message or "Готово" in message else
               "err" if "❌" in message or "ОШИБКА" in message else
               "warn" if "⚠" in message else "")
        timestamp = datetime.now().strftime("%H:%M:%S  ")
        box = self._log_box
        if box is None:
            self._log_messages.append((timestamp, message, tag))
        else:
            box.configure(state="normal")
            box.insert("end", timestamp, "ts", message + "\n", tag)
            box.configure(state="disabled")
            if self._log_panel.winfo_manager():
                box.see("end")
        self._status.configure(text=message, style=f"{tag}.TLabel" if tag else "TLabel")
        if tag in ("err", "warn") and not self._log_panel.winfo_manager():
            self._toggle_log()

    def _open_last_folder(self) -> None:
        """Открывает папку с последним результатом."""
        if self._last_folder and os.path.isdir(self._last_folder):
            os.startfile(self._last_folder)

    def _report_ready(self, path: str, title: str) -> None:
        """Сообщает о результате в строке состояния и журнале."""
        self._last_folder = os.path.dirname(path)
        self._open_folder_btn.state(["!disabled"])
        self._log(f"✅ {title}: {os.path.basename(path)}")

    # ============================================================
    # ФОНОВЫЕ ЗАДАЧИ: прогресс + блокировка кнопки + обработка ошибок
    # ============================================================
    def _run_task(self, button, busy_text, worker, determinate=False):
        idle_text = button.cget("text")
        button.configure(state="disabled", text=busy_text)
        self._tasks += 1
        if determinate:
            self._progress.configure(value=0)
            self._progress.pack(side="right", padx=px(6))
        self._status.configure(text=busy_text, style="TLabel")

        def finish():
            button.configure(state="normal", text=idle_text)
            self._tasks = max(0, self._tasks - 1)
            if determinate:
                self._progress.pack_forget()

        def run():
            try:
                worker()
            except Exception as e:
                # Копируем текст: после выхода из except имя `e` удаляется
                err = str(e)
                self._log(f"❌ ОШИБКА: {err}")
                self._ui(lambda: messagebox.showerror("Ошибка", err, parent=self))
            finally:
                self._ui(finish)

        threading.Thread(target=run, daemon=True).start()

    def _set_progress(self, value):
        self._progress.configure(value=value)

    # ============================================================
    # СТРАНИЦА: АНАЛИЗ
    # ============================================================
    def _build_page_analysis(self) -> None:
        """Размещает выбор выгрузки, режим сверки и действия анализа."""
        page = self._pages["analysis"]
        source = ttk.LabelFrame(page, text="Выгрузка CRM", padding=px(8))
        source.pack(fill="x")
        self.input_var = tk.StringVar(value=self._cfg.get("last_input", ""))
        self.output_dir_var = tk.StringVar(value=self._cfg.get("last_output_dir", ""))
        self._path_row(source, 0, "Файл CRM", self.input_var, self._browse_input)
        self._path_row(source, 1, "Папка отчёта", self.output_dir_var, self._browse_output)

        reconciliation = ttk.Frame(page)
        reconciliation.pack(fill="x", pady=px(10))
        ttk.Label(reconciliation, text="База итога для сверки").pack(side="left", padx=(0, px(12)))
        for value, text in (("order", "Дата заказа"), ("payment", "Дата оплаты")):
            ttk.Radiobutton(reconciliation, text=text, variable=self._date_by, value=value).pack(
                side="left", padx=(0, px(10)))

        actions = ttk.Frame(page)
        actions.pack(fill="x")
        self.run_btn = ttk.Button(actions, text="Запустить анализ", command=self._start_analysis)
        self.run_btn.pack(side="left")
        self.dash_btn = ttk.Button(actions, text="Открыть дашборд", command=self._start_dashboard)
        self.dash_btn.pack(side="left", padx=px(8))
        self._build_result(page)

    def _build_result(self, page: ttk.Frame) -> None:
        """Создаёт компактную сводку результатов анализа."""
        self._result = ttk.LabelFrame(page, text="Итоги анализа", padding=px(8))
        self._recon_bar = ttk.Label(self._result, wraplength=px(625))
        self._recon_bar.grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, px(5)))
        self._kpi = {}
        labels = (("crm", "Выручка CRM в периметре, тыс. ₽"), ("external", "Внешние доходы, тыс. ₽"),
                  ("grand", "Сопоставимо с бухгалтерией, тыс. ₽"), ("dev", "Отклонение от бухгалтерии"))
        for row, (key, caption) in enumerate(labels, start=1):
            ttk.Label(self._result, text=caption).grid(row=row, column=0, sticky="w", padx=(0, px(12)))
            value = ttk.Label(self._result, text="—", style="Strong.TLabel")
            value.grid(row=row, column=1, sticky="e")
            self._kpi[key] = value

    def _show_result(self, result):
        from analytics import RECON_BAD_PCT, RECON_WARN_PCT, recon_verdict

        pct = result.get("deviation_pct")
        grand = result.get("grand_total", 0)
        verified = result.get("verified_total", 0)
        by = "по дате оплаты" if result.get("date_by") == "payment" else "по дате заказа"

        if pct is None or verified <= 0:
            self._recon_bar.configure(style="info.TLabel", text=f"Сопоставимо с бухгалтерией: {_fmt_k(grand)} тыс. ₽. "
                                        "Сверка с бухгалтерией не применима — подробности в журнале.")
        else:
            kind = "ok" if abs(pct) < RECON_WARN_PCT else "warn" if abs(pct) < RECON_BAD_PCT else "err"
            self._recon_bar.configure(style=f"{kind}.TLabel", text=f"Сверка {by}: сопоставимо с бухгалтерией {_fmt_k(grand)} тыс. ₽ · "
                                      f"бухгалтерия {_fmt_k(verified)} тыс. ₽ · "
                                      f"{pct:+.2f}% — {recon_verdict(pct)}")

        self._kpi["crm"].configure(text=_fmt_k(result.get("crm_total", 0)))
        self._kpi["external"].configure(text=_fmt_k(result.get("full_external_total", 0)))
        self._kpi["grand"].configure(text=_fmt_k(grand))
        if pct is None:
            self._kpi["dev"].configure(text="—", foreground=T["text2"])
        else:
            color = T["ok"] if abs(pct) < RECON_WARN_PCT else T["warn"] if abs(pct) < RECON_BAD_PCT else T["err"]
            self._kpi["dev"].configure(text=f"{pct:+.2f}%", foreground=color)
        if not self._result.winfo_manager():
            self._result.pack(fill="x", pady=(px(10), 0))

    def _browse_input(self):
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
        if path:
            self.input_var.set(path)
            self._cfg["last_input"] = path
            if not self.output_dir_var.get():
                self.output_dir_var.set(os.path.dirname(path))
                self._cfg["last_output_dir"] = os.path.dirname(path)
            save_config(self._cfg)

    def _browse_output(self):
        path = filedialog.askdirectory()
        if path:
            self.output_dir_var.set(path)
            self._cfg["last_output_dir"] = path
            save_config(self._cfg)

    def _start_analysis(self):
        inp = self.input_var.get().strip()
        out = self.output_dir_var.get().strip()
        if not inp:
            messagebox.showwarning("", "Выберите файл выгрузки CRM.", parent=self)
            return
        if not out:
            messagebox.showwarning("", "Укажите папку для отчёта.", parent=self)
            return
        out_path = os.path.join(out, f"аналитика_заказов_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        plan = self._get_plan_rub()
        date_by = self._date_by.get()  # Tk-переменную читаем в главном потоке
        step = [0]

        def log(msg):
            lo = msg.lower()
            for kw, n in self.STEPS.items():
                if kw in lo and n > step[0]:
                    step[0] = n
                    self._ui(self._set_progress, n / len(self.STEPS) * 100)
                    break
            self._log(msg)

        def work():
            log(f"Файл: {os.path.basename(inp)}")
            from analytics import run_analytics

            result = run_analytics(inp, out_path, log=log, manager_plan=plan, date_by=date_by,
                                   verified_path=VERIFIED_PATH, external_path=EXTERNAL_INCOME_PATH)
            self._ui(self._show_result, result)
            self._ui(self._report_ready, result.get("output_path", out_path), "Отчёт готов")

        self._run_task(self.run_btn, "Выполняется…", work, determinate=True)

    def _start_dashboard(self):
        inp = self.input_var.get().strip()
        if not inp:
            messagebox.showwarning("", "Выберите файл выгрузки CRM.", parent=self)
            return

        def work():
            from dashboard import generate_dashboard

            path = generate_dashboard(inp, log=self._log)
            self._ui(self._report_ready, path, "Дашборд открыт")

        self._run_task(self.dash_btn, "Готовлю…", work)

    # ============================================================
    # СТРАНИЦА: СРАВНЕНИЕ
    # ============================================================
    def _build_page_compare(self) -> None:
        """Размещает параметры двух сравниваемых периодов."""
        page = self._pages["compare"]
        self.cmp_path_a, self.cmp_path_b = tk.StringVar(), tk.StringVar()
        self.cmp_label_a = tk.StringVar(value="Период А")
        self.cmp_label_b = tk.StringVar(value="Период Б")
        self.cmp_output_dir = tk.StringVar(value=self._cfg.get("last_output_dir", ""))

        for title, path_var, label_var in (("Период А", self.cmp_path_a, self.cmp_label_a),
                                           ("Период Б", self.cmp_path_b, self.cmp_label_b)):
            group = ttk.LabelFrame(page, text=title, padding=px(8))
            group.pack(fill="x", pady=(0, px(6)))
            self._path_row(group, 0, "Файл CRM", path_var, lambda v=path_var: self._browse_cmp(v))
            ttk.Label(group, text="Подпись").grid(row=1, column=0, sticky="w")
            ttk.Entry(group, textvariable=label_var).grid(row=1, column=1, sticky="ew", pady=px(3))

        output = ttk.Frame(page)
        output.pack(fill="x", pady=(px(4), px(6)))
        self._path_row(output, 0, "Папка отчёта", self.cmp_output_dir, self._browse_cmp_output)
        self.cmp_run_btn = ttk.Button(page, text="Сравнить", command=self._start_comparison)
        self.cmp_run_btn.pack(anchor="w")

    def _browse_cmp(self, var):
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
        if path:
            var.set(path)
            if not self.cmp_output_dir.get():
                self.cmp_output_dir.set(os.path.dirname(path))

    def _browse_cmp_output(self):
        path = filedialog.askdirectory()
        if path:
            self.cmp_output_dir.set(path)

    def _start_comparison(self):
        pa, pb = self.cmp_path_a.get().strip(), self.cmp_path_b.get().strip()
        od = self.cmp_output_dir.get().strip()
        la, lb = self.cmp_label_a.get().strip(), self.cmp_label_b.get().strip()
        for value, msg in ((pa, "Выберите файл периода А."), (pb, "Выберите файл периода Б."),
                           (od, "Укажите папку для отчёта.")):
            if not value:
                messagebox.showwarning("", msg, parent=self)
                return
        out_path = os.path.join(od, f"сравнение_{datetime.now():%Y%m%d_%H%M%S}.xlsx")

        def work():
            self._log(f"Сравниваю «{la or 'Период А'}» и «{lb or 'Период Б'}»")
            from comparison import run_comparison

            run_comparison(pa, pb, out_path, la, lb, log=self._log)
            self._ui(self._report_ready, out_path, "Сравнение готово")

        self._run_task(self.cmp_run_btn, "Выполняется…", work)

    # ============================================================
    # СТРАНИЦА: ПЛАНЫ МЕНЕДЖЕРОВ
    # ============================================================
    def _build_page_plan(self) -> None:
        """Показывает планы в одной таблице с полем для выбранной строки."""
        page = self._pages["plan"]
        actions = ttk.Frame(page)
        actions.pack(fill="x", pady=(0, px(8)))
        self._new_mgr = tk.StringVar()
        ttk.Label(actions, text="Новый менеджер").pack(side="left", padx=(0, px(6)))
        name_entry = ttk.Entry(actions, textvariable=self._new_mgr, width=27)
        name_entry.pack(side="left", padx=(0, px(6)))
        name_entry.bind("<Return>", lambda _: self._add_manager_ui())
        ttk.Button(actions, text="Добавить", command=self._add_manager_ui).pack(side="left")

        editor = ttk.Frame(page)
        editor.pack(fill="x", side="bottom", pady=(px(8), 0))
        ttk.Label(editor, text="План выбранного менеджера, тыс. ₽").pack(side="left", padx=(0, px(6)))
        self._plan_value = tk.StringVar()
        self._plan_entry = ttk.Entry(editor, textvariable=self._plan_value, width=15, state="disabled")
        self._plan_entry.pack(side="left")
        self._plan_value.trace_add("write", self._edit_plan)

        tree = self._plan_table = ttk.Treeview(page, columns=("plan",), selectmode="browse", height=7)
        tree.heading("#0", text="Менеджер", anchor="w")
        tree.heading("plan", text="План, тыс. ₽", anchor="e")
        tree.column("plan", width=px(145), stretch=False, anchor="e")
        scrollbar = ttk.Scrollbar(page, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        tree.pack(fill="both", expand=True)
        tree.bind("<<TreeviewSelect>>", self._select_plan)
        tree.bind("<Double-1>", self._focus_plan_entry)
        tree.bind("<Return>", self._focus_plan_entry)

        saved = self._cfg.get("manager_plan", {})
        if not isinstance(saved, dict):
            saved = {}
        for name in dict.fromkeys((*DEFAULT_MANAGERS, *saved)):
            if name and name not in FORMER_MANAGERS:
                self._add_plan_row(name, str(saved.get(name, "")))

    def _add_plan_row(self, name: str, value: str = "") -> None:
        """Добавляет менеджера в модель и таблицу."""
        self._plans[name] = value
        self._plan_table.insert("", "end", iid=name, text=name, values=(value,))

    def _select_plan(self, _event: tk.Event | None = None) -> None:
        """Загружает план выбранного менеджера в поле редактирования."""
        selection = self._plan_table.selection()
        self._selected_manager = None
        self._plan_value.set(self._plans[selection[0]] if selection else "")
        self._selected_manager = selection[0] if selection else None
        self._plan_entry.configure(state="normal" if selection else "disabled")

    def _edit_plan(self, *_: str) -> None:
        """Отражает ввод в строке таблицы и планирует сохранение."""
        name = self._selected_manager
        if name is None:
            return
        value = self._plan_value.get()
        self._plans[name] = value
        self._plan_table.set(name, "plan", value)
        self._schedule_plan_save()

    def _focus_plan_entry(self, _event: tk.Event | None = None) -> None:
        """Переводит фокус в поле редактирования выбранной строки."""
        self._select_plan()
        if self._selected_manager is not None:
            self._plan_entry.focus_set()
            self._plan_entry.selection_range(0, "end")

    def _add_manager_ui(self) -> None:
        """Добавляет нового менеджера и открывает его план для ввода."""
        name = self._new_mgr.get().strip()
        if not name:
            return
        if name in FORMER_MANAGERS:
            messagebox.showinfo("Планы", f"«{name}» исключена из списка менеджеров.", parent=self)
            return
        if name in self._plans:
            messagebox.showinfo("Планы", f"«{name}» уже есть.", parent=self)
            return
        self._add_plan_row(name)
        self._new_mgr.set("")
        self._plan_table.selection_set(name)
        self._plan_table.focus(name)
        self._plan_table.see(name)
        self._focus_plan_entry()

    def _schedule_plan_save(self) -> None:
        """Сохраняет планы через полсекунды после последнего изменения."""
        if self._plan_job is not None:
            self.after_cancel(self._plan_job)
        self._plan_job = self.after(500, self._save_plans)

    def _save_plans(self) -> None:
        """Сохраняет непустые планы в прежнем формате настроек."""
        self._plan_job = None
        self._cfg["manager_plan"] = {name: value.strip() for name, value in self._plans.items() if value.strip()}
        save_config(self._cfg)

    def _get_plan_rub(self) -> dict[str, float] | None:
        """Переводит сохранённые в тысячах планы в рубли для анализа."""
        result = {}
        for name, value in self._plans.items():
            value = value.strip().replace(",", ".").replace(" ", "").replace("\xa0", "")
            if value:
                try:
                    result[name] = float(value) * 1000
                except ValueError:
                    pass
        return result or None

    def _build_page_data(self) -> None:
        """Добавляет кнопки редакторов справочников и подписи к файлам."""
        page = self._pages["data"]
        items = (
            ("verified", "Верифицированные цифры", self._open_verified_editor, "verified_figures_editor"),
            ("external", "Внешние доходы", self._open_external_editor, "external_income_editor"),
            ("import", "Импорт «Доходы ГГГГ.xlsx»", self._open_dohody_import, "dohody_import_dialog"),
            ("aliases", "Алиасы клиентов", self._open_aliases_editor, "client_aliases_editor"),
        )
        self._data_rows = {}
        page.columnconfigure(1, weight=1)
        for row, (key, title, action, module) in enumerate(items):
            if find_spec(module) is None:
                continue
            ttk.Button(page, text=title, command=action).grid(row=row, column=0, sticky="ew", pady=px(4))
            caption = ttk.Label(page, wraplength=px(390))
            caption.grid(row=row, column=1, sticky="w", padx=(px(10), 0))
            self._data_rows[key] = caption

    def _refresh_data_page(self) -> None:
        """Объединяет повторные запросы и читает справочники вне потока Tk."""
        if self._data_refresh_running:
            self._data_refresh_pending = True
            return
        self._data_refresh_running = True

        def read() -> None:
            self._ui(self._show_data_captions, _data_captions())

        threading.Thread(target=read, daemon=True).start()

    def _show_data_captions(self, captions: dict[str, str]) -> None:
        """Обновляет подписи и обрабатывает запрос, поступивший во время чтения."""
        self._data_refresh_running = False
        if self._data_refresh_pending:
            self._data_refresh_pending = False
            self._refresh_data_page()
            return
        for key, lbl in self._data_rows.items():
            lbl.configure(text=captions.get(key, "Файл не найден"))

    def _open_data_dialog(self, module_name: str, class_name: str, path: str) -> None:
        """Загружает окно по запросу и обновляет подписи после его закрытия."""
        try:
            dialog_class = getattr(import_module(module_name), class_name)
        except ImportError as error:
            messagebox.showerror("Ошибка", str(error), parent=self)
            return
        dialog = dialog_class(self, path)
        if dialog is not None and dialog.winfo_exists():
            self.wait_window(dialog)
        self._refresh_data_page()

    def _open_external_editor(self):
        if not os.path.exists(EXTERNAL_INCOME_PATH):
            messagebox.showerror("Нет файла", f"Файл не найден:\n{EXTERNAL_INCOME_PATH}", parent=self)
            return
        self._open_data_dialog("external_income_editor", "ExternalIncomeEditor", EXTERNAL_INCOME_PATH)

    def _open_dohody_import(self):
        self._open_data_dialog("dohody_import_dialog", "DohodyImportDialog", EXTERNAL_INCOME_PATH)

    def _open_aliases_editor(self):
        if not os.path.exists(ALIASES_PATH):
            save_json_default(ALIASES_PATH, {"_описание": "Правила нормализации клиентов.", "groups": []})
        self._open_data_dialog("client_aliases_editor", "ClientAliasesEditor", ALIASES_PATH)

    def _open_verified_editor(self):
        if not os.path.exists(VERIFIED_PATH):
            save_json_default(VERIFIED_PATH, DEFAULT_VERIFIED)
        self._open_data_dialog("verified_figures_editor", "VerifiedFiguresEditor", VERIFIED_PATH)


def save_json_default(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        messagebox.showerror("Ошибка", str(e))


ui.enable_dpi_awareness()

if __name__ == "__main__":
    App().mainloop()
