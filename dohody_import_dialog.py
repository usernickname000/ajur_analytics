# ============================================================
# dohody_import_dialog.py — GUI для импорта "Доходы ГГГГ.xlsx"
# Открывается как модальное окно из основного app.py.
# Логика разбора/записи — в dohody_import.py, здесь только GUI.
# ============================================================

import os
import threading
import tkinter as tk
from queue import Empty, Queue
from tkinter import filedialog, messagebox, ttk

import dohody_import as di
import ui_theme as ui
from ui_theme import px


class DohodyImportDialog(ui.Dialog):
    """
    Выбрать файл → посмотреть отчёт (что распознано, что нет, где
    расхождения/выбросы) → применить (запись в external_income.json).
    Ничего не пишется без явного нажатия «Применить».
    """

    def __init__(self, parent, external_json_path, **_):
        self.external_json_path = external_json_path
        self.parsed = None
        self.xlsx_path = None
        self._parse_job: str | None = None
        super().__init__(parent, "Импорт «Доходы ГГГГ.xlsx»",
                         "Статьи, которых нет в CRM, будут записаны в external_income.json. "
                         "Статьи из CRM (реклама, IC-доходы) только показываются для сверки.",
                         size=(900, 660), minsize=(700, 480))
        self._build_ui()
        self.show_modal(parent)

    def _build_ui(self):
        pick = ttk.Frame(self.body)
        pick.pack(fill='x', pady=(0, px(12)))
        self.path_var = tk.StringVar(value="Файл не выбран")
        ttk.Entry(pick, textvariable=self.path_var, state='readonly').pack(side='left', fill='x', expand=True)
        self.pick_btn = ttk.Button(pick, text="Выбрать файл…", command=self._pick_file)
        self.pick_btn.pack(side='left', padx=(px(8), 0))

        body = ttk.Frame(self.body)
        body.pack(fill='both', expand=True)
        self.report_box = tk.Text(body, wrap='word', font='TkFixedFont', padx=px(6), pady=px(4))
        sb = ttk.Scrollbar(body, orient='vertical', command=self.report_box.yview)
        self.report_box.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        self.report_box.pack(side='left', fill='both', expand=True)
        self._set_report("Выберите файл «Доходы ГГГГ.xlsx», чтобы увидеть отчёт.")

        self.hint.configure(text="Сначала отчёт, запись — только по «Применить»")
        self.add_button("Закрыть", self.destroy)
        self.apply_btn = self.add_button("Применить", self._apply)
        self.apply_btn.state(['disabled'])

    def _set_report(self, text):
        self.report_box.configure(state='normal')
        self.report_box.delete('1.0', 'end')
        self.report_box.insert('1.0', text)
        self.report_box.configure(state='disabled')

    def _pick_file(self) -> None:
        """Показывает диалог выбора и запускает чтение Excel в фоне."""
        path = filedialog.askopenfilename(
            parent=self, title="Выберите файл Доходы ГГГГ.xlsx",
            filetypes=[("Excel файлы", "*.xlsx"), ("Все файлы", "*.*")])
        if not path:
            return
        self.xlsx_path = path
        self.path_var.set(path)
        self.parsed = None
        self.pick_btn.state(['disabled'])
        self.apply_btn.state(['disabled'])
        self._set_report("Читаю файл…")
        results: Queue[tuple[di.ParsedWorkbook | None, str]] = Queue()

        def parse() -> None:
            try:
                parsed = di.parse_workbook(path)
                results.put((parsed, di.generate_report(parsed)))
            except Exception as error:
                results.put((None, str(error)))

        threading.Thread(target=parse, daemon=True).start()
        self._parse_job = self.after(50, self._show_preview, results)

    def _show_preview(self, results: Queue[tuple[di.ParsedWorkbook | None, str]]) -> None:
        """Применяет результат чтения в потоке Tk."""
        try:
            self.parsed, report = results.get_nowait()
        except Empty:
            self._parse_job = self.after(50, self._show_preview, results)
            return
        self._parse_job = None
        self.pick_btn.state(['!disabled'])
        if self.parsed is None:
            self._set_report(f"Не удалось разобрать файл:\n{report}")
            messagebox.showerror("Ошибка разбора файла", report, parent=self)
            return
        self._set_report(report)
        self.apply_btn.state(['!disabled'])

    def destroy(self) -> None:
        """Отменяет проверку результата при закрытии окна импорта."""
        if self._parse_job is not None:
            self.after_cancel(self._parse_job)
            self._parse_job = None
        super().destroy()

    def _apply(self):
        if self.parsed is None:
            return
        year = self.parsed.year
        if not messagebox.askyesno(
            "Подтверждение",
            f"Записать статьи за {year} год в external_income.json?\n\n"
            "Если сейчас в файле другой отчётный год — он будет сохранён "
            f"как резервная копия, а активным станет {year} год "
            "(сработает при следующем запуске анализа).", parent=self):
            return
        try:
            report = di.apply_to_external_income(self.external_json_path, self.parsed)
        except Exception as e:
            messagebox.showerror("Ошибка записи", str(e), parent=self)
            return
        messagebox.showinfo("Готово", "external_income.json обновлён:\n\n" + report, parent=self)
        self._set_report(di.generate_report(self.parsed) + "\n\n── Применено ──\n" + report)
        self.apply_btn.state(['disabled'])


if __name__ == '__main__':
    root = tk.Tk()
    ui.init(root)
    root.withdraw()
    DohodyImportDialog(root, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'external_income.json'))
    root.mainloop()
