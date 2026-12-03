"""Стандартная тема ttk и общий каркас модальных окон."""

import ctypes
import tkinter as tk
from collections.abc import Callable
from tkinter import font, ttk

T = {
    "text": "#1B1B1B", "text2": "#515151", "accent": "#9E460A",
    "ok": "#0F6B36", "warn": "#815100", "err": "#A12622", "info": "#244D6C",
}
_scale = 1.0


def px(value: int) -> int:
    """Масштабирует размеры окна и отступы для текущего DPI."""
    return round(value * _scale)


def enable_dpi_awareness() -> None:
    """Включает DPI-масштабирование до создания окна на Windows."""
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except (AttributeError, OSError):
        pass


def init(root: tk.Tk) -> None:
    """Выбирает системную тему Windows и оформляет служебные подписи."""
    global _scale
    _scale = root.winfo_fpixels('1i') / 96
    style = ttk.Style(root)
    if 'vista' in style.theme_names():
        style.theme_use('vista')
    default_font = font.nametofont('TkDefaultFont', root=root).actual()
    style.configure('Strong.TLabel', font=(default_font['family'], default_font['size'], 'bold'))
    for kind in ('ok', 'warn', 'err', 'info'):
        style.configure(f'{kind}.TLabel', foreground=T[kind])


class Dialog(tk.Toplevel):
    """Модальное окно с краткой подсказкой и стандартными кнопками."""

    def __init__(self, parent: tk.Misc, title: str, subtitle: str = "",
                 size: tuple[int, int] = (640, 480), minsize: tuple[int, int] | None = None):
        super().__init__(parent)
        self.withdraw()
        self.title(title)
        self.geometry(f'{px(size[0])}x{px(size[1])}')
        if minsize:
            self.minsize(px(minsize[0]), px(minsize[1]))
        self._footer_inner = ttk.Frame(self, padding=(px(12), 0, px(12), px(12)))
        self._footer_inner.pack(fill='x', side='bottom')
        self.hint = ttk.Label(self._footer_inner)
        self.hint.pack(side='left')
        self.body = ttk.Frame(self, padding=px(12))
        self.body.pack(fill='both', expand=True)
        if subtitle:
            ttk.Label(self.body, text=subtitle, wraplength=px(size[0] - 30)).pack(
                fill='x', pady=(0, px(10)))
        self.bind('<Escape>', lambda _: self.destroy())

    def add_button(self, text: str, command: Callable[[], None]) -> ttk.Button:
        """Добавляет действие в нижнюю строку окна."""
        button = ttk.Button(self._footer_inner, text=text, command=command)
        button.pack(side='right', padx=(px(8), 0))
        return button

    def show_modal(self, parent: tk.Misc) -> None:
        """Показывает диалог и передаёт ему фокус после появления окна."""
        if parent.winfo_viewable():
            self.transient(parent)
        self.bind('<Map>', self._activate)
        self.deiconify()

    def _activate(self, event: tk.Event) -> None:
        """Берёт захват ввода после отображения окна."""
        if event.widget is self:
            self.unbind('<Map>')
            self.grab_set()
            self.focus_set()
