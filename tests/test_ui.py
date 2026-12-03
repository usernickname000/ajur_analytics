"""Проверки навигации и очереди интерфейса без создания окна Tk."""

import unittest
from queue import Queue
from unittest.mock import Mock

from app import App


class InterfaceTests(unittest.TestCase):
    def test_only_data_tab_requests_reference_refresh(self) -> None:
        window = Mock(_pages={"data": ".tabs.data"})
        window._notebook.select.return_value = ".tabs.analysis"
        App._on_tab_changed(window, Mock())
        window._refresh_data_page.assert_not_called()
        window._notebook.select.return_value = ".tabs.data"
        App._on_tab_changed(window, Mock())
        window._refresh_data_page.assert_called_once_with()

    def test_error_in_callback_does_not_stop_the_queue(self) -> None:
        window = Mock(_ui_queue=Queue(), _drain_ui_queue=Mock())
        failed_callback = Mock(side_effect=RuntimeError("callback error"))
        next_callback = Mock()
        window._ui_queue.put((failed_callback, ()))
        window._ui_queue.put((next_callback, ("report ready",)))

        App._drain_ui_queue(window)

        window.report_callback_exception.assert_called_once()
        next_callback.assert_called_once_with("report ready")
        window.after.assert_called_once_with(50, window._drain_ui_queue)

    def test_editing_selected_manager_preserves_other_saved_plans(self) -> None:
        window = Mock(_plans={"Анна": "1 234,5", "Борис": "1"}, _selected_manager="Борис")
        window._plan_value.get.return_value = "25,5"

        App._edit_plan(window)

        self.assertEqual(App._get_plan_rub(window), {"Анна": 1_234_500, "Борис": 25_500})
        window._plan_table.set.assert_called_once_with("Борис", "plan", "25,5")
        window._schedule_plan_save.assert_called_once_with()
