"""Exercise desktop navigation and workspace layout."""

import tkinter as tk
from contextlib import contextmanager
from unittest.mock import patch

import customtkinter as ctk
import pytest

from excel_splitter.gui.main_window import ExcelSplitterApp


@contextmanager
def launch_app():
    try:
        window = ExcelSplitterApp()
    except tk.TclError as exc:
        pytest.skip(f"Tk display unavailable: {exc}")
    try:
        window.update_idletasks()
        yield window
    finally:
        window.destroy()


def invoke_menu(button, label):
    menu = button.nametowidget(button.cget("menu"))
    menu.invoke(label)


def test_settings_persist_and_keep_group_selection():
    appearance_at_close = []

    def change_settings(dialog):
        def remember_appearance(event):
            if event.widget is dialog:
                appearance_at_close.append(ctk.get_appearance_mode())

        dialog.bind("<Destroy>", remember_appearance)
        dialog.appearance_var.set("Dark")
        dialog.page_size_var.set("25")
        dialog.save_button.invoke()

    groups = {(f"Group {index:02d}",): [(index,)] for index in range(60)}
    with launch_app() as app:
        app.groups = groups
        app._render_groups()
        app.group_checkboxes[("Group 00",)].toggle()
        with patch.object(app, "wait_window", side_effect=change_settings):
            invoke_menu(app.settings_button, "Preferences…")
        assert appearance_at_close == ["Light"]
        assert ctk.get_appearance_mode() == "Dark"
        assert len(app.group_checkboxes) == 25
        assert ("Group 00",) not in app.selected_group_keys
        app._change_group_page(1)
        assert next(iter(app.group_checkboxes)) == ("Group 25",)

    with launch_app() as relaunched:
        relaunched.groups = groups
        relaunched._render_groups()
        assert len(relaunched.group_checkboxes) == 25
        assert ctk.get_appearance_mode() == "Dark"


@pytest.mark.parametrize(("label", "url"), [
    ("GitHub repository", "https://github.com/jaesmade/Python-Excel-Workbook-Separator-Uniter"),
    ("Version history", "https://github.com/jaesmade/Python-Excel-Workbook-Separator-Uniter/releases"),
    ("Submit an issue", "https://github.com/jaesmade/Python-Excel-Workbook-Separator-Uniter/issues"),
])
def test_help_menu_opens_project_links(label, url):
    with launch_app() as app, patch("webbrowser.open_new_tab", return_value=True) as browser:
        invoke_menu(app.help_button, label)

    browser.assert_called_once_with(url)


@pytest.mark.parametrize(("button", "label", "title"), [
    ("help_button", "Quick start", "Excel Arranger Help"),
    ("settings_button", "Saved spellings…", "Saved spellings"),
])
def test_menu_opens_dialog(button, label, title):
    def check_dialog(dialog):
        assert dialog.title() == title
        dialog.destroy()

    with launch_app() as app, patch.object(app, "wait_window", side_effect=check_dialog) as wait:
        invoke_menu(getattr(app, button), label)
        wait.assert_called_once()


def test_adding_group_columns_keeps_list_scroll_position():
    with launch_app() as app:
        canvas = app.group_columns_frame.master
        top = canvas.canvasy(0)

        for _ in range(4):
            app.add_column_button.invoke()
            app.update()
            assert canvas.canvasy(0) == top
        assert len(app.group_column_controls) == 5

        canvas.yview_scroll(1, "pages")
        scrolled_position = canvas.canvasy(0)
        assert scrolled_position > top

        app.add_column_button.invoke()
        app.update()
        assert canvas.canvasy(0) == scrolled_position


def test_review_tools_fit_at_minimum_window_size():
    with launch_app() as app:
        width, height = app.wm_minsize()
        app.wm_geometry(f"{width}x{height}")
        app.update()
        review_button = next(
            widget for panel in app.winfo_children() for widget in panel.winfo_children()
            if isinstance(widget, ctk.CTkButton) and widget.cget("text") == "Review duplicate records"
        )
        panel_bottom = review_button.master.winfo_rooty() + review_button.master.winfo_height()
        button_bottom = review_button.winfo_rooty() + review_button.winfo_height()
        assert button_bottom <= panel_bottom


def test_long_group_names_wrap_at_minimum_window_size():
    with launch_app() as app:
        width, height = app.wm_minsize()
        app.wm_geometry(f"{width}x{height}")
        short = ("Operations",)
        long = ("Operations", "National Customer Experience and Change Management", "Senior Administrator", "North")
        app.groups = {short: [(1,)], long: [(2,)]}
        app._render_groups()
        app.update()
        assert app.group_checkboxes[long].winfo_height() > app.group_checkboxes[short].winfo_height()
