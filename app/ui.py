"""Окно приложения (tkinter)."""

from __future__ import annotations

import os
import queue
import re
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import __version__
from .config import Settings
from .tree_check_icons import build_native_images, restore_app_focus
from .csv_loader import CsvFormatError, FIELD_TITLES as WORKER_FIELD_TITLES, Worker, load_workers
from .doc_kinds import kinds_from_flags
from .employers import (FIELD_TITLES, LABOR_FORM_FIELDS, ORG_KIND_IP,
                        ORG_KIND_LABELS, ORG_KIND_OOO, Employer, EmployerStore, employer_field_title,
                        field_digit_length, has_requisites, normalize_name_short, parse_requisites,
                        validate_employer_input)
from .generator import GenerationReport, WorkerResult, generate, generation_error_message

FORM_FIELDS = ["name_short", "inn", "ogrn", "okved", "address", "bank"]
ORG_KIND_UI_VALUES = tuple(ORG_KIND_LABELS.values())
ORG_UI_TO_KIND = {label: key for key, label in ORG_KIND_LABELS.items()}
ORG_KIND_TO_UI = ORG_KIND_LABELS
ACCENT, ACCENT_ACTIVE = "#fca30c", "#e8940a"
STATUS_NO_WORKERS = "Загрузите файл из ЗУП в Excel формате и отметьте работников"
SURFACE = "#ffffff"
CHROME = "#f3f4f6"
# Ниже этих размеров окно не ужимается — видны все кнопки нижних панелей вкладок.
MIN_WINDOW_WIDTH = 920
MIN_WINDOW_HEIGHT = 700

# Коды клавиш Windows (не зависят от раскладки): Ctrl+V/C/X/A работают и в русской раскладке
_CTRL_ACTIONS = {86: "<<Paste>>", 67: "<<Copy>>", 88: "<<Cut>>", 65: "<<SelectAll>>"}
# какие поля содержат только цифры: при вставке лишние символы (пробелы, «ИНН:») отбрасываются
FIELD_KINDS = {
    "inn": "digits",
    "ogrn": "digits",
    "okved": "okved",
    "kpp": "digits",
    "settlement_account": "digits",
    "bik": "digits",
    "corr_account": "digits",
    "ogrip_issue_date": "date",
}


def clean_pasted(text: str, kind: str = "text") -> str:
    """Подготавливает вставляемый текст: одна строка, без лишних пробелов и переносов."""
    text = " ".join(text.split())
    if kind == "digits":
        return re.sub(r"\D", "", text)
    if kind == "okved":
        return re.sub(r"[^\d.]", "", text)
    if kind == "date":
        return re.sub(r"[^\d./\-]", "", text.replace(" ", ""))
    return text


def install_digit_key_filter(
    entry: ttk.Entry,
    master: tk.Misc,
    *,
    max_len: int | None = None,
    max_len_func=None,
) -> None:
    def ok(proposed: str) -> bool:
        if not (proposed.isdigit() or proposed == ""):
            return False
        limit = max_len_func() if max_len_func is not None else max_len
        return limit is None or len(proposed) <= limit

    entry.config(validate="key", validatecommand=(master.register(ok), "%P"))


def install_date_key_filter(entry: ttk.Entry, master: tk.Misc) -> None:
    def ok(proposed: str) -> bool:
        return proposed == "" or bool(re.fullmatch(r"[\d./\-]+", proposed))

    entry.config(validate="key", validatecommand=(master.register(ok), "%P"))


def looks_like_requisites_block(text: str) -> bool:
    return (
        len(text) > 60
        and bool(re.search(r"ИНН", text, re.I))
        and bool(re.search(r"ОГРН", text, re.I))
    )


def install_clipboard(entry: ttk.Entry, kind: str = "text", on_block=None) -> None:
    """Вставка/копирование в поле: Ctrl+V/C/X/A в любой раскладке, меню по правой кнопке мыши.

    on_block(text) вызывается, если в буфере целая карточка реквизитов; вернет True - вставка обработана.
    """
    def select_all(_event=None):
        entry.selection_range(0, "end")
        entry.icursor("end")
        return "break"

    def paste(_event=None):
        try:
            raw = entry.clipboard_get()
        except tk.TclError:  # буфер пуст или там не текст
            return "break"
        if on_block and looks_like_requisites_block(raw) and on_block(raw):
            return "break"
        text = clean_pasted(raw, kind)
        if text:
            try:
                entry.delete("sel.first", "sel.last")
            except tk.TclError:
                pass
            entry.insert("insert", text)
        return "break"

    def ctrl_key(event):
        action = _CTRL_ACTIONS.get(event.keycode)
        if action is None:
            return None
        if action == "<<SelectAll>>":
            return select_all()
        entry.event_generate(action)
        return "break"

    menu = tk.Menu(entry, tearoff=0)
    menu.add_command(label="Вырезать", command=lambda: entry.event_generate("<<Cut>>"))
    menu.add_command(label="Копировать", command=lambda: entry.event_generate("<<Copy>>"))
    menu.add_command(label="Вставить", command=paste)
    menu.add_separator()
    menu.add_command(label="Выделить все", command=select_all)

    def popup(event):
        entry.focus_set()
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    entry.bind("<<Paste>>", paste)
    entry.bind("<Control-KeyPress>", ctrl_key)
    entry.bind("<Button-3>", popup)


def install_clipboard_text(text: tk.Text) -> None:
    """Вставка/копирование в многострочном поле: Ctrl+V/C/X/A в любой раскладке."""

    def select_all(_event=None):
        text.tag_add("sel", "1.0", "end-1c")
        text.mark_set("insert", "end-1c")
        return "break"

    def paste(_event=None):
        try:
            raw = text.clipboard_get()
        except tk.TclError:
            return "break"
        content = "\n".join(
            line.rstrip() for line in raw.replace("\r\n", "\n").replace("\r", "\n").split("\n")
        ).strip("\n")
        if content:
            if text.tag_ranges("sel"):
                text.delete("sel.first", "sel.last")
            text.insert("insert", content)
        return "break"

    def ctrl_key(event):
        action = _CTRL_ACTIONS.get(event.keycode)
        if action is None:
            return None
        if action == "<<SelectAll>>":
            return select_all()
        if action == "<<Paste>>":
            return paste()
        text.event_generate(action)
        return "break"

    menu = tk.Menu(text, tearoff=0)
    menu.add_command(label="Вырезать", command=lambda: text.event_generate("<<Cut>>"))
    menu.add_command(label="Копировать", command=lambda: text.event_generate("<<Copy>>"))
    menu.add_command(label="Вставить", command=paste)
    menu.add_separator()
    menu.add_command(label="Выделить все", command=select_all)

    def popup(event):
        text.focus_set()
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    text.bind("<<Paste>>", paste)
    text.bind("<Control-KeyPress>", ctrl_key)
    text.bind("<Button-3>", popup)


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"PersonnelDocs — кадровые документы  v{__version__}")
        width = min(1060, self.winfo_screenwidth() - 60)
        height = min(840, self.winfo_screenheight() - 100)
        self.geometry(f"{width}x{height}+30+20")
        self.minsize(
            min(MIN_WINDOW_WIDTH, max(760, self.winfo_screenwidth() - 40)),
            min(MIN_WINDOW_HEIGHT, max(520, self.winfo_screenheight() - 80)),
        )

        self.settings = Settings.load()
        self.store = EmployerStore()
        self.current_id: str = ""            # id работодателя, который открыт в форме
        self.workers: list[Worker] = []
        self.checked: dict[str, bool] = {}   # iid строки таблицы -> отмечена ли
        self.last_report: GenerationReport | None = None
        self.events: queue.Queue = queue.Queue()
        self.busy = False
        self._job_edit: ttk.Entry | None = None
        self._job_edit_iid: str | None = None

        self.form_vars = {name: tk.StringVar() for name in FORM_FIELDS}
        self.labor_form_vars = {name: tk.StringVar() for name in LABOR_FORM_FIELDS}
        self.org_kind_var = tk.StringVar(value=ORG_KIND_TO_UI[ORG_KIND_OOO])
        self.employer_choice = tk.StringVar()
        self.csv_label = tk.StringVar(value="Файл не выбран")
        self.output_var = tk.StringVar(value=self.settings.output_dir)
        self.year_var = tk.BooleanVar(value=self.settings.use_current_year)
        self.overwrite_var = tk.BooleanVar(value=self.settings.overwrite)
        self.group_var = tk.BooleanVar(value=self.settings.group_by_employer_and_date)
        self.doc_processing_var = tk.BooleanVar(value=self.settings.doc_processing)
        self.doc_distribution_var = tk.BooleanVar(value=self.settings.doc_distribution)
        self.doc_labor_var = tk.BooleanVar(value=self.settings.doc_labor)
        self.contract_city_var = tk.StringVar(value=Employer().contract_city)
        self.status_var = tk.StringVar(value=STATUS_NO_WORKERS)

        self._build()
        self.bind("<Configure>", self._on_app_configure)
        self._refresh_employers(select_id=self.settings.last_employer_id)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._poll_events)

    # ------------------------------------------------------------------ построение окна

    def _ttk_check_indicator_size(self) -> int:
        """Размер как у TCheckbutton (без лишнего масштабирования — иначе обрезается в строке)."""
        self.update_idletasks()
        try:
            return max(13, int(ttk.Style().lookup("TCheckbutton", "indicatorsize")))
        except (ValueError, TypeError, tk.TclError):
            return 13

    @staticmethod
    def _vista_check_points(size: int) -> set[tuple[int, int]]:
        """Галочка в пропорциях индикатора Vista (~13px)."""
        pts: set[tuple[int, int]] = set()
        sx = max(1, round(size / 13))
        stroke = max(1, sx)
        short = [(4, 7), (5, 8), (6, 9), (7, 10)]
        long_ = [(7, 10), (8, 9), (9, 8), (10, 7), (11, 6), (12, 5)]
        for x, y in short + long_:
            for dx in range(-stroke // 2, stroke // 2 + stroke):
                for dy in range(-stroke // 2, stroke // 2 + stroke):
                    pts.add((min(size - 2, max(1, x * sx + dx)), min(size - 2, max(1, y * sx + dy))))
        return pts

    def _checkbutton_icon_colors(self) -> tuple[str, str]:
        cached = getattr(self, "_check_icon_colors", None)
        if cached is not None:
            return cached
        style = ttk.Style(self)
        cached = (
            self._photoimage_color(style.lookup("TCheckbutton", "bordercolor")) or "#8f8f8f",
            self._photoimage_color(style.lookup("TCheckbutton", "background")) or "#ffffff",
        )
        self._check_icon_colors = cached
        return cached

    def _make_tree_check_image(self, kind: str, size: int) -> tk.PhotoImage:
        border, inner = self._checkbutton_icon_colors()
        mark = "#000000"
        err = "#b91c1c"
        check_pts = self._vista_check_points(size)
        img = tk.PhotoImage(master=self, width=size, height=size)
        for y in range(size):
            for x in range(size):
                on_border = x < 1 or y < 1 or x >= size - 1 or y >= size - 1
                if on_border:
                    color = border
                elif kind == "on" and (x, y) in check_pts:
                    color = mark
                elif kind == "broken" and (
                    2 <= x <= size - 3 and 2 <= y <= size - 3
                    and (abs((x - 2) - (y - 2)) <= 1 or abs((x - (size - 3)) + (y - 2)) <= 1)
                ):
                    color = err
                else:
                    color = inner
                img.put(color, (x, y))
        return img

    def _photoimage_color(self, color: str) -> str:
        """PhotoImage.put не понимает системные имена вроде SystemWindow — только #rrggbb."""
        if not color:
            return "#ffffff"
        if color.startswith("#") and len(color) in (7, 9):
            return color
        try:
            r, g, b = self.winfo_rgb(color)
            return f"#{r >> 8:02x}{g >> 8:02x}{b >> 8:02x}"
        except tk.TclError:
            return "#ffffff"

    def setup_tree_checkboxes(self) -> None:
        style = ttk.Style(self)
        native = build_native_images(
            self, lambda size: self._make_tree_check_image("off", size),
        )
        if native:
            size = native["on"].width()
            raw = {
                "on": native["on"],
                "off": native["off"],
                "broken": self._make_tree_check_image("broken", size),
            }
        else:
            size = self._ttk_check_indicator_size()
            raw = {
                "on": self._make_tree_check_image("on", size),
                "off": self._make_tree_check_image("off", size),
                "broken": self._make_tree_check_image("broken", size),
            }
        img_h = max(raw["on"].height(), raw["off"].height())
        img_w = max(raw["on"].width(), raw["off"].width())
        col_w = max(28, img_w + 8)
        row_h = max(24, img_h + 4)
        style.layout("Workers.Treeview", style.layout("Treeview"))
        style.configure("Workers.Treeview", indent=0, rowheight=row_h)
        style.layout(
            "Workers.Treeview.Item",
            [(
                "Treeitem.padding",
                {
                    "sticky": "nswe",
                    "children": [
                        ("Treeitem.image", {"side": "left", "sticky": ""}),
                    ],
                },
            )],
        )
        self.tree.configure(style="Workers.Treeview")
        self._tree_check_images = raw
        self.tree.heading("#0", text="")
        self.tree.column("#0", width=col_w, minwidth=col_w, stretch=False, anchor="center")
        self.after_idle(lambda: restore_app_focus(self))

    def _tree_check_image_key(self, iid: str) -> str:
        worker = self.workers[int(iid)]
        if not worker.ok:
            return "broken"
        return "on" if self.checked.get(iid) else "off"

    def _update_tree_check_image(self, iid: str) -> None:
        self.tree.item(iid, image=self._tree_check_images[self._tree_check_image_key(iid)])

    def _on_app_configure(self, event: tk.Event) -> None:
        if event.widget is not self:
            return
        self.after_idle(self._sync_employer_scroll_width)
        self.after_idle(self._sync_out_scroll_width)

    def _shift_step(self, delta: int) -> None:
        tabs = self.notebook.tabs()
        index = self.notebook.index(self.notebook.select())
        self.notebook.select(tabs[max(0, min(len(tabs) - 1, index + delta))])

    def _on_step_changed(self, _event=None) -> None:
        index = self.notebook.index(self.notebook.select())
        if index == 0:
            self._sync_employer_scroll_width()
        elif index == 2:
            self._sync_out_scroll_width()

    def _setup_wizard_style(self) -> None:
        style = ttk.Style(self)
        tab_idle = "#e5e7eb"
        try:
            self.configure(bg=CHROME)
        except tk.TclError:
            pass
        style.configure("Wizard.TFrame", background=CHROME)
        style.configure("Wizard.TabBody.TFrame", background=SURFACE)
        style.configure("Wizard.Footer.TFrame", background=SURFACE, relief="flat")
        style.configure("Wizard.TNotebook", background=CHROME, borderwidth=0, tabmargins=[12, 8, 12, 0])
        style.configure(
            "Wizard.TNotebook.Tab",
            padding=(24, 12),
            font=("Segoe UI", 10),
            background=tab_idle,
        )
        style.map(
            "Wizard.TNotebook.Tab",
            background=[("selected", SURFACE), ("active", "#f9fafb")],
            expand=[("selected", [1, 1, 1, 0])],
        )
        style.configure("Wizard.TLabelframe", background=SURFACE, padding=12)
        style.configure("Wizard.TLabelframe.Label", background=SURFACE, font=("Segoe UI", 10))
        style.configure("Wizard.TLabel", background=SURFACE, font=("Segoe UI", 10))
        style.configure("Wizard.Heading.TLabel", background=SURFACE, font=("Segoe UI", 11, "bold"))
        style.configure("Wizard.Nav.TButton", padding=(12, 8), font=("Segoe UI", 10))
        style.configure("Wizard.Nav.Compact.TButton", padding=(10, 5), font=("Segoe UI", 9))
        style.configure(
            "Wizard.Primary.TButton",
            padding=(22, 10),
            font=("Segoe UI", 10, "bold"),
        )
        style.configure("Wizard.Primary.Compact.TButton", padding=(16, 7), font=("Segoe UI", 9, "bold"))
        btn_face = style.lookup("TButton", "background") or SURFACE
        for btn_style in (
            "TButton", "Wizard.Nav.TButton", "Wizard.Nav.Compact.TButton",
            "Wizard.Primary.TButton", "Wizard.Primary.Compact.TButton",
        ):
            style.map(btn_style, focuscolor=[("focus", btn_face), ("!focus", btn_face)])
        for name in ("TLabel", "TCheckbutton", "TRadiobutton", "TFrame"):
            style.configure(name, background=SURFACE)
        style.configure("TEntry", fieldbackground=SURFACE)
        style.configure("TCombobox", fieldbackground=SURFACE)
        self.notebook.configure(style="Wizard.TNotebook")
        for frame in (getattr(self, "tab_emp", None), getattr(self, "tab_wk", None), getattr(self, "tab_out", None)):
            if frame is not None:
                frame.configure(style="Wizard.TabBody.TFrame", padding=(20, 16))
        for footer in (getattr(self, "footer_emp", None), getattr(self, "footer_wk", None),
                       getattr(self, "footer_out", None)):
            if footer is not None:
                footer.configure(style="Wizard.Footer.TFrame", padding=(4, 14))
        for canvas in (getattr(self, "emp_canvas", None), getattr(self, "out_canvas", None)):
            if canvas is not None:
                try:
                    canvas.configure(background=SURFACE, highlightthickness=0, borderwidth=0)
                except tk.TclError:
                    pass

    def _sync_scroll_width(self, canvas: tk.Canvas, win_id: int) -> None:
        canvas.update_idletasks()
        canvas.configure(scrollregion=canvas.bbox("all"))
        canvas.itemconfigure(win_id, width=max(canvas.winfo_width(), 320))

    def _sync_employer_scroll_width(self) -> None:
        if hasattr(self, "emp_canvas") and hasattr(self, "_emp_canvas_win"):
            self._sync_scroll_width(self.emp_canvas, self._emp_canvas_win)

    def _sync_out_scroll_width(self) -> None:
        if hasattr(self, "out_canvas") and hasattr(self, "_out_canvas_win"):
            self._sync_scroll_width(self.out_canvas, self._out_canvas_win)

    def _disable_button_focus_rings(self) -> None:
        """Кнопки не участвуют в таб-навигации; убираем лишнюю обводку фокуса."""
        stack = [self]
        while stack:
            widget = stack.pop()
            for child in widget.winfo_children():
                stack.append(child)
                if isinstance(child, ttk.Button):
                    child.configure(takefocus=False)
                elif isinstance(child, tk.Button):
                    child.configure(takefocus=0, highlightthickness=0)

    def _bind_canvas_scroll(self, host: tk.Widget, canvas: tk.Canvas) -> None:
        def on_wheel(event: tk.Event) -> None:
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def on_enter(_event: tk.Event) -> None:
            canvas.bind_all("<MouseWheel>", on_wheel)

        def on_leave(_event: tk.Event) -> None:
            canvas.unbind_all("<MouseWheel>")

        host.bind("<Enter>", on_enter)
        host.bind("<Leave>", on_leave)

    def _bind_employer_scroll(self) -> None:
        self._bind_canvas_scroll(self.emp_scroll_host, self.emp_canvas)

    def _build(self) -> None:
        root = ttk.Frame(self, style="Wizard.TFrame")
        root.pack(fill="both", expand=True)

        status = ttk.Label(root, textvariable=self.status_var, relief="flat", anchor="w",
                           padding=(14, 8), background="#e5e7eb", font=("Segoe UI", 9))
        status.pack(fill="x", side="bottom")

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True, padx=14, pady=(12, 10))
        self.tab_emp = ttk.Frame(self.notebook, style="Wizard.TabBody.TFrame", padding=(20, 16))
        self.tab_wk = ttk.Frame(self.notebook, style="Wizard.TabBody.TFrame", padding=(20, 16))
        self.tab_out = ttk.Frame(self.notebook, style="Wizard.TabBody.TFrame", padding=(20, 16))
        tab_emp, tab_wk, tab_out = self.tab_emp, self.tab_wk, self.tab_out
        self.notebook.add(tab_emp, text="Работодатель")
        self.notebook.add(tab_wk, text="Работники")
        self.notebook.add(tab_out, text="Создание документов")
        self.notebook.bind("<<NotebookTabChanged>>", self._on_step_changed)

        self.footer_emp = ttk.Frame(tab_emp, style="Wizard.Footer.TFrame", padding=(0, 14))
        self.footer_emp.pack(side="bottom", fill="x")
        ttk.Separator(tab_emp, orient="horizontal").pack(side="bottom", fill="x", pady=(0, 4))
        ttk.Button(
            self.footer_emp, text="Далее →", style="Wizard.Primary.TButton",
            command=lambda: self._shift_step(1),
        ).pack(side="right")

        self.footer_wk = ttk.Frame(tab_wk, style="Wizard.Footer.TFrame", padding=(0, 14))
        self.footer_wk.pack(side="bottom", fill="x")
        ttk.Separator(tab_wk, orient="horizontal").pack(side="bottom", fill="x", pady=(0, 4))
        ttk.Button(self.footer_wk, text="← Назад", style="Wizard.Nav.TButton",
                   command=lambda: self._shift_step(-1)).pack(side="left")
        ttk.Button(self.footer_wk, text="Далее →", style="Wizard.Primary.TButton",
                   command=lambda: self._shift_step(1)).pack(side="right")

        self.footer_out = ttk.Frame(tab_out, style="Wizard.Footer.TFrame", padding=(0, 14))
        self.footer_out.pack(side="bottom", fill="x")
        ttk.Separator(tab_out, orient="horizontal").pack(side="bottom", fill="x", pady=(0, 4))
        _footer_gap = 12
        ttk.Button(self.footer_out, text="← Назад", style="Wizard.Nav.TButton",
                   command=lambda: self._shift_step(-1)).pack(side="left", padx=(0, _footer_gap))
        self.progress = ttk.Progressbar(self.footer_out, mode="determinate", length=240)
        self.progress.pack(side="left", fill="x", expand=True, padx=(0, _footer_gap))
        right_out = ttk.Frame(self.footer_out, style="Wizard.Footer.TFrame")
        right_out.pack(side="right")
        self.open_btn = tk.Button(
            right_out, text="Открыть папку", command=self._open_folder, state="disabled",
            font=("Segoe UI", 10), bg="#e5e7eb", activebackground="#d1d5db",
            fg="#1f1300", relief="flat", bd=0, padx=18, pady=10, cursor="hand2")
        self.open_btn.pack(side="left", padx=(0, _footer_gap))
        self.generate_btn = tk.Button(
            right_out, text="Создать документы", command=self._on_generate,
            font=("Segoe UI", 11, "bold"), bg=ACCENT, activebackground=ACCENT_ACTIVE, fg="#1f1300",
            activeforeground="#1f1300", disabledforeground="#8a6a2f", relief="flat", bd=0,
            padx=22, pady=10, cursor="hand2")
        self.generate_btn.pack(side="left")

        top = ttk.Frame(tab_emp, style="Wizard.TabBody.TFrame")
        top.pack(fill="x", pady=(0, 12))
        ttk.Label(top, text="Работодатель", style="Wizard.Heading.TLabel").pack(anchor="w", pady=(0, 8))
        pick_row = ttk.Frame(top, style="Wizard.TabBody.TFrame")
        pick_row.pack(fill="x", pady=(0, 8))
        pick_row.columnconfigure(1, weight=1)
        ttk.Label(pick_row, text="Из списка:", style="Wizard.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.combo = ttk.Combobox(pick_row, textvariable=self.employer_choice, state="readonly")
        self.combo.grid(row=0, column=1, sticky="ew")
        self.combo.bind("<<ComboboxSelected>>", self._on_employer_selected)
        actions = ttk.Frame(top, style="Wizard.TabBody.TFrame")
        actions.pack(fill="x")
        _emp_btn_gap = 6
        for text, command in (
            ("Новый", self._new_employer), ("Дублировать", self._duplicate_employer),
            ("Удалить", self._delete_employer),
        ):
            ttk.Button(
                actions, text=text, style="Wizard.Nav.Compact.TButton", command=command, takefocus=False,
            ).pack(side="left", padx=(0, _emp_btn_gap))

        self.emp_scroll_host = ttk.Frame(tab_emp, style="Wizard.TabBody.TFrame")
        self.emp_scroll_host.pack(fill="both", expand=True)
        self.emp_canvas = tk.Canvas(self.emp_scroll_host, highlightthickness=0, borderwidth=0)
        emp_vscroll = ttk.Scrollbar(self.emp_scroll_host, orient="vertical", command=self.emp_canvas.yview)
        self.emp_details_frame = ttk.Frame(self.emp_canvas, style="Wizard.TabBody.TFrame")
        self._emp_canvas_win = self.emp_canvas.create_window((0, 0), window=self.emp_details_frame, anchor="nw")
        self.emp_details_frame.bind("<Configure>", lambda _e: self._sync_employer_scroll_width())
        self.emp_canvas.bind("<Configure>", lambda e: self.emp_canvas.itemconfigure(self._emp_canvas_win, width=e.width))
        self.emp_canvas.configure(yscrollcommand=emp_vscroll.set)
        self.emp_canvas.pack(side="left", fill="both", expand=True)
        emp_vscroll.pack(side="right", fill="y")
        self._bind_employer_scroll()

        requisites = ttk.Frame(self.emp_details_frame, style="Wizard.TabBody.TFrame")
        requisites.pack(fill="x", pady=(0, 8))
        requisites.columnconfigure(1, weight=1)
        requisites.columnconfigure(3, weight=1)
        ttk.Label(requisites, text=FIELD_TITLES["org_kind"] + ":", style="Wizard.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 6), pady=3)
        self.org_kind_combo = ttk.Combobox(
            requisites, textvariable=self.org_kind_var, values=ORG_KIND_UI_VALUES, state="readonly")
        self.org_kind_combo.grid(row=0, column=1, columnspan=3, sticky="ew", pady=3)
        self.org_kind_combo.bind("<<ComboboxSelected>>", self._on_org_kind_changed)

        layout = {
            "name_short": (1, 0, 3),
            "okved": (3, 0, 3),
            "inn": (4, 0, 1), "ogrn": (4, 2, 1),
            "address": (6, 0, 3), "bank": (7, 0, 3),
        }
        self.entries: dict[str, ttk.Entry] = {}
        self.field_labels: dict[str, ttk.Label] = {}
        for name, (row, col, span) in layout.items():
            label = ttk.Label(requisites, text=self._field_label(name), style="Wizard.TLabel")
            label.grid(row=row, column=col, sticky="w", padx=(0, 6), pady=3)
            self.field_labels[name] = label
            entry = ttk.Entry(requisites, textvariable=self.form_vars[name])
            entry.grid(row=row, column=col + 1, columnspan=span, sticky="ew", pady=3,
                       padx=(0, 14 if col == 0 and span == 1 else 0))
            self.entries[name] = entry
            if name == "name_short":
                entry.bind("<FocusOut>", self._normalize_name_short_field)
            kind = FIELD_KINDS.get(name, "text")
            install_clipboard(entry, kind, on_block=self._offer_requisites)
            if kind == "digits":
                install_digit_key_filter(entry, self, max_len_func=lambda f=name: self._digit_max_len(f))
        self.ogrn_label = self.field_labels["ogrn"]
        self.kpp_label: ttk.Label | None = None
        self.ogrip_date_label: ttk.Label | None = None
        self.ogrip_date_entry: ttk.Entry | None = None
        labor_rows = (
            ("director_fio", 2, 0, 3),
            ("kpp", 5, 0, 1),
            ("ogrip_issue_date", 5, 0, 1),
            ("settlement_account", 8, 0, 1), ("bik", 8, 2, 1),
            ("corr_account", 9, 0, 1),
        )
        self.labor_entries: dict[str, ttk.Entry] = {}
        for name, row, col, span in labor_rows:
            label = ttk.Label(requisites, text=self._labor_label(name), style="Wizard.TLabel")
            label.grid(row=row, column=col, sticky="w", padx=(0, 6), pady=3)
            if name == "kpp":
                self.kpp_label = label
            if name == "director_fio":
                self.director_label = label
            if name == "ogrip_issue_date":
                self.ogrip_date_label = label
            entry = ttk.Entry(requisites, textvariable=self.labor_form_vars[name])
            entry.grid(row=row, column=col + 1, columnspan=span, sticky="ew", pady=3,
                       padx=(0, 14 if col == 0 and span == 1 else 0))
            self.labor_entries[name] = entry
            if name == "ogrip_issue_date":
                self.ogrip_date_entry = entry
            kind = FIELD_KINDS.get(name, "text")
            install_clipboard(entry, kind, on_block=self._offer_requisites if name == "director_fio" else None)
            if kind == "digits":
                install_digit_key_filter(entry, self, max_len_func=lambda f=name: self._digit_max_len(f))
            elif kind == "date":
                install_date_key_filter(entry, self)
        emp_save_row = ttk.Frame(self.emp_details_frame, style="Wizard.TabBody.TFrame")
        emp_save_row.pack(fill="x", pady=(4, 10))
        emp_save_row.columnconfigure(0, weight=1)
        meta = ttk.Frame(emp_save_row, style="Wizard.TabBody.TFrame")
        meta.grid(row=0, column=0, sticky="w")
        self.dirty_label = ttk.Label(meta, text="", foreground="#b45309", style="Wizard.TLabel")
        self.dirty_label.pack(side="left")
        ttk.Button(
            emp_save_row, text="Сохранить работодателя", style="Wizard.Primary.Compact.TButton",
            command=self._save_employer, takefocus=False,
        ).grid(row=0, column=1, sticky="e")
        for var in list(self.form_vars.values()) + list(self.labor_form_vars.values()):
            var.trace_add("write", lambda *_: self._update_dirty())
        self.org_kind_var.trace_add("write", lambda *_: self._update_dirty())
        self.contract_city_var.trace_add("write", lambda *_: self._update_dirty())
        self._on_org_kind_changed()

        wk_head = ttk.Frame(tab_wk, style="Wizard.TabBody.TFrame")
        wk_head.pack(fill="x", pady=(0, 12))
        ttk.Label(wk_head, text="Список работников", style="Wizard.Heading.TLabel").pack(
            anchor="w", pady=(0, 8))
        bar = ttk.Frame(wk_head, style="Wizard.TabBody.TFrame")
        bar.pack(fill="x")
        ttk.Button(bar, text="Выбрать файл…", style="Wizard.Primary.TButton",
                   command=self._choose_csv).pack(side="left")
        ttk.Label(bar, textvariable=self.csv_label, foreground="#4b5563", style="Wizard.TLabel").pack(
            side="left", padx=14)
        ttk.Button(bar, text="Снять все", style="Wizard.Nav.TButton",
                   command=lambda: self._set_all(False)).pack(side="right")
        ttk.Button(bar, text="Выбрать все", style="Wizard.Nav.TButton",
                   command=lambda: self._set_all(True)).pack(side="right", padx=(0, 8))
        ttk.Label(
            wk_head,
            text="Должность (для трудового договора): щёлкните по ячейке в колонке «Должность» — можно ввести вручную.",
            foreground="#4b5563",
            style="Wizard.TLabel",
            wraplength=880,
        ).pack(anchor="w", pady=(0, 6))

        body = ttk.Frame(tab_wk, style="Wizard.TabBody.TFrame")
        body.pack(fill="both", expand=True)
        columns = ("fio", "job", "passport", "date", "status")
        self.tree = ttk.Treeview(body, columns=columns, show="tree headings", selectmode="browse", height=12)
        for key, title, width, anchor in (("fio", "ФИО", 250, "w"),
                                          ("job", "Должность", 120, "w"),
                                          ("passport", "Паспорт", 120, "w"),
                                          ("date", "Дата выдачи", 95, "center"),
                                          ("status", "Статус", 280, "w")):
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width, anchor=anchor, stretch=(key in ("fio", "status")))
        scroll = ttk.Scrollbar(body, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tree.tag_configure("error", foreground="#b91c1c")
        self.tree.tag_configure("done", foreground="#15803d")
        self.tree.bind("<Button-1>", self._on_tree_click)
        self.tree.bind("<Double-Button-1>", self._on_tree_double_click)
        self.tree.bind("<space>", self._on_tree_space)

        self.out_scroll_host = ttk.Frame(tab_out, style="Wizard.TabBody.TFrame")
        self.out_scroll_host.pack(fill="both", expand=True)
        self.out_canvas = tk.Canvas(self.out_scroll_host, highlightthickness=0, borderwidth=0)
        out_vscroll = ttk.Scrollbar(self.out_scroll_host, orient="vertical", command=self.out_canvas.yview)
        out_scroll = ttk.Frame(self.out_canvas, style="Wizard.TabBody.TFrame")
        self._out_canvas_win = self.out_canvas.create_window((0, 0), window=out_scroll, anchor="nw")
        out_scroll.bind("<Configure>", lambda _e: self._sync_out_scroll_width())
        self.out_canvas.bind(
            "<Configure>", lambda e: self.out_canvas.itemconfigure(self._out_canvas_win, width=e.width))
        self.out_canvas.configure(yscrollcommand=out_vscroll.set)
        self.out_canvas.pack(side="left", fill="both", expand=True)
        out_vscroll.pack(side="right", fill="y")
        self._bind_canvas_scroll(self.out_scroll_host, self.out_canvas)

        ttk.Label(out_scroll, text="Параметры создания", style="Wizard.Heading.TLabel").pack(
            anchor="w", pady=(0, 14))
        row = ttk.Frame(out_scroll, style="Wizard.TabBody.TFrame")
        row.pack(fill="x", pady=(0, 14))
        ttk.Label(row, text="Папка для готовых файлов:", style="Wizard.TLabel").pack(anchor="w", pady=(0, 6))
        row2 = ttk.Frame(row, style="Wizard.TabBody.TFrame")
        row2.pack(fill="x")
        output_entry = ttk.Entry(row2, textvariable=self.output_var)
        output_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        install_clipboard(output_entry)
        ttk.Button(row2, text="Обзор…", style="Wizard.Nav.TButton", command=self._choose_output).pack(side="left")
        kinds = ttk.LabelFrame(out_scroll, text=" Какие документы создавать ", style="Wizard.TLabelframe")
        kinds.pack(fill="x", pady=(0, 14))
        kinds_inner = ttk.Frame(kinds, style="Wizard.TabBody.TFrame")
        kinds_inner.pack(fill="x", padx=4, pady=4)
        ttk.Checkbutton(kinds_inner, text="Согласие на обработку ПДн",
                        variable=self.doc_processing_var).pack(side="left", padx=(4, 16), pady=4)
        ttk.Checkbutton(kinds_inner, text="Согласие на распространение ПДн",
                        variable=self.doc_distribution_var).pack(side="left", padx=(0, 16), pady=4)
        ttk.Checkbutton(kinds_inner, text="Трудовой договор",
                        variable=self.doc_labor_var).pack(side="left", pady=4)
        labor_out = ttk.LabelFrame(out_scroll, text=" Для трудового договора ", style="Wizard.TLabelframe")
        labor_out.pack(fill="x", pady=(0, 14))
        labor_out_inner = ttk.Frame(labor_out, style="Wizard.TabBody.TFrame")
        labor_out_inner.pack(fill="x", padx=4, pady=(4, 8))
        ttk.Label(labor_out_inner, text=FIELD_TITLES["contract_city"] + ":", style="Wizard.TLabel").pack(anchor="w")
        contract_city_entry = ttk.Entry(labor_out_inner, textvariable=self.contract_city_var)
        contract_city_entry.pack(fill="x", pady=(6, 12))
        install_clipboard(contract_city_entry)
        ttk.Label(labor_out_inner, text="Место работы:", style="Wizard.TLabel").pack(anchor="w")
        self.workplace_text = tk.Text(
            labor_out_inner, height=3, wrap="word", font=("Segoe UI", 10),
            relief="flat", highlightthickness=1, highlightbackground="#d1d5db",
            highlightcolor="#fca30c", bd=0, padx=8, pady=8, bg=SURFACE)
        self.workplace_text.pack(fill="x", pady=(6, 4))
        install_clipboard_text(self.workplace_text)
        if self.settings.last_workplace:
            self.workplace_text.insert("1.0", self.settings.last_workplace)
        opts = ttk.LabelFrame(out_scroll, text=" Дополнительно ", style="Wizard.TLabelframe")
        opts.pack(fill="x")
        ttk.Checkbutton(opts, text="Подставлять текущий год в дату", variable=self.year_var).pack(
            anchor="w", padx=8, pady=(8, 4))
        ttk.Checkbutton(opts, text="Раскладывать по папкам: работодатель / дата",
                        variable=self.group_var).pack(anchor="w", padx=8, pady=4)
        ttk.Checkbutton(
            opts, text="Перезаписывать файлы с тем же именем (иначе добавится номер)",
            variable=self.overwrite_var,
        ).pack(anchor="w", padx=8, pady=(4, 10))

    # ------------------------------------------------------------------ работодатели

    def _org_kind_value(self) -> str:
        return ORG_UI_TO_KIND.get(self.org_kind_var.get(), ORG_KIND_OOO)

    def _digit_max_len(self, field: str) -> int | None:
        return field_digit_length(field, self._org_kind_value())

    def _field_title(self, name: str) -> str:
        return employer_field_title(name, self._org_kind_value())

    def _field_label(self, name: str) -> str:
        return self._field_title(name) + ":"

    def _labor_field_title(self, name: str) -> str:
        return employer_field_title(name, self._org_kind_value())

    def _labor_label(self, name: str) -> str:
        return self._labor_field_title(name) + ":"

    def _refresh_dynamic_employer_labels(self) -> None:
        if hasattr(self, "field_labels"):
            for name in ("ogrn", "address"):
                if name in self.field_labels:
                    self.field_labels[name].config(text=self._field_label(name))
        if hasattr(self, "director_label"):
            self.director_label.config(text=self._labor_label("director_fio"))

    def _on_org_kind_changed(self, _event=None) -> None:
        self._refresh_dynamic_employer_labels()
        is_ip = self._org_kind_value() == ORG_KIND_IP
        if hasattr(self, "kpp_label") and self.kpp_label is not None:
            row = 5
            entry = self.labor_entries.get("kpp")
            if is_ip:
                self.labor_form_vars["kpp"].set("")
                self.kpp_label.grid_remove()
                if entry:
                    entry.grid_remove()
            else:
                self.kpp_label.grid(row=row, column=0, sticky="w", padx=(0, 6), pady=3)
                if entry:
                    entry.grid(row=row, column=1, sticky="ew", pady=3)
        if hasattr(self, "ogrip_date_label"):
            ogrip_entry = self.labor_entries.get("ogrip_issue_date")
            if is_ip:
                self.ogrip_date_label.config(text=self._labor_label("ogrip_issue_date"))
                self.ogrip_date_label.grid(row=5, column=0, sticky="w", padx=(0, 6), pady=3)
                if ogrip_entry:
                    ogrip_entry.grid(row=5, column=1, sticky="ew", pady=3)
            else:
                self.labor_form_vars["ogrip_issue_date"].set("")
                self.ogrip_date_label.grid_remove()
                if ogrip_entry:
                    ogrip_entry.grid_remove()

    def _normalize_name_short_field(self, _event=None) -> None:
        raw = self.form_vars["name_short"].get()
        if not raw.strip():
            return
        director = self.labor_form_vars["director_fio"].get()
        normalized = normalize_name_short(self._org_kind_value(), raw, director)
        if normalized and normalized != raw:
            self.form_vars["name_short"].set(normalized)

    def _refresh_employers(self, select_id: str = "") -> None:
        employers = self.store.employers
        self.combo["values"] = [e.title for e in employers]
        target = self.store.get(select_id) if select_id else None
        if target is None and employers:
            target = employers[0]
        if target is not None:
            self._load_into_form(target)
        else:
            self._new_employer(silent=True)

    def _load_into_form(self, employer: Employer) -> None:
        self.current_id = employer.id
        kind = employer.org_kind_resolved()
        self.org_kind_var.set(ORG_KIND_TO_UI[kind])
        for name in FORM_FIELDS:
            self.form_vars[name].set(getattr(employer, name))
        for name in LABOR_FORM_FIELDS:
            self.labor_form_vars[name].set(getattr(employer, name))
        self.contract_city_var.set(employer.contract_city)
        self._on_org_kind_changed()
        stored = self.store.get(employer.id)
        self.employer_choice.set(stored.title if stored else "")
        self.settings.last_employer_id = employer.id if stored else ""
        self._update_dirty()

    def _raw_employer_values(self) -> dict[str, str]:
        values = {name: var.get() for name, var in self.form_vars.items()}
        values.update({name: var.get() for name, var in self.labor_form_vars.items()})
        return values

    def _form_employer(self) -> Employer:
        values = self._raw_employer_values()
        values["contract_city"] = self.contract_city_var.get()
        values["org_kind"] = self._org_kind_value()
        employer = Employer(**values, id=self.current_id or Employer().id)
        return employer.clean()

    def _selected_doc_kind_ids(self) -> set[str]:
        out: set[str] = set()
        if self.doc_processing_var.get():
            out.add("processing")
        if self.doc_distribution_var.get():
            out.add("distribution")
        if self.doc_labor_var.get():
            out.add("labor")
        return out

    def _workplace_text_value(self) -> str:
        return self.workplace_text.get("1.0", "end").strip()

    def _is_dirty(self) -> bool:
        stored = self.store.get(self.current_id)
        form = self._form_employer()
        names = list(FORM_FIELDS) + list(LABOR_FORM_FIELDS) + ["contract_city", "org_kind"]
        if stored is None:
            return any(getattr(form, name) for name in names)
        return any(getattr(form, name) != getattr(stored, name) for name in names)

    def _update_dirty(self) -> None:
        if not hasattr(self, "dirty_label"):
            return
        if self.store.get(self.current_id) is None:
            self.dirty_label.config(text="новый работодатель - не сохранен" if self._is_dirty() else "")
        else:
            self.dirty_label.config(text="есть несохраненные изменения" if self._is_dirty() else "")

    def _confirm_discard(self) -> bool:
        if not self._is_dirty():
            return True
        answer = messagebox.askyesnocancel(
            "Несохраненные изменения", "Сохранить изменения работодателя?", parent=self)
        if answer is None:
            return False
        if answer:
            return self._save_employer()
        return True

    def _on_employer_selected(self, _event=None) -> None:
        index = self.combo.current()
        previous = self.store.get(self.current_id)
        if index < 0:
            return
        chosen = self.store.employers[index]
        if chosen.id == self.current_id:
            return
        if not self._confirm_discard():
            self.employer_choice.set(previous.title if previous else "")
            return
        self._load_into_form(chosen)

    def _save_employer(self) -> bool:
        raw = self._raw_employer_values()
        format_errors = validate_employer_input(raw, org_kind=self._org_kind_value())
        if format_errors:
            messagebox.showwarning(
                "Некорректные данные", "\n".join(format_errors), parent=self)
            return False
        employer = self._form_employer()
        missing = employer.missing_fields()
        if missing:
            messagebox.showwarning("Не все поля заполнены",
                                   "Заполните: " + ", ".join(missing), parent=self)
            return False
        self.store.upsert(employer)
        self.settings.last_employer_id = employer.id
        self._refresh_employers(select_id=employer.id)
        self.status_var.set(f"Работодатель «{employer.title}» сохранен.")
        return True

    def _new_employer(self, silent: bool = False) -> None:
        if not silent and not self._confirm_discard():
            return
        self.current_id = Employer().id
        for var in self.form_vars.values():
            var.set("")
        for var in self.labor_form_vars.values():
            var.set("")
        self.contract_city_var.set(Employer().contract_city)
        self.org_kind_var.set(ORG_KIND_TO_UI[ORG_KIND_OOO])
        self.employer_choice.set("")
        self._on_org_kind_changed()
        self._update_dirty()
        self.entries["name_short"].focus_set()
        if not silent:
            self.notebook.select(0)

    def _duplicate_employer(self) -> None:
        if not self._confirm_discard():
            return
        source = self.store.get(self.current_id)
        if source is None:
            messagebox.showinfo("Дублировать", "Сначала сохраните работодателя.", parent=self)
            return
        clone = source.copy()
        clone.name_short = f"{source.name_short} (копия)".strip()
        self.store.upsert(clone)
        self._refresh_employers(select_id=clone.id)
        self.entries["name_short"].focus_set()

    def _delete_employer(self) -> None:
        stored = self.store.get(self.current_id)
        if stored is None:
            self._new_employer(silent=True)
            return
        if not messagebox.askyesno("Удалить работодателя",
                                   f"Удалить «{stored.title}»? Это нельзя отменить.", parent=self):
            return
        self.store.delete(stored.id)
        self.settings.last_employer_id = ""
        self._refresh_employers()

    def _apply_requisites(self, found: Employer) -> bool:
        """Заполняет форму найденными реквизитами. Возвращает False, если пользователь отменил."""
        stored = self.store.get(self.current_id)
        if stored and found.inn and stored.inn and found.inn != stored.inn:
            answer = messagebox.askyesnocancel(
                "Другая организация",
                f"В буфере реквизиты другой организации (ИНН {found.inn}), а открыт «{stored.title}».\n\n"
                "Да - создать нового работодателя\nНет - заменить данные текущего\nОтмена - ничего не менять",
                parent=self)
            if answer is None:
                return False
            if answer:
                self._new_employer(silent=True)
        self.org_kind_var.set(ORG_KIND_TO_UI[found.org_kind_resolved()])
        self._on_org_kind_changed()
        filled = []
        for name in FORM_FIELDS:
            value = getattr(found, name)
            if value:
                self.form_vars[name].set(value)
                filled.append(employer_field_title(name, found.org_kind_resolved()))
        for name in LABOR_FORM_FIELDS:
            value = getattr(found, name)
            if value:
                self.labor_form_vars[name].set(value)
        missing = found.missing_fields()
        note = f" Не найдено: {', '.join(missing)} - заполните вручную." if missing else ""
        self.status_var.set("Из буфера заполнено: " + ", ".join(filled) + ". Проверьте и нажмите «Сохранить работодателя»." + note)
        return True

    def _offer_requisites(self, text: str) -> bool:
        """В поле вставили целую карточку реквизитов: предлагаем распознать и разложить по полям."""
        found = parse_requisites(text)
        if not has_requisites(found):
            return False
        if not messagebox.askyesno(
                "Реквизиты из буфера",
                "В буфере похоже на реквизиты организации целиком.\nРаспознать и заполнить все поля?\n\n"
                "(Нет - вставить как обычный текст в это поле)", parent=self):
            return False
        return self._apply_requisites(found) or True

    # ------------------------------------------------------------------ работники

    def _choose_csv(self) -> None:
        path = filedialog.askopenfilename(
            parent=self, title="Файл с работниками (Excel или CSV)",
            initialdir=self.settings.last_csv_dir or None,
            filetypes=[("Excel и CSV", "*.xlsx *.xls *.csv *.txt"), ("Все файлы", "*.*")])
        if not path:
            return
        try:
            workers = load_workers(path)
        except CsvFormatError as exc:
            messagebox.showerror("Не удалось прочитать файл", str(exc), parent=self)
            return
        self.settings.last_csv_dir = str(Path(path).parent)
        self.workers = workers
        self.csv_label.set(f"{Path(path).name}: {len(workers)} чел.")
        self._fill_tree()

    def _fill_tree(self) -> None:
        self._cancel_job_edit()
        self.tree.delete(*self.tree.get_children())
        self.checked.clear()
        bad = 0
        for index, worker in enumerate(self.workers):
            iid = str(index)
            if worker.ok:
                self.checked[iid] = True
                values = (worker.full_name, worker.job_title, worker.passport, worker.issue_date, "Готов к созданию")
                tags = ()
                img = self._tree_check_images["on"]
            else:
                bad += 1
                self.checked[iid] = False
                values = (
                    worker.full_name or f"строка {worker.row_no}",
                    worker.job_title,
                    worker.passport,
                    worker.issue_date,
                    "; ".join(worker.errors),
                )
                tags = ("error",)
                img = self._tree_check_images["broken"]
            self.tree.insert("", "end", iid=iid, text="", image=img, values=values, tags=tags)
        message = f"Загружено работников: {len(self.workers)}."
        if bad:
            message += f" С ошибками: {bad} (исправьте файл и загрузите заново)."
        self.status_var.set(message)

    def _toggle(self, iid: str) -> None:
        if not self.workers[int(iid)].ok or self.busy:
            return
        self.checked[iid] = not self.checked[iid]
        self._update_tree_check_image(iid)

    def _on_tree_click(self, event) -> None:
        region = self.tree.identify_region(event.x, event.y)
        if region not in ("cell", "tree", "image"):
            return
        column = self.tree.identify_column(event.x)
        iid = self.tree.identify_row(event.y)
        if column == "#2" and iid and region == "cell":
            self._begin_job_edit(iid)
            return "break"
        if column != "#0":
            self._commit_job_edit()
            return
        if iid:
            self._toggle(iid)
            return "break"

    def _on_tree_double_click(self, event) -> None:
        if self.tree.identify_column(event.x) == "#2":
            return "break"

    def _begin_job_edit(self, iid: str) -> None:
        if self.busy or self._job_edit_iid == iid:
            return
        self._commit_job_edit()
        bbox = self.tree.bbox(iid, column="job")
        if not bbox:
            return
        x, y, width, height = bbox
        worker = self.workers[int(iid)]
        entry = ttk.Entry(self.tree)
        entry.insert(0, worker.job_title)
        entry.place(x=x, y=y, width=max(width, 80), height=height)
        entry.select_range(0, "end")
        entry.focus_set()
        install_clipboard(entry)
        def finish(_event=None) -> str:
            self._commit_job_edit()
            return "break"

        def cancel(_event=None) -> str:
            self._cancel_job_edit()
            return "break"

        entry.bind("<Return>", finish)
        entry.bind("<Escape>", cancel)
        entry.bind("<FocusOut>", lambda _e: self.after(1, self._commit_job_edit))
        self._job_edit = entry
        self._job_edit_iid = iid

    def _commit_job_edit(self) -> None:
        if not self._job_edit or not self._job_edit_iid:
            return
        iid = self._job_edit_iid
        value = self._job_edit.get().strip()
        self._job_edit.destroy()
        self._job_edit = None
        self._job_edit_iid = None
        if iid not in self.tree.get_children(""):
            return
        self.workers[int(iid)].job_title = value
        values = list(self.tree.item(iid, "values"))
        if len(values) > 1:
            values[1] = value
            self.tree.item(iid, values=values)

    def _cancel_job_edit(self) -> None:
        if not self._job_edit:
            return
        self._job_edit.destroy()
        self._job_edit = None
        self._job_edit_iid = None

    def _on_tree_space(self, _event) -> None:
        for iid in self.tree.selection():
            self._toggle(iid)

    def _set_all(self, value: bool) -> None:
        if self.busy:
            return
        for iid, worker in enumerate(self.workers):
            if worker.ok:
                key = str(iid)
                self.checked[key] = value
                self._update_tree_check_image(key)

    # ------------------------------------------------------------------ генерация

    def _choose_output(self) -> None:
        path = filedialog.askdirectory(parent=self, title="Папка для готовых документов",
                                       initialdir=self.output_var.get() or None)
        if path:
            self.output_var.set(path)

    def _on_generate(self) -> None:
        if self.busy:
            return
        kinds = kinds_from_flags(
            processing=self.doc_processing_var.get(),
            distribution=self.doc_distribution_var.get(),
            labor=self.doc_labor_var.get(),
        )
        if not kinds:
            self.notebook.select(2)
            messagebox.showwarning("Документы", "Отметьте хотя бы один тип документа.", parent=self)
            return
        format_errors = validate_employer_input(
            self._raw_employer_values(), org_kind=self._org_kind_value())
        if format_errors:
            self.notebook.select(0)
            messagebox.showwarning(
                "Некорректные данные", "\n".join(format_errors), parent=self)
            return
        employer = self._form_employer()
        kind_ids = self._selected_doc_kind_ids()
        missing = employer.missing_fields(doc_kind_ids=kind_ids)
        if missing:
            tab_emp_fields = set(FORM_FIELDS) | set(LABOR_FORM_FIELDS)
            needs_emp_tab = any(
                FIELD_TITLES.get(key, key) in missing for key in tab_emp_fields if key in FIELD_TITLES)
            self.notebook.select(0 if needs_emp_tab else 2)
            where = "работодателя" if needs_emp_tab else "создания документов"
            messagebox.showwarning("Работодатель", f"Заполните ({where}): " + ", ".join(missing), parent=self)
            return
        workplace = self._workplace_text_value()
        if any(k.id == "labor" for k in kinds) and not workplace:
            self.notebook.select(2)
            messagebox.showwarning(
                "Место работы", "Для трудового договора заполните поле «Место работы».", parent=self)
            return
        selected = [w for i, w in enumerate(self.workers) if self.checked.get(str(i)) and w.ok]
        if not selected:
            self.notebook.select(1)
            messagebox.showinfo("Нет работников", STATUS_NO_WORKERS, parent=self)
            return
        for kind in kinds:
            for key in kind.worker_required:
                title = WORKER_FIELD_TITLES.get(key, key)
                bad = [w.full_name or f"строка {w.row_no}" for w in selected if not getattr(w, key).strip()]
                if bad:
                    sample = ", ".join(bad[:5])
                    extra = f" и ещё {len(bad) - 5}" if len(bad) > 5 else ""
                    self.notebook.select(1)
                    hint = (
                        f"Для «{kind.label}» у каждого работника должно быть поле «{title}» "
                        "(в файле или в таблице на вкладке «Работники»)."
                    )
                    messagebox.showwarning(
                        "Данные работников",
                        f"{hint}\nНе заполнено у: {sample}{extra}.",
                        parent=self,
                    )
                    return
        if self._is_dirty():
            answer = messagebox.askyesnocancel(
                "Несохраненные изменения",
                "Данные работодателя изменены. Сохранить их перед созданием документов?", parent=self)
            if answer is None:
                return
            if answer and not self._save_employer():
                return
        output = self.output_var.get().strip()
        if not output:
            self.notebook.select(2)
            messagebox.showwarning("Папка", "Укажите папку для готовых файлов.", parent=self)
            return
        self._save_settings()

        self.busy = True
        self.generate_btn.config(state="disabled")
        self.open_btn.config(state="disabled")
        self.progress.config(maximum=len(selected) * len(kinds), value=0)
        self.status_var.set("Создаю документы…")
        options = dict(
            output_dir=output,
            use_current_year=self.year_var.get(),
            overwrite=self.overwrite_var.get(),
            group=self.group_var.get(),
            doc_kinds=kinds,
            workplace=workplace,
        )

        def work() -> None:
            try:
                report = generate(
                    selected, employer, **options,
                    on_progress=lambda i, n, r: self.events.put(("progress", i, n, r)))
                self.events.put(("done", report))
            except Exception as exc:  # noqa: BLE001
                self.events.put(("fatal", exc))

        threading.Thread(target=work, daemon=True).start()

    def _poll_events(self) -> None:
        try:
            while True:
                event = self.events.get_nowait()
                kind = event[0]
                if kind == "progress":
                    _, index, total, result = event
                    self.progress.config(value=index)
                    self._mark_result(result)
                    self.status_var.set(f"Создано {index} из {total}…")
                elif kind == "done":
                    self._finish(event[1])
                elif kind == "fatal":
                    self._reset_busy()
                    exc = event[1]
                    detail = (
                        generation_error_message(exc)
                        if isinstance(exc, BaseException)
                        else "неизвестная ошибка"
                    )
                    messagebox.showerror(
                        "Ошибка",
                        f"Не удалось создать документы.\n{detail}",
                        parent=self,
                    )
        except queue.Empty:
            pass
        self.after(100, self._poll_events)

    def _mark_result(self, result: WorkerResult) -> None:
        try:
            iid = str(self.workers.index(result.worker))
        except ValueError:
            return
        if result.ok:
            self.tree.set(iid, "status", f"Создано: {len(result.files)} файла")
            self.tree.item(iid, tags=("done",))
        else:
            self.tree.set(iid, "status", f"Ошибка: {result.error}")
            self.tree.item(iid, tags=("error",))

    def _reset_busy(self) -> None:
        self.busy = False
        self.generate_btn.config(state="normal")

    def _finish(self, report: GenerationReport) -> None:
        self._reset_busy()
        self.last_report = report
        self.open_btn.config(state="normal")
        text = f"Готово: создано документов для {report.done} чел. Папка: {report.folder}"
        if report.failed:
            text += f". Ошибок: {report.failed}"
        self.status_var.set(text)
        if report.failed:
            messagebox.showwarning("Готово с ошибками", text, parent=self)
        elif messagebox.askyesno("Готово", f"Создано работников: {report.done}.\n"
                                           f"Папка: {report.folder}\n\nОткрыть папку?", parent=self):
            self._open_folder()

    def _open_folder(self) -> None:
        folder = self.last_report.folder if self.last_report else Path(self.output_var.get())
        try:
            os.startfile(str(folder))  # type: ignore[attr-defined]  # только Windows
        except OSError as exc:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку: {exc}", parent=self)

    # ------------------------------------------------------------------ завершение

    def _save_settings(self) -> None:
        self.settings.output_dir = self.output_var.get().strip()
        self.settings.use_current_year = self.year_var.get()
        self.settings.overwrite = self.overwrite_var.get()
        self.settings.group_by_employer_and_date = self.group_var.get()
        self.settings.doc_processing = self.doc_processing_var.get()
        self.settings.doc_distribution = self.doc_distribution_var.get()
        self.settings.doc_labor = self.doc_labor_var.get()
        self.settings.last_workplace = self._workplace_text_value()
        try:
            self.settings.save()
        except OSError:
            pass

    def _on_close(self) -> None:
        if self.busy and not messagebox.askyesno(
                "Выход", "Документы еще создаются. Закрыть программу?", parent=self):
            return
        if not self._confirm_discard():
            return
        self._save_settings()
        self.destroy()


def run() -> None:
    try:  # четкий текст на экранах с масштабированием
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:  # noqa: BLE001
        pass
    app = App()
    try:
        ttk.Style(app).theme_use("vista")
    except tk.TclError:
        pass
    app._setup_wizard_style()
    app._disable_button_focus_rings()
    app.setup_tree_checkboxes()
    restore_app_focus(app)
    app.mainloop()
