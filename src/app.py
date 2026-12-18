#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""RusGuard Importer – единое приложение: добавление ключей и создание профилей в RusGuard
(+ карточки в Access). Запуск: python app.py"""

from __future__ import annotations

import io
import os
import queue
import threading
import tkinter as tk
from copy import deepcopy
from dataclasses import dataclass, field
from tkinter import filedialog, messagebox, scrolledtext, ttk

from PIL import Image, ImageTk

import cropper
import db
import access_export
import importer
import login
import settings
import sheets
import theme
from keys import KEY_FORMATS, format_key, parse_keys, reformat_keys
from sheets import Entry
from update_panel import UpdatePanel

_MODES = {
    sheets.MODE_NEW: "Создание",
    sheets.MODE_ADD: "Редактирование",
    sheets.MODE_ACCESS: "Access-база",
}
_STATUS = {
    importer.OK: ("Готово", theme.OK),
    importer.FAILED_TO_START: ("Не удалось начать. См. журнал.", theme.ERR),
    importer.PROBLEMS: ("Есть проблемы. См. журнал.", theme.WARN),
}
_NO_ACCESS_MSG = "Создание Access-базы доступно только в Windows"
_IMAGE_TYPES = [("Изображения", "*.jpg *.jpeg *.png *.bmp *.gif *.tif *.tiff *.webp"), ("Все файлы", "*.*")]
_PHOTO_SIZE = (96, 128)
_EMPTY_HINT = {
    sheets.MODE_NEW: "Добавьте строку или загрузите список из Excel.",
    sheets.MODE_ADD: "Найдите сотрудника в БД или загрузите список из Excel.",
    sheets.MODE_ACCESS: "Найдите сотрудников в БД для выгрузки карточек.",
}


@dataclass
class Workspace:
    key_format: str
    entries: list[Entry] = field(default_factory=list)
    selection: int | None = None
    scroll: float = 0.0
    status: tuple[str, str] = ("Готово к запуску", theme.MUTED)
    log: list[str] = field(default_factory=list)


def _people(entries):
    return [entry for entry in entries if entry.fullname.strip() and not entry.fullname.strip().startswith("#")]


class WorkspaceImportDialog(tk.Toplevel):
    def __init__(self, parent, sources):
        super().__init__(parent)
        self.title("Импорт из другого режима")
        self.transient(parent)
        self.configure(background=theme.BG)
        self.sources = sources
        self.result = None
        self.source = tk.StringVar(value=next(iter(sources)))
        self.action = tk.StringVar(value="append")

        body = ttk.Frame(self, padding=12)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Режим-источник").pack(anchor="w")
        names = ttk.Combobox(body, values=list(sources), textvariable=self.source, state="readonly")
        names.pack(fill="x", pady=(4, 8))
        names.bind("<<ComboboxSelected>>", lambda event: self._fill())
        ttk.Label(body, text="Выберите сотрудников").pack(anchor="w")
        rows = ttk.Frame(body)
        rows.pack(fill="both", expand=True, pady=4)
        self.listbox = tk.Listbox(rows, selectmode="extended", exportselection=False, width=65, height=12)
        scrollbar = ttk.Scrollbar(rows, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.listbox.pack(side="left", fill="both", expand=True)
        ttk.Button(body, text="Выделить всех", command=lambda: self.listbox.selection_set(0, "end")).pack(anchor="w")

        for value, label in (("append", "Добавить отсутствующих"),
                             ("replace", "Заменить весь текущий список"),
                             ("update", "Обновить совпадающих и добавить остальных")):
            ttk.Radiobutton(body, text=label, value=value, variable=self.action).pack(anchor="w", pady=2)

        buttons = ttk.Frame(body)
        buttons.pack(fill="x", pady=(8, 0))
        ttk.Button(buttons, text="Импортировать", style="Accent.TButton", command=self._accept).pack(side="right")
        ttk.Button(buttons, text="Отмена", command=self.destroy).pack(side="right", padx=6)
        self._fill()
        self.grab_set()
        self.listbox.focus_set()

    def _fill(self):
        self.listbox.delete(0, "end")
        for entry in self.sources[self.source.get()][1]:
            self.listbox.insert("end", f"{entry.fullname} – {entry.position}" if entry.position else entry.fullname)
        self.listbox.selection_set(0, "end")

    def _accept(self):
        mode, entries = self.sources[self.source.get()]
        selected = [entries[index] for index in self.listbox.curselection()]
        if not selected:
            messagebox.showinfo("Импорт", "Выберите сотрудников.", parent=self)
            return
        self.result = mode, selected, self.action.get()
        self.destroy()


class SearchDialog(tk.Toplevel):
    """Поиск сотрудников по ФИО, ключу или по группе."""

    def __init__(self, parent, cfg: dict, key_format: str, groups: list):
        super().__init__(parent)
        self.title("Найти в БД")
        self.cfg = cfg
        self.key_format = key_format
        self.groups = sorted(((i, n) for i, n in groups if n), key=lambda g: g[1].casefold())
        self.result: list = []
        self.found: list = []
        self._photos: dict = {}
        self._thumb = None
        self._photo_queue: "queue.Queue" = queue.Queue()
        self._shown_id = None
        self.transient(parent)
        self.configure(background=theme.BG)
        pad = theme.px

        top = ttk.Frame(self, padding=(10, 10, 10, 0))
        top.pack(fill="x")
        self.query = tk.StringVar()
        entry = ttk.Entry(top, textvariable=self.query, width=40)
        entry.pack(side="left", fill="x", expand=True)
        entry.bind("<Return>", lambda e: self._search())
        ttk.Button(top, text="Найти", command=self._search).pack(side="left", padx=(6, 0))
        ttk.Label(self, text="ФИО (часть слов) или номер ключа в выбранном формате",
                  style="Muted.TLabel").pack(anchor="w", padx=10, pady=(4, 6))

        grp = ttk.Frame(self, padding=(10, 0, 10, 8))
        grp.pack(fill="x")
        ttk.Label(grp, text="Или группа:").pack(side="left")
        self.group = tk.StringVar()
        ttk.Combobox(grp, textvariable=self.group, values=[n for _, n in self.groups],
                     state="readonly", width=28).pack(side="left", padx=8)
        ttk.Button(grp, text="Показать сотрудников", command=self._show_group).pack(side="left")

        body = ttk.Frame(self, padding=(10, 0))
        body.pack(fill="both", expand=True)
        self.listbox = tk.Listbox(body, selectmode="extended", width=70, height=14, relief="flat",
                                  highlightthickness=1, highlightbackground=theme.BORDER, activestyle="none")
        self.listbox.pack(side="left", fill="both", expand=True)
        self.listbox.bind("<Double-Button-1>", lambda e: self._accept())
        self.listbox.bind("<<ListboxSelect>>", lambda e: self._on_select())
        photo_frame = ttk.Frame(body, style="Photo.TFrame", width=pad(180), height=pad(240))
        photo_frame.pack(side="left", padx=(10, 0), anchor="n")
        photo_frame.pack_propagate(False)
        self.photo_label = ttk.Label(photo_frame, text="фото", style="Photo.TLabel")
        self.photo_label.pack(fill="both", expand=True)

        bottom = ttk.Frame(self, padding=10)
        bottom.pack(fill="x")
        ttk.Button(bottom, text="Добавить выбранных", style="Accent.TButton", command=self._accept).pack(side="right")
        ttk.Button(bottom, text="Закрыть", command=self.destroy).pack(side="right", padx=6)
        ttk.Button(bottom, text="Выделить всех", command=self._select_all).pack(side="left")
        entry.focus_set()
        self.grab_set()
        self.after(100, self._poll_photo)

    def _fill(self, found: list):
        self.found = found
        self.listbox.delete(0, "end")
        for _id, fio, position, keys in found:
            line = fio + (f" – {position}" if position else "")
            if keys:
                line += "   [ключи: " + ", ".join(str(k) for k in keys) + "]"
            self.listbox.insert("end", line)
        if not found:
            self.listbox.insert("end", "Ничего не найдено")
        self._shown_id = None
        self._show_photo(None, "фото")

    def _search(self):
        text = self.query.get().strip()
        if not text:
            return
        try:
            self._fill(db.search_employees(self.cfg, text, self._key_candidates(text)))
        except Exception as exc:
            messagebox.showerror("Поиск", str(exc), parent=self)

    def _show_group(self):
        name = self.group.get()
        group_id = next((i for i, n in self.groups if n == name), None)
        if group_id is None:
            messagebox.showinfo("Группа", "Выберите группу.", parent=self)
            return
        try:
            self._fill(db.group_employees(self.cfg, group_id))
        except Exception as exc:
            messagebox.showerror("Группа", str(exc), parent=self)

    def _select_all(self):
        if self.found:
            self.listbox.selection_set(0, "end")

    # --- превью фото (запрос в фоне, результат кэшируется)
    def _on_select(self):
        sel = self.listbox.curselection()
        if not sel or sel[-1] >= len(self.found):
            return
        emp_id = self.found[sel[-1]][0]
        self._shown_id = emp_id
        if emp_id in self._photos:
            self._show_photo(self._photos[emp_id], "нет фото")
            return
        self._show_photo(None, "загрузка…")

        def worker():
            try:
                self._photo_queue.put((emp_id, db.fetch_photo(self.cfg, emp_id)))
            except Exception:
                self._photo_queue.put((emp_id, None))

        threading.Thread(target=worker, daemon=True).start()

    def _poll_photo(self):
        try:
            while True:
                emp_id, photo = self._photo_queue.get_nowait()
                self._photos[emp_id] = photo
                if emp_id == self._shown_id:
                    self._show_photo(photo, "нет фото")
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(100, self._poll_photo)

    def _show_photo(self, photo, placeholder: str):
        self._thumb = None
        if photo:
            try:
                im = Image.open(io.BytesIO(photo))
                im.thumbnail((theme.px(180), theme.px(240)))
                self._thumb = ImageTk.PhotoImage(im)
            except Exception:
                placeholder = "фото не читается"
        if self._thumb:
            self.photo_label.configure(image=self._thumb, text="")
        else:
            self.photo_label.configure(image="", text=placeholder)

    def _key_candidates(self, text: str) -> set:
        numbers: set = set()
        for fmt in {self.key_format, "dec"}:
            parsed, errors = parse_keys(text, fmt)
            if not errors:
                numbers.update(parsed)
        return numbers

    def _accept(self):
        self.result = [self.found[i] for i in self.listbox.curselection() if i < len(self.found)]
        if self.result:
            self.destroy()


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        root.title("RusGuard Importer")
        root.geometry(f"{theme.px(1280)}x{theme.px(900)}")
        root.minsize(theme.px(1000), theme.px(720))
        self.cfg = settings.load()
        self.queue: "queue.Queue" = queue.Queue()
        self.busy = False
        key_format = self.cfg["key_format"]
        if key_format not in KEY_FORMATS:
            key_format = "dec"
        self.workspaces = {mode: Workspace(key_format) for mode in _MODES}
        self.workspaces[sheets.MODE_ACCESS].status = (
            (_NO_ACCESS_MSG, theme.MUTED) if os.name != "nt" else ("Готово к запуску", theme.MUTED)
        )
        self._active_mode = sheets.MODE_NEW
        self.positions: list = []
        self.groups: list = []
        self._lookup_request = 0
        self._loading = False
        self._thumb = None

        pad = theme.px
        brand = ttk.Frame(root, style="Brand.TFrame", padding=(pad(24), pad(14)))
        brand.pack(fill="x")
        ttk.Label(brand, text="RusGuard Importer", style="Brand.TLabel").pack(side="left")

        notebook = ttk.Notebook(root)
        notebook.pack(fill="both", expand=True, padx=pad(16), pady=(pad(12), pad(14)))
        main_tab, setup_tab = ttk.Frame(notebook, padding=pad(8)), ttk.Frame(notebook, padding=pad(12))
        notebook.add(main_tab, text="Профили")
        notebook.add(setup_tab, text="Настройки")
        self._build_main(main_tab)
        self._build_setup(setup_tab)
        self._load_lookups_async()
        root.protocol("WM_DELETE_WINDOW", self._on_close)
        root.after(80, self._poll)

    @property
    def entries(self) -> list[Entry]:
        return self.workspaces[self._active_mode].entries

    # ------------------------------------------------------------------ main tab
    def _build_main(self, tab: ttk.Frame):
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(2, weight=1)
        pad = theme.px

        head = ttk.Frame(tab)
        head.grid(row=0, column=0, sticky="we")
        self.mode = tk.StringVar(value=sheets.MODE_NEW)
        for value, text in _MODES.items():
            ttk.Radiobutton(head, text=text, value=value, variable=self.mode, style="Seg.Toolbutton",
                            command=self._on_mode_change).pack(side="left", padx=(0, 2))
        self.key_format = tk.StringVar(value=KEY_FORMATS[self._key_format_code()])
        fmt_box = ttk.Combobox(head, textvariable=self.key_format, values=list(KEY_FORMATS.values()),
                               state="readonly", width=26)
        fmt_box.pack(side="right")
        fmt_box.bind("<<ComboboxSelected>>", lambda e: self._on_format_change())
        ttk.Label(head, text="Формат ключей:", style="Muted.TLabel").pack(side="right", padx=(0, 8))

        bar = ttk.Frame(tab)
        bar.grid(row=1, column=0, sticky="we", pady=(pad(12), pad(8)))
        primary_action = ttk.Frame(bar)
        primary_action.pack(side="left")
        self.btn_add = ttk.Button(primary_action, text="+ Добавить строку", command=self._on_add_row)
        self.btn_find = ttk.Button(primary_action, text="Найти в БД…", command=self._on_find)
        self.btn_delete = ttk.Button(bar, text="Удалить строку", style="Danger.TButton", command=self._on_delete)
        self.btn_delete.pack(side="left", padx=(pad(6), 0))
        self.btn_clear_all = ttk.Button(bar, text="Очистить список", style="Danger.TButton",
                                        command=self._on_clear_all)
        self.btn_clear_all.pack(side="left", padx=(pad(6), 0))
        ttk.Button(bar, text="Обновить списки", command=lambda: self._load_lookups_async(True)).pack(
            side="right")
        self.btn_template = ttk.Button(bar, text="Шаблон Excel…", command=self._on_save_template)
        self.btn_template.pack(side="right", padx=6)
        self.btn_xlsx = ttk.Button(bar, text="Из Excel…", command=self._on_load_xlsx)
        self.btn_xlsx.pack(side="right")

        vpane = ttk.PanedWindow(tab, orient="vertical")
        vpane.grid(row=2, column=0, sticky="nsew")
        hpane = ttk.PanedWindow(vpane, orient="horizontal")
        vpane.add(hpane, weight=4)

        tree_card = ttk.Frame(hpane, style="Card.TFrame")
        tree_card.columnconfigure(0, weight=1)
        tree_card.rowconfigure(1, weight=1)
        hpane.add(tree_card, weight=3)
        table_head = ttk.Frame(tree_card, style="Panel.TFrame", padding=(pad(12), pad(8)))
        table_head.grid(row=0, column=0, columnspan=2, sticky="ew")
        ttk.Label(table_head, text="Список профилей", style="CardTitle.TLabel").pack(side="left")
        self.row_count = tk.StringVar()
        ttk.Label(table_head, textvariable=self.row_count, style="CardMuted.TLabel").pack(
            side="left", padx=pad(12))
        self.btn_transfer = ttk.Button(table_head, text="Из другого режима…", command=self._on_transfer)
        self.btn_transfer.pack(side="left")
        self.lookup_status = tk.StringVar()
        ttk.Label(table_head, textvariable=self.lookup_status, style="CardMuted.TLabel").pack(side="right")

        cols = ("fio", "keys", "position", "group", "photo")
        self.tree = ttk.Treeview(tree_card, columns=cols, show="headings", selectmode="browse")
        for col, title in (("fio", "ФИО"), ("keys", "Ключи"), ("position", "Должность"),
                           ("group", "Группа"), ("photo", "Фото")):
            self.tree.heading(col, text=title, anchor="w")
            self.tree.column(col, width=pad(80), minwidth=20, anchor="w", stretch=False)
        self.tree.tag_configure("odd", background=theme.ZEBRA)
        sb = ttk.Scrollbar(tree_card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.grid(row=1, column=0, sticky="nsew", padx=1, pady=1)
        sb.grid(row=1, column=1, sticky="ns")
        self.empty_hint = ttk.Label(tree_card, style="CardMuted.TLabel", justify="center")
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._load_selected())
        self.tree.bind("<Configure>", self._fit_columns)
        for seq in ("<Button-1>", "<Double-Button-1>"):
            self.tree.bind(seq, self._block_resize)

        panel_outer = ttk.Frame(hpane, style="Card.TFrame")
        hpane.add(panel_outer, weight=1)
        panel_canvas = tk.Canvas(panel_outer, background=theme.CARD, highlightthickness=0, width=pad(310))
        panel_scroll = ttk.Scrollbar(panel_outer, orient="vertical", command=panel_canvas.yview)
        panel_canvas.configure(yscrollcommand=panel_scroll.set)
        panel_scroll.pack(side="right", fill="y")
        panel_canvas.pack(side="left", fill="both", expand=True)
        panel = ttk.Frame(panel_canvas, style="Panel.TFrame", padding=pad(16))
        panel.columnconfigure(0, weight=1)
        panel_window = panel_canvas.create_window((0, 0), window=panel, anchor="nw")
        panel.bind("<Configure>", lambda e: panel_canvas.configure(scrollregion=panel_canvas.bbox("all")))
        panel_canvas.bind("<Configure>", lambda e: panel_canvas.itemconfigure(panel_window, width=e.width))
        self._bind_wheel(panel_outer, panel_canvas)
        self.panel_title = tk.StringVar()
        ttk.Label(panel, textvariable=self.panel_title, style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w", pady=(0, pad(10)))

        self.v_name, self.v_keys = tk.StringVar(), tk.StringVar()
        self.v_pos, self.v_grp = tk.StringVar(), tk.StringVar()
        field_pad = (2, pad(10))
        ttk.Label(panel, text="ФИО", style="Card.TLabel").grid(row=1, column=0, sticky="w")
        self.e_name = ttk.Entry(panel, textvariable=self.v_name)
        self.e_name.grid(row=2, column=0, sticky="ew", pady=field_pad)
        ttk.Label(panel, text="Ключи (через запятую)", style="Card.TLabel").grid(row=3, column=0, sticky="w")
        self.e_keys = ttk.Entry(panel, textvariable=self.v_keys)
        self.e_keys.grid(row=4, column=0, sticky="ew", pady=field_pad)
        ttk.Label(panel, text="Должность", style="Card.TLabel").grid(row=5, column=0, sticky="w")
        self.c_pos = ttk.Combobox(panel, textvariable=self.v_pos)
        self.c_pos.grid(row=6, column=0, sticky="ew", pady=field_pad)
        ttk.Label(panel, text="Группа", style="Card.TLabel").grid(row=7, column=0, sticky="w")
        self.c_grp = ttk.Combobox(panel, textvariable=self.v_grp)
        self.c_grp.grid(row=8, column=0, sticky="ew", pady=field_pad)

        photo_row = ttk.Frame(panel, style="Panel.TFrame")
        photo_row.grid(row=9, column=0, sticky="ew")
        photo_row.columnconfigure(1, weight=1)
        photo_frame = ttk.Frame(photo_row, style="Photo.TFrame", width=pad(_PHOTO_SIZE[0]),
                                height=pad(_PHOTO_SIZE[1]))
        photo_frame.grid(row=0, column=0, padx=(0, pad(8)), sticky="n")
        photo_frame.pack_propagate(False)
        self.thumb_label = ttk.Label(photo_frame, text="Нет фото", style="Photo.TLabel", anchor="center")
        self.thumb_label.pack(fill="both", expand=True)
        photo_btns = ttk.Frame(photo_row, style="Panel.TFrame")
        photo_btns.grid(row=0, column=1, sticky="new")
        self.btn_pick = ttk.Button(photo_btns, text="Выбрать фото…", command=self._on_pick_photo)
        self.btn_pick.pack(fill="x")
        self.btn_clear = ttk.Button(photo_btns, text="Убрать фото", command=self._on_clear_photo)
        self.btn_clear.pack(fill="x", pady=(pad(4), 0))
        self.btn_export = ttk.Button(photo_btns, text="Сохранить фото…", command=self._on_export_photo)
        self.btn_export.pack(fill="x", pady=(pad(4), 0))
        self.btn_revert = ttk.Button(panel, text="Откатить к данным из БД", command=self._on_revert)
        self.btn_revert.grid(row=10, column=0, sticky="ew", pady=(pad(10), 0))
        for var in (self.v_name, self.v_keys, self.v_pos, self.v_grp):
            var.trace_add("write", lambda *a: self._on_edit())

        bottom = ttk.Frame(vpane)
        bottom.columnconfigure(0, weight=1)
        bottom.rowconfigure(2, weight=1)
        vpane.add(bottom, weight=1)

        opts = ttk.Frame(bottom)
        opts.grid(row=0, column=0, sticky="we", pady=(pad(10), 0))
        self.dry_run = tk.BooleanVar(value=True)
        self.allow_partial = tk.BooleanVar()
        self.chk_dry = ttk.Checkbutton(opts, text="Dry-run (только проверка)",
                                       variable=self.dry_run)
        self.chk_dry.grid(row=0, column=0, sticky="w")
        self.chk_partial = ttk.Checkbutton(opts, text="Сохранять валидные строки при ошибках в других",
                                           variable=self.allow_partial)
        self.chk_partial.grid(row=0, column=1, sticky="w", padx=(pad(18), 0))
        opts.columnconfigure(1, weight=1)

        run_row = ttk.Frame(bottom)
        run_row.grid(row=1, column=0, sticky="we", pady=pad(10))
        self.run_button = ttk.Button(run_row, text="Импортировать", style="Accent.TButton",
                                     command=self._on_run)
        self.run_button.pack(side="left")
        self.status = tk.StringVar(value="Готово к запуску")
        self.status_label = ttk.Label(run_row, textvariable=self.status, style="Muted.TLabel")
        self.status_label.pack(side="left", padx=14)

        ttk.Label(run_row, text="Журнал операций", style="Muted.TLabel").pack(side="right")
        self.log_text = scrolledtext.ScrolledText(
            bottom, height=4, wrap="word", state="disabled", relief="flat", borderwidth=0,
            background=theme.CARD, highlightthickness=1, highlightbackground=theme.BORDER,
            font=(theme.MONO_FAMILY, max(8, theme.font(-1)[1])), padx=8, pady=6,
        )
        self.log_text.grid(row=2, column=0, sticky="nsew")
        self._refresh_mode()
        self._rebuild_tree()

    # Ширина столбцов задаётся долями ширины таблицы.
    _COL_PERCENT = (("fio", 0.31), ("keys", 0.19), ("position", 0.22), ("group", 0.15), ("photo", 0.13))

    def _fit_columns(self, event):
        total = max(event.width - 4, 300)
        for col, share in self._COL_PERCENT:
            self.tree.column(col, width=int(total * share))

    def _block_resize(self, event):
        if self.tree.identify_region(event.x, event.y) == "separator":
            return "break"

    def _refresh_mode(self):
        mode = self._active_mode
        new, view = mode == sheets.MODE_NEW, mode == sheets.MODE_ACCESS
        self.btn_add.pack_forget()
        self.btn_find.pack_forget()
        (self.btn_add if new else self.btn_find).pack()
        for w in (self.btn_xlsx, self.btn_template, self.chk_dry, self.chk_partial):
            w.configure(state="disabled" if view else "normal")
        self.panel_title.set("Новый профиль" if new else "Карточка для Access" if view else "Данные профиля")
        self.empty_hint.configure(text=_EMPTY_HINT[mode])
        self.btn_clear.configure(text="Убрать фото" if new else "Вернуть исходное")
        self._refresh_run_button()

    def _refresh_run_button(self):
        view = self._active_mode == sheets.MODE_ACCESS
        self.run_button.configure(
            text="Создать Access-базу…" if view else "Импортировать",
            state="disabled" if self.busy or (view and os.name != "nt") else "normal",
        )

    def _on_mode_change(self):
        mode = self.mode.get()
        if mode == self._active_mode:
            return
        previous = self.workspaces[self._active_mode]
        previous.selection = self._selected_index()
        previous.scroll = self.tree.yview()[0]
        self._active_mode = mode
        current = self.workspaces[mode]
        self.key_format.set(KEY_FORMATS[current.key_format])
        self._refresh_mode()
        self._rebuild_tree(select=current.selection)
        self.tree.yview_moveto(current.scroll)
        self._show_run_status(mode)
        self._write_log("\n".join(current.log) + "\n" if current.log else "", clear=True)

    def _on_format_change(self):
        current = self.workspaces[self._active_mode]
        old_fmt = current.key_format
        current.key_format = next(k for k, v in KEY_FORMATS.items() if v == self.key_format.get())
        for e in self.entries:
            if e.employee_id and e.keys.strip():
                e.keys = reformat_keys(e.keys, old_fmt, current.key_format)
        self._rebuild_tree(select=self._selected_index())

    def _key_format_code(self) -> str:
        return self.workspaces[self._active_mode].key_format

    # ------------------------------------------------------------------ table
    def _rebuild_tree(self, select: int = None):
        self.tree.delete(*self.tree.get_children())
        for i, e in enumerate(self.entries):
            self.tree.insert("", "end", iid=str(i), values=self._tree_values(e),
                             tags=("odd",) if i % 2 else ())
        if select is not None and 0 <= select < len(self.entries):
            self.tree.selection_set(str(select))
            self.tree.see(str(select))
        self.row_count.set(f"Строк: {len(self.entries)}")
        self.btn_clear_all.configure(state="normal" if self.entries else "disabled")
        self.btn_transfer.configure(state="normal" if self._transfer_sources() else "disabled")
        if self.entries:
            self.empty_hint.place_forget()
        else:
            self.empty_hint.place(in_=self.tree, relx=0.5, rely=0.5, anchor="center")
        self._load_selected()

    @staticmethod
    def _tree_values(e: Entry):
        return (e.fullname, e.keys, e.position, e.group, "да" if e.photo else "")

    def _selected_index(self):
        sel = self.tree.selection()
        return int(sel[0]) if sel else None

    def _load_selected(self):
        idx = self._selected_index()
        self._loading = True
        try:
            e = self.entries[idx] if idx is not None else Entry()
            self.v_name.set(e.fullname)
            self.v_keys.set(e.keys)
            self.v_pos.set(e.position)
            self.v_grp.set(e.group)
            self._show_thumb(e.photo)
        finally:
            self._loading = False
        has = idx is not None
        self.btn_delete.configure(state="normal" if has else "disabled")
        view = self._active_mode == sheets.MODE_ACCESS
        editable = has and not view
        from_db = has and self.entries[idx].employee_id is not None
        for w in (self.e_name, self.e_keys, self.c_pos, self.c_grp, self.btn_pick, self.btn_clear):
            w.configure(state="normal" if editable else "disabled")
        if from_db and not view:
            self.btn_revert.grid()
        else:
            self.btn_revert.grid_remove()

    def _on_revert(self):
        idx = self._selected_index()
        if idx is None:
            return
        e = self.entries[idx]
        if e.employee_id is None:
            return
        e.fullname = e.fullname_original
        e.keys = ", ".join(format_key(k, self._key_format_code()) for k in e.current_keys)
        e.position, e.group, e.photo = e.position_original, e.group_original, e.photo_original
        self.tree.item(str(idx), values=self._tree_values(e))
        self._load_selected()

    def _bind_wheel(self, outer, canvas):
        """Колесо мыши прокручивает панель, пока указатель над ней."""
        def on_wheel(event):
            if not str(event.widget).startswith(f"{outer}."):
                return
            bbox = canvas.bbox("all")
            if not bbox or bbox[3] <= canvas.winfo_height():
                return
            up = getattr(event, "num", 0) == 4 or getattr(event, "delta", 0) > 0
            canvas.yview_scroll(-3 if up else 3, "units")

        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.root.bind_all(seq, on_wheel, add="+")

    def _on_edit(self):
        if self._loading:
            return
        idx = self._selected_index()
        if idx is None:
            return
        e = self.entries[idx]
        e.fullname, e.keys = self.v_name.get(), self.v_keys.get()
        e.position, e.group = self.v_pos.get(), self.v_grp.get()
        self.tree.item(str(idx), values=self._tree_values(e))

    def _on_export_photo(self):
        idx = self._selected_index()
        photo = self.entries[idx].photo if idx is not None else None
        if not photo:
            return
        name = self.entries[idx].fullname.strip().replace("/", "_") or "photo"
        path = filedialog.asksaveasfilename(
            title="Сохранить фото", defaultextension=".jpg", initialfile=f"{name}.jpg",
            filetypes=[("JPEG", "*.jpg"), ("PNG", "*.png"), ("BMP", "*.bmp")],
        )
        if not path:
            return
        try:
            im = Image.open(io.BytesIO(photo))
            if path.lower().endswith((".jpg", ".jpeg", ".bmp")):
                im = im.convert("RGB")
            im.save(path)
        except Exception as exc:
            messagebox.showerror("Фото", f"Не удалось сохранить фото:\n{exc}")

    def _show_thumb(self, photo):
        self.btn_export.configure(state="normal" if photo else "disabled")
        if not photo:
            self._thumb = None
            self.thumb_label.configure(image="", text="Нет фото")
            return
        try:
            im = Image.open(io.BytesIO(photo))
            im.thumbnail(tuple(theme.px(side) for side in _PHOTO_SIZE))
            self._thumb = ImageTk.PhotoImage(im)
        except Exception:
            self._thumb = None
            self.thumb_label.configure(image="", text="Ошибка фото")
            return
        self.thumb_label.configure(image=self._thumb, text="")

    def _on_add_row(self):
        self.entries.append(Entry())
        self._rebuild_tree(select=len(self.entries) - 1)
        self.e_name.focus_set()

    def _transfer_sources(self):
        sources = {}
        for mode, workspace in self.workspaces.items():
            if mode != self._active_mode:
                people = _people(workspace.entries)
                if people:
                    sources[_MODES[mode]] = (mode, people)
        return sources

    def _on_transfer(self):
        sources = self._transfer_sources()
        if not sources:
            return
        dlg = WorkspaceImportDialog(self.root, sources)
        self.root.wait_window(dlg)
        if dlg.result is None:
            return
        source, selected, action = dlg.result
        try:
            entries = sheets.transfer_entries(self.entries, selected, self._active_mode,
                                              self.workspaces[source].key_format, self._key_format_code(), action)
        except ValueError as exc:
            messagebox.showerror("Импорт", str(exc))
            return
        self.entries[:] = entries
        self._rebuild_tree(select=0 if entries else None)

    def _on_find(self):
        dlg = SearchDialog(self.root, self.cfg, self._key_format_code(), self.groups)
        self.root.wait_window(dlg)
        known = {e.employee_id for e in self.entries if e.employee_id}
        chosen = [(i, fio) for i, fio, _p, _k in dlg.result if i not in known]
        if not chosen:
            return
        try:
            profiles = db.fetch_profiles(self.cfg, [i for i, _ in chosen])
        except Exception as exc:
            messagebox.showerror("Профили", f"Не удалось загрузить данные сотрудников:\n{exc}")
            return
        for emp_id, fio in chosen:
            p = profiles[emp_id]
            fmt = self._key_format_code()
            self.entries.append(Entry(
                fullname=fio, fullname_original=fio, employee_id=emp_id,
                keys=", ".join(format_key(k, fmt) for k in p["keys"]),
                photo=p["photo"], photo_original=p["photo"],
                position=p["position"], position_original=p["position"],
                group=p["group"], group_original=p["group"], current_keys=p["keys"],
            ))
        self._rebuild_tree(select=len(self.entries) - 1)

    def _on_clear_all(self):
        if self.entries and messagebox.askyesno("Очистить таблицу", "Удалить все строки таблицы?"):
            self.entries.clear()
            self._rebuild_tree()

    def _on_delete(self):
        idx = self._selected_index()
        if idx is None:
            return
        del self.entries[idx]
        self._rebuild_tree(select=min(idx, len(self.entries) - 1))

    # ------------------------------------------------------------------ photo
    def _on_pick_photo(self):
        idx = self._selected_index()
        if idx is None:
            messagebox.showinfo("Фото", "Сначала выберите или добавьте строку.")
            return
        path = filedialog.askopenfilename(title="Фото", filetypes=_IMAGE_TYPES)
        if not path:
            return
        side = int(self.cfg["photo_max_side"]) if str(self.cfg["photo_max_side"]).isdigit() else 800
        data, ratio = cropper.pick_and_crop(self.root, path, self.cfg["photo_ratio"], side)
        if ratio != self.cfg["photo_ratio"]:
            self.cfg["photo_ratio"] = ratio
            try:
                settings.save(self.cfg)
            except OSError:
                pass
        if data:
            self.entries[idx].photo = data
            self.tree.item(str(idx), values=self._tree_values(self.entries[idx]))
            self._show_thumb(data)

    def _on_clear_photo(self):
        idx = self._selected_index()
        if idx is not None:
            e = self.entries[idx]
            e.photo = e.photo_original
            self.tree.item(str(idx), values=self._tree_values(e))
            self._show_thumb(e.photo)

    # ------------------------------------------------------------------ excel
    def _on_load_xlsx(self):
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not path:
            return
        try:
            loaded = sheets.load_xlsx_entries(path)
        except Exception as exc:
            messagebox.showerror("Excel", str(exc))
            return
        self.entries.extend(loaded)
        self._rebuild_tree(select=len(self.entries) - 1)
        self._set_run_status(self._active_mode, f"Загружено строк из Excel: {len(loaded)}")

    def _on_save_template(self):
        mode = self._active_mode
        dest = filedialog.asksaveasfilename(
            title="Куда сохранить шаблон", defaultextension=".xlsx",
            initialfile="add_keys.xlsx" if mode == sheets.MODE_ADD else "new_profiles.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not dest:
            return
        try:
            sheets.create_from_template(mode, dest, self.positions, self.groups)
        except Exception as exc:
            messagebox.showerror("Не удалось создать файл", str(exc))
            return
        if not sheets.open_in_editor(dest):
            messagebox.showinfo("Шаблон", f"Файл создан: {dest}")

    def _on_run(self):
        if self._active_mode == sheets.MODE_ACCESS:
            self._on_make_access()
        else:
            self._on_import()

    def _on_make_access(self):
        if self.busy:
            return
        if os.name != "nt":
            messagebox.showinfo("Access", "Создание Access-базы доступно только в Windows.")
            return
        entries = deepcopy([e for e in self.entries if e.fullname.strip() and not e.fullname.startswith("#")])
        if not entries:
            messagebox.showerror("Access", "В таблице нет строк для карточек.")
            return
        dest = filedialog.asksaveasfilename(title="Файл Access", defaultextension=".accdb",
                                            initialfile="cards.accdb", filetypes=[("Access", "*.accdb")])
        if not dest:
            return
        mode = self._active_mode
        cfg = self.cfg.copy()
        self._begin_run(mode, "Создаю Access-базу…")

        def log(message):
            self.queue.put(("line", (mode, message)))

        def worker():
            code = importer.OK
            try:
                ids = [e.employee_id for e in entries if e.employee_id]
                from_db = db.fetch_cards(cfg, ids) if ids else {}
                cards = []
                for e in entries:
                    card = from_db.get(e.employee_id)
                    cards.append(card or {"fullname": e.fullname.strip(), "position": e.position.strip() or None,
                                          "photo": e.photo})
                access_export.export_cards(dest, cards, cfg, log)
                log(f"Готово: {dest} (карточек: {len(cards)})")
            except Exception as exc:
                log(f"ОШИБКА Access: {exc}")
                code = importer.FAILED_TO_START
            self.queue.put(("done", (mode, code)))

        threading.Thread(target=worker, daemon=True).start()

    # ------------------------------------------------------------------ lookups
    def _load_lookups_async(self, show_errors: bool = False):
        self._lookup_request += 1
        request = self._lookup_request
        if not self.cfg.get("dbname"):
            self._set_lookups([], [])
            if show_errors:
                messagebox.showinfo("Списки", "Сначала заполните подключение на вкладке «Настройки».")
            return

        cfg = self.cfg.copy()
        self.lookup_status.set("Загружаю списки…")

        def worker():
            try:
                self.queue.put(("lookups", (request, db.fetch_lookups(cfg))))
            except Exception as exc:
                self.queue.put(("lookups_error", (request, str(exc), show_errors)))

        threading.Thread(target=worker, daemon=True).start()

    def _set_lookups(self, positions, groups):
        self.positions, self.groups = positions, groups
        self.c_pos.configure(values=sorted({n for _, n in positions if n}))
        self.c_grp.configure(values=sorted({n for _, n in groups if n}))
        self.lookup_status.set("")

    # ------------------------------------------------------------------ setup tab
    def _build_setup(self, tab: ttk.Frame):
        pad = theme.px
        tab.columnconfigure((0, 1), weight=1, uniform="settings")
        self.vars = {}

        def section(parent, title, fields):
            box = ttk.LabelFrame(parent, text=title, padding=pad(14))
            box.pack(fill="x", pady=(0, pad(12)))
            box.columnconfigure(1, weight=1)
            for r, (key, label) in enumerate(fields):
                self.vars[key] = tk.StringVar(value=str(self.cfg[key]))
                ttk.Label(box, text=label, style="Card.TLabel").grid(
                    row=r, column=0, sticky="w", pady=pad(4), padx=(0, pad(12)))
                ttk.Entry(box, textvariable=self.vars[key], show="*" if key == "password" else "",
                          width=16).grid(row=r, column=1, sticky="ew", pady=pad(3))
            return box

        connection = ttk.Frame(tab, padding=(0, 0, pad(8), 0))
        connection.grid(row=0, column=0, sticky="new")
        preferences = ttk.Frame(tab, padding=(pad(8), 0, 0, 0))
        preferences.grid(row=0, column=1, sticky="new")

        section(connection, "Подключение к БД RusGuard", [
            ("host", "Хост"), ("port", "Порт"), ("dbname", "База данных"),
            ("user", "Пользователь"), ("password", "Пароль"),
        ])
        access = section(connection, "Access", [
            ("access_table", "Таблица"), ("access_max_photo_dimension", "Макс. размер фото, px"),
        ])
        self.vars["access_position_case"] = tk.StringVar(value=self.cfg["access_position_case"])
        ttk.Label(access, text="Регистр должности", style="Card.TLabel").grid(
            row=2, column=0, sticky="w", pady=pad(4), padx=(0, pad(12)))
        ttk.Combobox(access, textvariable=self.vars["access_position_case"], values=["lower", "asis"],
                     state="readonly", width=10).grid(row=2, column=1, sticky="ew", pady=pad(3))

        interface = section(preferences, "Фото и интерфейс", [
            ("photo_max_side", "Макс. сторона фото, px"),
            ("ui_scale", "Масштаб интерфейса, %"),
        ])
        ttk.Label(interface, text="Масштаб применяется после перезапуска.", style="CardMuted.TLabel").grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(pad(4), 0))

        keys_box = section(preferences, "Ключи", [])
        self.default_format = tk.StringVar(value=KEY_FORMATS.get(self.cfg["key_format"], KEY_FORMATS["dec"]))
        ttk.Label(keys_box, text="Формат по умолчанию", style="Card.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, pad(12)))
        ttk.Combobox(keys_box, textvariable=self.default_format, values=list(KEY_FORMATS.values()),
                     state="readonly", width=15).grid(row=0, column=1, sticky="ew")

        self.update_panel = UpdatePanel(preferences, self.root, self._confirm_update)
        self.update_panel.pack(fill="x", pady=(0, pad(12)))

        row = ttk.Frame(tab)
        row.grid(row=1, column=0, columnspan=2, sticky="ew")
        ttk.Button(row, text="Сохранить", style="Accent.TButton", command=self._on_save_settings).pack(side="left")
        ttk.Button(row, text="Проверить подключение", command=self._on_test).pack(side="left", padx=pad(8))
        ttk.Label(tab, text=f"Файл настроек: {settings.settings_path()}", style="Muted.TLabel").grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(pad(10), 0))

    def _collect_settings(self) -> dict:
        cfg = dict(self.cfg)
        cfg.update({k: v.get().strip() if k != "password" else v.get() for k, v in self.vars.items()})
        cfg["key_format"] = next(k for k, v in KEY_FORMATS.items() if v == self.default_format.get())
        return cfg

    def _confirm_update(self, tag: str) -> bool:
        if self.busy:
            messagebox.showinfo("Обновления", "Дождитесь завершения операции.", parent=self.root)
            return False
        details = [f"Установить {tag}? Приложение перезапустится после загрузки."]
        if any(workspace.entries for workspace in self.workspaces.values()):
            details.append("Текущие списки профилей будут очищены при перезапуске.")
        if self._collect_settings() != self.cfg:
            details.append("Несохранённые настройки будут потеряны.")
        return messagebox.askyesno("Обновления", "\n\n".join(details), parent=self.root)

    def _on_close(self):
        if not self.update_panel.cancel_download():
            self.root.destroy()

    def _on_save_settings(self):
        cfg = self._collect_settings()
        try:
            settings.save(cfg)
        except OSError as exc:
            messagebox.showerror("Не удалось сохранить", str(exc))
            return
        if any(self.cfg[key] != cfg[key] for key in ("host", "port", "dbname", "user", "password")):
            self._set_lookups([], [])
        self.cfg = cfg
        self._load_lookups_async()
        messagebox.showinfo("Настройки", "Сохранено.")

    def _on_test(self):
        try:
            positions, groups = db.fetch_lookups(self._collect_settings())
        except Exception as exc:
            messagebox.showerror("Подключение", str(exc))
            return
        messagebox.showinfo("Подключение", f"Успешно. Должностей: {len(positions)}, групп: {len(groups)}.")

    # ------------------------------------------------------------------ import
    def _on_import(self):
        if self.busy:
            return
        entries = deepcopy(self.entries)
        if not entries:
            messagebox.showerror("Проверьте таблицу", "Таблица пуста.")
            return
        mode = self._active_mode
        args = (self.cfg.copy(), mode, entries, self._key_format_code(),
                self.dry_run.get(), self.allow_partial.get())
        self._begin_run(mode, "Выполняется…")

        def worker():
            try:
                code = importer.run_import(*args, log=lambda m: self.queue.put(("line", (mode, m))))
            except Exception as exc:
                self.queue.put(("line", (mode, f"НЕОЖИДАННАЯ ОШИБКА: {exc}")))
                code = importer.FAILED_TO_START
            self.queue.put(("done", (mode, code)))

        threading.Thread(target=worker, daemon=True).start()

    def _begin_run(self, mode, text):
        self.busy = True
        self._refresh_run_button()
        self._set_run_status(mode, text)
        self.workspaces[mode].log.clear()
        self._write_log("", clear=True)

    def _set_run_status(self, mode, text, color=theme.MUTED):
        self.workspaces[mode].status = text, color
        if mode == self._active_mode:
            self._show_run_status(mode)

    def _show_run_status(self, mode):
        text, color = self.workspaces[mode].status
        self.status.set(text)
        self.status_label.configure(foreground=color)

    def _write_log(self, text, *, clear=False):
        self.log_text.configure(state="normal")
        if clear:
            self.log_text.delete("1.0", "end")
        self.log_text.insert("end", text)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _poll(self):
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "line":
                    mode, line = payload
                    self.workspaces[mode].log.append(line)
                    if mode == self._active_mode:
                        self._write_log(line + "\n")
                elif kind == "done":
                    mode, code = payload
                    self.busy = False
                    self._refresh_run_button()
                    self._set_run_status(mode, *_STATUS.get(code, ("Завершено", theme.MUTED)))
                elif kind == "lookups":
                    request, lookups = payload
                    if request == self._lookup_request:
                        self._set_lookups(*lookups)
                elif kind == "lookups_error":
                    request, message, show = payload
                    if request == self._lookup_request:
                        self.lookup_status.set("Списки недоступны")
                        if show:
                            messagebox.showerror("Списки", message)
        except queue.Empty:
            pass
        self.root.after(80, self._poll)


def main():
    root = tk.Tk()
    scale = str(settings.load().get("ui_scale", "100")).strip()
    theme.apply(root, int(scale) if scale.isdigit() else 100)
    root.withdraw()
    if not login.ensure_unlocked(root):
        root.destroy()
        return
    root.deiconify()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
