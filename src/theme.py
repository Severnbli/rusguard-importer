# -*- coding: utf-8 -*-
"""Единое оформление приложения (ttk, тема clam) с масштабированием интерфейса."""

from __future__ import annotations

import os
import tkinter as tk
from tkinter import ttk

from PIL import Image, ImageDraw, ImageTk

BG = "#eef3f6"
CARD = "#ffffff"
FG = "#172b3b"
MUTED = "#4d6474"
BORDER = "#c8d6df"
ACCENT = "#096c69"
ACCENT_DARK = "#065653"
BRAND = "#122e3d"
SOFT = "#e2eaef"
HOVER = "#d6e4eb"
DISABLED = "#edf1f4"
OK, WARN, ERR = "#15803d", "#b45309", "#b91c1c"
ZEBRA = "#f4f8fa"

FONT_FAMILY = "Segoe UI" if os.name == "nt" else "DejaVu Sans"
MONO_FAMILY = "Consolas" if os.name == "nt" else "DejaVu Sans Mono"
SCALE = 1.0
_images: list = []  # ссылки на PhotoImage, иначе их удалит сборщик мусора
BASE_SIZE = 11


def px(value: float) -> int:
    """Размер в пикселях с учётом масштаба интерфейса."""
    return round(value * SCALE)


def font(delta: int = 0, bold: bool = False) -> tuple:
    size = max(7, round((BASE_SIZE + delta) * SCALE))
    return (FONT_FAMILY, size, "bold") if bold else (FONT_FAMILY, size)


def _checkbox_image(size: int, checked: bool, disabled: bool) -> tk.PhotoImage:
    k = 4  # рисуем в увеличенном размере и сжимаем для сглаживания краёв
    big = size * k
    im = Image.new("RGBA", (big, big), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    fill = DISABLED if disabled else (ACCENT if checked else CARD)
    border = BORDER if disabled else (ACCENT if checked else MUTED)
    d.rounded_rectangle((k, k, big - k - 1, big - k - 1), radius=big // 5, fill=fill, outline=border, width=2 * k)
    if checked:
        w = max(2, big // 9)
        pts = [(big * 0.24, big * 0.52), (big * 0.43, big * 0.70), (big * 0.77, big * 0.30)]
        d.line(pts, fill="#ffffff", width=w, joint="curve")
    photo = ImageTk.PhotoImage(im.resize((size, size), Image.LANCZOS))
    _images.append(photo)
    return photo


def _install_checkbutton(style: ttk.Style) -> None:
    size = px(20)
    off, on = _checkbox_image(size, False, False), _checkbox_image(size, True, False)
    off_dis, on_dis = _checkbox_image(size, False, True), _checkbox_image(size, True, True)
    style.element_create(
        "Big.Check.indicator", "image", str(off),
        ("selected", "disabled", str(on_dis)), ("selected", str(on)), ("disabled", str(off_dis)),
        sticky="w",
    )
    style.layout("TCheckbutton", [
        ("Checkbutton.padding", {"sticky": "nswe", "children": [
            ("Big.Check.indicator", {"side": "left", "sticky": ""}),
            ("Checkbutton.focus", {"side": "left", "sticky": "w", "children": [
                ("Checkbutton.label", {"sticky": "nswe"}),
            ]}),
        ]}),
    ])


def apply(root: tk.Tk, scale_percent: int = 100) -> None:
    global SCALE
    SCALE = min(max(scale_percent, 80), 250) / 100
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    root.configure(background=BG)
    root.option_add("*Listbox.font", font())
    root.option_add("*TCombobox*Listbox.font", font())
    root.option_add("*Listbox.background", CARD)
    root.option_add("*Listbox.selectBackground", ACCENT)
    root.option_add("*Listbox.selectForeground", CARD)

    # Убираем прокрутку значений только у закрытых комбобоксов.
    for sequence in root.bind_class("TCombobox"):
        if "MouseWheel" in sequence or sequence in ("<Button-4>", "<Button-5>"):
            root.unbind_class("TCombobox", sequence)

    style.configure(".", background=BG, foreground=FG, font=font(), bordercolor=BORDER,
                    lightcolor=BORDER, darkcolor=BORDER, focuscolor=ACCENT)
    style.configure("TLabel", background=BG, foreground=FG)
    style.configure("Muted.TLabel", foreground=MUTED)
    style.configure("Brand.TFrame", background=BRAND)
    style.configure("Brand.TLabel", background=BRAND, foreground=CARD, font=font(10, True))
    style.configure("Card.TFrame", background=CARD, relief="solid", borderwidth=1)
    style.configure("Card.TLabel", background=CARD)
    style.configure("CardMuted.TLabel", background=CARD, foreground=MUTED)
    style.configure("Panel.TFrame", background=CARD)
    style.configure("Card.TCheckbutton", background=CARD)
    style.map("Card.TCheckbutton", background=[("active", CARD)])
    style.configure("CardTitle.TLabel", background=CARD, font=font(1, True))
    style.configure("Photo.TFrame", background=SOFT)
    style.configure("Photo.TLabel", background=SOFT, foreground=MUTED, anchor="center")
    _install_checkbutton(style)
    style.configure("TCheckbutton", background=BG, padding=px(4))
    style.map("TCheckbutton", background=[("active", BG)])
    style.configure("TLabelframe", background=CARD, bordercolor=BORDER, relief="solid", borderwidth=1)
    style.configure("TLabelframe.Label", background=BG, foreground=FG, font=font(0, True))

    style.configure("TButton", padding=(px(10), px(7)), background=CARD, foreground=FG, relief="flat")
    style.map("TButton", background=[("disabled", DISABLED), ("active", HOVER)],
              foreground=[("disabled", "#637786")])
    style.configure("Accent.TButton", background=ACCENT, foreground="#ffffff", font=font(1, True),
                    bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT, focuscolor=CARD,
                    padding=(px(18), px(9)))
    style.map("Accent.TButton", background=[("disabled", DISABLED), ("active", ACCENT_DARK)],
              foreground=[("disabled", "#637786")], bordercolor=[("disabled", BORDER)],
              lightcolor=[("disabled", BORDER)], darkcolor=[("disabled", BORDER)])
    style.configure("Danger.TButton", foreground=ERR)

    style.configure("Seg.Toolbutton", padding=(px(16), px(9)), background=SOFT, foreground=FG,
                    relief="flat", font=font(0, True))
    style.map("Seg.Toolbutton", background=[("selected", ACCENT), ("active", HOVER)],
              foreground=[("selected", CARD)], focuscolor=[("selected", CARD)])

    style.configure("TEntry", padding=px(6), fieldbackground=CARD)
    style.configure("TCombobox", padding=px(6), fieldbackground=CARD, arrowsize=px(12), arrowcolor=MUTED)
    style.map("TCombobox", fieldbackground=[("disabled", DISABLED), ("readonly", CARD)])
    style.map("TEntry", fieldbackground=[("disabled", DISABLED)])
    style.configure("TScrollbar", arrowsize=px(13), background=SOFT, troughcolor=ZEBRA)

    style.configure("Treeview", rowheight=px(34), background=CARD, fieldbackground=CARD, borderwidth=0)
    style.configure("Treeview.Heading", font=font(0, True), background=SOFT,
                    padding=(px(6), px(7)), relief="flat")
    style.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "#ffffff")])
    style.map("Treeview.Heading", background=[("active", HOVER)])

    style.configure("TNotebook", background=BG, borderwidth=0)
    style.configure("TNotebook.Tab", padding=(px(18), px(7)), background=BG, font=font(0, True))
    style.map("TNotebook.Tab", background=[("selected", CARD), ("active", HOVER)],
              foreground=[("selected", ACCENT)])
    style.configure("TScale", background=CARD)
    style.configure("TPanedwindow", background=BG)
    style.configure("Sash", sashthickness=px(8), gripcount=0, background=BG)
