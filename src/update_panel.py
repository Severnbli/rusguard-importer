"""Панель проверки и установки обновлений в настройках."""

from __future__ import annotations

import queue
import threading
import tkinter as tk
import webbrowser
from tkinter import messagebox, ttk

import theme
import updates


class UpdatePanel(ttk.LabelFrame):
    def __init__(self, parent, root, confirm_install):
        pad = theme.px
        super().__init__(parent, text="Обновления", padding=pad(14))
        self.root = root
        self.confirm_install = confirm_install
        self.installation = updates.current_installation()
        self.release = None
        self.cancelled = None
        self.progress_dialog = None

        version = updates.VERSION or "сборка разработки"
        ttk.Label(self, text=f"Текущая версия: {version}", style="Card.TLabel").pack(anchor="w")
        self.status = tk.StringVar()
        ttk.Label(self, textvariable=self.status, style="CardMuted.TLabel", wraplength=pad(330)).pack(
            fill="x", pady=(pad(4), pad(8)))

        buttons = ttk.Frame(self, style="Panel.TFrame")
        buttons.pack(fill="x")
        self.action = ttk.Button(buttons, text="Проверить обновления", command=self._check)
        self.action.pack(side="left")
        ttk.Button(buttons, text="Релизы GitHub", command=lambda: webbrowser.open(updates.RELEASES_URL)).pack(
            side="left", padx=(pad(6), 0))

    def _check(self):
        self.action.state(["disabled"])
        self.status.set("Проверяю релизы GitHub…")
        self._run_job(lambda progress: updates.check_for_update(self.installation), self._show_release)

    def _show_release(self, release, error):
        self.release = release
        self.action.state(["!disabled"])
        if error:
            self.status.set("Не удалось проверить обновления.")
            messagebox.showerror("Обновления", str(error), parent=self.root)
        elif release is None:
            self.status.set("Установлена последняя версия.")
        elif release.asset is None:
            self.status.set(f"Доступен релиз {release.tag}. Откройте релизы GitHub для обновления.")
        else:
            self.status.set(f"Доступна версия {release.tag}.")
            self.action.configure(text="Скачать и установить", command=self._download)

    def _download(self):
        if not self.confirm_install(self.release.tag):
            return
        pad = theme.px
        asset = self.release.asset
        self.cancelled = threading.Event()
        self.progress_dialog = dialog = tk.Toplevel(self.root)
        dialog.title("Обновление RusGuard Importer")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        dialog.protocol("WM_DELETE_WINDOW", self.cancel_download)
        body = ttk.Frame(dialog, padding=pad(18))
        body.pack(fill="both", expand=True)
        self.download_status = tk.StringVar(value=f"Загружаю {self.release.tag}…")
        ttk.Label(body, textvariable=self.download_status).pack(anchor="w")
        self.progress = ttk.Progressbar(body, length=pad(320), maximum=asset.size)
        self.progress.pack(fill="x", pady=pad(12))
        self.cancel_button = ttk.Button(body, text="Отмена", command=self.cancel_download)
        self.cancel_button.pack(anchor="e")
        dialog.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dialog.winfo_reqwidth()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dialog.winfo_reqheight()) // 2
        dialog.geometry(f"+{x}+{y}")
        self.cancel_button.focus_set()
        dialog.grab_set()
        self._run_job(
            lambda progress: updates.download(asset, self.installation, progress, self.cancelled),
            self._apply_download,
        )

    def cancel_download(self) -> bool:
        if self.cancelled is None:
            return False
        self.cancelled.set()
        self.download_status.set("Отменяю загрузку…")
        self.cancel_button.state(["disabled"])
        return True

    def _apply_download(self, staged, error):
        cancelled = self.cancelled.is_set() or isinstance(error, updates.DownloadCancelled)
        self.progress_dialog.destroy()
        self.progress_dialog = self.cancelled = None
        if cancelled:
            if staged:
                staged.unlink(missing_ok=True)
            self.status.set("Загрузка отменена.")
            return
        if error:
            self.status.set("Не удалось загрузить обновление.")
            messagebox.showerror("Обновления", str(error), parent=self.root)
            return
        try:
            updates.install(staged, self.installation)
        except updates.RestartRequired:
            messagebox.showinfo("Обновление установлено", "Запустите приложение вручную.", parent=self.root)
        except OSError as exc:
            staged.unlink(missing_ok=True)
            self.status.set("Не удалось установить обновление.")
            messagebox.showerror("Обновления", str(exc), parent=self.root)
            return
        self.root.destroy()

    def _run_job(self, job, complete):
        result = queue.Queue()

        def worker():
            try:
                value = job(lambda size: result.put(("progress", size)))
            except Exception as exc:
                result.put(("error", exc))
            else:
                result.put(("done", value))

        def poll():
            try:
                while True:
                    kind, value = result.get_nowait()
                    if kind == "progress":
                        self.progress.configure(value=value)
                    elif kind == "done":
                        complete(value, None)
                        return
                    else:
                        complete(None, value)
                        return
            except queue.Empty:
                self.after(80, poll)

        threading.Thread(target=worker, daemon=True).start()
        self.after(80, poll)
