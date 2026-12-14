"""Проверка релизов GitHub и обновление переносимой сборки."""

from __future__ import annotations

import base64
import hashlib
import json
import os
import platform
import re
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from urllib.request import Request, urlopen

_REPO = "Severnbli/rusguard-importer"
RELEASES_URL = f"https://github.com/{_REPO}/releases"
_LATEST_URL = f"https://api.github.com/repos/{_REPO}/releases/latest"
_VERSION_RE = re.compile(r"v?(\d+)\.(\d+)\.(\d+)")
_TIMEOUT = 20


def _read_version() -> str:
    directory = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1]))
    try:
        version = (directory / "build-version.txt").read_text(encoding="utf-8-sig").strip()
    except OSError:
        return ""
    return version if _VERSION_RE.fullmatch(version) else ""


VERSION = _read_version()


@dataclass(frozen=True)
class Installation:
    executable: Path
    asset_name: str


@dataclass(frozen=True)
class Asset:
    url: str
    size: int
    sha256: str


@dataclass(frozen=True)
class Release:
    tag: str
    asset: Asset | None


class DownloadCancelled(Exception):
    pass


class RestartRequired(Exception):
    """Файл обновлён, приложение нужно запустить вручную."""


def _version_parts(tag: str) -> tuple[int, ...]:
    match = _VERSION_RE.fullmatch(tag)
    if match is None:
        return ()
    return tuple(int(part) for part in match.groups())


def current_installation() -> Installation | None:
    if not getattr(sys, "frozen", False) or not _version_parts(VERSION):
        return None
    if sys.platform == "win32":
        return Installation(Path(sys.executable).resolve(), "RusGuardImporter.exe")
    appimage = os.environ.get("APPIMAGE")
    if sys.platform == "linux" and platform.machine() == "x86_64" and appimage:
        return Installation(Path(appimage).resolve(), "RusGuardImporter-x86_64.AppImage")
    return None


def _request(url: str, accept: str) -> Request:
    return Request(url, headers={"Accept": accept, "User-Agent": f"RusGuardImporter/{VERSION or 'dev'}"})


def check_for_update(installation: Installation | None) -> Release | None:
    request = _request(_LATEST_URL, "application/vnd.github+json")
    with urlopen(request, timeout=_TIMEOUT) as response:
        data = json.load(response)
    tag = data["tag_name"]
    latest = _version_parts(tag)
    if not latest or data.get("draft") or data.get("prerelease"):
        raise ValueError("GitHub не вернул стабильный релиз с номером версии.")
    if latest <= _version_parts(VERSION):
        return None

    if installation:
        url = f"{RELEASES_URL}/download/{tag}/{installation.asset_name}"
        for item in data["assets"]:
            digest = item.get("digest") or ""
            if (
                item["name"] == installation.asset_name
                and item["browser_download_url"] == url
                and item["size"] > 0
                and re.fullmatch(r"sha256:[0-9a-f]{64}", digest)
            ):
                return Release(tag, Asset(url, item["size"], digest.removeprefix("sha256:")))
    return Release(tag, None)


def download(asset: Asset, installation: Installation, progress, cancelled) -> Path:
    """Скачивает файл рядом с приложением, чтобы его можно было заменить атомарно."""
    if cancelled.is_set():
        raise DownloadCancelled()
    digest = hashlib.sha256()
    received = 0
    output = tempfile.NamedTemporaryFile(
        dir=installation.executable.parent, prefix=".rusguard-update-", suffix=".tmp", delete=False,
    )
    staged = Path(output.name)
    try:
        with output:
            request = _request(asset.url, "application/octet-stream")
            with urlopen(request, timeout=_TIMEOUT) as response:
                while not cancelled.is_set():
                    chunk = response.read(256 * 1024)
                    if not chunk:
                        break
                    received += len(chunk)
                    if received > asset.size:
                        raise ValueError("Размер файла превышает размер, указанный в релизе.")
                    digest.update(chunk)
                    output.write(chunk)
                    progress(received)
            if cancelled.is_set():
                raise DownloadCancelled()
            if received != asset.size or digest.hexdigest() != asset.sha256:
                raise ValueError("Размер или контрольная сумма файла не совпадает с релизом.")
            output.flush()
            os.fsync(output.fileno())
    except Exception:
        staged.unlink(missing_ok=True)
        raise
    return staged


def install(staged: Path, installation: Installation) -> None:
    target = installation.executable
    env = {**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"}
    if sys.platform == "win32":
        _schedule_windows(staged, target, env)
        return

    staged.chmod(target.stat().st_mode & 0o777)
    os.replace(staged, target)
    for name in ("APPIMAGE", "APPDIR", "ARGV0", "OWD", "LD_LIBRARY_PATH"):
        env.pop(name, None)
    original_library_path = env.pop("LD_LIBRARY_PATH_ORIG", None)
    if original_library_path is not None:
        env["LD_LIBRARY_PATH"] = original_library_path
    try:
        subprocess.Popen([str(target)], env=env, cwd=target.parent, start_new_session=True)
    except OSError as exc:
        raise RestartRequired(str(exc)) from exc


def _schedule_windows(staged: Path, target: Path, env: dict) -> None:
    import ctypes

    powershell = Path(os.environ["SystemRoot"]) / "System32/WindowsPowerShell/v1.0/powershell.exe"
    env.update(RUSGUARD_UPDATE_SOURCE=str(staged), RUSGUARD_UPDATE_TARGET=str(target),
               RUSGUARD_UPDATE_PID=str(os.getpid()))
    command = base64.b64encode(_WINDOWS_INSTALL.encode("utf-16-le")).decode("ascii")
    # PyInstaller наследует каталог DLL дочерним процессам.
    kernel = ctypes.windll.kernel32
    kernel.SetDllDirectoryW(None)
    try:
        subprocess.Popen(
            [str(powershell), "-NoProfile", "-NonInteractive", "-EncodedCommand", command],
            env=env, cwd=target.parent, creationflags=subprocess.CREATE_NO_WINDOW,
        )
    finally:
        kernel.SetDllDirectoryW(getattr(sys, "_MEIPASS", None))


_WINDOWS_INSTALL = """
$ErrorActionPreference = 'Stop'
$source = $env:RUSGUARD_UPDATE_SOURCE
$target = $env:RUSGUARD_UPDATE_TARGET
$appId = [int]$env:RUSGUARD_UPDATE_PID
Remove-Item Env:RUSGUARD_UPDATE_SOURCE, Env:RUSGUARD_UPDATE_TARGET, Env:RUSGUARD_UPDATE_PID
try {
    $app = Get-Process -Id $appId -ErrorAction SilentlyContinue
    if ($app -and -not $app.WaitForExit(20000)) {
        throw 'Приложение не завершилось вовремя.'
    }

    # После выхода приложения загрузчик PyInstaller может ещё удерживать EXE.
    for ($attempt = 0; ; $attempt++) {
        try {
            [IO.File]::Replace($source, $target, [NullString]::Value)
            break
        } catch {
            if ($attempt -ge 15 -or $_.Exception.InnerException -isnot [IO.IOException]) { throw }
            Start-Sleep -Milliseconds 500
        }
    }
    Start-Process -FilePath $target -WorkingDirectory ([IO.Path]::GetDirectoryName($target))
} catch {
    Add-Type -AssemblyName System.Windows.Forms
    [void][Windows.Forms.MessageBox]::Show(
        "Не удалось завершить обновление. Запустите приложение вручную.`n$($_.Exception.Message)",
        'RusGuard Importer')
} finally {
    Remove-Item -LiteralPath $source -Force -ErrorAction SilentlyContinue
}
"""
