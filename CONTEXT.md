# RusGuard Importer context

RusGuard Importer is a Russian-language Tkinter desktop app for creating and editing RusGuard profiles in PostgreSQL and exporting employee cards to Microsoft Access.

## Code map

| Area | Files |
| --- | --- |
| Main window, profile lists, search, settings | `src/app.py`, `src/theme.py` |
| Validation, Excel templates, key formats | `src/sheets.py`, `src/keys.py`, `templates/` |
| PostgreSQL queries and import transactions | `src/db.py`, `src/importer.py` |
| Access export and photo cropping | `src/access_export.py`, `src/cropper.py` |
| Sign-in and encrypted settings | `src/login.py`, `src/settings.py` |
| GitHub Releases updater | `src/update_panel.py`, `src/updates.py`, `tests/test_updates.py` |

The **Профили** workspace switches between creation, editing, and Access export. Each mode keeps its rows, key format, table selection, scroll position, and operation log in memory for the session. Import workers use a copy of the active list and report results to the mode that started them. Dry-run is on by default. Access export requires Windows and a matching Microsoft Access Database Engine.

## Local development

With Python 3.12 and Tk installed, run the app from the repository root.

```bash
python -m pip install -r requirements.txt
python src/app.py
```

Run the updater tests with `PYTHONPATH=src python -m unittest discover -s tests -v` on Linux. In PowerShell, set `$env:PYTHONPATH = "src"` before running the same Python command. The Windows suite exercises the handoff to PowerShell. GUI and Access checks require a desktop session and Access export also requires the Windows driver.

Settings live in `~/.config/rusguard-importer/settings.json` on Linux, `%APPDATA%\rusguard-importer\settings.json` on Windows, and under the mounted `data/` directory in Docker. Application settings and profile data should stay out of version control.

## Releases

Publish stable releases with tags such as `v1.2.3`. The release workflow records the tag in `build-version.txt` inside the published bundles and Docker image. The updater expects `RusGuardImporter.exe` and `RusGuardImporter-x86_64.AppImage` as GitHub release assets. It checks the asset size and SHA-256 digest published by GitHub before replacing the local binary and restarting the app. Docker updates through the launcher pulling the current image.
