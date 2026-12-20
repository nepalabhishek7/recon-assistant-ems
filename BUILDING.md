# Building and packaging

## Run from source

Use 64-bit CPython 3.13 and install the pinned dependencies:

```powershell
python -m pip install -r requirements.txt
python desktop_app.py
```

Command-line entry points:

| Command | What it does |
|---|---|
| `python runner.py --yes` | Reconcile every configured account (demo data by default; `--reports <folder>` for your own). |
| `python recoall.py "Account A"` | Reconcile one account. |
| `python generate_summary.py` | Rebuild `Reconciliation_Summary.xlsx` from existing `_Recon.csv` / `_Unrecon.csv` files in the current folder. |
| `python merge_files.py --help` | Merge many Excel/CSV files into one (same engine as the app's Merge Files page). |
| `python sample_data/generate_sample_data.py` | Regenerate the fictional demo reports. |

## Tests

```powershell
python -m pip install pytest
python -m pytest tests -v
```

## Windows installer

The installer does **not** use PyInstaller. `build_exe.ps1` copies the Python
runtime from the build computer (only the standard library and the packages the
app imports), adds the app source and the demo `accounts.yaml`, and wraps it all
in a self-extracting installer made with Windows' built-in `iexpress.exe`.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\build_exe.ps1 -OutputDirectory .\dist\ReconAssistant
```

The output is `dist\ReconAssistant\ReconAssistant-Setup.exe`. It installs to
`%LOCALAPPDATA%\Programs\ReconAssistant` for the current user and creates a
desktop shortcut. User settings live in `%APPDATA%\ReconAssistant`, outside the
install folder, so upgrades never overwrite them.

The installer is unsigned, so Windows SmartScreen may show a warning.
