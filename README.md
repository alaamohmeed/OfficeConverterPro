# OfficeConverterPro

A Windows desktop app for converting Word, Excel, and PowerPoint files to PDF, and merging PDFs together — built with PySide6 and Microsoft Office COM automation.

## ScreenShot

<img width="1919" height="1079" alt="Screenshot 2026-07-16 230009" src="https://github.com/user-attachments/assets/b3bf6c5e-eddc-45c2-9930-382cdde40593" />
<img width="1919" height="1079" alt="Screenshot 2026-07-16 230022" src="https://github.com/user-attachments/assets/6d763612-0c2f-4d7a-80f2-feac62727791" />
<img width="1919" height="1079" alt="Screenshot 2026-07-16 230035" src="https://github.com/user-attachments/assets/5dd4a234-18e6-499e-ba4c-5c8a4a06291d" />


## Features

- **Document → PDF conversion**
  - Word (`.docx`, `.doc`) → PDF
  - PowerPoint (`.pptx`, `.ppt`) → PDF
  - Excel (`.xlsx`, `.xls`) → PDF (preserves print areas and page layout)
- **PDF Merging** — combine two or more PDFs into a single file
- **Drag & drop** file queue, or browse to add files
- **Conversion history** — every action is logged to a local SQLite database and viewable in-app
- **Settings** — configurable theme, default output folder, and "remember last folder" behavior
- **Multi-language UI** — English and Arabic translations included
- **Splash screen & app logging** — logs written to `~/.office_converter_pro/office_converter.log`

## How it works

Conversions are performed via **Microsoft Office COM automation** (`pywin32`), meaning the corresponding Office application (Word, Excel, or PowerPoint) must be installed on the machine — this is not a headless/cross-platform converter. PDF merging uses [`pypdf`](https://pypi.org/project/pypdf/) and does not require Office.

## Requirements

- Windows OS
- Microsoft Office (Word / Excel / PowerPoint) installed, for the relevant conversions
- Python 3.12+ (for running from source)

Python dependencies (`requirements.txt`):

```
PySide6>=6.5.0
pywin32>=306
pypdf>=3.8.0
pillow>=9.5.0
pyinstaller>=5.10.0
```

## Getting started

Clone the repo and install dependencies:

```bash
git clone https://github.com/<your-username>/OfficeConverterPro.git
cd OfficeConverterPro
pip install -r requirements.txt
```

Run the app:

```bash
python main.py
```

## Building a standalone executable

A build script is provided that packages the app with PyInstaller:

```bash
build.bat
```

This bundles `main.py`, the icon, and the assets (`styles.qss`, `logo.png`, `splash.png`, `icon.ico`, `check.png`) into a windowed executable at:

```
dist/OfficeConverterPro/OfficeConverterPro.exe
```

## Building the installer

An [Inno Setup](https://jrsoftware.org/isinfo.php) script (`installer.iss`) is included to package the PyInstaller output into a distributable installer (`OfficeConverterProSetup.exe`), with English and Arabic language support and an optional desktop shortcut.

## Project structure

```
OfficeConverterPro/
├── main.py                     # App entry point, logging & splash screen setup
├── main.spec                   # PyInstaller build spec
├── build.bat                   # Build script (PyInstaller)
├── installer.iss               # Inno Setup installer script
├── requirements.txt
├── converters/
│   ├── word_converter.py       # Word → PDF via Word COM automation
│   ├── excel_converter.py      # Excel → PDF via Excel COM automation
│   ├── powerpoint_converter.py # PowerPoint → PDF via PowerPoint COM automation
│   └── pdf_merge.py            # Merge multiple PDFs via pypdf
├── ui/
│   ├── main_window.py          # Main window, settings, history DB, translations
│   ├── drag_drop_widget.py     # Drag-and-drop file queue widget
│   └── styles.qss              # Qt stylesheet
└── assets/
    ├── icon.ico
    ├── logo.png
    ├── splash.png
    ├── check.png
    └── generate_assets.py
```

## Data & logs

On first run, the app creates `~/.office_converter_pro/` containing:

- `office_converter.log` — application log
- `config.json` — user settings
- `history.db` — SQLite database of conversion/merge history

## License

This project is part of my learning journey to enhance my programming skills and apply new concepts through practical development.
