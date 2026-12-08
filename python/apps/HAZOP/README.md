# HAZOP Chat

HAZOP Copilot is a desktop application developed to support HAZOP action management, engineering reviews, close-out activities and AI-assisted discussions.

## Features

- Automatic HAZOP worksheet detection
- Automatic header detection
- Filter actions by:
  - Responsible Person
  - Company
  - Status

- HAZOP Action Card
- Discussion Notes
- Answer from Responsible
- Generate HAZOP Answer
- Explain Like HAZOP Chairman
- Local AI Discussion using Ollama

---

## Project Structure

```text
HAZOP_Copilot
│
├── main.py
│
├── excel
│   └── excel_reader.py
│
├── gui
│   ├── main_window.py
│   ├── hazop_card.py
│   └── hazop_discussion.py
│
└── templates
    └── HAZOP_Template.xlsx
```

---

## Requirements

Python 3.11+

Required packages:

```bash
pip install pandas
pip install openpyxl
pip install PySide6
pip install ollama
```

---

## Launch

```bash
python main.py
```

---

## Build Executable

```bash
python -m PyInstaller --onedir --windowed main.py
```
## Features

### Action Management

- ✅ Load HAZOP Excel workbooks
- ✅ Automatic worksheet detection
- ✅ Automatic header detection

### Filtering

- ✅ Responsible Person
- ✅ Company
- ✅ Status

### Action Review

- ✅ HAZOP Action Card
- ✅ Discussion Notes
- ✅ Answer from Responsible
- ✅ Explain Like HAZOP Chairman
- ✅ Summary


### AI Assistant

- ✅ Discuss with AI (Ollama)
- ✅ Generate HAZOP Answer
