# WordMaster - Desktop Vocabulary Tool

A Windows desktop vocabulary learning app that pops up words on your desktop.

## Features

- **Auto push** — Shows a word on desktop at regular intervals
- **Pronunciation** — Windows native TTS (offline, no API key needed)
- **Hidden meaning** — Click to reveal Chinese definition and example sentence
- **Quick browse mode** — Browse random words continuously
- **Favorites** — Save words to favorites, export to Excel (.xlsx)
- **System tray** — Runs in background with tray icon

## How to Run

| File | Effect |
|------|--------|
| `WordMaster.pyw` | Double-click to run (no console window) |
| `start.vbs` | Silent launch, no window at all |
| `start.bat` | Launch with console window (for debugging) |

**Requirements:** Python 3.6+ with `openpyxl`, `pystray`, `Pillow` installed.

```bash
pip install openpyxl pystray Pillow
```

The app auto-creates a database from `words.db` on first run (2076 words included).

## Controls

- **Push window:** Space = pronounce, Enter = toggle meaning, Esc = close
- **Browse mode:** Left/Right arrows = navigate, Space = pronounce
- **System tray:** Right-click for menu, click to show window
