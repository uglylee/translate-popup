# CLAUDE.md

## Project Overview

Translate Popup is a Windows desktop translation tool that provides real-time Chinese translation of foreign text via floating popups. It uses UI Automation for non-intrusive text extraction, Ollama + Google Translate for parallel racing translation, and pynput for global mouse/keyboard hooks.

## Architecture

```
translate_popup.py  (1113 lines, single-file application)
├── Config loading/saving (JSON)
├── HTTP Session & Translators (_translate_google, _translate_ollama, _race_translate)
├── TranslateCache (in-memory LRU cache)
├── TranslationPopup (tkinter borderless always-on-top window)
├── SelectionMonitor (pynput mouse hook → drag/click selection → translate)
├── HotkeyGate (pynput keyboard hook → Alt toggle for hover on/off)
├── HoverMonitor (cursor polling + UIA text extraction + hover triggers)
└── TranslateApp (main orchestrator: tray, UI queue, mouse/keyboard listeners)
```

## Key Modules

### Translators (`translate_text()`)
- 3 engines: `ollama` (local), `google` (free API), `race` (both parallel, first wins)
- HTTP connection pooling via `requests.Session`
- Auto-fallback: Ollama failure → Google

### SelectionMonitor
- Drag detection (mouse down → move > 5px → mouse up = selection)
- Triple-click detection (3 rapid clicks at same position)
- Sends Ctrl+C via keybd_event, saves/restores clipboard

### HoverMonitor
- Cursor polling via `win32api.GetCursorPos()` every 100ms
- Stationary threshold: 50ms (configurable)
- UIA text extraction pipeline:
  1. Direct TextControl/EditControl Name
  2. TextPattern.RangeFromPoint → Word → Line (30 levels up)
  3. Child search with bounding rect (GroupControl/PaneControl)
  4. LegacyIAccessiblePattern fallback
  5. Triple-click + copy as last resort

### HotkeyGate
- Toggle mode: press hotkey once = ON, press again = OFF
- Anti-mistrigger: ignores if any other key pressed during hold
- Configurable via tray menu (Ctrl/Alt/Shift combos)

### UI Thread Safety
- `queue.Queue` for cross-thread UI actions
- `root.after()` polling on tkinter main thread
- `_suppress_events` flag prevents pynput from detecting synthetic input
- `pythoncom.CoInitialize/Uninitialize` for COM in worker threads

## Dependencies

- `pywin32` — Windows API (clipboard, keybd_event, GetCursorPos)
- `pynput` — Global mouse/keyboard hooks
- `uiautomation` — UI Automation text extraction
- `pystray` + `Pillow` — System tray icon
- `requests` — HTTP with connection pooling
- `pythoncom` — COM initialization for worker threads

## Config

`config.json` — editable directly or via tray menu:
- `translator_engine`: `race` | `ollama` | `google`
- `hover_delay_ms`: hover trigger delay
- `hover_hotkey`: toggle key combo
- `hover_require_hotkey`: require hotkey for hover
- `ollama_model` / `ollama_host`

## Notes

- `copy_selected_text()` synthesizes Ctrl+C via `keybd_event` — this triggers pynput callbacks unless suppressed
- UIA `BoundingRectangle` returns screen coordinates (left/top/right/bottom), not client-relative
- Toplevel overlays need parent root and `lift()` for correct z-order
- `ControlFromPoint` may return GroupControl for deeply nested container elements
