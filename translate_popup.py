#!/usr/bin/env python3
"""
Translate Popup - 划词翻译工具

功能1：选中或三击英文文本 → 自动弹出悬浮窗显示中文翻译
功能2：按快捷键切换悬停翻译开关 → 鼠标悬停英文上自动翻译
功能3：本地 Ollama 与 Google 并行竞速翻译，默认走本地
功能4：右键托盘菜单可修改所有设置
"""

import sys
import os
import re
import json
import time
import queue
import threading
import tkinter as tk
from tkinter import font as tkfont

import win32api
import win32con
import win32clipboard

from PIL import Image, ImageDraw

from pynput import mouse, keyboard
import uiautomation as auto
import pythoncom
import requests
import hashlib

import pystray


# ═══════════════════════════════════════════════════════════════════════
# Debug Logging
# ═══════════════════════════════════════════════════════════════════════
LOG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'debug.log')

def _log(msg):
    try:
        ts = time.strftime('%H:%M:%S')
        with open(LOG_PATH, 'a', encoding='utf-8') as f:
            f.write(f'[{ts}] {msg}\n')
    except Exception:
        pass


# ═══════════════════════════════════════════════════════════════════════
# Config
# ═══════════════════════════════════════════════════════════════════════
CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'config.json')
CONFIG_DEFAULTS = {
    'hover_translation': True,
    'hover_delay_ms': 50,
    'hover_hotkey': 'alt',
    'hover_require_hotkey': True,
    'translator_engine': 'race',
    'ollama_model': 'qwen2.5:0.5b',
    'ollama_host': 'http://localhost:11434',
}
CONFIG = {}


def load_config():
    cfg = dict(CONFIG_DEFAULTS)
    try:
        with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
            user = json.load(f)
        cfg.update(user)
    except Exception:
        pass
    CONFIG.update(cfg)


def save_config():
    try:
        with open(CONFIG_PATH, 'w', encoding='utf-8') as f:
            json.dump(dict(CONFIG), f, ensure_ascii=False, indent=4)
    except Exception:
        pass


load_config()

HOTKEY_OPTIONS = ['ctrl', 'alt', 'shift', 'ctrl+shift', 'ctrl+alt']


# ═══════════════════════════════════════════════════════════════════════
# HTTP Session & Translators
# ═══════════════════════════════════════════════════════════════════════
_http = requests.Session()
_adapter = requests.adapters.HTTPAdapter(pool_connections=5, pool_maxsize=10, max_retries=1)
_http.mount('https://', _adapter)
_http.mount('http://', _adapter)
REQUEST_TIMEOUT = 8


def _translate_google(text):
    url = 'https://translate.googleapis.com/translate_a/single'
    params = {'client': 'gtx', 'sl': 'auto', 'tl': 'zh-CN', 'dt': 't', 'q': text}
    resp = _http.get(url, params=params, timeout=REQUEST_TIMEOUT)
    resp.raise_for_status()
    result = resp.json()
    return ''.join(item[0] for item in result[0] if item[0])


def _translate_ollama(text):
    host = CONFIG.get('ollama_host', 'http://localhost:11434')
    model = CONFIG.get('ollama_model', 'qwen2.5:0.5b')
    resp = _http.post(
        f'{host}/api/generate',
        json={
            'model': model,
            'prompt': f'Translate to Simplified Chinese. Output ONLY the translation, nothing else:\n\n{text}',
            'stream': False,
        },
        timeout=REQUEST_TIMEOUT,
    )
    resp.raise_for_status()
    return resp.json()['response'].strip()


def _race_translate(text):
    """并行竞速：同时请求 Google 和 Ollama，取先返回的结果。"""
    import concurrent.futures
    with concurrent.futures.ThreadPoolExecutor(max_workers=2) as ex:
        futures = {
            ex.submit(_translate_google, text): 'google',
            ex.submit(_translate_ollama, text): 'ollama',
        }
        for f in concurrent.futures.as_completed(futures):
            try:
                return f.result()
            except Exception:
                pass
    return _translate_google(text)


def translate_text(text):
    engine = CONFIG.get('translator_engine', 'race')
    if engine == 'ollama':
        try:
            return _translate_ollama(text)
        except Exception:
            _log('Ollama failed, fallback to Google')
            return _translate_google(text)
    elif engine == 'google':
        return _translate_google(text)
    else:  # race
        return _race_translate(text)


# ═══════════════════════════════════════════════════════════════════════
# Translation Cache
# ═══════════════════════════════════════════════════════════════════════
class TranslateCache:
    def __init__(self, max_size=300):
        self._cache = {}
        self._max_size = max_size

    def get(self, text):
        return self._cache.get(text)

    def put(self, text, translation):
        if len(self._cache) >= self._max_size:
            self._cache.pop(next(iter(self._cache)))
        self._cache[text] = translation


_cache = TranslateCache()


# ═══════════════════════════════════════════════════════════════════════
# Constants
# ═══════════════════════════════════════════════════════════════════════
MIN_ENGLISH_LENGTH = 2
DRAG_THRESHOLD = 5
DELAY_BEFORE_COPY = 0.08
POPUP_MAX_WIDTH = 280
POPUP_MAX_HEIGHT = 700
HOVER_MOVE_THRESHOLD = 20

BG_DARK = '#1e1e1e'
BORDER_COLOR = '#444444'
TEXT_TRANSLATION = '#e8e8e8'


# ═══════════════════════════════════════════════════════════════════════
# Tray Icon
# ═══════════════════════════════════════════════════════════════════════
def create_tray_icon():
    size = 64
    img = Image.new('RGBA', (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle([4, 4, size - 4, size - 4], radius=12, fill='#4A90D9')
    draw.rectangle([18, 14, 46, 22], fill='white')
    draw.rectangle([28, 14, 36, 48], fill='white')
    return img


# ═══════════════════════════════════════════════════════════════════════
# Clipboard Helpers
# ═══════════════════════════════════════════════════════════════════════
def _clipboard_get():
    try:
        win32clipboard.OpenClipboard()
        if win32clipboard.IsClipboardFormatAvailable(win32clipboard.CF_UNICODETEXT):
            data = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
        else:
            data = None
        win32clipboard.CloseClipboard()
        return data
    except Exception:
        return None


def _clipboard_set(text):
    for _ in range(3):
        try:
            win32clipboard.OpenClipboard()
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(text, win32clipboard.CF_UNICODETEXT)
            win32clipboard.CloseClipboard()
            return
        except Exception:
            time.sleep(0.02)


def copy_selected_text():
    old = _clipboard_get()

    win32api.keybd_event(win32con.VK_CONTROL, 0, 0, 0)
    win32api.keybd_event(ord('C'), 0, 0, 0)
    time.sleep(0.03)
    win32api.keybd_event(ord('C'), 0, win32con.KEYEVENTF_KEYUP, 0)
    win32api.keybd_event(win32con.VK_CONTROL, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.06)

    new = _clipboard_get()

    if old is not None:
        _clipboard_set(old)

    return new


# ═══════════════════════════════════════════════════════════════════════
# Text Helpers
# ═══════════════════════════════════════════════════════════════════════
def is_translatable(text):
    """文本含非中文内容（拉丁/日文/韩文/阿拉伯等），且不是纯数字符号。"""
    # 去掉空白、数字、标点后还有内容
    stripped = re.sub(r'[\s\d.,!?;:\'\"(){}\[\]<>/\\@#$%^&*+=~`|_-]+', '', text)
    if len(stripped) < 2:
        return False
    # 不是纯中文
    cjk = sum(1 for c in stripped if '一' <= c <= '鿿')
    return cjk < len(stripped) * 0.7


def clean_selection_text(text):
    if not text:
        return None
    text = text.strip()
    # 过滤空白/纯符号/纯数字
    if len(text) < 2 or len(text) > 2000:
        return None
    if not re.search(r'[a-zA-ZÀ-ɏЀ-ӿ぀-ヿ一-鿿가-힯]', text):
        return None  # 没有实际语言文字
    if text.startswith('http://') or text.startswith('https://'):
        return None
    cjk_count = sum(1 for c in text if '一' <= c <= '鿿')
    if cjk_count > len(text) * 0.5:
        return None
    return text


# ═══════════════════════════════════════════════════════════════════════
# Floating Translation Popup (悬浮窗)
# ═══════════════════════════════════════════════════════════════════════
class TranslationPopup:
    def __init__(self):
        self.root = tk.Tk()
        self.root.withdraw()
        self.root.overrideredirect(True)
        self.root.attributes('-topmost', True)
        self.root.attributes('-alpha', 0.0)

        self.border = tk.Frame(self.root, bg=BORDER_COLOR)
        self.border.pack(fill='both', expand=True)

        self.inner = tk.Frame(self.border, bg=BG_DARK)
        self.inner.pack(fill='both', expand=True, padx=1, pady=1)

        self.lbl_translation = tk.Label(
            self.inner, text='', fg=TEXT_TRANSLATION, bg=BG_DARK,
            font=('Microsoft YaHei UI', 12, 'bold'),
            justify='left', anchor='w'
        )
        self.lbl_translation.pack(padx=14, pady=12, fill='both', expand=True)

        self._measure_font = tkfont.Font(family='Microsoft YaHei UI', size=12, weight='bold')

        self.visible = False
        self._current_x = 0
        self._current_y = 0

    def _calc_geometry(self):
        text = self.lbl_translation.cget('text')
        if not text:
            return 180, 44

        text_width = self._measure_font.measure(text)
        screen_w = self.root.winfo_screenwidth()
        needed_w = int(text_width) + 32

        if needed_w <= screen_w - 40:
            w = needed_w
            self.lbl_translation.config(wraplength=0)
        else:
            w = min(POPUP_MAX_WIDTH, screen_w - 40)
            self.lbl_translation.config(wraplength=w - 28)

        if w < 160:
            w = 160

        self.root.geometry(f'{w}x1')
        self.root.update_idletasks()
        h = self.root.winfo_reqheight()
        if h < 44:
            h = 44
        if h > POPUP_MAX_HEIGHT:
            h = POPUP_MAX_HEIGHT

        return w, h

    def _screen_position(self, x, y, w, h):
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()

        px = x + 16
        py = y + 20

        if px + w > screen_w - 10:
            px = screen_w - w - 10
        if py + h > screen_h - 10:
            py = y - h - 10
        if px < 10:
            px = 10
        if py < 10:
            py = 10
        return px, py

    def show(self, x, y, translation):
        self.lbl_translation.config(text=translation)
        w, h = self._calc_geometry()
        px, py = self._screen_position(x, y, w, h)
        self.root.geometry(f'{w}x{h}+{px}+{py}')
        self.root.deiconify()
        self.visible = True
        self._current_x, self._current_y = px, py
        self._fade_in(0)

    def update_translation(self, text):
        self.lbl_translation.config(text=text)
        w, h = self._calc_geometry()
        px, py = self._screen_position(self._current_x, self._current_y, w, h)
        self.root.geometry(f'{w}x{h}+{px}+{py}')
        self._current_x, self._current_y = px, py

    def hide(self):
        self.root.attributes('-alpha', 0.0)
        self.root.withdraw()
        self.visible = False

    def _fade_in(self, step):
        if not self.visible:
            return
        alpha = min(step * 0.12, 0.95)
        self.root.attributes('-alpha', alpha)
        if step < 8:
            self.root.after(16, self._fade_in, step + 1)


# ═══════════════════════════════════════════════════════════════════════
# Pre-Translate Overlay (预翻译覆盖层)
# ═══════════════════════════════════════════════════════════════════════
# ═══════════════════════════════════════════════════════════════════════
# Selection Monitor (鼠标划词监听)
# ═══════════════════════════════════════════════════════════════════════
class SelectionMonitor:
    MULTI_CLICK_WINDOW = 0.5   # 连点间隔上限
    MULTI_CLICK_DIST = 8       # 连点位置容差

    def __init__(self, app):
        self.app = app
        self.last_text = ''
        self.down_pos = None
        self.was_dragging = False
        self._processing = False
        # 连点检测
        self._click_count = 0
        self._click_pos = None
        self._click_time = 0.0

    def on_move(self, x, y):
        if self.down_pos and not self.was_dragging:
            dx = x - self.down_pos[0]
            dy = y - self.down_pos[1]
            if abs(dx) > DRAG_THRESHOLD or abs(dy) > DRAG_THRESHOLD:
                self.was_dragging = True
        # 鼠标移动超过容差 → 取消连点计数
        if self._click_pos and (abs(x - self._click_pos[0]) > SelectionMonitor.MULTI_CLICK_DIST
                                or abs(y - self._click_pos[1]) > SelectionMonitor.MULTI_CLICK_DIST):
            self._click_count = 0
            self._click_pos = None

    def on_click(self, x, y, button, pressed):
        if button != mouse.Button.left:
            return

        if pressed:
            self.down_pos = (x, y)
            self.was_dragging = False
            _log(f'SEL mouse_down hide_popup')
            self.app.queue_ui('hide_popup')
        else:
            was_drag = self.was_dragging
            self.down_pos = None
            self.was_dragging = False

            if was_drag and not self._processing:
                self._processing = True
                # 拖拽时清零连点计数
                self._click_count = 0
                self._click_pos = None
                threading.Thread(
                    target=self._handle_selection, args=(x, y), daemon=True
                ).start()
            elif not was_drag and not self._processing:
                # 点击（非拖拽）→ 检测连点
                now = time.time()
                if (self._click_count > 0
                        and self._click_pos
                        and abs(x - self._click_pos[0]) <= SelectionMonitor.MULTI_CLICK_DIST
                        and abs(y - self._click_pos[1]) <= SelectionMonitor.MULTI_CLICK_DIST
                        and now - self._click_time <= SelectionMonitor.MULTI_CLICK_WINDOW):
                    self._click_count += 1
                    self._click_time = now
                else:
                    self._click_count = 1
                    self._click_pos = (x, y)
                    self._click_time = now

                _log(f'SEL click count={self._click_count}')

                if self._click_count >= 3:
                    self._click_count = 0
                    self._click_pos = None
                    self._processing = True
                    threading.Thread(
                        target=self._handle_selection, args=(x, y), daemon=True
                    ).start()

    def _handle_selection(self, x, y):
        self.app._suppress_events = True
        try:
            time.sleep(DELAY_BEFORE_COPY)
            raw = copy_selected_text()
            text = clean_selection_text(raw)

            if not text or not is_translatable(text):
                return
            if text == self.last_text:
                return
            self.last_text = text

            self.app.queue_ui('show_popup', x, y, '翻译中...')

            try:
                translated = _cache.get(text)
                if translated is None:
                    translated = translate_text(text)
                    _cache.put(text, translated)
            except Exception as e:
                translated = f'翻译失败: {str(e)[:80]}'

            self.app.queue_ui('update_popup_translation', translated)
        finally:
            self._processing = False
            self.app._suppress_events = False


# ═══════════════════════════════════════════════════════════════════════
# Hotkey Gate (快捷键门控 - 控制悬停翻译是否生效)
# ═══════════════════════════════════════════════════════════════════════
class HotkeyGate:
    """键盘监听：按一次快捷键开启悬停翻译，再按一次关闭。"""

    def __init__(self, app):
        self.app = app
        self._parse_hotkey()
        self._active = False
        self._pressed_mods = set()
        self._armed = False       # 所有修饰键已按下
        self._other_key = False   # 修饰键按着时是否按过其他键
        self._armed_time = 0.0
        self.listener = None

    def _parse_hotkey(self):
        raw = CONFIG.get('hover_hotkey', 'ctrl').lower()
        self._required = set(p.strip() for p in raw.split('+'))
        valid = {'ctrl', 'alt', 'shift'}
        self._required = self._required & valid
        if not self._required:
            self._required = {'ctrl'}

    @staticmethod
    def _get_mod_type(key):
        if key in (keyboard.Key.ctrl, keyboard.Key.ctrl_l, keyboard.Key.ctrl_r):
            return 'ctrl'
        if key in (keyboard.Key.alt, keyboard.Key.alt_l, keyboard.Key.alt_r):
            return 'alt'
        if key in (keyboard.Key.shift, keyboard.Key.shift_l, keyboard.Key.shift_r):
            return 'shift'
        return None

    @property
    def active(self):
        return self._active

    def on_press(self, key):
        if self.app._suppress_events:
            return
        mod = self._get_mod_type(key)
        if mod and mod in self._required:
            self._pressed_mods.add(mod)
            if self._required.issubset(self._pressed_mods):
                self._armed = True
                self._armed_time = time.time()
                self._other_key = False
        elif self._armed:
            self._other_key = True

    def on_release(self, key):
        if self.app._suppress_events:
            return
        mod = self._get_mod_type(key)
        if mod and mod in self._required:
            self._pressed_mods.discard(mod)
            if self._armed and not self._required.issubset(self._pressed_mods):
                self._armed = False
                if not self._other_key and time.time() - self._armed_time < 1.5:
                    self._active = not self._active
                    _log(f'HOTKEY toggled: {self._active}')
                    self.app.queue_ui('notify_toggle', self._active)
                    if not self._active:
                        self.app.hover_monitor.cancel()
                        self.app.queue_ui('hide_popup')
        elif self._armed:
            self._other_key = True

    def update_hotkey(self, new_hotkey):
        CONFIG['hover_hotkey'] = new_hotkey
        save_config()
        self._pressed_mods.clear()
        self._active = False
        self._armed = False
        self._parse_hotkey()
        self.app.queue_ui('notify_toggle', False)

    def start(self):
        self.listener = keyboard.Listener(
            on_press=self.on_press,
            on_release=self.on_release,
        )
        self.listener.start()

    def stop(self):
        if self.listener and self.listener.running:
            self.listener.stop()


# ═══════════════════════════════════════════════════════════════════════
# Hover Monitor (鼠标悬停翻译)
# ═══════════════════════════════════════════════════════════════════════
class HoverMonitor:
    """鼠标悬停翻译 — UI Automation 取词，直接轮询光标位置避免依赖 move 事件。"""

    def __init__(self, app):
        self.app = app
        self._last_cursor = None
        self._stationary_since = 0.0
        self._hover_triggered = False
        self._hover_pos = None
        self._last_text = ''
        self._processing = False
        self._mouse_down = False
        self._last_trigger_pos = None  # 防止同一位置重复触发

    @property
    def enabled(self):
        return CONFIG.get('hover_translation', True)

    @property
    def hover_delay(self):
        return CONFIG.get('hover_delay_ms', 700) / 1000.0

    def on_move(self, x, y):
        """pynput move 回调 — 仅用于检测已触发悬停后鼠标是否移开。"""
        if not self.enabled:
            return
        if self._hover_triggered and self._hover_pos:
            dx = x - self._hover_pos[0]
            dy = y - self._hover_pos[1]
            if abs(dx) > HOVER_MOVE_THRESHOLD or abs(dy) > HOVER_MOVE_THRESHOLD:
                _log(f'HOVER move away ({dx},{dy}) -> cancel')
                self._cancel_hover()
                self.app.queue_ui('hide_popup')

    def on_click(self, x, y, button, pressed):
        if button == mouse.Button.left:
            self._mouse_down = pressed
            if pressed and self._hover_triggered:
                _log('HOVER click -> cancel')
                self._cancel_hover()

    def check_hover(self):
        """每 100ms 由主循环调用，直接轮询光标位置判断悬停。"""
        if not self.enabled:
            return
        if self._mouse_down:
            self._stationary_since = 0.0
            return
        if self._hover_triggered:
            return
        if self._processing:
            return
        if CONFIG.get('hover_require_hotkey', True) and not self.app.hotkey_gate.active:
            self._stationary_since = 0.0
            return

        cx, cy = win32api.GetCursorPos()

        if self._last_cursor is None:
            self._last_cursor = (cx, cy)
            self._stationary_since = 0.0
            return

        if (cx, cy) != self._last_cursor:
            self._last_cursor = (cx, cy)
            self._stationary_since = time.time()
            self._last_trigger_pos = None
            return

        if self._stationary_since == 0.0:
            self._stationary_since = time.time()
            return

        elapsed = time.time() - self._stationary_since
        if elapsed >= self.hover_delay:
            if self.app.popup.visible:
                return
            if (cx, cy) == self._last_trigger_pos:
                return
            self._last_trigger_pos = (cx, cy)
            _log(f'HOVER triggered at ({cx},{cy}) elapsed={elapsed:.1f}s')
            self._trigger_hover(cx, cy)

    def cancel(self):
        self._cancel_hover()
        self._last_text = ''

    def _cancel_hover(self):
        self._hover_triggered = False
        self._hover_pos = None

    def _trigger_hover(self, x, y):
        self._hover_triggered = True
        self._hover_pos = (x, y)
        self._processing = True
        threading.Thread(target=self._do_hover_translate, args=(x, y), daemon=True).start()

    def _do_hover_translate(self, x, y):
        pythoncom.CoInitialize()
        _log(f'DO_HOVER start at ({x},{y})')
        self.app.queue_ui('show_popup', x, y, '翻译中...')
        try:
            text = self._get_word_at_point(x, y)
            _log(f'UIA result: {repr(text)}')
            if not text:
                self._cancel_hover()
                self.app.queue_ui('hide_popup_if_loading')
                _log('DO_HOVER: no text, hiding')
                return

            text = clean_selection_text(text)
            _log(f'CLEANED: {repr(text)}')
            if not text or not is_translatable(text):
                self._cancel_hover()
                self.app.queue_ui('hide_popup_if_loading')
                _log('DO_HOVER: text invalid after clean')
                return
            if text == self._last_text:
                _log('DO_HOVER: same text, using cache')
                cached = _cache.get(text)
                if cached:
                    self.app.queue_ui('update_popup_translation', cached)
                return
            self._last_text = text

            try:
                translated = _cache.get(text)
                if translated is None:
                    translated = translate_text(text)
                    _cache.put(text, translated)
                else:
                    _log(f'TRANSLATED (cached): {repr(translated)}')
            except Exception as e:
                translated = f'翻译失败: {str(e)[:80]}'
                _log(f'TRANSLATE ERROR: {e}')

            self.app.queue_ui('update_popup_translation', translated)
        finally:
            self._processing = False
            pythoncom.CoUninitialize()

    def _get_word_at_point(self, x, y):
        """通过 UI Automation 获取屏幕坐标处的英文文本，零干扰。"""
        try:
            control = auto.ControlFromPoint(x, y)
            if not control:
                return None

            ctype = control.ControlTypeName
            _log(f'UIA: ctrl={ctype} name={repr(control.Name[:60]) if control.Name else None}')

            # 1. 直接 TextControl / Edit → 优先用 Name
            if ctype in ('TextControl', 'EditControl'):
                try:
                    name = control.Name
                    if name and len(name.strip()) > 1:
                        _log('UIA: direct Text name')
                        return name.strip()
                except Exception:
                    pass

            # 2. TextPattern — 单词级精确，从控件一直搜到顶层窗口
            c = control
            for depth in range(30):
                if c is None:
                    break
                try:
                    tp = c.GetTextPattern()
                    if tp:
                        r = tp.RangeFromPoint(x, y)
                        if r:
                            r.ExpandToEnclosingUnit(auto.TextUnit.Word)
                            text = r.GetText(-1)
                            if text and len(text.strip()) > 1:
                                # 单词太短可能是片段 → 扩展到整行
                                if len(text.strip().split()) <= 1:
                                    r.ExpandToEnclosingUnit(auto.TextUnit.Line)
                                    text = r.GetText(-1)
                                _log(f'UIA: TextPattern depth={depth}')
                                return text.strip()
                except Exception:
                    pass
                try:
                    c = c.GetParentControl()
                except Exception:
                    break

            # 3. 容器控件 → 搜索子级 + LegacyIAccessible 回退
            if ctype in ('GroupControl', 'PaneControl', 'DocumentControl'):
                try:
                    children = control.GetChildren()
                    _log(f'UIA: searching {len(children)} children')
                    for child in children:
                        try:
                            # 先检查子控件名称
                            name = child.Name
                            cchild_type = child.ControlTypeName
                            if name and len(name.strip()) > 1 and is_translatable(name):
                                _log(f'UIA: child {cchild_type} Name hit')
                                return name.strip()

                            # 检查子控件是否含光标坐标
                            r = child.BoundingRectangle
                            if r and (r.left <= x <= r.right and r.top <= y <= r.bottom):
                                _log(f'UIA: child {cchild_type} at pos, name={repr(name[:30]) if name else None}')
                                tp = child.GetTextPattern()
                                if tp:
                                    tr = tp.RangeFromPoint(x, y)
                                    if tr:
                                        tr.ExpandToEnclosingUnit(auto.TextUnit.Word)
                                        text = tr.GetText(-1)
                                        if text and len(text.strip()) > 1:
                                            if len(text.strip().split()) <= 1:
                                                tr.ExpandToEnclosingUnit(auto.TextUnit.Line)
                                                text = tr.GetText(-1)
                                            _log('UIA: child TextPattern')
                                            return text.strip()
                        except Exception:
                            continue
                except Exception as e:
                    _log(f'UIA: child search error {e}')

                # LegacyIAccessible 回退 (老版本浏览器/应用)
                try:
                    legacy = control.GetLegacyIAccessiblePattern()
                    if legacy:
                        text = legacy.Name or legacy.Value or legacy.Description
                        if text and len(text.strip()) > 1 and is_translatable(text):
                            _log('UIA: LegacyIAccessible')
                            return text.strip()
                except Exception:
                    pass

                # 4. 递归搜索全部子树（不限直接子级）
                try:
                    result = self._search_subtree(control, x, y, 0)
                    if result:
                        return result
                except Exception as e:
                    _log(f'UIA: subtree search error {e}')

            # 5. 最后回退: 模拟双击选中 + 复制
            _log('UIA: exhausted, trying click fallback')
            return self._get_word_by_click(x, y)
        except Exception as e:
            _log(f'UIA: exception {e}')
            return None

    def _search_subtree(self, control, x, y, depth):
        """递归搜索子树中光标位置处的文字控件。"""
        if depth > 20 or control is None:
            return None
        try:
            children = control.GetChildren()
            if not children:
                return None
            for child in children:
                try:
                    ctype = child.ControlTypeName
                    name = child.Name
                    # 命中：文字控件 且 光标在其范围 且 有内容
                    if ctype in ('TextControl', 'EditControl') and name:
                        try:
                            r = child.BoundingRectangle
                            if r and r.left <= x <= r.right and r.top <= y <= r.bottom:
                                if len(name.strip()) > 1 and is_translatable(name):
                                    _log(f'UIA: subtree {ctype} depth={depth}')
                                    return name.strip()
                        except Exception:
                            pass
                    # 继续向下搜索
                    try:
                        r = child.BoundingRectangle
                        if (not r) or (r.left <= x <= r.right and r.top <= y <= r.bottom):
                            result = self._search_subtree(child, x, y, depth + 1)
                            if result:
                                return result
                    except Exception:
                        pass
                except Exception:
                    continue
        except Exception:
            pass
        return None

    def _get_word_by_click(self, x, y):
        """模拟三击选中整段并复制。"""
        self.app._suppress_events = True
        try:
            for i in range(3):
                win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
                time.sleep(0.02)
                win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)
                if i < 2:
                    time.sleep(0.08)
            time.sleep(0.05)
            text = copy_selected_text()
            _log(f'UIA: click fallback result={repr(text[:80]) if text else None}')
            return text
        except Exception as e:
            _log(f'UIA: click fallback error {e}')
            return None
        finally:
            self.app._suppress_events = False


# ═══════════════════════════════════════════════════════════════════════
# Main Application
# ═══════════════════════════════════════════════════════════════════════
class TranslateApp:
    def __init__(self):
        self.ui_queue = queue.Queue()

        self.popup = TranslationPopup()
        self.root = self.popup.root

        self.hotkey_gate = HotkeyGate(self)
        self.selection_monitor = SelectionMonitor(self)
        self.hover_monitor = HoverMonitor(self)

        self.tray = None
        self.tray_icon = create_tray_icon()
        self._mouse_listener = None
        self._suppress_events = False

        self._process_ui_queue()
        self._hover_check_loop()

    # ── UI Queue ────────────────────────────────────────────────────
    def queue_ui(self, action, *args):
        self.ui_queue.put({'action': action, 'args': args})

    def _process_ui_queue(self):
        try:
            while True:
                msg = self.ui_queue.get_nowait()
                action = msg['action']
                args = msg['args']

                if action == 'show_popup':
                    x, y, translation = args
                    _log(f'UI show_popup visible_before={self.popup.visible} text="{translation[:30]}"')
                    self.popup.show(x, y, translation)

                elif action == 'update_popup_translation':
                    _log(f'UI update_translation text="{args[0][:40]}"')
                    self.popup.update_translation(args[0])

                elif action == 'hide_popup':
                    if self.popup.visible:
                        _log('UI hide_popup')
                        self.popup.hide()

                elif action == 'hide_popup_if_loading':
                    if self.popup.visible:
                        cur = self.popup.lbl_translation.cget('text')
                        _log(f'UI hide_popup_if_loading cur="{cur[:30]}"')
                        if cur == '翻译中...':
                            self.popup.hide()
                        else:
                            _log('UI hide_popup_if_loading SKIP (not loading)')

                elif action == 'notify_toggle':
                    state_txt = 'ON' if args[0] else 'OFF'
                    self.popup.show(200, 200, f'悬停翻译: {state_txt}')
                    self.root.after(1500, lambda: self.popup.hide() if self.popup.visible and '悬停翻译' in str(self.popup.lbl_translation.cget('text')) else None)

        except queue.Empty:
            pass

        self.root.after(50, self._process_ui_queue)

    # ── Hover Check Loop ────────────────────────────────────────────
    def _hover_check_loop(self):
        self.hover_monitor.check_hover()
        self.root.after(100, self._hover_check_loop)

    # ── Mouse Listener ──────────────────────────────────────────────
    def _on_mouse_move(self, x, y):
        if self._suppress_events:
            return
        self.selection_monitor.on_move(x, y)
        self.hover_monitor.on_move(x, y)

    def _on_mouse_click(self, x, y, button, pressed):
        if self._suppress_events:
            return
        self.selection_monitor.on_click(x, y, button, pressed)
        self.hover_monitor.on_click(x, y, button, pressed)

    # ── Tray ──────────────────────────────────────────────────────

    def _on_toggle_hover(self):
        CONFIG['hover_translation'] = not CONFIG.get('hover_translation', True)
        save_config()
        self._refresh_tray_menu()

    def _on_toggle_require_hotkey(self):
        CONFIG['hover_require_hotkey'] = not CONFIG.get('hover_require_hotkey', True)
        save_config()
        self._refresh_tray_menu()

    def _on_set_hotkey(self, hotkey):
        self.hotkey_gate.update_hotkey(hotkey)
        self._refresh_tray_menu()

    def _on_set_delay(self, delay_ms):
        CONFIG['hover_delay_ms'] = delay_ms
        save_config()
        self._refresh_tray_menu()

    def _on_set_engine(self, engine):
        CONFIG['translator_engine'] = engine
        save_config()
        self._refresh_tray_menu()

    def _refresh_tray_menu(self):
        if self.tray:
            self.tray.stop()
        self._setup_tray()
        threading.Thread(target=self.tray.run, daemon=True).start()

    def _build_tray_menu(self):
        current_delay = CONFIG.get('hover_delay_ms', 500)
        delays = [300, 500, 700, 1000, 1500]

        delay_menu = pystray.Menu(*[
            pystray.MenuItem(
                f'{d}ms',
                lambda d=d: self._on_set_delay(d),
                checked=lambda item, d=d: CONFIG.get('hover_delay_ms', 500) == d,
                radio=True,
            )
            for d in delays
        ])

        hotkey_menu = pystray.Menu(
            pystray.MenuItem('Ctrl', lambda: self._on_set_hotkey('ctrl'),
                checked=lambda item: CONFIG.get('hover_hotkey') == 'ctrl', radio=True),
            pystray.MenuItem('Alt', lambda: self._on_set_hotkey('alt'),
                checked=lambda item: CONFIG.get('hover_hotkey') == 'alt', radio=True),
            pystray.MenuItem('Shift', lambda: self._on_set_hotkey('shift'),
                checked=lambda item: CONFIG.get('hover_hotkey') == 'shift', radio=True),
            pystray.MenuItem('Ctrl+Shift', lambda: self._on_set_hotkey('ctrl+shift'),
                checked=lambda item: CONFIG.get('hover_hotkey') == 'ctrl+shift', radio=True),
            pystray.MenuItem('Ctrl+Alt', lambda: self._on_set_hotkey('ctrl+alt'),
                checked=lambda item: CONFIG.get('hover_hotkey') == 'ctrl+alt', radio=True),
        )

        engine_menu = pystray.Menu(
            pystray.MenuItem('并行竞速', lambda: self._on_set_engine('race'),
                checked=lambda item: CONFIG.get('translator_engine', 'race') == 'race', radio=True),
            pystray.MenuItem('Google 翻译', lambda: self._on_set_engine('google'),
                checked=lambda item: CONFIG.get('translator_engine') == 'google', radio=True),
            pystray.MenuItem('本地 Ollama', lambda: self._on_set_engine('ollama'),
                checked=lambda item: CONFIG.get('translator_engine') == 'ollama', radio=True),
        )

        return pystray.Menu(
            pystray.MenuItem('划词翻译已启动', None, enabled=False),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem(
                '悬停翻译', self._on_toggle_hover,
                checked=lambda item: CONFIG.get('hover_translation', True),
            ),
            pystray.MenuItem(
                '需要按住快捷键', self._on_toggle_require_hotkey,
                checked=lambda item: CONFIG.get('hover_require_hotkey', True),
            ),
            pystray.MenuItem('悬停快捷键', hotkey_menu),
            pystray.MenuItem('悬停延迟', delay_menu),
            pystray.MenuItem('翻译引擎', engine_menu),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem('退出', self._on_exit),
        )

    def _setup_tray(self):
        self.tray = pystray.Icon(
            'translate_popup', self.tray_icon,
            '划词翻译 (EN→中)',
            menu=self._build_tray_menu()
        )

    def _on_exit(self, icon=None, item=None):
        if self._mouse_listener and self._mouse_listener.running:
            self._mouse_listener.stop()
        self.hotkey_gate.stop()
        if self.tray:
            self.tray.stop()
        self.popup.hide()
        self.root.quit()
        self.root.destroy()
        sys.exit(0)

    # ── Run ───────────────────────────────────────────────────────
    def run(self):
        _log(f'STARTUP config={dict(CONFIG)}')
        self._setup_tray()

        self._mouse_listener = mouse.Listener(
            on_move=self._on_mouse_move,
            on_click=self._on_mouse_click,
        )
        self._mouse_listener.start()
        self.hotkey_gate.start()
        _log('Listeners started')

        threading.Thread(target=self.tray.run, daemon=True).start()

        try:
            self.root.mainloop()
        except KeyboardInterrupt:
            self._on_exit()


# ═══════════════════════════════════════════════════════════════════════
# Entry Point
# ═══════════════════════════════════════════════════════════════════════
def main():
    app = TranslateApp()
    app.run()


if __name__ == '__main__':
    main()
