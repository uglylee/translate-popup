# Translate Popup - 划词翻译工具

Windows 桌面翻译悬浮窗。选中/三击/悬停任意英文文本，自动弹出中文翻译。

## 功能

- **划词翻译** — 拖拽选中英文文本，弹出悬浮窗显示中文翻译，点击其他位置消失
- **三击翻译** — 快速点击三下选中段落，自动触发翻译
- **悬停翻译** — 按快捷键（默认 Alt）切换开关，开启后鼠标悬停英文自动翻译
- **并行竞速** — Google 翻译与本地 Ollama 同时运行，取最快结果
- **翻译缓存** — 已翻译文本自动缓存，再次出现秒出结果
- **连接池复用** — HTTP 长连接，减少重复握手延迟

## 安装

```bash
pip install -r requirements.txt
```

需要 [Ollama](https://ollama.com/) 本地模型（可选，安装后可离线翻译）：

```bash
ollama pull qwen2.5:0.5b
```

## 使用

双击 `run_silent.vbs` 启动，托盘出现蓝色 "T" 图标。

| 操作 | 说明 |
|------|------|
| 选中文本 | 拖拽鼠标选中英文 → 自动翻译弹窗 |
| 三击文本 | 快速点击三下 → 选中整段翻译 |
| Alt 切换 | 按一次开悬停 / 再按关悬停 |
| 悬停 | 鼠标停在英文上 50ms → 自动翻译 |
| 右键托盘 | 修改快捷键 / 延迟 / 翻译引擎 |

## 配置

编辑 `config.json` 或通过托盘菜单修改：

```json
{
    "hover_translation": true,
    "hover_delay_ms": 50,
    "hover_hotkey": "alt",
    "hover_require_hotkey": true,
    "translator_engine": "race",
    "ollama_model": "qwen2.5:0.5b",
    "ollama_host": "http://localhost:11434"
}
```

| 配置项 | 说明 |
|--------|------|
| `translator_engine` | `race` 并行竞速 / `ollama` 本地 / `google` 谷歌 |
| `hover_delay_ms` | 悬停触发延迟（毫秒） |
| `hover_hotkey` | 悬停开关快捷键 |
| `hover_require_hotkey` | 是否必须按快捷键才触发悬停 |

## 依赖

- `pywin32` — Windows API
- `pynput` — 全局鼠标键盘监听
- `uiautomation` — UI Automation 取词（零干扰）
- `pystray` + `Pillow` — 系统托盘
- `requests` — HTTP 连接池
- `pythoncom` — COM 线程初始化
