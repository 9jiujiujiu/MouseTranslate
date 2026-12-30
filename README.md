# 划词翻译 · MouseTranslate

Windows 64 位后台划词翻译工具：在任意软件里拖选文字、松手即译，译文卡片直接浮在选区旁边，不用点任何按钮。中文自动译成英文，英文自动译成中文。v1.9.6 起取词改用 Windows UI Automation，默认完全不碰剪贴板。

![设置界面](设置界面v1.9.3.png)

## 功能亮点

- **拖选即译**：浏览器、Word、WPS、微信、PDF 阅读器、记事本里拖选文字松手就出译文；双击选词也会翻译。
- **边划词边翻译**：鼠标还按着拖动时，选区旁边就实时显示译文，松手后再补全整句。
- **短词离线、长句在线**：短词/短句走本地 ONNX 量化模型（`mt_models`，不联网、秒出），长句走在线 Bing 翻译；分界字数可调（默认 24 字）。
- **单词卡**：点译文里的英文单词弹出词典卡片——词性、音标、词形变化、同义词、词根与同根词，圆角浮窗 + 顺滑滚动，由 `card_ui`（Electron）渲染。
- **不抢剪贴板**：优先 UIA 读取当前选区，经典文本框用系统原生消息兜底；老软件可在设置里手动开启「允许剪贴板兜底」。
- **设置窗口**：左键单击托盘「译」图标打开，可切换引擎、开关实时预览、调整字号/宽度/停留时间/选区长度上限（默认 300 字）、开机自启、创建桌面快捷方式等。
- **快捷键**：`Ctrl + Alt + T` 暂停/恢复，`Ctrl + Alt + C` 复制上次译文。

## 下载即用（成品）

到本仓库的 **Releases** 页面下载 `MouseTranslate-v1.9.6-win64.zip`（约 296 MB），解压后得到 `划词翻译-v1.9.6` 文件夹，保持以下三者在一起：

```
划词翻译-v1.9.6/
├─ 划词翻译.exe        主程序
├─ card_ui/            单词卡渲染引擎（Electron 运行时，约 220 MB）
└─ mt_models/          本地离线翻译模型（中→英 / 英→中，约 220 MB）
```

双击 `划词翻译.exe` 即可，免安装。首次运行 Windows 可能弹出「已保护你的电脑」，点「更多信息」→「仍要运行」。详细用法、设置项、常见问题见 [使用说明.md](使用说明.md) 与 [安装与使用.txt](安装与使用.txt)。

## 仓库内容

| 路径 | 说明 |
| --- | --- |
| `mouse_translate.py` | 主程序单文件源码（Python，Win32 API 经 ctypes 调用；本地翻译用 ONNX Runtime + HuggingFace tokenizers） |
| `card_ui/app/` | 单词卡前端源码（Electron：`main.js`、`preload.js`、`index.html`、`package.json`） |
| `icon.ico` | 应用图标 |
| `设置界面v1.9.3.png` | 设置窗口截图 |
| `使用说明.md` | 完整使用说明（功能、快捷键、设置项、FAQ、更新记录） |
| `安装与使用.txt` | 精简版安装与使用说明 |

以下内容因体积过大（单个文件超过 GitHub 100 MB 限制）不纳入 Git，只在 Releases 中提供成品包：

- `mt_models/`：本地翻译模型（opus-mt 中英双向 ONNX 量化模型，约 220 MB）
- `card_ui/runtime/`：Electron 运行时（约 220 MB）
- `划词翻译.exe` 与发布用压缩包

## 从源码运行

1. 安装 64 位 Python 与依赖：

   ```powershell
   pip install uiautomation onnxruntime numpy tokenizers
   ```

2. 把 Release 成品包里的 `mt_models/` 与 `card_ui/runtime/` 复制到本目录（与 `mouse_translate.py` 同级）。
   - 没有 `mt_models/` 时程序仍可运行，但本地离线翻译不可用（自动退回在线翻译），单词卡仍可正常弹出。
   - 没有 `card_ui/runtime/` 时，单词卡退回内置原生卡片（日志会记录 `web card: electron missing -> native card`）。
3. 运行：

   ```powershell
   python mouse_translate.py
   ```

配置与日志保存在 `%APPDATA%\MouseTranslate\`（`config.json`、`log.txt`），删除该目录即恢复默认。

## 制作人

九九9九
