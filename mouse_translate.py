# -*- coding: utf-8 -*-
"""
划词翻译 (MouseTranslate)
------------------------------------------------------------
后台常驻，鼠标拖选文本后松开鼠标，自动在选区旁弹出中英互译结果。
纯 ctypes + 标准库实现，无第三方运行时依赖。

功能：
  - 全局鼠标钩子，拖选(或双击选词)松手即触发
  - 自动判断语种：中文 -> 英文，英文 -> 中文
  - 翻译引擎：本地 ONNX 模型（离线、快，主）-> Bing / MyMemory（在线兜底）
  - 边划词边翻译：拖动选区时就开始实时翻译并流式出字
  - 无激活悬浮卡片贴在光标旁，几秒后自动消失
  - 点卡片上的英文单词，弹出单词卡片（词性、词根、同义词、词形变化）
  - 托盘图标：启用/暂停、方向切换、显示原文、退出
  - 快捷键：Ctrl+Alt+T 暂停/恢复，Ctrl+Alt+C 复制上次译文
  - 取词默认不碰剪贴板：优先 UI Automation 读取选区，经典 Edit 控件用
    EM_GETSEL + WM_GETTEXT 兜底；剪贴板兜底默认关闭（可在设置里开启）
"""

import ctypes
import ctypes.wintypes as wt
import http.cookiejar
import json
import math
import os
import re
import socket
import subprocess
import sys
import threading
import time
import urllib.parse
import urllib.request

try:
    import uiautomation as _uia_auto
    _UIA_IMPORT_ERR = None
except Exception as _uia_exc:
    _uia_auto = None
    _UIA_IMPORT_ERR = _uia_exc

APP_NAME = "MouseTranslate"
APP_TITLE = "划词翻译"
VERSION = "1.9.6"

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)
shell32 = ctypes.WinDLL("shell32", use_last_error=True)
try:
    winmm = ctypes.WinDLL("winmm", use_last_error=True)
except Exception:
    winmm = None

LRESULT = ctypes.c_ssize_t
WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM)
HOOKPROC = ctypes.WINFUNCTYPE(LRESULT, ctypes.c_int, wt.WPARAM, wt.LPARAM)

# ---------------------------------------------------------------- 常量
WM_DESTROY = 0x0002
WM_CLOSE = 0x0010
WM_TIMER = 0x0113
WM_CONTEXTMENU = 0x007B
WM_HOTKEY = 0x0312
WM_MOUSEMOVE = 0x0200
WM_LBUTTONDOWN = 0x0201
WM_LBUTTONUP = 0x0202
WM_LBUTTONDBLCLK = 0x0203
WM_COPY = 0x0301
WM_RBUTTONUP = 0x0205
WM_APP = 0x8000
WM_TRAY = WM_APP + 10
WM_SHOW_RESULT = WM_APP + 11
WM_DEMO_CARD = WM_APP + 20
WM_SHOW_SETTINGS = WM_APP + 12
WM_WORD_READY = WM_APP + 13

MAIN_CLASS = "MTWndMain"

WH_MOUSE_LL = 14
HC_ACTION = 0

MOD_ALT = 0x0001
MOD_CONTROL = 0x0002

VK_CONTROL = 0x11
VK_C = 0x43
VK_T = 0x54
KEYEVENTF_KEYUP = 0x0002

CF_UNICODETEXT = 13
GMEM_MOVEABLE = 0x0002

MF_STRING = 0x0000
MF_GRAYED = 0x0001
MF_CHECKED = 0x0008
MF_SEPARATOR = 0x0800
MF_POPUP = 0x0010
TPM_RETURNCMD = 0x0100
TPM_RIGHTBUTTON = 0x0002
TPM_BOTTOMALIGN = 0x0020
TPM_LEFTALIGN = 0x0000

NIF_MESSAGE = 0x0001
NIF_ICON = 0x0002
NIF_TIP = 0x0004
NIM_ADD = 0x0000
NIM_MODIFY = 0x0001
NIM_DELETE = 0x0002

WS_POPUP = 0x80000000
WS_CLIPCHILDREN = 0x02000000
WS_CLIPSIBLINGS = 0x04000000
WS_EX_COMPOSITED = 0x02000000
WS_EX_LAYERED = 0x00080000
WS_EX_TOPMOST = 0x00000008
WS_EX_TOOLWINDOW = 0x00000080
WS_EX_NOACTIVATE = 0x08000000
WS_EX_TRANSPARENT = 0x00000020

SW_HIDE = 0
SW_SHOWNOACTIVATE = 4
HWND_MESSAGE = wt.HWND(-3)

ULW_ALPHA = 0x00000002
AC_SRC_OVER = 0x00
AC_SRC_ALPHA = 0x01

DT_LEFT = 0x0000
DT_TOP = 0x0000
DT_WORDBREAK = 0x0010
DT_NOPREFIX = 0x0800
DT_CALCRECT = 0x0400

TRANSPARENT_BK = 1
ANTIALIASED_QUALITY = 4
DEFAULT_CHARSET = 1

PROCESS_PER_MONITOR_DPI_AWARE = 2

# 控件样式
WS_CHILD = 0x40000000
WS_VISIBLE = 0x10000000
WS_TABSTOP = 0x00010000
WS_BORDER = 0x00800000
WS_CAPTION = 0x00C00000
WS_SYSMENU = 0x00080000
WS_MINIMIZEBOX = 0x00020000
BS_AUTOCHECKBOX = 0x00000003
BS_AUTORADIOBUTTON = 0x00000009
WS_GROUP = 0x00020000
BS_GROUPBOX = 0x00000007
BS_PUSHBUTTON = 0x00000000
BS_DEFPUSHBUTTON = 0x00000001
CBS_DROPDOWNLIST = 0x00000003
ES_NUMBER = 0x00002000
ES_AUTOHSCROLL = 0x00000080
ES_MULTILINE = 0x00000004
ES_READONLY = 0x00000800
ES_AUTOVSCROLL = 0x00000040
WS_VSCROLL = 0x00200000
EM_SETSEL = 0x00B1
EM_EXSETSEL = 0x0437
EM_SETCHARFORMAT = 0x0444
EM_SETPARAFORMAT = 0x0447
EM_SETBKGNDCOLOR = 0x0443
EM_SETREADONLY = 0x041F
EM_LIMITTEXT = 0x00C5
EM_SCROLLCARET = 0x00B7
SCF_SELECTION = 0x0001
CFM_BOLD = 0x00000001
CFM_SIZE = 0x80000000
CFM_COLOR = 0x40000000
CFM_FACE = 0x20000000
CFM_WEIGHT = 0x00400000
PFM_SPACEBEFORE = 0x00000040
PFM_SPACEAFTER = 0x00000080
WM_NCLBUTTONDOWN = 0x00A1
WM_CTLCOLOREDIT = 0x0133
WM_ERASEBKGND = 0x0014
WM_PAINT = 0x000F
HTCAPTION = 2

# 单词卡片配色（COLORREF: 0x00BBGGRR）
CARD_BG = 0x00FCFBFA        # #FAFBFC
CARD_HEAD = 0x00F6F4F3      # #F3F4F6
CARD_LINE = 0x00EBE7E5      # #E5E7EB
CARD_TITLE = 0x00271811     # #111827
CARD_TEXT = 0x00514137      # #374151
CARD_DIM = 0x0080726B       # #6B7280
POS_COLORS = {
    "n.": 0x00EB6325, "v.": 0x00669605, "adj.": 0x000677D9, "adv.": 0x00ED3A7C,
    "prep.": 0x00B29108, "pron.": 0x00B29108, "conj.": 0x00B29108,
    "det.": 0x00B29108, "art.": 0x00B29108, "num.": 0x00B29108,
}
CARD_TIMER = 2
CARD_MAX_ALIVE = 90
SCROLL_TIMER = 3
WM_MOUSEWHEEL = 0x020A
EM_LINESCROLL = 0x00B6
EM_POSFROMCHAR = 0x00D6
WM_GETTEXTLENGTH = 0x000E
EM_GETLINECOUNT = 0x00BA
GWLP_WNDPROC = -4
WM_SETCURSOR = 0x0020
IDC_HAND = 32649
IDC_ARROW = 32512
WM_COMMAND = 0x0111
WM_NOTIFY = 0x004E
WM_CTLCOLORSTATIC = 0x0138
SS_RIGHT = 0x0002
SS_CENTERIMAGE = 0x0200

WATERMARK_TEXT = "制作人：九九9九"
WATERMARK_COLOR = 0x009E9E9E  # RGB(158,158,158) 浅灰
EM_SETEVENTMASK = 0x0445
EM_REQUESTRESIZE = 0x0448
ENM_REQUESTRESIZE = 0x00010000
EN_REQUESTRESIZE = 0x0701
WM_SETFONT = 0x0030
WM_GETTEXT = 0x000D
WM_SETTEXT = 0x000C
EM_GETSEL = 0x00B0
SMTO_ABORTIFHUNG = 0x0002
BM_GETCHECK = 0x00F0
BM_SETCHECK = 0x00F1
CB_ADDSTRING = 0x0143
CB_GETCURSEL = 0x0147
CB_SETCURSEL = 0x014E
MB_OK = 0x00000000
MB_ICONINFORMATION = 0x00000040
MB_ICONWARNING = 0x00000030
CSIDL_DESKTOPDIRECTORY = 0x0010

# ---------------------------------------------------------------- 结构体


class POINT(ctypes.Structure):
    _fields_ = [("x", wt.LONG), ("y", wt.LONG)]


class RECT(ctypes.Structure):
    _fields_ = [("left", wt.LONG), ("top", wt.LONG), ("right", wt.LONG), ("bottom", wt.LONG)]


class SIZE(ctypes.Structure):
    _fields_ = [("cx", wt.LONG), ("cy", wt.LONG)]


class MSLLHOOKSTRUCT(ctypes.Structure):
    _fields_ = [
        ("pt", POINT),
        ("mouseData", wt.DWORD),
        ("flags", wt.DWORD),
        ("time", wt.DWORD),
        ("dwExtraInfo", ctypes.c_size_t),
    ]


class MSG(ctypes.Structure):
    _fields_ = [
        ("hwnd", wt.HWND),
        ("message", wt.UINT),
        ("wParam", wt.WPARAM),
        ("lParam", wt.LPARAM),
        ("time", wt.DWORD),
        ("pt", POINT),
    ]


class WNDCLASSW(ctypes.Structure):
    _fields_ = [
        ("style", wt.UINT),
        ("lpfnWndProc", WNDPROC),
        ("cbClsExtra", ctypes.c_int),
        ("cbWndExtra", ctypes.c_int),
        ("hInstance", wt.HINSTANCE),
        ("hIcon", wt.HICON),
        ("hCursor", wt.HANDLE),
        ("hbrBackground", wt.HBRUSH),
        ("lpszMenuName", wt.LPCWSTR),
        ("lpszClassName", wt.LPCWSTR),
    ]


class CHARFORMAT2W(ctypes.Structure):
    _fields_ = [
        ("cbSize", wt.DWORD), ("dwMask", wt.DWORD), ("dwEffects", wt.DWORD),
        ("yHeight", ctypes.c_long), ("yOffset", ctypes.c_long),
        ("crTextColor", wt.DWORD), ("bCharSet", wt.BYTE), ("bPitchAndFamily", wt.BYTE),
        ("szFaceName", wt.WCHAR * 32), ("wWeight", wt.WORD), ("sSpacing", ctypes.c_short),
        ("crBackColor", wt.DWORD), ("lcid", wt.DWORD), ("dwReserved", wt.DWORD),
        ("sStyle", ctypes.c_short), ("wKerning", wt.WORD), ("bUnderlineType", wt.BYTE),
        ("bAnimation", wt.BYTE), ("bRevAuthor", wt.BYTE), ("bUnderlineColor", wt.BYTE),
    ]


class PARAFORMAT2(ctypes.Structure):
    _fields_ = [
        ("cbSize", wt.DWORD), ("dwMask", wt.DWORD), ("wNumbering", wt.WORD),
        ("wEffects", wt.WORD), ("dxStartIndent", ctypes.c_long),
        ("dxRightIndent", ctypes.c_long), ("dxOffset", ctypes.c_long),
        ("wAlignment", wt.WORD), ("cTabCount", ctypes.c_short),
        ("rgxTabs", ctypes.c_long * 32), ("dySpaceBefore", ctypes.c_long),
        ("dySpaceAfter", ctypes.c_long), ("dyLineSpacing", ctypes.c_long),
        ("sStyle", ctypes.c_short), ("bLineSpacingRule", wt.BYTE),
        ("bOutlineLevel", wt.BYTE), ("wShadingWeight", wt.WORD),
        ("wShadingStyle", wt.WORD), ("wNumberingStart", wt.WORD),
        ("wNumberingStyle", wt.WORD), ("wNumberingTab", wt.WORD),
        ("wBorderSpace", wt.WORD), ("wBorderWidth", wt.WORD), ("wBorders", wt.WORD),
    ]


class BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", wt.DWORD),
        ("biWidth", wt.LONG),
        ("biHeight", wt.LONG),
        ("biPlanes", wt.WORD),
        ("biBitCount", wt.WORD),
        ("biCompression", wt.DWORD),
        ("biSizeImage", wt.DWORD),
        ("biXPelsPerMeter", wt.LONG),
        ("biYPelsPerMeter", wt.LONG),
        ("biClrUsed", wt.DWORD),
        ("biClrImportant", wt.DWORD),
    ]


class BITMAPINFO(ctypes.Structure):
    _fields_ = [("bmiHeader", BITMAPINFOHEADER), ("bmiColors", wt.DWORD * 3)]


class BLENDFUNCTION(ctypes.Structure):
    _fields_ = [
        ("BlendOp", ctypes.c_ubyte),
        ("BlendFlags", ctypes.c_ubyte),
        ("SourceConstantAlpha", ctypes.c_ubyte),
        ("AlphaFormat", ctypes.c_ubyte),
    ]


class GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", wt.DWORD),
        ("Data2", wt.WORD),
        ("Data3", wt.WORD),
        ("Data4", ctypes.c_ubyte * 8),
    ]


class GUITHREADINFO(ctypes.Structure):
    _fields_ = [
        ("cbSize", wt.DWORD), ("flags", wt.DWORD),
        ("hwndActive", wt.HWND), ("hwndFocus", wt.HWND), ("hwndCapture", wt.HWND),
        ("hwndMenuOwner", wt.HWND), ("hwndMoveSize", wt.HWND), ("hwndCaret", wt.HWND),
        ("rcCaret", RECT),
    ]


class NOTIFYICONDATAW(ctypes.Structure):
    _fields_ = [
        ("cbSize", wt.DWORD),
        ("hWnd", wt.HWND),
        ("uID", wt.UINT),
        ("uFlags", wt.UINT),
        ("uCallbackMessage", wt.UINT),
        ("hIcon", wt.HICON),
        ("szTip", wt.WCHAR * 128),
        ("dwState", wt.DWORD),
        ("dwStateMask", wt.DWORD),
        ("szInfo", wt.WCHAR * 256),
        ("uVersion", wt.UINT),
        ("szInfoTitle", wt.WCHAR * 64),
        ("dwInfoFlags", wt.DWORD),
        ("guidItem", GUID),
        ("hBalloonIcon", wt.HICON),
    ]


class ICONINFO(ctypes.Structure):
    _fields_ = [
        ("fIcon", wt.BOOL),
        ("xHotspot", wt.DWORD),
        ("yHotspot", wt.DWORD),
        ("hbmMask", wt.HBITMAP),
        ("hbmColor", wt.HBITMAP),
    ]


# ---------------------------------------------------------------- API 签名
user32.SetWindowsHookExW.restype = ctypes.c_void_p
user32.SetWindowsHookExW.argtypes = [ctypes.c_int, HOOKPROC, ctypes.c_void_p, wt.DWORD]
user32.CallNextHookEx.restype = LRESULT
user32.CallNextHookEx.argtypes = [ctypes.c_void_p, ctypes.c_int, wt.WPARAM, wt.LPARAM]
user32.UnhookWindowsHookEx.argtypes = [ctypes.c_void_p]

user32.RegisterClassW.argtypes = [ctypes.POINTER(WNDCLASSW)]
user32.CreateWindowExW.restype = wt.HWND
user32.CreateWindowExW.argtypes = [
    wt.DWORD, wt.LPCWSTR, wt.LPCWSTR, wt.DWORD,
    ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
    wt.HWND, wt.HMENU, wt.HINSTANCE, ctypes.c_void_p,
]
user32.DefWindowProcW.restype = LRESULT
user32.DefWindowProcW.argtypes = [wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM]
user32.GetMessageW.argtypes = [ctypes.POINTER(MSG), wt.HWND, wt.UINT, wt.UINT]
user32.GetMessageW.restype = ctypes.c_int
user32.DispatchMessageW.argtypes = [ctypes.POINTER(MSG)]
user32.PostMessageW.argtypes = [wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM]
user32.SendMessageW.argtypes = [wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM]
user32.SendMessageW.restype = LRESULT
user32.PostThreadMessageW.argtypes = [wt.DWORD, wt.UINT, wt.WPARAM, wt.LPARAM]
user32.SetWindowLongPtrW.restype = ctypes.c_void_p
user32.SetWindowLongPtrW.argtypes = [wt.HWND, ctypes.c_int, ctypes.c_void_p]
user32.CallWindowProcW.restype = LRESULT
user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM]
user32.SetCapture.restype = wt.HWND
user32.SetCapture.argtypes = [wt.HWND]
user32.ReleaseCapture.restype = wt.BOOL
user32.ReleaseCapture.argtypes = []

user32.GetDC.restype = wt.HDC
user32.GetDC.argtypes = [wt.HWND]
user32.ReleaseDC.argtypes = [wt.HWND, wt.HDC]
user32.UpdateLayeredWindow.argtypes = [
    wt.HWND, wt.HDC, ctypes.POINTER(POINT), ctypes.POINTER(SIZE), wt.HDC,
    ctypes.POINTER(POINT), wt.DWORD, ctypes.POINTER(BLENDFUNCTION), wt.DWORD,
]
user32.ShowWindow.argtypes = [wt.HWND, ctypes.c_int]
user32.SetTimer.argtypes = [wt.HWND, ctypes.c_size_t, wt.UINT, ctypes.c_void_p]
user32.KillTimer.argtypes = [wt.HWND, ctypes.c_size_t]
user32.GetCursorPos.argtypes = [ctypes.POINTER(POINT)]
class TEXTMETRICW(ctypes.Structure):
    _fields_ = [("tmHeight", wt.LONG), ("tmAscent", wt.LONG),
                ("tmDescent", wt.LONG), ("tmInternalLeading", wt.LONG),
                ("tmExternalLeading", wt.LONG), ("tmAveCharWidth", wt.LONG),
                ("tmMaxCharWidth", wt.LONG), ("tmWeight", wt.LONG),
                ("tmOverhang", wt.LONG), ("tmDigitizedAspectX", wt.LONG),
                ("tmDigitizedAspectY", wt.LONG), ("tmFirstChar", wt.WCHAR),
                ("tmLastChar", wt.WCHAR), ("tmDefaultChar", wt.WCHAR),
                ("tmBreakChar", wt.WCHAR), ("tmItalic", ctypes.c_byte),
                ("tmUnderlined", ctypes.c_byte), ("tmStruckOut", ctypes.c_byte),
                ("tmPitchAndFamily", ctypes.c_byte), ("tmCharSet", ctypes.c_byte)]


gdi32.GetTextMetricsW.argtypes = [wt.HDC, ctypes.c_void_p]
gdi32.GetTextMetricsW.restype = wt.BOOL
gdi32.GetTextExtentPoint32W.argtypes = [wt.HDC, wt.LPCWSTR, ctypes.c_int, ctypes.POINTER(SIZE)]
gdi32.TextOutW.argtypes = [wt.HDC, ctypes.c_int, ctypes.c_int, wt.LPCWSTR, ctypes.c_int]
user32.SetCursor.argtypes = [wt.HANDLE]
user32.SetCursor.restype = wt.HANDLE
user32.LoadCursorW.restype = wt.HANDLE
user32.LoadCursorW.argtypes = [wt.HINSTANCE, wt.LPCWSTR]
user32.keybd_event.argtypes = [ctypes.c_ubyte, ctypes.c_ubyte, wt.DWORD, ctypes.c_size_t]
user32.WindowFromPoint.restype = wt.HWND
user32.WindowFromPoint.argtypes = [POINT]
user32.GetWindowThreadProcessId.argtypes = [wt.HWND, ctypes.POINTER(wt.DWORD)]
user32.CreatePopupMenu.restype = wt.HMENU
user32.AppendMenuW.argtypes = [wt.HMENU, wt.UINT, ctypes.c_size_t, wt.LPCWSTR]
user32.TrackPopupMenu.argtypes = [
    wt.HMENU, wt.UINT, ctypes.c_int, ctypes.c_int, ctypes.c_int, wt.HWND, ctypes.c_void_p,
]
user32.TrackPopupMenu.restype = ctypes.c_int
user32.DestroyMenu.argtypes = [wt.HMENU]
user32.SetForegroundWindow.argtypes = [wt.HWND]
user32.GetForegroundWindow.restype = wt.HWND
user32.BringWindowToTop.argtypes = [wt.HWND]
user32.AttachThreadInput.argtypes = [wt.DWORD, wt.DWORD, wt.BOOL]
user32.FindWindowW.restype = wt.HWND
user32.FindWindowW.argtypes = [wt.LPCWSTR, wt.LPCWSTR]
user32.RegisterWindowMessageW.restype = wt.UINT
user32.RegisterWindowMessageW.argtypes = [wt.LPCWSTR]
kernel32.GetCurrentThreadId.restype = wt.DWORD
user32.LoadIconW.restype = wt.HICON
user32.LoadIconW.argtypes = [wt.HINSTANCE, wt.LPCWSTR]
user32.CreateIconIndirect.argtypes = [ctypes.POINTER(ICONINFO)]
user32.CreateIconIndirect.restype = wt.HICON
user32.DestroyIcon.argtypes = [wt.HICON]
user32.RegisterHotKey.argtypes = [wt.HWND, ctypes.c_int, wt.UINT, wt.UINT]
user32.UnregisterHotKey.argtypes = [wt.HWND, ctypes.c_int]
user32.GetSystemMetrics.argtypes = [ctypes.c_int]
user32.SystemParametersInfoW.argtypes = [wt.UINT, wt.UINT, ctypes.c_void_p, wt.UINT]

gdi32.CreateCompatibleDC.restype = wt.HDC
gdi32.CreateCompatibleDC.argtypes = [wt.HDC]
gdi32.CreateCompatibleBitmap.restype = wt.HBITMAP
gdi32.CreateCompatibleBitmap.argtypes = [wt.HDC, ctypes.c_int, ctypes.c_int]
gdi32.CreateDIBSection.restype = wt.HBITMAP
gdi32.CreateDIBSection.argtypes = [
    wt.HDC, ctypes.POINTER(BITMAPINFO), wt.UINT,
    ctypes.POINTER(ctypes.c_void_p), wt.HANDLE, wt.DWORD,
]
gdi32.SelectObject.restype = wt.HGDIOBJ
gdi32.SelectObject.argtypes = [wt.HDC, wt.HGDIOBJ]
gdi32.DeleteObject.argtypes = [wt.HGDIOBJ]
gdi32.DeleteDC.argtypes = [wt.HDC]
gdi32.CreateFontW.restype = wt.HFONT
gdi32.CreateFontW.argtypes = [
    ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
    wt.DWORD, wt.DWORD, wt.DWORD, wt.DWORD, wt.DWORD, wt.DWORD, wt.DWORD,
    wt.DWORD, wt.LPCWSTR,
]
gdi32.SetBkMode.argtypes = [wt.HDC, ctypes.c_int]
gdi32.SetBkColor.argtypes = [wt.HDC, wt.COLORREF]
gdi32.SetBkColor.restype = wt.COLORREF
gdi32.GetDeviceCaps.restype = ctypes.c_int
gdi32.GetDeviceCaps.argtypes = [wt.HDC, ctypes.c_int]
user32.DestroyWindow.argtypes = [wt.HWND]
user32.TranslateMessage.argtypes = [ctypes.POINTER(MSG)]
user32.PostQuitMessage.argtypes = [ctypes.c_int]
shell32.Shell_NotifyIconW.argtypes = [wt.DWORD, ctypes.POINTER(NOTIFYICONDATAW)]
gdi32.SetTextColor.argtypes = [wt.HDC, wt.COLORREF]
user32.GetSysColorBrush.restype = wt.HBRUSH
user32.GetSysColorBrush.argtypes = [ctypes.c_int]
gdi32.CreatePen.restype = wt.HPEN
gdi32.CreatePen.argtypes = [ctypes.c_int, ctypes.c_int, wt.COLORREF]
gdi32.CreateSolidBrush.restype = wt.HBRUSH
gdi32.CreateSolidBrush.argtypes = [wt.COLORREF]
gdi32.CreateBitmap.restype = wt.HBITMAP
gdi32.CreateBitmap.argtypes = [ctypes.c_int, ctypes.c_int, wt.UINT, wt.UINT, ctypes.c_void_p]

kernel32.GlobalAlloc.restype = wt.HGLOBAL
kernel32.GlobalAlloc.argtypes = [wt.UINT, ctypes.c_size_t]
kernel32.GlobalLock.restype = ctypes.c_void_p
kernel32.GlobalLock.argtypes = [wt.HGLOBAL]
kernel32.GlobalUnlock.argtypes = [wt.HGLOBAL]
kernel32.GetModuleHandleW.restype = wt.HMODULE
kernel32.GetModuleHandleW.argtypes = [wt.LPCWSTR]
kernel32.CreateMutexW.restype = wt.HANDLE
kernel32.CreateMutexW.argtypes = [ctypes.c_void_p, wt.BOOL, wt.LPCWSTR]
kernel32.GetCurrentProcessId.restype = wt.DWORD
kernel32.GetCurrentThreadId.restype = wt.DWORD

user32.OpenClipboard.argtypes = [wt.HWND]
user32.GetClipboardData.restype = wt.HANDLE
user32.GetClipboardData.argtypes = [wt.UINT]
user32.SetClipboardData.restype = wt.HANDLE
user32.SetClipboardData.argtypes = [wt.UINT, wt.HANDLE]
user32.EmptyClipboard.argtypes = []
user32.CloseClipboard.argtypes = []
user32.DrawTextW.argtypes = [wt.HDC, wt.LPCWSTR, ctypes.c_int, ctypes.POINTER(RECT), wt.UINT]
user32.DrawTextW.restype = ctypes.c_int
gdi32.CreateRoundRectRgn.restype = wt.HANDLE
gdi32.CreateRoundRectRgn.argtypes = [ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
                                     ctypes.c_int, ctypes.c_int]
user32.SetWindowRgn.argtypes = [wt.HWND, wt.HANDLE, wt.BOOL]
user32.InvalidateRect.argtypes = [wt.HWND, ctypes.c_void_p, wt.BOOL]


class NMHDR(ctypes.Structure):
    _fields_ = [("hwndFrom", wt.HWND), ("idFrom", ctypes.c_size_t), ("code", ctypes.c_uint)]


class REQRESIZE(ctypes.Structure):
    _fields_ = [("nmhdr", NMHDR), ("rc", RECT)]


class PAINTSTRUCT(ctypes.Structure):
    _fields_ = [("hdc", wt.HDC), ("fErase", wt.BOOL), ("rcPaint", RECT),
                ("fRestore", wt.BOOL), ("fIncUpdate", wt.BOOL),
                ("rgbReserved", ctypes.c_byte * 32)]


user32.BeginPaint.restype = wt.HDC
user32.BeginPaint.argtypes = [wt.HWND, ctypes.POINTER(PAINTSTRUCT)]
user32.EndPaint.argtypes = [wt.HWND, ctypes.POINTER(PAINTSTRUCT)]
user32.GetClientRect.argtypes = [wt.HWND, ctypes.POINTER(RECT)]
kernel32.LoadLibraryW.restype = wt.HMODULE
kernel32.LoadLibraryW.argtypes = [wt.LPCWSTR]
user32.MonitorFromPoint.restype = wt.HANDLE
user32.MonitorFromPoint.argtypes = [POINT, wt.DWORD]
user32.GetMonitorInfoW.argtypes = [wt.HANDLE, ctypes.c_void_p]
user32.MessageBoxW.argtypes = [wt.HWND, wt.LPCWSTR, wt.LPCWSTR, wt.UINT]
user32.SetWindowTextW.argtypes = [wt.HWND, wt.LPCWSTR]
user32.GetWindowTextW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
user32.GetWindowTextW.restype = ctypes.c_int
user32.BringWindowToTop.argtypes = [wt.HWND]
user32.SetWindowPos.argtypes = [wt.HWND, wt.HWND, ctypes.c_int, ctypes.c_int,
                                ctypes.c_int, ctypes.c_int, wt.UINT]
user32.AdjustWindowRectEx.argtypes = [ctypes.POINTER(RECT), wt.DWORD, wt.BOOL, wt.DWORD]
user32.GetWindowRect.argtypes = [wt.HWND, ctypes.POINTER(RECT)]
user32.GetParent.argtypes = [wt.HWND]
user32.GetParent.restype = wt.HWND
user32.GetClassNameW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
user32.GetClassNameW.restype = ctypes.c_int
user32.GetGUIThreadInfo.argtypes = [wt.DWORD, ctypes.POINTER(GUITHREADINFO)]
user32.GetGUIThreadInfo.restype = wt.BOOL
user32.SendMessageTimeoutW.argtypes = [
    wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM, wt.UINT, wt.UINT,
    ctypes.POINTER(ctypes.c_size_t)]
user32.SendMessageTimeoutW.restype = LRESULT
shell32.SHGetFolderPathW.argtypes = [wt.HWND, ctypes.c_int, wt.HANDLE, wt.DWORD, wt.LPWSTR]


# ---------------------------------------------------------------- 基础工具
def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def data_dir():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    d = os.path.join(base, APP_NAME)
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        d = app_dir()
    return d


LOG_PATH = os.path.join(data_dir(), "log.txt")
_log_lock = threading.Lock()


def log(msg):
    try:
        with _log_lock:
            if os.path.exists(LOG_PATH) and os.path.getsize(LOG_PATH) > 400_000:
                os.remove(LOG_PATH)
            with open(LOG_PATH, "a", encoding="utf-8") as f:
                f.write("%s  %s\n" % (time.strftime("%Y-%m-%d %H:%M:%S"), msg))
    except Exception:
        pass


DEFAULT_CFG = {
    "enabled": True,
    "direction": "auto",          # auto / zh2en / en2zh
    "show_original": False,
    "max_width": 420,
    "font_size": 16,              # 逻辑像素(pt*96/72 近似)
    "auto_hide_ms": 4500,
    "word_card_timeout": 12,      # 单词卡片自动关闭（秒），0 = 不自动关
    "trigger_double_click": True,
    "min_drag_px": 6,
    # hybrid = 短词/短句走本地离线，长句走在线；local/bing/mymemory 是实际可用的引擎顺序
    "providers": ["hybrid", "local", "bing", "mymemory"],
    "short_max": 24,              # 短词上限：去掉空白后不超过这个字数走本地，超过走在线
    "live_translate": True,       # 边划词边翻译（拖动时实时出译文）
    "local_threads": 4,           # 本地模型推理线程数（留余量给界面和其它程序）
    "max_chars": 300,             # 单次翻译的选区字符上限，超了直接取消翻译
    "clipboard_fallback": False,  # 兼容兜底：仅当 UIA 和原生控件都取不到词时才模拟 Ctrl+C（默认关闭）
    "cfg_ver": 4,
}

# 原始选区字符数超过这个值（如不小心全选整篇文档）就不再清洗/翻译，直接按过长处理
MAX_SELECTION_SCAN = 20000


def hptr(v):
    """把 GDI/USER 句柄安全地包成指针（句柄可能带高位）。"""
    try:
        v = int(v) & 0xFFFFFFFFFFFFFFFF
    except Exception:
        return None
    return ctypes.c_void_p(v - (1 << 64) if v >= (1 << 63) else v)


# ---------------------------------------------------------------- 配置（带防呆校正）
VALID_PROVIDERS = ("hybrid", "local", "bing", "mymemory", "google")


def _cfg_bool(v, default):
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(v)
    if isinstance(v, str):
        s = v.strip().lower()
        if s in ("1", "true", "yes", "on", "是", "开"):
            return True
        if s in ("0", "false", "no", "off", "否", "关", ""):
            return False
    return default


def _cfg_int(v, default, lo, hi):
    try:
        if isinstance(v, bool):
            raise ValueError("bool")
        n = int(float(v))
    except Exception:
        return default
    return max(lo, min(hi, n))


def sanitize_cfg(cfg):
    """把任何来源（手改、旧版、损坏）的配置校正成合法值，避免设置窗口或翻译引擎崩溃。"""
    src = cfg if isinstance(cfg, dict) else {}
    out = dict(DEFAULT_CFG)
    out["enabled"] = _cfg_bool(src.get("enabled", True), True)
    dv = src.get("direction", "auto")
    out["direction"] = dv if dv in ("auto", "zh2en", "en2zh") else "auto"
    out["show_original"] = _cfg_bool(src.get("show_original", False), False)
    out["max_width"] = _cfg_int(src.get("max_width"), 420, 280, 640)
    out["font_size"] = _cfg_int(src.get("font_size"), 16, 12, 24)
    out["auto_hide_ms"] = _cfg_int(src.get("auto_hide_ms"), 4500, 2000, 15000)
    out["word_card_timeout"] = _cfg_int(src.get("word_card_timeout"), 12, 0, 120)
    out["trigger_double_click"] = _cfg_bool(src.get("trigger_double_click", True), True)
    out["min_drag_px"] = _cfg_int(src.get("min_drag_px"), 6, 2, 40)
    provs = src.get("providers")
    clean = []
    if isinstance(provs, (list, tuple)):
        for p in provs:
            if isinstance(p, str) and p in VALID_PROVIDERS and p not in clean:
                clean.append(p)
    if not any(p in ("local", "bing", "mymemory", "google") for p in clean):
        clean = list(DEFAULT_CFG["providers"])
    elif "hybrid" in clean and "local" not in clean:
        clean.insert(1, "local")  # 混合模式必须有本地引擎，否则短词没法走离线
    out["providers"] = clean
    out["max_chars"] = _cfg_int(src.get("max_chars"), 300, 50, 5000)
    out["short_max"] = _cfg_int(src.get("short_max"), 24, 4, 300)
    if out["short_max"] >= out["max_chars"]:
        # 短词上限不能大于等于选区上限，否则长句永远轮不到在线，甚至全被取消
        out["short_max"] = max(4, out["max_chars"] - 1)
    out["live_translate"] = _cfg_bool(src.get("live_translate", True), True)
    out["local_threads"] = _cfg_int(src.get("local_threads"), 4, 1, 16)
    out["clipboard_fallback"] = _cfg_bool(src.get("clipboard_fallback", False), False)
    out["cfg_ver"] = 4
    return out


def load_cfg():
    d = data_dir()
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        pass
    path = os.path.join(d, "config.json")
    bak = path + ".bak"
    # 主配置损坏或丢失时自动读取上一次的备份
    src_path = path if os.path.exists(path) else (bak if os.path.exists(bak) else None)
    raw = {}
    if src_path:
        try:
            with open(src_path, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if not isinstance(raw, dict):
                raise ValueError("配置根节点不是对象")
        except Exception as e:
            log("load cfg fail (%s), use defaults: %r" % (os.path.basename(src_path), e))
            try:
                bad = os.path.join(d, "config.bad.json")
                if os.path.exists(bad):
                    os.remove(bad)
                os.replace(src_path, bad)
            except Exception:
                pass
            raw = {}
            src_path = None
    try:
        ver = _cfg_int(raw.get("cfg_ver"), 1, 1, 999)
        cfg = dict(DEFAULT_CFG)
        cfg.update(raw)
        # v1.8.x -> v1.9.0：翻译方式改为「本地优先，在线兜底」
        if ver < 2:
            cfg["providers"] = ["local", "bing", "mymemory"]
            cfg["live_translate"] = True
        # v1.9.2 -> v1.9.3：默认改为「短词离线 + 长句在线」
        if ver < 3 and cfg.get("providers") == ["local", "bing", "mymemory"]:
            cfg["providers"] = ["hybrid", "local", "bing", "mymemory"]
        # v1.9.5 -> v1.9.6：取词改为 UI Automation / 原生控件，不再默认用剪贴板
        if ver < 4:
            cfg["clipboard_fallback"] = False
        clean = sanitize_cfg(cfg)
        if src_path != path or not os.path.exists(path) or ver < 4 or not raw:
            save_cfg(clean)
        return clean
    except Exception as e:
        log("load cfg fail: %r" % e)
        return dict(DEFAULT_CFG)


def save_cfg(cfg):
    """原子写入：先写临时文件，再替换；旧文件留作 .bak，写一半崩溃也不会丢配置。"""
    try:
        d = data_dir()
        os.makedirs(d, exist_ok=True)
        path = os.path.join(d, "config.json")
        tmp = path + ".tmp"
        bak = path + ".bak"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
            f.flush()
            try:
                os.fsync(f.fileno())
            except Exception:
                pass
        if os.path.exists(path):
            try:
                os.replace(path, bak)
            except Exception:
                pass
        os.replace(tmp, path)
    except Exception as e:
        log("save cfg fail: %r" % e)
        try:
            with open(os.path.join(data_dir(), "config.json"), "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
        except Exception:
            pass


def desktop_dir():
    buf = ctypes.create_unicode_buffer(512)
    try:
        shell32.SHGetFolderPathW(None, CSIDL_DESKTOPDIRECTORY, None, 0, buf)
        if buf.value and os.path.isdir(buf.value):
            return buf.value
    except Exception:
        pass
    d = os.path.join(os.path.expanduser("~"), "Desktop")
    return d if os.path.isdir(d) else os.path.expanduser("~")


def shortcut_path():
    return os.path.join(desktop_dir(), "%s.lnk" % APP_TITLE)


def set_window_text(hwnd, text):
    user32.SetWindowTextW(hwnd, text)


def get_window_text(hwnd):
    buf = ctypes.create_unicode_buffer(64)
    user32.GetWindowTextW(hwnd, buf, 64)
    return buf.value


def create_shortcut():
    """在桌面创建快捷方式，返回 (ok, 路径或错误信息)。"""
    target = os.path.abspath(sys.executable if getattr(sys, "frozen", False) else sys.argv[0])
    if not getattr(sys, "frozen", False):
        pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
        target = pyw if os.path.exists(pyw) else sys.executable
    workdir = os.path.dirname(target)
    lnk = shortcut_path()
    ps = (
        "$W=New-Object -ComObject WScript.Shell;"
        "$s=$W.CreateShortcut('%s');"
        "$s.TargetPath='%s';$s.WorkingDirectory='%s';"
        "$s.IconLocation='%s,0';$s.Description='%s';$s.Save()"
    ) % (lnk.replace("'", "''"), target.replace("'", "''"),
         workdir.replace("'", "''"), target.replace("'", "''"), APP_TITLE)
    try:
        import subprocess
        flags = 0x08000000  # CREATE_NO_WINDOW
        subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                       creationflags=flags, timeout=25,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        if os.path.exists(lnk):
            return True, lnk
        return False, "快捷方式未生成"
    except Exception as e:
        log("shortcut fail %r" % e)
        return False, str(e)


RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
RUN_NAME = "MouseTranslate"


def exe_path():
    if getattr(sys, "frozen", False):
        return sys.executable
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    return (pyw if os.path.exists(pyw) else sys.executable) + ' "%s"' % os.path.abspath(sys.argv[0])


def is_autostart():
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as k:
            v, _ = winreg.QueryValueEx(k, RUN_NAME)
            return bool(v)
    except Exception:
        return False


def set_autostart(on):
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE) as k:
            if on:
                winreg.SetValueEx(k, RUN_NAME, 0, winreg.REG_SZ, '"%s"' % exe_path())
            else:
                try:
                    winreg.DeleteValue(k, RUN_NAME)
                except FileNotFoundError:
                    pass
        return True
    except Exception as e:
        log("autostart fail %r" % e)
        return False


# ---------------------------------------------------------------- 翻译引擎
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")


def detect_dir(text, mode):
    if mode == "zh2en":
        return "zh2en"
    if mode == "en2zh":
        return "en2zh"
    cjk = len(CJK_RE.findall(text))
    letters = len(re.findall(r"[A-Za-z]", text))
    if cjk and cjk * 3 >= letters:
        return "zh2en"
    if cjk and cjk >= 2:
        return "zh2en"
    return "en2zh"


def split_chunks(text, limit):
    """按句子边界切分，单段不超过 limit 字符。"""
    if len(text) <= limit:
        return [text]
    parts, buf = [], ""
    for seg in re.split(r"(?<=[。！？；\.\!\?\;\n])", text):
        if not seg:
            continue
        if len(buf) + len(seg) <= limit:
            buf += seg
        else:
            if buf:
                parts.append(buf)
            while len(seg) > limit:
                parts.append(seg[:limit])
                seg = seg[limit:]
            buf = seg
    if buf:
        parts.append(buf)
    return parts or [text[:limit]]


class BingEngine(object):
    name = "Bing"

    def __init__(self):
        self.opener = None
        self.ig = self.iid = self.key = self.token = None
        self.ts = 0.0

    def _new_session(self):
        cj = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
        self.opener.addheaders = [("User-Agent", UA),
                                  ("Accept-Language", "zh-CN,zh;q=0.9,en;q=0.8")]

    def _refresh(self, force=False):
        if not force and self.token and time.time() - self.ts < 240:
            return
        if self.opener is None:
            self._new_session()
        html = self.opener.open("https://cn.bing.com/translator", timeout=8).read().decode("utf-8", "ignore")
        ig = re.search(r'IG:"([0-9A-Fa-f]+)"', html)
        iid = re.search(r'data-iid="([^"]+)"', html)
        m = re.search(r'params_AbusePreventionHelper\s*=\s*\[(\d+),"([^"]+)"', html)
        if not (ig and m):
            raise RuntimeError("bing token parse failed")
        self.ig = ig.group(1)
        self.iid = iid.group(1) if iid else "translator.5023"
        self.key = m.group(1)
        self.token = m.group(2)
        self.ts = time.time()

    def _once(self, text, to):
        self._refresh()
        body = urllib.parse.urlencode({
            "fromLang": "auto-detect", "text": text, "to": to,
            "token": self.token, "key": self.key,
        }).encode()
        url = "https://cn.bing.com/ttranslatev3?isVertical=1&IG=%s&IID=%s" % (self.ig, self.iid)
        req = urllib.request.Request(url, data=body, headers={
            "Content-Type": "application/x-www-form-urlencoded",
            "Referer": "https://cn.bing.com/translator",
            "Origin": "https://cn.bing.com",
            "User-Agent": UA,
        })
        raw = self.opener.open(req, timeout=8).read().decode("utf-8", "ignore")
        j = json.loads(raw)
        if isinstance(j, list) and j and isinstance(j[0], dict) and "translations" in j[0]:
            return "".join(t.get("text", "") for t in j[0]["translations"])
        raise RuntimeError("bing bad response: %s" % raw[:120])

    def translate(self, text, to):
        to = "en" if to == "en" else "zh-Hans"
        try:
            return self._once(text, to)
        except Exception:
            self._refresh(force=True)
            return self._once(text, to)


class MyMemoryEngine(object):
    name = "MyMemory"

    def translate(self, text, to):
        src, tgt = ("zh-CN", "en") if to == "en" else ("en", "zh-CN")
        url = "https://api.mymemory.translated.net/get?q=%s&langpair=%s|%s" % (
            urllib.parse.quote(text), src, tgt)
        req = urllib.request.Request(url, headers={"User-Agent": UA})
        j = json.loads(urllib.request.urlopen(req, timeout=8).read().decode("utf-8", "ignore"))
        if int(j.get("responseStatus", 0)) != 200:
            raise RuntimeError("mymemory: %s" % j.get("responseDetails"))
        out = (j.get("responseData") or {}).get("translatedText") or ""
        if not out or "QUERY LENGTH LIMIT" in out.upper():
            raise RuntimeError("mymemory empty")
        return out


class GoogleEngine(object):
    name = "Google"

    def translate(self, text, to):
        tl = "en" if to == "en" else "zh-CN"
        url = ("https://translate.googleapis.com/translate_a/single?client=gtx&sl=auto&tl=%s&dt=t&q=%s"
               % (tl, urllib.parse.quote(text)))
        req = urllib.request.Request(url, headers={"User-Agent": UA})
        j = json.loads(urllib.request.urlopen(req, timeout=6).read().decode("utf-8", "ignore"))
        out = "".join(seg[0] for seg in j[0] if seg and seg[0])
        if not out:
            raise RuntimeError("google empty")
        return out


# ---------------------------------------------------------------- 本地翻译（ONNX，离线）
LOCAL_MODEL_DIR = "mt_models"


class TranslateCancelled(Exception):
    pass


def split_sentences(text):
    """切句（保留标点），超长句再按 220 字左右切块。
    逐句翻译：便于流式出字、实时预览与最终结果共享缓存。"""
    text = (text or "").strip()
    if not text:
        return []
    sents, buf, n = [], "", len(text)
    for i, ch in enumerate(text):
        buf += ch
        brk = False
        if ch in "\u3002\uff01\uff1f\uff1b!?;\n":
            brk = True
        elif ch == ".":
            nxt = text[i + 1] if i + 1 < n else ""
            if not nxt or nxt.isspace() or nxt in "\"'\u201d\u2019)]\uff09\u3011\u300d":
                brk = True
        if brk:
            if buf.strip():
                sents.append(buf.strip())
            buf = ""
    if buf.strip():
        sents.append(buf.strip())
    out = []
    for sent in sents:
        while len(sent) > 220:
            cut = max(sent.rfind("\uff0c", 0, 220), sent.rfind(",", 0, 220), sent.rfind(" ", 0, 220))
            if cut < 40:
                cut = 220
            piece, sent = sent[:cut].strip(), sent[cut:].strip()
            if piece:
                out.append(piece)
        if sent:
            out.append(sent)
    return out or [text]


class LocalMarian(object):
    """单向 Marian ONNX 模型（量化）：贪心解码 + KV 缓存，支持流式回调与取消。"""

    def __init__(self, model_dir, zh_en, threads=4):
        self.dir = model_dir
        self.zh_en = zh_en
        self.threads = threads
        self._lock = threading.Lock()
        self._loaded = False
        self._err = None
        self.load_ms = 0.0
        self.tok = self.enc = self.dec = None
        self.np = None
        self.n_layers = 0
        self.out_names = []

    def files_ok(self):
        d = self.dir
        return all(os.path.exists(os.path.join(d, p)) for p in (
            "tokenizer.json",
            os.path.join("onnx", "encoder_model_quantized.onnx"),
            os.path.join("onnx", "decoder_model_merged_quantized.onnx")))

    def load(self):
        if self._loaded:
            return
        if self._err:
            raise RuntimeError(self._err)
        if not self.files_ok():
            self._err = "local model missing: %s" % self.dir
            raise RuntimeError(self._err)
        try:
            t0 = time.time()
            import numpy as np
            import onnxruntime as ort
            from tokenizers import Tokenizer
            tok = Tokenizer.from_file(os.path.join(self.dir, "tokenizer.json"))
            tok.enable_truncation(max_length=480)
            # 默认启用 CPU 内存池：实测关闭后工作集能省约一半，但单句耗时增加约 60%，
# 优先保证划词翻译的响应速度，所以保持默认开启。
            so = ort.SessionOptions()
            so.intra_op_num_threads = max(1, int(self.threads))
            so.inter_op_num_threads = 1
            so.log_severity_level = 3
            try:
                so.graph_optimization_level = ort.GraphOptimizationLevel.ORT_ENABLE_ALL
            except Exception:
                pass
            enc = ort.InferenceSession(os.path.join(self.dir, "onnx", "encoder_model_quantized.onnx"),
                                       so, providers=["CPUExecutionProvider"])
            dec = ort.InferenceSession(os.path.join(self.dir, "onnx", "decoder_model_merged_quantized.onnx"),
                                       so, providers=["CPUExecutionProvider"])
            self.n_layers = sum(1 for i in dec.get_inputs() if i.name.endswith(".decoder.key"))
            self.out_names = [o.name for o in dec.get_outputs()]
            self.np = np
            self.tok, self.enc, self.dec = tok, enc, dec
            self.load_ms = (time.time() - t0) * 1000.0
            self._loaded = True
        except Exception as e:
            self._err = "local model load fail: %r" % (e,)
            raise RuntimeError(self._err)

    def _clean(self, txt):
        txt = (txt or "").strip()
        if not txt:
            return ""
        if self.zh_en:
            txt = re.sub(r"\s+", " ", txt)
            txt = re.sub(r"\s+([,.!?;:%)\]])", r"\1", txt)
            txt = re.sub(r"([(\[])\s+", r"\1", txt)
        else:
            txt = re.sub(r"\s+", " ", txt)
            cjk = r"\u3400-\u9fff\u3000-\u303f\uff00-\uffef"
            txt = re.sub(r"(?<=[" + cjk + r"])\s+(?=[" + cjk + r"])", "", txt)
            txt = re.sub(r"\s+([\uff0c\u3002\uff01\uff1f\uff1b\uff1a\u3001\uff09\u300d\u300f\u3011])", r"\1", txt)
            txt = re.sub(r"([\uff08\u300c\u300e\u3010])\s+", r"\1", txt)
        return txt.strip()

    def translate(self, text, on_partial=None, cancel=None):
        if not self._loaded:
            self.load()
        with self._lock:
            np = self.np
            ids = self.tok.encode(text).ids
            if not ids:
                return ""
            if len(ids) > 480:
                ids = ids[:480]
            if cancel is not None and cancel.is_set():
                raise TranslateCancelled()
            x = np.array([ids], dtype=np.int64)
            mask = np.ones_like(x)
            hs = self.enc.run(["last_hidden_state"], {"input_ids": x, "attention_mask": mask})[0]
            past = {}
            z = np.zeros((1, 8, 0, 64), dtype=np.float32)
            for i in range(self.n_layers):
                past["past_key_values.%d.decoder.key" % i] = z
                past["past_key_values.%d.decoder.value" % i] = z
                past["past_key_values.%d.encoder.key" % i] = z
                past["past_key_values.%d.encoder.value" % i] = z
            tok_id = 65000
            out = []
            max_new = min(400, max(24, len(ids) * (2 if self.zh_en else 1) + 16))
            last_emit = 0.0
            last_tok, run = -1, 0
            names = self.out_names
            dec = self.dec
            for step in range(max_new):
                if cancel is not None and (step & 3) == 0 and cancel.is_set():
                    raise TranslateCancelled()
                feed = {
                    "encoder_attention_mask": mask,
                    "input_ids": np.array([[tok_id]], dtype=np.int64),
                    "encoder_hidden_states": hs,
                    "use_cache_branch": np.array([step > 0], dtype=bool),
                }
                feed.update(past)
                res = dec.run(None, feed)
                lg = res[0][0, -1].astype(np.float32, copy=True)
                lg[65000] = -1e9
                tok_id = int(np.argmax(lg))
                if tok_id == 0:
                    break
                out.append(tok_id)
                if tok_id == last_tok:
                    run += 1
                else:
                    last_tok, run = tok_id, 1
                if run >= 12:
                    break  # 防复读
                for i in range(1, len(names)):
                    nm = names[i]
                    if step > 0 and ".encoder." in nm:
                        continue  # 缓存分支返回的 encoder 占位是空张量，沿用首步结果
                    past[nm.replace("present.", "past_key_values.")] = res[i]
                if on_partial is not None and (step == 0 or time.time() - last_emit >= 0.07):
                    last_emit = time.time()
                    on_partial(self._clean(self.tok.decode(out, skip_special_tokens=True)))
            txt = self._clean(self.tok.decode(out, skip_special_tokens=True))
            if not txt:
                raise RuntimeError("local empty result")
            return txt


class LocalEngine(object):
    name = "本地"

    def __init__(self, root, threads=4):
        self.root = root
        self.threads = threads
        self._models = {}
        self._mlock = threading.Lock()

    def sub_for(self, direction):
        return "zh-en" if direction in ("zh2en", "en") else "en-zh"

    def model(self, direction):
        sub = self.sub_for(direction)
        with self._mlock:
            m = self._models.get(sub)
            if m is None:
                m = LocalMarian(os.path.join(self.root, sub), sub == "zh-en", self.threads)
                self._models[sub] = m
            return m

    def available(self, direction):
        return self.model(direction).files_ok()

    def is_loaded(self, direction):
        m = self._models.get(self.sub_for(direction))
        return bool(m and m._loaded)

    def warm(self, direction):
        m = self.model(direction)
        m.load()
        return m.load_ms

    def translate(self, text, to, on_partial=None, cancel=None):
        m = self.model("zh2en" if to == "en" else "en2zh")
        return m.translate(text, on_partial=on_partial, cancel=cancel)


class Translator(object):
    def __init__(self, cfg):
        self.cfg = cfg
        self.engines = {
            "local": LocalEngine(os.path.join(app_dir(), LOCAL_MODEL_DIR),
                                 int(cfg.get("local_threads", 4) or 4)),
            "bing": BingEngine(),
            "mymemory": MyMemoryEngine(),
            "google": GoogleEngine(),
        }
        self.chunk_cache = {}
        self.cache_lock = threading.Lock()

    def order(self):
        order = [p for p in (self.cfg.get("providers") or []) if p in self.engines]
        if not order:
            order = ["local", "bing", "mymemory"]
        return order

    def is_hybrid(self):
        return "hybrid" in (self.cfg.get("providers") or [])

    def short_max(self):
        try:
            v = int(self.cfg.get("short_max", 24) or 24)
        except Exception:
            v = 24
        return max(4, min(300, v))

    def is_short(self, text):
        """去掉空白后按字数判断：短词/短句走本地离线，长句走在线。"""
        return len(re.sub(r"\s+", "", text or "")) <= self.short_max()

    def _cache_get(self, direction, sentence):
        with self.cache_lock:
            return self.chunk_cache.get((direction, sentence))

    def _cache_put(self, direction, sentence, out, engine):
        with self.cache_lock:
            if len(self.chunk_cache) > 600:
                self.chunk_cache.clear()
            self.chunk_cache[(direction, sentence)] = (out, engine)

    def _online_chunk(self, chunk, to, order):
        last_err = None
        for pname in order:
            eng = self.engines[pname]
            try:
                res = eng.translate(chunk, to)
                if res and res.strip():
                    return res.strip(), pname
            except Exception as e:
                last_err = e
                log("engine %s fail: %r" % (pname, e))
        raise RuntimeError("all engines failed: %r" % (last_err,))

    def _run_online(self, text, direction, order, on_partial=None, cancel=None):
        to = "en" if direction == "zh2en" else "zh-CN"
        chunks = split_chunks(text, 850 if "bing" in order else 420)
        joiner = " " if direction == "zh2en" else ""
        outs, used = [], None
        for chunk in chunks:
            if cancel is not None and cancel.is_set():
                raise TranslateCancelled()
            p_order = ([used] if used in order else []) + [p for p in order if p != used]
            last_err = None
            got = None
            for pname in p_order:
                try:
                    res = self.engines[pname].translate(chunk, to)
                    if res and res.strip():
                        got = res.strip()
                        used = pname
                        break
                except Exception as e:
                    last_err = e
                    log("engine %s fail: %r" % (pname, e))
            if got is None:
                raise RuntimeError("all engines failed: %r" % (last_err,))
            outs.append(got)
            if on_partial is not None:
                try:
                    on_partial(joiner.join(outs))
                except Exception:
                    pass
        return joiner.join(outs), (self.engines[used].name if used else "?")

    def _run_local(self, text, direction, order, on_partial=None, cancel=None):
        local = self.engines["local"]
        online = [p for p in order if p != "local"]
        to = "en" if direction == "zh2en" else "zh-Hans"
        joiner = " " if direction == "zh2en" else ""
        sents = split_sentences(text)
        outs = []
        fallback_names = []
        for sent in sents:
            if cancel is not None and cancel.is_set():
                raise TranslateCancelled()
            hit = self._cache_get(direction, sent)
            if hit:
                outs.append(hit[0])
                continue
            base = list(outs)

            def on_part(partial, _base=base):
                if on_partial is not None and partial:
                    on_partial(joiner.join(_base + [partial]).strip())

            got, ename, err = None, "本地", None
            try:
                got = local.translate(sent, to, on_partial=on_part, cancel=cancel)
            except TranslateCancelled:
                raise
            except Exception as e:
                err = e
                log("local fail: %r" % (e,))
            if got is None:
                if not online:
                    raise RuntimeError("local fail: %r" % (err,))
                got, pname = self._online_chunk(sent, to, online)
                ename = self.engines[pname].name
                fallback_names.append(ename)
            got = (got or "").strip()
            if not got:
                raise RuntimeError("empty translation")
            self._cache_put(direction, sent, got, ename)
            outs.append(got)
            if on_partial is not None:
                try:
                    on_partial(joiner.join(outs))
                except Exception:
                    pass
        label = "本地" if not fallback_names else ("本地+" + fallback_names[0])
        return joiner.join(outs).strip(), label

    def run(self, text, direction, on_partial=None, cancel=None):
        order = self.order()
        if "local" in order:
            local = self.engines["local"]
            if local.available(direction):
                if self.is_hybrid() and not self.is_short(text):
                    # 长句：优先在线（Bing 等），在线都失败再回退本地离线
                    online_only = [p for p in order if p != "local"]
                    if online_only:
                        try:
                            return self._run_online(text, direction, online_only, on_partial, cancel)
                        except TranslateCancelled:
                            raise
                        except Exception as e:
                            log("online(long) fail -> local: %r" % (e,))
                try:
                    return self._run_local(text, direction, order, on_partial, cancel)
                except TranslateCancelled:
                    raise
                except Exception as e:
                    log("local engine fail -> online: %r" % (e,))
                    order = [p for p in order if p != "local"]
                    if not order:
                        raise
            else:
                log("local model missing for %s -> online" % direction)
                order = [p for p in order if p != "local"]
        if not order:
            order = ["bing", "mymemory"]
        return self._run_online(text, direction, order, on_partial, cancel)


# ---------------------------------------------------------------- 剪贴板
def _open_clip(retries=14, delay=0.012):
    for _ in range(retries):
        if user32.OpenClipboard(None):
            return True
        time.sleep(delay)
    return False


def get_clip_text():
    if not _open_clip():
        return None
    try:
        h = user32.GetClipboardData(CF_UNICODETEXT)
        if not h:
            return ""
        p = kernel32.GlobalLock(h)
        if not p:
            return ""
        try:
            return ctypes.wstring_at(p)
        finally:
            kernel32.GlobalUnlock(h)
    except Exception as e:
        log("get_clip fail %r" % e)
        return None
    finally:
        user32.CloseClipboard()


def set_clip_text(text):
    if text is None:
        return
    if not _open_clip():
        return
    try:
        user32.EmptyClipboard()
        data = text.encode("utf-16-le") + b"\x00\x00"
        h = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(data))
        if not h:
            return
        p = kernel32.GlobalLock(h)
        if not p:
            return
        ctypes.memmove(p, data, len(data))
        kernel32.GlobalUnlock(h)
        user32.SetClipboardData(CF_UNICODETEXT, h)
    except Exception as e:
        log("set_clip fail %r" % e)
    finally:
        user32.CloseClipboard()


def send_copy():
    user32.keybd_event(VK_CONTROL, 0, 0, 0)
    time.sleep(0.01)
    user32.keybd_event(VK_C, 0, 0, 0)
    time.sleep(0.012)
    user32.keybd_event(VK_C, 0, KEYEVENTF_KEYUP, 0)
    time.sleep(0.012)
    user32.keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, 0)


# ---------------------------------------------------------------- 取词（UI Automation，不碰剪贴板）
def _uia_read_selection(max_len):
    """只读当前焦点控件的选区。返回 (status, text)：
    ok=取到文字；empty=控件支持 TextPattern 但没有选中文字；
    unsupported=控件没有 TextPattern；error=UIA 调用异常。"""
    if _uia_auto is None:
        return ("unsupported", None)
    try:
        c = _uia_auto.GetFocusedControl()
    except Exception:
        return ("error", None)
    if not c:
        return ("empty", None)
    tp = None
    cur = c
    for _ in range(4):
        if cur is None:
            break
        try:
            tp = cur.GetPattern(_uia_auto.PatternId.TextPattern)
        except Exception:
            tp = None
        if tp:
            break
        try:
            cur = cur.GetParentControl()
        except Exception:
            cur = None
    if not tp:
        return ("unsupported", None)
    try:
        sel = tp.GetSelection()
    except Exception:
        return ("error", None)
    if not sel:
        return ("empty", None)
    parts = []
    total = 0
    try:
        for r in sel:
            try:
                left = max(1, max_len - total)
                t = r.GetText(left)
            except Exception:
                t = ""
            if t:
                parts.append(t)
                total += len(t)
                if total >= max_len:
                    break
    except Exception:
        return ("error", None)
    txt = "".join(parts)
    if not txt.strip():
        return ("empty", None)
    return ("ok", txt)


class UiaTextReader(object):
    """在独立线程里常驻调用 UI Automation：每线程单独初始化 COM，
    请求只保留最新一次；目标程序忙时最多等 STUCK 秒就换新线程，绝不卡住取词流程。"""

    STUCK = 2.0

    def __init__(self):
        self.cv = threading.Condition()
        self.want = 0
        self.done = -1
        self.status = "idle"
        self.text = None
        self.busy = False
        self.busy_since = 0.0
        self.wid = 0
        self.spawned = False

    def _spawn_locked(self):
        if self.spawned:
            # uiautomation 的客户端单例绑定首次创建它的线程；换线程前重置
            try:
                import uiautomation.uiautomation as _uim
                _uim._AutomationClient._instance = None
            except Exception:
                pass
        self.spawned = True
        self.wid += 1
        my = self.wid
        self.busy = False
        self.busy_since = 0.0
        t = threading.Thread(target=self._loop, args=(my,), daemon=True, name="UiaReader")
        t.start()

    def _loop(self, my):
        init_err = None
        if _uia_auto is not None:
            try:
                _uia_auto.InitializeUIAutomationInCurrentThread()
                _uia_auto.SetGlobalSearchTimeout(0.35)
            except Exception as e:
                init_err = e
        while True:
            with self.cv:
                while self.want <= self.done:
                    if my != self.wid:
                        return
                    self.cv.wait()
                if my != self.wid:
                    return
                g = self.want
                self.busy = True
                self.busy_since = time.time()
            if _uia_auto is None:
                st, txt = "unsupported", None
            elif init_err is not None:
                st, txt = "error", None
            else:
                try:
                    st, txt = _uia_read_selection(MAX_SELECTION_SCAN + 1)
                except Exception:
                    st, txt = "error", None
            with self.cv:
                if my != self.wid:
                    return
                self.busy = False
                self.done = g
                self.status = st
                self.text = txt
                self.cv.notify_all()

    def request(self, timeout):
        """同步等待本次取词结果；超时返回 ('timeout', None)，调用方完全不会被拖住。"""
        if _uia_auto is None:
            return ("unsupported", None)
        deadline = time.time() + max(0.01, timeout)
        with self.cv:
            if not self.spawned:
                self._spawn_locked()
            self.want += 1
            g = self.want
            self.cv.notify_all()
            respawned = False
            while self.done < g:
                left = deadline - time.time()
                if left <= 0:
                    return ("timeout", None)
                if (self.busy and not respawned
                        and time.time() - self.busy_since > self.STUCK):
                    self._spawn_locked()
                    respawned = True
                self.cv.wait(min(left, 0.04))
            return (self.status, self.text)


# ---------------------------------------------------------------- 词典
UA_DICT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
           "(KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36")


def _http_json(url, timeout=7):
    req = urllib.request.Request(url, headers={
        "User-Agent": UA_DICT,
        "Accept": "application/json,text/plain,*/*",
        "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
    })
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8", "replace"))


def _blank_word(word):
    return {"word": word, "phonetic": "", "senses": [], "forms": [],
            "synos": [], "roots": [], "etym": "", "source": ""}


def dict_youdao(word):
    url = ("https://dict.youdao.com/jsonapi?q=%s&dict=ec&client=web&keyfrom=webdict"
           % urllib.parse.quote(word))
    d = _http_json(url, 7)
    if not isinstance(d, dict):
        return None
    out = _blank_word(word)
    out["source"] = "有道词典"
    ec = (d.get("ec") or {}).get("word") or []
    if ec:
        w = ec[0]
        out["phonetic"] = (w.get("usphone") or w.get("ukphone") or "").strip()
        for trs in w.get("trs") or []:
            for tr in trs.get("tr") or []:
                for line in (tr.get("l") or {}).get("i") or []:
                    if isinstance(line, str) and line.strip():
                        out["senses"].append(line.strip())
        for item in w.get("wfs") or []:
            f = item.get("wf") or {}
            if f.get("name") and f.get("value"):
                out["forms"].append((f["name"], f["value"]))
    for s in ((d.get("syno") or {}).get("synos") or []):
        so = s.get("syno") or {}
        ws = [x.get("w") for x in (so.get("ws") or []) if x.get("w")]
        if ws:
            out["synos"].append({"pos": so.get("pos") or "",
                                 "tran": (so.get("tran") or "").strip(), "words": ws})
    for r in ((d.get("rel_word") or {}).get("rels") or []):
        ro = r.get("rel") or {}
        ws = [(x.get("word"), (x.get("tran") or "").strip())
              for x in (ro.get("words") or []) if x.get("word")]
        if ws:
            out["roots"].append({"pos": ro.get("pos") or "", "words": ws})
    et = (((d.get("etym") or {}).get("etyms") or {}).get("zh") or [])
    if et:
        out["etym"] = (et[0].get("value") or "").strip()
    if not out["senses"] and not out["synos"] and not out["roots"]:
        return None
    return out


def dict_freedict(word):
    url = "https://api.dictionaryapi.dev/api/v2/entries/en/%s" % urllib.parse.quote(word)
    d = _http_json(url, 8)
    if not isinstance(d, list) or not d or not isinstance(d[0], dict):
        return None
    out = _blank_word(word)
    out["source"] = "Free Dictionary"
    out["phonetic"] = (d[0].get("phonetic") or "").strip()
    for m in (d[0].get("meanings") or [])[:4]:
        pos = m.get("partOfSpeech") or ""
        defs = [x.get("definition") for x in (m.get("definitions") or [])[:2]
                if x.get("definition")]
        if defs:
            out["senses"].append(("%s " % pos if pos else "") + "；".join(defs))
        if m.get("synonyms"):
            out["synos"].append({"pos": pos, "tran": "", "words": m["synonyms"][:6]})
    return out if out["senses"] else None


def dict_lookup(word):
    for fn in (dict_youdao, dict_freedict):
        try:
            data = fn(word)
            if data:
                return data
        except Exception as e:
            log("dict %s fail %r" % (fn.__name__, e))
    return _blank_word(word)


# ---------------------------------------------------------------- 绘制
TEXT_COLOR = (0xF2, 0xF3, 0xF5)      # RGB
DIM_COLOR = (0x9A, 0xA0, 0xAB)
LABEL_COLOR = (0x7C, 0x84, 0x90)
CARD_COLOR = (0x22, 0x24, 0x29)
ACCENT_COLOR = (0x4C, 0x8D, 0xFF)


SRCCOPY = 0x00CC0020
PW_RENDERFULLCONTENT = 2
USE_BODY_PAGE = False        # PrintWindow 抓子窗口时会把被裁剪区域画成背景，暂不启用
PM_REMOVE = 0x0001
WM_QUIT = 0x0012
QS_ALLINPUT = 0x04FF
user32.PeekMessageW.argtypes = [ctypes.POINTER(MSG), wt.HWND, wt.UINT, wt.UINT, wt.UINT]
user32.PeekMessageW.restype = wt.BOOL
user32.MsgWaitForMultipleObjects.argtypes = [wt.DWORD, ctypes.c_void_p, wt.BOOL,
                                             wt.DWORD, wt.DWORD]
user32.MsgWaitForMultipleObjects.restype = wt.DWORD
user32.PrintWindow.argtypes = [wt.HWND, wt.HDC, wt.UINT]
user32.ScrollWindowEx.argtypes = [wt.HWND, ctypes.c_int, ctypes.c_int, ctypes.c_void_p,
                                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, wt.UINT]
user32.PrintWindow.restype = wt.BOOL
gdi32.BitBlt.argtypes = [wt.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
                         wt.HDC, ctypes.c_int, ctypes.c_int, wt.DWORD]
gdi32.BitBlt.restype = wt.BOOL


def _dib(hdc_ref, w_, h_):
    bi = BITMAPINFO()
    bi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
    bi.bmiHeader.biWidth = w_
    bi.bmiHeader.biHeight = -h_
    bi.bmiHeader.biPlanes = 1
    bi.bmiHeader.biBitCount = 32
    bi.bmiHeader.biCompression = 0
    bits = ctypes.c_void_p()
    hbmp = _h32(gdi32.CreateDIBSection(hdc_ref, ctypes.byref(bi), 0, ctypes.byref(bits), None, 0))
    return hbmp, bits


def _split_tokens(text):
    """把一段文字切成可换行的最小单位：中文按字、西文按词，空格粘在前一个词尾。"""
    raw = []
    cur = ""
    for ch in text:
        if ch == " ":
            if cur:
                raw.append(cur)
                cur = ""
            raw.append(" ")
        elif ord(ch) > 127:
            if cur:
                raw.append(cur)
                cur = ""
            raw.append(ch)
        else:
            cur += ch
    if cur:
        raw.append(cur)
    out = []
    for t in raw:
        if t == " " and out:
            out[-1] += " "
        else:
            out.append(t)
    return out


def _h32(v):
    """GDI 句柄是 32 位，ctypes 取回的 64 位值可能带符号扩展垃圾位，统一截断。"""
    return (v or 0) & 0xFFFFFFFF


def make_font(px, weight=400, face="Microsoft YaHei UI"):
    return _h32(gdi32.CreateFontW(-int(px), 0, 0, 0, weight, 0, 0, 0, DEFAULT_CHARSET, 0, 0,
                                  ANTIALIASED_QUALITY, 0, face))


LATIN_FACE = "Segoe UI"
CJK_FACE = "Microsoft YaHei UI"
CJK_RE = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff\u3000-\u303f\uff00-\uffef]")
# 不能出现在行首的标点：断行时让它跟在上一行末尾
PUNCT_RE = re.compile(r"^[，。、；：？！）】》」』”’,.;:?!)\]}\"'%‰℃·]+$")


TOKEN_RE = re.compile(r"[A-Za-z0-9]+(?:['’\-][A-Za-z0-9]+)*|\s+|[^\sA-Za-z0-9]")
POS_RE = re.compile(r"^\s*((?:[a-z]{1,4}\.\s*)+)")
# 释义里的「run 的第三人称单数形式」→ 原形 run
LEMMA_RE = re.compile(
    r"([A-Za-z][A-Za-z'\-]+)\s*的(?:第三人称单数|复数|现在分词|过去式|过去分词|比较级|最高级)形式")


class CardRenderer(object):
    def __init__(self):
        self.hdc_screen = user32.GetDC(None)
        self.dpi = gdi32.GetDeviceCaps(self.hdc_screen, 90) or 96
        self._fonts = {}

    def close(self):
        try:
            user32.ReleaseDC(None, self.hdc_screen)
        except Exception:
            pass

    def _font(self, px, weight, latin):
        key = (int(px), int(weight), 1 if latin else 0)
        f = self._fonts.get(key)
        if not f:
            f = make_font(px, weight, LATIN_FACE if latin else CJK_FACE)
            self._fonts[key] = f
        return f

    def _meas(self, hdc, t, px, weight, latin):
        old = gdi32.SelectObject(hdc, self._font(px, weight, latin))
        sz = SIZE()
        ok = gdi32.GetTextExtentPoint32W(hdc, t, len(t), ctypes.byref(sz))
        gdi32.SelectObject(hdc, old)
        return (sz.cx, sz.cy) if ok else (len(t) * int(px * 0.6), int(px * 1.2))

    def _layout_block(self, hdc, text, px, weight, maxw):
        """自建排版：中英各用各的字体，按词/汉字断行。
        返回 (块最大宽, 块高, [(词, x, y, w, h, 是否拉丁)])。"""
        gdi32.SetBkMode(hdc, TRANSPARENT_BK)
        _, cy_cjk = self._meas(hdc, "汉", px, weight, False)
        _, cy_lat = self._meas(hdc, "Ag", px, weight, True)
        cy = max(cy_cjk, cy_lat) or int(px * 1.2)
        line_h = int(cy * 1.34)
        space_w = self._meas(hdc, " ", px, weight, True)[0] or int(px * 0.3)
        tokens = TOKEN_RE.findall(text) or [text]
        lines, cur, x, space = [], [], 0, 0
        for t in tokens:
            if not t.strip():
                if cur:
                    space = space_w
                continue
            latin = not CJK_RE.search(t)
            tw = self._meas(hdc, t, px, weight, latin)[0]
            if cur and x + space + tw > maxw:
                if PUNCT_RE.match(t):
                    pass  # 标点悬挂：不另起一行，允许轻微溢出
                else:
                    lines.append(cur)
                    cur, x, space = [], 0, 0
            x += space
            cur.append((t, x, tw, latin))
            x += tw
            space = 0
        if cur:
            lines.append(cur)
        out, widest = [], 0
        for li, line in enumerate(lines):
            yy = li * line_h + max(0, (line_h - cy) // 2)
            for t, tx, tw, latin in line:
                out.append((t, tx, yy, tw, cy, latin))
                widest = max(widest, tx + tw)
        return widest, line_h * max(1, len(lines)), out

    def render(self, blocks, maxw_logical, radius_logical, hit_blocks=(), hover_word=None):
        """blocks: [(text, font_px, weight, color, alpha_scale)]
        返回 (W, H, buf, words, shadow)。W/H 含阴影边距 shadow。"""
        s = self.dpi / 96.0
        maxw = int(maxw_logical * s)
        sh = max(8, int(10 * s))            # 外侧柔和阴影的边距
        pad = int(16 * s)
        gap = int(11 * s)
        accent_w = max(3, int(3.5 * s))
        rad = max(10.0, (radius_logical + 6) * s)

        hdc = gdi32.CreateCompatibleDC(self.hdc_screen)
        layouts = []
        for text, px, weight, color, a in blocks:
            layouts.append(self._layout_block(hdc, text, px * s, weight, maxw))

        content_w = max([l[0] for l in layouts] + [int(56 * s)])
        cw = max(int(96 * s), content_w + pad * 2 + accent_w)
        ch = pad * 2 + sum(l[1] for l in layouts) + gap * (len(layouts) - 1)
        W, H = cw + sh * 2, ch + sh * 2

        # 可点击单词的命中矩形（窗口坐标，已含阴影偏移）
        words = []
        y_acc = pad
        for idx, (wid, bh, toks) in enumerate(layouts):
            if idx in hit_blocks:
                for t, tx, ty, tw, th, latin in toks:
                    # 纯数字不当作可点单词，但必须照常画出来（旧正则会把独立数字整个漏掉）
                    if latin and len(t) >= 2 and re.search(r"[A-Za-z]", t):
                        words.append((sh + pad + accent_w + tx, sh + y_acc + ty, tw, th, t))
            y_acc += bh + gap

        x0, y0, x1, y1 = sh, sh, W - sh, H - sh
        card_a = bytearray(W * H)
        shadow_a = bytearray(W * H)
        border = bytearray(W * H)
        for y in range(H):
            cy_ = y + 0.5
            for x in range(W):
                cx_ = x + 0.5
                # 圆角矩形的有符号距离：内部为负，边缘 1px 内做抗锯齿
                dx = max(x0 + rad - cx_, cx_ - (x1 - rad), 0.0)
                dy = max(y0 + rad - cy_, cy_ - (y1 - rad), 0.0)
                d = (dx * dx + dy * dy) ** 0.5 - rad
                a = 0.5 - d
                i = y * W + x
                if a > 0.0:
                    a = 1.0 if a > 1.0 else a
                    card_a[i] = int(a * 246)
                    # 描边同样按圆角轮廓走，否则圆弧段没有亮边、看着像边框在角上断掉
                    if -d < 1.5 * s and a > 0.5:
                        border[i] = 1
                else:
                    # 阴影用卡片同一圆角轮廓的有符号距离向外衰减，
                    # 这样四角的阴影弧与圆角边框严格同形（旧版按矩形边距离算，角上会拐出直角）
                    dd = d if d > 0.0 else 0.0
                    k = 1.0 - dd / (sh + 1.0)
                    if k > 0:
                        shadow_a[i] = int(40 * (k ** 1.9))

        # ---- 底色
        col = bytearray(W * H * 3)
        cb, cg, cr = CARD_COLOR[2], CARD_COLOR[1], CARD_COLOR[0]
        for i in range(W * H):
            col[i * 3] = cb
            col[i * 3 + 1] = cg
            col[i * 3 + 2] = cr

        # ---- 悬停单词：圆角底色高亮（画在文字下面）
        if hover_word:
            hb, hg, hr = ACCENT_COLOR[2], ACCENT_COLOR[1], ACCENT_COLOR[0]
            m = 3 * s
            rr = 3.0 * s
            for wx, wy, ww, wh_, wt_ in words:
                if wt_ != hover_word:
                    continue
                rx0, ry0 = wx - m, wy - 2 * s
                rx1, ry1 = wx + ww + m, wy + wh_ + 2 * s
                for yy in range(max(0, int(ry0)), min(H, int(ry1) + 1)):
                    for xx in range(max(0, int(rx0)), min(W, int(rx1) + 1)):
                        cx_, cy_ = xx + 0.5, yy + 0.5
                        dx = max(rx0 + rr - cx_, cx_ - (rx1 - rr), 0.0)
                        dy = max(ry0 + rr - cy_, cy_ - (ry1 - rr), 0.0)
                        cov = 0.5 - ((dx * dx + dy * dy) ** 0.5 - rr)
                        if cov <= 0:
                            continue
                        cov = 1.0 if cov > 1.0 else cov
                        t = 0.24 * cov
                        p3 = (yy * W + xx) * 3
                        col[p3] = int(col[p3] + (hb - col[p3]) * t)
                        col[p3 + 1] = int(col[p3 + 1] + (hg - col[p3 + 1]) * t)
                        col[p3 + 2] = int(col[p3 + 2] + (hr - col[p3 + 2]) * t)
                break

        # ---- 文字图层
        mbmp, mbits = _dib(self.hdc_screen, W, H)
        mdcm = gdi32.CreateCompatibleDC(self.hdc_screen)
        oldm = gdi32.SelectObject(mdcm, mbmp)
        gdi32.SetBkMode(mdcm, TRANSPARENT_BK)
        gdi32.SetTextColor(mdcm, 0x00FFFFFF)

        y_cursor = sh + pad
        for idx, (text, px, weight, color, a_scale) in enumerate(blocks):
            bw, bh = layouts[idx][0], layouts[idx][1]
            px_p = px * s
            ctypes.memset(mbits, 0, W * H * 4)
            for t, tx, ty, tw, th, latin in layouts[idx][2]:
                f = self._font(px_p, weight, latin)
                oldf = gdi32.SelectObject(mdcm, f)
                gdi32.TextOutW(mdcm, pad + accent_w + sh + tx, y_cursor + ty, t, len(t))
                gdi32.SelectObject(mdcm, oldf)

            raw = ctypes.string_at(mbits, W * H * 4)
            tb, tg, tr = color[2], color[1], color[0]
            asf = a_scale
            y0_ = y_cursor
            y1_ = min(H, y_cursor + bh + int(2 * s))
            for yy in range(y0_, y1_):
                row = yy * W
                for xx in range(pad + accent_w + sh, W):
                    i4 = (row + xx) * 4
                    m = raw[i4]
                    if not m:
                        continue
                    t = (m / 255.0) * asf
                    p3 = (row + xx) * 3
                    col[p3] = int(col[p3] + (tb - col[p3]) * t)
                    col[p3 + 1] = int(col[p3 + 1] + (tg - col[p3 + 1]) * t)
                    col[p3 + 2] = int(col[p3 + 2] + (tr - col[p3 + 2]) * t)
            y_cursor += bh + gap

        # ---- 描边：卡片最外圈提亮一点点，边界更利落
        for i in range(W * H):
            if border[i]:
                p3 = i * 3
                col[p3] = min(255, int(col[p3] + 26))
                col[p3 + 1] = min(255, int(col[p3 + 1] + 26))
                col[p3 + 2] = min(255, int(col[p3 + 2] + 26))

        # ---- 左侧强调条（胶囊形，上下留白；放在描边之后，颜色更实）
        ab, ag, ar = ACCENT_COLOR[2], ACCENT_COLOR[1], ACCENT_COLOR[0]
        ay0 = sh + int(pad * 0.7)
        ay1 = H - sh - int(pad * 0.7)
        acap = max(1.0, accent_w / 2.0)
        for yy in range(ay0, ay1):
            for xx in range(sh, sh + accent_w):
                k = 1.0
                if yy < ay0 + acap:
                    k = 1.0 - (ay0 + acap - yy) / acap
                elif yy > ay1 - acap:
                    k = 1.0 - (yy - (ay1 - acap)) / acap
                if k <= 0:
                    continue
                p3 = (yy * W + xx) * 3
                col[p3] = int(col[p3] + (ab - col[p3]) * k)
                col[p3 + 1] = int(col[p3 + 1] + (ag - col[p3 + 1]) * k)
                col[p3 + 2] = int(col[p3 + 2] + (ar - col[p3 + 2]) * k)

        # ---- 合成预乘 BGRA
        buf = bytearray(W * H * 4)
        for i in range(W * H):
            j = i * 4
            a = card_a[i]
            if a:
                p3 = i * 3
                buf[j] = (col[p3] * a) // 255
                buf[j + 1] = (col[p3 + 1] * a) // 255
                buf[j + 2] = (col[p3 + 2] * a) // 255
                buf[j + 3] = a
            elif shadow_a[i]:
                buf[j + 3] = shadow_a[i]

        gdi32.SelectObject(mdcm, oldm)
        gdi32.DeleteDC(mdcm)
        gdi32.DeleteObject(mbmp)
        gdi32.DeleteDC(hdc)
        return W, H, buf, words, sh


# ---------------------------------------------------------------- 主应用
class WebCard:
    """Chromium 卡片窗口的桥：Python 起 HTTP 服务收事件，反手 POST 指令给 Electron。"""

    def __init__(self, root, on_event=None):
        self.root = os.path.join(root, "card_ui")
        self.exe = os.path.join(self.root, "runtime", "electron.exe")
        self.proc = None
        self.port = 0
        self.api = 0
        self.ready_evt = threading.Event()
        self.on_event = on_event
        self._srv = None

    @staticmethod
    def _free_port():
        s = socket.socket()
        s.bind(("127.0.0.1", 0))
        port = s.getsockname()[1]
        s.close()
        return port

    def start(self):
        threading.Thread(target=self._boot, daemon=True).start()

    def _boot(self):
        try:
            import http.server

            self.api = self._free_port()
            self.port = self._free_port()
            outer = self

            class Handler(http.server.BaseHTTPRequestHandler):
                def do_POST(self):
                    try:
                        n = int(self.headers.get("Content-Length") or 0)
                        body = self.rfile.read(n)
                    except Exception:
                        body = b""
                    try:
                        self.send_response(200)
                        self.end_headers()
                        self.wfile.write(b"ok")
                    except Exception:
                        pass
                    try:
                        ev = json.loads(body.decode("utf-8"))
                    except Exception:
                        return
                    if ev.get("ev") == "ready":
                        outer.ready_evt.set()
                    if outer.on_event:
                        try:
                            outer.on_event(ev)
                        except Exception:
                            pass

                def log_message(self, *a):
                    pass

            httpd = http.server.ThreadingHTTPServer(("127.0.0.1", self.api), Handler)
            self._srv = httpd
            threading.Thread(target=httpd.serve_forever, daemon=True).start()
            si = None
            flags = 0
            if os.name == "nt":
                si = subprocess.STARTUPINFO()
                si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                flags = 0x08000000  # CREATE_NO_WINDOW
            self.proc = subprocess.Popen(
                [self.exe, "--port=%d" % self.port, "--api=%d" % self.api],
                cwd=self.root, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL, startupinfo=si, creationflags=flags)
            self.ready_evt.wait(10.0)
            log("web card ready=%s port=%d" % (self.ready_evt.is_set(), self.port))
        except Exception as e:
            log("web card boot fail %r" % e)

    def alive(self):
        try:
            return bool(self.proc and self.proc.poll() is None
                        and self.ready_evt.is_set() and self.port)
        except Exception:
            return False

    def _post(self, obj):
        if not self.port:
            return False
        try:
            data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
            req = urllib.request.Request(
                "http://127.0.0.1:%d/" % self.port, data=data,
                headers={"Content-Type": "application/json"}, method="POST")
            urllib.request.urlopen(req, timeout=2.0).read()
            return True
        except Exception as e:
            log("web post fail %r" % e)
            return False

    def show(self, data, bounds, timeout_ms):
        self._post({"cmd": "show", "data": data, "bounds": bounds,
                    "timeout_ms": int(timeout_ms or 0)})

    def wheel(self, delta, wx, wy):
        """把真实滚轮转给 Chromium，非前台窗口 Windows 不会主动派发滚轮。"""
        self._post({"cmd": "wheel",
                    "data": {"dy": delta / 120.0 * 64.0, "x": wx, "y": wy}})

    def hide(self):
        self._post({"cmd": "hide"})

    def quit(self):
        self._post({"cmd": "quit"})


class App(object):
    def __init__(self):
        self.cfg = load_cfg()
        self.translator = Translator(self.cfg)
        self.hinst = kernel32.GetModuleHandleW(None)
        self.pid = kernel32.GetCurrentProcessId()
        self.hwnd_main = None
        self.taskbar_created = 0
        self.hwnd_overlay = None
        self.tray = None
        self.hicon = None
        self._wndproc_ref = WNDPROC(self._wndproc)
        self._overlay_proc_ref = WNDPROC(self._overlay_proc)
        self._settings_proc_ref = WNDPROC(self._settings_proc)
        self.hwnd_set = None
        self.ui_font = None
        self.ctl = {}
        self.settings_scale = 1.0
        # 单词卡片
        self.card_words = []
        self.card_rect = None
        self.card_item = None
        self.card_pos = None
        self.hover_word = None
        self.hwnd_card = None
        self.web = None
        self.web_rect = None
        self.web_bounds = None
        self.card_ctl = {}
        self.card_data = None
        self.card_word = ""
        self.card_sub = ""
        self.card_plain = ""
        self.card_shown_at = 0.0
        self.card_size = (0, 0)
        self._richedit_loaded = False
        self.card_font = None
        self.card_title_font = None
        self.card_sub_font = None
        self.card_scale = 1.0
        self._card_proc_ref = WNDPROC(self._card_proc)
        self.dict_cache = {}
        self._hook_ref = HOOKPROC(self._mouse_proc)
        self.hook = None
        self.renderer = None
        self.drag = None
        self.last_click = (0.0, 0, 0)
        self.last_result = ""
        self.pending = None
        self.cache = {}
        self.lock = threading.Lock()
        self.work_lock = threading.Lock()
        self.clip_lock = threading.Lock()
        self.uia_reader = UiaTextReader()  # UI Automation 取词线程（不碰剪贴板）
        self.capture_method = ""
        self._cap_miss_log = 0.0
        self.drag_seq = 0
        self.drag = None
        self.live_evt = None
        self.shown_seq = 0
        self.final_done_seq = 0
        self.live_shown_seq = 0
        self.live_capture = None  # 最近一次实时取词结果，松手时可直接复用，少取一次词
        self.shown_at = 0.0
        self.hide_timer = 1

    # -------------------------------------------------- 窗口
    def _register(self, cls_name, proc, bg=0):
        wc = WNDCLASSW()
        wc.style = 0
        wc.lpfnWndProc = proc
        wc.cbClsExtra = 0
        wc.cbWndExtra = 0
        wc.hInstance = self.hinst
        wc.hIcon = None
        wc.hCursor = user32.LoadCursorW(None, wt.LPCWSTR(32512))
        wc.hbrBackground = wt.HBRUSH(bg)
        wc.lpszMenuName = None
        wc.lpszClassName = cls_name
        user32.RegisterClassW(ctypes.byref(wc))

    def create_windows(self):
        # 主窗口必须是"真实的隐藏顶层窗口"，不能用 HWND_MESSAGE：
        # message-only 窗口不能成为前台窗口，托盘右键菜单会刚弹出就消失。
        self._register(MAIN_CLASS, self._wndproc_ref)
        self.hwnd_main = user32.CreateWindowExW(
            WS_EX_TOOLWINDOW, MAIN_CLASS, APP_TITLE, WS_POPUP,
            0, 0, 0, 0, None, None, self.hinst, None)
        if not self.hwnd_main:
            raise RuntimeError("create main window failed")

        self._register("MTWndOverlay", self._overlay_proc_ref)
        self._register("MTSettings", self._settings_proc_ref, bg=16)  # COLOR_BTNFACE+1
        self._register("MTWordCard", self._card_proc_ref, bg=16)
        self.hwnd_overlay = user32.CreateWindowExW(
            WS_EX_LAYERED | WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE,
            "MTWndOverlay", "", WS_POPUP, -3000, -3000, 10, 10, None, None, self.hinst, None)
        if not self.hwnd_overlay:
            raise RuntimeError("create overlay failed")

    def _wndproc(self, hwnd, msg, wp, lp):
        try:
            if self.taskbar_created and msg == self.taskbar_created:
                # 资源管理器重启后托盘图标会丢，需要重新添加
                log("taskbar created, re-add tray")
                self.add_tray()
                return 0
            if msg == WM_TRAY:
                # 注意：托盘回调里鼠标消息在 lParam，wParam 是图标 ID
                event = lp & 0xFFFF
                if event == WM_RBUTTONUP or event == WM_CONTEXTMENU:
                    self.show_menu()
                    return 0
                if event == WM_LBUTTONUP or event == WM_LBUTTONDBLCLK:
                    self.open_settings()
                    return 0
            elif msg == WM_SHOW_SETTINGS:
                self.open_settings()
                return 0
            elif msg == WM_WORD_READY:
                self._fill_word_card()
                return 0
            elif msg == WM_HOTKEY:
                if wp == 1:
                    self.toggle_enabled()
                elif wp == 2:
                    if self.last_result:
                        set_clip_text(self.last_result)
                    self.notify("已复制译文" if self.last_result else "暂无译文")
                return 0
            elif msg == WM_SHOW_RESULT:
                self.show_pending()
                return 0
            elif msg == WM_DEMO_CARD:
                self.open_word_card(getattr(self, "demo_word", "") or "")
                return 0
            elif msg == WM_DESTROY:
                user32.PostQuitMessage(0)
                return 0
        except Exception as e:
            log("wndproc err %r" % e)
        return user32.DefWindowProcW(hwnd, msg, wp, lp)

    def _hit_word(self, px, py):
        for x, y, w, h, word in self.card_words:
            if x <= px <= x + w and y <= py <= y + h:
                return word
        return None

    def _overlay_proc(self, hwnd, msg, wp, lp):
        try:
            if msg == WM_TIMER and wp == self.hide_timer:
                if self.drag:
                    user32.SetTimer(self.hwnd_overlay, self.hide_timer,
                                    int(self.cfg.get("auto_hide_ms", 4000)), None)
                    return 0
                # 鼠标还停在卡片上（在看词/准备点），就别把卡片收走；
                # 但最多续 30 秒，避免卡片赖在屏幕上
                pt = POINT()
                user32.GetCursorPos(ctypes.byref(pt))
                if (self.card_rect and self.on_card_point(pt.x, pt.y)
                        and time.time() - self.shown_at < 30):
                    user32.SetTimer(self.hwnd_overlay, self.hide_timer,
                                    int(self.cfg.get("auto_hide_ms", 4000)), None)
                    return 0
                self.hide_overlay()
                return 0
            if msg == WM_LBUTTONDOWN:
                px = ctypes.c_short(lp & 0xFFFF).value
                py = ctypes.c_short((lp >> 16) & 0xFFFF).value
                word = self._hit_word(px, py)
                log("card click %d,%d -> %s" % (px, py, word or "-"))
                self.hide_overlay()
                if word:
                    self.open_word_card(word)
                return 0
            if msg == WM_MOUSEMOVE:
                px = ctypes.c_short(lp & 0xFFFF).value
                py = ctypes.c_short((lp >> 16) & 0xFFFF).value
                word = self._hit_word(px, py)
                cur = IDC_HAND if word else IDC_ARROW
                user32.SetCursor(user32.LoadCursorW(None, wt.LPCWSTR(cur)))
                # 悬停到另一个词时重画一次，给该词加底色
                if word != self.hover_word:
                    self.hover_word = word
                    if self.card_item:
                        self._paint(self.card_item, hover=word, reposition=False)
                return 0
        except Exception as e:
            log("overlay err %r" % e)
        return user32.DefWindowProcW(hwnd, msg, wp, lp)

    # -------------------------------------------------- 托盘
    def add_tray(self):
        self.hicon = self.make_icon() or user32.LoadIconW(None, wt.LPCWSTR(32512))
        nid = NOTIFYICONDATAW()
        nid.cbSize = ctypes.sizeof(NOTIFYICONDATAW)
        nid.hWnd = self.hwnd_main
        nid.uID = 1
        nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP
        nid.uCallbackMessage = WM_TRAY
        nid.hIcon = self.hicon
        nid.szTip = "%s  v%s（Ctrl+Alt+T 暂停/恢复）" % (APP_TITLE, VERSION)
        self.tray = nid
        ok = shell32.Shell_NotifyIconW(NIM_ADD, ctypes.byref(nid))
        if not ok:
            # 图标已存在（比如重复添加）时先删再重加，避免拿不到图标
            shell32.Shell_NotifyIconW(NIM_DELETE, ctypes.byref(nid))
            ok = shell32.Shell_NotifyIconW(NIM_ADD, ctypes.byref(nid))
        log("tray add ok=%s" % bool(ok))

    def remove_tray(self):
        if self.tray:
            try:
                shell32.Shell_NotifyIconW(NIM_DELETE, ctypes.byref(self.tray))
            except Exception:
                pass

    def notify(self, text, title=None):
        nid = NOTIFYICONDATAW()
        nid.cbSize = ctypes.sizeof(NOTIFYICONDATAW)
        nid.hWnd = self.hwnd_main
        nid.uID = 1
        nid.uFlags = 0x10  # NIF_INFO
        nid.szInfo = text[:250]
        nid.szInfoTitle = (title or APP_TITLE)[:62]
        nid.dwInfoFlags = 0x1
        shell32.Shell_NotifyIconW(NIM_MODIFY, ctypes.byref(nid))

    def make_icon(self):
        try:
            sz = 32
            hdc = user32.GetDC(None)
            bmp, bits = _dib(hdc, sz, sz)
            mdc = gdi32.CreateCompatibleDC(hdc)
            old = gdi32.SelectObject(mdc, bmp)
            f = make_font(19, 600)
            oldf = gdi32.SelectObject(mdc, f)
            gdi32.SetBkMode(mdc, TRANSPARENT_BK)
            gdi32.SetTextColor(mdc, 0x00FFFFFF)
            r = RECT(0, 0, sz, sz)
            user32.DrawTextW(mdc, "译", -1, ctypes.byref(r),
                             0x00000001 | 0x00000004 | 0x00000020 | DT_NOPREFIX)
            gdi32.SelectObject(mdc, oldf)
            gdi32.DeleteObject(f)
            gdi32.SelectObject(mdc, old)
            gdi32.DeleteDC(mdc)
            user32.ReleaseDC(None, hdc)

            raw = bytearray(ctypes.string_at(bits, sz * sz * 4))
            # 背景：圆角蓝色块
            for y in range(sz):
                for x in range(sz):
                    dx = max(4 - x - 0.5, x + 0.5 - (sz - 4), 0)
                    dy = max(4 - y - 0.5, y + 0.5 - (sz - 4), 0)
                    a = min(255, max(0, int((4 - (dx * dx + dy * dy) ** 0.5) * 255)))
                    i = (y * sz + x) * 4
                    m = raw[i]
                    br = int(ACCENT_COLOR[0] * (1 - m / 255.0))
                    bg = int(ACCENT_COLOR[1] * (1 - m / 255.0))
                    bb = int(ACCENT_COLOR[2] * (1 - m / 255.0))
                    raw[i] = int(bb * a / 255)
                    raw[i + 1] = int(bg * a / 255)
                    raw[i + 2] = int(br * a / 255)
                    raw[i + 3] = a
            ctypes.memmove(bits, bytes(raw), sz * sz * 4)
            mask = gdi32.CreateBitmap(sz, sz, 1, 1, None)
            ii = ICONINFO()
            ii.fIcon = 1
            ii.hbmMask = mask
            ii.hbmColor = bmp
            hicon = user32.CreateIconIndirect(ctypes.byref(ii))
            gdi32.DeleteObject(mask)
            gdi32.DeleteObject(bmp)
            return hicon
        except Exception as e:
            log("icon fail %r" % e)
            return None

    def _force_foreground(self, hwnd):
        """把窗口临时顶到前台，否则 TrackPopupMenu 会被立刻关掉。"""
        try:
            if user32.GetForegroundWindow() == hwnd:
                return
            cur = kernel32.GetCurrentThreadId()
            fg = user32.GetForegroundWindow()
            fg_tid = user32.GetWindowThreadProcessId(fg, None) if fg else 0
            attached = False
            if fg_tid and fg_tid != cur:
                attached = bool(user32.AttachThreadInput(cur, fg_tid, True))
            user32.BringWindowToTop(hwnd)
            user32.SetForegroundWindow(hwnd)
            if attached:
                user32.AttachThreadInput(cur, fg_tid, False)
        except Exception as e:
            log("foreground fail %r" % e)

    def show_menu(self):
        cfg = self.cfg
        menu = user32.CreatePopupMenu()
        flags = MF_STRING | (MF_CHECKED if cfg.get("enabled") else 0)
        user32.AppendMenuW(menu, MF_STRING, 5, "设置…")
        user32.AppendMenuW(menu, MF_SEPARATOR, 0, None)
        user32.AppendMenuW(menu, flags, 1, "启用划词翻译\tCtrl+Alt+T")
        user32.AppendMenuW(menu, MF_STRING, 2, "复制上次译文\tCtrl+Alt+C")
        user32.AppendMenuW(menu, MF_STRING | (MF_CHECKED if cfg.get("show_original") else 0),
                           3, "同时显示原文")
        sub = user32.CreatePopupMenu()
        dirs = [("auto", "自动识别"), ("zh2en", "中文 → 英文"), ("en2zh", "英文 → 中文")]
        for i, (key, label) in enumerate(dirs):
            user32.AppendMenuW(sub, MF_STRING | (MF_CHECKED if cfg.get("direction") == key else 0),
                               10 + i, label)
        user32.AppendMenuW(menu, MF_POPUP | MF_STRING, sub, "翻译方向")
        user32.AppendMenuW(menu, MF_STRING | (MF_CHECKED if is_autostart() else 0),
                           4, "开机自动启动")
        user32.AppendMenuW(menu, MF_SEPARATOR, 0, None)
        user32.AppendMenuW(menu, MF_STRING, 6, "创建桌面快捷方式")
        user32.AppendMenuW(menu, MF_STRING, 20, "打开配置文件夹")
        user32.AppendMenuW(menu, MF_SEPARATOR, 0, None)
        user32.AppendMenuW(menu, MF_STRING, 99, "退出 " + APP_TITLE)

        pt = POINT()
        user32.GetCursorPos(ctypes.byref(pt))
        self._force_foreground(self.hwnd_main)
        cmd = user32.TrackPopupMenu(menu, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_BOTTOMALIGN,
                                    pt.x, pt.y, 0, self.hwnd_main, None)
        user32.PostMessageW(self.hwnd_main, 0, 0, 0)
        user32.DestroyMenu(menu)
        log("menu cmd=%d" % cmd)

        if cmd == 1:
            self.toggle_enabled()
        elif cmd == 5:
            self.open_settings()
        elif cmd == 6:
            self._create_desktop_shortcut(False)
        elif cmd == 2:
            if self.last_result:
                set_clip_text(self.last_result)
                self.notify("已复制译文")
        elif cmd == 3:
            cfg["show_original"] = not cfg.get("show_original")
            save_cfg(cfg)
        elif cmd == 4:
            turn_on = not is_autostart()
            if set_autostart(turn_on):
                self.notify("已设置开机自动启动" if turn_on else "已取消开机自动启动")
            else:
                self.notify("设置失败，请检查系统权限")
        elif 10 <= cmd <= 12:
            cfg["direction"] = ["auto", "zh2en", "en2zh"][cmd - 10]
            save_cfg(cfg)
        elif cmd == 20:
            os.startfile(data_dir())
        elif cmd == 99:
            self.quit()

    def toggle_enabled(self):
        self.cfg["enabled"] = not self.cfg.get("enabled", True)
        save_cfg(self.cfg)
        if not self.cfg["enabled"]:
            self.hide_overlay()
        self.notify("划词翻译已%s" % ("开启" if self.cfg["enabled"] else "暂停"))

    # -------------------------------------------------- 鼠标钩子
    def install_hook(self):
        self.hook = user32.SetWindowsHookExW(WH_MOUSE_LL, self._hook_ref, None, 0)
        if not self.hook:
            raise RuntimeError("SetWindowsHookEx failed: %d" % ctypes.get_last_error())
        log("hook installed")

    def _start_web_card(self):
        try:
            if not self.cfg.get("web_card", True):
                log("web card disabled by config")
                return
            exe = os.path.join(app_dir(), "card_ui", "runtime", "electron.exe")
            if not os.path.exists(exe):
                log("web card: electron missing -> native card")
                return
            self.web = WebCard(app_dir(), on_event=self._on_web_event)
            self.web.start()
        except Exception as e:
            log("start web card fail %r" % e)

    def _on_web_event(self, ev):
        try:
            kind = ev.get("ev")
            if kind == "copy":
                txt = ev.get("text") or ""
                if txt and set_clip_text(txt):
                    self.notify("单词卡片内容已复制")
                elif txt:
                    self.notify("复制失败")
            elif kind in ("close", "auto_hide"):
                self.web_rect = None
            elif kind == "pick":
                w = (ev.get("word") or "").strip()
                if w:
                    threading.Thread(target=self.open_word_card, args=(w,),
                                     daemon=True).start()
            elif kind == "error":
                log("web card err %s" % (ev.get("msg") or "")[:300])
            elif kind == "log":
                log("js: %s" % (ev.get("msg") or "")[:300])
        except Exception as e:
            log("web ev fail %r" % e)

    def _web_alive(self):
        return bool(self.web and self.web.alive())

    def _web_hit(self, x, y):
        r = self.web_rect
        if not r:
            return False
        return r[0] <= x < r[2] and r[1] <= y < r[3]

    def _find_electron_hwnd(self, pid):
        """找到 Electron 那个真正承载页面的顶层窗口。"""
        try:
            found = []
            buf = ctypes.create_unicode_buffer(256)

            @ctypes.WINFUNCTYPE(ctypes.c_bool, wt.HWND, wt.LPARAM)
            def _cb(hwnd, lp):
                owner = wt.DWORD()
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(owner))
                if owner.value != pid:
                    return True
                user32.GetClassNameW(hwnd, buf, 256)
                if "Chrome_WidgetWin" not in buf.value:
                    return True
                r = RECT()
                user32.GetWindowRect(hwnd, ctypes.byref(r))
                if r.right - r.left > 200 and r.bottom - r.top > 100:
                    found.append(hwnd)
                    return False
                return True

            user32.EnumWindows(_cb, 0)
            return found[0] if found else None
        except Exception as e:
            log("find electron hwnd fail %r" % e)
            return None

    def _web_native_show(self, px, py, w, h):
        """Chromium 的 showInactive 在部分 Windows 上无效，这里直接 ShowWindow。"""
        try:
            if not (self.web and self.web.proc):
                return False
            pid = self.web.proc.pid
            hwnd = None
            for _ in range(8):
                hwnd = self._find_electron_hwnd(pid)
                if hwnd:
                    r = RECT()
                    user32.GetWindowRect(hwnd, ctypes.byref(r))
                    if abs((r.right - r.left) - w) <= 8 and abs((r.bottom - r.top) - h) <= 8:
                        break
                time.sleep(0.02)
            if not hwnd:
                return False
            user32.ShowWindow(hwnd, 4)  # SW_SHOWNOACTIVATE
            # 不带 SWP_NOZORDER：必须真正压到最上层，否则会被普通窗口挡住
            user32.SetWindowPos(hwnd, wt.HWND(-1), int(px), int(py), int(w), int(h),
                                0x0010 | 0x0040)
            return True
        except Exception as e:
            log("web native show fail %r" % e)
            return False

    def _web_scale(self):
        """系统缩放比：宿主进程是 DPI 不感知的，光标坐标是虚拟像素，Chromium 用 DIP。"""
        try:
            dpi = user32.GetDpiForSystem()
            if dpi:
                return dpi / 96.0
        except Exception:
            pass
        try:
            hdc = user32.GetDC(0)
            dpi = ctypes.windll.gdi32.GetDeviceCaps(hdc, 88)  # LOGPIXELSX
            user32.ReleaseDC(0, hdc)
            if dpi:
                return dpi / 96.0
        except Exception:
            pass
        return 1.0

    def _web_show(self, segs, plain, height):
        """把分段内容交给 Chromium 渲染；返回是否成功接管。"""
        if not self._web_alive():
            return False
        try:
            q = self._web_scale()
            lw = 470
            lh = max(228, min(620, int(height or 420)))
            pt = POINT()
            user32.GetCursorPos(ctypes.byref(pt))
            wa = self.work_area(pt.x, pt.y)
            pad = 14
            # 虚拟像素 -> DIP，全部在 DIP 空间里排版，Chromium 自己再乘缩放
            cx, cy = pt.x / q, pt.y / q
            L, T = wa["left"] / q, wa["top"] / q
            R, B = wa["right"] / q, wa["bottom"] / q
            # 任务栏兜底：SPI_GETWORKAREA 给的是真正可用区，避免卡片压到任务栏
            try:
                wr = RECT()
                if user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(wr), 0):
                    B = min(B, wr.bottom / q)
                    R = min(R, wr.right / q)
            except Exception:
                pass
            px = min(cx + 14, R - (lw + pad * 2) - 8)
            px = max(L + 8, px)
            py = min(cy + 16, B - (lh + pad * 2) - 8)
            py = max(T + 8, py)
            self.web_rect = (int(px * q), int(py * q),
                             int((px + lw) * q), int((py + lh) * q))
            payload = {
                "word": self.card_word or "",
                "sub": self.card_sub or "",
                "segs": [list(x) for x in segs],
                "plain": plain or "",
            }
            bounds = {"x": px, "y": py, "w": lw, "h": lh}
            self.web_bounds = (px, py)
            self.web.show(payload, bounds, self._card_timeout_ms())
            self._web_native_show((px - pad) * q, (py - pad) * q,
                                  (lw + pad * 2) * q, (lh + pad * 2) * q)
            return True
        except Exception as e:
            log("web show fail %r" % e)
            return False

    def _open_word_card_web(self, word):
        word = (word or "").strip()
        self.card_word = word
        self.card_sub = ""
        self.card_data = None
        self.card_plain = ""
        log("word card(web): %s" % word)
        segs = [("正在查询…\n", 11, CARD_DIM, False, 0, 0)]
        self._set_card_rich(segs)
        self._web_show(segs, "", 300)
        cached = self.dict_cache.get(word.lower())
        if cached:
            self.card_data = cached
            self._fill_word_card()
            return
        threading.Thread(target=self._card_load, args=(word,), daemon=True).start()

    def _mouse_proc(self, nCode, wp, lp):
        try:
            if nCode == HC_ACTION:
                info = ctypes.cast(lp, ctypes.POINTER(MSLLHOOKSTRUCT)).contents
                x, y = info.pt.x, info.pt.y
                if wp == WM_LBUTTONDOWN:
                    # 点在译文卡片上：交给卡片窗口自己处理（点词/关闭），
                    # 钩子先于窗口消息触发，这里若隐藏卡片点击就永远到不了
                    if self.on_card_point(x, y):
                        return user32.CallNextHookEx(self.hook, nCode, wp, lp)
                    if self._web_hit(x, y):
                        return user32.CallNextHookEx(self.hook, nCode, wp, lp)
                    if self.web_rect:
                        self.web.hide()
                        self.web_rect = None
                    self.drag_seq += 1
                    self.drag = {"x": x, "y": y, "t": time.time(), "seq": self.drag_seq,
                                 "cx": x, "cy": y, "live": False}
                    self.hide_overlay()
                elif wp == WM_LBUTTONDBLCLK:
                    # 双击选词：Windows 会把第二次按下报成 DBLCLK
                    if self.on_card_point(x, y) or self._web_hit(x, y):
                        return user32.CallNextHookEx(self.hook, nCode, wp, lp)
                    self.drag_seq += 1
                    self.drag = {"x": x, "y": y, "t": time.time(), "seq": self.drag_seq,
                                 "cx": x, "cy": y, "live": False}
                    self.last_click = (0.0, 0, 0)
                    if self.cfg.get("enabled") and self.cfg.get("trigger_double_click", True):
                        self._start_work(x, y, delay=0.13, seq=self.drag_seq)
                elif wp == WM_MOUSEWHEEL:
                    if self.web_rect and self._web_hit(x, y):
                        d = (int(info.mouseData) >> 16) & 0xFFFF
                        if d > 32767:
                            d -= 65536
                        q = self._web_scale()
                        bx, by = self.web_bounds or (0, 0)
                        self.web.wheel(d, x / q - bx + 14, y / q - by + 14)
                        return 1
                elif wp == WM_MOUSEMOVE:
                    d = self.drag
                    if d:
                        d["cx"], d["cy"] = x, y
                        if not d.get("live"):
                            if max(abs(x - d["x"]), abs(y - d["y"])) >= max(8, self.cfg.get("min_drag_px", 6)):
                                d["live"] = True
                                d["mt"] = time.time()
                                if self.cfg.get("enabled") and self.cfg.get("live_translate", True):
                                    self._start_live(d["seq"])
                elif wp == WM_LBUTTONUP:
                    self._on_mouse_up(x, y)
        except Exception as e:
            log("mouse proc err %r" % e)
        return user32.CallNextHookEx(self.hook, nCode, wp, lp)

    def _on_mouse_up(self, x, y):
        d = self.drag
        self.drag = None
        self._stop_live()
        if not self.cfg.get("enabled"):
            return
        if not d:
            return
        seq = d.get("seq", 0)
        dist = max(abs(x - d["x"]), abs(y - d["y"]))
        dur = time.time() - d["t"]
        threshold = self.cfg.get("min_drag_px", 6)
        if dist >= threshold and dur >= 0.08:
            # 划词是在卡片之外开始的，松手时实时预览卡片可能已经移到光标附近，
            # 不能因为落点压在自己的卡片上就吞掉最终翻译
            self._start_work(x, y, delay=0.06, seq=seq, from_drag=True)
            return
        # 双击选词（无拖动）
        if self.cfg.get("trigger_double_click", True):
            lt, lx, ly = self.last_click
            now = time.time()
            if now - lt < 0.45 and abs(x - lx) <= 4 and abs(y - ly) <= 4:
                self._start_work(x, y, delay=0.12, seq=seq, from_drag=True)
                self.last_click = (0.0, 0, 0)
                return
            self.last_click = (now, x, y)

    def _start_work(self, x, y, delay=0.06, seq=0, from_drag=False):
        if not from_drag:
            if self._web_hit(x, y):
                return
            # 在我们自己的窗口上操作，忽略
            try:
                h = user32.WindowFromPoint(POINT(x, y))
                if h:
                    pid = wt.DWORD()
                    user32.GetWindowThreadProcessId(h, ctypes.byref(pid))
                    if pid.value == self.pid:
                        return
            except Exception:
                pass
        threading.Thread(target=self._worker, args=(x, y, delay, seq), daemon=True).start()

    # -------------------------------------------------- 工作线程
    def _post_item(self, x, y, src, dst, direction, engine, loading=False, partial=False, seq=0, notice=False):
        with self.lock:
            self.pending = {"x": x, "y": y, "src": src, "dst": dst,
                            "direction": direction, "engine": engine,
                            "loading": loading, "partial": partial, "seq": seq,
                            "notice": notice}
        user32.PostMessageW(self.hwnd_main, WM_SHOW_RESULT, 0, 0)

    def _max_chars(self):
        try:
            v = int(self.cfg.get("max_chars", 300) or 300)
        except Exception:
            v = 300
        return max(50, min(5000, v))

    def _short_max(self):
        try:
            v = int(self.cfg.get("short_max", 24) or 24)
        except Exception:
            v = 24
        return max(4, min(300, v))

    def _log_capture_miss(self, status):
        now = time.time()
        if now - getattr(self, "_cap_miss_log", 0.0) < 8.0:
            return
        self._cap_miss_log = now
        log("capture miss: uia=%s fg=%s clipboard_fallback=%s" % (
            status, self._foreground_class(), bool(self.cfg.get("clipboard_fallback"))))

    def _native_edit_selection(self, max_len=MAX_SELECTION_SCAN + 1):
        """经典 Win32 Edit 控件兜底：EM_GETSEL + WM_GETTEXT，不碰剪贴板。"""
        try:
            hfg = user32.GetForegroundWindow()
            if not hfg:
                return None
            tid = user32.GetWindowThreadProcessId(hfg, None)
            if not tid:
                return None
            gti = GUITHREADINFO()
            gti.cbSize = ctypes.sizeof(GUITHREADINFO)
            if not user32.GetGUIThreadInfo(tid, ctypes.byref(gti)):
                return None
            target = gti.hwndFocus
            if not target:
                return None
            buf = ctypes.create_unicode_buffer(128)
            user32.GetClassNameW(target, buf, 128)
            cls = buf.value
            lcls = cls.lower()
            if not (cls in ("Edit", "TEdit") or lcls.startswith("windowsforms10.edit")):
                return None
            start = wt.DWORD(0)
            end = wt.DWORD(0)
            res = ctypes.c_size_t(0)
            if not user32.SendMessageTimeoutW(
                    target, EM_GETSEL, ctypes.addressof(start), ctypes.addressof(end),
                    SMTO_ABORTIFHUNG, 80, ctypes.byref(res)):
                return None
            s, e = int(start.value), int(end.value)
            if e <= s:
                return None
            if e - s > max_len:
                # 只返回一个"超长"信号，让上层直接弹过长提示，不搬整段大文本
                return "x" * (max_len + 1)
            if e > 400000:
                return None  # 超大文档不在原生兜底里搬全文，避免读几 MB 文本
            textbuf = ctypes.create_unicode_buffer(e + 2)
            if not user32.SendMessageTimeoutW(
                    target, WM_GETTEXT, e + 1, ctypes.addressof(textbuf),
                    SMTO_ABORTIFHUNG, 120, ctypes.byref(res)):
                return None
            full = textbuf.value
            if len(full) < e:
                return None
            seg = full[s:e]
            return seg if seg.strip() else None
        except Exception as e:
            log("native edit capture err %r" % e)
            return None

    def _clipboard_selection(self, wait=0.9, live=False):
        """旧版剪贴板取词，仅作为可选兜底（设置里开启 clipboard_fallback 后才会用到）。"""
        with self.clip_lock:
            prev = get_clip_text()
            got = None
            try:
                hfg = user32.GetForegroundWindow()
                tid = user32.GetWindowThreadProcessId(hfg, None) if hfg else 0
                target = 0
                if tid:
                    gti = GUITHREADINFO()
                    gti.cbSize = ctypes.sizeof(GUITHREADINFO)
                    if user32.GetGUIThreadInfo(tid, ctypes.byref(gti)):
                        target = gti.hwndFocus or gti.hwndCapture or gti.hwndActive
                if target:
                    seq0 = user32.GetClipboardSequenceNumber()
                    res = ctypes.c_size_t(0)
                    user32.SendMessageTimeoutW(target, WM_COPY, 0, 0, SMTO_ABORTIFHUNG, 120, ctypes.byref(res))
                    time.sleep(0.025 if live else 0.02)
                    if user32.GetClipboardSequenceNumber() != seq0:
                        cur = get_clip_text()
                        if cur and cur.strip():
                            got = cur
            except Exception as e:
                log("wm_copy fallback err %r" % e)
            if got is None:
                seq0 = user32.GetClipboardSequenceNumber()
                send_copy()
                deadline = time.time() + (0.22 if live else wait)
                while time.time() < deadline:
                    time.sleep(0.035)
                    if user32.GetClipboardSequenceNumber() == seq0:
                        continue  # 剪贴板还没更新，不反复读大字符串
                    cur = get_clip_text()
                    if cur:
                        got = cur
                        break
            if prev is not None and got is not None and prev != got:
                set_clip_text(prev)
            return got

    def _capture_selection(self, wait=0.9, live=False):
        """读取当前选区文本，默认完全不碰剪贴板：
        1) UI Automation TextPattern（Edge/Chrome、Word、WinForms/RichEdit、Electron 等）；
        2) 经典 Win32 Edit 控件 EM_GETSEL + WM_GETTEXT；
        3) 可选剪贴板兜底（默认关闭，仅旧软件不支持上面两种且用户在设置里开启时使用）。"""
        timeout = 0.055 if live else min(0.65, max(0.3, wait * 0.7))
        st, got = self.uia_reader.request(timeout)
        if st == "ok" and got:
            self.capture_method = "uia"
            return got
        if st != "ok":
            nv = self._native_edit_selection()
            if nv:
                self.capture_method = "edit"
                return nv
            if (st in ("unsupported", "error")
                    and self.cfg.get("clipboard_fallback")
                    and self._foreground_class() not in ("ConsoleWindowClass", "CASCADIA_HOSTING_WINDOW_CLASS")):
                self.capture_method = "clip"
                return self._clipboard_selection(wait, live=live)
            if not live:
                self._log_capture_miss(st)
        return None

    def _clean_text(self, got):
        if not got:
            return ""
        # 去掉零宽字符（网页/聊天复制常带）和 Markdown 加粗星号、反引号，避免卡片里冒出 * 或 `
        text = re.sub(r"[\u200b-\u200f\u2060\ufeff]", "", got.replace("\r", "\n"))
        text = text.replace("*", "").replace("＊", "").replace("`", "")
        text = re.sub(r"[ \t\u00a0]+", " ", text).strip()
        text = re.sub(r"\n{3,}", "\n\n", text)
        if not text:
            return ""
        if not re.search(r"[A-Za-z\u4e00-\u9fff]", text):
            return ""
        return text

    def _too_long_notice(self, x, y, count, limit, seq=0):
        log("skip: selection too long %d chars > %d" % (count, limit))
        msg = "选中内容过长（共 %d 字），已取消翻译" % count
        self._post_item(x, y, "", msg, "zh2en", "提示", seq=seq, notice=True)

    def _worker(self, x, y, delay, seq=0):
        if seq:
            self._stop_live()
        if not self.work_lock.acquire(timeout=4.0):
            return
        try:
            time.sleep(delay)
            got = None
            # 拖动选词时实时流程已经取到最终选区，直接复用，不再重复取词
            if seq:
                lc = self.live_capture
                if (lc and lc.get("seq") == seq
                        and time.time() - lc.get("t", 0.0) <= 0.8
                        and abs(x - lc["pos"][0]) <= 2 and abs(y - lc["pos"][1]) <= 2):
                    got = lc.get("text") or None
                    if got:
                        log("reuse live capture (%d chars)" % len(got))
            if not got:
                got = self._capture_selection(0.9)
            if not got:
                return
            # 选区过长（比如不小心全选）：不做翻译，只弹一条提示，避免把界面拖卡
            limit = self._max_chars()
            raw_len = len(got.strip())
            if raw_len > MAX_SELECTION_SCAN:
                self._too_long_notice(x, y, raw_len, limit, seq)
                return
            text = self._clean_text(got)
            if not text:
                return
            if len(text) > limit:
                self._too_long_notice(x, y, len(text), limit, seq)
                return
            direction = detect_dir(text, self.cfg.get("direction", "auto"))
            plain = re.sub(r"\s*\n\s*", " ", text)

            cache_key = (plain, direction)
            cached = self.cache.get(cache_key)
            if cached:
                self.last_result = cached[0]
                self._post_item(x, y, text, cached[0], direction, cached[1], seq=seq)
                return

            # 实时预览已经把这张卡显示出来了，就别再切回"翻译中…"
            if not (seq and self.live_shown_seq == seq):
                self._post_item(x, y, text, "翻译中…", direction, "", loading=True, seq=seq)

            def on_partial(partial):
                if partial and self.cfg.get("enabled"):
                    self._post_item(x, y, text, partial, direction, "", loading=True, partial=True, seq=seq)

            t0 = time.time()
            try:
                out, engine = self.translator.run(plain, direction, on_partial=on_partial)
            except Exception as e:
                log("translate fail %r" % e)
                self._post_item(x, y, text, "翻译失败，请稍后重试", direction, "错误", seq=seq)
                return
            log("translate %.0fms %s->%s [%s] %s" % (
                (time.time() - t0) * 1000, "zh" if direction == "zh2en" else "en",
                "en" if direction == "zh2en" else "zh", engine, plain[:40].replace("\n", " ")))
            self.last_result = out
            if len(self.cache) > 200:
                self.cache.clear()
            self.cache[cache_key] = (out, engine)
            self._post_item(x, y, text, out, direction, engine, seq=seq)
        except Exception as e:
            log("worker err %r" % e)
        finally:
            try:
                self.work_lock.release()
            except Exception:
                pass

    # -------------------------------------------------- 边划词边翻译
    def _start_live(self, seq):
        try:
            evt = threading.Event()
            self.live_evt = evt
            threading.Thread(target=self._live_loop, args=(seq, evt), daemon=True).start()
        except Exception as e:
            log("start live fail %r" % e)

    def _stop_live(self):
        evt = self.live_evt
        if evt:
            evt.set()

    def _foreground_class(self):
        try:
            h = user32.GetForegroundWindow()
            buf = ctypes.create_unicode_buffer(64)
            user32.GetClassNameW(h, buf, 64)
            return buf.value
        except Exception:
            return ""

    def _preview_text(self, plain, limit=260):
        """实时预览只翻前面一段，避免边拖边等长文；后面的句子松手后逐句补全（命中缓存）。"""
        if len(plain) <= limit:
            return plain
        head = plain[:limit]
        sents = split_sentences(head)
        if sents and len(sents) > 1:
            out = ""
            for sent in sents:
                if len(out) + len(sent) + 1 <= limit:
                    out = (out + " " + sent).strip() if out else sent
                else:
                    break
            if len(out) >= 20:
                return out
        cut = head.rfind(" ")
        if cut > limit * 0.5:
            head = head[:cut]
        return head.strip()

    def _live_loop(self, seq, evt):
        last_text = None
        last_pos = None
        try:
            while True:
                d = self.drag
                if evt.is_set() or not d or d.get("seq") != seq:
                    break
                if not self.cfg.get("enabled") or not self.cfg.get("live_translate", True):
                    break
                cur_pos = (d.get("cx", d["x"]), d.get("cy", d["y"]))
                # 鼠标没动就不重复取词（UIA 也尽量少调，省得反复打扰目标程序）
                if cur_pos == last_pos:
                    time.sleep(0.04)
                    continue
                if not self.work_lock.acquire(blocking=False):
                    time.sleep(0.03)
                    continue
                try:
                    last_pos = cur_pos
                    got = self._capture_selection(live=True)
                    if evt.is_set() or not self.drag or self.drag.get("seq") != seq:
                        break
                    limit = self._max_chars()
                    if got and len(got) > MAX_SELECTION_SCAN:
                        log("live stop: selection too long (%d raw chars)" % len(got))
                        break
                    text = self._clean_text(got)
                    if text and len(text) > limit:
                        # 选区太长（如全选）：取消实时预览，松手后只给一条提示
                        log("live stop: selection too long (%d chars > %d)" % (len(text), limit))
                        break
                    if not text or text == last_text:
                        time.sleep(0.05)
                        continue
                    last_text = text
                    # 记录这次取到的选区（带鼠标位置和时间），松手时若位置没变就直接复用
                    self.live_capture = {"seq": seq, "text": text, "pos": cur_pos,
                                         "t": time.time()}
                    direction = detect_dir(text, self.cfg.get("direction", "auto"))
                    plain = re.sub(r"\s*\n\s*", " ", text)
                    preview = self._preview_text(plain)
                    if not preview:
                        continue

                    def emit(dst, engine=""):
                        if evt.is_set():
                            return
                        dd = self.drag
                        if dd and dd.get("seq") == seq:
                            ax, ay = dd.get("cx", dd["x"]), dd.get("cy", dd["y"])
                        else:
                            ax, ay = d["x"], d["y"]
                        self._post_item(ax, ay, text, dst, direction, engine,
                                        loading=True, partial=True, seq=seq)

                    cached = self.cache.get((preview, direction))
                    if cached:
                        emit(cached[0], cached[1])
                    else:
                        t0 = time.time()

                        def on_partial(p, _emit=emit, _evt=evt):
                            if p and not _evt.is_set():
                                _emit(p)

                        out, engine = self.translator.run(preview, direction,
                                                          on_partial=on_partial, cancel=evt)
                        if preview == plain:
                            if len(self.cache) > 200:
                                self.cache.clear()
                            self.cache[(preview, direction)] = (out, engine)
                        log("live %.0fms [%s] %s -> %s" % (
                            (time.time() - t0) * 1000, engine,
                            preview[:20].replace("\n", " "), out[:30]))
                        emit(out, engine)
                except TranslateCancelled:
                    break
                except Exception as e:
                    if not evt.is_set():
                        log("live err %r" % e)
                    time.sleep(0.05)
                finally:
                    try:
                        self.work_lock.release()
                    except Exception:
                        pass
                time.sleep(0.04)
        except Exception as e:
            log("live loop err %r" % e)

    # -------------------------------------------------- 悬浮卡片
    def _scale(self):
        if self.renderer is None:
            self.renderer = CardRenderer()
        return self.renderer.dpi / 96.0

    def _build_blocks(self, item):
        fs = self.cfg.get("font_size", 16)
        blocks = []
        if item.get("notice"):
            blocks.append((item["dst"], max(12, fs - 1), 400, TEXT_COLOR, 1.0))
            blocks.append(("未翻译 · 选区上限 %d 字 · 请缩短后再试" % self._max_chars(),
                           max(10, fs - 5), 400, LABEL_COLOR, 0.8))
            return blocks, []
        if self.cfg.get("show_original") and item["src"]:
            blocks.append((item["src"][:220], max(11, fs - 3), 400, DIM_COLOR, 0.92))
        dlabel = "中→英" if item["direction"] == "zh2en" else "英→中"
        if item.get("loading"):
            if item.get("partial") and item.get("dst"):
                # 流式预览：正文用正常样式，底部提示仍在翻译
                blocks.append((item["dst"], fs, 400, TEXT_COLOR, 1.0))
                plabel = "%s · %s　· 翻译中…" % (dlabel, item["engine"] or "本地")
                blocks.append((plabel, max(10, fs - 5), 400, LABEL_COLOR, 0.8))
                return blocks, []
            blocks.append((item["dst"], max(12, fs - 2), 400, DIM_COLOR, 0.9))
            return blocks, []
        blocks.append((item["dst"], fs, 400, TEXT_COLOR, 1.0))
        label = "%s · %s" % (dlabel, item["engine"])
        # 卡片上有英文单词时，提示可以点开查词
        if re.search(r"[A-Za-z]{2,}", item["dst"] or "") or (
                self.cfg.get("show_original") and re.search(r"[A-Za-z]{2,}", item["src"] or "")):
            label += "　· 点单词可查"
        blocks.append((label, max(10, fs - 5), 400, LABEL_COLOR, 0.8))
        hit_blocks = list(range(len(blocks) - 1))
        return blocks, hit_blocks

    def _paint(self, item, hover=None, reposition=True):
        """渲染并显示译文卡片。hover 为当前鼠标悬停的单词（会画底色高亮）。"""
        s = self._scale()
        blocks, hit_blocks = self._build_blocks(item)
        W, H, buf, words, sh = self.renderer.render(
            blocks, self.cfg.get("max_width", 420), 6, hit_blocks, hover_word=hover)
        self.card_words = words
        self.card_item = item
        self.hover_word = hover
        if not item.get("partial"):
            log("composed %dx%d words=%d dpi=%.0f%s" % (
                W, H, len(words), self.renderer.dpi, " hover=%s" % hover if hover else ""))

        hdc_screen = user32.GetDC(None)
        hbmp, bits = _dib(hdc_screen, W, H)
        ctypes.memmove(bits, bytes(buf), len(buf))
        memdc = gdi32.CreateCompatibleDC(hdc_screen)
        oldb = gdi32.SelectObject(memdc, hbmp)

        if reposition or not self.card_pos:
            wa = self.work_area(item["x"], item["y"])
            off_x, off_y = int(18 * s), int(20 * s)
            # 位图左上角含阴影，卡片本体要落在选区右下 off 的位置
            px = item["x"] + off_x - sh
            py = item["y"] + off_y - sh
            if px + W - sh > wa["right"]:
                px = max(wa["left"] + 2, item["x"] - W + sh - off_x)
            if py + H - sh > wa["bottom"]:
                py = max(wa["top"] + 2, item["y"] - H + sh - off_y // 2)
            px = max(wa["left"] + 2, min(px, wa["right"] - W - 2))
            py = max(wa["top"] + 2, min(py, wa["bottom"] - H - 2))
            self.card_pos = (px, py)
        else:
            px, py = self.card_pos

        dst = POINT(px, py)
        size = SIZE(W, H)
        src_pt = POINT(0, 0)
        bf = BLENDFUNCTION(AC_SRC_OVER, 0, 255, AC_SRC_ALPHA)
        ok = user32.UpdateLayeredWindow(
            self.hwnd_overlay, hdc_screen, ctypes.byref(dst), ctypes.byref(size),
            memdc, ctypes.byref(src_pt), 0, ctypes.byref(bf), ULW_ALPHA)

        gdi32.SelectObject(memdc, oldb)
        gdi32.DeleteDC(memdc)
        gdi32.DeleteObject(hbmp)
        user32.ReleaseDC(None, hdc_screen)

        if not ok:
            log("UpdateLayeredWindow failed %d" % ctypes.get_last_error())
            return
        user32.ShowWindow(self.hwnd_overlay, SW_SHOWNOACTIVATE)
        # 命中区按卡片本体算（不含阴影），否则点阴影也会被当成点卡片
        self.card_rect = (px + sh, py + sh, px + W - sh, py + H - sh)
        if item.get("partial") or reposition or not self.shown_at:
            if not item.get("partial"):
                log("shown at %d,%d size %dx%d" % (px, py, W, H))
            self.shown_at = time.time()
            user32.SetTimer(self.hwnd_overlay, self.hide_timer,
                            int(self.cfg.get("auto_hide_ms", 4000)), None)

    def show_pending(self):
        with self.lock:
            item = self.pending
            self.pending = None
        if not item:
            return
        try:
            seq = item.get("seq") or 0
            partial = bool(item.get("partial"))
            if seq:
                if seq < self.final_done_seq:
                    return
                if partial:
                    if seq <= self.final_done_seq:
                        return
                    self.live_shown_seq = seq
                elif not item.get("loading"):
                    self.final_done_seq = seq
            same = bool(seq and seq == self.shown_seq)
            if not same:
                self.card_pos = None
                if self.hwnd_card:
                    self._hide_word_card()   # 新译文出现时收起旧单词卡，避免两张卡叠在一起
            self.shown_seq = seq
            self._paint(item, reposition=(not same) or (not partial))
        except Exception as e:
            import traceback
            log("show err %r\n%s" % (e, traceback.format_exc()))

    def work_area(self, x, y):
        class MONITORINFO(ctypes.Structure):
            _fields_ = [("cbSize", wt.DWORD), ("rcMonitor", RECT), ("rcWork", RECT),
                        ("dwFlags", wt.DWORD)]
        mi = MONITORINFO()
        mi.cbSize = ctypes.sizeof(MONITORINFO)
        hmon = user32.MonitorFromPoint(POINT(x, y), 2)  # NEAREST
        if hmon and user32.GetMonitorInfoW(hmon, ctypes.byref(mi)):
            r = mi.rcWork
            wa = {"left": r.left, "top": r.top, "right": r.right, "bottom": r.bottom}
        else:
            wa = {"left": 0, "top": 0,
                  "right": user32.GetSystemMetrics(0), "bottom": user32.GetSystemMetrics(1)}
        # 任务栏自动隐藏时 rcWork 仍是全屏，卡片会钻到任务栏底下，用任务栏实际位置兜底
        try:
            hb = user32.FindWindowW("Shell_TrayWnd", None)
            if hb:
                tr = RECT()
                if user32.GetWindowRect(hb, ctypes.byref(tr)):
                    tw, th = tr.right - tr.left, tr.bottom - tr.top
                    if tw > th and tr.top > wa["top"]:
                        wa["bottom"] = min(wa["bottom"], tr.top)
                    elif th > tw and tr.left > wa["left"]:
                        wa["right"] = min(wa["right"], tr.left)
        except Exception:
            pass
        return wa

    def hide_overlay(self):
        try:
            user32.KillTimer(self.hwnd_overlay, self.hide_timer)
            user32.ShowWindow(self.hwnd_overlay, SW_HIDE)
        except Exception:
            pass
        self.card_rect = None
        self.card_pos = None
        self.hover_word = None

    def on_card_point(self, x, y):
        """点是否落在当前显示的译文卡片上（物理屏幕坐标）。"""
        r = self.card_rect
        if not r:
            return False
        # 内缩 4px：圆角外的透明像素点了也不会落到卡片窗口上
        return r[0] + 4 <= x < r[2] - 4 and r[1] + 4 <= y < r[3] - 4

    # -------------------------------------------------- 单词卡片
    def _create_word_card(self):
        if not self._richedit_loaded:
            try:
                kernel32.LoadLibraryW("Msftedit.dll")
            except Exception:
                pass
            self._richedit_loaded = True
        s = self._scale()
        self.card_scale = s
        # 这些状态在卡片重建时必须复位，否则子窗口过程会读到空属性
        self._buf_dc = None
        self._buf_bmp = None
        self._buf_w = self._buf_h = 0
        self._page_memdc = None
        self._page_bmp = None
        self._page_w = 0
        self._page_h = 0
        self._body_parked = False
        self.card_req_h = 0
        self.card_scroll_cur = 0.0
        self.card_scroll_target = 0.0
        self.card_scroll_max = 0.0
        self.card_scroll_anim = False
        CW, CH = int(470 * s), int(260 * s)
        self.card_size = (CW, CH)
        self.hwnd_card = user32.CreateWindowExW(
            WS_EX_TOOLWINDOW, "MTWordCard", "单词卡片",
            WS_POPUP | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
            100, 100, CW, CH, None, None, self.hinst, None)
        if not self.hwnd_card:
            raise RuntimeError("create word card failed")
        # 圆角：裁窗口区域，顶部标题区与正文同色，看起来就是一张圆角卡片
        rgn = gdi32.CreateRoundRectRgn(0, 0, CW + 1, CH + 1, int(20 * s), int(20 * s))
        user32.SetWindowRgn(self.hwnd_card, hptr(rgn), True)

        self.card_font = make_font(10.5 * s, 400)
        self.card_title_font = make_font(21 * s, 700)
        self.card_sub_font = make_font(10 * s, 400)
        self.card_btn_font = make_font(10 * s, 400)
        self.card_x_font = make_font(11 * s, 400)
        self._brush_cache = {}

        def add(cls, text, style_, x_, y_, w_, h_, cid=0, font=None):
            hwnd = user32.CreateWindowExW(
                0, cls, text, WS_CHILD | WS_VISIBLE | style_,
                int(x_ * s), int(y_ * s), int(w_ * s), int(h_ * s),
                self.hwnd_card, wt.HMENU(cid), self.hinst, None)
            if hwnd:
                user32.SendMessageW(hwnd, WM_SETFONT, wt.WPARAM(font or self.card_font), 1)
            return hwnd

        top = 104
        body_h = CH // s - top - 56
        # 正文放在一个裁剪用的视口容器里，滚动时只平移正文窗口，
        # 由容器裁住，不会盖住标题和按钮，也不会留下残影。
        # 正文不再单开子窗口：整张卡片只有一个绘制表面，一帧只上屏一次，
        # 物理上不可能出现"正文已经是新位置、滚动条还是旧位置"的半帧。
        body = None

    def _card_view_h(self):
        s = self.card_scale or 1.0
        H = (self.card_size or (0, 0))[1]
        return int(H - 166 * s)

    def _card_line_h(self):
        """量出正文基准字号的一行真实高度（含行距），用来把行数换算成像素。"""
        s = self.card_scale or 1.0
        hdc = user32.GetDC(None)
        if not hdc:
            return 21.0 * s
        try:
            f = make_font(10.5 * (96.0 * s) / 72.0, 400)
            old = gdi32.SelectObject(hptr(hdc), hptr(f))
            tm = TEXTMETRICW()
            ok = gdi32.GetTextMetricsW(hptr(hdc), ctypes.byref(tm))
            gdi32.SelectObject(hptr(hdc), hptr(old))
            gdi32.DeleteObject(hptr(f))
            if ok and tm.tmHeight > 0:
                return float(tm.tmHeight + tm.tmExternalLeading) * 1.22
        except Exception as e:
            log("line h fail %r" % e)
        finally:
            user32.ReleaseDC(None, hdc)
        return 21.0 * s

    def _card_content_h(self, body):
        """正文高度：控件自报 -> 控件真实行数 x 实测行高 -> 字体精算 -> 粗估。"""
        try:
            s = self.card_scale or 1.0
            self.card_req_h = 0
            user32.SendMessageW(body, EM_REQUESTRESIZE, 0, 0)
            h = int(self.card_req_h or 0)
            if h > 0:
                log("card content h %d (self-report)" % h)
                return h + int(10 * s)
            _rc = RECT()
            user32.GetWindowRect(hptr(body), ctypes.byref(_rc))
            _bw = max(120, _rc.right - _rc.left)
            user32.SetWindowPos(hptr(body), None, 0, 0, _bw, 4000,
                                0x000E)
            lines = int(user32.SendMessageW(body, EM_GETLINECOUNT, 0, 0)) or 0
            lh = self._card_line_h()
            if lines > 0 and lh > 0:
                est = int(lines * lh + 28 * s)
                if getattr(self, "card_debug", False):
                    log("card content h %d (lines=%d lh=%.1f)" % (est, lines, lh))
                return est
            segs = getattr(self, "card_segs", None)
            if segs:
                est = self._measure_h(segs, (470 - 68) * s)
                if est > 0:
                    log("card content h %d (measured)" % est)
                    return est
            return int(max(1, lines) * 26 * s)
        except Exception as e:
            log("content h fail %r" % e)
            return 0

    def _need_card_h(self, text):
        """按内容粗估卡片高度（逻辑像素），让短词卡片紧凑、长词卡片不突兀。"""
        width = 392.0
        lines = 0
        for line in (text or "").split("\n"):
            w = 0.0
            for ch in line:
                w += 14.0 if ord(ch) > 127 else 7.4
            lines += max(1, int(-(-w // width)))
        return 104 + 56 + int(lines * 23.0) + 26

    def _card_font_for(self, hdc, px, bold):
        """按字号取一个测量用字体（缓存，避免每行都建字体）。"""
        cache = getattr(self, "_meas_fonts", None)
        if cache is None:
            cache = {}
            self._meas_fonts = cache
        key = (int(round(px)), bool(bold))
        f = cache.get(key)
        if not f:
            f = make_font(px, 700 if bold else 400)
            cache[key] = f
        return f

    def _text_w(self, hdc, text, px, bold):
        """用真实字体量这段文字的像素宽度（比按字符宽估算准得多）。"""
        if not text:
            return 0.0
        f = self._card_font_for(hdc, px, bold)
        old = gdi32.SelectObject(hptr(hdc), hptr(f))
        sz = SIZE()
        gdi32.GetTextExtentPoint32W(hptr(hdc), text, len(text), ctypes.byref(sz))
        gdi32.SelectObject(hptr(hdc), hptr(old))
        return float(sz.cx)

    def _measure_h(self, segs, avail_w):
        """按真实字体宽度 + 行内混排，算出正文的排版高度（RichEdit 不肯自报，只能自己量）。"""
        s = self.card_scale or 1.0
        k = (96.0 * s) / 72.0
        avail_w = max(80.0, float(avail_w))
        hdc = user32.GetDC(None)
        if not hdc:
            return 0
        try:
            # 先按换行符把 segs 归并成"行"，同一行的多个片段共用一行
            rows = [[]]
            for seg in segs:
                t = seg[0]
                px = float(seg[1]) * k
                bold = bool(seg[3]) if len(seg) > 3 else False
                for i, part in enumerate(str(t).split("\n")):
                    if i:
                        rows.append([])
                    if part:
                        rows[-1].append((part, px, bold))
            total = 0.0
            for row in rows:
                if not row:
                    total += 10.0 * s
                    continue
                lh = max(r[1] for r in row) * 1.3
                w = 0.0
                for part, px, bold in row:
                    w += self._text_w(hdc, part, px, bold)
                nlines = int(w // avail_w) + (1 if w % avail_w else 0)
                total += lh * max(1, nlines)
            # 段前段后间距
            for seg in segs:
                if len(seg) > 5:
                    total += (float(seg[4]) + float(seg[5])) * k
            return int(total + 4)
        except Exception as e:
            log("measure h fail %r" % e)
            return 0
        finally:
            user32.ReleaseDC(None, hdc)

    def _card_wheel(self, delta):
        """统一滚轮处理（delta>0 向上）。动画按时间推进，帧率高低都走同一段时长。"""
        try:
            if not delta:
                return
            maxs = float(getattr(self, "card_scroll_max", 0) or 0)
            if maxs <= 1:
                return
            view = self._card_view_h()
            # 一格（delta 120）滚视口高度的 14%（约 2.5 行）；触摸板的小 delta 按比例走
            notch = max(44.0, view * 0.14)
            step = min(notch * (abs(delta) / 120.0), view * 1.2)
            self.card_scroll_target += -step if delta > 0 else step
            self.card_scroll_target = max(0.0, min(maxs, self.card_scroll_target))
            # 已经贴在顶/底：直接停住并只提交一次，避免每帧重贴同一画面造成边界闪动
            if abs(self.card_scroll_target - self.card_scroll_cur) < 0.6:
                self.card_scroll_cur = self.card_scroll_target
                self.card_scroll_anim = False
                user32.KillTimer(self.hwnd_card, SCROLL_TIMER)
                self._timer_res(False)
                self._card_apply_scroll(self.card_scroll_target)
                ms = self._card_timeout_ms()
                if ms:
                    self.card_shown_at = time.time()
                    user32.SetTimer(self.hwnd_card, CARD_TIMER, ms, None)
                return
            # 不预设时长：每一帧按剩余距离的固定比例逼近，连滚时速度自然叠加
            self.card_scroll_from = float(self.card_scroll_cur)
            self._last_step_t = time.perf_counter()
            self.card_scroll_anim = True
            self._timer_res(True)
            ms = self._card_timeout_ms()
            if ms:
                self.card_shown_at = time.time()
                user32.SetTimer(self.hwnd_card, CARD_TIMER, ms, None)
        except Exception as e:
            log("card wheel err %r" % e)

    def _timer_res(self, on):
        """动画期间把等待粒度提到 1ms，否则系统会让每帧拖到 15ms 左右。"""
        if winmm is None:
            return
        try:
            if on and not getattr(self, "_timer_res_on", False):
                winmm.timeBeginPeriod(1)
                self._timer_res_on = True
            elif not on and getattr(self, "_timer_res_on", False):
                winmm.timeEndPeriod(1)
                self._timer_res_on = False
        except Exception:
            pass

    def _card_anim_step(self):
        """指数逼近目标位置：速度始终与剩余距离成正比，曲线连续、不会到点急停。

        帧间隔按真实时间计算，60Hz / 144Hz 屏都走得一样顺。
        """
        try:
            if not getattr(self, "card_scroll_anim", False):
                user32.KillTimer(self.hwnd_card, SCROLL_TIMER)
                self._timer_res(False)
                return
            now = time.perf_counter()
            dt = min(0.06, max(0.001, now - float(getattr(self, "_last_step_t", now))))
            self._last_step_t = now
            cur = float(self.card_scroll_cur)
            tgt = float(self.card_scroll_target)
            diff = tgt - cur
            if abs(diff) < 0.4:
                self._card_apply_scroll(tgt)
                self.card_scroll_anim = False
                user32.KillTimer(self.hwnd_card, SCROLL_TIMER)
                self._timer_res(False)
                self._park_body(False)
                return
            k = 1.0 - math.exp(-dt / 0.085)     # 时间常数 85ms：跟手，又不会硬停
            self._card_apply_scroll(cur + diff * k)
        except Exception as e:
            log("card anim err %r" % e)

    def _card_apply_scroll(self, pos):
        """滚动一帧：改偏移后立刻把正文和滚动条一起画完，屏幕上只出现完整的一帧。"""
        self.card_scroll_cur = float(pos)
        W, H = self.card_size or (0, 0)
        if not W or not self.hwnd_card:
            return
        s = self.card_scale or 1.0
        rc = RECT(int(20 * s), int(104 * s), W - int(20 * s), H - int(62 * s))
        user32.InvalidateRect(self.hwnd_card, ctypes.byref(rc), False)
        self._invalidate_card_scrollbar()
        user32.UpdateWindow(self.hwnd_card)

    def _park_body(self, on):
        """把正文窗口挪到视口下方（被卡片裁剪掉），滚动期间由位图负责显示；
        停下再放回原位，恢复正文的选中/复制。"""
        body = self.card_ctl.get("body")
        if not body:
            return
        s = self.card_scale or 1.0
        if on:
            y = int(104 * s) + self._card_view_h()
        else:
            y = -int(round(self.card_scroll_cur))
        user32.SetWindowPos(body, wt.HWND(0), 0, y, 0, 0, 0x0004 | 0x0001 | 0x0008)
        user32.InvalidateRect(body, None, False)
        self._body_parked = bool(on)

    def _page_release(self):
        try:
            if self._page_memdc:
                gdi32.DeleteDC(self._page_memdc)
            if self._page_bmp:
                gdi32.DeleteObject(self._page_bmp)
        except Exception:
            pass
        self._page_memdc = None
        self._page_bmp = None
        self._page_w = self._page_h = 0

    def _layout_body(self, width_px):
        """把 card_segs 排成一行行文字（自己分词换行），返回 (items, 内容高度像素)。

        items 每项是 (x, y, 文本, 字号px, 颜色, 粗体)。
        """
        s = self.card_scale or 1.0
        k = (96.0 * s) / 72.0
        avail_w = float(max(60.0, width_px))
        items = []
        y = 0.0
        x = 0.0
        lh_max = 0.0
        hdc = user32.GetDC(None)
        if not hdc:
            return items, 0
        try:
            for seg in (self.card_segs or []):
                t = str(seg[0])
                px = float(seg[1]) * k
                color = int(seg[2])
                bold = bool(seg[3]) if len(seg) > 3 else False
                before = float(seg[4]) if len(seg) > 5 else 0.0
                after = float(seg[5]) if len(seg) > 5 else 0.0
                lh = px * 1.36
                if before:
                    if x > 0.5:
                        y += lh_max or lh
                        x = 0.0
                        lh_max = 0.0
                    y += before * k * 0.6
                for pi, part in enumerate(t.split("\n")):
                    if pi:
                        y += lh_max or lh
                        x = 0.0
                        lh_max = 0.0
                    for tok in _split_tokens(part):
                        w = self._text_w(hdc, tok, px, bold) * 1.05
                        if x > 0.5 and x + w > avail_w:
                            y += lh_max or lh
                            x = 0.0
                            lh_max = 0.0
                            tok = tok.lstrip(" ")
                            if not tok:
                                continue
                            w = self._text_w(hdc, tok, px, bold)
                        items.append((x, y, tok, px, color, bold))
                        x += w
                        lh_max = max(lh_max, lh)
                if after:
                    y += (lh_max or lh) + after * k * 0.6
                    x = 0.0
                    lh_max = 0.0
        finally:
            user32.ReleaseDC(None, hdc)
        total = y + (lh_max or 0.0)
        return items, total

    def _render_body_page(self, view_h):
        """把整页正文一次性画进内存位图，之后滚动只做 BitBlt。返回内容高度。"""
        s = self.card_scale or 1.0
        W = int((470 - 40) * s)
        pad = int(10 * s)
        items, content_h = self._layout_body(W - pad * 2 - 16)
        H = int(max(view_h, content_h + pad))
        self._page_release()
        hdc_s = user32.GetDC(None)
        bmp = None
        dc = None
        try:
            bmp, bits = _dib(hdc_s, max(8, W), max(8, H))
            dc = _h32(gdi32.CreateCompatibleDC(hdc_s))
            gdi32.SelectObject(dc, bmp)
            rc = RECT(0, 0, W, H)
            user32.FillRect(dc, ctypes.byref(rc), hptr(self._card_brush(CARD_BG)))
            gdi32.SetBkMode(dc, 1)
            for ix, iy, tok, px, color, bold in items:
                f = self._card_font_for(dc, px, bold)
                old = gdi32.SelectObject(dc, f)
                gdi32.SetTextColor(dc, color)
                gdi32.TextOutW(dc, int(ix) + pad, int(iy) + int(px * 0.12),
                               tok, len(tok))
                gdi32.SelectObject(dc, old)
        finally:
            user32.ReleaseDC(None, hdc_s)
        self._page_memdc = dc
        self._page_bmp = bmp
        self._page_w, self._page_h = W, H
        return int(content_h + pad)

    def _view_proc(self, hwnd, msg, wp, lp):
        """视口自绘：把整页位图按当前偏移贴上来。"""
        try:
            if msg == WM_PAINT:
                ps = PAINTSTRUCT()
                hdc = user32.BeginPaint(hwnd, ctypes.byref(ps))
                try:
                    rc = RECT()
                    user32.GetClientRect(hwnd, ctypes.byref(rc))
                    user32.FillRect(hptr(hdc), ctypes.byref(rc),
                                    hptr(self._card_brush(CARD_BG)))
                    if self._page_memdc and rc.right > 0 and rc.bottom > 0:
                        ok = gdi32.BitBlt(hptr(hdc), 0, 0, rc.right, rc.bottom,
                                          hptr(self._page_memdc), 0,
                                          int(round(self.card_scroll_cur)), SRCCOPY)
                        if not ok and not getattr(self, "_blt_logged", False):
                            self._blt_logged = True
                            log("view bitblt fail %d page=%s" % (
                                ctypes.get_last_error(), self._page_memdc))
                finally:
                    user32.EndPaint(hwnd, ctypes.byref(ps))
                return 0
            if msg == WM_ERASEBKGND:
                return 1
            if msg == WM_MOUSEWHEEL:
                d = (int(wp) >> 16) & 0xFFFF
                if d > 32767:
                    d -= 65536
                self._card_wheel(d)
                return 0
        except Exception as e:
            log("view proc err %r @%s" % (e, msg))
        old = getattr(self, "_view_old_proc", None)
        if old:
            return user32.CallWindowProcW(hptr(old), hwnd, msg, wp, lp)
        return user32.DefWindowProcW(hwnd, msg, wp, lp)

    def _invalidate_card_scrollbar(self):
        W, H = self.card_size or (0, 0)
        if not W or not self.hwnd_card:
            return
        s = self.card_scale or 1.0
        rc = RECT(int(W - 16 * s), int(98 * s), W, H - int(50 * s))
        user32.InvalidateRect(self.hwnd_card, ctypes.byref(rc), False)

    def _paint_card_scrollbar(self, hdc_h, W, H, s, brush):
        maxs = float(getattr(self, "card_scroll_max", 0) or 0)
        if maxs <= 1:
            return
        top = int(104 * s)
        bot = H - int(62 * s)
        view = bot - top
        if view <= 20:
            return
        bx = W - int(9 * s)
        bw = max(3, int(3 * s))
        rc = RECT(bx, top, bx + bw, bot)
        user32.FillRect(hdc_h, ctypes.byref(rc), brush(0x00E9E6E3))
        th = int(view * view / (view + maxs))
        th = max(int(30 * s), min(view, th))
        travel = view - th
        pos = self.card_scroll_cur if maxs > 0 else 0.0
        ty = top + int(travel * (pos / maxs)) if maxs > 0 else top
        rc2 = RECT(bx, ty, bx + bw, ty + th)
        user32.FillRect(hdc_h, ctypes.byref(rc2), brush(0x00BEB9B4))

    def _resize_card(self, logical_h):
        """按内容调整卡片高度（含圆角区域、正文、按钮位置）。"""
        try:
            s = self.card_scale or 1.0
            if not self.hwnd_card:
                return
            logical_h = max(228, min(620, int(logical_h)))
            W, H = int(470 * s), int(logical_h * s)
            rr = RECT()
            user32.GetWindowRect(self.hwnd_card, ctypes.byref(rr))
            px, py = rr.left, rr.top
            wa = self.work_area(px + 20, py + 20)
            if py + H > wa["bottom"] - 8:
                py = max(wa["top"] + 8, wa["bottom"] - H - 8)
            user32.SetWindowPos(self.hwnd_card, wt.HWND(0), px, py, W, H,
                                0x0004 | 0x0010 | 0x0008)
            rgn = gdi32.CreateRoundRectRgn(0, 0, W + 1, H + 1, int(20 * s), int(20 * s))
            user32.SetWindowRgn(self.hwnd_card, hptr(rgn), True)
            self.card_size = (W, H)
            view_h = H - int(166 * s)
            content_h = self._render_body_page(view_h)
            self.card_scroll_max = float(max(0, content_h - view_h))
            if self.card_scroll_cur > self.card_scroll_max:
                self.card_scroll_cur = self.card_scroll_max
            if self.card_scroll_target > self.card_scroll_max:
                self.card_scroll_target = self.card_scroll_max
            for key in ("btn_copy", "btn_close"):
                hb = self.card_ctl.get(key)
                if hb:
                    rc = RECT()
                    user32.GetWindowRect(hb, ctypes.byref(rc))
                    bx = rc.left - rr.left
                    user32.SetWindowPos(hb, wt.HWND(0), bx, H - int(44 * s), 0, 0,
                                        0x0004 | 0x0001)
            user32.InvalidateRect(self.hwnd_card, None, False)
            user32.UpdateWindow(self.hwnd_card)
        except Exception as e:
            log("resize card fail %r" % e)

    def _card_timeout_ms(self):
        try:
            sec = float(self.cfg.get("word_card_timeout", 12))
        except Exception:
            sec = 12.0
        return 0 if sec <= 0 else int(sec * 1000)

    def _hide_word_card(self):
        try:
            if self.web:
                self.web.hide()
                self.web_rect = None
            self.card_shown_at = 0.0
            self.card_scroll_anim = False
            self.card_drag_scroll = False
            self.card_scroll_cur = 0.0
            self.card_scroll_target = 0.0
            user32.KillTimer(self.hwnd_card, CARD_TIMER)
            user32.KillTimer(self.hwnd_card, SCROLL_TIMER)
            self._timer_res(False)
            self._body_parked = False
            user32.ShowWindow(self.hwnd_card, SW_HIDE)
        except Exception:
            pass

    def _card_reset_scroll(self):
        self.card_scroll_anim = False
        self.card_drag_scroll = False
        self.card_scroll_cur = 0.0
        self.card_scroll_target = 0.0
        self._body_parked = False
        body = self.card_ctl.get("body")
        if body:
            user32.KillTimer(body, SCROLL_TIMER)
            user32.SetWindowPos(body, wt.HWND(0), 0, 0,
                                0, 0, 0x0004 | 0x0001)
            view = self.card_ctl.get("view")
            if view:
                user32.InvalidateRect(view, None, True)
        if self.hwnd_card:
            user32.InvalidateRect(self.hwnd_card, None, True)


    def _body_proc(self, hwnd, msg, wp, lp):
        """正文子类过程：滚轮统一交给卡片处理，其余交给 RichEdit。"""
        try:
            if msg == WM_MOUSEWHEEL:
                d = (int(wp) >> 16) & 0xFFFF
                if d > 32767:
                    d -= 65536
                self._card_wheel(d)
                return 0
        except Exception as e:
            log("body proc err %r @%s" % (e, msg))
        old = getattr(self, "_body_old_proc", None)
        if old:
            return user32.CallWindowProcW(hptr(old), hwnd, msg, wp, lp)
        return user32.DefWindowProcW(hwnd, msg, wp, lp)

    def _card_brush(self, color):
        cache = getattr(self, "_brush_cache", None)
        if cache is None:
            cache = {}
            self._brush_cache = cache
        br = cache.get(color)
        if not br:
            br = gdi32.CreateSolidBrush(color)
            cache[color] = br
        return br

    def _paint_card_double(self, hdc_scr, hwnd, ps):
        """整窗画进离屏位图，再按脏区一次贴到屏幕：屏上永远只会看到完整的一帧。"""
        r = RECT()
        user32.GetClientRect(hwnd, ctypes.byref(r))
        W, H = r.right, r.bottom
        if W <= 0 or H <= 0:
            return
        bd = getattr(self, "_buf_dc", None)
        if bd is None or self._buf_w != W or self._buf_h != H:
            hdc_s = user32.GetDC(None)
            try:
                bmp, bits = _dib(hdc_s, W, H)
                old = getattr(self, "_buf_dc", None)
                bd = _h32(gdi32.CreateCompatibleDC(hdc_s))
                gdi32.SelectObject(bd, bmp)
            finally:
                user32.ReleaseDC(None, hdc_s)
            try:
                if getattr(self, "_buf_dc", None):
                    gdi32.DeleteDC(self._buf_dc)
                if getattr(self, "_buf_bmp", None):
                    gdi32.DeleteObject(self._buf_bmp)
            except Exception:
                pass
            self._buf_dc, self._buf_bmp = bd, bmp
            self._buf_w, self._buf_h = W, H
        self._paint_word_head(bd, hwnd)
        rc = ps.rcPaint
        bw, bh = rc.right - rc.left, rc.bottom - rc.top
        if bw > 0 and bh > 0:
            gdi32.BitBlt(hptr(hdc_scr), rc.left, rc.top, bw, bh,
                         hptr(self._buf_dc), rc.left, rc.top, SRCCOPY)

    def _paint_word_head(self, hdc, hwnd):
        s = self.card_scale or 1.0
        r = RECT()
        user32.GetClientRect(hwnd, ctypes.byref(r))
        W, H = r.right, r.bottom
        head_h = int(98 * s)
        foot_h = int(52 * s)

        ph = hptr

        hdc_h = ph(hdc)

        def brush(color):
            return ph(self._card_brush(color))

        gdi32.SetBkMode(hdc_h, 1)
        for y0_, y1_, color in ((0, H, CARD_BG), (0, head_h, CARD_HEAD),
                                (H - foot_h, H, CARD_HEAD)):
            rc = RECT(0, y0_, W, y1_)
            user32.FillRect(hdc_h, ctypes.byref(rc), brush(color))

        # 标题、音标（字体全部复用，不再每帧创建）
        old = gdi32.SelectObject(hdc_h, ph(self.card_title_font))
        gdi32.SetTextColor(hdc_h, CARD_TITLE)
        tr = RECT(int(22 * s), int(16 * s), int(W - 60 * s), int(52 * s))
        user32.DrawTextW(hdc_h, self.card_word or "", -1, ctypes.byref(tr),
                         0x0020 | 0x8000 | 0x0200 | 0x0010)  # 单行/省略号/不解析&/垂直居中
        gdi32.SelectObject(hdc_h, ph(self.card_sub_font))
        gdi32.SetTextColor(hdc_h, CARD_DIM)
        tr = RECT(int(22 * s), int(56 * s), int(W - 40 * s), int(84 * s))
        user32.DrawTextW(hdc_h, self.card_sub or "", -1, ctypes.byref(tr),
                         0x0020 | 0x8000 | 0x0200)
        gdi32.SelectObject(hdc_h, ph(old))

        # 关闭叉
        old = gdi32.SelectObject(hdc_h, ph(self.card_x_font))
        gdi32.SetTextColor(hdc_h, CARD_DIM)
        tr = RECT(int(W - 50 * s), int(14 * s), int(W - 18 * s), int(46 * s))
        user32.DrawTextW(hdc_h, "✕", -1, ctypes.byref(tr), 0x0020 | 0x0200 | 0x0002 | 0x0001)
        gdi32.SelectObject(hdc_h, ph(old))

        # 两条分隔线
        for y_ in (head_h, H - foot_h):
            rc = RECT(0, y_, W, y_ + max(1, int(s)))
            user32.FillRect(hdc_h, ctypes.byref(rc), brush(CARD_LINE))

        # 正文：整页位图按当前偏移贴进视口（每帧唯一的一次正文绘制）
        pm = getattr(self, "_page_memdc", None)
        if pm:
            vx, vy = int(20 * s), int(104 * s)
            vw = W - int(40 * s)
            vh = min(self._card_view_h(), max(0, H - int(62 * s) - vy))
            if vw > 0 and vh > 0:
                gdi32.BitBlt(hdc_h, vx, vy, vw, vh, hptr(pm), 0,
                             int(round(self.card_scroll_cur)), SRCCOPY)

        # 右侧细滚动条（内容超出可视区时）
        self._paint_card_scrollbar(hdc_h, W, H, s, brush)

    def _est_h(self, text, s, min_h=30, max_h=220):
        """按字符宽度粗估多行 EDIT 需要的高度（逻辑像素，缩放交给调用方）。"""
        rows = 0
        for para in text.split("\r\n"):
            wid = 0
            for ch in para:
                wid += 14 if ord(ch) > 127 else 7
            rows += max(1, -(-wid // 400))
        return max(min_h, min(max_h, rows * 19 + 12))

    def _card_scroll_to_y(self, y):
        """按鼠标 y 定位滚动位置（拖滚动条用，直接跟手不缓动）。"""
        try:
            s = self.card_scale or 1.0
            W, H = self.card_size or (0, 0)
            maxs = float(getattr(self, "card_scroll_max", 0) or 0)
            if maxs <= 0 or not H:
                return
            top = int(104 * s)
            bot = H - int(62 * s)
            view = bot - top
            if view <= 20:
                return
            th = max(int(30 * s), int(view * view / (view + maxs)))
            travel = max(1, view - th)
            rel = (y - top - th / 2.0) / float(travel)
            rel = max(0.0, min(1.0, rel))
            pos = rel * maxs
            self.card_scroll_target = pos
            self.card_scroll_anim = False
            body = self.card_ctl.get("body")
            if body:
                user32.KillTimer(body, SCROLL_TIMER)
            self._card_apply_scroll(pos)
        except Exception as e:
            log("scroll to y fail %r" % e)

    def _card_proc(self, hwnd, msg, wp, lp):
        try:
            if msg == WM_PAINT:
                ps = PAINTSTRUCT()
                hdc = user32.BeginPaint(hwnd, ctypes.byref(ps))
                try:
                    self._paint_card_double(hdc, hwnd, ps)
                finally:
                    user32.EndPaint(hwnd, ctypes.byref(ps))
                return 0
            if msg == WM_ERASEBKGND:
                return 1

            if msg == WM_MOUSEWHEEL:
                d = (int(wp) >> 16) & 0xFFFF
                if d > 32767:
                    d -= 65536
                self._card_wheel(d)
                return 0
            if msg == WM_TIMER and wp == SCROLL_TIMER:
                self._card_anim_step()
                return 0

            if msg == WM_CTLCOLORSTATIC:
                try:
                    gdi32.SetBkMode(hptr(wp), 1)
                except Exception:
                    pass
                return int(hptr(self._card_brush(CARD_BG)).value or 0)

            if msg == WM_NOTIFY:
                try:
                    addr = int(lp) & 0xFFFFFFFFFFFFFFFF
                    if addr:
                        nm = ctypes.cast(ctypes.c_void_p(addr), ctypes.POINTER(REQRESIZE)).contents
                        if int(nm.nmhdr.code) == EN_REQUESTRESIZE:
                            self.card_req_h = int(nm.rc.bottom)
                except Exception:
                    pass
                return 0

            if msg == WM_LBUTTONDOWN:
                s = self.card_scale or 1.0
                x = ctypes.c_short(lp & 0xFFFF).value
                y = ctypes.c_short((lp >> 16) & 0xFFFF).value
                r = RECT()
                user32.GetClientRect(hwnd, ctypes.byref(r))
                if x > r.right - int(56 * s) and y < int(52 * s):
                    self._hide_word_card()
                    return 0
                # 右侧细滚动条：按住拖动定位
                if (float(getattr(self, "card_scroll_max", 0) or 0) > 1
                        and x > r.right - int(16 * s)
                        and int(98 * s) <= y <= r.bottom - int(50 * s)):
                    self.card_drag_scroll = True
                    user32.SetCapture(hwnd)
                    self._card_scroll_to_y(y)
                    return 0
                if y < int(98 * s):
                    user32.ReleaseCapture()
                    user32.SendMessageW(hwnd, WM_NCLBUTTONDOWN, HTCAPTION, 0)
                return 0
            if msg == WM_MOUSEMOVE and getattr(self, "card_drag_scroll", False):
                y = ctypes.c_short((lp >> 16) & 0xFFFF).value
                self._card_scroll_to_y(y)
                return 0
            if msg == WM_LBUTTONUP and getattr(self, "card_drag_scroll", False):
                self.card_drag_scroll = False
                user32.ReleaseCapture()
                self._park_body(False)
                view = self.card_ctl.get("view")
                if view:
                    user32.InvalidateRect(view, None, False)
                return 0
            if msg == WM_TIMER and wp == CARD_TIMER:
                # 鼠标还在卡片上就续期，否则自动收起
                pt = POINT()
                user32.GetCursorPos(ctypes.byref(pt))
                rr = RECT()
                user32.GetWindowRect(hwnd, ctypes.byref(rr))
                inside = rr.left <= pt.x < rr.right and rr.top <= pt.y < rr.bottom
                if inside and time.time() - (self.card_shown_at or 0) < CARD_MAX_ALIVE:
                    ms = self._card_timeout_ms()
                    if ms:
                        user32.SetTimer(hwnd, CARD_TIMER, ms, None)
                    return 0
                self._hide_word_card()
                return 0
            if msg == WM_COMMAND and (wp >> 16) & 0xFFFF == 0:
                cid = wp & 0xFFFF
                if cid == 1:
                    self._card_copy()
                    ms = self._card_timeout_ms()
                    if ms:
                        self.card_shown_at = time.time()
                        user32.SetTimer(hwnd, CARD_TIMER, ms, None)
                    return 0
                if cid == 2:
                    self._hide_word_card()
                    return 0
            if msg == WM_CLOSE:
                self._hide_word_card()
                return 0
        except Exception as e:
            import traceback
            log("card proc err %r @%s\n%s" % (e, msg, traceback.format_exc()))
        return user32.DefWindowProcW(hwnd, msg, wp, lp)

    def _card_text(self):
        return (self.card_plain or "").strip()

    def _card_copy(self):
        txt = self._card_text()
        if txt and set_clip_text(txt):
            self.notify("单词卡片内容已复制")
        else:
            self.notify("复制失败")

    def open_word_card(self, word):
        try:
            if self._web_alive():
                self._open_word_card_web(word)
                return
            if not self.hwnd_card:
                self._create_word_card()
            word = word.strip()
            self.card_word = word
            self.card_sub = ""
            self.card_data = None
            self.card_plain = ""
            log("word card: %s" % word)
            self._set_card_rich([("正在查询…\n", 11, CARD_DIM, False, 0, 0)])
            self._card_reset_scroll()
            user32.InvalidateRect(self.hwnd_card, None, True)
            # 贴近鼠标弹出，超出屏幕就贴边
            pt = POINT()
            user32.GetCursorPos(ctypes.byref(pt))
            wa = self.work_area(pt.x, pt.y)
            rr = RECT()
            user32.GetWindowRect(self.hwnd_card, ctypes.byref(rr))
            W, H = rr.right - rr.left, rr.bottom - rr.top
            px = min(pt.x + 16, wa["right"] - W - 8)
            px = max(wa["left"] + 8, px)
            py = min(pt.y + 18, wa["bottom"] - H - 8)
            py = max(wa["top"] + 8, py)
            user32.SetWindowPos(self.hwnd_card, wt.HWND(0), px, py, 0, 0, 0x0005)
            user32.ShowWindow(self.hwnd_card, 5)
            user32.UpdateWindow(self.hwnd_card)
            self._force_foreground(self.hwnd_card)
            # 自动消失：默认 12 秒；设置里可改，0 表示不自动关
            self.card_shown_at = time.time()
            ms = self._card_timeout_ms()
            if ms:
                user32.SetTimer(self.hwnd_card, CARD_TIMER, ms, None)
            else:
                user32.KillTimer(self.hwnd_card, CARD_TIMER)
            cached = self.dict_cache.get(word.lower())
            if cached:
                self.card_data = cached
                self._fill_word_card()
                return
            threading.Thread(target=self._card_load, args=(word,), daemon=True).start()
        except Exception as e:
            import traceback
            log("open word card fail %r\n%s" % (e, traceback.format_exc()))

    def _card_load(self, word):
        try:
            # 词典按小写查，"Run" 这种大写会被当成专有名词
            data = dict_lookup(word.lower())
            # 点的是变形词（Runs / Running / Ran）时，词形变化表是空的，
            # 从释义「run 的第三人称单数形式」里取出原形再查一次，补全变化表
            if not data.get("forms"):
                for line in data.get("senses") or []:
                    m = LEMMA_RE.search(line)
                    if m and m.group(1).lower() != word.lower():
                        base = m.group(1).lower()
                        d2 = dict_lookup(base)
                        if d2.get("forms"):
                            data["lemma"] = {"word": base, "forms": d2["forms"]}
                        break
        except Exception as e:
            log("card load err %r" % e)
            data = _blank_word(word)
        if len(self.dict_cache) > 120:
            self.dict_cache.clear()
        self.dict_cache[word.lower()] = data
        self.card_data = data
        user32.PostMessageW(self.hwnd_main, WM_WORD_READY, 0, 0)

    def _set_card_rich(self, segs):
        """记下分段内容（正文由自绘排版负责渲染）。"""
        self.card_segs = list(segs)
        body = self.card_ctl.get("body")
        if not body:
            return
        text = "".join(s[0] for s in segs)
        # 注意：缓冲区必须活到 SendMessage 返回，否则地址被回收 → 卡片正文变乱码
        buf = ctypes.create_unicode_buffer(text)
        user32.SendMessageW(body, EM_SETREADONLY, 0, 0)
        user32.SendMessageW(body, WM_SETTEXT, 0, ctypes.cast(buf, ctypes.c_void_p).value)
        pos = 0
        for t, size_pt, color, bold, before, after in segs:
            start, end = pos, pos + len(t)
            pos = end
            if end <= start:
                continue
            chg = (ctypes.c_long * 2)(start, end)
            user32.SendMessageW(body, EM_EXSETSEL, 0,
                                ctypes.cast(chg, ctypes.c_void_p).value)
            cf = CHARFORMAT2W()
            cf.cbSize = ctypes.sizeof(CHARFORMAT2W)
            cf.dwMask = CFM_SIZE | CFM_COLOR | CFM_FACE | CFM_BOLD | CFM_WEIGHT
            cf.yHeight = int(size_pt * 20)
            cf.crTextColor = color
            cf.dwEffects = CFM_BOLD if bold else 0
            cf.wWeight = 700 if bold else 400
            cf.szFaceName = "Microsoft YaHei UI"
            user32.SendMessageW(body, EM_SETCHARFORMAT, SCF_SELECTION,
                                ctypes.cast(ctypes.byref(cf), ctypes.c_void_p).value)
            if before or after:
                pf = PARAFORMAT2()
                pf.cbSize = ctypes.sizeof(PARAFORMAT2)
                pf.dwMask = PFM_SPACEBEFORE | PFM_SPACEAFTER
                pf.dySpaceBefore = int(before * 20)
                pf.dySpaceAfter = int(after * 20)
                user32.SendMessageW(body, EM_SETPARAFORMAT, 0,
                                    ctypes.cast(ctypes.byref(pf), ctypes.c_void_p).value)
        user32.SendMessageW(body, EM_SETREADONLY, 1, 0)
        user32.SendMessageW(body, EM_SETSEL, 0, 0)

    def _fill_word_card(self):
        if not self.hwnd_card and not self._web_alive():
            return
        data = self.card_data or _blank_word(self.card_word)
        if (data.get("word") or "").lower() != self.card_word.lower():
            return  # 已经切到别的词了，丢弃旧结果

        ph = (data.get("phonetic") or "").strip()
        senses = [l if len(l) <= 300 else l[:300] + "…" for l in (data.get("senses") or [])[:6]]
        pos_list = []
        for line in data.get("senses") or []:
            m = POS_RE.match(line)
            if m:
                for p_ in m.group(1).split():
                    if p_ and p_ not in pos_list:
                        pos_list.append(p_)
        sub = ("/%s/" % ph) if ph else ""
        if pos_list:
            sub = (sub + "　　" if sub else "") + " · ".join(pos_list[:5])
        self.card_sub = sub
        if self.hwnd_card:
            user32.InvalidateRect(self.hwnd_card, None, True)

        segs = []
        plain = [self.card_word or ""]

        # 释义：按词性分组，词性单独一行、彩色加粗
        groups = []
        for line in senses:
            m = POS_RE.match(line)
            pos = m.group(1).strip() if m else ""
            body = line[m.end():].strip() if m else line.strip()
            if groups and groups[-1][0] == pos:
                groups[-1][1].append(body)
            else:
                groups.append((pos, [body]))
        if not groups:
            groups = [("", ["（词典里没查到这个词，可能是拼写或网络问题）"])]
        for gi, (pos, items) in enumerate(groups):
            key = pos.split()[0] if pos else ""
            color = POS_COLORS.get(key, CARD_DIM)
            segs.append(((pos or "释义") + "\n", 11, color, True, 0 if gi == 0 else 9, 2))
            plain.append((pos or "释义") + " " + " ".join(items))
            for b in items:
                segs.append((b + "\n", 10.5, CARD_TEXT, False, 0, 1))

        # 词性转换
        forms = data.get("forms") or []
        lemma = data.get("lemma") or None
        if forms:
            segs.append(("词性转换\n", 11, CARD_TITLE, True, 10, 3))
            plain.append("词性转换")
            for i, (n, v) in enumerate(forms):
                segs.append(("  %s " % n, 9.5, CARD_DIM, False, 0, 0))
                segs.append((v, 10.5, CARD_TEXT, True, 0, 0))
                plain.append("%s %s" % (n, v))
                if (i + 1) % 3 == 0:
                    segs.append(("\n", 10, CARD_TEXT, False, 0, 0))
            segs.append(("\n", 10, CARD_TEXT, False, 0, 4))
        if lemma:
            segs.append(("原形 %s\n" % lemma["word"], 10, CARD_DIM, False, 0, 2))
            plain.append("原形 %s" % lemma["word"])
            for i, (n, v) in enumerate(lemma["forms"]):
                segs.append(("  %s " % n, 9.5, CARD_DIM, False, 0, 0))
                segs.append((v, 10.5, CARD_TEXT, True, 0, 0))
                plain.append("%s %s" % (n, v))
                if (i + 1) % 3 == 0:
                    segs.append(("\n", 10, CARD_TEXT, False, 0, 0))
            segs.append(("\n", 10, CARD_TEXT, False, 0, 4))
        if not forms and not lemma:
            segs.append(("词性转换\n", 11, CARD_TITLE, True, 10, 3))
            segs.append(("（该词没有词形变化）\n", 10.5, CARD_DIM, False, 0, 4))
            plain.append("词性转换 （该词没有词形变化）")

        # 同义词
        synos = data.get("synos") or []
        if synos:
            segs.append(("同义词\n", 11, CARD_TITLE, True, 10, 3))
            plain.append("同义词")
            for sm in synos[:4]:
                pos = sm.get("pos") or ""
                words_s = "、".join(sm.get("words") or [])[:80]
                segs.append((pos + "  ", 10, POS_COLORS.get(pos.split()[0] if pos else "", CARD_DIM),
                             True, 0, 0))
                segs.append((words_s + "\n", 10.5, CARD_TEXT, False, 0, 1))
                plain.append(("%s %s" % (pos, words_s)).strip())
                if sm.get("tran"):
                    segs.append(("　" + sm["tran"][:60] + "\n", 9.5, CARD_DIM, False, 0, 4))
                    plain.append("　" + sm["tran"][:60])

        # 词根 / 同根词
        roots = data.get("roots") or []
        if roots:
            segs.append(("词根 · 同根词\n", 11, CARD_TITLE, True, 10, 3))
            plain.append("词根 · 同根词")
            for rm in roots[:4]:
                pos = rm.get("pos") or ""
                parts = []
                for w_, tran in (rm.get("words") or [])[:6]:
                    parts.append(w_ + ("（%s）" % tran[:24] if tran else ""))
                segs.append((pos + "  ", 9.5, CARD_DIM, False, 0, 0))
                segs.append(("、".join(parts) + "\n", 10.5, CARD_TEXT, False, 0, 4))
                plain.append(("%s %s" % (pos, "、".join(parts))).strip())

        self.card_plain = "\n".join(p for p in plain if p)
        self._set_card_rich(segs)
        if self._web_show(segs, self.card_plain, self._need_card_h(self.card_plain)):
            return
        self._card_reset_scroll()
        self._resize_card(self._need_card_h(self.card_plain))

    # -------------------------------------------------- 设置窗口
    def _add_ctl(self, cls, text, style, x, y, w_, h_, cid=0):
        s = self.settings_scale
        hwnd = user32.CreateWindowExW(
            0, cls, text, WS_CHILD | WS_VISIBLE | style,
            int(x * s), int(y * s), int(w_ * s), int(h_ * s),
            self.hwnd_set, wt.HMENU(cid), self.hinst, None)
        if hwnd and self.ui_font:
            user32.SendMessageW(hwnd, WM_SETFONT, wt.WPARAM(self.ui_font), 1)
        return hwnd

    def _create_settings_window(self):
        self.settings_scale = self._scale()
        s = self.settings_scale
        CW, CH = int(500 * s), int(580 * s)
        style = WS_CAPTION | WS_SYSMENU | WS_MINIMIZEBOX
        r = RECT(0, 0, CW, CH)
        user32.AdjustWindowRectEx(ctypes.byref(r), style, False, 0)
        W, H = r.right - r.left, r.bottom - r.top
        sw, sh = user32.GetSystemMetrics(0), user32.GetSystemMetrics(1)
        x, y = max(0, (sw - W) // 2), max(0, (sh - H) // 2 - int(24 * s))
        self.hwnd_set = user32.CreateWindowExW(
            0, "MTSettings", APP_TITLE + " · 设置",
            style, x, y, W, H, None, None, self.hinst, None)
        if not self.hwnd_set:
            raise RuntimeError("create settings window failed")

        self.wm_label = None
        self.wm_font = None
        self.wm_brush = 0
        hf = make_font(10.5 * s, 400)  # 9pt 正文
        self.ui_font = hf.value if hasattr(hf, "value") else int(hf)

        # 分组框
        self._add_ctl("BUTTON", "基础", BS_GROUPBOX, 16, 12, 468, 106)
        self._add_ctl("BUTTON", "翻译", BS_GROUPBOX, 16, 126, 468, 244)
        self._add_ctl("BUTTON", "译文卡片", BS_GROUPBOX, 16, 378, 468, 136)

        self.ctl = {}
        # 基础
        self.ctl["enabled"] = self._add_ctl("BUTTON", "启用划词翻译（Ctrl+Alt+T 可随时暂停）",
                                            BS_AUTOCHECKBOX | WS_TABSTOP, 30, 38, 380, 22, 101)
        self.ctl["autostart"] = self._add_ctl("BUTTON", "开机自动启动", BS_AUTOCHECKBOX | WS_TABSTOP,
                                              30, 64, 240, 22, 102)
        self.ctl["dblclick"] = self._add_ctl("BUTTON", "双击选词也翻译（不拖动鼠标）",
                                             BS_AUTOCHECKBOX | WS_TABSTOP, 30, 90, 340, 22, 103)

        # 翻译
        self._add_ctl("STATIC", "翻译方向：", 0, 30, 150, 78, 22)
        dir_labels = ("自动识别", "中 → 英", "英 → 中")
        dir_x = (108, 190, 272)
        self.ctl["dir"] = []
        for i, (lbl, dx) in enumerate(zip(dir_labels, dir_x)):
            st = BS_AUTORADIOBUTTON | WS_TABSTOP | (WS_GROUP if i == 0 else 0)
            self.ctl["dir"].append(self._add_ctl("BUTTON", lbl, st, dx, 148, 76, 22, 201 + i))
        self.ctl["show_original"] = self._add_ctl("BUTTON", "同时显示原文（卡片上方多一行原文）",
                                                  BS_AUTOCHECKBOX | WS_TABSTOP | WS_GROUP,
                                                  30, 180, 380, 22, 204)
        self._add_ctl("STATIC", "引擎：", 0, 30, 206, 62, 22)
        eng_labels = ("本地（离线）", "本地 + 在线兜底", "在线（Bing）")
        eng_x = (88, 200, 356)
        eng_w = (104, 146, 110)
        self.ctl["eng"] = []
        for i, (lbl, ex, ew) in enumerate(zip(eng_labels, eng_x, eng_w)):
            st = BS_AUTORADIOBUTTON | WS_TABSTOP | (WS_GROUP if i == 0 else 0)
            self.ctl["eng"].append(self._add_ctl("BUTTON", lbl, st, ex, 204, ew, 22, 211 + i))
        st = BS_AUTORADIOBUTTON | WS_TABSTOP
        self.ctl["eng"].append(self._add_ctl("BUTTON", "短词离线，长句在线（短词走本地更快，长句走在线更顺）",
                                             st, 88, 228, 390, 22, 214))
        self.ctl["live"] = self._add_ctl("BUTTON", "边划词边翻译（拖动选词时实时出译文）",
                                         BS_AUTOCHECKBOX | WS_TABSTOP, 30, 256, 380, 22, 205)
        self._add_ctl("STATIC", "选区长度上限", 0, 30, 286, 110, 22)
        self.ctl["max_chars"] = self._add_ctl("EDIT", "", ES_NUMBER | WS_BORDER | WS_TABSTOP,
                                              146, 282, 58, 24, 305)
        self._add_ctl("STATIC", "字（超过自动取消翻译，50–5000）", 0, 212, 286, 250, 22)
        self._add_ctl("STATIC", "短词上限", 0, 30, 314, 72, 22)
        self.ctl["short_max"] = self._add_ctl("EDIT", "", ES_NUMBER | WS_BORDER | WS_TABSTOP,
                                              104, 310, 58, 24, 306)
        self._add_ctl("STATIC", "字（不超过走本地离线，超过走在线 Bing）", 0, 172, 314, 300, 22)
        self.ctl["clip_fallback"] = self._add_ctl(
            "BUTTON", "兼容旧软件：允许剪贴板兜底（可能引起复制冲突）",
            BS_AUTOCHECKBOX | WS_TABSTOP, 30, 340, 430, 22, 206)

        # 卡片
        self._add_ctl("STATIC", "字号", WS_GROUP, 30, 402, 40, 22)
        self.ctl["font_size"] = self._add_ctl("EDIT", "", ES_NUMBER | WS_BORDER | WS_TABSTOP,
                                              74, 398, 46, 24, 301)
        self._add_ctl("STATIC", "最大宽度", 0, 136, 402, 62, 22)
        self.ctl["max_width"] = self._add_ctl("EDIT", "", ES_NUMBER | WS_BORDER | WS_TABSTOP,
                                              204, 398, 56, 24, 302)
        self._add_ctl("STATIC", "停留（秒）", 0, 276, 402, 70, 22)
        self.ctl["auto_hide"] = self._add_ctl("EDIT", "", ES_NUMBER | WS_BORDER | WS_TABSTOP,
                                              352, 398, 46, 24, 303)
        self._add_ctl("STATIC", "单词卡自动关闭（秒）", 0, 30, 436, 140, 22)
        self.ctl["word_card"] = self._add_ctl("EDIT", "", ES_NUMBER | WS_BORDER | WS_TABSTOP,
                                              178, 432, 46, 24, 304)
        self._add_ctl("STATIC", "0 = 不自动关闭", 0, 232, 436, 140, 22)
        self._add_ctl("STATIC", "建议：字号 14–20，宽度 320–520，停留 2–10 秒，单词卡 8–20 秒", 0, 30, 468, 430, 20)

        # 按钮
        self._add_ctl("BUTTON", "保存", BS_DEFPUSHBUTTON | WS_TABSTOP, 16, 530, 92, 30, 1)
        self._add_ctl("BUTTON", "恢复默认", BS_PUSHBUTTON | WS_TABSTOP, 118, 530, 100, 30, 3)
        self._add_ctl("BUTTON", "取消", BS_PUSHBUTTON | WS_TABSTOP, 228, 530, 80, 30, 2)
        self._add_ctl("BUTTON", "创建桌面快捷方式", BS_PUSHBUTTON | WS_TABSTOP, 318, 530, 166, 30, 4)

        # 水印：分组框与按钮行之间的留白，右对齐、浅灰
        self.wm_brush = _h32(user32.GetSysColorBrush(15))  # COLOR_BTNFACE
        self.wm_font = make_font(11 * s, 400)
        self.wm_label = self._add_ctl("STATIC", WATERMARK_TEXT,
                                      SS_RIGHT | SS_CENTERIMAGE, 240, 514, 232, 16, 900)
        if self.wm_label and self.wm_font:
            user32.SendMessageW(self.wm_label, WM_SETFONT, wt.WPARAM(self.wm_font), 1)

    def open_settings(self):
        try:
            if not self.hwnd_set:
                self._create_settings_window()
            self._fill_settings()
            user32.ShowWindow(self.hwnd_set, 5)  # SW_SHOW
            # 置顶一下再取消，确保窗口真的浮到前台（NOSIZE|NOMOVE|SHOWWINDOW）
            user32.SetWindowPos(self.hwnd_set, wt.HWND(-1), 0, 0, 0, 0, 0x0043)
            user32.SetWindowPos(self.hwnd_set, wt.HWND(-2), 0, 0, 0, 0, 0x0043)
            user32.SetForegroundWindow(self.hwnd_set)
        except Exception as e:
            log("open settings fail %r" % e)

    def _fill_settings(self):
        cfg = self.cfg
        st = lambda key: 1 if cfg.get(key) else 0
        user32.SendMessageW(self.ctl["enabled"], BM_SETCHECK, st("enabled"), 0)
        user32.SendMessageW(self.ctl["autostart"], BM_SETCHECK, 1 if is_autostart() else 0, 0)
        user32.SendMessageW(self.ctl["dblclick"], BM_SETCHECK, st("trigger_double_click"), 0)
        user32.SendMessageW(self.ctl["show_original"], BM_SETCHECK, st("show_original"), 0)

        dmap = {"auto": 0, "zh2en": 1, "en2zh": 2}
        pick_dir = dmap.get(cfg.get("direction"), 0)
        for i, h in enumerate(self.ctl["dir"]):
            user32.SendMessageW(h, BM_SETCHECK, 1 if i == pick_dir else 0, 0)

        provs = cfg.get("providers") or []
        # self.ctl["eng"] 的顺序：0 本地 / 1 本地+在线 / 2 在线（Bing） / 3 短词离线+长句在线
        if "hybrid" in provs:
            ei = 3
        elif "local" in provs and len([p for p in provs if p != "local"]) > 0:
            ei = 1
        elif "local" in provs:
            ei = 0
        else:
            ei = 2
        for i, h in enumerate(self.ctl["eng"]):
            user32.SendMessageW(h, BM_SETCHECK, 1 if i == ei else 0, 0)
        user32.SendMessageW(self.ctl["live"], BM_SETCHECK, st("live_translate"), 0)
        user32.SendMessageW(self.ctl["clip_fallback"], BM_SETCHECK, st("clipboard_fallback"), 0)

        for key, val in (("font_size", cfg.get("font_size", 16)),
                         ("max_width", cfg.get("max_width", 420)),
                         ("auto_hide", int(cfg.get("auto_hide_ms", 4500)) // 1000),
                         ("word_card", int(cfg.get("word_card_timeout", 12))),
                         ("max_chars", self._max_chars()),
                         ("short_max", self._short_max())):
            set_window_text(self.ctl[key], str(val))

    def _get_text(self, key):
        return get_window_text(self.ctl[key]).strip()

    def _to_int(self, key, default, lo, hi):
        try:
            v = int(self._get_text(key) or default)
        except Exception:
            v = default
        return max(lo, min(hi, v))

    def _settings_save(self):
        cfg = self.cfg
        notes = []
        chk = lambda key: 1 if user32.SendMessageW(self.ctl[key], BM_GETCHECK, 0, 0) == 1 else 0

        def clamp(key, default, lo, hi, label):
            raw = self._get_text(key)
            try:
                v = int(raw)
            except Exception:
                notes.append("%s输入无效，已用默认值 %d" % (label, default))
                return default
            cv = max(lo, min(hi, v))
            if cv != v:
                notes.append("%s超出范围，已自动调整为 %d" % (label, cv))
            return cv

        cfg["enabled"] = bool(chk("enabled"))
        cfg["trigger_double_click"] = bool(chk("dblclick"))
        cfg["show_original"] = bool(chk("show_original"))
        cfg["direction"] = ["auto", "zh2en", "en2zh"][
            next((i for i, h in enumerate(self.ctl["dir"])
                  if user32.SendMessageW(h, BM_GETCHECK, 0, 0) == 1), 0)]
        ei = next((i for i, h in enumerate(self.ctl["eng"])
                   if user32.SendMessageW(h, BM_GETCHECK, 0, 0) == 1), 3)
        cfg["providers"] = [["local"], ["local", "bing", "mymemory"],
                            ["bing", "mymemory", "google"],
                            ["hybrid", "local", "bing", "mymemory"]][ei]
        cfg["live_translate"] = bool(chk("live"))
        cfg["clipboard_fallback"] = bool(chk("clip_fallback"))
        cfg["font_size"] = clamp("font_size", 16, 12, 24, "字号")
        cfg["max_width"] = clamp("max_width", 420, 280, 640, "最大宽度")
        cfg["auto_hide_ms"] = clamp("auto_hide", 5, 2, 15, "停留时间") * 1000
        cfg["word_card_timeout"] = clamp("word_card", 12, 0, 120, "单词卡自动关闭")
        max_chars = clamp("max_chars", 300, 50, 5000, "选区长度上限")
        short_max = clamp("short_max", 24, 4, 300, "短词上限")
        if short_max >= max_chars:
            short_max = max(4, max_chars - 1)
            notes.append("短词上限需小于选区长度上限，已自动改为 %d" % short_max)
        cfg["max_chars"] = max_chars
        cfg["short_max"] = short_max
        # 最后再过一遍防呆校正，保证写进文件和内存的都是合法值
        cfg.update(sanitize_cfg(cfg))
        save_cfg(cfg)

        want_auto = bool(chk("autostart"))
        if want_auto != is_autostart():
            set_autostart(want_auto)

        if not cfg["enabled"]:
            self.hide_overlay()
        user32.ShowWindow(self.hwnd_set, SW_HIDE)
        msg = "设置已保存，立即生效"
        if notes:
            msg += "；" + "；".join(notes)
            log("settings adjusted: " + "；".join(notes))
        self.notify(msg)

    def _settings_reset(self):
        clean = sanitize_cfg(dict(DEFAULT_CFG))
        self.cfg.clear()
        self.cfg.update(clean)
        save_cfg(self.cfg)
        self._fill_settings()
        self.notify("已恢复默认设置")

    def _settings_proc(self, hwnd, msg, wp, lp):
        try:
            if msg == WM_COMMAND:
                cid = wp & 0xFFFF
                if (wp >> 16) & 0xFFFF == 0:
                    if cid == 1:
                        self._settings_save()
                        return 0
                    if cid == 2:
                        user32.ShowWindow(hwnd, SW_HIDE)
                        return 0
                    if cid == 3:
                        self._settings_reset()
                        return 0
                    if cid == 4:
                        self._create_desktop_shortcut(True, hwnd)
                        return 0
            if msg == WM_CTLCOLORSTATIC and self.wm_label and self.wm_brush:
                wm_hwnd = self.wm_label.value if hasattr(self.wm_label, "value") else self.wm_label
                if (lp or 0) == (wm_hwnd or 0):
                    gdi32.SetBkMode(hptr(wp), 1)  # TRANSPARENT
                    gdi32.SetTextColor(hptr(wp), WATERMARK_COLOR)
                    return self.wm_brush
            if msg == WM_CLOSE:
                user32.ShowWindow(hwnd, SW_HIDE)
                return 0
        except Exception as e:
            log("settings proc err %r" % e)
        return user32.DefWindowProcW(hwnd, msg, wp, lp)

    def _create_desktop_shortcut(self, interactive=False, owner=None):
        ok, info = create_shortcut()
        if interactive:
            user32.MessageBoxW(owner or self.hwnd_main,
                               ("已创建桌面快捷方式：\n%s" % info) if ok else
                               ("创建失败：%s\n\n可以手动右键 划词翻译.exe → 发送到 → 桌面快捷方式。" % info),
                               APP_TITLE, MB_OK | (MB_ICONINFORMATION if ok else MB_ICONWARNING))
        else:
            self.notify("已创建桌面快捷方式" if ok else "创建快捷方式失败，可手动创建")
        return ok

    # -------------------------------------------------- 生命周期
    def quit(self):
        self.hide_overlay()
        self.remove_tray()
        if self.hook:
            user32.UnhookWindowsHookEx(self.hook)
        if self.renderer:
            self.renderer.close()
        user32.DestroyWindow(self.hwnd_overlay)
        user32.PostQuitMessage(0)

    def _prewarm(self):
        order = self.translator.order()
        if "local" in order:
            try:
                t0 = time.time()
                ms = self.translator.engines["local"].warm("zh2en")
                log("local zh-en warm %.0fms (total %.0fms)" % (ms, (time.time() - t0) * 1000))
            except Exception as e:
                log("local warm fail %r" % e)
        if "bing" in order:
            try:
                eng = self.translator.engines.get("bing")
                if eng:
                    eng._refresh()
                    log("bing token prewarmed")
            except Exception as e:
                log("prewarm fail %r" % e)

    def _prewarm_uia(self):
        t0 = time.time()
        if _uia_auto is None:
            log("uia unavailable: %r (clipboard_fallback=%s)" % (
                _UIA_IMPORT_ERR, bool(self.cfg.get("clipboard_fallback"))))
            return
        try:
            st, txt = self.uia_reader.request(1.2)
            log("uia warm %.0fms status=%s chars=%d" % (
                (time.time() - t0) * 1000, st, len(txt or "")))
        except Exception as e:
            log("uia warm err %r" % e)

    def _demo_loop(self):
        time.sleep(1.2)
        while self.demo_words:
            self.demo_word = self.demo_words.pop(0)
            user32.PostMessageW(self.hwnd_main, WM_DEMO_CARD, 0, 0)
            time.sleep(3.5)

    def run(self):
        self.taskbar_created = user32.RegisterWindowMessageW("TaskbarCreated")
        self.create_windows()
        self.add_tray()
        self.install_hook()
        self._start_web_card()
        user32.RegisterHotKey(self.hwnd_main, 1, MOD_CONTROL | MOD_ALT, VK_T)
        user32.RegisterHotKey(self.hwnd_main, 2, MOD_CONTROL | MOD_ALT, VK_C)
        log("started v%s pid=%d" % (VERSION, self.pid))
        # 预热 Bing 令牌，让第一次划词更快
        threading.Thread(target=self._prewarm, daemon=True).start()
        # 预热 UI Automation 取词线程（不碰剪贴板），第一次划词不用等初始化
        threading.Thread(target=self._prewarm_uia, daemon=True).start()
        self.notify("已启动，在任意软件里拖选文字，松手即翻译", "划词翻译已就绪")
        if getattr(self, "open_settings_on_start", False):
            self.open_settings()
        if getattr(self, "demo_words", None):
            threading.Thread(target=self._demo_loop, daemon=True).start()
        msg = MSG()
        while True:
            # 自己泵消息 + 9ms 超时：滚动动画按真实时间推进，
            # 不依赖 WM_TIMER（系统定时器实际会抖到 16~30ms，滚起来就一顿一顿）
            while user32.PeekMessageW(ctypes.byref(msg), None, 0, 0, PM_REMOVE):
                if msg.message == WM_QUIT:
                    return
                user32.TranslateMessage(ctypes.byref(msg))
                user32.DispatchMessageW(ctypes.byref(msg))
            self.tick_scroll()
            # 动画在跑时短等（配合 1ms 定时器精度，一帧约 8~9ms），空闲时拉长等待
            wait = 4 if getattr(self, "card_scroll_anim", False) else 60
            user32.MsgWaitForMultipleObjects(0, None, 0, wait, QS_ALLINPUT)

    def tick_scroll(self):
        if not getattr(self, "card_scroll_anim", False):
            return
        now = time.perf_counter()
        if now - getattr(self, "_last_scroll_tick", 0.0) < 0.008:
            return
        self._last_scroll_tick = now
        try:
            self._card_anim_step()
            self._vsync()
        except Exception as e:
            log("tick scroll err %r" % e)

    def _vsync(self):
        """等一次桌面合成（约一帧），让位图搬移和屏幕刷新对齐；没有 DWM 就跳过。"""
        f = getattr(self, "_dwmflush", None)
        if f is None:
            try:
                f = ctypes.windll.dwmapi.DwmFlush
            except Exception:
                f = False
            self._dwmflush = f
        if not f:
            return
        try:
            f()
        except Exception:
            self._dwmflush = False


def set_dpi_aware():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(PROCESS_PER_MONITOR_DPI_AWARE)
    except Exception:
        try:
            user32.SetProcessDPIAware()
        except Exception:
            pass


def cli_test(text, mode="auto"):
    cfg = load_cfg()
    tr = Translator(cfg)
    d = detect_dir(text, mode)
    t0 = time.time()
    out, eng = tr.run(text, d)
    lines = ["dir=%s engine=%s %.0fms" % (d, eng, (time.time() - t0) * 1000), out]
    for line in lines:
        # 打包后的窗口程序没有控制台，结果同时写进日志，方便用 --test 自检
        try:
            print(line)
        except Exception:
            pass
        try:
            log(line)
        except Exception:
            pass


def wake_existing():
    """已有实例在跑：让它把设置窗口弹出来，而不是静默退出。"""
    for _ in range(20):
        hwnd = user32.FindWindowW(MAIN_CLASS, None)
        if hwnd:
            user32.PostMessageW(hwnd, WM_SHOW_SETTINGS, 0, 0)
            return True
        time.sleep(0.1)
    user32.MessageBoxW(
        None,
        "划词翻译已经在运行了，但在托盘里没找到它。\n\n"
        "可以看屏幕右下角「隐藏的图标」里有没有蓝色「译」图标；\n"
        "如果确实没有，请在任务管理器结束「划词翻译」，再重新打开。",
        APP_TITLE, MB_OK | MB_ICONINFORMATION)
    return False


def main():
    if len(sys.argv) > 2 and sys.argv[1] == "--test":
        cli_test(" ".join(sys.argv[2:]))
        return
    if len(sys.argv) > 3 and sys.argv[1] == "--dir":
        cli_test(" ".join(sys.argv[3:]), sys.argv[2])
        return
    if "--shortcut" in sys.argv[1:]:
        ok, info = create_shortcut()
        print("shortcut:", ok, info)
        return

    kernel32.CreateMutexW(None, False, "Local\\MouseTranslate_SingleInstance")
    if ctypes.get_last_error() == 183:
        wake_existing()
        return

    set_dpi_aware()
    app = App()
    app.open_settings_on_start = "--settings" in sys.argv[1:]
    for a in sys.argv[1:]:
        if a.startswith("--card="):
            app.demo_words = [w for w in a.split("=", 1)[1].split(",") if w]
    try:
        app.run()
    except Exception as e:
        log("fatal %r" % e)
        raise


if __name__ == "__main__":
    main()






