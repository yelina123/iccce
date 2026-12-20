#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
极简 PPT 原生墨迹批注小工具（Windows + Microsoft PowerPoint 桌面版）

设计目标
--------
1. 平时完全静默：无托盘、无悬浮窗、无弹窗、无控制台（用 pythonw 或打包后的 exe 启动）。
2. 检测到 PowerPoint 进入“全屏放映”时，才在放映所在屏幕底部中央显示一条极简工具栏。
3. 书写使用 PowerPoint 自己的原生墨迹：只切换 SlideShowView.PointerType / PointerColor，
   不在屏幕上叠加任何透明画板，因此退出放映时可以“保留墨迹”成为真正的幻灯片对象。
4. 退出放映时，自动点击 PowerPoint 的“保留墨迹”确认框。
5. 工具栏按钮：指针 / 画笔 / 橡皮 / 清除本页墨迹 / 颜色 / 上一页 / 页码 / 下一页。

运行环境：Windows 10/11，Microsoft PowerPoint 2016 及以上桌面版，Python 3.9+，pywin32。
"""

from __future__ import annotations

import ctypes
import logging
import os
import queue
import re
import sys
import threading
import time
from dataclasses import dataclass
from logging.handlers import RotatingFileHandler
from typing import List, Optional, Sequence, Tuple

try:  # 仅 Windows + pywin32 环境可用；非 Windows 下允许导入以便做纯逻辑测试
    import pythoncom
    import win32com.client
    import win32gui
    import win32process

    HAS_WIN32 = True
except Exception:  # pragma: no cover - 非 Windows 环境
    pythoncom = None  # type: ignore[assignment]
    win32com = None  # type: ignore[assignment]
    win32gui = None  # type: ignore[assignment]
    win32process = None  # type: ignore[assignment]
    HAS_WIN32 = False

APP_NAME = "PptInkTool"
__version__ = "1.0.0"
MUTEX_NAME = r"Local\PptInkTool.SingleInstance"
LOG_DIR_NAME = "PptInkTool"
LOG_FILE_NAME = "ppt_ink_tool.log"

# ---------------------------------------------------------------------------
# 可按需修改的配置
# ---------------------------------------------------------------------------

# 进入全屏放映时是否自动切到原生画笔（红色画笔）。设为 False 则只显示工具栏，不动指针。
AUTO_PEN_ON_SHOW = True

# 可用画笔颜色：(R, G, B, 名称)。点击工具栏上的颜色圆点会按顺序循环切换。
PEN_COLORS: Tuple[Tuple[int, int, int, str], ...] = (
    (255, 59, 48, "红"),
    (10, 132, 255, "蓝"),
    (48, 209, 88, "绿"),
    (255, 214, 10, "黄"),
)

# 工具栏距离放映屏幕底边的距离（像素）
TOOLBAR_BOTTOM_MARGIN = 34

# 轮询间隔（秒）：不在放映时慢一些，放映中快一些，保证翻页/页码及时刷新
POLL_IDLE_SEC = 0.7
POLL_SHOW_SEC = 0.3

# 扫描“保留墨迹”对话框的间隔（秒）
DIALOG_SCAN_SEC = 0.15

# ---------------------------------------------------------------------------
# PowerPoint 常量（PpSlideShowPointerType）
# ---------------------------------------------------------------------------

PP_POINTER_NONE = 0
PP_POINTER_ARROW = 1
PP_POINTER_PEN = 2
PP_POINTER_ALWAYS_HIDDEN = 3
PP_POINTER_AUTO_ARROW = 4
PP_POINTER_ERASER = 5

log = logging.getLogger("ppt_ink_tool")


# ---------------------------------------------------------------------------
# 数据结构
# ---------------------------------------------------------------------------


@dataclass
class ShowState:
    """工具栏需要展示的一次放映快照。"""

    visible: bool = False
    hwnd: int = 0            # 全屏放映窗口句柄，用于确定所在显示器
    slide_index: int = 0
    slide_count: int = 0
    pointer_type: Optional[int] = None


# ---------------------------------------------------------------------------
# 纯逻辑工具函数（不依赖 Windows，便于单元测试）
# ---------------------------------------------------------------------------


def rgb_to_ole(r: int, g: int, b: int) -> int:
    """把 (r, g, b) 转成 VBA RGB() 使用的整数值（低字节红、次字节绿、高字节蓝）。"""
    return (int(r) & 0xFF) | ((int(g) & 0xFF) << 8) | ((int(b) & 0xFF) << 16)


def normalize_button_label(text: str) -> str:
    """去掉快捷键标记 &、括号中的助记符后缀与省略号，得到按钮的纯文字。"""
    t = (text or "").replace("&", "").strip()
    t = re.sub(r"[（(][^（）()]*[）)]", "", t).strip()
    t = re.sub(r"(\.\.\.|…)+$", "", t).strip()
    return t


def _mentions_ink(text: str) -> bool:
    return bool(
        re.search(r"墨迹|墨跡|\bink\b|インク|잉크", text or "", re.IGNORECASE)
    )


_KEEP_LABELS = {
    "保留",
    "保留墨迹",
    "保留墨跡",
    "keep",
    "keep ink",
    "yes",
    "是",
    "保持",
    "保持する",
    "유지",
    "예",
}
_DISCARD_HINTS = (
    "不保留",
    "放弃",
    "捨棄",
    "舍弃",
    "discard",
    "don't",
    "do not",
    "否",
    "cancel",
    "取消",
    "破棄",
    "放棄",
    "いいえ",
    "취소",
    "아니요",
)


def find_keep_button(
    title: str,
    texts: Sequence[str],
    buttons: Sequence[Tuple[int, str, str]],
) -> Optional[int]:
    """
    在“是否保留墨迹”对话框中找出“保留”按钮的句柄。

    title:   对话框标题
    texts:   对话框中所有可见文字（含正文、复选框等）
    buttons: [(子窗口句柄, 按钮文字, 窗口类名), ...]

    识别策略：整个对话框的文字中必须出现“墨迹 / 墨跡 / ink”，并且按钮文字是
    “保留 / 保留墨迹 / Keep / Keep Ink / 是 / Yes”之一；带“不保留 / 放弃 / Discard / 否”的按钮不点。
    """
    blob = " ".join([title or ""] + [str(t) for t in texts if t])
    if not _mentions_ink(blob):
        return None

    for item in buttons or ():
        if len(item) < 2:
            continue
        hwnd, label = int(item[0]), str(item[1] or "")
        raw_low = label.replace("&", "").lower()
        if any(bad.lower() in raw_low for bad in _DISCARD_HINTS):
            continue
        norm = normalize_button_label(label)
        low = norm.lower()
        if norm in _KEEP_LABELS or low in _KEEP_LABELS or norm.startswith("保留"):
            return hwnd
    return None


def compute_toolbar_position(
    monitor_rect: Tuple[int, int, int, int],
    width: int,
    height: int,
    bottom_margin: int = TOOLBAR_BOTTOM_MARGIN,
) -> Tuple[int, int]:
    """根据显示器矩形 (left, top, right, bottom) 计算工具栏左上角坐标（底部水平居中）。"""
    left, top, right, bottom = monitor_rect
    x = left + max(0, (right - left - width) // 2)
    y = bottom - height - bottom_margin
    if y < top:
        y = top
    return int(x), int(y)


# ---------------------------------------------------------------------------
# 日志
# ---------------------------------------------------------------------------


def default_log_path() -> str:
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(base, LOG_DIR_NAME, LOG_FILE_NAME)


def setup_logging() -> Optional[str]:
    """把日志写到 %LOCALAPPDATA%\\PptInkTool\\ppt_ink_tool.log（pythonw 下没有控制台）。"""
    try:
        path = default_log_path()
        os.makedirs(os.path.dirname(path), exist_ok=True)
        handler = RotatingFileHandler(
            path, maxBytes=256 * 1024, backupCount=1, encoding="utf-8"
        )
        handler.setFormatter(
            logging.Formatter("%(asctime)s %(levelname)s [%(threadName)s] %(message)s")
        )
        root_logger = logging.getLogger()
        root_logger.setLevel(logging.INFO)
        root_logger.addHandler(handler)
        return path
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Win32 / ctypes 辅助
# ---------------------------------------------------------------------------


class _RECT(ctypes.Structure):
    _fields_ = [
        ("left", ctypes.c_long),
        ("top", ctypes.c_long),
        ("right", ctypes.c_long),
        ("bottom", ctypes.c_long),
    ]


class _MONITORINFO(ctypes.Structure):
    _fields_ = [
        ("cbSize", ctypes.c_ulong),
        ("rcMonitor", _RECT),
        ("rcWork", _RECT),
        ("dwFlags", ctypes.c_ulong),
    ]


GWL_EXSTYLE = -20
WS_EX_TOPMOST = 0x00000008
WS_EX_TOOLWINDOW = 0x00000080
WS_EX_NOACTIVATE = 0x08000000

SWP_NOSIZE = 0x0001
SWP_NOMOVE = 0x0002
SWP_NOACTIVATE = 0x0010
SWP_SHOWWINDOW = 0x0040

SW_SHOWNOACTIVATE = 4
MONITOR_DEFAULTTONEAREST = 2
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
ERROR_ALREADY_EXISTS = 183

BM_CLICK = 0x00F5
WM_LBUTTONDOWN = 0x0201
WM_LBUTTONUP = 0x0202
MK_LBUTTON = 0x0001

_USER32 = None
_KERNEL32 = None


def _get_user32():
    global _USER32
    if _USER32 is None:
        u = ctypes.WinDLL("user32", use_last_error=True)
        # 64 位用 ...PtrW，32 位退回到 ...LongW
        if hasattr(u, "GetWindowLongPtrW"):
            u.GetWindowLongPtrW.restype = ctypes.c_ssize_t
            u.GetWindowLongPtrW.argtypes = [ctypes.c_void_p, ctypes.c_int]
            u.SetWindowLongPtrW.restype = ctypes.c_ssize_t
            u.SetWindowLongPtrW.argtypes = [
                ctypes.c_void_p,
                ctypes.c_int,
                ctypes.c_ssize_t,
            ]
        u.GetWindowLongW.restype = ctypes.c_long
        u.GetWindowLongW.argtypes = [ctypes.c_void_p, ctypes.c_int]
        u.SetWindowLongW.restype = ctypes.c_long
        u.SetWindowLongW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_long]
        u.SetWindowPos.restype = ctypes.c_int
        u.SetWindowPos.argtypes = [
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_uint,
        ]
        u.ShowWindow.restype = ctypes.c_int
        u.ShowWindow.argtypes = [ctypes.c_void_p, ctypes.c_int]
        u.MonitorFromWindow.restype = ctypes.c_void_p
        u.MonitorFromWindow.argtypes = [ctypes.c_void_p, ctypes.c_uint]
        u.GetMonitorInfoW.restype = ctypes.c_int
        u.GetMonitorInfoW.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        u.GetSystemMetrics.restype = ctypes.c_int
        u.GetSystemMetrics.argtypes = [ctypes.c_int]
        _USER32 = u
    return _USER32


def _get_kernel32():
    global _KERNEL32
    if _KERNEL32 is None:
        k = ctypes.WinDLL("kernel32", use_last_error=True)
        k.OpenProcess.restype = ctypes.c_void_p
        k.OpenProcess.argtypes = [ctypes.c_uint, ctypes.c_int, ctypes.c_uint]
        k.CloseHandle.restype = ctypes.c_int
        k.CloseHandle.argtypes = [ctypes.c_void_p]
        k.QueryFullProcessImageNameW.restype = ctypes.c_int
        k.QueryFullProcessImageNameW.argtypes = [
            ctypes.c_void_p,
            ctypes.c_uint,
            ctypes.c_wchar_p,
            ctypes.POINTER(ctypes.c_uint),
        ]
        k.CreateMutexW.restype = ctypes.c_void_p
        k.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_wchar_p]
        _KERNEL32 = k
    return _KERNEL32


def _get_window_long(hwnd: int, index: int) -> int:
    u = _get_user32()
    fn = getattr(u, "GetWindowLongPtrW", None) or u.GetWindowLongW
    return int(fn(hwnd, index))


def _set_window_long(hwnd: int, index: int, value: int) -> None:
    u = _get_user32()
    fn = getattr(u, "SetWindowLongPtrW", None) or u.SetWindowLongW
    fn(hwnd, index, value)


def apply_no_activate_style(hwnd: int) -> None:
    """给工具栏窗口加上“不抢焦点、不进 Alt+Tab、始终置顶”的扩展样式。"""
    if not hwnd:
        return
    ex = _get_window_long(hwnd, GWL_EXSTYLE)
    ex |= WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TOPMOST
    _set_window_long(hwnd, GWL_EXSTYLE, ex)


def monitor_rect_for_window(hwnd: int) -> Tuple[int, int, int, int]:
    """返回窗口所在显示器的矩形 (left, top, right, bottom)（物理像素）。"""
    u = _get_user32()
    hmon = u.MonitorFromWindow(ctypes.c_void_p(hwnd) if hwnd else None, MONITOR_DEFAULTTONEAREST)
    if not hmon:
        hmon = u.MonitorFromWindow(None, MONITOR_DEFAULTTONEAREST)
    if hmon:
        info = _MONITORINFO()
        info.cbSize = ctypes.sizeof(_MONITORINFO)
        if u.GetMonitorInfoW(ctypes.c_void_p(hmon), ctypes.byref(info)):
            r = info.rcMonitor
            return (int(r.left), int(r.top), int(r.right), int(r.bottom))
    return (0, 0, int(u.GetSystemMetrics(0)), int(u.GetSystemMetrics(1)))


def process_image_name(pid: int) -> str:
    """返回进程可执行文件名（如 POWERPNT.EXE）；失败返回空串。"""
    if not pid:
        return ""
    k = _get_kernel32()
    handle = k.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, int(pid))
    if not handle:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(1024)
        size = ctypes.c_uint(1024)
        if k.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)):
            return os.path.basename(buf.value)
        return ""
    finally:
        k.CloseHandle(handle)


def acquire_single_instance():
    """创建命名互斥体；已有实例时返回 None。返回的句柄需要一直持有到进程结束。"""
    if not HAS_WIN32:
        return None
    k = _get_kernel32()
    handle = k.CreateMutexW(None, 0, MUTEX_NAME)
    err = ctypes.get_last_error()
    if not handle:
        return None
    if err == ERROR_ALREADY_EXISTS:
        k.CloseHandle(handle)
        return None
    return handle


def enable_dpi_awareness() -> None:
    """避免高 DPI 缩放下工具栏模糊 / 定位偏移。"""
    if not HAS_WIN32:
        return
    try:
        # PER_MONITOR_AWARE_V2 = -4（Win10 1703+）
        if ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4)):
            return
    except Exception:
        pass
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
        return
    except Exception:
        pass
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


# ---------------------------------------------------------------------------
# PowerPoint COM 交互（只在工作线程里调用）
# ---------------------------------------------------------------------------


def get_active_powerpoint():
    """附着到用户已经打开的 PowerPoint；没有运行则返回 None（绝不主动启动 PowerPoint）。"""
    if not HAS_WIN32:
        return None
    try:
        # 先用主窗口类名快速判断 PowerPoint 是否在运行，避免未运行时反复触发 COM 异常
        if not win32gui.FindWindow("PPTFrameClass", None):
            return None
    except Exception:
        pass
    try:
        # 每次现取现放，不长期持有 Application 引用，避免用户关闭 PowerPoint 后进程残留。
        return win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception:
        return None


def apply_pointer(view, pointer_type: int, color_index: Optional[int] = None) -> None:
    """通过 COM 切换 PowerPoint 原生指针；color_index 不为 None 时同时设置墨迹颜色。"""
    if color_index is not None:
        r, g, b, _name = PEN_COLORS[color_index % len(PEN_COLORS)]
        try:
            view.PointerColor.RGB = rgb_to_ole(r, g, b)
        except Exception:
            log.exception("设置墨迹颜色失败")
    try:
        view.PointerType = pointer_type
    except Exception:
        log.exception("设置指针类型失败：%s", pointer_type)


class PptWorker(threading.Thread):
    """后台线程：轮询放映状态，执行工具栏命令，并把状态放进队列交给 Tk 主线程。"""

    def __init__(self, out_queue: "queue.Queue[Optional[ShowState]]"):
        super().__init__(name="ppt-com-worker", daemon=True)
        self.out = out_queue
        self._cmds: "queue.Queue[Tuple[str, object]]" = queue.Queue()
        self._wake = threading.Event()
        self._stop = threading.Event()
        self._was_visible = False
        self._color_index = 0
        self._last_ok = time.monotonic()
        self._last_err_log = 0.0

    # -- 对外接口 ---------------------------------------------------------
    def submit(self, cmd: str, arg: object = None) -> None:
        self._cmds.put((cmd, arg))
        self._wake.set()

    def stop(self) -> None:
        self._stop.set()
        self._wake.set()

    # -- 主循环 -----------------------------------------------------------
    def run(self) -> None:
        try:
            pythoncom.CoInitialize()
        except Exception:
            log.exception("COM 初始化失败")
            return
        try:
            while not self._stop.is_set():
                try:
                    self._drain_commands()
                except Exception:
                    log.exception("执行批注命令失败")

                state: Optional[ShowState] = None
                probe_ok = False
                try:
                    _app, win, view = self._get_show()
                    if win is None:
                        state = None
                        probe_ok = True
                    else:
                        if not self._was_visible and view is not None:
                            self._on_show_started(view)
                        state = self._snapshot(win, view)
                        probe_ok = True
                except Exception as exc:
                    self._log_throttled("探测放映状态失败：%s", exc)

                if probe_ok:
                    self._last_ok = time.monotonic()
                    self._publish(state)
                elif self._was_visible and time.monotonic() - self._last_ok > 1.5:
                    # PowerPoint 正忙/正在退出，长时间拿不到状态就按“已退出放映”处理，避免工具栏残留
                    self._publish(None)

                self._wake.wait(POLL_SHOW_SEC if self._was_visible else POLL_IDLE_SEC)
                self._wake.clear()
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    # -- 内部方法 ---------------------------------------------------------
    def _log_throttled(self, msg: str, *args: object) -> None:
        now = time.monotonic()
        if now - self._last_err_log > 5.0:
            self._last_err_log = now
            log.error(msg, *args)

    def _drain_commands(self) -> None:
        while True:
            try:
                cmd, arg = self._cmds.get_nowait()
            except queue.Empty:
                break
            self._handle_command(cmd, arg)

    def _get_show(self):
        """返回 (app, slideshow_window, view)。只接受 IsFullScreen 的放映窗口。"""
        app = get_active_powerpoint()
        if app is None:
            return None, None, None
        windows = app.SlideShowWindows
        try:
            count = int(windows.Count)
        except Exception:
            count = 0
        for i in range(1, count + 1):
            try:
                win = windows.Item(i)
            except Exception:
                continue
            try:
                if not bool(win.IsFullScreen):
                    continue
            except Exception:
                # 个别版本/演示者视图下读不到该属性，按全屏处理
                pass
            try:
                view = win.View
            except Exception:
                view = None
            return app, win, view
        return app, None, None

    def _snapshot(self, win, view) -> ShowState:
        state = ShowState(visible=True)
        try:
            state.hwnd = int(win.HWND)
        except Exception:
            state.hwnd = 0
        if view is not None:
            try:
                state.slide_index = int(view.Slide.SlideIndex)
            except Exception:
                pass
            try:
                state.pointer_type = int(view.PointerType)
            except Exception:
                state.pointer_type = None
        try:
            state.slide_count = int(win.Presentation.Slides.Count)
        except Exception:
            pass
        return state

    def _publish(self, state: Optional[ShowState]) -> None:
        if state is None:
            if self._was_visible:
                self._was_visible = False
                self.out.put(None)
                log.info("放映结束，隐藏工具栏")
            return
        first = not self._was_visible
        self._was_visible = True
        self.out.put(state)
        if first:
            log.info(
                "检测到全屏放映：hwnd=%s，共 %s 页", state.hwnd, state.slide_count
            )

    def _on_show_started(self, view) -> None:
        if AUTO_PEN_ON_SHOW:
            apply_pointer(view, PP_POINTER_PEN, self._color_index)
            log.info("进入放映，自动切换为原生画笔")

    def _handle_command(self, cmd: str, arg: object) -> None:
        _app, win, view = self._get_show()
        if win is None or view is None:
            return
        log.info("工具栏命令：%s %r", cmd, arg)

        if cmd == "pointer":
            apply_pointer(view, PP_POINTER_ARROW)

        elif cmd == "pen":
            apply_pointer(view, PP_POINTER_PEN, self._color_index)

        elif cmd == "eraser":
            apply_pointer(view, PP_POINTER_ERASER)

        elif cmd == "color":
            if isinstance(arg, int):
                self._color_index = arg % len(PEN_COLORS)
            apply_pointer(view, PP_POINTER_PEN, self._color_index)

        elif cmd == "clear":
            try:
                view.EraseDrawing()
            except Exception:
                log.exception("清除本页墨迹失败")

        elif cmd in ("prev", "next"):
            prev_pointer: Optional[int] = None
            try:
                prev_pointer = int(view.PointerType)
            except Exception:
                prev_pointer = None
            try:
                if cmd == "next":
                    view.Next()
                else:
                    view.Previous()
            except Exception:
                log.exception("翻页失败：%s", cmd)
                return
            # 翻页后有些 PowerPoint 版本会把指针重置为箭头；如果是画笔/橡皮则恢复
            if prev_pointer in (PP_POINTER_PEN, PP_POINTER_ERASER):
                time.sleep(0.15)
                try:
                    _app2, win2, view2 = self._get_show()
                    if win2 is not None and view2 is not None:
                        view2.PointerType = prev_pointer
                except Exception:
                    log.debug("翻页后恢复指针类型失败", exc_info=True)


# ---------------------------------------------------------------------------
# “保留墨迹”对话框监视线程（纯 Win32，不依赖 COM）
# ---------------------------------------------------------------------------


class InkDialogWatcher(threading.Thread):
    """后台扫描 PowerPoint 进程的顶层对话框；一旦出现“保留墨迹”确认框就点击“保留”。"""

    def __init__(self, stop_event: threading.Event):
        super().__init__(name="ink-dialog-watcher", daemon=True)
        self._stop_event = stop_event
        self._pid_cache: dict[int, Tuple[float, bool]] = {}
        self._last_click_key = (0, 0)
        self._last_click_time = 0.0

    def run(self) -> None:
        if not HAS_WIN32:
            return
        while not self._stop_event.is_set():
            try:
                self._scan_once()
            except Exception:
                log.debug("扫描墨迹对话框出错", exc_info=True)
            self._stop_event.wait(DIALOG_SCAN_SEC)

    def _is_powerpnt(self, pid: int) -> bool:
        now = time.monotonic()
        hit = self._pid_cache.get(pid)
        if hit is not None and now - hit[0] < 15.0:
            return hit[1]
        name = process_image_name(pid).lower()
        ok = name == "powerpnt.exe"
        if len(self._pid_cache) > 96:
            self._pid_cache.clear()
        self._pid_cache[pid] = (now, ok)
        return ok

    def _scan_once(self) -> None:
        hwnds: List[int] = []

        def _enum(hwnd, _extra):
            hwnds.append(hwnd)
            return True

        win32gui.EnumWindows(_enum, None)
        for hwnd in hwnds:
            try:
                if not win32gui.IsWindowVisible(hwnd):
                    continue
                cls = win32gui.GetClassName(hwnd) or ""
                if cls == "PPTFrameClass":  # PowerPoint 主窗口
                    continue
                _tid, pid = win32process.GetWindowThreadProcessId(hwnd)
                if not pid or not self._is_powerpnt(int(pid)):
                    continue
                self._inspect_window(hwnd)
            except Exception:
                continue

    def _inspect_window(self, hwnd: int) -> None:
        title = win32gui.GetWindowText(hwnd) or ""
        texts: List[str] = []
        buttons: List[Tuple[int, str, str]] = []

        def _child(ch, _extra):
            try:
                if not win32gui.IsWindowVisible(ch):
                    return True
                txt = win32gui.GetWindowText(ch) or ""
                if not txt:
                    return True
                texts.append(txt)
                buttons.append((int(ch), txt, win32gui.GetClassName(ch) or ""))
            except Exception:
                pass
            return True

        win32gui.EnumChildWindows(hwnd, _child, None)
        btn = find_keep_button(title, texts, buttons)
        if not btn:
            return

        now = time.monotonic()
        key = (hwnd, btn)
        if key == self._last_click_key and now - self._last_click_time < 1.0:
            return
        self._last_click_key, self._last_click_time = key, now

        try:
            if not win32gui.IsWindowEnabled(btn):
                return
            btn_cls = (win32gui.GetClassName(btn) or "").lower()
            if "button" in btn_cls:
                win32gui.PostMessage(btn, BM_CLICK, 0, 0)
            else:
                # 极少数自绘控件不响应 BM_CLICK，改为在控件中心模拟一次左键点击
                left, top, right, bottom = win32gui.GetClientRect(btn)
                x, y = max(0, (right - left) // 2), max(0, (bottom - top) // 2)
                lparam = (y << 16) | (x & 0xFFFF)
                win32gui.PostMessage(btn, WM_LBUTTONDOWN, MK_LBUTTON, lparam)
                win32gui.PostMessage(btn, WM_LBUTTONUP, 0, lparam)
            log.info(
                "检测到墨迹确认框，已自动点击“保留”：窗口标题=%r，按钮类=%s，按钮句柄=%s",
                title,
                btn_cls,
                btn,
            )
        except Exception:
            log.exception("点击“保留墨迹”按钮失败")


# ---------------------------------------------------------------------------
# 工具栏界面（Tk）
# ---------------------------------------------------------------------------

PILL_BG = "#1C1C1E"
PILL_BORDER = "#3A3A3C"
BTN_ACTIVE = "#FF453A"
TEXT_DIM = "#E5E5EA"
TEXT_ACTIVE = "#FFFFFF"
TRANSPARENT_KEY = "#010203"


def _round_rect(canvas, x1, y1, x2, y2, r, **kwargs):
    """在 Canvas 上画一个圆角矩形（用平滑多边形近似）。"""
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    pts = [
        x1 + r, y1,
        x2 - r, y1,
        x2, y1,
        x2, y1 + r,
        x2, y2 - r,
        x2, y2,
        x2 - r, y2,
        x1 + r, y2,
        x1, y2,
        x1, y2 - r,
        x1, y1 + r,
        x1, y1,
    ]
    return canvas.create_polygon(pts, smooth=True, splinesteps=18, **kwargs)


def _toplevel_hwnd(win) -> int:
    """获取 Tk Toplevel 的 Win32 外层窗口句柄。"""
    try:
        win.update_idletasks()
    except Exception:
        pass
    hwnd = 0
    try:
        frame = win.wm_frame()
        hwnd = int(frame, 16) if isinstance(frame, str) else int(frame)
    except Exception:
        hwnd = 0
    if not hwnd:
        try:
            # 只接受真正的顶层 wrapper；拿不到就返回 0，等窗口映射后再取
            child = win.winfo_id()
            parent = win32gui.GetParent(child) if win32gui else 0
            hwnd = int(parent) if parent else 0
        except Exception:
            hwnd = 0
    return hwnd


class ToolbarApp:
    """极简工具栏：平时隐藏，只在全屏放映时出现在放映屏幕底部中央。"""

    HEIGHT = 46
    PAD_X = 9
    BTN_TOP = 6
    BTN_HEIGHT = 34

    # (动作, 文字, 宽度, 右侧间距)
    SPEC = (
        ("pointer", "指针", 44, 2),
        ("pen", "画笔", 44, 2),
        ("eraser", "橡皮", 44, 2),
        ("clear", "清除", 52, 9),
        ("color", "", 30, 9),
        ("prev", "◀", 32, 2),
        ("page", "", 56, 2),
        ("next", "▶", 32, 0),
    )

    def __init__(self, root):
        import tkinter as tk
        import tkinter.font as tkfont

        self.tk = tk
        self.root = root
        root.withdraw()
        try:
            root.title(APP_NAME)
        except Exception:
            pass
        # pythonw 下没有 stderr：把 Tk 回调里的未捕获异常写进日志，避免静默失败
        try:
            root.report_callback_exception = lambda exc, val, tb: log.error(
                "Tk 回调异常", exc_info=(exc, val, tb)
            )
        except Exception:
            pass

        self.width = (
            2 * self.PAD_X
            + sum(item[2] for item in self.SPEC)
            + sum(item[3] for item in self.SPEC)
        )

        # ---- 工具栏窗口（先隐藏创建，之后只有放映时才显示） ----
        self.win = tk.Toplevel(root)
        self.win.withdraw()
        self.win.overrideredirect(True)
        self.win.title(APP_NAME)
        try:
            self.win.attributes("-topmost", True)
        except tk.TclError:
            pass
        self._transparent_ok = True
        try:
            self.win.attributes("-transparentcolor", TRANSPARENT_KEY)
        except tk.TclError:
            self._transparent_ok = False

        canvas_bg = TRANSPARENT_KEY if self._transparent_ok else PILL_BG
        self.canvas = tk.Canvas(
            self.win,
            width=self.width,
            height=self.HEIGHT,
            bg=canvas_bg,
            highlightthickness=0,
            bd=0,
        )
        self.canvas.pack()

        self._font = tkfont.Font(family="Microsoft YaHei UI", size=10)
        self._font_small = tkfont.Font(family="Microsoft YaHei UI", size=9)
        self._arrow_font = tkfont.Font(family="Segoe UI Symbol", size=10)

        # ---- 绘制界面 ----
        self._btn_rect: dict[str, int] = {}
        self._btn_text: dict[str, int] = {}
        self._active_action: Optional[str] = None
        self._page_str = ""
        self._color_index = 0

        _round_rect(
            self.canvas,
            1,
            1,
            self.width - 1,
            self.HEIGHT - 1,
            (self.HEIGHT - 2) // 2,
            fill=PILL_BG,
            outline=PILL_BORDER,
        )

        x = self.PAD_X
        cy = self.HEIGHT // 2
        for action, label, w, gap in self.SPEC:
            x1, x2 = x, x + w
            y1, y2 = self.BTN_TOP, self.BTN_TOP + self.BTN_HEIGHT
            rect = _round_rect(
                self.canvas,
                x1,
                y1,
                x2,
                y2,
                11,
                fill=PILL_BG,
                outline="",
                tags=(f"btn:{action}", "btn"),
            )
            self._btn_rect[action] = rect
            cx = (x1 + x2) / 2
            if action == "color":
                self._color_dot = self.canvas.create_oval(
                    cx - 6,
                    cy - 6,
                    cx + 6,
                    cy + 6,
                    fill=self._hex_color(0),
                    outline="#FFFFFF",
                    width=1.4,
                    tags=("btn:color", "btn"),
                )
            elif action == "page":
                self._page_text_id = self.canvas.create_text(
                    cx,
                    cy,
                    text="–/–",
                    fill=TEXT_DIM,
                    font=self._font_small,
                    tags=("btn:page", "btn"),
                )
            else:
                f = self._arrow_font if action in ("prev", "next") else self._font
                self._btn_text[action] = self.canvas.create_text(
                    cx,
                    cy,
                    text=label,
                    fill=TEXT_DIM,
                    font=f,
                    tags=(f"btn:{action}", "btn"),
                )
            x = x2 + gap

        self.canvas.configure(cursor="hand2")
        for action in [item[0] for item in self.SPEC]:
            if action == "page":
                continue
            tag = f"btn:{action}"
            self.canvas.tag_bind(
                tag, "<Button-1>", lambda _e, a=action: self._on_click(a)
            )

        # ---- 状态与后台线程 ----
        self.state_q: "queue.Queue[Optional[ShowState]]" = queue.Queue()
        self.worker = PptWorker(self.state_q)
        self._stop_event = threading.Event()
        self.watcher = InkDialogWatcher(self._stop_event)

        self.visible = False
        self._shown_hwnd = -1
        self._hwnd = 0
        self._topmost_x = 0
        self._topmost_y = 0
        self._last_topmost = 0.0

        # 关键是这一步：窗口尚未显示就先加上“不抢焦点”样式，之后显示时不会把幻灯片放映的焦点抢走
        try:
            self._hwnd = _toplevel_hwnd(self.win)
            apply_no_activate_style(self._hwnd)
        except Exception:
            log.exception("初始化工具栏窗口样式失败")

    # -- 小工具 -----------------------------------------------------------
    @staticmethod
    def _hex_color(index: int) -> str:
        r, g, b, _name = PEN_COLORS[index % len(PEN_COLORS)]
        return f"#{r:02X}{g:02X}{b:02X}"

    # -- 事件 -------------------------------------------------------------
    def _on_click(self, action: str) -> None:
        prev_fg = 0
        try:
            prev_fg = int(win32gui.GetForegroundWindow() or 0)
        except Exception:
            prev_fg = 0

        if action == "color":
            self._color_index = (self._color_index + 1) % len(PEN_COLORS)
            self.canvas.itemconfigure(self._color_dot, fill=self._hex_color(self._color_index))
            self.worker.submit("color", self._color_index)
        elif action in ("prev", "next"):
            self.worker.submit(action, None)
        elif action in ("pointer", "pen", "eraser", "clear"):
            self.worker.submit(action, None)

        # 兜底：万一工具栏意外成了前台窗口，立刻把焦点还给放映窗口，保证键盘（Esc、方向键）仍然作用于放映
        try:
            if prev_fg and self._hwnd and prev_fg == self._hwnd and self._shown_hwnd:
                win32gui.SetForegroundWindow(self._shown_hwnd)
        except Exception:
            pass

    # -- 主循环回调 -------------------------------------------------------
    def _tick(self) -> None:
        try:
            while True:
                state = self.state_q.get_nowait()
                self._apply_state(state)
        except queue.Empty:
            pass
        except Exception:
            log.exception("刷新工具栏状态失败")
        try:
            if self.visible:
                self._keep_on_top()
        except Exception:
            log.debug("维持工具栏置顶失败", exc_info=True)
        try:
            self.root.after(60, self._tick)
        except Exception:
            pass

    def _apply_state(self, state: Optional[ShowState]) -> None:
        if state is None:
            self._hide()
            return
        if not self.visible or state.hwnd != self._shown_hwnd:
            rect = monitor_rect_for_window(state.hwnd)
            x, y = compute_toolbar_position(rect, self.width, self.HEIGHT)
            self._show_at(x, y)
            self._shown_hwnd = state.hwnd
        self._render(state)

    def _render(self, state: ShowState) -> None:
        if state.slide_index and state.slide_count:
            page = f"{state.slide_index}/{state.slide_count}"
        else:
            page = "–/–"
        if page != self._page_str:
            self._page_str = page
            self.canvas.itemconfigure(self._page_text_id, text=page)

        active: Optional[str] = None
        if state.pointer_type == PP_POINTER_PEN:
            active = "pen"
        elif state.pointer_type == PP_POINTER_ERASER:
            active = "eraser"
        elif state.pointer_type in (
            PP_POINTER_ARROW,
            PP_POINTER_AUTO_ARROW,
            PP_POINTER_NONE,
        ):
            active = "pointer"

        if active != self._active_action:
            self._active_action = active
            for action in ("pointer", "pen", "eraser"):
                rect = self._btn_rect[action]
                txt = self._btn_text[action]
                is_active = action == active
                self.canvas.itemconfigure(
                    rect, fill=BTN_ACTIVE if is_active else PILL_BG
                )
                self.canvas.itemconfigure(
                    txt, fill=TEXT_ACTIVE if is_active else TEXT_DIM
                )

    # -- 显示 / 隐藏 ------------------------------------------------------
    def _show_at(self, x: int, y: int) -> None:
        if not self._hwnd:
            self._hwnd = _toplevel_hwnd(self.win)
            apply_no_activate_style(self._hwnd)
        prev_fg = 0
        try:
            prev_fg = int(win32gui.GetForegroundWindow() or 0)
        except Exception:
            prev_fg = 0
        self._topmost_x, self._topmost_y = int(x), int(y)
        self.win.geometry(f"{self.width}x{self.HEIGHT}+{int(x)}+{int(y)}")
        self.win.deiconify()
        if not self._hwnd:
            # 首次映射后才拿到外层窗口句柄时的兜底
            self._hwnd = _toplevel_hwnd(self.win)
            apply_no_activate_style(self._hwnd)
        self.visible = True
        self._last_topmost = 0.0
        self._keep_on_top(force=True)
        try:
            # 兜底：若显示瞬间仍意外激活了工具栏（首次映射时样式尚未生效等），立即归还前台焦点
            if prev_fg and self._hwnd and win32gui.GetForegroundWindow() == self._hwnd:
                win32gui.SetForegroundWindow(prev_fg)
                log.info("工具栏显示时抢到前台，已归还给原窗口")
        except Exception:
            pass
        log.info("显示批注工具栏：%sx%s @ (%s, %s)", self.width, self.HEIGHT, x, y)

    def _hide(self) -> None:
        if not self.visible:
            return
        try:
            self.win.withdraw()
        except Exception:
            log.exception("隐藏工具栏失败")
        self.visible = False
        self._shown_hwnd = -1
        self._active_action = None
        self._page_str = ""
        log.info("隐藏批注工具栏")

    def _keep_on_top(self, force: bool = False) -> None:
        if not self._hwnd:
            return
        now = time.monotonic()
        if not force and now - self._last_topmost < 1.2:
            return
        self._last_topmost = now
        try:
            u = _get_user32()
            if force:
                u.SetWindowPos(
                    ctypes.c_void_p(self._hwnd),
                    ctypes.c_void_p(-1),  # HWND_TOPMOST
                    self._topmost_x,
                    self._topmost_y,
                    self.width,
                    self.HEIGHT,
                    SWP_NOACTIVATE | SWP_SHOWWINDOW,
                )
            else:
                # 只把窗口重新提回置顶带最上层，不移动、不改尺寸、不激活
                u.SetWindowPos(
                    ctypes.c_void_p(self._hwnd),
                    ctypes.c_void_p(-1),
                    0,
                    0,
                    0,
                    0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                )
        except Exception:
            log.debug("置顶工具栏失败", exc_info=True)

    # -- 生命周期 ---------------------------------------------------------
    def run(self) -> None:
        self.worker.start()
        self.watcher.start()
        self.root.after(60, self._tick)
        self.root.mainloop()

    def shutdown(self) -> None:
        self._stop_event.set()
        try:
            self.worker.stop()
            self.worker.join(timeout=1.0)
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# 入口
# ---------------------------------------------------------------------------


def _fatal(message: str) -> None:
    """仅在启动失败（如缺依赖）时提示，正常运行时不会弹任何窗口。"""
    try:
        log.error(message)
    except Exception:
        pass
    if sys.stderr is not None:
        try:
            sys.stderr.write(message + "\n")
        except Exception:
            pass
    try:
        ctypes.windll.user32.MessageBoxW(None, message, APP_NAME, 0x10)
    except Exception:
        pass


def main() -> int:
    if sys.platform != "win32":
        sys.stderr.write("此工具仅支持 Windows 上的 Microsoft PowerPoint 桌面版。\n")
        return 1

    log_path = setup_logging()
    log.info("启动 %s %s（日志：%s）", APP_NAME, __version__, log_path)

    if not HAS_WIN32:
        _fatal("缺少 pywin32，请先在命令行执行：pip install pywin32")
        return 1

    mutex = acquire_single_instance()
    if mutex is None:
        log.info("已有实例在运行，本次启动直接退出")
        return 0

    enable_dpi_awareness()

    try:
        import tkinter as tk
    except Exception as exc:
        _fatal(f"无法加载 tkinter：{exc}")
        return 1

    try:
        root = tk.Tk()
        app = ToolbarApp(root)
    except Exception as exc:
        log.exception("创建工具栏失败")
        _fatal(f"创建工具栏失败：{exc}")
        return 1

    try:
        app.run()
    except Exception:
        log.exception("运行异常")
    finally:
        app.shutdown()
        log.info("退出")
    return 0


if __name__ == "__main__":
    sys.exit(main())
