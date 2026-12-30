#!/usr/bin/env python3
"""Native desktop window launcher for AI Council using pywebview (Edge WebView2).

Wraps the exact local web_ui HTTP backend inside a true desktop window:
- Clicking top-right X cleanly stops the backend (with confirmation if a round is running).
- Clicking the sidebar power button stops the backend and destroys the native window directly.
- Persists theme/mode/layout preferences in a local WebView2 profile folder.
- Falls back cleanly to web_ui.main() if pywebview is not installed.
"""

from __future__ import annotations

import argparse
import ctypes
from pathlib import Path
import sys
import threading
from typing import Any, Optional

APP_DIR = Path(__file__).resolve().parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

import web_ui  # noqa: E402

ICON_PATH = APP_DIR / "static" / "ai_council.ico"
WEBVIEW_PROFILE_DIR = APP_DIR / ".webview_profile"
_APP_USER_MODEL_ID = "AICouncil.DesktopApp.v1"
_SINGLE_INSTANCE_MUTEX = "Local\\AICouncilDesktopAppMutex"


def _set_windows_app_id() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(_APP_USER_MODEL_ID)
    except Exception:
        pass


def _enable_dpi_awareness() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _acquire_single_instance_mutex() -> tuple[Optional[int], bool]:
    """Return (handle, is_first). If another native desktop instance is running, focus it."""
    if sys.platform != "win32":
        return None, True
    try:
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.CreateMutexW(None, False, _SINGLE_INSTANCE_MUTEX)
        err = kernel32.GetLastError()
        if handle and err == 183:  # ERROR_ALREADY_EXISTS
            return handle, False
        return handle, True
    except Exception:
        return None, True


def _focus_existing_window(title_substr: str = "Roundtable") -> bool:
    if sys.platform != "win32":
        return False
    user32 = ctypes.windll.user32
    found: list[int] = []

    EnumProc = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    def _cb(hwnd: int, _lparam: int) -> bool:
        if not user32.IsWindowVisible(hwnd):
            return True
        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return True
        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buf, length + 1)
        if title_substr in buf.value:
            found.append(hwnd)
            return False
        return True

    try:
        user32.EnumWindows(EnumProc(_cb), 0)
        if found:
            hwnd = found[0]
            SW_RESTORE = 9
            if user32.IsIconic(hwnd):
                user32.ShowWindow(hwnd, SW_RESTORE)
            user32.SetForegroundWindow(hwnd)
            return True
    except Exception:
        pass
    return False


def _confirm_close_busy() -> bool:
    if sys.platform != "win32":
        return True
    MB_YESNO = 0x00000004
    MB_ICONWARNING = 0x00000030
    MB_DEFBUTTON2 = 0x00000100
    MB_TOPMOST = 0x00040000
    IDYES = 6
    res = ctypes.windll.user32.MessageBoxW(
        None,
        "当前仍有讨论或终审正在运行。\n确定要立即终止生成并退出 Roundtable 吗？",
        "退出 Roundtable",
        MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2 | MB_TOPMOST,
    )
    return res == IDYES


def main() -> int:
    web_ui._configure_windowless_io()
    _set_windows_app_id()
    _enable_dpi_awareness()

    try:
        import webview  # type: ignore[import-not-found]
    except ImportError:
        print("未检测到 pywebview，自动回退到浏览器独立窗口模式。", flush=True)
        return web_ui.main()

    parser = argparse.ArgumentParser(description="Roundtable 原生桌面客户端（pywebview / Edge WebView2）")
    parser.add_argument("--workspace", default=str(web_ui.default_workspace()), help="默认项目目录")
    parser.add_argument("--port", type=int, default=8765, help="本地端口（默认 8765，占用会自动顺延）")
    parser.add_argument("--timeout", type=int, default=600, help="单次模型调用超时秒数（默认 600）")
    args = parser.parse_args()

    mutex_handle, is_first = _acquire_single_instance_mutex()
    if not is_first:
        _focus_existing_window("Roundtable")
        return 0

    existing_url = web_ui._probe_existing_server(args.port)
    owns_server = False
    server: Any = None
    manager: Optional[web_ui.CouncilSessionManager] = None
    server_ref: dict[str, Any] = {}
    url: str

    if existing_url:
        # Attach native desktop shell to already-running local server
        url = existing_url
        print(f"检测到已有 Roundtable 本地服务，挂载原生窗口：{url}", flush=True)
    else:
        ws = Path(args.workspace).resolve()
        if not ws.is_dir():
            print(f"错误：工作目录不存在：{ws}", file=sys.stderr)
            return 2
        manager = web_ui.CouncilSessionManager(ws, timeout=args.timeout)
        server = web_ui.find_free_server("127.0.0.1", args.port, web_ui.make_handler(manager, server_ref))
        actual_port = server.server_address[1]
        server_ref["server"] = server
        server_ref["port"] = actual_port
        url = f"http://127.0.0.1:{actual_port}/"
        web_ui._write_state_file(actual_port, url)
        owns_server = True

        srv_thread = threading.Thread(target=server.serve_forever, daemon=True, name="ai-council-http")
        srv_thread.start()
        print(f"Roundtable 桌面端已启动：{url}（工作目录：{ws}）", flush=True)

    allow_close = {"flag": False}
    closed_once = {"flag": False}

    window = webview.create_window(
        "Roundtable",
        url,
        width=1380,
        height=880,
        min_size=(900, 620),
        text_select=True,
        confirm_close=False,
    )

    def _shutdown_backend() -> None:
        if closed_once["flag"]:
            return
        closed_once["flag"] = True
        if manager is not None:
            try:
                with manager.lock:
                    busy = manager.status in ("running_round", "running_opus")
                if busy:
                    manager.cancel_current()
            except Exception:
                pass
        if owns_server and server is not None:
            try:
                server.shutdown()
            except Exception:
                pass
            try:
                server.server_close()
            except Exception:
                pass
            web_ui._remove_state_file_if_owned()

    def _force_close_from_api() -> None:
        allow_close["flag"] = True
        try:
            window.destroy()
        except Exception:
            _shutdown_backend()

    server_ref["close_window"] = _force_close_from_api

    def _on_closing() -> bool:
        if allow_close["flag"]:
            return True
        if manager is not None:
            with manager.lock:
                busy = manager.status in ("running_round", "running_opus")
            if busy and not _confirm_close_busy():
                return False
        allow_close["flag"] = True
        return True

    def _on_closed() -> None:
        _shutdown_backend()

    window.events.closing += _on_closing
    window.events.closed += _on_closed

    if hasattr(webview, "settings"):
        try:
            webview.settings["ALLOW_DOWNLOADS"] = True
        except Exception:
            pass

    WEBVIEW_PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    start_kwargs: dict[str, Any] = {
        "private_mode": False,
        "storage_path": str(WEBVIEW_PROFILE_DIR),
    }
    if ICON_PATH.is_file():
        start_kwargs["icon"] = str(ICON_PATH)
    if sys.platform == "win32":
        start_kwargs["gui"] = "edgechromium"

    try:
        try:
            webview.start(**start_kwargs)
        except TypeError:
            # Older pywebview versions may not accept `icon` in start()
            start_kwargs.pop("icon", None)
            webview.start(**start_kwargs)
    finally:
        _shutdown_backend()
        if mutex_handle and sys.platform == "win32":
            try:
                ctypes.windll.kernel32.CloseHandle(mutex_handle)
            except Exception:
                pass
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
