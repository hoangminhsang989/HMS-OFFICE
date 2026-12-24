"""Native Windows Microsoft Edge WebView2 COM host for Office.js Task Panes.

Zero Chromium binaries are bundled with HMS-ECELL: this wrapper loads the tiny
redistributable ``WebView2Loader.dll`` (from ``hms_excel/bin``, Office16, or PATH)
and talks directly to the inbox Windows 10/11 Edge WebView2 Runtime via Win32 COM
vtables inside a ``PySide6.QtWidgets.QWidget`` HWND.
"""

from __future__ import annotations

from collections.abc import Callable
import ctypes
from ctypes import wintypes as wt
import os
from pathlib import Path
import shutil
import sys
import tempfile
import time
from typing import Any
from urllib.parse import unquote
from urllib.request import url2pathname
import weakref

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import QApplication, QVBoxLayout, QWidget
import shiboken6

from hms_excel.spec_loader import resource_base_dir

_RUNTIME_SUBKEYS = (
    r"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}",
    r"SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}",
)

_OFFICE_LOADER_CANDIDATES = (
    Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\WebView2Loader.dll"),
    Path(r"C:\Program Files\Microsoft Office\root\Office16\WebView2Loader.dll"),
)

# Registry of live COM callback wrappers keyed by COM object address so ctypes
# trampolines stay pinned in memory until WebView2 COM itself releases all refs.
_LIVE_COM_HANDLERS: dict[int, list[Any]] = {}


def _release_com_handler_addr(addr: int) -> int:
    entry = _LIVE_COM_HANDLERS.get(addr)
    if entry is None:
        return 0
    refs = int(entry[0]) - 1
    if refs <= 0:
        _LIVE_COM_HANDLERS.pop(addr, None)
        return 0
    entry[0] = refs
    return refs


def find_edge_webview2_version() -> str | None:
    """Return installed Microsoft Edge WebView2 Runtime version string, if present."""
    if sys.platform != "win32":
        return None
    try:
        import winreg
    except ImportError:
        return None
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for subkey in _RUNTIME_SUBKEYS:
            try:
                with winreg.OpenKey(hive, subkey) as key:
                    val, _ = winreg.QueryValueEx(key, "pv")
                    text = str(val or "").strip()
                    if text and text != "0.0.0.0":
                        return text
            except OSError:
                continue
    return None


def _pe_matches_python_arch(dll_path: Path) -> bool:
    try:
        with dll_path.open("rb") as fh:
            hdr = fh.read(0x40)
            if len(hdr) < 0x40 or hdr[:2] != b"MZ":
                return False
            pe_off = int.from_bytes(hdr[0x3C:0x40], "little")
            fh.seek(pe_off)
            sig_mach = fh.read(6)
            if len(sig_mach) < 6 or sig_mach[:4] != b"PE\x00\x00":
                return False
            mach = int.from_bytes(sig_mach[4:6], "little")
            want = 0x8664 if sys.maxsize > 2**32 else 0x014C
            return mach == want
    except OSError:
        return False


def find_webview2_loader() -> Path | None:
    """Locate architecture-matching ``WebView2Loader.dll`` across bundled bin, MEIPASS, Office16, or PATH."""
    if sys.platform != "win32":
        return None
    candidates: list[Path] = []
    base = resource_base_dir()
    candidates.append(base / "hms_excel" / "bin" / "WebView2Loader.dll")
    candidates.append(Path(__file__).resolve().parents[1] / "bin" / "WebView2Loader.dll")
    exe_dir = Path(sys.executable).resolve().parent
    candidates.append(exe_dir / "hms_excel" / "bin" / "WebView2Loader.dll")
    candidates.append(exe_dir / "WebView2Loader.dll")
    candidates.extend(_OFFICE_LOADER_CANDIDATES)
    for cand in candidates:
        if cand.is_file() and _pe_matches_python_arch(cand):
            return cand
    found = shutil.which("WebView2Loader.dll")
    if found and _pe_matches_python_arch(Path(found)):
        return Path(found)
    return None


def is_webview2_available() -> bool:
    """Return True when running on Windows GUI desktop with Edge WebView2 + loader available."""
    if sys.platform != "win32":
        return False
    if os.environ.get("HMS_DISABLE_WEBVIEW2", "").strip() == "1":
        return False
    app = QApplication.instance()
    if app is not None and app.platformName().lower() == "offscreen":
        return False
    if os.environ.get("QT_QPA_PLATFORM", "").strip().lower() == "offscreen":
        return False
    return find_edge_webview2_version() is not None and find_webview2_loader() is not None


if sys.platform == "win32":
    _ole32 = ctypes.OleDLL("ole32")
    _CoTaskMemFree = _ole32.CoTaskMemFree
    _CoTaskMemFree.argtypes = [ctypes.c_void_p]
    _CoTaskMemFree.restype = None

    _user32 = ctypes.WinDLL("user32", use_last_error=True)
    _GetClientRect = _user32.GetClientRect
    _GetClientRect.argtypes = [wt.HWND, ctypes.POINTER(wt.RECT)]
    _GetClientRect.restype = wt.BOOL

    _QI_T = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p))
    _ADD_T = ctypes.WINFUNCTYPE(wt.ULONG, ctypes.c_void_p)
    _REL_T = ctypes.WINFUNCTYPE(wt.ULONG, ctypes.c_void_p)
    _ENV_CB_T = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_long, ctypes.c_void_p)
    _CTRL_CB_T = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_long, ctypes.c_void_p)
    _MSG_CB_T = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
    _NAV_START_CB_T = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
    _NAV_DONE_CB_T = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
    _NEW_WIN_CB_T = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
    _WEB_RES_CB_T = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
    _EXEC_CB_T = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_long, wt.LPCWSTR)
else:  # pragma: no cover - non-Windows stub
    _CoTaskMemFree = None
    _GetClientRect = None


def _com_call(ptr: int | ctypes.c_void_p, slot: int, restype: Any, *pairs: tuple[Any, Any]) -> Any:
    raw_ptr = ptr.value if isinstance(ptr, ctypes.c_void_p) else int(ptr)
    vtbl_ptr = ctypes.cast(raw_ptr, ctypes.POINTER(ctypes.c_void_p))[0]
    vtbl = ctypes.cast(vtbl_ptr, ctypes.POINTER(ctypes.c_void_p))
    argtypes = [ctypes.c_void_p, *(t for t, _ in pairs)]
    vals = [raw_ptr, *(v for _, v in pairs)]
    fn = ctypes.WINFUNCTYPE(restype, *argtypes)(vtbl[slot])
    return fn(*vals)


def _read_and_free_cotask_wstr(ptr_val: ctypes.c_wchar_p | ctypes.c_void_p) -> str:
    addr = ctypes.cast(ptr_val, ctypes.c_void_p).value
    if not addr:
        return ""
    try:
        return ctypes.wstring_at(addr)
    finally:
        if _CoTaskMemFree is not None:
            _CoTaskMemFree(addr)


class WebView2HostWidget(QWidget):
    """QWidget hosting an embedded Microsoft Edge WebView2 instance via Win32 COM."""

    ready = Signal(bool, str)
    web_message_received = Signal(str)
    navigation_completed = Signal(bool)
    script_executed = Signal(str, str)

    def __init__(
        self,
        parent: QWidget | None = None,
        *,
        user_data_dir: Path | str | None = None,
    ) -> None:
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_NativeWindow, True)
        self._layout = QVBoxLayout(self)
        self._layout.setContentsMargins(0, 0, 0, 0)

        self._loader_mod: Any = None
        self._env_ptr: int | None = None
        self._ctrl_ptr: int | None = None
        self._webview_ptr: int | None = None
        self._ready: bool = False
        self._disposed: bool = False
        self._init_started: bool = False
        self._navigating: bool = False
        self._pending_string_navs: int = 0
        self._awaiting_string_nav_complete: bool = False
        self._active_nav_id: int | None = None
        self._init_error: str | None = None
        self._pending_html: str | None = None
        self._pending_scripts: list[tuple[str, Callable[[str], None] | None]] = []
        self._owned_handler_addrs: list[int] = []
        self._event_tokens: list[tuple[int, int]] = []
        self._exec_callbacks: dict[int, tuple[int, Callable[[str], None] | None]] = {}
        self._next_exec_id: int = 1
        self._allowed_file_root: Path | None = None
        self._owns_temp_dir: Path | None = None

        if user_data_dir is not None:
            self._user_data_dir = Path(user_data_dir)
            self._user_data_dir.mkdir(parents=True, exist_ok=True)
        else:
            local_app = os.environ.get("LOCALAPPDATA", "").strip()
            if local_app:
                self._user_data_dir = Path(local_app) / "HMS-ECELL" / "WebView2"
                self._user_data_dir.mkdir(parents=True, exist_ok=True)
            else:
                self._owns_temp_dir = Path(tempfile.mkdtemp(prefix="hms_ecell_wv2_"))
                self._user_data_dir = self._owns_temp_dir

        self.destroyed.connect(self._on_destroyed)

    def _is_alive(self) -> bool:
        return not self._disposed and shiboken6.isValid(self)

    def _emit_safe(self, signal: Any, *args: Any) -> None:
        if self._is_alive():
            try:
                signal.emit(*args)
            except RuntimeError:
                pass

    def is_ready(self) -> bool:
        return self._ready and self._webview_ptr is not None and not self._disposed

    def is_navigating(self) -> bool:
        return self._navigating and not self._disposed

    def init_error(self) -> str | None:
        return self._init_error

    def set_allowed_file_root(self, root: Path | str | None) -> None:
        self._allowed_file_root = Path(root).resolve() if root is not None else None

    def ensure_initialized(self) -> bool:
        if self._disposed:
            return False
        if self._init_started:
            return self._init_error is None
        self._init_started = True
        if sys.platform != "win32":
            self._init_error = "WebView2 is only supported on Windows"
            return False
        loader_path = find_webview2_loader()
        if loader_path is None or find_edge_webview2_version() is None:
            self._init_error = "Edge WebView2 Runtime or WebView2Loader.dll not found"
            return False

        try:
            mod = ctypes.WinDLL(str(loader_path))
            create_env = mod.CreateCoreWebView2EnvironmentWithOptions
            create_env.argtypes = [wt.LPCWSTR, wt.LPCWSTR, ctypes.c_void_p, ctypes.c_void_p]
            create_env.restype = ctypes.c_long
            self._loader_mod = mod
        except OSError as exc:
            self._init_error = f"Failed to load WebView2Loader.dll: {exc}"
            return False

        self.winId()
        env_addr, env_handler = self._make_weak_com_handler(_ENV_CB_T, "_on_environment_created")
        hr = int(create_env(None, str(self._user_data_dir), None, env_handler))
        if hr < 0:
            self._init_error = f"CreateCoreWebView2EnvironmentWithOptions failed (HRESULT=0x{hr & 0xFFFFFFFF:08X})"
            _release_com_handler_addr(env_addr)
            self._emit_safe(self.ready, False, self._init_error)
            return False
        return True

    def wait_ready(self, timeout_ms: int = 4000) -> bool:
        """Pump Qt events cleanly until WebView2 finishes async initialization."""
        self.ensure_initialized()
        app = QApplication.instance()
        deadline = time.monotonic() + (max(50, int(timeout_ms)) / 1000.0)
        while not self.is_ready() and self._init_error is None and not self._disposed and time.monotonic() < deadline:
            if app is not None:
                app.processEvents()
            time.sleep(0.015)
        return self.is_ready()

    def wait_navigation_completed(self, timeout_ms: int = 5000) -> bool:
        """Pump Qt events until pending ``NavigateToString`` finishes and DOM is interactive."""
        app = QApplication.instance()
        deadline = time.monotonic() + (max(50, int(timeout_ms)) / 1000.0)
        while (
            (not self.is_ready() or self._navigating)
            and self._init_error is None
            and not self._disposed
            and time.monotonic() < deadline
        ):
            if app is not None:
                app.processEvents()
            time.sleep(0.01)
        return self.is_ready() and not self._navigating

    def _navigate_to_string(self, html: str) -> None:
        if not self.is_ready() or self._webview_ptr is None:
            return
        self._pending_html = None
        self._navigating = True
        self._pending_string_navs += 1
        self._awaiting_string_nav_complete = True
        self._active_nav_id = None
        _com_call(self._webview_ptr, 6, ctypes.c_long, (wt.LPCWSTR, html))

    def set_html(self, html: str, *, allowed_root: Path | str | None = None) -> None:
        if allowed_root is not None:
            self.set_allowed_file_root(allowed_root)
        self._pending_html = str(html)
        self._navigating = True
        if not self.is_ready():
            self.ensure_initialized()
            return
        self._navigate_to_string(self._pending_html)

    def execute_script(
        self,
        js_code: str,
        callback: Callable[[str], None] | None = None,
    ) -> None:
        if self._disposed:
            return
        if not self.is_ready() or self._navigating:
            self._pending_scripts.append((js_code, callback))
            if not self.is_ready():
                self.ensure_initialized()
            return
        self._dispatch_execute_script(js_code, callback)

    def _dispatch_execute_script(
        self,
        js_code: str,
        callback: Callable[[str], None] | None,
    ) -> None:
        if not self._is_alive() or self._webview_ptr is None:
            return
        exec_id = self._next_exec_id
        self._next_exec_id += 1
        wref = weakref.ref(self)

        def _done(_this: int, hr: int, result_json: str | None) -> int:
            owner = wref()
            entry = owner._exec_callbacks.pop(exec_id, None) if owner is not None else None
            if entry is not None:
                _release_com_handler_addr(entry[0])
            if owner is None or not owner._is_alive():
                return 0
            text = str(result_json or "null") if hr == 0 else f"HRESULT_ERR:0x{hr & 0xFFFFFFFF:08X}"
            if entry and entry[1] is not None:
                try:
                    entry[1](text)
                except Exception:  # noqa: BLE001
                    pass
            owner._emit_safe(owner.script_executed, str(exec_id), text)
            return 0

        addr, handler = self._make_raw_com_handler(_EXEC_CB_T, _done, track_owner=False)
        self._exec_callbacks[exec_id] = (addr, callback)
        _com_call(
            self._webview_ptr,
            29,
            ctypes.c_long,
            (wt.LPCWSTR, str(js_code)),
            (ctypes.c_void_p, handler),
        )

    def _make_raw_com_handler(
        self,
        cb_type: Any,
        py_fn: Callable[..., int],
        *,
        track_owner: bool = True,
    ) -> tuple[int, Any]:
        holder: list[Any] = [1]  # Initial ownership reference held by Python/widget

        def _qi(this: int, _riid: int, ppv: Any) -> int:
            if holder[0] > 0:
                holder[0] += 1
            ppv[0] = this
            return 0

        def _add(_this: int) -> int:
            holder[0] += 1
            return holder[0]

        def _rel(this: int) -> int:
            return _release_com_handler_addr(this)

        c_q = _QI_T(_qi)
        c_a = _ADD_T(_add)
        c_r = _REL_T(_rel)
        c_cb = cb_type(py_fn)
        vtbl = (ctypes.c_void_p * 4)(
            ctypes.cast(c_q, ctypes.c_void_p).value,
            ctypes.cast(c_a, ctypes.c_void_p).value,
            ctypes.cast(c_r, ctypes.c_void_p).value,
            ctypes.cast(c_cb, ctypes.c_void_p).value,
        )
        obj = ctypes.c_void_p(ctypes.addressof(vtbl))
        addr = ctypes.addressof(obj)
        holder.extend((c_q, c_a, c_r, c_cb, vtbl, obj))
        _LIVE_COM_HANDLERS[addr] = holder
        if track_owner:
            self._owned_handler_addrs.append(addr)
        return addr, ctypes.byref(obj)

    def _make_weak_com_handler(
        self,
        cb_type: Any,
        method_name: str,
        *,
        on_dead_ctrl: bool = False,
    ) -> tuple[int, Any]:
        wref = weakref.ref(self)

        def _trampoline(*args: Any) -> int:
            owner = wref()
            if owner is None or not owner._is_alive():
                if on_dead_ctrl and len(args) >= 3 and args[1] == 0 and args[2]:
                    try:
                        _com_call(args[2], 24, ctypes.c_long)  # Close late controller safely
                    except Exception:  # noqa: BLE001
                        pass
                return 0
            return int(getattr(owner, method_name)(*args))

        return self._make_raw_com_handler(cb_type, _trampoline)

    def _on_environment_created(self, _this: int, hr: int, env_ptr: int | None) -> int:
        if not self._is_alive():
            return 0
        if hr < 0 or not env_ptr:
            self._init_error = f"WebView2 environment creation failed (HRESULT=0x{hr & 0xFFFFFFFF:08X})"
            self._emit_safe(self.ready, False, self._init_error)
            return 0
        _com_call(env_ptr, 1, wt.ULONG)
        self._env_ptr = int(env_ptr)
        hwnd = int(self.winId())
        ctrl_addr, ctrl_handler = self._make_weak_com_handler(
            _CTRL_CB_T, "_on_controller_created", on_dead_ctrl=True
        )
        hr2 = int(_com_call(env_ptr, 3, ctypes.c_long, (wt.HWND, hwnd), (ctypes.c_void_p, ctrl_handler)))
        if hr2 < 0:
            self._init_error = f"CreateCoreWebView2Controller failed (HRESULT=0x{hr2 & 0xFFFFFFFF:08X})"
            _release_com_handler_addr(ctrl_addr)
            self._emit_safe(self.ready, False, self._init_error)
        return 0

    def _add_webview_event(self, add_slot: int, remove_slot: int, cb_type: Any, method_name: str) -> None:
        if not self._webview_ptr:
            return
        tok = ctypes.c_int64()
        _addr, h = self._make_weak_com_handler(cb_type, method_name)
        hr = int(
            _com_call(
                self._webview_ptr,
                add_slot,
                ctypes.c_long,
                (ctypes.c_void_p, h),
                (ctypes.POINTER(ctypes.c_int64), ctypes.byref(tok)),
            )
        )
        if hr == 0:
            self._event_tokens.append((remove_slot, int(tok.value)))

    def _on_controller_created(self, _this: int, hr: int, ctrl_ptr: int | None) -> int:
        if not self._is_alive():
            if ctrl_ptr:
                try:
                    _com_call(ctrl_ptr, 24, ctypes.c_long)
                except Exception:  # noqa: BLE001
                    pass
            return 0
        if hr < 0 or not ctrl_ptr:
            self._init_error = f"WebView2 controller creation failed (HRESULT=0x{hr & 0xFFFFFFFF:08X})"
            self._emit_safe(self.ready, False, self._init_error)
            return 0

        _com_call(ctrl_ptr, 1, wt.ULONG)
        self._ctrl_ptr = int(ctrl_ptr)

        wv = ctypes.c_void_p()
        hr_wv = int(_com_call(ctrl_ptr, 25, ctypes.c_long, (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(wv))))
        if hr_wv < 0 or not wv.value:
            self._init_error = f"get_CoreWebView2 failed (HRESULT=0x{hr_wv & 0xFFFFFFFF:08X})"
            self._emit_safe(self.ready, False, self._init_error)
            return 0
        _com_call(wv.value, 1, wt.ULONG)
        self._webview_ptr = int(wv.value)

        # Harden settings cleanly inside local Task Pane sandbox
        settings = ctypes.c_void_p()
        if _com_call(self._webview_ptr, 3, ctypes.c_long, (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(settings))) == 0 and settings.value:
            _com_call(settings.value, 4, ctypes.c_long, (wt.BOOL, 1))   # put_IsScriptEnabled(True)
            _com_call(settings.value, 6, ctypes.c_long, (wt.BOOL, 1))   # put_IsWebMessageEnabled(True)
            _com_call(settings.value, 10, ctypes.c_long, (wt.BOOL, 0))  # put_IsStatusBarEnabled(False)
            _com_call(settings.value, 16, ctypes.c_long, (wt.BOOL, 0))  # put_AreHostObjectsAllowed(False)
            _com_call(settings.value, 2, wt.ULONG)

        # Hook navigation, frame navigation, popup, web resource, and WebMessage handlers
        self._add_webview_event(7, 8, _NAV_START_CB_T, "_on_navigation_starting")
        self._add_webview_event(15, 16, _NAV_DONE_CB_T, "_on_navigation_completed")
        self._add_webview_event(17, 18, _NAV_START_CB_T, "_on_frame_navigation_starting")
        self._add_webview_event(34, 35, _MSG_CB_T, "_on_web_message_received")
        self._add_webview_event(44, 45, _NEW_WIN_CB_T, "_on_new_window_requested")
        _com_call(
            self._webview_ptr,
            57,  # AddWebResourceRequestedFilter("*", COREWEBVIEW2_WEB_RESOURCE_CONTEXT_ALL=0)
            ctypes.c_long,
            (wt.LPCWSTR, "*"),
            (ctypes.c_int, 0),
        )
        self._add_webview_event(55, 56, _WEB_RES_CB_T, "_on_web_resource_requested")

        self._sync_bounds()
        _com_call(self._ctrl_ptr, 4, ctypes.c_long, (wt.BOOL, 1 if self.isVisible() else 0))

        self._ready = True
        ver = find_edge_webview2_version() or "EdgeWebView2"
        self._emit_safe(self.ready, True, ver)

        if self._pending_html is not None:
            self._navigate_to_string(self._pending_html)
        else:
            self._navigating = False
            while self.is_ready() and not self._navigating and self._pending_scripts:
                js_code, cb = self._pending_scripts.pop(0)
                self._dispatch_execute_script(js_code, cb)
        return 0

    def _is_uri_allowed(self, uri: str, *, allow_html_data: bool, allow_subresource_data: bool) -> bool:
        clean = uri.strip()
        low = clean.lower()
        if low == "about:blank" or low.startswith("about:blank#") or low.startswith("about:blank?"):
            return True
        if allow_html_data and low.startswith("data:text/html"):
            return True
        if allow_subresource_data and (low.startswith("data:") or low.startswith("blob:")):
            return True
        if low.startswith("file:///") and self._allowed_file_root is not None:
            try:
                local_path = Path(url2pathname(unquote(clean[7:]))).resolve()
                local_path.relative_to(self._allowed_file_root)
                return True
            except Exception:  # noqa: BLE001
                return False
        return False

    def _handle_nav_starting(self, args_ptr: int | None, *, allow_string_data: bool) -> int:
        if not self._is_alive() or not args_ptr:
            return 0
        uri_ptr = ctypes.c_void_p()
        hr = int(_com_call(args_ptr, 3, ctypes.c_long, (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(uri_ptr))))
        if hr != 0:
            return 0
        uri = _read_and_free_cotask_wstr(uri_ptr)
        low = uri.strip().lower()
        is_string_doc = low.startswith("data:text/html")
        expected_str = allow_string_data and is_string_doc and self._pending_string_navs > 0
        if expected_str:
            self._pending_string_navs -= 1
        allowed = self._is_uri_allowed(uri, allow_html_data=expected_str, allow_subresource_data=False)
        if not allowed:
            _com_call(args_ptr, 8, ctypes.c_long, (wt.BOOL, 1))  # put_Cancel(True)
            return 0
        if allow_string_data and (expected_str or not low.startswith("about:blank")):
            nav_id = ctypes.c_uint64()
            if int(_com_call(args_ptr, 9, ctypes.c_long, (ctypes.POINTER(ctypes.c_uint64), ctypes.byref(nav_id)))) == 0:
                self._active_nav_id = int(nav_id.value)
        return 0

    def _on_navigation_starting(self, _this: int, _sender: int, args_ptr: int | None) -> int:
        return self._handle_nav_starting(args_ptr, allow_string_data=True)

    def _on_frame_navigation_starting(self, _this: int, _sender: int, args_ptr: int | None) -> int:
        return self._handle_nav_starting(args_ptr, allow_string_data=False)

    def _on_new_window_requested(self, _this: int, _sender: int, args_ptr: int | None) -> int:
        if args_ptr:
            _com_call(args_ptr, 6, ctypes.c_long, (wt.BOOL, 1))  # put_Handled(True) - block all popups
        return 0

    def _on_web_resource_requested(self, _this: int, _sender: int, args_ptr: int | None) -> int:
        if not self._is_alive() or not args_ptr:
            return 0
        req_ptr = ctypes.c_void_p()
        if int(_com_call(args_ptr, 3, ctypes.c_long, (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(req_ptr)))) != 0 or not req_ptr.value:
            return 0
        try:
            uri_ptr = ctypes.c_void_p()
            if int(_com_call(req_ptr.value, 3, ctypes.c_long, (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(uri_ptr)))) != 0:
                return 0
            uri = _read_and_free_cotask_wstr(uri_ptr)
            if not self._is_uri_allowed(uri, allow_html_data=True, allow_subresource_data=True) and self._env_ptr:
                resp = ctypes.c_void_p()
                hr_r = int(
                    _com_call(
                        self._env_ptr,
                        4,  # CreateWebResourceResponse
                        ctypes.c_long,
                        (ctypes.c_void_p, None),
                        (ctypes.c_int, 403),
                        (wt.LPCWSTR, "Blocked"),
                        (wt.LPCWSTR, "Content-Type: text/plain"),
                        (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(resp)),
                    )
                )
                if hr_r == 0 and resp.value:
                    _com_call(args_ptr, 5, ctypes.c_long, (ctypes.c_void_p, resp.value))
                    _com_call(resp.value, 2, wt.ULONG)
        finally:
            _com_call(req_ptr.value, 2, wt.ULONG)
        return 0

    def _on_navigation_completed(self, _this: int, _sender: int, args_ptr: int | None) -> int:
        if not self._is_alive():
            return 0
        ok = True
        nav_id_val: int | None = None
        if args_ptr:
            res_ok = wt.BOOL()
            if _com_call(args_ptr, 3, ctypes.c_long, (ctypes.POINTER(wt.BOOL), ctypes.byref(res_ok))) == 0:
                ok = bool(res_ok.value)
            nav_id = ctypes.c_uint64()
            if _com_call(args_ptr, 5, ctypes.c_long, (ctypes.POINTER(ctypes.c_uint64), ctypes.byref(nav_id))) == 0:
                nav_id_val = int(nav_id.value)
        if self._awaiting_string_nav_complete:
            if (
                self._pending_string_navs > 0
                or self._active_nav_id is None
                or nav_id_val != self._active_nav_id
            ):
                # Ignore superseded initial about:blank or earlier cancelled navigations.
                return 0
            self._awaiting_string_nav_complete = False
        elif self._active_nav_id is not None and nav_id_val != self._active_nav_id:
            return 0
        self._navigating = False
        self._emit_safe(self.navigation_completed, ok)
        while self.is_ready() and not self._navigating and self._pending_scripts:
            js_code, cb = self._pending_scripts.pop(0)
            self._dispatch_execute_script(js_code, cb)
        return 0

    def _on_web_message_received(self, _this: int, _sender: int, args_ptr: int | None) -> int:
        if not self._is_alive() or not args_ptr:
            return 0
        msg_ptr = ctypes.c_void_p()
        # TryGetWebMessageAsString (slot 5) gives unquoted text when JS passes string,
        # falling back to get_WebMessageAsJson (slot 4) when JS passes a structured object.
        hr = int(_com_call(args_ptr, 5, ctypes.c_long, (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(msg_ptr))))
        if hr == 0 and msg_ptr.value:
            payload = _read_and_free_cotask_wstr(msg_ptr)
        else:
            json_ptr = ctypes.c_void_p()
            hr2 = int(_com_call(args_ptr, 4, ctypes.c_long, (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(json_ptr))))
            payload = _read_and_free_cotask_wstr(json_ptr) if hr2 == 0 and json_ptr.value else ""
        if payload:
            self._emit_safe(self.web_message_received, payload)
        return 0

    def _sync_bounds(self) -> None:
        if sys.platform != "win32" or self._ctrl_ptr is None or not self._is_alive():
            return
        rect = wt.RECT()
        hwnd = int(self.winId())
        if _GetClientRect is not None and _GetClientRect(hwnd, ctypes.byref(rect)):
            _com_call(self._ctrl_ptr, 6, ctypes.c_long, (ctypes.POINTER(wt.RECT), ctypes.byref(rect)))

    def showEvent(self, event: Any) -> None:  # noqa: N802
        super().showEvent(event)
        if not self._init_started and is_webview2_available():
            self.ensure_initialized()
        if self._ctrl_ptr is not None and self._is_alive():
            _com_call(self._ctrl_ptr, 4, ctypes.c_long, (wt.BOOL, 1))
            self._sync_bounds()

    def hideEvent(self, event: Any) -> None:  # noqa: N802
        super().hideEvent(event)
        if self._ctrl_ptr is not None and self._is_alive():
            _com_call(self._ctrl_ptr, 4, ctypes.c_long, (wt.BOOL, 0))

    def resizeEvent(self, event: Any) -> None:  # noqa: N802
        super().resizeEvent(event)
        self._sync_bounds()

    def moveEvent(self, event: Any) -> None:  # noqa: N802
        super().moveEvent(event)
        if self._ctrl_ptr is not None and self._is_alive():
            _com_call(self._ctrl_ptr, 23, ctypes.c_long)  # NotifyParentWindowPositionChanged

    def dispose(self) -> None:
        if self._disposed:
            return
        self._disposed = True
        self._ready = False
        self._navigating = False
        self._pending_string_navs = 0
        self._awaiting_string_nav_complete = False
        self._active_nav_id = None
        self._pending_html = None
        self._pending_scripts.clear()
        if self._webview_ptr is not None:
            for remove_slot, tok_val in self._event_tokens:
                try:
                    _com_call(self._webview_ptr, remove_slot, ctypes.c_long, (ctypes.c_int64, tok_val))
                except Exception:  # noqa: BLE001
                    pass
        self._event_tokens.clear()
        if self._ctrl_ptr is not None:
            try:
                _com_call(self._ctrl_ptr, 24, ctypes.c_long)  # Close()
                _com_call(self._ctrl_ptr, 2, wt.ULONG)
            except Exception:  # noqa: BLE001
                pass
            self._ctrl_ptr = None
        if self._webview_ptr is not None:
            try:
                _com_call(self._webview_ptr, 2, wt.ULONG)
            except Exception:  # noqa: BLE001
                pass
            self._webview_ptr = None
        if self._env_ptr is not None:
            try:
                _com_call(self._env_ptr, 2, wt.ULONG)
            except Exception:  # noqa: BLE001
                pass
            self._env_ptr = None
        for addr, _cb in list(self._exec_callbacks.values()):
            _release_com_handler_addr(addr)
        self._exec_callbacks.clear()
        for addr in self._owned_handler_addrs:
            _release_com_handler_addr(addr)
        self._owned_handler_addrs.clear()
        if self._owns_temp_dir is not None:
            shutil.rmtree(self._owns_temp_dir, ignore_errors=True)
            self._owns_temp_dir = None

    def _on_destroyed(self, *_args: Any) -> None:
        self.dispose()

    def closeEvent(self, event: Any) -> None:  # noqa: N802
        self.dispose()
        super().closeEvent(event)
