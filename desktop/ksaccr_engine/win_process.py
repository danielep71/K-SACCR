"""The Windows process calls of the Excel/VBA engine, through ctypes, with no extra package (#696).

Kept apart from ``excel_com`` because it exists only on Windows: ``ExcelVBAEngine`` takes it as its
``ProcessTools``, to end an Excel that did not exit and to find one a previous session left running.
It is compiled by tools/test_desktop_engine.py and run on a Windows host (docs/desktop/ENGINE.md).
"""
from __future__ import annotations


class WinProcessTools:
    """The Windows process calls the adapter needs, through ctypes (no extra package)."""

    _QUERY_LIMITED, _TERMINATE, _SYNCHRONIZE = 0x1000, 0x0001, 0x00100000
    _WAIT_OBJECT_0, _WAIT_TIMEOUT = 0, 0x102
    _ACCESS_DENIED = 5

    def __init__(self) -> None:
        import ctypes
        from ctypes import wintypes
        self._ctypes = ctypes
        self._kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        self._kernel.OpenProcess.restype = wintypes.HANDLE
        self._kernel.OpenProcess.argtypes = (wintypes.DWORD, wintypes.BOOL, wintypes.DWORD)
        self._kernel.WaitForSingleObject.argtypes = (wintypes.HANDLE, wintypes.DWORD)
        self._kernel.WaitForSingleObject.restype = wintypes.DWORD
        self._kernel.TerminateProcess.argtypes = (wintypes.HANDLE, wintypes.UINT)
        self._kernel.CloseHandle.argtypes = (wintypes.HANDLE,)
        self._kernel.QueryFullProcessImageNameW.argtypes = (
            wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD))
        self._kernel.GetProcessTimes.argtypes = (wintypes.HANDLE,) + (ctypes.POINTER(wintypes.FILETIME),) * 4
        self._kernel.GetProcessTimes.restype = wintypes.BOOL

    def _open(self, pid: int) -> int:
        return int(self._kernel.OpenProcess(self._QUERY_LIMITED | self._TERMINATE | self._SYNCHRONIZE,
                                            False, pid) or 0)

    def alive(self, pid: int) -> bool:
        handle = self._open(pid)
        if not handle:
            return self._ctypes.get_last_error() == self._ACCESS_DENIED
        try:
            return self._kernel.WaitForSingleObject(handle, 0) == self._WAIT_TIMEOUT
        finally:
            self._kernel.CloseHandle(handle)

    def is_excel(self, pid: int) -> bool:
        handle = self._open(pid)
        if not handle:
            return False
        try:
            from ctypes import wintypes
            size = wintypes.DWORD(1024)
            buffer = self._ctypes.create_unicode_buffer(1024)
            if not self._kernel.QueryFullProcessImageNameW(handle, 0, buffer, self._ctypes.byref(size)):
                return False
            return buffer.value.lower().endswith("\\excel.exe")
        finally:
            self._kernel.CloseHandle(handle)

    # FILETIME counts 100-ns ticks from 1601-01-01; the epoch of Python's time is 1970-01-01.
    _TICKS_PER_S, _EPOCH_TICKS = 10_000_000, 116_444_736_000_000_000

    def created(self, pid: int) -> float | None:
        """The creation time of the process, in seconds since 1970, from GetProcessTimes."""
        handle = self._open(pid)
        if not handle:
            return None
        try:
            from ctypes import wintypes
            times = [wintypes.FILETIME() for _ in range(4)]
            if not self._kernel.GetProcessTimes(handle, *(self._ctypes.byref(t) for t in times)):
                return None
            ticks = (times[0].dwHighDateTime << 32) | times[0].dwLowDateTime
            return (ticks - self._EPOCH_TICKS) / self._TICKS_PER_S
        finally:
            self._kernel.CloseHandle(handle)

    def wait_exit(self, pid: int, timeout_s: float) -> bool:
        handle = self._open(pid)
        if not handle:
            return self._ctypes.get_last_error() != self._ACCESS_DENIED
        try:
            return self._kernel.WaitForSingleObject(handle, int(timeout_s * 1000)) == self._WAIT_OBJECT_0
        finally:
            self._kernel.CloseHandle(handle)

    def kill(self, pid: int) -> None:
        handle = self._open(pid)
        if not handle:
            return
        try:
            if not self._kernel.TerminateProcess(handle, 1):
                raise OSError(f"Excel process {pid} could not be ended")
        finally:
            self._kernel.CloseHandle(handle)
