"""Failure-triggered and opt-in Win32 shutdown diagnostics for an owned Excel PID.

All inspection helpers in this module are strictly scoped to one owned process ID
(never enumerating or touching unrelated Excel instances) and return plain
JSON-serializable values with zero COM proxy retention.
"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import datetime
import os
import sys
from typing import Any, Optional

from xlvbatools._compat import IS_WINDOWS

_TRUTHY_ENV = frozenset({"1", "true", "yes", "on"})
_FALSY_ENV = frozenset({"0", "false", "no", "off"})

_PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
_PROCESS_QUERY_INFORMATION = 0x0400
_PROCESS_VM_READ = 0x0010
_THREAD_QUERY_LIMITED_INFORMATION = 0x0800
_THREAD_GET_CONTEXT = 0x0008
_THREAD_SUSPEND_RESUME = 0x0002
_THREAD_QUERY_INFORMATION = 0x0040
_TH32CS_SNAPTHREAD = 0x00000004
_INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value
_MAX_WAITCHAIN_NODES = 16
_WCT_OBJNAME_LENGTH = 128
_CONTEXT_FULL_AMD64 = 0x0010000B
_IMAGE_FILE_MACHINE_AMD64 = 0x8664
_ADDR_MODE_FLAT = 3

_WCT_OBJECT_TYPES = {
    1: "CriticalSection",
    2: "SendMessage",
    3: "Mutex",
    4: "Alpc",
    5: "Com",
    6: "ThreadWait",
    7: "ProcessWait",
    8: "Thread",
    9: "ComActivation",
    10: "Unknown",
    11: "SocketIo",
    12: "SmbIo",
}

_WCT_OBJECT_STATUS = {
    1: "NoAccess",
    2: "Running",
    3: "Blocked",
    4: "PidOnly",
    5: "PidOnlyRpcss",
    6: "Owned",
    7: "NotOwned",
    8: "Abandoned",
    9: "Unknown",
    10: "Error",
}


_DEFAULT_REJECTED_OPEN_MIN_AGE_SECONDS = 6.8


def shutdown_diagnostics_enabled() -> bool:
    """Return whether opt-in verbose shutdown diagnostics are enabled."""
    value = os.environ.get("XLVBA_SHUTDOWN_DIAGNOSTICS", "").strip().lower()
    return value in _TRUTHY_ENV


def shutdown_serialization_enabled() -> bool:
    """Return whether cross-process Excel Quit teardown coordination is enabled."""
    value = os.environ.get("XLVBA_SHUTDOWN_SERIALIZE", "1").strip().lower()
    return value not in _FALSY_ENV


def rejected_open_min_age_seconds() -> float:
    """Return the minimum post-startup Excel age before Quit after a rejected open.

    Measured from when ``DispatchEx("Excel.Application")`` returns (so slow
    process spawns under heavy CPU load do not consume the settle budget).
    Desktop Excel queues deferred Office background initialization bursts after
    startup that can stall ``MsoUninit`` if ``Application.Quit`` arrives before
    they finish. Returning ``0.0`` disables the settle floor.
    """
    raw = os.environ.get("XLVBA_REJECTED_OPEN_MIN_AGE", "").strip()
    if not raw:
        return _DEFAULT_REJECTED_OPEN_MIN_AGE_SECONDS
    try:
        return max(0.0, float(raw))
    except ValueError:
        return _DEFAULT_REJECTED_OPEN_MIN_AGE_SECONDS


def utc_now_iso() -> str:
    """Return an ISO-8601 UTC timestamp string."""
    return datetime.datetime.now(datetime.timezone.utc).isoformat()


def _filetime_to_int(low: int, high: int) -> int:
    return (int(high) << 32) | int(low)


def filetime_to_iso(ticks: int) -> Optional[str]:
    """Convert a Win32 FILETIME integer (100ns ticks since 1601) to UTC ISO."""
    if ticks <= 0:
        return None
    epoch = datetime.datetime(1601, 1, 1, tzinfo=datetime.timezone.utc)
    return (epoch + datetime.timedelta(microseconds=ticks / 10.0)).isoformat()


if IS_WINDOWS:

    class _FILETIME(ctypes.Structure):
        _fields_ = [
            ("dwLowDateTime", wintypes.DWORD),
            ("dwHighDateTime", wintypes.DWORD),
        ]

    class _THREADENTRY32(ctypes.Structure):
        _fields_ = [
            ("dwSize", wintypes.DWORD),
            ("cntUsage", wintypes.DWORD),
            ("th32ThreadID", wintypes.DWORD),
            ("th32OwnerProcessID", wintypes.DWORD),
            ("tpBasePri", wintypes.LONG),
            ("tpDeltaPri", wintypes.LONG),
            ("dwFlags", wintypes.DWORD),
        ]

    class _LockObject(ctypes.Structure):
        _fields_ = [
            ("ObjectName", wintypes.WCHAR * _WCT_OBJNAME_LENGTH),
            ("Timeout", ctypes.c_int64),
            ("Alertable", wintypes.BOOL),
        ]

    class _ThreadObject(ctypes.Structure):
        _fields_ = [
            ("ProcessId", wintypes.DWORD),
            ("ThreadId", wintypes.DWORD),
            ("WaitTime", wintypes.DWORD),
            ("ContextSwitches", wintypes.DWORD),
        ]

    class _WctUnion(ctypes.Union):
        _fields_ = [
            ("LockObject", _LockObject),
            ("ThreadObject", _ThreadObject),
        ]

    class _WAITCHAIN_NODE_INFO(ctypes.Structure):
        _fields_ = [
            ("ObjectType", ctypes.c_int),
            ("ObjectStatus", ctypes.c_int),
            ("u", _WctUnion),
        ]

    class _M128A(ctypes.Structure):
        _fields_ = [("Low", ctypes.c_uint64), ("High", ctypes.c_int64)]

    class _CONTEXT64(ctypes.Structure):
        _fields_ = [
            ("P1Home", ctypes.c_uint64), ("P2Home", ctypes.c_uint64),
            ("P3Home", ctypes.c_uint64), ("P4Home", ctypes.c_uint64),
            ("P5Home", ctypes.c_uint64), ("P6Home", ctypes.c_uint64),
            ("ContextFlags", wintypes.DWORD), ("MxCsr", wintypes.DWORD),
            ("SegCs", wintypes.WORD), ("SegDs", wintypes.WORD),
            ("SegEs", wintypes.WORD), ("SegFs", wintypes.WORD),
            ("SegGs", wintypes.WORD), ("SegSs", wintypes.WORD),
            ("EFlags", wintypes.DWORD),
            ("Dr0", ctypes.c_uint64), ("Dr1", ctypes.c_uint64),
            ("Dr2", ctypes.c_uint64), ("Dr3", ctypes.c_uint64),
            ("Dr6", ctypes.c_uint64), ("Dr7", ctypes.c_uint64),
            ("Rax", ctypes.c_uint64), ("Rcx", ctypes.c_uint64),
            ("Rdx", ctypes.c_uint64), ("Rbx", ctypes.c_uint64),
            ("Rsp", ctypes.c_uint64), ("Rbp", ctypes.c_uint64),
            ("Rsi", ctypes.c_uint64), ("Rdi", ctypes.c_uint64),
            ("R8", ctypes.c_uint64), ("R9", ctypes.c_uint64),
            ("R10", ctypes.c_uint64), ("R11", ctypes.c_uint64),
            ("R12", ctypes.c_uint64), ("R13", ctypes.c_uint64),
            ("R14", ctypes.c_uint64), ("R15", ctypes.c_uint64),
            ("Rip", ctypes.c_uint64),
            ("Header", _M128A * 2),
            ("Legacy", _M128A * 8),
            ("Xmm0", _M128A), ("Xmm1", _M128A), ("Xmm2", _M128A), ("Xmm3", _M128A),
            ("Xmm4", _M128A), ("Xmm5", _M128A), ("Xmm6", _M128A), ("Xmm7", _M128A),
            ("Xmm8", _M128A), ("Xmm9", _M128A), ("Xmm10", _M128A), ("Xmm11", _M128A),
            ("Xmm12", _M128A), ("Xmm13", _M128A), ("Xmm14", _M128A), ("Xmm15", _M128A),
            ("VectorRegister", _M128A * 26),
            ("VectorControl", ctypes.c_uint64),
            ("DebugControl", ctypes.c_uint64),
            ("LastBranchToRip", ctypes.c_uint64),
            ("LastBranchFromRip", ctypes.c_uint64),
            ("LastExceptionToRip", ctypes.c_uint64),
            ("LastExceptionFromRip", ctypes.c_uint64),
        ]

    class _ADDRESS64(ctypes.Structure):
        _fields_ = [
            ("Offset", ctypes.c_uint64),
            ("Segment", wintypes.WORD),
            ("Mode", ctypes.c_int),
        ]

    class _KDHELP64(ctypes.Structure):
        _fields_ = [
            ("Thread", ctypes.c_uint64),
            ("ThCallbackStack", wintypes.DWORD),
            ("ThCallbackBStore", wintypes.DWORD),
            ("NextCallback", wintypes.DWORD),
            ("FramePointer", wintypes.DWORD),
            ("KiCallUserMode", ctypes.c_uint64),
            ("KeUserCallbackDispatcher", ctypes.c_uint64),
            ("SystemRangeStart", ctypes.c_uint64),
            ("KiUserExceptionDispatcher", ctypes.c_uint64),
            ("StackBase", ctypes.c_uint64),
            ("StackLimit", ctypes.c_uint64),
            ("BuildVersion", wintypes.DWORD),
            ("RetpolineStubFunctionTableSize", wintypes.DWORD),
            ("RetpolineStubFunctionTable", ctypes.c_uint64),
            ("RetpolineStubOffset", wintypes.DWORD),
            ("RetpolineStubSize", wintypes.DWORD),
            ("Reserved0", ctypes.c_uint64 * 2),
        ]

    class _STACKFRAME64(ctypes.Structure):
        _fields_ = [
            ("AddrPC", _ADDRESS64),
            ("AddrReturn", _ADDRESS64),
            ("AddrFrame", _ADDRESS64),
            ("AddrStack", _ADDRESS64),
            ("AddrBStore", _ADDRESS64),
            ("FuncTableEntry", ctypes.c_void_p),
            ("Params", ctypes.c_uint64 * 4),
            ("Far", wintypes.BOOL),
            ("Virtual", wintypes.BOOL),
            ("Reserved", ctypes.c_uint64 * 3),
            ("KdHelp", _KDHELP64),
        ]

    class _MODULEINFO(ctypes.Structure):
        _fields_ = [
            ("lpBaseOfDll", ctypes.c_void_p),
            ("SizeOfImage", wintypes.DWORD),
            ("EntryPoint", ctypes.c_void_p),
        ]

    class _SYMBOL_INFOW(ctypes.Structure):
        _fields_ = [
            ("SizeOfStruct", wintypes.ULONG),
            ("TypeIndex", wintypes.ULONG),
            ("Reserved", ctypes.c_uint64 * 2),
            ("Index", wintypes.ULONG),
            ("Size", wintypes.ULONG),
            ("ModBase", ctypes.c_uint64),
            ("Flags", wintypes.ULONG),
            ("Value", ctypes.c_uint64),
            ("Address", ctypes.c_uint64),
            ("Register", wintypes.ULONG),
            ("Scope", wintypes.ULONG),
            ("Tag", wintypes.ULONG),
            ("NameLen", wintypes.ULONG),
            ("MaxNameLen", wintypes.ULONG),
            ("Name", wintypes.WCHAR * 256),
        ]

    _kernel32: Any = ctypes.WinDLL("kernel32", use_last_error=True)
    _user32: Any = ctypes.WinDLL("user32", use_last_error=True)
    _advapi32: Any = ctypes.WinDLL("advapi32", use_last_error=True)
    _psapi: Any = ctypes.WinDLL("psapi", use_last_error=True)
    _dbghelp: Any = ctypes.WinDLL("dbghelp", use_last_error=True)
    _version: Any = ctypes.WinDLL("version", use_last_error=True)

    _kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    _kernel32.OpenProcess.restype = wintypes.HANDLE
    _kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
    _kernel32.CloseHandle.restype = wintypes.BOOL
    _kernel32.GetProcessTimes.argtypes = [
        wintypes.HANDLE,
        ctypes.POINTER(_FILETIME),
        ctypes.POINTER(_FILETIME),
        ctypes.POINTER(_FILETIME),
        ctypes.POINTER(_FILETIME),
    ]
    _kernel32.GetProcessTimes.restype = wintypes.BOOL
    _kernel32.OpenThread.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    _kernel32.OpenThread.restype = wintypes.HANDLE
    _kernel32.GetThreadTimes.argtypes = [
        wintypes.HANDLE,
        ctypes.POINTER(_FILETIME),
        ctypes.POINTER(_FILETIME),
        ctypes.POINTER(_FILETIME),
        ctypes.POINTER(_FILETIME),
    ]
    _kernel32.GetThreadTimes.restype = wintypes.BOOL
    _kernel32.SuspendThread.argtypes = [wintypes.HANDLE]
    _kernel32.SuspendThread.restype = wintypes.DWORD
    _kernel32.ResumeThread.argtypes = [wintypes.HANDLE]
    _kernel32.ResumeThread.restype = wintypes.DWORD
    _kernel32.GetThreadContext.argtypes = [wintypes.HANDLE, ctypes.c_void_p]
    _kernel32.GetThreadContext.restype = wintypes.BOOL
    _kernel32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
    _kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    _kernel32.Thread32First.argtypes = [wintypes.HANDLE, ctypes.POINTER(_THREADENTRY32)]
    _kernel32.Thread32First.restype = wintypes.BOOL
    _kernel32.Thread32Next.argtypes = [wintypes.HANDLE, ctypes.POINTER(_THREADENTRY32)]
    _kernel32.Thread32Next.restype = wintypes.BOOL

    _EnumWindowsProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    _user32.EnumWindows.argtypes = [_EnumWindowsProc, wintypes.LPARAM]
    _user32.EnumWindows.restype = wintypes.BOOL
    _user32.GetWindowThreadProcessId.argtypes = [
        wintypes.HWND,
        ctypes.POINTER(wintypes.DWORD),
    ]
    _user32.GetWindowThreadProcessId.restype = wintypes.DWORD
    _user32.IsWindowVisible.argtypes = [wintypes.HWND]
    _user32.IsWindowVisible.restype = wintypes.BOOL
    _user32.IsWindowEnabled.argtypes = [wintypes.HWND]
    _user32.IsWindowEnabled.restype = wintypes.BOOL
    _user32.GetClassNameW.argtypes = [wintypes.HWND, ctypes.c_wchar_p, ctypes.c_int]
    _user32.GetClassNameW.restype = ctypes.c_int
    _user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
    _user32.GetWindowTextLengthW.restype = ctypes.c_int
    _user32.GetWindowTextW.argtypes = [wintypes.HWND, ctypes.c_wchar_p, ctypes.c_int]
    _user32.GetWindowTextW.restype = ctypes.c_int

    _advapi32.OpenThreadWaitChainSession.argtypes = [wintypes.DWORD, ctypes.c_void_p]
    _advapi32.OpenThreadWaitChainSession.restype = wintypes.HANDLE
    _advapi32.CloseThreadWaitChainSession.argtypes = [wintypes.HANDLE]
    _advapi32.CloseThreadWaitChainSession.restype = None
    _advapi32.GetThreadWaitChain.argtypes = [
        wintypes.HANDLE,
        ctypes.c_size_t,
        wintypes.DWORD,
        wintypes.DWORD,
        ctypes.POINTER(wintypes.DWORD),
        ctypes.POINTER(_WAITCHAIN_NODE_INFO),
        ctypes.POINTER(wintypes.BOOL),
    ]
    _advapi32.GetThreadWaitChain.restype = wintypes.BOOL

    _psapi.EnumProcessModules.argtypes = [
        wintypes.HANDLE,
        ctypes.POINTER(wintypes.HMODULE),
        wintypes.DWORD,
        ctypes.POINTER(wintypes.DWORD),
    ]
    _psapi.EnumProcessModules.restype = wintypes.BOOL
    _psapi.GetModuleInformation.argtypes = [
        wintypes.HANDLE,
        wintypes.HMODULE,
        ctypes.POINTER(_MODULEINFO),
        wintypes.DWORD,
    ]
    _psapi.GetModuleInformation.restype = wintypes.BOOL
    _psapi.GetModuleBaseNameW.argtypes = [
        wintypes.HANDLE,
        wintypes.HMODULE,
        ctypes.c_wchar_p,
        wintypes.DWORD,
    ]
    _psapi.GetModuleBaseNameW.restype = wintypes.DWORD
    _psapi.GetModuleFileNameExW.argtypes = [
        wintypes.HANDLE,
        wintypes.HMODULE,
        ctypes.c_wchar_p,
        wintypes.DWORD,
    ]
    _psapi.GetModuleFileNameExW.restype = wintypes.DWORD

    _version.GetFileVersionInfoSizeW.argtypes = [
        ctypes.c_wchar_p,
        ctypes.POINTER(wintypes.DWORD),
    ]
    _version.GetFileVersionInfoSizeW.restype = wintypes.DWORD
    _version.GetFileVersionInfoW.argtypes = [
        ctypes.c_wchar_p,
        wintypes.DWORD,
        wintypes.DWORD,
        ctypes.c_void_p,
    ]
    _version.GetFileVersionInfoW.restype = wintypes.BOOL
    _version.VerQueryValueW.argtypes = [
        ctypes.c_void_p,
        ctypes.c_wchar_p,
        ctypes.POINTER(ctypes.c_void_p),
        ctypes.POINTER(wintypes.UINT),
    ]
    _version.VerQueryValueW.restype = wintypes.BOOL

    class _VS_FIXEDFILEINFO(ctypes.Structure):
        _fields_ = [
            ("dwSignature", wintypes.DWORD),
            ("dwStrucVersion", wintypes.DWORD),
            ("dwFileVersionMS", wintypes.DWORD),
            ("dwFileVersionLS", wintypes.DWORD),
            ("dwProductVersionMS", wintypes.DWORD),
            ("dwProductVersionLS", wintypes.DWORD),
            ("dwFileFlagsMask", wintypes.DWORD),
            ("dwFileFlags", wintypes.DWORD),
            ("dwFileOS", wintypes.DWORD),
            ("dwFileType", wintypes.DWORD),
            ("dwFileSubtype", wintypes.DWORD),
            ("dwFileDateMS", wintypes.DWORD),
            ("dwFileDateLS", wintypes.DWORD),
        ]

    _dbghelp.SymInitializeW.argtypes = [wintypes.HANDLE, ctypes.c_wchar_p, wintypes.BOOL]
    _dbghelp.SymInitializeW.restype = wintypes.BOOL
    _dbghelp.SymCleanup.argtypes = [wintypes.HANDLE]
    _dbghelp.SymCleanup.restype = wintypes.BOOL
    _dbghelp.SymFunctionTableAccess64.argtypes = [wintypes.HANDLE, ctypes.c_uint64]
    _dbghelp.SymFunctionTableAccess64.restype = ctypes.c_void_p
    _dbghelp.SymGetModuleBase64.argtypes = [wintypes.HANDLE, ctypes.c_uint64]
    _dbghelp.SymGetModuleBase64.restype = ctypes.c_uint64
    _dbghelp.SymFromAddrW.argtypes = [
        wintypes.HANDLE,
        ctypes.c_uint64,
        ctypes.POINTER(ctypes.c_uint64),
        ctypes.POINTER(_SYMBOL_INFOW),
    ]
    _dbghelp.SymFromAddrW.restype = wintypes.BOOL
    _dbghelp.StackWalk64.argtypes = [
        wintypes.DWORD,
        wintypes.HANDLE,
        wintypes.HANDLE,
        ctypes.POINTER(_STACKFRAME64),
        ctypes.c_void_p,
        ctypes.c_void_p,
        ctypes.c_void_p,
        ctypes.c_void_p,
        ctypes.c_void_p,
    ]
    _dbghelp.StackWalk64.restype = wintypes.BOOL
else:
    _kernel32 = None
    _user32 = None
    _advapi32 = None
    _psapi = None
    _dbghelp = None
    _version = None


def get_process_times(pid: int) -> Optional[dict[str, Any]]:
    """Query Win32 creation, exit, kernel, and user times for one exact PID."""
    if not IS_WINDOWS or _kernel32 is None or not isinstance(pid, int) or pid <= 0:
        return None
    handle = _kernel32.OpenProcess(_PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not handle:
        return None
    try:
        c, e, k, u = _FILETIME(), _FILETIME(), _FILETIME(), _FILETIME()
        if not _kernel32.GetProcessTimes(
            handle, ctypes.byref(c), ctypes.byref(e), ctypes.byref(k), ctypes.byref(u),
        ):
            return None
        creation_ft = _filetime_to_int(c.dwLowDateTime, c.dwHighDateTime)
        exit_ft = _filetime_to_int(e.dwLowDateTime, e.dwHighDateTime)
        kernel_ft = _filetime_to_int(k.dwLowDateTime, k.dwHighDateTime)
        user_ft = _filetime_to_int(u.dwLowDateTime, u.dwHighDateTime)
        return {
            "creation_filetime": creation_ft,
            "creation_utc": filetime_to_iso(creation_ft),
            "exit_utc": filetime_to_iso(exit_ft),
            "kernel_ms": round(kernel_ft / 10_000.0, 3),
            "user_ms": round(user_ft / 10_000.0, 3),
        }
    except Exception:
        return None
    finally:
        _kernel32.CloseHandle(handle)


def list_pid_windows(pid: int, *, limit: int = 32) -> list[dict[str, Any]]:
    """List visible and hidden top-level windows owned strictly by ``pid``."""
    if not IS_WINDOWS or _user32 is None or not isinstance(pid, int) or pid <= 0:
        return []
    windows: list[dict[str, Any]] = []

    def _callback(hwnd: int, _lparam: int) -> bool:
        if len(windows) >= limit:
            return False
        try:
            win_pid = wintypes.DWORD()
            tid = _user32.GetWindowThreadProcessId(hwnd, ctypes.byref(win_pid))
            if int(win_pid.value) != pid:
                return True
            class_buf = ctypes.create_unicode_buffer(256)
            _user32.GetClassNameW(hwnd, class_buf, 256)
            length = _user32.GetWindowTextLengthW(hwnd)
            title = ""
            if length > 0:
                title_buf = ctypes.create_unicode_buffer(min(length, 255) + 1)
                _user32.GetWindowTextW(hwnd, title_buf, len(title_buf))
                title = title_buf.value
            windows.append({
                "hwnd": int(hwnd),
                "tid": int(tid),
                "visible": bool(_user32.IsWindowVisible(hwnd)),
                "enabled": bool(_user32.IsWindowEnabled(hwnd)),
                "class_name": class_buf.value,
                "title": title,
            })
        except Exception:
            pass
        return True

    try:
        _user32.EnumWindows(_EnumWindowsProc(_callback), 0)
    except Exception:
        return windows
    return windows


def _walk_thread_stack_modules(pid: int, tid: int, *, max_frames: int = 24) -> list[str]:
    """Capture bounded x64 module+RVA stack frames for one thread of ``pid``."""
    if (
        not IS_WINDOWS
        or _kernel32 is None
        or _psapi is None
        or _dbghelp is None
        or sys.maxsize <= 2**32
    ):
        return []
    proc = _kernel32.OpenProcess(_PROCESS_QUERY_INFORMATION | _PROCESS_VM_READ, False, pid)
    if not proc:
        return []
    th = _kernel32.OpenThread(
        _THREAD_GET_CONTEXT | _THREAD_SUSPEND_RESUME | _THREAD_QUERY_INFORMATION,
        False,
        tid,
    )
    if not th:
        _kernel32.CloseHandle(proc)
        return []

    mods: list[tuple[int, int, str]] = []
    try:
        arr = (wintypes.HMODULE * 512)()
        needed = wintypes.DWORD(0)
        if _psapi.EnumProcessModules(proc, arr, ctypes.sizeof(arr), ctypes.byref(needed)):
            count = min(needed.value // ctypes.sizeof(wintypes.HMODULE), 512)
            for idx in range(count):
                mi = _MODULEINFO()
                if _psapi.GetModuleInformation(proc, arr[idx], ctypes.byref(mi), ctypes.sizeof(mi)):
                    name_buf = ctypes.create_unicode_buffer(256)
                    _psapi.GetModuleBaseNameW(proc, arr[idx], name_buf, 256)
                    base = int(mi.lpBaseOfDll or 0)
                    if base:
                        mods.append((base, base + int(mi.SizeOfImage), name_buf.value))

        def _format_addr(addr: int) -> str:
            label = f"0x{addr:x}"
            for base, end, name in mods:
                if base <= addr < end:
                    label = f"{name}+0x{addr - base:x}"
                    break
            sym = _SYMBOL_INFOW()
            sym.SizeOfStruct = 88
            sym.MaxNameLen = 255
            disp = ctypes.c_uint64(0)
            if _dbghelp.SymFromAddrW(proc, addr, ctypes.byref(disp), ctypes.byref(sym)):
                return f"{label} ({sym.Name}+0x{disp.value:x})"
            return label

        frames: list[str] = []
        # Invade process modules so StackWalk64 has x64 unwind (.pdata) tables
        # and can walk past KERNELBASE/ntdll into Office/Excel frames.
        sym_ok = bool(_dbghelp.SymInitializeW(proc, None, True))
        suspended = _kernel32.SuspendThread(th) != 0xFFFFFFFF
        try:
            if not suspended:
                return []
            raw_buf = (ctypes.c_byte * (ctypes.sizeof(_CONTEXT64) + 16))()
            aligned_addr = (ctypes.addressof(raw_buf) + 15) & ~15
            ctx = _CONTEXT64.from_address(aligned_addr)
            ctx.ContextFlags = _CONTEXT_FULL_AMD64
            if not _kernel32.GetThreadContext(th, ctypes.c_void_p(aligned_addr)):
                return []

            sf = _STACKFRAME64()
            sf.AddrPC.Offset = ctx.Rip
            sf.AddrPC.Mode = _ADDR_MODE_FLAT
            sf.AddrFrame.Offset = ctx.Rbp
            sf.AddrFrame.Mode = _ADDR_MODE_FLAT
            sf.AddrStack.Offset = ctx.Rsp
            sf.AddrStack.Mode = _ADDR_MODE_FLAT

            for _ in range(max_frames):
                ok = _dbghelp.StackWalk64(
                    _IMAGE_FILE_MACHINE_AMD64,
                    proc,
                    th,
                    ctypes.byref(sf),
                    ctypes.c_void_p(aligned_addr),
                    None,
                    _dbghelp.SymFunctionTableAccess64,
                    _dbghelp.SymGetModuleBase64,
                    None,
                )
                if not ok or sf.AddrPC.Offset == 0:
                    break
                frames.append(_format_addr(int(sf.AddrPC.Offset)))
            return frames
        finally:
            if suspended:
                _kernel32.ResumeThread(th)
            if sym_ok:
                _dbghelp.SymCleanup(proc)
    except Exception:
        return []
    finally:
        _kernel32.CloseHandle(th)
        _kernel32.CloseHandle(proc)


_OFFICE_VERSION_MODULES = frozenset({
    "excel.exe",
    "mso.dll",
    "mso20win32client.dll",
    "mso30win32client.dll",
    "mso40uiwin32client.dll",
    "mso98win32client.dll",
    "msoaria.dll",
})


def _snapshot_pid_tids(pid: int) -> Optional[list[int]]:
    """Return all thread IDs owned strictly by ``pid`` using Toolhelp32."""
    if not IS_WINDOWS or _kernel32 is None or not isinstance(pid, int) or pid <= 0:
        return None
    snap = _kernel32.CreateToolhelp32Snapshot(_TH32CS_SNAPTHREAD, 0)
    if snap == _INVALID_HANDLE_VALUE or not snap:
        return None
    tids: list[int] = []
    try:
        entry = _THREADENTRY32()
        entry.dwSize = ctypes.sizeof(_THREADENTRY32)
        if _kernel32.Thread32First(snap, ctypes.byref(entry)):
            while True:
                if int(entry.th32OwnerProcessID) == pid:
                    tids.append(int(entry.th32ThreadID))
                if not _kernel32.Thread32Next(snap, ctypes.byref(entry)):
                    break
        return tids
    except Exception:
        return None
    finally:
        _kernel32.CloseHandle(snap)


def get_pid_thread_ids(pid: int) -> Optional[frozenset[int]]:
    """Return the live threads for one exact PID, independent of enumeration order."""
    tids = _snapshot_pid_tids(pid)
    return frozenset(tids) if tids is not None else None


def _file_version_string(file_path: str) -> Optional[str]:
    """Read the Win32 fixed file version string (a.b.c.d) from an executable/DLL."""
    if not IS_WINDOWS or _version is None or not file_path:
        return None
    try:
        dummy = wintypes.DWORD(0)
        size = int(_version.GetFileVersionInfoSizeW(file_path, ctypes.byref(dummy)))
        if size <= 0:
            return None
        buf = ctypes.create_string_buffer(size)
        if not _version.GetFileVersionInfoW(file_path, 0, size, buf):
            return None
        val_ptr = ctypes.c_void_p()
        val_len = wintypes.UINT(0)
        if not _version.VerQueryValueW(
            buf, "\\", ctypes.byref(val_ptr), ctypes.byref(val_len),
        ):
            return None
        if not val_ptr.value or val_len.value < ctypes.sizeof(_VS_FIXEDFILEINFO):
            return None
        ffi = _VS_FIXEDFILEINFO.from_address(val_ptr.value)
        return (
            f"{(ffi.dwFileVersionMS >> 16) & 0xFFFF}."
            f"{ffi.dwFileVersionMS & 0xFFFF}."
            f"{(ffi.dwFileVersionLS >> 16) & 0xFFFF}."
            f"{ffi.dwFileVersionLS & 0xFFFF}"
        )
    except Exception:
        return None


def get_office_module_versions(pid: int) -> dict[str, str]:
    """Return file versions for Excel and key Office DLLs loaded in ``pid``."""
    if (
        not IS_WINDOWS
        or _kernel32 is None
        or _psapi is None
        or _version is None
        or not isinstance(pid, int)
        or pid <= 0
    ):
        return {}
    proc = _kernel32.OpenProcess(_PROCESS_QUERY_INFORMATION | _PROCESS_VM_READ, False, pid)
    if not proc:
        return {}
    versions: dict[str, str] = {}
    try:
        arr = (wintypes.HMODULE * 512)()
        needed = wintypes.DWORD(0)
        if not _psapi.EnumProcessModules(proc, arr, ctypes.sizeof(arr), ctypes.byref(needed)):
            return {}
        count = min(needed.value // ctypes.sizeof(wintypes.HMODULE), 512)
        for idx in range(count):
            base_buf = ctypes.create_unicode_buffer(256)
            if not _psapi.GetModuleBaseNameW(proc, arr[idx], base_buf, 256):
                continue
            base_name = base_buf.value
            if base_name.lower() not in _OFFICE_VERSION_MODULES:
                continue
            path_buf = ctypes.create_unicode_buffer(1024)
            if not _psapi.GetModuleFileNameExW(proc, arr[idx], path_buf, 1024):
                continue
            ver = _file_version_string(path_buf.value)
            if ver:
                versions[base_name] = ver
        return versions
    except Exception:
        return versions
    finally:
        _kernel32.CloseHandle(proc)


def collect_pid_thread_diagnostics(
    pid: int,
    *,
    main_tid: Optional[int] = None,
    include_wct: bool = True,
    include_main_stack: bool = False,
    max_reported_threads: int = 12,
) -> dict[str, Any]:
    """Summarize threads and optional Wait Chain Traversal for one exact PID."""
    tids = _snapshot_pid_tids(pid)
    if tids is None:
        return {}

    tids_before_set = set(tids)
    report: dict[str, Any] = {
        "thread_count": len(tids),
        "thread_ids": sorted(tids),
    }
    if main_tid is not None:
        report["main_tid"] = main_tid
        report["main_thread_alive"] = main_tid in tids

    wct_handle = (
        _advapi32.OpenThreadWaitChainSession(0, None)
        if include_wct and _advapi32 is not None
        else None
    )
    thread_entries: list[dict[str, Any]] = []
    blocked_count = 0
    deadlock_count = 0
    try:
        for tid in tids:
            item: dict[str, Any] = {"tid": tid}
            th = _kernel32.OpenThread(_THREAD_QUERY_LIMITED_INFORMATION, False, tid)
            if th:
                try:
                    c, e, k, u = _FILETIME(), _FILETIME(), _FILETIME(), _FILETIME()
                    if _kernel32.GetThreadTimes(
                        th, ctypes.byref(c), ctypes.byref(e), ctypes.byref(k), ctypes.byref(u),
                    ):
                        item["kernel_ms"] = round(_filetime_to_int(k.dwLowDateTime, k.dwHighDateTime) / 10_000.0, 3)
                        item["user_ms"] = round(_filetime_to_int(u.dwLowDateTime, u.dwHighDateTime) / 10_000.0, 3)
                except Exception:
                    pass
                finally:
                    _kernel32.CloseHandle(th)

            if wct_handle:
                try:
                    node_count = wintypes.DWORD(_MAX_WAITCHAIN_NODES)
                    nodes = (_WAITCHAIN_NODE_INFO * _MAX_WAITCHAIN_NODES)()
                    is_cycle = wintypes.BOOL(False)
                    if _advapi32.GetThreadWaitChain(
                        wct_handle,
                        0,
                        0x7,  # WCT_OUT_OF_PROC_FLAG | WCT_OUT_OF_PROC_COM_FLAG | WCT_OUT_OF_PROC_CS_FLAG
                        tid,
                        ctypes.byref(node_count),
                        nodes,
                        ctypes.byref(is_cycle),
                    ):
                        chain: list[dict[str, Any]] = []
                        is_blocked = False
                        for idx in range(min(int(node_count.value), _MAX_WAITCHAIN_NODES)):
                            node = nodes[idx]
                            otype = _WCT_OBJECT_TYPES.get(node.ObjectType, f"Type({node.ObjectType})")
                            ostatus = _WCT_OBJECT_STATUS.get(node.ObjectStatus, f"Status({node.ObjectStatus})")
                            if ostatus == "Blocked" or otype != "Thread":
                                is_blocked = True
                            node_dict: dict[str, Any] = {"type": otype, "status": ostatus}
                            if otype == "Thread":
                                node_dict["pid"] = int(node.u.ThreadObject.ProcessId)
                                node_dict["tid"] = int(node.u.ThreadObject.ThreadId)
                            else:
                                obj_name = node.u.LockObject.ObjectName
                                if obj_name:
                                    node_dict["object_name"] = obj_name
                            chain.append(node_dict)
                        if is_blocked:
                            blocked_count += 1
                        if is_cycle.value:
                            deadlock_count += 1
                        item["wct_cycle"] = bool(is_cycle.value)
                        item["wct"] = chain
                except Exception:
                    pass
            thread_entries.append(item)
    finally:
        if wct_handle and _advapi32 is not None:
            _advapi32.CloseThreadWaitChainSession(wct_handle)

    # Prioritize main thread, deadlocked threads, multi-node WCT chains, and highest-CPU threads
    def _sort_key(entry: dict[str, Any]) -> tuple[int, int, int, float]:
        is_main = 1 if main_tid is not None and entry["tid"] == main_tid else 0
        is_cycle = 1 if entry.get("wct_cycle") else 0
        multi_node = 1 if len(entry.get("wct") or ()) > 1 else 0
        cpu = float(entry.get("kernel_ms", 0.0)) + float(entry.get("user_ms", 0.0))
        return (is_main, is_cycle, multi_node, cpu)

    thread_entries.sort(key=_sort_key, reverse=True)
    report["blocked_thread_count"] = blocked_count
    report["deadlock_thread_count"] = deadlock_count
    report["threads"] = thread_entries[:max_reported_threads]

    if include_main_stack:
        if main_tid is not None and main_tid in tids:
            stack = _walk_thread_stack_modules(pid, main_tid)
            if stack:
                report["main_thread_stack"] = stack
        # Also capture up to 4 highest-CPU blocked non-main threads right before
        # forced termination so cross-thread waits (e.g. OfficeWebServiceApi or
        # deferred Office initialization workers) expose both sides of the wait.
        extra_stacks: dict[str, list[str]] = {}
        for thread_entry in thread_entries:
            tid = int(thread_entry["tid"])
            if main_tid is not None and tid == main_tid:
                continue
            wct_nodes = thread_entry.get("wct") or ()
            is_blocked = any(
                n.get("status") == "Blocked" or n.get("type") != "Thread"
                for n in wct_nodes
            )
            if not is_blocked:
                continue
            stack = _walk_thread_stack_modules(pid, tid, max_frames=20)
            if stack:
                extra_stacks[str(tid)] = stack
            if len(extra_stacks) >= 4:
                break
        if extra_stacks:
            report["blocked_thread_stacks"] = extra_stacks

    if include_wct or include_main_stack:
        tids_after = _snapshot_pid_tids(pid)
        if tids_after is not None:
            tids_after_set = set(tids_after)
            report["diagnostic_thread_perturbation"] = {
                "thread_count_before": len(tids),
                "thread_count_after": len(tids_after),
                "altered_thread_count": len(tids_after) != len(tids),
                "new_tids_during_collection": sorted(tids_after_set - tids_before_set),
                "gone_tids_during_collection": sorted(tids_before_set - tids_after_set),
            }
    return report


def collect_process_snapshot(
    pid: int,
    *,
    expected_creation_filetime: Optional[int] = None,
    main_tid: Optional[int] = None,
    include_wct: bool = True,
    include_main_stack: bool = False,
) -> dict[str, Any]:
    """Collect a bounded, PID-scoped forensic snapshot for an overdue Excel process."""
    snapshot: dict[str, Any] = {
        "pid": pid,
        "captured_utc": utc_now_iso(),
    }
    times = get_process_times(pid)
    if times is not None:
        snapshot["process_times"] = {
            "creation_utc": times["creation_utc"],
            "exit_utc": times["exit_utc"],
            "kernel_ms": times["kernel_ms"],
            "user_ms": times["user_ms"],
        }
        if expected_creation_filetime is not None:
            snapshot["identity_matches_launch"] = (
                times["creation_filetime"] == expected_creation_filetime
            )
            if not snapshot["identity_matches_launch"]:
                # Guard against PID reuse: do not inspect an unrelated process.
                return snapshot
    snapshot["windows"] = list_pid_windows(pid)
    snapshot["thread_state"] = collect_pid_thread_diagnostics(
        pid,
        main_tid=main_tid,
        include_wct=include_wct,
        include_main_stack=include_main_stack,
    )
    return snapshot


def compute_snapshot_delta(
    mid_wait: Optional[dict[str, Any]],
    pre_terminate: Optional[dict[str, Any]],
) -> Optional[dict[str, Any]]:
    """Summarize CPU, thread-count, and window changes between two snapshots."""
    if not isinstance(mid_wait, dict) or not isinstance(pre_terminate, dict):
        return None
    if (
        mid_wait.get("identity_matches_launch") is False
        or pre_terminate.get("identity_matches_launch") is False
    ):
        return None

    delta: dict[str, Any] = {}
    mid_elapsed = mid_wait.get("elapsed_seconds")
    pre_elapsed = pre_terminate.get("elapsed_seconds")
    if isinstance(mid_elapsed, (int, float)) and isinstance(pre_elapsed, (int, float)):
        delta["elapsed_delta_seconds"] = round(float(pre_elapsed) - float(mid_elapsed), 3)

    mid_times = mid_wait.get("process_times")
    pre_times = pre_terminate.get("process_times")
    if isinstance(mid_times, dict) and isinstance(pre_times, dict):
        if "kernel_ms" in mid_times and "kernel_ms" in pre_times:
            delta["kernel_ms_delta"] = round(
                float(pre_times["kernel_ms"]) - float(mid_times["kernel_ms"]), 3,
            )
        if "user_ms" in mid_times and "user_ms" in pre_times:
            delta["user_ms_delta"] = round(
                float(pre_times["user_ms"]) - float(mid_times["user_ms"]), 3,
            )
        if "kernel_ms_delta" in delta and "user_ms_delta" in delta:
            delta["total_cpu_ms_delta"] = round(
                delta["kernel_ms_delta"] + delta["user_ms_delta"], 3,
            )

    mid_threads = mid_wait.get("thread_state")
    pre_threads = pre_terminate.get("thread_state")
    if isinstance(mid_threads, dict) and isinstance(pre_threads, dict):
        if "thread_count" in mid_threads and "thread_count" in pre_threads:
            delta["thread_count_delta"] = int(pre_threads["thread_count"]) - int(
                mid_threads["thread_count"]
            )
        mid_tids = mid_threads.get("thread_ids")
        pre_tids = pre_threads.get("thread_ids")
        if isinstance(mid_tids, list) and isinstance(pre_tids, list):
            mid_set = {int(t) for t in mid_tids}
            pre_set = {int(t) for t in pre_tids}
            delta["appeared_tids"] = sorted(pre_set - mid_set)
            delta["disappeared_tids"] = sorted(mid_set - pre_set)
        mid_main_stack = mid_threads.get("main_thread_stack")
        pre_main_stack = pre_threads.get("main_thread_stack")
        if isinstance(mid_main_stack, list) and isinstance(pre_main_stack, list):
            delta["main_thread_stack_unchanged"] = mid_main_stack == pre_main_stack
        mid_blk = mid_threads.get("blocked_thread_stacks")
        pre_blk = pre_threads.get("blocked_thread_stacks")
        if isinstance(mid_blk, dict) and isinstance(pre_blk, dict):
            changes: dict[str, str] = {}
            for tid_key in sorted(set(mid_blk) | set(pre_blk)):
                if tid_key in mid_blk and tid_key in pre_blk:
                    changes[tid_key] = (
                        "unchanged" if mid_blk[tid_key] == pre_blk[tid_key] else "changed"
                    )
                elif tid_key in pre_blk:
                    changes[tid_key] = "appeared"
                else:
                    changes[tid_key] = "disappeared"
            delta["blocked_thread_stack_changes"] = changes

    mid_windows = mid_wait.get("windows")
    pre_windows = pre_terminate.get("windows")
    if isinstance(mid_windows, list) and isinstance(pre_windows, list):
        mid_sig = [
            (w.get("hwnd"), w.get("class_name"), w.get("visible"), w.get("title"))
            for w in mid_windows
        ]
        pre_sig = [
            (w.get("hwnd"), w.get("class_name"), w.get("visible"), w.get("title"))
            for w in pre_windows
        ]
        delta["windows_unchanged"] = mid_sig == pre_sig
        delta["window_count_delta"] = len(pre_windows) - len(mid_windows)

    return delta or None
