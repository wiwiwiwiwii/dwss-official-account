"""Win32 ABI structures and lazy function bindings for the platform adapter."""

from __future__ import annotations

import ctypes
from collections.abc import Sequence
from typing import Protocol, runtime_checkable


@runtime_checkable
class NativeCallable(Protocol):
    """Callable loaded from a native module or DLL."""

    def __call__(self, *_args: object, **_kwargs: object) -> object: ...


@runtime_checkable
class _CtypesFn(Protocol):
    argtypes: Sequence[object] | None
    restype: object | None

    def __call__(self, *_args: object, **_kwargs: object) -> object: ...


class ProcessEntry32W(ctypes.Structure):
    """Win32 PROCESSENTRY32W layout for process snapshots."""

    _fields_ = [
        ("dwSize", ctypes.c_uint32),
        ("cntUsage", ctypes.c_uint32),
        ("th32ProcessID", ctypes.c_uint32),
        ("th32DefaultHeapID", ctypes.c_size_t),
        ("th32ModuleID", ctypes.c_uint32),
        ("cntThreads", ctypes.c_uint32),
        ("th32ParentProcessID", ctypes.c_uint32),
        ("pcPriClassBase", ctypes.c_long),
        ("dwFlags", ctypes.c_uint32),
        ("szExeFile", ctypes.c_wchar * 260),
    ]


class MemoryStatusEx(ctypes.Structure):
    """Win32 MEMORYSTATUSEX layout for physical and virtual memory status."""

    _fields_ = [
        ("dwLength", ctypes.c_uint32),
        ("dwMemoryLoad", ctypes.c_uint32),
        ("ullTotalPhys", ctypes.c_uint64),
        ("ullAvailPhys", ctypes.c_uint64),
        ("ullTotalPageFile", ctypes.c_uint64),
        ("ullAvailPageFile", ctypes.c_uint64),
        ("ullTotalVirtual", ctypes.c_uint64),
        ("ullAvailVirtual", ctypes.c_uint64),
        ("ullAvailExtendedVirtual", ctypes.c_uint64),
    ]


def load_win_dll(name: str) -> object | None:
    """Load a DLL with last-error tracking or return None if unavailable."""
    factory = ctypes.__dict__.get("WinDLL")
    if not isinstance(factory, NativeCallable):
        return None
    try:
        return factory(name, use_last_error=True)
    except OSError:
        return None


def get_last_error() -> int:
    """Return ctypes' thread-local Win32 error code, or zero if unavailable."""
    getter = ctypes.__dict__.get("get_last_error")
    code = getter() if isinstance(getter, NativeCallable) else 0
    return code if isinstance(code, int) else 0


def find_callable(dll: object | None, name: str) -> NativeCallable | None:
    """Find a callable export in a native module or DLL."""
    candidate: object = getattr(dll, name, None) if dll is not None else None
    return candidate if isinstance(candidate, NativeCallable) else None


def configure_function(
    fn: NativeCallable,
    args: Sequence[object] | None = None,
    res: object | None = None,
) -> None:
    """Apply argument and result types to a ctypes function when supplied."""
    if isinstance(fn, _CtypesFn):
        if args is not None:
            fn.argtypes = list(args)
        if res is not None:
            fn.restype = res
