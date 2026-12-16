"""Run a command that cannot drive the Excel installed on this machine.

    python without_office.py COMMAND [ARGUMENT ...]

An agent that finds Excel recalculates a workbook through COM, and the measure
then depends on the software of one machine. Windows starts a COM server only
for a process whose token holds the group INTERACTIVE, SYSTEM or Administrators.
The command runs here with the token of the user, less those groups: it keeps
the files, the network and the stored credentials of the user, its children
inherit the same token, and no other process is affected. Elsewhere than on
Windows there is no COM and the command runs as it is.
"""

from __future__ import annotations

import subprocess
import sys

#: INTERACTIVE, CONSOLE LOGON and Administrators.
GROUPS = ("S-1-5-4", "S-1-2-1", "S-1-5-32-544")


def run(command: list[str]) -> int:
    """Run ``command`` in the current folder and environment; its exit status."""
    if sys.platform != "win32":
        return subprocess.run(command).returncode
    import ctypes
    from ctypes import wintypes as w

    advapi = ctypes.WinDLL("advapi32", use_last_error=True)
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)

    class SidAndAttributes(ctypes.Structure):
        _fields_ = [("sid", ctypes.c_void_p), ("attributes", w.DWORD)]

    class StartupInfo(ctypes.Structure):
        _fields_ = [
            ("cb", w.DWORD),
            *((name, w.LPWSTR) for name in ("reserved", "desktop", "title")),
            *((f"place{n}", w.DWORD) for n in range(8)),
            ("show", w.WORD),
            ("reserved2", w.WORD),
            *((name, ctypes.c_void_p) for name in ("more", "stdin", "stdout", "err")),
        ]

    class ProcessInformation(ctypes.Structure):
        _fields_ = [
            ("process", w.HANDLE),
            ("thread", w.HANDLE),
            ("pid", w.DWORD),
            ("tid", w.DWORD),
        ]

    def checked(result: int) -> None:
        if not result:
            raise ctypes.WinError(ctypes.get_last_error())

    kernel.GetCurrentProcess.restype = w.HANDLE
    own, token = w.HANDLE(), w.HANDLE()
    # TOKEN_QUERY | TOKEN_DUPLICATE | TOKEN_ASSIGN_PRIMARY | TOKEN_ADJUST_DEFAULT
    checked(
        advapi.OpenProcessToken(
            w.HANDLE(kernel.GetCurrentProcess()), 0x8B, ctypes.byref(own)
        )
    )
    denied = (SidAndAttributes * len(GROUPS))()
    for entry, name in zip(denied, GROUPS, strict=True):
        sid = ctypes.c_void_p()
        checked(advapi.ConvertStringSidToSidW(w.LPCWSTR(name), ctypes.byref(sid)))
        entry.sid = sid.value
    checked(
        advapi.CreateRestrictedToken(
            own, 0, len(GROUPS), denied, 0, None, 0, None, ctypes.byref(token)
        )
    )
    startup, process = StartupInfo(), ProcessInformation()
    startup.cb = ctypes.sizeof(startup)
    line = ctypes.create_unicode_buffer(subprocess.list2cmdline(command))
    checked(
        advapi.CreateProcessAsUserW(
            token, None, line, None, None, True, 0, None, None,
            ctypes.byref(startup), ctypes.byref(process),
        )
    )  # fmt: skip
    status = w.DWORD()
    kernel.WaitForSingleObject(w.HANDLE(process.process), w.DWORD(0xFFFFFFFF))
    checked(kernel.GetExitCodeProcess(w.HANDLE(process.process), ctypes.byref(status)))
    return status.value


if __name__ == "__main__":
    sys.exit(run(sys.argv[1:]))
