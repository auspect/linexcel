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
#: What GetTokenInformation and SetTokenInformation read and write.
TOKEN_USER, TOKEN_OWNER, TOKEN_DEFAULT_DACL = 1, 4, 6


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
    # What an administrator's process creates belongs to the group Administrators
    # and is open to it alone: without that group, the command could not even open
    # its own token. From here on it belongs to the user, and so it does for the
    # command, whose token is a copy of this one.
    size = w.DWORD()
    advapi.GetTokenInformation(own, TOKEN_USER, None, 0, ctypes.byref(size))
    user = ctypes.create_string_buffer(size.value)
    checked(advapi.GetTokenInformation(own, TOKEN_USER, user, size, ctypes.byref(size)))
    owner = ctypes.c_void_p.from_buffer(user)
    name = w.LPWSTR()
    checked(advapi.ConvertSidToStringSidW(owner, ctypes.byref(name)))
    access, acl, flag = ctypes.c_void_p(), ctypes.c_void_p(), w.BOOL()
    checked(
        advapi.ConvertStringSecurityDescriptorToSecurityDescriptorW(
            w.LPCWSTR(f"D:(A;;GA;;;{name.value})(A;;GA;;;SY)"),
            1,
            ctypes.byref(access),
            None,
        )
    )
    checked(
        advapi.GetSecurityDescriptorDacl(
            access, ctypes.byref(flag), ctypes.byref(acl), ctypes.byref(flag)
        )
    )
    for kind, value in ((TOKEN_OWNER, owner), (TOKEN_DEFAULT_DACL, acl)):
        pointer = ctypes.byref(value)
        checked(advapi.SetTokenInformation(own, kind, pointer, ctypes.sizeof(value)))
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
