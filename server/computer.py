"""How full the memory of this computer is, how busy its processor is, and which programs use most of the memory. Asked from Windows itself; on another system there is nothing to show."""
import collections
import contextlib
import ctypes
import functools
import ntpath
import os
import sys
import time

HERE = sys.platform == "win32"
FULL, HIGH, LESS = 95, 85, 5  # percent of the memory: Excel can freeze, Excel can get slow, and how far below it has to go before that is over
EVERY, LONG = 2, 5            # seconds between two looks, and how many looks in a row before the user hears about it
GB = 2**30
U32, U64, HANDLE = ctypes.c_uint32, ctypes.c_uint64, ctypes.c_void_p


class Memory(ctypes.Structure):
    _fields_ = [("size", U32), ("percent", U32)] + [(n, U64) for n in ("total", "free", "page_total", "page_free", "own_total", "own_free", "extended")]


class Process(ctypes.Structure):
    _fields_ = [("size", U32), ("usage", U32), ("id", U32), ("heap", ctypes.c_size_t), ("module", U32), ("threads", U32), ("parent", U32),
                ("priority", ctypes.c_int32), ("flags", U32), ("exe", ctypes.c_wchar * 260)]


class Used(ctypes.Structure):
    _fields_ = [("size", U32), ("faults", U32)] + [(n, ctypes.c_size_t) for n in ("peak", "working", "a", "b", "c", "d", "pagefile", "peak_pagefile", "private", "private_working")] + [("shared", U64)]


if HERE:
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.OpenProcess.restype = kernel.CreateToolhelp32Snapshot.restype = HANDLE
    kernel.CloseHandle.argtypes = [HANDLE]
    kernel.Process32FirstW.argtypes = kernel.Process32NextW.argtypes = [HANDLE, ctypes.POINTER(Process)]
    kernel.K32GetProcessMemoryInfo.argtypes = [HANDLE, ctypes.POINTER(Used), U32]
    kernel.QueryFullProcessImageNameW.argtypes = [HANDLE, U32, ctypes.c_wchar_p, ctypes.POINTER(U32)]


def memory():
    """(percent in use, bytes in use, bytes in all)"""
    m = Memory(size=ctypes.sizeof(Memory))
    if not kernel.GlobalMemoryStatusEx(ctypes.byref(m)):
        raise ctypes.WinError(ctypes.get_last_error())
    return m.percent, m.total - m.free, m.total


def clock():
    """Time that the processor was idle, and time in all, since Windows started."""
    idle, system, user = U64(), U64(), U64()
    kernel.GetSystemTimes(ctypes.byref(idle), ctypes.byref(system), ctypes.byref(user))
    return idle.value, system.value + user.value  # the time of the system has the idle time in it


@functools.lru_cache(200)
def title(path):
    """The name of a program as the Task Manager shows it."""
    with contextlib.suppress(Exception):
        import win32api
        language, page = win32api.GetFileVersionInfo(path, "\\VarFileInfo\\Translation")[0]
        if name := (win32api.GetFileVersionInfo(path, f"\\StringFileInfo\\{language:04x}{page:04x}\\FileDescription") or "").strip():
            return {"Microsoft Excel": "Excel"}.get(name, name)
    return ntpath.splitext(ntpath.basename(path))[0]


def processes():
    """Every process of this user: {id: (parent, path, bytes)}. Those of Windows itself cannot be closed by the user, so they are left out."""
    out, mine, session = {}, U32(), U32()
    kernel.ProcessIdToSessionId(os.getpid(), ctypes.byref(mine))
    shot, p = kernel.CreateToolhelp32Snapshot(2, 0), Process(size=ctypes.sizeof(Process))
    try:
        more = kernel.Process32FirstW(shot, ctypes.byref(p))
        while more:
            handle = kernel.ProcessIdToSessionId(p.id, ctypes.byref(session)) and session.value == mine.value and kernel.OpenProcess(0x1000, False, p.id)
            if handle:
                path, size, used = ctypes.create_unicode_buffer(1024), U32(1024), Used()
                named = kernel.QueryFullProcessImageNameW(handle, 0, path, ctypes.byref(size))
                # What only this process uses, as in the Task Manager. A Windows of before 2023 does not know that number
                new = kernel.K32GetProcessMemoryInfo(handle, ctypes.byref(used), ctypes.sizeof(Used))
                if named and (new or kernel.K32GetProcessMemoryInfo(handle, ctypes.byref(used), Used.private_working.offset)):
                    out[p.id] = p.parent, path.value, used.private_working if new else used.working
                kernel.CloseHandle(handle)
            more = kernel.Process32NextW(shot, ctypes.byref(p))
    finally:
        kernel.CloseHandle(shot)
    return out


def programs(found, me, chats):
    """The three programs that use most memory: [{name, gb}]. This assistant and everything that it started is "Claude"; a web page inside a program counts for that program."""
    sums = collections.Counter()
    for i, (parent, path, size) in found.items():
        line = [i]  # the process, its parent, and so on
        while (up := found.get(line[-1], (0,))[0]) in found and up not in line:
            line.append(up)
        host = next((j for j in line if not found[j][1].lower().endswith("msedgewebview2.exe")), i)
        sums[f"Claude, {chats} chat{'' if chats == 1 else 's'}" if me in line else title(found[host][1])] += size
    return [{"name": n, "gb": round(b / GB, 1)} for n, b in sums.most_common(3)]


class Watch:
    """Looks every few seconds. level: "" when all is well, "high" or "full"."""

    def __init__(self):
        self.level, self.last, self.times, self.processor, self.most = "", collections.deque(maxlen=LONG), None, 0, {}

    def look(self):
        """True: the level has changed."""
        percent, _, _ = memory()
        idle, total = clock()
        if self.times and total > self.times[1]:
            self.processor = round(100 - 100 * (idle - self.times[0]) / (total - self.times[1]))
        self.times = idle, total
        today = time.strftime("%Y-%m-%d")
        if self.most.get("day") != today or percent > self.most["percent"]:
            self.most = {"day": today, "percent": percent, "at": time.strftime("%H:%M")}
        return self.judge(percent)

    def judge(self, percent):
        """A short peak says nothing, and around a limit the message may not come and go."""
        self.last.append(percent)
        old, low = self.level, min(self.last) if len(self.last) == LONG else 0
        full, high = FULL - LESS * (old == "full"), HIGH - LESS * (old != "")
        now = max(self.last) if old else low  # it is only over when the last looks were all below
        self.level = "full" if low >= FULL or old == "full" and now >= full else "high" if low >= HIGH or old and now >= high else ""
        return self.level != old

    def view(self, chats, idle):
        """For the page. idle: chats in other Excel windows that can be closed."""
        percent, used, total = memory()
        return {"level": self.level, "percent": percent, "used": round(used / GB, 1), "total": round(total / GB), "processor": self.processor,
                "programs": programs(processes(), os.getpid(), chats), "idle": idle, "most": self.most}
