"""python test/test_setup.py   (offline, Windows only)
The add-in in the list of Excel: setup/excel.ps1 on a made-up list in the registry."""
import subprocess
import sys
from pathlib import Path

if sys.platform != "win32":
    print("ALL PASS (skipped: only on Windows)")
    sys.exit()
import winreg

SCRIPT = Path(__file__).resolve().parents[1] / "setup" / "excel.ps1"
TOP = r"Software\Claude x Databricks test"
MINE, X86, ELSEWHERE = r"C:\Thử [1]\Claude x Databricks.xll", r"C:\Thử [1]\addin\x86\Claude x Databricks.xll", r"D:\old\Claude x Databricks.xll"
SOLVER, OTHER = r"C:\Office\SOLVER.XLAM", '/R "C:\\Other tool.xll"'
bad = []


def fill(name, values):
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, TOP + "\\" + name) as k:
        for n, v in values.items():
            winreg.SetValueEx(k, n, 0, winreg.REG_SZ, v)


def read(name):
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, TOP + "\\" + name) as k:
        return {n: v for n, v, _ in (winreg.EnumValue(k, i) for i in range(winreg.QueryInfoKey(k)[1]))}


def clean():
    for name in ("\\Options", "\\Add-in Manager", ""):
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, TOP + name)
        except FileNotFoundError:
            pass


def check(what, before, xll, after, unticked=(), left=()):
    """before and after: the list of Excel. unticked and left: the add-ins without a tick"""
    clean()
    if before is not None:
        fill("Options", before)
        fill("Add-in Manager", dict.fromkeys(unticked, ""))
    this = f"'{xll}'" if xll else ""
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command",
                        f"$ErrorActionPreference = 'Stop'; . '{SCRIPT}'; $excelKey = 'HKCU:\\{TOP}'; Set-ExcelList {this}"], capture_output=True, text=True, encoding="utf-8", errors="replace")
    got = read("Options"), set(read("Add-in Manager")) if before is not None else set()
    if r.returncode or got != (after, set(left)):
        bad.append(f"{what}: {got}, not {(after, set(left))} {r.stderr[-600:]}")


def on(xll):
    return f'/R "{xll}"'


try:
    check("Excel has never been started", None, MINE, {"OPEN": on(MINE)})
    check("next to the settings and add-ins that are there", {"Font": "Arial,11", "OPEN": SOLVER, "OPEN1": OTHER}, MINE, {"Font": "Arial,11", "OPEN": SOLVER, "OPEN1": OTHER, "OPEN2": on(MINE)})
    check("in place of another folder", {"OPEN": on(ELSEWHERE), "OPEN1": OTHER}, X86, {"OPEN": OTHER, "OPEN1": on(X86)})
    check("twice from other folders", {"OPEN": on(ELSEWHERE), "OPEN1": on(X86)}, MINE, {"OPEN": on(MINE)})
    check("already there", {"OPEN": on(MINE)}, MINE, {"OPEN": on(MINE)})
    check("in the list without a tick", {}, MINE, {"OPEN": on(MINE)}, [ELSEWHERE, MINE, r"C:\Other tool.xll"], [r"C:\Other tool.xll"])
    check("what Excel does not read stays", {"OPEN1": OTHER}, MINE, {"OPEN": on(MINE), "OPEN1": OTHER})
    check("taken out, without a gap", {"OPEN": on(MINE), "OPEN1": SOLVER, "OPEN2": OTHER}, None, {"OPEN": SOLVER, "OPEN1": OTHER}, [ELSEWHERE])
    check("nothing to take out", {"OPEN": SOLVER}, None, {"OPEN": SOLVER})
finally:
    clean()
print("\n".join(bad) or "ALL PASS: the add-in in the list of Excel")
sys.exit(bool(bad))
