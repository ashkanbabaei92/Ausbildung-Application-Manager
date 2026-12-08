#!/usr/bin/env python3
"""Run generated VBA modules inside LibreOffice (headless, via UNO).

THIS IS A COMPATIBILITY TEST ONLY.  LibreOffice's Basic interpreter with
"Option VBASupport 1" is *not* Microsoft VBA: it proves that the logic runs and
gives the expected results under an independent VBA-like interpreter.  It does
not prove that Microsoft Excel's VBA editor will compile the modules.

Usage:
  python3 TESTS/lo_vba_runner.py [--modules modCalendar ...] [--call Func ...]
Default: load every VBA/*.bas and TESTS/vba/*.bas, then call
modCalendar.CalendarSelfTestReport and every function in TESTS/vba/CALLS.txt.
Exit status 0 only if every called function returns text starting with "PASS".
"""
from __future__ import annotations

import argparse
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def free_port() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def prepare_source(path: str) -> str:
    """Read a generated .bas file and make it loadable as an LO Basic module."""
    with open(path, "r", encoding="ascii", newline="") as fh:
        text = fh.read()
    lines = [ln for ln in text.replace("\r\n", "\n").split("\n")
             if not ln.startswith("Attribute VB_")]
    # VBASupport must precede Option Explicit
    return "Option VBASupport 1\n" + "\n".join(lines) + "\n"


def start_office(port: int, profile: str) -> subprocess.Popen:
    cmd = ["soffice", "--headless", "--invisible", "--norestore", "--nologo",
           "--nodefault", "-env:UserInstallation=file://" + profile,
           "--accept=socket,host=127.0.0.1,port=%d;urp;" % port]
    return subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def connect(port: int, timeout: float = 90.0):
    import uno  # noqa: F401  (system python3-uno)
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local)
    end = time.time() + timeout
    last = None
    while time.time() < end:
        try:
            return resolver.resolve(
                "uno:socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % port)
        except Exception as exc:  # noqa: BLE001
            last = exc
            time.sleep(1)
    raise RuntimeError("cannot connect to LibreOffice: %s" % last)


def build_test_modules(tmp: str) -> None:
    """Build TESTS/vba/*.bas (UTF-8 sources of the VBA test modules) into tmp."""
    src = os.path.join(ROOT, "TESTS", "vba")
    if not os.path.isdir(src):
        return
    sys.path.insert(0, os.path.join(ROOT, "TOOLS"))
    import build_vba
    if build_vba.build(src, tmp) != 0:
        raise RuntimeError("building TESTS/vba failed")


def run(modules, calls, vba_dir, extra_dirs=()) -> int:
    import uno
    from com.sun.star.beans import PropertyValue

    test_dir = tempfile.mkdtemp(prefix="lo_tests_")
    build_test_modules(test_dir)

    port = free_port()
    profile = tempfile.mkdtemp(prefix="lo_profile_")
    proc = start_office(port, profile)
    status = 0
    try:
        ctx = connect(port)
        smgr = ctx.ServiceManager
        desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        hidden = PropertyValue()
        hidden.Name, hidden.Value = "Hidden", True
        doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, (hidden,))
        libs = doc.BasicLibraries
        if not libs.hasByName("Standard"):
            libs.createLibrary("Standard")
        lib = libs.getByName("Standard")
        for name in modules:
            path = None
            for d in (vba_dir, test_dir) + tuple(extra_dirs) + (os.path.join(ROOT, "VBA"),):
                cand = os.path.join(d, name + ".bas")
                if os.path.isfile(cand):
                    path = cand
                    break
            if path is None:
                raise RuntimeError("module %s not found" % name)
            src = prepare_source(path)
            if lib.hasByName(name):
                lib.removeByName(name)
            lib.insertByName(name, src)
        provider = smgr.createInstanceWithContext(
            "com.sun.star.script.provider.MasterScriptProviderFactory", ctx).createScriptProvider(doc)
        for call in calls:
            mod, func = call.split(".")
            url = ("vnd.sun.star.script:Standard.%s.%s?language=Basic&location=document"
                   % (mod, func))
            t0 = time.time()
            try:
                script = provider.getScript(url)
                result, _idx, _out = script.invoke((), (), ())
            except Exception as exc:  # noqa: BLE001
                print("ERROR calling %s: %s" % (call, str(exc)[:800]))
                status = 1
                continue
            text = str(result)
            print("%s -> %s  (%.1fs)" % (call, text.strip().splitlines()[0] if text else "<empty>",
                                         time.time() - t0))
            if not text.startswith("PASS"):
                print(text)
                status = 1
        doc.close(True)
    except Exception as exc:  # noqa: BLE001
        print("RUNNER ERROR: %s" % exc)
        status = 2
    finally:
        try:
            desktop.terminate()  # type: ignore[name-defined]
        except Exception:  # noqa: BLE001
            pass
        try:
            proc.wait(timeout=15)
        except Exception:  # noqa: BLE001
            proc.kill()
        shutil.rmtree(profile, ignore_errors=True)
        shutil.rmtree(test_dir, ignore_errors=True)
    return status


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--vba-dir", default=os.path.join(ROOT, "VBA"))
    ap.add_argument("--extra-dir", nargs="*", default=[], help="more directories with .bas files")
    ap.add_argument("--modules", nargs="*", default=None,
                    help="module names; default: all VBA/*.bas plus TESTS/vba/*.bas")
    ap.add_argument("--call", nargs="*", dest="calls", default=None,
                    help="Module.Function to call; default: calendar self test and every "
                         "Test*Report function listed in TESTS/vba/CALLS.txt")
    a = ap.parse_args()
    modules, calls = a.modules, a.calls
    if modules is None:
        modules = sorted(f[:-4] for f in os.listdir(a.vba_dir) if f.endswith(".bas"))
        tdir = os.path.join(ROOT, "TESTS", "vba")
        if os.path.isdir(tdir):
            modules += sorted(f[:-4] for f in os.listdir(tdir) if f.endswith(".bas"))
    if calls is None:
        calls = ["modCalendar.CalendarSelfTestReport"]
        listing = os.path.join(ROOT, "TESTS", "vba", "CALLS.txt")
        if os.path.isfile(listing):
            with open(listing, encoding="utf-8") as fh:
                calls += [ln.strip() for ln in fh if ln.strip() and not ln.startswith("#")]
    return run(modules, calls, a.vba_dir, tuple(a.extra_dir))


if __name__ == "__main__":
    sys.exit(main())
