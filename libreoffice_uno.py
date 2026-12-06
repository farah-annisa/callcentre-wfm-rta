"""Run VBA macros inside a headless LibreOffice, for testing the .xlsm without Excel."""
from __future__ import annotations

import contextlib
import os
import shutil
import subprocess
import tempfile
import time
from pathlib import Path

import uno  # provided by LibreOffice (python3-uno)
from com.sun.star.beans import PropertyValue


def _prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


@contextlib.contextmanager
def libreoffice(port: int = 2002):
    profile = Path(tempfile.mkdtemp(prefix="lo_profile_"))
    proc = subprocess.Popen(
        ["soffice", "--headless", "--invisible", "--norestore", "--nologo", "--nodefault",
         f"-env:UserInstallation={profile.as_uri()}",
         f"--accept=socket,host=127.0.0.1,port={port};urp;"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    try:
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        for _ in range(120):
            try:
                ctx = resolver.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext")
                break
            except Exception:
                time.sleep(0.5)
        else:
            raise RuntimeError("LibreOffice did not start")
        desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        yield desktop
    finally:
        with contextlib.suppress(Exception):
            desktop.terminate()
        proc.terminate()
        with contextlib.suppress(Exception):
            proc.wait(timeout=20)
        shutil.rmtree(profile, ignore_errors=True)


def open_doc(desktop, path: str | os.PathLike):
    url = uno.systemPathToFileUrl(str(Path(path).resolve()))
    return desktop.loadComponentFromURL(url, "_blank", 0, (_prop("Hidden", True), _prop("MacroExecutionMode", 4)))


def run_macro(doc, module: str, macro: str, library: str = "VBAProject", args=()):
    script = doc.getScriptProvider().getScript(
        f"vnd.sun.star.script:{library}.{module}.{macro}?language=Basic&location=document"
    )
    return script.invoke(tuple(args), (), ())


def save_as(doc, path: str | os.PathLike, filter_name: str) -> None:
    url = uno.systemPathToFileUrl(str(Path(path).resolve()))
    doc.storeToURL(url, (_prop("FilterName", filter_name),))
