"""Drive the workbook in LibreOffice (headless) and read back what its formulas compute.

LibreOffice recalculates the plain-formula engine (Engine and Dungeon sheets).
It does not support LAMBDA, so the Speedrun sheet is not tested here.
"""

import os
import subprocess
import tempfile
import time

import uno
from com.sun.star.beans import PropertyValue


def _prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


class LibreWorkbook:
    def __init__(self, path, port=2099):
        self.profile = tempfile.mkdtemp(prefix="lo-profile-")
        self.proc = subprocess.Popen(
            ["soffice", "--headless", "--invisible", "--nologo", "--norestore", "--nodefault",
             f"-env:UserInstallation=file://{self.profile}",
             f"--accept=socket,host=127.0.0.1,port={port};urp;"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        ctx = None
        for _ in range(120):
            try:
                ctx = resolver.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext")
                break
            except Exception:
                time.sleep(0.5)
        if ctx is None:
            self.proc.kill()
            raise RuntimeError("LibreOffice did not start")
        desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        url = uno.systemPathToFileUrl(os.path.abspath(path))
        self.doc = desktop.loadComponentFromURL(url, "_blank", 0, (_prop("Hidden", True),))
        self.sheets = self.doc.Sheets

    def cell(self, sheet, ref):
        return self.sheets.getByName(sheet).getCellRangeByName(ref)

    def set_moves(self, moves):
        self.cell("Dungeon", "C3").setString(moves)
        self.doc.calculateAll()

    def value(self, sheet, ref):
        c = self.cell(sheet, ref)
        f = c.getFormula()
        # FormulaResultType2: 1 value, 2 text (com.sun.star.sheet.FormulaResult)
        if f and f.startswith("="):
            t = c.FormulaResultType2
            if t == 2:
                return c.getString()
            return c.getValue()
        return c.getString() if c.getType().value == "TEXT" else c.getValue()

    def text(self, sheet, ref):
        return self.cell(sheet, ref).getString()

    def error(self, sheet, ref):
        return self.cell(sheet, ref).getError()

    def save_as(self, path):
        url = uno.systemPathToFileUrl(os.path.abspath(path))
        self.doc.storeToURL(url, (_prop("FilterName", "Calc MS Excel 2007 XML"),))

    def close(self):
        try:
            self.doc.close(True)
        except Exception:
            pass
        self.proc.terminate()
        try:
            self.proc.wait(10)
        except subprocess.TimeoutExpired:
            self.proc.kill()
