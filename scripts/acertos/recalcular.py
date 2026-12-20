# -*- coding: utf-8 -*-
"""Recalcula planilhas no LibreOffice (sem interface) e salva uma cópia .xlsx com os valores,
para conferir os saldos por script. Roda com o python que tem o módulo 'uno' (ex.: /usr/bin/python3.11).

    python3.11 scripts/acertos/recalcular.py ENTRADA.xlsm [...] --saida PASTA
"""
import argparse
import os
import subprocess
import time

import uno
from com.sun.star.beans import PropertyValue


def prop(n, v):
    p = PropertyValue()
    p.Name, p.Value = n, v
    return p


def conectar(porta=2003):
    proc = subprocess.Popen(["soffice", "--headless", "--norestore", "--nologo",
                             "--accept=socket,host=localhost,port=%d;urp;" % porta],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    local = uno.getComponentContext()
    res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(60):
        try:
            ctx = res.resolve("uno:socket,host=localhost,port=%d;urp;StarOffice.ComponentContext" % porta)
            return proc, ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        except Exception:  # noqa: BLE001
            time.sleep(1)
    raise RuntimeError("LibreOffice não respondeu")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("arquivos", nargs="+")
    ap.add_argument("--saida", required=True)
    a = ap.parse_args()
    os.makedirs(a.saida, exist_ok=True)
    proc, desk = conectar()
    try:
        for f in a.arquivos:
            url = uno.systemPathToFileUrl(os.path.abspath(f))
            doc = desk.loadComponentFromURL(url, "_blank", 0, (prop("Hidden", True), prop("MacroExecutionMode", 0)))
            doc.calculateAll()
            nome = os.path.splitext(os.path.basename(f))[0] + ".xlsx"
            out = uno.systemPathToFileUrl(os.path.abspath(os.path.join(a.saida, nome)))
            doc.storeToURL(out, (prop("FilterName", "Calc MS Excel 2007 XML"),))
            doc.close(True)
            print("recalculado:", nome)
    finally:
        try:
            desk.terminate()
        except Exception:  # noqa: BLE001
            pass
        proc.wait(timeout=30)


if __name__ == "__main__":
    main()
