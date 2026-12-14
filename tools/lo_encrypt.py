#!/usr/bin/env python3
"""Writes a password protected copy of a Word document through LibreOffice (Standard AES-128 encryption).

    python3 tools/lo_encrypt.py in.docx out.docx password
"""
import subprocess, time, sys, os, uno
from com.sun.star.beans import PropertyValue
src, dst, pw = sys.argv[1:4]
p = subprocess.Popen(["soffice", "--headless", "--invisible", "--norestore", "--accept=socket,host=localhost,port=2099;urp;"])
ctx = None
for i in range(60):
    try:
        local = uno.getComponentContext(); res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        ctx = res.resolve("uno:socket,host=localhost,port=2099;urp;StarOffice.ComponentContext"); break
    except Exception: time.sleep(1)
smgr = ctx.ServiceManager; desk = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
def pv(n, v): x = PropertyValue(); x.Name = n; x.Value = v; return x
doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(src)), "_blank", 0, (pv("Hidden", True),))
doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(dst)), (pv("FilterName", "MS Word 2007 XML"), pv("Password", pw)))
doc.close(True)
try: desk.terminate()
except Exception: pass
p.wait(timeout=30)
