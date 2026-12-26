"""Recalculates copies with LibreOffice so the full flow can be tested without Excel (Linux).
Reads one JSON request per line, writes one JSON answer per line."""
import json, subprocess, sys, tempfile, time
import uno
from com.sun.star.beans import PropertyValue


def prop(name, value): p = PropertyValue(); p.Name = name; p.Value = value; return p


office = subprocess.Popen(['soffice', '--headless', '--norestore', '-env:UserInstallation=file://' + tempfile.mkdtemp(), '--accept=socket,host=localhost,port=2719;urp;'],
                          stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
local = uno.getComponentContext(); resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
for _ in range(80):
    try: ctx = resolver.resolve('uno:socket,host=localhost,port=2719;urp;StarOffice.ComponentContext'); break
    except Exception: time.sleep(.5)
desktop = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)


def read(doc, places):
    cells = [doc.Sheets.getByName(s).getCellByPosition(c - 1, r - 1) for s, r, c in places]
    return [x.String if x.FormulaResultType2 == 2 or x.Type.value == 'TEXT' else x.Value for x in cells]


for line in sys.stdin:
    try:
        q = json.loads(line); url = uno.systemPathToFileUrl(q['path']); doc = desktop.loadComponentFromURL(url, '_blank', 0, (prop('Hidden', True),))
        doc.calculateAll(); old = read(doc, q['read'])
        for s, r, c, v in q['write']: doc.Sheets.getByName(s).getCellByPosition(c - 1, r - 1).Value = v
        doc.calculateAll(); new = read(doc, q['read'])
        doc.storeToURL(url, (prop('FilterName', 'Calc MS Excel 2007 XML'),)); doc.close(True)
        print(json.dumps({'old': old, 'new': new}), flush=True)
    except Exception as e: print(json.dumps({'error': str(e)[:200]}), flush=True)
office.terminate()
