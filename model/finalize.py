"""Last step after recalc_excel.ps1 -Speichern: python finalize.py FILE.xlsx [...]

- removes the traces Excel leaves in the file (name of the last editor, folder path)
- English workbooks: stores the text in column K with English function names, whatever language Excel runs in.
  Excel shows its own language again as soon as it recalculates (set to happen on opening).
"""
import re
import shutil
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import load_workbook

for datei in sys.argv[1:]:
    englisch = Path(datei).name.startswith("SolvencyII")
    formeln = {}
    if englisch:
        wb = load_workbook(datei)
        for nr, blatt in enumerate(wb.worksheets, 1):
            for z in range(5, blatt.max_row + 1):
                if "FORMULATEXT" in str(blatt[f"K{z}"].value or ""):
                    f = blatt[f"C{z}"].value
                    roh = f if isinstance(f, str) else f.text
                    formeln[nr, f"K{z}"] = re.sub(r"_xlfn\.|_xlws\.", "", roh)
    ersetzt = 0
    neu = datei + ".tmp"
    with zipfile.ZipFile(datei) as ein, zipfile.ZipFile(neu, "w", zipfile.ZIP_DEFLATED) as aus:
        for info in ein.infolist():
            d = ein.read(info.filename)
            if info.filename == "docProps/core.xml":
                d = re.sub(rb"<cp:lastModifiedBy>.*?</cp:lastModifiedBy>", b"<cp:lastModifiedBy></cp:lastModifiedBy>", d)
            elif info.filename == "xl/workbook.xml":
                d = re.sub(rb'<mc:AlternateContent[^>]*><mc:Choice Requires="x15"><x15ac:absPath.*?</mc:AlternateContent>', b"", d, flags=re.S)
                if englisch and b"fullCalcOnLoad" not in d:
                    d = d.replace(b"<calcPr ", b'<calcPr fullCalcOnLoad="1" ')
            elif englisch and (m := re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", info.filename)):
                def zelle(t):
                    global ersetzt
                    text = formeln.get((int(m[1]), t[2].decode()))
                    if text is None:
                        return t[0]
                    ersetzt += 1
                    return t[1] + escape(text).encode() + t[3]
                d = re.sub(rb'(<c r="(K\d+)"[^>]*t="str"[^>]*>(?:<f[^>]*/>|<f[^>]*>[^<]*</f>)<v>)[^<]*(</v></c>)', zelle, d)
            aus.writestr(info, d)
    assert ersetzt == len(formeln), (datei, ersetzt, len(formeln))
    shutil.move(neu, datei)
    print(f"{datei}: cleaned, {ersetzt} formula texts")
