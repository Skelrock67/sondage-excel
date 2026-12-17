# -*- coding: utf-8 -*-
"""export_xlsx_stdlib.py — Exporte une table SQLite vers un .xlsx valide, stdlib seule.

Usage: python export_xlsx_stdlib.py base.sqlite "SELECT * FROM finale" sortie.xlsx [--sheet Nom]
Écrit un xlsx minimal (workbook, sheet1, sharedStrings optionnel inline) via zipfile.
Textes en inlineStr (pas de sharedStrings : plus simple, Excel ouvre pareil).
Nombres écrits en <v>, textes en <is><t>.
"""
import sqlite3, sys, zipfile
from xml.sax.saxutils import escape

def cell(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return '<c t="b"><v>%d</v></c>' % v
    if isinstance(v, (int, float)):
        return "<c><v>%s</v></c>" % v
    return '<c t="inlineStr"><is><t>%s</t></is></c>' % escape(str(v))

def main():
    db, query, out = sys.argv[1], sys.argv[2], sys.argv[3]
    sheet = "Feuille1"
    if "--sheet" in sys.argv:
        sheet = sys.argv[sys.argv.index("--sheet") + 1]
    con = sqlite3.connect(db)
    cur = con.execute(query)
    cols = [d[0] for d in cur.description]
    rows = cur.fetchall()
    xml_rows = []
    hdr = "".join('<c t="inlineStr"><is><t>%s</t></is></c>' % escape(str(c)) for c in cols)
    xml_rows.append('<row r="1">%s</row>' % hdr)
    for i, r in enumerate(rows, start=2):
        xml_rows.append('<row r="%d">%s</row>' % (i, "".join(cell(v) for v in r)))
    sheet_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetData>%s</sheetData></worksheet>' % "".join(xml_rows))
    wb_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="%s" sheetId="1" r:id="rId1"/></sheets></workbook>' % escape(sheet))
    wb_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '</Relationships>')
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '</Types>')
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>')
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", wb_xml)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    print("OK: %d lignes ecrites dans %s" % (len(rows), out))

if __name__ == "__main__":
    main()
