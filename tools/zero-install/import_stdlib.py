# -*- coding: utf-8 -*-
"""import_stdlib.py — Importe un .xlsx dans SQLite en stdlib seule (zipfile + xml).

Usage: python import_stdlib.py fichier.xlsx [base.sqlite] [--sheet NomFeuille]
Types gérés : nombres, textes (sharedStrings + inline), dates Excel sérielles
(formats de date détectés via numFmt), booléens. Insertion par lots de 10 000.
"""
import re, sqlite3, sys, zipfile
from xml.etree import ElementTree as ET

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
BATCH = 10000
# Formats de date Excel (numFmtId 14-22, 27-36, 45-47, 50-58 + custom contenant y/m/d/h/s)
DATE_FMT = re.compile(r"(?<![a-zA-Z])[ymdhs](?![a-zA-Z])", re.I)

def col_idx(ref):
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n - 1

def serial_to_datetime(v):
    # Base Excel : 1900-01-01 = 1 (avec bug du jour fictif 29/02/1900)
    from datetime import datetime, timedelta
    base = datetime(1899, 12, 30)
    return base + timedelta(days=float(v))

def load_shared_strings(z):
    try:
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    out = []
    for si in root.findall(NS + "si"):
        out.append("".join(t.text or "" for t in si.iter(NS + "t")))
    return out

def load_styles(z):
    """Retourne l'ensemble des index de style (attribut s=) correspondant à des dates."""
    try:
        root = ET.fromstring(z.read("xl/styles.xml"))
    except KeyError:
        return set()
    custom = {}
    fmts = root.find(NS + "numFmts")
    if fmts is not None:
        for f in fmts:
            custom[f.get("numFmtId")] = f.get("formatCode", "")
    builtin_dates = {str(i) for i in list(range(14, 23)) + list(range(27, 37)) + [45, 46, 47] + list(range(50, 59))}
    date_fmt_ids = set(builtin_dates)
    for fid, code in custom.items():
        if DATE_FMT.search(code):
            date_fmt_ids.add(fid)
    xfs = root.find(NS + "cellXfs")
    date_styles = set()
    if xfs is not None:
        for i, xf in enumerate(xfs):
            if xf.get("numFmtId") in date_fmt_ids:
                date_styles.add(str(i))
    return date_styles

def sheet_path(z, name):
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.get("Id"): r.get("Target") for r in rels}
    for sh in wb.iter(NS + "sheet"):
        if name is None or sh.get("name") == name:
            t = rmap[sh.get(RNS + "id")].lstrip("/")
            return t if t.startswith("xl/") else "xl/" + t
    raise SystemExit("Feuille introuvable: %s" % name)

def main():
    xlsx, db = sys.argv[1], (sys.argv[2] if len(sys.argv) > 2 and not sys.argv[2].startswith("--") else "data.sqlite")
    sheet = None
    if "--sheet" in sys.argv:
        sheet = sys.argv[sys.argv.index("--sheet") + 1]
    z = zipfile.ZipFile(xlsx)
    shared = load_shared_strings(z)
    date_ids = load_styles(z)
    path = sheet_path(z, sheet)
    con = sqlite3.connect(db)
    con.execute("DROP TABLE IF EXISTS raw")
    rows, header, ncols = [], None, 0
    for ev, el in ET.iterparse(z.open(path), events=("end",)):
        if el.tag != NS + "row":
            continue
        vals = []
        for c in el.findall(NS + "c"):
            ref, t = c.get("r"), c.get("t")
            i = col_idx(ref)
            v = c.find(NS + "v")
            is_el = c.find(NS + "is")
            if t == "s" and v is not None:
                val = shared[int(v.text)]
            elif t == "inlineStr" and is_el is not None:
                val = "".join(x.text or "" for x in is_el.iter(NS + "t"))
            elif t == "b" and v is not None:
                val = v.text == "1"
            elif t == "str" and v is not None:
                val = v.text
            elif v is not None and v.text is not None:
                txt = v.text
                try:
                    f = float(txt)
                    st = c.get("s")
                    if st is not None and st in date_ids and f > 0:
                        val = serial_to_datetime(f).isoformat(sep=" ")
                    else:
                        val = int(f) if f == int(f) and abs(f) < 2**53 else f
                except ValueError:
                    val = txt
            else:
                val = None
            while len(vals) <= i:
                vals.append(None)
            vals[i] = val
        if header is None:
            header = [str(x) if x is not None else "col%d" % j for j, x in enumerate(vals)]
            ncols = len(header)
            con.execute('CREATE TABLE raw (%s)' % ", ".join('"%s"' % h for h in header))
        else:
            vals = (vals + [None] * ncols)[:ncols]
            rows.append(vals)
            if len(rows) >= BATCH:
                con.executemany("INSERT INTO raw VALUES (%s)" % ",".join("?" * ncols), rows)
                rows.clear()
    if rows:
        con.executemany("INSERT INTO raw VALUES (%s)" % ",".join("?" * ncols), rows)
    con.commit()
    n = con.execute("SELECT COUNT(*) FROM raw").fetchone()[0]
    print("OK: %d lignes importees dans %s (table raw)" % (n, db))

if __name__ == "__main__":
    main()
