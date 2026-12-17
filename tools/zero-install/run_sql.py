# -*- coding: utf-8 -*-
"""run_sql.py — Mini-runner SQL stdlib : exécute un fichier .sql sur une base sqlite.

Usage: python run_sql.py base.sqlite requetes.sql
Chaque instruction se termine par ';'. Les SELECT affichent un tableau texte.
C'est l'outil pour refaire les transformations Power Query (filtres, colonnes
calculées, GROUP BY, jointures, ORDER BY) sans aucune installation.
"""
import sqlite3, sys

def show(cur):
    cols = [d[0] for d in cur.description] if cur.description else []
    rows = cur.fetchall()
    if not cols:
        return
    w = [max(len(str(c)), *(len(str(r[i])) for r in rows[:200])) for i, c in enumerate(cols)]
    print(" | ".join(str(c).ljust(w[i]) for i, c in enumerate(cols)))
    print("-+-".join("-" * x for x in w))
    for r in rows[:50]:
        print(" | ".join(str(x).ljust(w[i]) for i, x in enumerate(r)))
    if len(rows) > 50:
        print("... (%d lignes, 50 affichees)" % len(rows))

def main():
    db, sqlfile = sys.argv[1], sys.argv[2]
    con = sqlite3.connect(db)
    sql = open(sqlfile, encoding="utf-8").read()
    # retire les commentaires -- (sauf s'ils sont dans une chaîne : cas rare, accepté)
    sql = "\n".join(l for l in sql.splitlines() if not l.lstrip().startswith("--"))
    # découpe sur ';' hors chaînes/quotes
    stmts, buf, q = [], [], None
    for ch in sql:
        if q:
            buf.append(ch)
            if ch == q:
                q = None
        elif ch in "'\"":
            q = ch; buf.append(ch)
        elif ch == ";":
            stmts.append("".join(buf)); buf = []
        else:
            buf.append(ch)
    if "".join(buf).strip():
        stmts.append("".join(buf))
    for s in stmts:
        s = s.strip()
        if not s:
            continue
        cur = con.execute(s)
        if cur.description:
            show(cur)
        else:
            con.commit()
    print("OK: %d instructions executees." % len([s for s in stmts if s.strip()]))

if __name__ == "__main__":
    main()
