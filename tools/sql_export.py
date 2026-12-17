# Exécute un fichier .sql sur une base sqlite et écrit le résultat en xlsx.
# Les transformations vivent donc dans le .sql (VS Code), pas en Python.
# Usage : python sql_export.py <base.sqlite> <fichier.sql> <sortie.xlsx>
import sys, sqlite3, openpyxl

db, sqlf, dst = sys.argv[1], sys.argv[2], sys.argv[3]
con = sqlite3.connect(db)
cur = con.execute(open(sqlf, encoding="utf-8").read())
head = [d[0] for d in cur.description]
rows = cur.fetchall()
con.close()
wb = openpyxl.Workbook()
ws = wb.active
ws.append(head)
for r in rows:
    ws.append(list(r))
wb.save(dst)
print(f"{len(rows)} lignes écrites dans {dst}")
