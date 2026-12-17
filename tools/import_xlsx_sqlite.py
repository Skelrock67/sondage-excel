# Importe un xlsx en base sqlite locale (batched inserts, index sur id).
# Usage : python import_xlsx_sqlite.py <xlsx> <base.sqlite> [feuille]
import sys, sqlite3, openpyxl

xlsx, db = sys.argv[1], sys.argv[2]
sheet = sys.argv[3] if len(sys.argv) > 3 else None
wb = openpyxl.load_workbook(xlsx, read_only=True)
ws = wb[sheet] if sheet else wb.active
rows = ws.iter_rows(values_only=True)
head = [str(h) for h in next(rows)]
con = sqlite3.connect(db)
con.execute("DROP TABLE IF EXISTS data")
cols = ", ".join(f'"{h}"' for h in head)
con.execute(f"CREATE TABLE data ({cols})")
ph = ", ".join("?" for _ in head)
buf = []
n = 0
for r in rows:
    buf.append(r)
    if len(buf) >= 5000:
        con.executemany(f"INSERT INTO data VALUES ({ph})", buf)
        n += len(buf); buf = []
if buf:
    con.executemany(f"INSERT INTO data VALUES ({ph})", buf)
    n += len(buf)
con.execute(f'CREATE INDEX IF NOT EXISTS ix_id ON data ("{head[0]}")')
con.commit(); con.close(); wb.close()
print(f"{n} lignes importées dans {db} (table data)")
