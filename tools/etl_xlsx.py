# ETL Excel natif : lit un xlsx, applique des transformations déclaratives, écrit un xlsx.
# Usage : python etl_xlsx.py <entree.xlsx> <sortie.xlsx> [--filtre col op val] [--colonnes a,b] [--groupe col:agg(col)] [--tri col]
# op ∈ eq, ne, gt, ge, lt, le, contains. agg ∈ count, sum, avg, min, max.
import sys, openpyxl
from collections import defaultdict

args = sys.argv[1:]
src, dst = args[0], args[1]
filtres, colonnes, groupes, tris = [], None, None, None
i = 2
while i < len(args):
    if args[i] == "--filtre": filtres.append(args[i + 1:i + 3]); i += 3
    elif args[i] == "--colonnes": colonnes = args[i + 1].split(","); i += 2
    elif args[i] == "--groupe": groupes = args[i + 1].split(":"); i += 2
    elif args[i] == "--tri": tris = args[i + 1]; i += 2
    else: i += 1

wb = openpyxl.load_workbook(src, read_only=True)
ws = wb.active
rows = ws.iter_rows(values_only=True)
head = [str(h) for h in next(rows)]
idx = {h: k for k, h in enumerate(head)}
data = [r for r in rows]
wb.close()

def ok(r, f):
    col, op, val = f[0], f[1], f[2]
    v = r[idx[col]]
    try: v = float(v)
    except (TypeError, ValueError): pass
    try: valn = float(val)
    except ValueError: valn = val
    if op == "eq": return str(v) == str(val) or v == valn
    if op == "ne": return not (str(v) == str(val) or v == valn)
    if op == "gt": return v > valn
    if op == "ge": return v >= valn
    if op == "lt": return v < valn
    if op == "le": return v <= valn
    if op == "contains": return str(val) in str(v)
    return True

for f in filtres:
    data = [r for r in data if ok(r, f)]
if colonnes:
    head = colonnes
    data = [[r[idx[c]] for c in colonnes] for r in data]
if groupes:
    gcol, agg = groupes[0], groupes[1]
    fn, _, col = agg.partition("(")
    col = col.rstrip(")")
    acc = defaultdict(list)
    for r in data:
        acc[r[idx[gcol]]].append(r[idx[col]] if col else 1)
    head = [gcol, agg]
    data = []
    for k, vals in acc.items():
        nums = [float(v) for v in vals if isinstance(v, (int, float))]
        if fn == "count": out = len(vals)
        elif fn == "sum": out = sum(nums)
        elif fn == "avg": out = sum(nums) / len(nums) if nums else 0
        elif fn == "min": out = min(nums) if nums else None
        elif fn == "max": out = max(nums) if nums else None
        else: out = len(vals)
        data.append([k, out])
if tris:
    k = head.index(tris) if tris in head else 0
    data.sort(key=lambda r: r[k])

out = openpyxl.Workbook()
o = out.active
o.append(head)
for r in data:
    o.append(r)
out.save(dst)
print(f"{len(data)} lignes écrites dans {dst}")
