# sondage-excel — app auto-hébergée (voie v2).
# Lien magique HMAC par votant, usage unique, liste des non-répondants.
# xlsx source : 40 000 lignes (2000 personnes x 20 choix), colonnes id/libellé/
# attribution/email + colonne « choisi par ». Lua-free : Python + FastAPI.
import hmac, hashlib, os, re, tempfile, datetime
from collections import defaultdict
from fastapi import FastAPI, Request, HTTPException
from fastapi.responses import HTMLResponse, PlainTextResponse
import openpyxl

XLSX = os.environ.get("SONDAGE_XLSX", r"C:\Users\titou\OneDrive\sondage.xlsx")
SECRET = os.environ.get("SONDAGE_SECRET", "change-moi").encode()
STATE = os.environ.get("SONDAGE_STATE", os.path.dirname(os.path.abspath(__file__)))
ANSWERED = os.path.join(STATE, "answered.txt")
REVOKED = os.path.join(STATE, "revoked.txt")

app = FastAPI()

_cache = {"mtime": None, "by_email": defaultdict(list), "emails": []}

def load():
    mt = os.path.getmtime(XLSX)
    if _cache["mtime"] == mt:
        return _cache
    wb = openpyxl.load_workbook(XLSX, read_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    head = [str(h).strip().lower() if h else "" for h in next(rows)]
    ix = {name: head.index(name) for name in ("id", "libellé", "attribution", "email") if name in head}
    by_email, emails = defaultdict(list), []
    for r in rows:
        if not r or r[ix["email"]] is None:
            continue
        em = str(r[ix["email"]]).strip().lower()
        by_email[em].append({"id": r[ix["id"]], "lib": r[ix["libellé"]],
                             "attr": r[ix["attribution"]]})
        if em not in emails:
            emails.append(em)
    _cache.update(mtime=mt, by_email=by_email, emails=emails)
    wb.close()
    return _cache

def token(email):
    return hmac.new(SECRET, email.encode(), hashlib.sha256).hexdigest()[:32]

def email_of(tok):
    for em in load()["emails"]:
        if hmac.compare_digest(token(em), tok):
            return em
    return None

def _set(path):
    return set(x.strip().lower() for x in open(path, encoding="utf-8") if x.strip()) if os.path.exists(path) else set()

@app.get("/v/{tok}", response_class=HTMLResponse)
def view(tok: str):
    em = email_of(tok)
    if not em:
        raise HTTPException(404, "lien inconnu")
    if em in _set(ANSWERED) or em in _set(REVOKED):
        return HTMLResponse("<p>Ce lien a déjà été utilisé ou désactivé.</p>")
    items = load()["by_email"][em]
    boxes = "".join(
        f'<label><input type="checkbox" name="c" value="{it["id"]}"> '
        f'#{it["id"]} | {it["lib"]} — attribution : {it["attr"]}</label><br>'
        for it in items)
    return HTMLResponse(
        f"<h2>Sondage — sélectionne exactement 10 propositions</h2>"
        f"<form method='post'>{boxes}<button type='submit'>Valider</button></form>")

@app.post("/v/{tok}")
async def submit(tok: str, request: Request):
    em = email_of(tok)
    if not em:
        raise HTTPException(404, "lien inconnu")
    if em in _set(ANSWERED) or em in _set(REVOKED):
        raise HTTPException(403, "lien déjà utilisé ou désactivé")
    form = await request.form()
    chosen = [int(x) for x in form.getlist("c")]
    mine = {it["id"] for it in load()["by_email"][em]}
    if len(chosen) != 10 or not set(chosen) <= mine:
        raise HTTPException(400, "il faut exactement 10 choix de ta liste")
    wb = openpyxl.load_workbook(XLSX)
    ws = wb.active
    head = [str(h).strip().lower() if h else "" for h in next(ws.iter_rows(values_only=True))]
    col_id = head.index("id") + 1
    col_cp = (head.index("choisi par") + 1) if "choisi par" in head else ws.max_column + 1
    if "choisi par" not in head:
        ws.cell(row=1, column=col_cp, value="choisi par")
    picked = set(chosen)
    for row in ws.iter_rows(min_row=2):
        if row[col_id - 1].value in picked:
            cur = row[col_cp - 1].value or ""
            if em not in cur.split(" ; "):
                row[col_cp - 1].value = (cur + " ; " + em).strip(" ; ")
    fd, tmp = tempfile.mkstemp(dir=os.path.dirname(XLSX), suffix=".tmp")
    os.close(fd)
    wb.save(tmp)
    wb.close()
    if os.path.exists(XLSX):
        os.replace(XLSX, XLSX + ".bak")
    os.replace(tmp, XLSX)
    with open(ANSWERED, "a", encoding="utf-8") as f:
        f.write(em + "\n")
    return PlainTextResponse("Merci — vote enregistré.")

@app.get("/admin/restants", response_class=PlainTextResponse)
def restants():
    done = _set(ANSWERED)
    return "\n".join(em for em in load()["emails"] if em not in done)
