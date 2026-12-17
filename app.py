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
ETAT = os.path.join(STATE, "etat.xlsx")

def _etat():
    if not os.path.exists(ETAT):
        wb = openpyxl.Workbook()
        wb.active.title = "Repondu"
        wb.create_sheet("Revoques")
        wb.create_sheet("Brouillons")
        wb.save(ETAT)
    return openpyxl.load_workbook(ETAT)

def _emails(sheet):
    wb = _etat(); ws = wb[sheet]
    out = [str(r[0].value).strip().lower() for r in ws.iter_rows() if r[0].value]
    wb.close()
    return set(out)

def _set(name):
    return _emails({"ANSWERED": "Repondu", "REVOKED": "Revoques"}[name])

def add_repondu(em):
    wb = _etat(); wb["Repondu"].append([em]); wb.save(ETAT); wb.close()

def add_revoked(em):
    wb = _etat(); wb["Revoques"].append([em]); wb.save(ETAT); wb.close()

def read_draft(em):
    wb = _etat()
    for r in wb["Brouillons"].iter_rows():
        if r[0].value and str(r[0].value).strip().lower() == em:
            wb.close()
            return [int(x) for x in str(r[1].value or "").split() if x.isdigit()]
    wb.close()
    return []

def write_draft(em, ids):
    wb = _etat(); ws = wb["Brouillons"]
    for r in ws.iter_rows(min_row=2):
        if r[0].value and str(r[0].value).strip().lower() == em:
            r[1].value = " ".join(str(i) for i in ids)
            wb.save(ETAT); wb.close(); return
    ws.append([em, " ".join(str(i) for i in ids)])
    wb.save(ETAT); wb.close()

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

def _set(name):
    return _emails({"ANSWERED": "Repondu", "REVOKED": "Revoques"}[name])

def page_deja():
    return HTMLResponse("""<!doctype html>
<html lang="fr"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light">
<title>Lien déjà utilisé</title>
<style>
:root { --encre:#1c1917; --parchemin:#faf7f0; --carte:#fffdf8; --or:#a67c00; --ligne:#e7e0d2; }
body { margin:0; background:var(--parchemin); color:var(--encre);
  font:16px/1.55 system-ui, "Segoe UI", sans-serif;
  display:grid; place-items:center; min-height:100vh; }
.carte { background:var(--carte); border:1px solid var(--ligne); border-radius:16px;
  padding:44px 40px; max-width:440px; text-align:center;
  box-shadow:0 1px 2px rgb(28 25 23 / .06), 0 8px 24px rgb(28 25 23 / .08);
  animation:apparait .35s ease both; }
@keyframes apparait { from { opacity:0; transform:translateY(6px); } to { opacity:1; transform:none; } }
svg { margin-bottom:14px; }
h1 { font-family:Georgia, "Times New Roman", serif; font-weight:600;
  font-size:30px; margin:0 0 8px; text-wrap:balance; }
p { color:#6b6257; margin:0; }
@media (prefers-reduced-motion: reduce) { .carte { animation:none; } }
</style></head>
<body><div class="carte" role="status">
<svg width="56" height="56" viewBox="0 0 56 56" aria-hidden="true">
<circle cx="28" cy="28" r="26" fill="none" stroke="#a67c00" stroke-width="2.5"/>
<path d="M20 20l16 16M36 20L20 36" fill="none" stroke="#a67c00" stroke-width="3.5"
 stroke-linecap="round"/></svg>
<h1>Lien déjà utilisé</h1>
<p>Ce lien a déjà servi à voter, ou a été désactivé.<br>Aucune action n'est requise de ta part.</p>
</div></body></html>""", status_code=403)

@app.get("/v/{tok}", response_class=HTMLResponse)
def view(tok: str):
    em = email_of(tok)
    if not em:
        raise HTTPException(404, "lien inconnu")
    if em in _set("ANSWERED") or em in _set("REVOKED"):
        return page_deja()
    items = load()["by_email"][em]
    draft = set(read_draft(em))
    boxes = "".join(
        f'<label class="card"><input type="checkbox" name="c" value="{it["id"]}"'
        f'{" checked" if it["id"] in draft else ""}>'
        f'<span class="tag">#{it["id"]}</span>'
        f'<span class="lib">{it["lib"]}</span>'
        f'<span class="attr">attribution : {it["attr"]}</span></label>'
        for it in items)
    return HTMLResponse(f"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light">
<title>Sondage — sélection de 10 propositions</title>
<style>
:root {{ --encre:#1c1917; --parchemin:#faf7f0; --carte:#fffdf8; --or:#a67c00;
  --ligne:#e7e0d2; --ombre:0 1px 2px rgb(28 25 23 / .06), 0 4px 14px rgb(28 25 23 / .07); }}
* {{ box-sizing:border-box; }}
html {{ overscroll-behavior:none; }}
body {{ margin:0; background:var(--parchemin); color:var(--encre);
  font:16px/1.55 system-ui, "Segoe UI", sans-serif; -webkit-tap-highlight-color:transparent; }}
main {{ max-width:760px; margin:0 auto; padding:32px 20px 120px; }}
h1 {{ font-family:Georgia, "Times New Roman", serif; font-weight:600;
  font-size:clamp(26px, 4vw, 38px); text-wrap:balance; margin:0 0 6px; }}
.sous {{ color:#6b6257; margin:0 0 26px; }}
form {{ display:grid; gap:10px; }}
.card {{ display:grid; grid-template-columns:auto 1fr; gap:2px 12px; align-items:center;
  background:var(--carte); border:1px solid var(--ligne); border-radius:12px;
  padding:12px 16px; box-shadow:var(--ombre); cursor:pointer;
  transition:transform .15s ease, box-shadow .15s ease, border-color .15s ease; }}
.card:hover {{ transform:translateY(-1px); border-color:var(--or); }}
.card:has(input:checked) {{ border-color:var(--or); background:#fdf8ec; }}
.card:has(input:focus-visible) {{ outline:2px solid var(--or); outline-offset:2px; }}
input[type=checkbox] {{ width:18px; height:18px; accent-color:var(--or); grid-row:1 / span 2; }}
.tag {{ font-size:12px; color:var(--or); font-variant-numeric:tabular-nums; grid-column:2; }}
.lib {{ grid-column:2; font-weight:600; }}
.attr {{ grid-column:2; font-size:13px; color:#6b6257; }}
.barre {{ position:fixed; inset:auto 0 0 0; background:var(--carte);
  border-top:1px solid var(--ligne); padding:12px 20px; display:flex;
  gap:14px; align-items:center; justify-content:center; }}
.compteur {{ font-variant-numeric:tabular-nums; font-weight:600; }}
.piste {{ flex:1; max-width:320px; height:6px; background:var(--ligne); border-radius:3px; overflow:hidden; }}
.piste > div {{ height:100%; width:0%; background:var(--or); transition:width .2s ease; }}
button {{ font:inherit; font-weight:600; color:#fff; background:var(--or);
  border:0; border-radius:10px; padding:10px 22px; cursor:pointer;
  transition:transform .15s ease, opacity .15s ease; }}
button:hover {{ transform:translateY(-1px); }}
button:focus-visible {{ outline:2px solid var(--encre); outline-offset:2px; }}
@media (prefers-reduced-motion: reduce) {{
  .card, button, .piste > div {{ transition:none; }}
  .card:hover {{ transform:none; }}
}}
</style></head>
<body><main>
<h1>Sondage interne</h1>
<p class="sous">Sélectionne exactement 10 propositions parmi les 20 ci-dessous, puis valide.</p>
<form method="post" id="f">{boxes}
</form>
</main>
<div class="barre">
<span class="compteur" id="n" aria-live="polite">0&nbsp;/&nbsp;10 sélectionnées</span>
<span class="piste"><div id="p"></div></span>
<button type="submit" form="f">Valider mes 10 choix</button>
</div>
<script>
const f=document.getElementById('f'),n=document.getElementById('n'),p=document.getElementById('p');
const TOK='{tok}';
function refresh(){{const k=f.querySelectorAll('input:checked').length;
n.textContent=k+'\\u00a0/\\u00a010 sélectionnées';p.style.width=(k*10)+'%';}}
f.addEventListener('change',e=>{{
  if(e.target.matches('input')&&e.target.checked&&f.querySelectorAll('input:checked').length>10){{
    e.target.checked=false; /* blocage client : pas plus de 10 */
    n.textContent='10\\u00a0/\\u00a010 — maximum atteint';
  }} else refresh();
  /* brouillon : les choix tiennent quand il revient */
  const ids=[...f.querySelectorAll('input:checked')].map(i=>i.value);
  fetch('/v/'+TOK+'/draft',{{method:'POST',body:new URLSearchParams(ids.map(i=>['c',i]))}});
}});
</script>
</body></html>""")

@app.post("/v/{tok}")
async def submit(tok: str, request: Request):
    em = email_of(tok)
    if not em:
        raise HTTPException(404, "lien inconnu")
    if em in _set("ANSWERED") or em in _set("REVOKED"):
        return page_deja()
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
    add_repondu(em)
    return HTMLResponse("""<!doctype html>
<html lang="fr"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light">
<title>Vote enregistré</title>
<style>
:root { --encre:#1c1917; --parchemin:#faf7f0; --carte:#fffdf8; --or:#a67c00; --ligne:#e7e0d2; }
body { margin:0; background:var(--parchemin); color:var(--encre);
  font:16px/1.55 system-ui, "Segoe UI", sans-serif;
  display:grid; place-items:center; min-height:100vh; }
.carte { background:var(--carte); border:1px solid var(--ligne); border-radius:16px;
  padding:44px 40px; max-width:440px; text-align:center;
  box-shadow:0 1px 2px rgb(28 25 23 / .06), 0 8px 24px rgb(28 25 23 / .08);
  animation:apparait .35s ease both; }
@keyframes apparait { from { opacity:0; transform:translateY(6px); } to { opacity:1; transform:none; } }
svg { margin-bottom:14px; }
h1 { font-family:Georgia, "Times New Roman", serif; font-weight:600;
  font-size:30px; margin:0 0 8px; text-wrap:balance; }
p { color:#6b6257; margin:0; }
@media (prefers-reduced-motion: reduce) { .carte { animation:none; } }
</style></head>
<body><div class="carte" role="status">
<svg width="56" height="56" viewBox="0 0 56 56" aria-hidden="true">
<circle cx="28" cy="28" r="26" fill="none" stroke="#a67c00" stroke-width="2.5"/>
<path d="M17 29l8 8 14-16" fill="none" stroke="#a67c00" stroke-width="3.5"
 stroke-linecap="round" stroke-linejoin="round"/></svg>
<h1>Vote enregistré</h1>
<p>Tes 10 choix ont bien été pris en compte.<br>Tu peux fermer cette page en toute sécurité.</p>
</div></body></html>""")

@app.post("/v/{tok}/draft")
async def draft(tok: str, request: Request):
    em = email_of(tok)
    if not em:
        raise HTTPException(404, "lien inconnu")
    if em in _set("ANSWERED") or em in _set("REVOKED"):
        raise HTTPException(403, "lien déjà utilisé ou désactivé")
    form = await request.form()
    write_draft(em, [int(x) for x in form.getlist("c") if x.isdigit()])
    return PlainTextResponse("ok")

@app.get("/admin/restants", response_class=PlainTextResponse)
def restants():
    done = _set("ANSWERED")
    return "\n".join(em for em in load()["emails"] if em not in done)
