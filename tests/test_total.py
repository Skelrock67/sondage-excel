# Test total sondage-excel : setup propre + vérification chiffrée de chaque étape.
import hmac, hashlib, urllib.request, urllib.parse, smtplib, os, sys
from email.message import EmailMessage
import openpyxl

BASE = "http://127.0.0.1:3000"
XLSX = r"C:\Users\titou\Sandbox\sondage-test\sondage-test.xlsx"
ETAT = r"C:\Users\titou\Documents\Projets\sondage-excel\etat.xlsx"
SECRET = b"testsecret"
EMAILS = ["alice@fictif.test", "bob@fictif.test", "carole@fictif.test"]
ok = True

def tok(em): return hmac.new(SECRET, em.encode(), hashlib.sha256).hexdigest()[:32]
def get(p):
    try: return 200, urllib.request.urlopen(BASE + p).read().decode()
    except urllib.error.HTTPError as e: return e.code, e.read().decode()
def post(p, ids):
    data = urllib.parse.urlencode([("c", i) for i in ids]).encode()
    try: return 200, urllib.request.urlopen(urllib.request.Request(BASE + p, data=data)).read().decode()
    except urllib.error.HTTPError as e: return e.code, e.read().decode()
def check(n, libelle, attendu, obtenu):
    global ok
    good = attendu == obtenu
    ok = ok and good
    print(f"{'✓' if good else '✗'} étape {n} | {libelle} : attendu={attendu} obtenu={obtenu}")

# SETUP
for f in (ETAT,):
    if os.path.exists(f): os.remove(f)
wb = openpyxl.Workbook(); ws = wb.active
ws.append(["id", "libellé", "attribution", "email"])
i = 1
for em in EMAILS:
    for k in range(20):
        ws.append([i, f"Proposition {i}", f"Resp {i % 5}", em]); i += 1
wb.save(XLSX)
check(0, "setup xlsx : lignes propositions", 60, i - 1)
check(0, "setup xlsx : votants", 3, len(EMAILS))

# 1. mails
n = 0
for em in EMAILS:
    m = EmailMessage(); m["From"] = "sondage@fictif.test"; m["To"] = em
    m["Subject"] = "Sondage"; m.set_content("lien : %s/v/%s" % (BASE, tok(em)))
    with smtplib.SMTP("127.0.0.1", 1025) as s: s.send_message(m)
    n += 1
check(1, "mails envoyés à mailpit", 3, n)

# 2. brouillon bob 5
post("/v/" + tok("bob@fictif.test") + "/draft", range(21, 26))
_, page = get("/v/" + tok("bob@fictif.test"))
check(2, "brouillon bob repris au retour", 5, page.count(" checked>"))

# 3. alice vote 10
code, body = post("/v/" + tok("alice@fictif.test"), range(1, 11))
check(3, "alice vote 10 -> confirmation", 200, code)
wb = openpyxl.load_workbook(XLSX); ws = wb.active
col = [c.value for c in ws[1]].index("choisi par") + 1
check(3, "lignes choisi par après alice", 10, sum(1 for r in ws.iter_rows(min_row=2) if r[col - 1].value))

# 4. usage unique alice
code, _ = get("/v/" + tok("alice@fictif.test"))
check(4, "alice revient -> 403", 403, code)

# 5. bob 9 refusé puis 10 ok
code, _ = post("/v/" + tok("bob@fictif.test"), range(21, 30))
check(5, "bob 9 choix -> 400", 400, code)
code, _ = post("/v/" + tok("bob@fictif.test"), range(21, 31))
check(5, "bob 10 choix -> 200", 200, code)
wb = openpyxl.load_workbook(XLSX); ws = wb.active
check(5, "lignes choisi par après bob", 20, sum(1 for r in ws.iter_rows(min_row=2) if r[col - 1].value))

# 6. restants
code, body = get("/admin/restants")
check(6, "restants = carole seule", "carole@fictif.test", body.strip())

# 7. révocation carole
sys.path.insert(0, r"C:\Users\titou\Documents\Projets\sondage-excel")
import app; app.add_revoked("carole@fictif.test")
code, _ = get("/v/" + tok("carole@fictif.test"))
check(7, "carole révoquée -> 403", 403, code)

# 8. état xlsx
wb = openpyxl.load_workbook(ETAT)
check(8, "etat.xlsx Repondu", 2, len([r for r in wb["Repondu"].iter_rows() if r[0].value]))
check(8, "etat.xlsx Revoques", 1, len([r for r in wb["Revoques"].iter_rows() if r[0].value]))
check(8, "etat.xlsx Brouillons", 1, len([r for r in wb["Brouillons"].iter_rows() if r[0].value]))

print("== TEST TOTAL :", "TOUT VERT" if ok else "ÉCHEC", "==")
sys.exit(0 if ok else 1)
