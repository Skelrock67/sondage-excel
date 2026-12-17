# Protocole sandbox — de zéro au sondage qui tourne

Suivre les étapes dans l'ordre : à la fin, le code tourne et le test total est vert.

## 1. Prérequis
- Docker Desktop installé et lancé (ou un binaire mailpit à la place).
- Python 3.10+.

## 2. Mailpit (SMTP de test)
```
docker run -d --name mailpit -p 1025:1025 -p 8025:8025 axllent/mailpit
```
Vérifier : http://127.0.0.1:8025 répond.

## 3. Dépendances Python
```
pip install fastapi uvicorn python-multipart openpyxl
```

## 4. xlsx de test
```
python tools/make_xlsx.py
```
Crée `sondage-test.xlsx` (60 lignes, 3 votants fictifs).

## 5. Lancer l'app
```
set SONDAGE_XLSX=<chemin du xlsx>
set SONDAGE_SECRET=testsecret
uvicorn app:app --host 127.0.0.1 --port 3000
```

## 6. Test total chiffré
```
set PYTHONIOENCODING=utf-8
python tests/test_total.py
```
Attendu : 15 ✓ et « TEST TOTAL : TOUT VERT ».

## 7. Ouvrir un lien de votant
`http://127.0.0.1:3000/v/<token>` — token d'un votant :
`python -c "import hmac,hashlib;print(hmac.new(b'testsecret', b'alice@fictif.test', hashlib.sha256).hexdigest()[:32])"`

## Tout-en-un
`powershell -ExecutionPolicy Bypass -File scripts/setup_sandbox.ps1` enchaîne 2 à 6.
