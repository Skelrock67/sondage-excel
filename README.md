# sondage-excel

Sondage web auto-hébergé pour liste de mails : chaque votant reçoit un **lien magique** personnel, voit **sa liste de 20 propositions** (issue d'un xlsx), en choisit **exactement 10**, et les choix sont rangés dans la colonne « choisi par » du classeur.

## Pourquoi
Microsoft Forms ne gère pas de liste personnalisée par personne à grande échelle (2000 votants). Une petite app auto-hébergée sur le réseau interne garde les données d'entreprise chez elles : aucun tunnel public, aucun SaaS.

## Fonctionnalités
- Lien magique HMAC-SHA256 par votant (secret serveur), **non périssable mais révocable**.
- **Usage unique** : après vote, le lien renvoie la page « Lien déjà utilisé ».
- **Brouillon** : les choix en cours sont auto-enregistrés et repris au retour.
- Blocage client au-delà de 10 choix + validation serveur (compte exact, appartenance à la liste).
- Écriture atomique dans le xlsx (tmp + replace + `.bak`), dédup idempotente.
- `/admin/restants` : liste des non-répondants pour relances.
- État tout-en-xlsx : `etat.xlsx` (feuilles Repondu / Revoques / Brouillons).
- Pages soignées (cartes, compteur aria-live, reduced-motion) selon web-interface-guidelines.

## Lancer
```
pip install fastapi uvicorn python-multipart openpyxl
set SONDAGE_XLSX=<chemin du xlsx propositions>
set SONDAGE_SECRET=<secret>
uvicorn app:app --host 0.0.0.0 --port 3000
```
xlsx attendu : colonnes `id`, `libellé`, `attribution`, `email` (+ une ligne par proposition).
Liens : `http://<hote>:3000/v/<token>` où token = HMAC du mail (voir `tok()`).

## Test total
`test_total.py` rejoue tout le scénario avec vérification chiffrée de chaque étape (setup, mails mailpit, brouillon, votes, usage unique, restants, révocation, état xlsx).

## Sandbox de zéro
`docs/SETUP-SANDBOX.md` : protocole docker + mailpit + deps + xlsx d'exemple + app + test, et script one-shot `scripts/setup_sandbox.ps1`. Mailpit n'est pas un paquet pip (voir `docs/EXPLOITATION.md`, section « Mailpit »).

## Sécurité
- xlsx jamais exposé publiquement ; app en LAN uniquement (pare-feu port 3000).
- Secret HMAC côté serveur seulement ; liens révocables via `add_revoked`.
- Écriture atomique + backup contre corruption.
