# Architecture — sondage-excel

## Principe
Un seul fichier `app.py` (FastAPI) + un xlsx de propositions + un xlsx d'état. Pas de base de données, pas de SaaS, pas de tunnel : l'app écoute en LAN et le xlsx reste la source de vérité.

## Flux d'une réponse
1. Le votant ouvre `GET /v/<token>` ; le token est HMAC-SHA256(secret, email) tronqué à 32 hex.
2. L'app vérifie : token valide, email ni dans Repondu ni dans Revoques (`etat.xlsx`).
3. Elle rend la page : les 20 lignes du xlsx dont l'email correspond, avec le brouillon pré-coché (feuille Brouillons).
4. À chaque changement de case, le navigateur POSTe le brouillon (`/v/<token>/draft`) → feuille Brouillons.
5. `POST /v/<token>` : validation compte=10 + choix ⊂ liste ; écrit la colonne « choisi par » du xlsx (dédup id+email), atomique tmp+replace + `.bak` ; ajoute l'email à Repondu.
6. Toute nouvelle ouverture du même lien → page « Lien déjà utilisé » (403).

## Fichiers d'état
- `etat.xlsx` : Repondu (qui a voté), Revoques (liens coupés), Brouillons (choix en cours).
- xlsx de propositions : source des listes + colonne « choisi par » = les réponses.

## Sécurité
- Secret HMAC côté serveur uniquement ; liens non périssables mais révocables.
- Usage unique garanti par la feuille Repondu.
- Écriture atomique + backup contre corruption du xlsx.
- App en LAN seulement ; le xlsx n'est jamais servi par HTTP.

## Choix assumés
- xlsx plutôt que BDD : le fichier est déjà le support métier de Titou (OneDrive).
- Brouillon côté serveur (pas de cookie) : fonctionne même si le votant change de poste.
- Pas de framework front : HTML/CSS inline dans app.py, une seule pièce à déployer.
