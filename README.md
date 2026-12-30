# Nos photos

Galerie photo personnelle : lit `galerie.json` et les photos directement dans OneDrive (Microsoft Graph, lecture seule). Aucune photo n'est copiée ni publiée : ce dépôt ne contient que le code.

## Mise en ligne (GitHub Pages)
1. Dépôt `zevinci/galerie` → Settings → Pages → Source : *Deploy from a branch*, branche `main`, dossier `/ (root)`.
2. Adresse : https://zevinci.github.io/galerie/
3. Dans l'inscription Microsoft (entra.microsoft.com → App registrations → Galerie photos → Authentication), la plateforme « Application monopage » doit contenir les URI de redirection :
   - `https://zevinci.github.io/galerie/`
   - `http://localhost:8000/` (tests en local : `python -m http.server 8000`)

## Réglages
`config.js` : identifiant d'application, chemin de `galerie.json` dans OneDrive (`Documents/Galerie/galerie.json`), dossier des photos (`Images`, avec repli sur le dossier spécial « Pictures »).

## Mettre à jour la galerie
Après des corrections dans l'outil local : `python exporter.py` (dans `Documents\galerie_index\scripts`), puis copier `galerie.json` dans `D:\OneDrive\Documents\Galerie\`. L'app détecte le nouveau fichier toute seule.

## Contenu
- `index.html`, `app.css`, `app.js` : l'application (accueil par année, filtres, recherche, événement, visionneuse, « Ce jour-là », carte, réglages)
- `sw.js`, `manifest.webmanifest`, `icons/` : installation sur l'écran d'accueil
- `vendor/` : MSAL (connexion Microsoft) et Leaflet (carte), embarqués pour ne dépendre d'aucun CDN
