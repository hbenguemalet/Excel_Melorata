# 🎵 Notation d'albums — Excel + Python + Power BI

Projet perso de data analyse : je note chaque titre des albums que j'écoute (/10), le classeur calcule
les moyennes, des classements (artistes, albums, styles), ma collection CD/vinyles et une wishlist.
Un bot Python récupère automatiquement les tracklists depuis Apple Music et produit un modèle de données
propre pour Power BI.

## Chiffres
60 artistes · 231 albums · 1 982 titres · 534 featurings

## Architecture
```
Apple Music (API iTunes Search)
        │  bot_musique.py ajouter
        ▼
Artistes.xlsx  ── saisie des notes (1 feuille par artiste, 1 bloc de 5 colonnes par album)
        │  bot_musique.py maj
        ├──► Sommaire   (tops 20 / pires, top 10 par style, meilleurs sons ★)
        ├──► Collection (CD / vinyle possédés, wishlist auto : note > 8,5 CD, > 9 vinyle)
        └──► powerbi/*.csv  modèle en étoile
              dim_artiste ─┐
              dim_album ───┼── fait_son ── pont_featuring
```

## Utilisation
```bash
pip install -r requirements.txt
python bot_musique.py                      # menu (ou double-clic sur lancer_bot.bat)
python bot_musique.py ajouter "SZA" "SOS"  # ajoute l'album : titres, année, style, featurings
python bot_musique.py ajouter "SZA"        # liste la discographie, choix multiple
python bot_musique.py completer            # récupère les années / styles manquants
python bot_musique.py maj                  # trie par année, régénère Sommaire + Collection + CSV
```
Excel doit être fermé pendant l'exécution. Une sauvegarde horodatée est faite à chaque écriture (10 gardées).

## Noter depuis le téléphone
Une appli web (`docs/`) permet de noter les titres, de mettre des favoris et d'ajouter des albums. Pas de serveur :
```
Téléphone ──► notes_mobile/attente/*.json (GitHub) ──► GitHub Actions : bot_musique.py mobile ──► Artistes.xlsx + CSV
```
**Installation (une fois)**
1. Sur GitHub : Settings → Pages → *Deploy from a branch* → `main` / `docs`.
2. Sur le téléphone : ouvrir https://hbenguemalet.github.io/Excel_Melorata/ puis « Ajouter à l'écran d'accueil ».
3. Depuis l'icône, dans Réglages : créer un jeton GitHub limité à ce dépôt (Contents : Read and write) et le coller.

**À savoir**
- Les notes partent 15 s après la dernière modification ; sans connexion, elles attendent dans le téléphone.
- Avant d'ouvrir l'Excel sur le PC, lancer le bot (choix 3) pour récupérer les notes du téléphone.
- Si l'Excel a aussi été modifié sur le PC, le bot garde ces modifications et y ajoute celles du téléphone
  (le téléphone gagne si le même titre a été noté des deux côtés).
- `notes_mobile/journal.jsonl` garde l'historique de tout ce qui vient du téléphone.

## Synchro avec Melorata
`synchro_melorata.py` garde l'Excel et mon compte [Melorata](https://melorata.com) à jour dans les deux sens, chaque nuit
(`.github/workflows/melorata.yml`), avec l'API de synchro ouverte par son développeur.

**Première fois**
1. Melorata : Réglages → Confidentialité → « Clé de synchronisation » → « Créer une clé ».
2. GitHub : Settings → Secrets and variables → Actions → New repository secret, nom `MELORATA_KEY`.
3. GitHub : Actions → Synchro Melorata → Run workflow → `aperçu`. Rien n'est modifié ; le rapport s'affiche dans le résumé.
4. Si le rapport convient : Run workflow → `synchroniser`. La synchro tourne ensuite toute seule chaque nuit.

**Règles**
- Le côté modifié depuis la dernière synchro gagne ; si les deux ont changé, Melorata gagne.
- Notes différentes dès le départ : listées, rien n'est changé. Corriger la note du mauvais côté, ou choisir `excel` / `melorata` dans « garder ».
- Une case vide n'efface rien. La note d'un album reste la moyenne de ses titres.
- Rien n'est deviné : les titres introuvables sont listés. Pour un nom écrit autrement, compléter `melorata/correspondances.json`.
- Les albums et EP notés sur Melorata sont ajoutés à l'Excel avec leurs titres notés ; les singles sont seulement listés.

## Conventions de saisie
- Ligne 1 : album | style | année — ligne 3 : en-têtes + moyenne — à partir de la ligne 4 : titres
- Un `*` à la fin d'un titre = favori (remonte dans « Meilleurs sons »)
- Collection : `V` = possédé, `X` = non possédé

## Ce que la migration depuis l'ancien .xlsm a corrigé (`optimiser.py`)
- 5 modules VBA + 45 boutons remplacés par un script Python versionnable (macros d'origine dans `legacy_vba/`)
- Moyennes `AVERAGE(B:B)` (colonne entière) → plages bornées avec `IFERROR` (plus de `#DIV/0!`)
- Notes saisies en texte (`"7.5"`) ignorées par Excel → converties en nombres (moyenne de *Rupture* : 9 → 8,44)
- Moyenne codée en dur et périmée (*Sonder Son*) → formule
- Années saisies dans la colonne Style, styles en doublon (`RAP`/`Rap`), espaces parasites dans les noms
- Fichier : 384 Ko → ~140 Ko

## Power BI
Obtenir les données → Dossier → `powerbi/` (ou chaque CSV), séparateur `;`, décimale `,`.
Relations : `dim_artiste[artiste_id]` 1→* `dim_album`, `dim_album[album_id]` 1→* `fait_son`,
`fait_son[son_id]` 1→* `pont_featuring`.


## Pourquoi ces fonctionnalités
Projet pour apprendre la data sur un sujet que je connais : mes écoutes.
- **Bot Python (API iTunes) à la place de 5 macros VBA et 45 boutons** : saisie des tracklists automatique, code versionnable ; les macros d'origine restent dans `legacy_vba/`.
- **`optimiser.py`** : corrige les erreurs de l'ancien fichier (`#DIV/0!`, notes en texte, doublons de styles) pour des moyennes fiables.
- **Sommaire, Collection et wishlist automatiques** : classements et envies d'achat (CD > 8,5, vinyle > 9) sans calcul manuel.
- **Export CSV en modèle en étoile pour Power BI** : s'entraîner à la modélisation et alimenter le portfolio (`hbenguemalet.github.io` lit ces CSV).
- **Sauvegarde horodatée à chaque écriture** : l'Excel est modifié par un script, donc on peut revenir en arrière.
