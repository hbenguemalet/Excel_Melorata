#!/usr/bin/env python3
"""
synchro_melorata.py — Synchronise mes notes entre l'Excel et mon compte Melorata.

  python synchro_melorata.py                                 aperçu : ne modifie rien, ni ici ni sur Melorata
  python synchro_melorata.py --reel                          synchronise pour de vrai
  python synchro_melorata.py --reel --garder excel|melorata  règle aussi tous les désaccords d'un coup

La clé est lue dans la variable d'environnement MELORATA_KEY (secret GitHub Actions).

Règles :
- le côté modifié depuis la dernière synchro gagne ; si les deux ont changé, Melorata gagne ;
- note différente des deux côtés sans savoir laquelle est la bonne : listée, rien n'est changé.
  Il suffit alors de changer la note du mauvais côté, ou d'utiliser --garder ;
- une case vide ou une note retirée n'efface jamais l'autre côté ;
- rien n'est deviné : les titres et albums sans correspondance exacte sont listés.

melorata/etat.json            les notes vues à la dernière synchro
melorata/correspondances.json les noms écrits autrement sur Melorata :
    {"artistes": {"nom Excel": "nom Melorata"},
     "albums": {"artiste Excel": {"album Excel": ["autre nom sur Melorata", ...]}},
     "titres": {"artiste Excel": {"titre Excel": "titre Melorata" ou ["nom 1", "nom 2"]}}}
    « titre#2 » vise la 2e fois où le même titre apparaît dans l'album.
"""
from __future__ import annotations

import argparse, difflib, json, os, re, sys, urllib.error, urllib.request
from collections import Counter, defaultdict

import bot_musique as bot
from bot_musique import cle, trouver_feuille

URL = os.environ.get("MELORATA_URL", "https://api.melorata.com/sync/ratings")
DOSSIER = "melorata"
LOT = 200


# --------------------------------------------------------------------------- outils
def egal(a, b):
    return (a is None) == (b is None) and (a is None or abs(a - b) < 0.01)


def cle_titre(t):
    t = bot.RE_FEAT.sub("", str(t))
    return cle(re.sub(r"\s*\(Album Version\)\s*$", "", t, flags=re.I))   # suffixe Deezer, repris par Melorata


def envoyable(n):
    return 0.5 <= n <= 10 and float(n * 4).is_integer()


def appel(methode, corps=None, simulation=False):
    req = urllib.request.Request(URL + ("?dry_run=true" if simulation else ""), method=methode,
                                 data=json.dumps(corps).encode() if corps is not None else None,
                                 headers={"Content-Type": "application/json", "User-Agent": "excel-notes-sync/1.0"})
    req.add_unredirected_header("Authorization", "Bearer " + os.environ["MELORATA_KEY"].strip())
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        sys.exit({401: "⚠ Clé Melorata fausse ou révoquée : crée-en une nouvelle et remplace le secret MELORATA_KEY.",
                  429: "⚠ Trop d'appels à Melorata : relance dans une heure."}.get(
                      e.code, f"⚠ Melorata répond {e.code} : {e.read()[:300].decode(errors='replace')}"))
    except OSError as e:
        sys.exit(f"⚠ Melorata est injoignable ({e}).")


def envoyer(envois, simulation):
    """envois : [(corps, lignes)] -> [(corps, lignes, résultat)]"""
    sortie = []
    for i in range(0, len(envois), LOT):
        lot = envois[i:i + LOT]
        for res in appel("PUT", {"ratings": [c for c, _ in lot]}, simulation)["results"]:
            corps, lignes = lot[res["index"]]
            sortie.append((corps, lignes, res))
    return sortie


# --------------------------------------------------------------------------- correspondances Excel <-> Melorata
class Noms:
    def __init__(self, brut):
        self.artistes = brut.get("artistes", {})
        self.albums = brut.get("albums", {})
        self.titres = brut.get("titres", {})

    def artiste(self, feuille):
        return self.artistes.get(feuille, feuille)

    def album(self, feuille, titre):
        """Noms possibles sur Melorata, celui de l'Excel en premier."""
        return [titre.rstrip("*").strip(), *self.albums.get(feuille, {}).get(titre, [])]

    def titre(self, feuille, titre, occurrence=1):
        """Noms possibles du titre sur Melorata, le plus probable en premier."""
        t = self.titres.get(feuille, {})
        n = t.get(f"{titre}#{occurrence}", t.get(titre, titre))
        return n if isinstance(n, list) else [n]


def lire_lignes(wb, noms):
    """Une entrée par titre de l'Excel, avec un identifiant stable même si l'album change de place."""
    lignes = []
    for feuille, albums in bot.collecter(wb).items():
        vus = Counter()
        for a in albums:
            vus[cle(a.titre)] += 1
            fois, occ = Counter(), Counter()
            noms_sons = []
            for son_ in a.sons:
                fois[son_.titre_propre] += 1
                noms_sons.append(noms.titre(feuille, son_.titre_propre, fois[son_.titre_propre]))
            titres = Counter(cle_titre(n[0]) for n in noms_sons)
            rangs = Counter()
            for p, (s, n) in enumerate(zip(a.sons, noms_sons), 1):
                t = cle_titre(n[0])
                rangs[cle_titre(s.titre_propre)] += 1
                occ[t] = rangs[cle_titre(s.titre_propre)]
                lignes.append({
                    "cle": f"{feuille}|{a.titre}|{vus[cle(a.titre)]}|{s.titre_propre}|{occ[t]}",
                    "feuille": feuille, "album": a.titre, "nb": len(a.sons), "piste": p, "titre": s.titre_propre,
                    "x": s.note, "double": titres[t] > 1, "id": None,
                    "t": t, "nom_artiste": noms.artiste(feuille), "noms_titre": n,
                    "noms_album": noms.album(feuille, a.titre)})
    return lignes


def associer(lignes, notes, connus):
    index = defaultdict(set)
    for n in notes:
        for art in n["artists"]:
            for alb in n["albums"]:
                index[(cle(art), cle(alb["album"]), cle_titre(n["track"]))].add((n["track_id"], alb.get("track_number")))
    ambigus = []
    for l in lignes:
        l["id"] = connus.get(l["cle"])
        trouves = next((x for x in (index.get((cle(l["nom_artiste"]), cle(n), cle_titre(t)))
                             for t in l["noms_titre"] for n in l["noms_album"]) if x), set())
        if l["id"] is not None or not (trouves or l["double"]):    # titre en double : jamais envoyé par son seul nom
            continue
        if l["double"] or len({t for t, _ in trouves}) > 1:       # même titre deux fois : la piste doit coller
            trouves = {(t, p) for t, p in trouves if p == l["piste"]}
        ids = {t for t, _ in trouves}
        if len(ids) == 1:
            l["id"] = ids.pop()
        elif l["x"] is not None:
            l["ambigu"] = True
            ambigus.append(l)
    return ambigus


# --------------------------------------------------------------------------- décisions
def decider(lignes, notes, etat, garder):
    """-> (envois, écritures Excel [(ligne, note)], désaccords [(ligne, note Melorata)], notes non envoyables)"""
    envois, ecrire, litiges, refusees = [], [], [], []
    vu_x, vu_m = {k: v["x"] for k, v in etat["lignes"].items()}, etat["notes"]
    m_de = {n["track_id"]: n["rating"] for n in notes}
    groupes = defaultdict(list)

    def pousser(corps, ls):
        if envoyable(corps["rating"]):
            envois.append((corps, ls))
        else:
            refusees.extend(ls)

    for l in lignes:
        if l["id"] is not None:
            groupes[l["id"]].append(l)
        elif l["x"] is not None and not l.get("ambigu"):
            pousser({"artist": l["nom_artiste"], "album": l["noms_album"][0], "track": l["noms_titre"][0], "rating": l["x"]}, [l])

    for tid, ls in groupes.items():
        m = m_de.get(tid)
        m_change = m is not None and not egal(m, vu_m.get(str(tid)))
        ecarts = [l for l in ls if l["x"] is not None and not egal(l["x"], m)]
        nouveaux = [l for l in ecarts if l["cle"] not in vu_x]
        modifies = [l for l in ecarts if l["cle"] in vu_x and not egal(l["x"], vu_x[l["cle"]])]
        valeurs = {l["x"] for l in nouveaux + modifies}

        def vers_melorata():
            corps = {"track_id": tid, "rating": next(iter(valeurs))}
            pousser(corps if m is None else {**corps, "previous": m}, ls)

        if m is None:
            if len(valeurs) == 1:
                vers_melorata()
            elif valeurs:
                litiges += [(l, None) for l in ecarts]
            continue
        if not nouveaux and modifies and not m_change and len(valeurs) == 1:
            vers_melorata()                                      # changé seulement dans l'Excel
        elif not nouveaux and m_change:
            ecrire += [(l, m) for l in ls if not egal(l["x"], m)]
        else:
            ecrire += [(l, m) for l in ls if l["x"] is None and l["cle"] not in vu_x]
            if ecarts and garder == "melorata":
                ecrire += [(l, m) for l in ecarts]
            elif ecarts and garder == "excel" and len({l["x"] for l in ecarts}) == 1:
                valeurs = {ecarts[0]["x"]}
                vers_melorata()
            else:
                litiges += [(l, m) for l in ecarts]
    return envois, ecrire, litiges, refusees


def nouveaux_albums(wb, lignes, notes, etat, noms):
    """Notes Melorata absentes de l'Excel -> (événements, à vérifier, singles)."""
    connus = {l["id"] for l in lignes}
    reste = [n for n in notes if n["track_id"] not in connus]
    par_artiste = {cle(noms.artiste(f)): f for f in {l["feuille"] for l in lignes}}
    albums = defaultdict(dict)                                   # feuille -> {clé album Melorata: titre Excel}
    titres = defaultdict(set)
    for l in lignes:
        for n in l["noms_album"]:
            albums[l["feuille"]][cle(n)] = l["album"]
        titres[l["feuille"]].add(l["t"])

    def feuille_de(n):
        for a in n["artists"]:
            if cle(a) in par_artiste:
                return par_artiste[cle(a)]
        return (trouver_feuille(wb, n["artists"][0]) or bot.nom_feuille(n["artists"][0])) if n["artists"] else None

    evts, verifier, singles, groupes, infos = [], [], [], defaultdict(list), {}
    candidats = []
    for n in reste:
        f = feuille_de(n)
        projets = [p for p in n["albums"] if str(p.get("type", "")).lower() != "single"]
        if not f or not projets:
            singles.append(n)
            continue
        deja = next((p for p in projets if cle(p["album"]) in albums[f]), None)
        if deja is None:
            candidats.append((n, f, projets))
            continue
        titre_excel = albums[f][cle(deja["album"])]
        # Le titre est ajouté, sauf s'il ressemble à un titre de l'album pas encore relié (faute de frappe probable)
        t = cle_titre(n["track"])
        if any(l["feuille"] == f and l["album"] == titre_excel and (l["t"] == t or (
                l["id"] is None and difflib.SequenceMatcher(None, l["t"], t).ratio() > 0.6)) for l in lignes):
            verifier.append((n, f, deja["album"], "l'album est dans l'Excel mais pas ce titre (écrit autrement ?)"))
        else:
            evts.append(evt_titre(n, f, titre_excel, deja))
            evts.append(evt_note(f, titre_excel, n["track"], n["rating"]))
    frequence = Counter(p["project_id"] for _, _, ps in candidats for p in ps)
    for n, f, ps in candidats:                                   # titre sur plusieurs projets : un seul est choisi
        p = min(ps, key=lambda p: (str(p.get("type", "")).lower() != "album", -frequence[p["project_id"]], p["project_id"]))
        groupes[(f, p["project_id"])].append((n, p))
        infos[(f, p["project_id"])] = p["album"]
    for (f, pid), ts in groupes.items():
        nom, k = infos[(f, pid)], cle(infos[(f, pid)])
        proche = next((t for c, t in albums[f].items() if difflib.SequenceMatcher(None, c, k).ratio() > 0.8
                       or (min(len(c), len(k)) >= 3 and (c in k or k in c))), None)
        communs = sum(cle_titre(n["track"]) in titres[f] for n, _ in ts)
        if proche or communs * 2 >= len(ts):
            raison = f"ressemble à « {proche} » de l'Excel" if proche else "ses titres sont déjà dans un autre album de l'Excel"
            verifier += [(n, f, nom, raison) for n, _ in ts]
            continue
        ts.sort(key=lambda x: (x[1].get("track_number") or 999, x[0]["track_id"]))
        evts.append({"type": "album", "source": "melorata", "artiste": f, "album": nom, "annee": None, "genre": None,
                     "titres": [{"titre": bot.nettoyer_titre(n["track"])[0], "featuring": feats(n, f, noms)} for n, _ in ts]})
        evts += [evt_note(f, nom, n["track"], n["rating"], i, len(ts)) for i, (n, _) in enumerate(ts, 1)]
    return evts, verifier, singles


def feats(n, feuille, noms):
    autres = [a for a in n["artists"] if cle(a) not in (cle(feuille), cle(noms.artiste(feuille)))]
    return ", ".join(autres) or bot.nettoyer_titre(n["track"])[1]


def evt_note(feuille, album, titre, note, piste=None, nb=None):
    return {"type": "note", "source": "melorata", "artiste": feuille, "album": album, "nb_titres": nb, "piste": piste,
            "titre": bot.nettoyer_titre(titre)[0], "note": round(note, 2)}


def evt_titre(n, feuille, album, projet):
    return {"type": "titre", "source": "melorata", "artiste": feuille, "album": album, "titre": bot.nettoyer_titre(n["track"])[0],
            "featuring": ", ".join(n["artists"][1:]) or None, "position": (projet.get("track_number") or 10**6) - 1}


def completer_infos(evts):
    """Année et style depuis Apple Music, si possible (sinon : `bot_musique.py completer`)."""
    for ev in evts:
        if ev["type"] != "album":
            continue
        try:
            r = next((r for r in bot.chercher_albums(ev["artiste"], ev["album"], True)
                      if cle(bot.nettoyer_album(r["collectionName"])) == cle(ev["album"])), None)
        except (OSError, ValueError, KeyError):
            return
        if r:
            ev["annee"], ev["genre"] = int(r["releaseDate"][:4]) if r.get("releaseDate") else None, r.get("primaryGenreName")


EDITIONS = ("(Deluxe)", "(Deluxe Edition)", "(Deluxe Version)", "Deluxe", "(Expanded Edition)", "(Expanded)", "(Extended)",
            "(Bonus Track Version)", "(Bonus Version)", "(Remastered)", "(Remastered Edition)", "(Special Edition)",
            "(International Version)", "(Reloaded)", "(Explicit)", "EP", "- EP", "(Standard)")


def chercher_noms(resultats):
    """Aperçu seulement : essaie (sans rien enregistrer) les noms d'édition courants des albums introuvables."""
    par_album = defaultdict(list)
    for corps, ls, res in resultats:
        if res["status"] == "not_found":
            par_album[(ls[0]["feuille"], ls[0]["album"])].append((corps, ls))
    essais = []
    for (_, alb), sons in par_album.items():
        if len(sons) < 3:                                        # un ou deux titres : c'est le titre qui diffère
            continue
        nom = sons[0][0]["album"]
        nu = nom.split(" (")[0].split(" [")[0].split(" - ")[0]
        variantes = {f"{b} {e}" for b in (nom, nu) for e in EDITIONS} | {nu, f"The {nu}", nu.removeprefix("The ")} - {nom}
        essais += [({**c, "album": v}, ls) for v in sorted(variantes) for c, ls in (sons[0], sons[-1])]
        for art in {sons[0][0]["artist"].removeprefix("Ms.").strip()} - {sons[0][0]["artist"]}:
            essais += [({**c, "artist": art}, ls) for c, ls in (sons[0], sons[-1])]
    trouves = {}
    for corps, ls, res in envoyer(essais, simulation=True):
        if res["status"] != "not_found":
            trouves[(ls[0]["feuille"], ls[0]["album"], corps["artist"], corps["album"])] = 1
    return [f"{f} · {a} → {art} · {alb}" for f, a, art, alb in trouves]


# --------------------------------------------------------------------------- rapport
def fr(n):
    return "–" if n is None else f"{n:g}".replace(".", ",")


class Rapport:
    def __init__(self):
        self.txt = []

    def titre(self, t):
        self.txt.append(f"\n## {t}\n")

    def liste(self, titre, elements):
        if elements:
            self.txt.append(f"\n### {titre} ({len(elements)})\n")
            self.txt += [f"- {e}" for e in elements]

    def sortir(self):
        texte = "\n".join(self.txt)
        print(texte)
        if os.environ.get("GITHUB_STEP_SUMMARY"):
            with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as f:
                f.write(texte + "\n")


def son(l):
    return f"{l['feuille']} · {l['album']} · {l['titre']}"


# --------------------------------------------------------------------------- synchro
STATUTS = {"not_found": "introuvable sur Melorata", "ambiguous": "plusieurs titres possibles sur Melorata",
           "not_ratable": "pas notable sur Melorata", "detailed": "note à sous-notes, à changer dans l'appli Melorata",
           "invalid": "note refusée", "duplicate": "titre envoyé deux fois"}


def synchroniser(reel=False, garder=None):
    dossier = bot.FICHIER.parent / DOSSIER
    f_etat, f_noms = dossier / "etat.json", dossier / "correspondances.json"
    premiere = not f_etat.exists()
    etat = {"lignes": {}, "notes": {}, "albums": []} if premiere else json.loads(f_etat.read_text(encoding="utf-8"))
    noms = Noms(json.loads(f_noms.read_text(encoding="utf-8")) if f_noms.exists() else {})
    connus = {k: v["id"] for k, v in etat["lignes"].items() if v["id"] is not None}

    notes = appel("GET")["ratings"]
    wb = bot.ouvrir()
    lignes = lire_lignes(wb, noms)
    ambigus = associer(lignes, notes, connus)
    envois, ecrire, litiges, refusees = decider(lignes, notes, etat, garder)

    m_final = {str(n["track_id"]): n["rating"] for n in notes}
    resultats = envoyer(envois, simulation=not reel)
    # Titres introuvables : autres noms connus du titre et de l'album, puis « (Album Version) » comme sur Deezer
    def essais(l):
        titres = l["noms_titre"] + [t + " (Album Version)" for t in l["noms_titre"]]
        return [(t, n) for t in titres for n in l["noms_album"]][1:]
    for i in range(max((len(essais(r[1][0])) for r in resultats if r[2]["status"] == "not_found"), default=0)):
        rates = [r for r in resultats if r[2]["status"] == "not_found" and len(essais(r[1][0])) > i]
        if rates:
            resultats = [r for r in resultats if r not in rates] + envoyer(
                [({**c, "track": essais(ls[0])[i][0], "album": essais(ls[0])[i][1]}, ls) for c, ls, _ in rates], simulation=not reel)
    renvois = []
    for corps, ls, res in resultats:
        if res["status"] == "conflict":
            for l in ls:
                l["id"] = l["id"] or res.get("track_id")
            if garder == "excel":
                renvois.append(({"track_id": res["track_id"], "rating": corps["rating"], "previous": res["rating"]}, ls))
            elif "track_id" in corps or garder == "melorata":    # changé sur Melorata pendant la synchro : Melorata gagne
                ecrire += [(l, res["rating"]) for l in ls]
            else:
                litiges += [(l, res["rating"]) for l in ls]
    if renvois:
        resultats = [r for r in resultats if r[2]["status"] != "conflict"] + envoyer(renvois, simulation=not reel)
    for corps, ls, res in resultats:
        if res.get("track_id") is None or res["status"] in ("not_found", "ambiguous", "duplicate"):
            continue
        for l in ls:
            l["id"] = l["id"] or res["track_id"]
        if res.get("rating") is not None:
            m_final[str(res["track_id"])] = res["rating"]
        if res["status"] in ("created", "updated", "unchanged"):  # même titre sur une édition deluxe : même note
            ecrire += [(l, res["rating"]) for l in ls if not egal(l["x"], res["rating"])]

    evts_albums, verifier, singles = nouveaux_albums(wb, lignes, notes, etat, noms)

    # ---- rapport
    par_statut = defaultdict(list)
    for corps, ls, res in resultats:
        par_statut[res["status"]].append((corps, ls[0], res))
    r = Rapport()
    r.titre("Synchro Melorata" if reel else "Aperçu de la synchro Melorata (rien n'a été modifié)")
    fait = "" if reel else "à faire : "
    r.liste(fait + "Excel → Melorata", [f"{son(l)} : {fr(c.get('previous'))} → **{fr(c['rating'])}**"
                                        for s in ("created", "updated") for c, l, _ in par_statut[s]])
    r.liste(fait + "Melorata → Excel", [f"{son(l)} : {fr(l['x'])} → **{fr(m)}**" for l, m in ecrire])
    r.liste(fait + "albums ajoutés à l'Excel", [f"{e['artiste']} · {e['album']} ({len(e['titres'])} titres)"
                                                for e in evts_albums if e["type"] == "album"])
    r.liste(fait + "titres ajoutés à l'Excel", [f"{e['artiste']} · {e['album']} · {e['titre']}"
                                               for e in evts_albums if e["type"] == "titre"])
    r.liste("⚠ Désaccords : quelle note garder ?", [f"{son(l)} : Excel **{fr(l['x'])}**, Melorata **{fr(m)}**" for l, m in litiges])
    for st, texte in STATUTS.items():
        r.liste(f"Pas envoyé : {texte}", [f"{son(l)} ({fr(c['rating'])})" for c, l, _ in par_statut[st]])
    r.liste("Pas envoyé : même titre deux fois dans l'album, à vérifier", [son(l) for l in ambigus])
    r.liste("Pas envoyé : Melorata accepte de 0,5 à 10, par quarts de point", [f"{son(l)} ({fr(l['x'])})" for l in refusees])
    r.liste("Pas ajouté à l'Excel : à vérifier", [f"{f} · {a} · {n['track']} ({fr(n['rating'])}) : {pq}" for n, f, a, pq in verifier])
    r.liste("Pas ajouté à l'Excel : singles", [f"{', '.join(n['artists'])} · {n['track']} ({fr(n['rating'])})" for n in singles])
    if len(r.txt) == 1:
        r.txt.append("Tout est déjà à jour des deux côtés.")
    if not reel:
        S = json.loads((dossier / "sonde.json").read_text(encoding="utf-8"))
        c = defaultdict(lambda: defaultdict(list))
        for corps, _, res in envoyer([(x, None) for x in S], simulation=True):
            c[(corps["artist"], corps["album"])][res["status"]].append(corps["track"])
        r.liste("SONDE", [f"{k} : " + " ; ".join(f"{st}={len(v)}" + (f" {v}" if st != "not_found" or len(v) < 8 else "") for st, v in d.items()) for k, d in c.items()])
        arts = {bot.cle(x["artist"]) for x in S}
        r.liste("SONDE déjà notés", sorted({f"{x['artists']} · {alb['album']} · {alb.get('project_id')}" for x in notes for alb in x["albums"] if any(bot.cle(q) in arts for q in x["artists"])}))
        r.sortir()
        return

    # ---- écriture de l'Excel (journalisée : le PC peut la rejouer s'il a des modifications locales)
    evts = [{**evt_note(l["feuille"], l["album"], "", m, l["piste"], l["nb"]), "titre": l["titre"]} for l, m in ecrire]
    completer_infos(evts_albums)
    evts += evts_albums
    if evts:
        bot.appliquer_mobile(wb, evts)
        bot.mise_a_jour(wb)
        bot.enregistrer(wb)
        bot.ajouter_journal(evts)
    r.liste("⚠ Pas écrit dans l'Excel", [f"{e['artiste']} · {e['album']} · {e.get('titre', '')} : {e['statut']}" for e in evts if e["statut"] != "ok"])

    # ---- état pour demain
    connus.update({l["cle"]: l["id"] for l in lignes if l["id"] is not None})
    apres = lire_lignes(wb, noms)
    associer(apres, notes, connus)
    crees = set(etat["albums"]) | {f"{e['artiste']}|{cle(e['album'])}" for e in evts if e["type"] == "album" and e["statut"] == "ok"}
    dossier.mkdir(exist_ok=True)
    f_etat.write_text(json.dumps({
        "lignes": {l["cle"]: {"id": l["id"], "x": l["x"]} for l in apres if l["id"] is not None or l["x"] is not None},
        "notes": m_final, "albums": sorted(crees)}, ensure_ascii=False, indent=0, sort_keys=True), encoding="utf-8", newline="\n")
    r.sortir()


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--reel", action="store_true", help="modifier vraiment l'Excel et Melorata")
    p.add_argument("--garder", choices=["excel", "melorata"], help="côté à garder pour tous les désaccords")
    p.add_argument("--quotidien", action="store_true", help="ne rien faire tant que la première synchro n'a pas été validée")
    a = p.parse_args()
    if a.quotidien and not (bot.FICHIER.parent / DOSSIER / "etat.json").exists():
        print("Première synchro pas encore validée : rien à faire.")
        return
    if not os.environ.get("MELORATA_KEY", "").strip():
        sys.exit("⚠ Le secret MELORATA_KEY n'est pas défini.")
    bot.GITHUB_AUTO = False                     # le workflow GitHub publie lui-même
    synchroniser(a.reel or a.quotidien, a.garder)


if __name__ == "__main__":
    main()
