#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Construit le catalogue de films : lit la liste Excel, les disques durs ou les deux, retrouve chaque film sur TMDb, complète les fiches
(affiche, résumé, distribution, notes IMDb et TMDb), fabrique la page, la chiffre avec le mot de passe et la publie.

    python construire.py --local --limite 40   essai sur 40 films, sans chiffrer ni publier
    python construire.py --local               tout le catalogue, page en clair dans travail/ (aperçu sur ce PC)
    python construire.py                       tout, plus la page chiffrée dans site/
    python construire.py --publier             tout, puis envoi du dossier site/ sur GitHub
    python construire.py --verifier            contrôle l'installation (outils, clés, liste) sans rien construire

Autres options :
    --sans-reseau        n'interroge aucun service : ne refait la page qu'avec ce qui est déjà en mémoire
    --tout-rechercher    oublie les recherches déjà faites et recommence (long)
    --sans-analyse       ne réanalyse pas les disques branchés (voir lire_disques.py)

Réglages : config.json (source des films, titre du site…) et .env (clés et mot de passe, jamais publiés).
Source des films (« source » dans config.json) : liste, disques ou liste+disques. Les disques s'analysent
avec lire_disques.py, un par un, branchés à tour de rôle.
Lecture de la liste : lire_liste.py. Si la liste demande une lecture sur mesure, elle s'écrit dans ma_liste.py
(même fonction lire_films), qui est alors utilisé à la place et n'est jamais remplacé par une mise à jour du kit.
"""

import argparse
import csv
import difflib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unicodedata
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime

try:
    import requests
except ModuleNotFoundError:
    raise SystemExit("Il manque des modules Python. Lancez :  python -m pip install -r requirements.txt")

import lire_liste
from lire_liste import plier

BASE = os.path.dirname(os.path.abspath(__file__))
if os.path.exists(os.path.join(BASE, "ma_liste.py")):
    import ma_liste as lecteur          # lecture sur mesure, écrite pour la liste de l'utilisateur
else:
    lecteur = lire_liste
TRAVAIL = os.path.join(BASE, "travail")            # fichiers de travail : rien d'ici n'est publié
MODELE = os.path.join(BASE, "modele", "page.html")
PAGE_CLAIRE = os.path.join(TRAVAIL, "page.html")   # la page en clair, pour l'aperçu sur ce PC
CATALOGUE_JSON = os.path.join(TRAVAIL, "catalogue.json")
A_VERIFIER = os.path.join(TRAVAIL, "a_verifier.csv")
CACHE = os.path.join(TRAVAIL, "cache_api.json")
NUMEROS_LOCAUX = os.path.join(TRAVAIL, "numeros_locaux.json")
DATES_AJOUT = os.path.join(TRAVAIL, "dates_ajout.json")
LISTE_ET_DISQUES = os.path.join(TRAVAIL, "liste_et_disques.csv")
CORRECTIONS = os.path.join(BASE, "corrections.json")
FICHIER_SYNCHRO = "catalogue-sync.json"

CONFIG_DEFAUT = {
    "titre_site": "Ma filmothèque",
    "source": "liste",                        # liste | disques | liste+disques
    "liste": {"fichier": "", "feuille": "", "ligne_entetes": 1, "colonnes": {}},
    "disques": {"dossiers": [], "noms": {}, "ignorer": ["perso", "personnel", "privé"], "genres": []},
    "titre_affiche": "liste",                 # liste | francais | original
    "genres": "tmdb",                         # tmdb (genres TMDb en français) | liste (genres de la liste)
    "listes_a_voir": ["À voir"],              # une ou deux listes
    "nom_emplacements": "Disque",
    "ordre_emplacements": [],
    "langues_bandes_annonces": ["fr", "en"],
    "dossier_site": "site",
}

PAYS = {
    "AR": "Argentine", "AT": "Autriche", "AU": "Australie", "BE": "Belgique", "BG": "Bulgarie", "BR": "Brésil",
    "CA": "Canada", "CH": "Suisse", "CL": "Chili", "CN": "Chine", "CO": "Colombie", "CU": "Cuba", "CZ": "Tchéquie",
    "CS": "Tchécoslovaquie", "XC": "Tchécoslovaquie", "DE": "Allemagne", "DD": "Allemagne de l'Est",
    "XG": "Allemagne de l'Est", "DK": "Danemark", "DZ": "Algérie", "EG": "Égypte", "ES": "Espagne", "FI": "Finlande",
    "FR": "France", "GB": "Royaume-Uni", "GE": "Géorgie", "GR": "Grèce", "HK": "Hong Kong", "HR": "Croatie",
    "HU": "Hongrie", "ID": "Indonésie", "IE": "Irlande", "IL": "Israël", "IN": "Inde", "IR": "Iran", "IS": "Islande",
    "IT": "Italie", "JP": "Japon", "KR": "Corée du Sud", "LB": "Liban", "LU": "Luxembourg", "MA": "Maroc",
    "ML": "Mali", "MX": "Mexique", "NL": "Pays-Bas", "NO": "Norvège", "NZ": "Nouvelle-Zélande", "PE": "Pérou",
    "PH": "Philippines", "PL": "Pologne", "PS": "Palestine", "PT": "Portugal", "RO": "Roumanie", "RS": "Serbie",
    "RU": "Russie", "SU": "URSS", "SE": "Suède", "SN": "Sénégal", "TH": "Thaïlande", "TN": "Tunisie", "TR": "Turquie",
    "TW": "Taïwan", "UA": "Ukraine", "US": "États-Unis", "UY": "Uruguay", "VN": "Viêt Nam", "YU": "Yougoslavie",
    "ZA": "Afrique du Sud", "BF": "Burkina Faso", "KZ": "Kazakhstan", "SK": "Slovaquie", "SI": "Slovénie",
    "EE": "Estonie", "LT": "Lituanie", "LV": "Lettonie", "BA": "Bosnie-Herzégovine", "MK": "Macédoine du Nord",
    "AM": "Arménie", "SA": "Arabie saoudite", "SG": "Singapour", "MY": "Malaisie", "VE": "Venezuela", "BO": "Bolivie",
}


# ══════════════════════════════════════════════════════════════
# RÉGLAGES
# ══════════════════════════════════════════════════════════════

def lire_env(chemin):
    env = {}
    if os.path.exists(chemin):
        with open(chemin, "r", encoding="utf-8-sig") as f:
            for ligne in f:
                ligne = ligne.strip()
                if not ligne or ligne.startswith("#") or "=" not in ligne:
                    continue
                k, v = ligne.split("=", 1)
                env[k.strip()] = v.strip().strip('"').strip("'")
    return env


def lire_config():
    chemin = os.path.join(BASE, "config.json")
    if not os.path.exists(chemin):
        raise SystemExit("config.json manque : copiez config.exemple.json sous ce nom et remplissez-le.")
    with open(chemin, "r", encoding="utf-8-sig") as f:
        perso = json.load(f)
    config = json.loads(json.dumps(CONFIG_DEFAUT))
    for k, v in perso.items():
        if isinstance(v, dict) and isinstance(config.get(k), dict):
            config[k].update(v)
        else:
            config[k] = v
    return config


def lire_json(chemin, defaut):
    if os.path.exists(chemin):
        with open(chemin, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    return defaut


def ecrire_json(chemin, donnees, indent=None):
    tmp = chemin + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(donnees, f, ensure_ascii=False, indent=indent)
    os.replace(tmp, chemin)


ENV = lire_env(os.path.join(BASE, ".env"))
TMDB_KEY = ENV.get("TMDB_KEY", "")
OMDB_KEY = ENV.get("OMDB_KEY", "")
SITE_PASSWORD = ENV.get("SITE_PASSWORD", "")
GIST_ID = ENV.get("GIST_ID", "")


class Cache:
    """Mémoire des réponses des services, pour ne jamais redemander deux fois la même chose."""

    def __init__(self, chemin):
        self.chemin = chemin
        self.verrou = threading.Lock()
        self.donnees = lire_json(chemin, {})

    def get(self, source, cle):
        return self.donnees.get(f"{source}:{cle}")

    def set(self, source, cle, valeur):
        with self.verrou:
            self.donnees[f"{source}:{cle}"] = valeur

    def enregistrer(self):
        with self.verrou:
            ecrire_json(self.chemin, self.donnees)


# ══════════════════════════════════════════════════════════════
# TMDb : RETROUVER LE BON FILM
# ══════════════════════════════════════════════════════════════

session = requests.Session()


def tmdb(chemin, **params):
    """Une question à TMDb. Retourne le JSON, {} si TMDb ne connaît pas, None si le service n'a pas pu répondre."""
    params["api_key"] = TMDB_KEY
    for essai in range(4):
        try:
            r = session.get("https://api.themoviedb.org/3" + chemin, params=params, timeout=20)
        except requests.RequestException:
            time.sleep(1 + essai)
            continue
        if r.status_code == 401:
            raise SystemExit("TMDb refuse la clé : vérifiez TMDB_KEY dans le fichier .env (clé « API Key », pas le jeton long).")
        if r.status_code == 404:
            return {}
        if r.status_code == 429:
            time.sleep(float(r.headers.get("Retry-After", 2)) + 0.5)
            continue
        if r.ok:
            return r.json()
        time.sleep(1 + essai)
    return None


def cle_film(film):
    """Ce qui identifie un film de la liste : son titre replié et son année."""
    return f"{plier(film['titre'])}|{film.get('annee') or ''}"


def variantes_titre(titre):
    """Formes d'un titre à essayer dans la recherche, quand la liste le décore :
    « Alien [Ed. initiale] », « Ben Hur (Part 02) », « J.Bond : Octopussy », « Mad Max IV : Fury Road », « Chernobyl 02 ».
    Retourne (formes entières, morceaux, formes sans numéro). Un titre retrouvé seulement une fois son numéro
    enlevé (« Dekalog 06 » → « Dekalog ») désigne peut-être un autre volet : il reste à vérifier."""
    entieres, morceaux, reduites = [], [], []

    def ajoute(liste, t):
        t = re.sub(r"\s+", " ", t).strip(" :-–#")
        if t and plier(t) and plier(t) not in [plier(u) for u in entieres + morceaux + reduites]:
            liste.append(t)

    nu = re.sub(r"\[[^\]]*\]|\([^)]*\)", " ", titre)        # crochets et parenthèses
    nu = re.sub(r"\s#.*$", "", nu)                          # « # Bonus 01 »
    if re.search(r"\w\(\w+\)", titre):                      # « Maestro(s) » : ces parenthèses-là font partie du titre
        ajoute(entieres, re.sub(r"\[[^\]]*\]", " ", titre))
    ajoute(entieres, nu)
    sans_numero = re.sub(r"\s+\d{1,2}\s*$", "", re.sub(r"\s+", " ", nu).strip())   # numéro d'épisode en fin de titre
    parties = [p for p in re.split(r"\s[:\-–]\s|:\s", sans_numero) if p.strip()]
    sans_romain = re.sub(r"\s+(?:II|III|IV|V|VI|VII|VIII|IX)\b", "", sans_numero)     # « Mad Max IV : Fury Road »
    if len(parties) > 1:
        ajoute(entieres, sans_romain)      # le sous-titre désigne le film, le chiffre romain n'ajoute rien
        ajoute(morceaux, parties[-1])
        ajoute(morceaux, parties[0])
    # « 1968 Grenoble (13 jours en France) » : le vrai titre est parfois entre parenthèses.
    # Les mentions de partie ou d'édition (« Part 02 », « Vol. 5 », « Version longue », « 4K ») n'en sont pas.
    for entre in re.findall(r"\(([^)]+)\)", titre):
        if len(plier(entre).split()) >= 2 and len(plier(entre)) >= 8 and not MENTION.match(plier(entre)):
            ajoute(morceaux, entre)
    ajoute(reduites, sans_numero)
    ajoute(reduites, sans_romain)
    return entieres, morceaux, reduites


MENTION = re.compile(r"(part|partie|vol|volume|saison|season|episode|ed|edition|version|director|extended|remaster|restaur|"
                     r"uncut|unrated|theatrical|final cut|bonus|vf|vo|vost|4k|uhd|hd|sd|dvd|blu|noir et blanc|couleur)\b")

# Noms de pays tels qu'une liste les écrit → codes de TMDb. Sert à départager deux films de même titre et de même année.
CODES_PAYS = {plier(nom): code for code, nom in PAYS.items()}
CODES_PAYS.update({
    "usa": "US", "united states": "US", "united states of america": "US", "etats unis d amerique": "US", "uk": "GB",
    "united kingdom": "GB", "angleterre": "GB", "grande bretagne": "GB", "england": "GB", "allemagne de l ouest": "DE",
    "rfa": "DE", "west germany": "DE", "germany": "DE", "rda": "XG", "east germany": "XG", "union sovietique": "SU",
    "soviet union": "SU", "urss": "SU", "ussr": "SU", "russia": "RU", "coree": "KR", "south korea": "KR", "italy": "IT",
    "japan": "JP", "spain": "ES", "sweden": "SE", "china": "CN", "india": "IN", "belgium": "BE", "netherlands": "NL",
    "hollande": "NL", "denmark": "DK", "norway": "NO", "poland": "PL", "brazil": "BR", "mexico": "MX", "ireland": "IE",
    "new zealand": "NZ", "switzerland": "CH", "austria": "AT", "greece": "GR", "turkey": "TR", "hungary": "HU",
    "finland": "FI", "czech republic": "CZ", "republique tcheque": "CZ", "czechoslovakia": "XC", "yugoslavia": "YU",
    "taiwan": "TW", "argentina": "AR", "australia": "AU", "iceland": "IS", "egypt": "EG", "israel": "IL",
    "south africa": "ZA", "romania": "RO", "bulgaria": "BG", "croatia": "HR", "serbia": "RS", "vietnam": "VN",
})
MEMES_PAYS = [{"CS", "XC", "CZ"}, {"DD", "XG", "DE"}, {"SU", "RU"}]      # codes que TMDb emploie l'un pour l'autre


def codes_pays(valeur):
    """Les codes de pays d'une cellule de la liste : « Etats-Unis », « France, Italie », « GB »."""
    if isinstance(valeur, (list, tuple)):
        valeur = ", ".join(str(v) for v in valeur)
    codes = set()
    for nom in re.split(r"[,;/|]", str(valeur or "")):
        nom = nom.strip()
        code = nom.upper() if re.fullmatch(r"[A-Za-z]{2}", nom) else CODES_PAYS.get(plier(nom))
        if code:
            codes.add(code)
            for groupe in MEMES_PAYS:
                if code in groupe:
                    codes |= groupe
    return codes


def recherche(titre, annee, cache, serie=False):
    """Candidats TMDb pour un titre (et une année), parmi les films ou parmi les séries."""
    cle = f"{'tv|' if serie else ''}{plier(titre)}|{annee or ''}"
    deja = cache.get("recherche", cle)
    if deja is not None:
        return deja
    params = {"query": titre, "language": "fr-FR", "include_adult": "false"}
    if annee:
        params["first_air_date_year" if serie else "year"] = annee
    d = tmdb("/search/tv" if serie else "/search/movie", **params)
    if d is None:
        return []
    cands = []
    for m in (d.get("results") or [])[:6]:
        sortie = m.get("first_air_date" if serie else "release_date") or ""
        cands.append({
            "id": ("tv:" if serie else "") + str(m["id"]),
            "titre": m.get("name" if serie else "title") or "",
            "original": m.get("original_name" if serie else "original_title") or "",
            "annee": int(sortie[:4]) if sortie[:4].isdigit() else None,
            "pop": m.get("popularity") or 0,
        })
    cache.set("recherche", cle, cands)
    return cands


def note_titre(titres_plies, cand):
    """Ressemblance, de 0 à 1, entre les titres de la liste et ceux d'un candidat TMDb."""
    meilleur = 0.0
    for a in titres_plies:
        for b in (plier(cand["titre"]), plier(cand["original"])):
            if not a or not b:
                continue
            if a == b:
                return 1.0
            meilleur = max(meilleur, difflib.SequenceMatcher(None, a, b).ratio())
    return meilleur


def ecart_annee(annee, cand):
    if not annee or not cand.get("annee"):
        return None
    return abs(int(annee) - cand["annee"])


def meme_realisateur(texte_liste, realisateurs_tmdb):
    """Vrai si le réalisateur de la liste (« Brian De Palma », « De Palma », « B.DePalma ») est l'un de ceux de TMDb."""
    cibles = [re.sub(r"[^a-z]", "", plier(n)) for n in realisateurs_tmdb]
    familles = [(plier(n).split() or [""])[-1] for n in realisateurs_tmdb]
    for morceau in re.split(r"[,;/&]|\bet\b", texte_liste or ""):
        m = re.sub(r"^(?:[A-Za-zÀ-ÿ]\.\s*)+", "", morceau.strip())   # initiales en tête
        mots = plier(m).split()
        if not mots:
            continue
        nom, dernier = "".join(mots), mots[-1]
        if dernier in familles:                                       # « Y.Ozu » et « Yasujirō Ozu »
            return True
        for c in cibles:
            if (len(nom) >= 4 and nom in c) or (len(dernier) >= 4 and c.endswith(dernier)):
                return True
        # variantes d'écriture d'un même nom : Tarkovski / Tarkovsky, Rossi / Rosi
        if len(dernier) >= 4 and any(difflib.SequenceMatcher(None, dernier, f).ratio() >= 0.84 for f in familles if f):
            return True
    return False


def en_lettres_latines(s):
    """Vrai si le texte s'écrit en alphabet latin (« Seppuku » oui, « 切腹 » non)."""
    return all("LATIN" in unicodedata.name(c, "") for c in s if c.isalpha())


def details(ref, cache, forcer=False):
    """La fiche TMDb d'un film (« 603 ») ou d'une série (« tv:1396 »), réduite à ce dont la page a besoin."""
    deja = cache.get("fiche", ref)
    if deja and not forcer:
        return deja
    serie = ref.startswith("tv:")
    numero = ref[3:] if serie else ref
    d = tmdb(f"/{'tv' if serie else 'movie'}/{numero}", language="fr-FR", include_video_language="fr,en,null",
             append_to_response="credits,videos,translations" + (",aggregate_credits,external_ids" if serie else ""))
    if d is None:
        return deja or None
    if not d:
        cache.set("fiche", ref, {"inconnu": True})
        return {"inconnu": True}

    credits = d.get("credits") or {}
    # TMDb donne les noms de personnes en français quand il les a, sinon dans leur écriture d'origine (« 原恵一 »).
    # Pour ceux-là on redemande le générique en anglais, qui les donne en lettres latines (« Keiichi Hara »).
    personnes = (credits.get("cast") or [])[:24] + (credits.get("crew") or []) + (d.get("created_by") or [])
    latins = {}
    if any(not en_lettres_latines(p.get("name") or "") for p in personnes):
        en = tmdb(f"/{'tv' if serie else 'movie'}/{numero}/credits", language="en-US") or {}
        latins = {p.get("id"): p.get("name") for p in (en.get("cast") or []) + (en.get("crew") or []) if p.get("name")}

    def nom(p):
        n = p.get("name") or ""
        return n if en_lettres_latines(n) else (latins.get(p.get("id")) or n)

    equipe = defaultdict(list)

    def ajoute(role, n):
        if n and n not in equipe[role]:
            equipe[role].append(n)

    for c in credits.get("crew") or []:
        metier = c.get("job") or ""
        if metier == "Director":
            ajoute("realisateurs", nom(c))
        elif metier == "Director of Photography":
            ajoute("image", nom(c))
        elif metier in ("Original Music Composer", "Music"):
            ajoute("musique", nom(c))
        elif metier in ("Screenplay", "Writer"):
            ajoute("scenario", nom(c))
    if serie:
        # Une série a des dizaines de réalisateurs d'épisodes : ce sont ses créateurs qui tiennent lieu de réalisateur
        createurs = [nom(c) for c in d.get("created_by") or [] if c.get("name")]
        if createurs:
            equipe["realisateurs"] = createurs
        elif not equipe["realisateurs"]:
            par_episodes = sorted((d.get("aggregate_credits") or {}).get("crew") or [],
                                  key=lambda c: -sum(j.get("episode_count") or 0 for j in c.get("jobs") or [] if j.get("job") == "Director"))
            for c in par_episodes[:2]:
                if any(j.get("job") == "Director" for j in c.get("jobs") or []):
                    ajoute("realisateurs", nom(c))

    anglais = next((t.get("data") or {} for t in (d.get("translations") or {}).get("translations") or []
                    if t.get("iso_639_1") == "en"), {})
    titre_original = d.get("original_name" if serie else "original_title") or ""
    titre_en = anglais.get("name" if serie else "title") or (titre_original if d.get("original_language") == "en" else "")
    sortie = d.get("first_air_date" if serie else "release_date") or ""
    duree = d.get("runtime")
    if serie:
        par_episode = d.get("episode_run_time") or []
        if par_episode:
            duree = round(sum(par_episode) / len(par_episode)) * (d.get("number_of_episodes") or 1)
    pays = list(d.get("origin_country") or []) or [p.get("iso_3166_1") for p in d.get("production_countries") or []]

    fiche = {
        "ref": ref,
        "titre_fr": d.get("name" if serie else "title") or "",
        "titre_original": titre_original,
        "titre_en": titre_en,
        "annee": int(sortie[:4]) if sortie[:4].isdigit() else None,
        "duree": duree or None,
        "genres": [g["name"] for g in d.get("genres") or []],
        "resume": d.get("overview") or anglais.get("overview") or "",
        "affiche": d.get("poster_path"),
        "fond": d.get("backdrop_path"),
        "pays": [p for p in pays if p],
        "pays_production": [p.get("iso_3166_1") for p in d.get("production_countries") or [] if p.get("iso_3166_1")],
        "imdb": d.get("imdb_id") or (d.get("external_ids") or {}).get("imdb_id"),
        "realisateurs": equipe["realisateurs"],
        "scenario": equipe["scenario"],
        "image": equipe["image"],
        "musique": equipe["musique"],
        "distribution": [{"actor": nom(c), "character": c.get("character") or ""} for c in (credits.get("cast") or [])[:24]],
        "videos": [{"cle": v.get("key"), "langue": v.get("iso_639_1"), "type": v.get("type")}
                   for v in (d.get("videos") or {}).get("results") or [] if v.get("site") == "YouTube" and v.get("key")],
        "note": round(d["vote_average"], 1) if (d.get("vote_count") or 0) > 10 and d.get("vote_average") else None,
        "votes": d.get("vote_count") or 0,
        "lu_le": datetime.now().strftime("%Y-%m-%d"),
    }
    cache.set("fiche", ref, fiche)
    return fiche


def associer(film, corrections, cache, en_ligne=True):
    """Trouve la fiche TMDb d'un film de la liste.
    Retourne {"ref", "statut", "raison", "autres"} ; statut : sûr | à vérifier | introuvable | sans fiche | ignoré."""
    cle = cle_film(film)
    if cle in corrections:
        v = str(corrections[cle]).strip()
        if v.lower() == "ignorer":
            return {"ref": None, "statut": "ignoré", "raison": "corrections.json", "autres": []}
        if v.lower() == "aucun":
            return {"ref": None, "statut": "sans fiche", "raison": "corrections.json", "autres": []}
        return {"ref": v, "statut": "sûr", "raison": "corrections.json", "autres": []}
    if film.get("tmdb"):
        return {"ref": str(film["tmdb"]).strip(), "statut": "sûr", "raison": "numéro TMDb de la liste", "autres": []}
    if film.get("imdb") and en_ligne:
        deja = cache.get("imdb", film["imdb"])
        if deja is None:
            d = tmdb(f"/find/{film['imdb']}", external_source="imdb_id")
            if d is not None:
                deja = ([str(m["id"]) for m in d.get("movie_results") or []] + ["tv:%s" % m["id"] for m in d.get("tv_results") or []] + [""])[0]
                cache.set("imdb", film["imdb"], deja)
        if deja:
            return {"ref": deja, "statut": "sûr", "raison": "numéro IMDb de la liste", "autres": []}

    if film.get("sans_fiche"):
        return {"ref": None, "statut": "sans fiche", "raison": "indiqué par la liste", "autres": []}

    entiers, morceaux, reduits = [], [], []
    for t in [film["titre"], film.get("titre_original")] + list(film.get("autres_titres") or []):
        if not t:
            continue
        e, m, r = variantes_titre(str(t))
        entiers += [u for u in e if plier(u) not in [plier(w) for w in entiers]]
        morceaux += [u for u in m if plier(u) not in [plier(w) for w in entiers + morceaux]]
        reduits += [u for u in r if plier(u) not in [plier(w) for w in entiers + morceaux + reduits]]
    plies_entiers, plies_morceaux, plies_reduits = [plier(t) for t in entiers], [plier(t) for t in morceaux], [plier(t) for t in reduits]
    annee = film.get("annee")
    est_serie = bool(film.get("serie"))
    cands = {}

    def note_fiable(c):
        return max(note_titre(plies_entiers, c), note_titre(plies_morceaux, c))

    def note(c):
        return max(note_fiable(c), note_titre(plies_reduits, c))

    def chercher(titres, avec_annee, serie):
        for t in titres[:5]:
            a = annee if avec_annee else None
            if not en_ligne and cache.get("recherche", f"{'tv|' if serie else ''}{plier(t)}|{a or ''}") is None:
                continue
            for c in recherche(t, a, cache, serie):
                cands.setdefault(c["id"], c)

    def trouve():
        return any(note(c) >= 0.75 for c in cands.values())

    def exact():
        return any(note_titre(plies_entiers, c) >= 0.9 and (ecart_annee(annee, c) or 0) <= 1 for c in cands.values())

    for serie in ([True] if est_serie else [False, True]):
        chercher(entiers, True, serie)
        if serie and not est_serie and trouve():
            break                                # un film approchant est déjà là : parmi les séries, seul le titre exact compte
        if not trouve() and annee:
            chercher(entiers, False, serie)      # année de la liste différente de celle de TMDb
        if not trouve():
            chercher(reduits + morceaux, True, serie)
        if exact():
            break                                # sinon on regarde aussi parmi les séries (« Chernobyl », « The Crown »)
    if not cands:
        return {"ref": None, "statut": "introuvable", "raison": "aucun résultat sur TMDb", "autres": []}

    def score(c):
        e = ecart_annee(annee, c)
        malus = 0.05 if e is None else {0: 0.0, 1: 0.03, 2: 0.15}.get(e, 0.35)
        return note(c) - malus + min(c["pop"], 50) / 5000 - (0.02 if c["id"].startswith("tv:") and not est_serie else 0)

    classes = sorted(cands.values(), key=score, reverse=True)
    autres = [c["id"] for c in classes[1:4]]
    premier = classes[0]
    if note(premier) < 0.5:
        return {"ref": None, "statut": "introuvable", "raison": "aucun titre ressemblant sur TMDb", "autres": [c["id"] for c in classes[:3]]}

    if film.get("realisateur"):
        vus = []
        for c in classes[:4]:
            fiche = details(c["id"], cache) if en_ligne or cache.get("fiche", c["id"]) else None
            if not fiche or fiche.get("inconnu"):
                continue
            vus.append((c, fiche))
            if meme_realisateur(film["realisateur"], fiche["realisateurs"]) and note(c) >= 0.5:
                e = ecart_annee(annee, c)
                if note(c) >= 0.72 and (e is None or e <= 1):
                    if note_fiable(c) < 0.72 and not est_serie:
                        return {"ref": c["id"], "statut": "à vérifier", "autres": autres,
                                "raison": "bon réalisateur, mais le titre porte un numéro de partie ou d'épisode"}
                    return {"ref": c["id"], "statut": "sûr", "raison": "titre, année et réalisateur", "autres": autres}
                quoi = "titre approximatif" if note(c) < 0.72 else f"année différente ({c['annee']})"
                return {"ref": c["id"], "statut": "à vérifier", "raison": f"bon réalisateur, {quoi}", "autres": autres}
        if vus:
            c, fiche = vus[0]
            qui = ", ".join(fiche["realisateurs"][:2]) or "inconnu"
            return {"ref": c["id"], "statut": "à vérifier", "raison": f"réalisateur différent sur TMDb : {qui}", "autres": autres}
        return {"ref": premier["id"], "statut": "à vérifier", "raison": "fiche TMDb non lue", "autres": autres}

    # Pas de réalisateur dans la liste : seuls un titre entier presque identique et la bonne année suffisent
    e = ecart_annee(annee, premier)
    n = note_titre(plies_entiers, premier)
    homonymes = [c for c in classes if note_titre(plies_entiers, c) >= 0.9 and ecart_annee(annee, c) == e]
    rival = n >= 0.9 and len(homonymes) > 1
    codes = codes_pays(film.get("pays"))
    if n >= 0.9 and e is not None and e <= 1 and not rival:
        if codes:
            # Un film confidentiel d'un autre pays que celui de la liste : sans doute un homonyme (« Andor », film brésilien)
            fiche = details(premier["id"], cache) if en_ligne or cache.get("fiche", premier["id"]) else None
            if fiche and not fiche.get("inconnu") and fiche.get("pays") and (fiche.get("votes") or 0) < 50 \
                    and not (codes & set((fiche.get("pays") or []) + (fiche.get("pays_production") or []))):
                return {"ref": premier["id"], "statut": "à vérifier", "autres": autres,
                        "raison": "bon titre et bonne année, mais film peu connu et d'un autre pays que celui de la liste"}
        serie_inattendue = premier["id"].startswith("tv:") and not est_serie
        return {"ref": premier["id"], "statut": "sûr", "autres": autres,
                "raison": "titre et année (c'est une série sur TMDb)" if serie_inattendue else "titre et année"}
    if rival and e is not None and e <= 1:
        # Plusieurs films de même titre la même année : le pays de la liste, sinon la notoriété, les départage
        lues = []
        for c in homonymes[:4]:
            fiche = details(c["id"], cache) if en_ligne or cache.get("fiche", c["id"]) else None
            if fiche and not fiche.get("inconnu"):
                lues.append((c, fiche))
        du_pays = [c for c, fiche in lues if codes & set((fiche.get("pays") or []) + (fiche.get("pays_production") or []))]
        if len(du_pays) == 1:
            return {"ref": du_pays[0]["id"], "statut": "sûr", "raison": "titre, année et pays",
                    "autres": [c["id"] for c in classes if c is not du_pays[0]][:3]}
        lues.sort(key=lambda cf: -(cf[1].get("votes") or 0))
        if len(lues) > 1 and not (codes and not du_pays):
            (connu, fiche_connue), (_, suivante) = lues[0], lues[1]
            if (fiche_connue.get("votes") or 0) >= 200 and (fiche_connue.get("votes") or 0) >= 20 * max(suivante.get("votes") or 0, 1) \
                    and (not du_pays or connu in du_pays):
                return {"ref": connu["id"], "statut": "sûr", "raison": "titre et année ; les homonymes sont très peu connus",
                        "autres": [c["id"] for c in classes if c is not connu][:3]}
    raison = ("plusieurs films de même titre" if rival
              else "pas d'année dans la liste" if e is None and n >= 0.9 else "titre ou année approximatif")
    return {"ref": premier["id"], "statut": "à vérifier", "raison": raison, "autres": autres}


# ══════════════════════════════════════════════════════════════
# OMDb : NOTE IMDb
# ══════════════════════════════════════════════════════════════

def note_omdb(imdb_id, cache, etat):
    """Note IMDb (et Rotten Tomatoes quand OMDb la donne). L'offre gratuite d'OMDb est limitée à 1 000 questions
    par jour : quand la limite est atteinte on s'arrête, la suite se fera au prochain lancement."""
    deja = cache.get("omdb", imdb_id)
    if deja is not None or etat["stop"]:
        return deja or {}
    try:
        r = session.get("https://www.omdbapi.com/", params={"i": imdb_id, "apikey": OMDB_KEY}, timeout=15)
        time.sleep(0.1)
        if r.status_code == 401:
            etat["stop"] = True
            etat["message"] = "OMDb refuse la clé ou la limite du jour est atteinte"
            return {}
        d = r.json()
    except (requests.RequestException, ValueError):
        return {}
    if d.get("Response") == "False":
        if "limit" in (d.get("Error") or "").lower():
            etat["stop"] = True
            etat["message"] = "limite quotidienne d'OMDb atteinte"
            return {}
        cache.set("omdb", imdb_id, {"lu_le": datetime.now().strftime("%Y-%m-%d")})
        return {}
    res = {"lu_le": datetime.now().strftime("%Y-%m-%d")}
    if d.get("imdbRating") and d["imdbRating"] != "N/A":
        res["imdb"] = d["imdbRating"]
        if d.get("imdbVotes") and d["imdbVotes"] != "N/A":
            res["votes"] = d["imdbVotes"]
    for n in d.get("Ratings") or []:
        if n.get("Source") == "Rotten Tomatoes":
            res["rt"] = n.get("Value")
    if d.get("Plot") and d["Plot"] != "N/A":
        res["resume_en"] = d["Plot"]
    cache.set("omdb", imdb_id, res)
    etat["lus"] += 1
    return res


# ══════════════════════════════════════════════════════════════
# CATALOGUE
# ══════════════════════════════════════════════════════════════

PARTICULES = {"de", "del", "della", "dello", "dei", "degli", "di", "da", "das", "dos", "van", "von", "ten", "ter",
              "der", "den", "le", "la", "les", "du", "des", "el", "al", "bin", "ibn", "mc", "mac", "saint", "st", "st."}
NOMS_ENTIERS = {"wong kar wai", "wong kar-wai", "bong joon ho", "bong joon-ho"}


def nom_de_famille(nom):
    parts = nom.split()
    if len(parts) < 2 or nom.lower() in NOMS_ENTIERS:
        return nom
    debut = len(parts) - 1
    while debut > 0 and parts[debut - 1].lower().rstrip(".") in PARTICULES:
        debut -= 1
    return " ".join(parts[debut:])


def realisateur_court(realisateurs, homonymes):
    """« Alfred Hitchcock » → « Hitchcock » ; « Coen, J. » quand deux réalisateurs du catalogue portent le même nom."""
    courts = []
    for nom in [r.strip() for r in (realisateurs or "").split(",") if r.strip()]:
        famille = nom_de_famille(nom)
        if famille != nom and len(homonymes.get(famille.lower(), ())) > 1:
            courts.append(f"{famille}, {nom[0]}.")
        else:
            courts.append(famille)
    return ", ".join(courts)


def rang_resolution(r):
    return {"4K": 3, "HD": 2, "SD": 1}.get(r or "", 0)


def bande_annonce(videos, langues):
    for genre in ("Trailer", "Teaser", None):
        for langue in list(langues) + [None]:
            for v in videos or []:
                if (genre is None or v.get("type") == genre) and (langue is None or v.get("langue") == langue):
                    return v.get("cle")
    return None


def numero_film(ref, cle, numeros_locaux):
    """Le numéro qui identifie un film dans la page, dans les liens (#T603) et dans la synchronisation.
    C'est le numéro TMDb : il ne change pas quand la liste change, ni quand on réinstalle tout."""
    if ref and ref.startswith("tv:"):
        return 500_000_000 + int(ref[3:])
    if ref:
        return int(ref)
    if cle not in numeros_locaux:
        numeros_locaux[cle] = max(numeros_locaux.values(), default=0) + 1
    return 900_000_000 + numeros_locaux[cle]


def sources(config):
    """(avec la liste, avec les disques) d'après le réglage « source »."""
    source = plier(config.get("source") or "liste")
    avec_liste, avec_disques = "liste" in source, "disque" in source
    if not avec_liste and not avec_disques:
        raise SystemExit("config.json : « source » doit valoir liste, disques ou liste+disques.")
    return avec_liste, avec_disques


def lire_source(config, analyser=True):
    """Les films, d'après la liste, d'après les disques analysés, ou les deux.
    Les dossiers prévus dans config.json (« disques » > « dossiers ») sont d'abord réanalysés s'ils sont branchés."""
    avec_liste, avec_disques = sources(config)
    films = []
    if avec_liste:
        films = [dict(f, _origine="liste") for f in lecteur.lire_films(config) if f.get("titre")]
        print(f"  {len(films)} lignes dans la liste")
    if avec_disques:
        import lire_disques
        if analyser:
            for dossier in config["disques"].get("dossiers") or []:
                if os.path.isdir(dossier):
                    lire_disques.analyser_disque(dossier, config["disques"])
                else:
                    print(f"  Pas branché, laissé tel qu'en mémoire : {dossier}")
        details = {}
        sur_disques = [dict(f, _origine="disques") for f in lire_disques.lire_films(config, details)]
        n = len(lire_disques.inventaires())
        if not n:
            print("  Aucun disque n'a encore été analysé :  python lire_disques.py E:\\")
        else:
            print(f"  {len(sur_disques)} films sur les {n} disques analysés ({details['bonus']} suppléments laissés de côté)")
        films += sur_disques
    return films


def rapprocher(copies):
    """Liste + disques : une copie lue sur un disque et la même copie inscrite dans la liste n'en font qu'une.
    La liste garde ses titres et son classement ; le disque apporte ses emplacements et ce qui manquait."""
    de_liste = [f for f in copies if f.get("_origine") != "disques"]
    resultat, prises = list(de_liste), set()
    for d in (f for f in copies if f.get("_origine") == "disques"):
        def convient(f, strict):
            if f.get("resolution") and d.get("resolution") and f["resolution"] != d["resolution"]:
                return False
            vf, vd = plier(f.get("version") or ""), plier(d.get("version") or "")
            return vf == vd if strict else (not vf or not vd) and id(f) not in prises
        cible = next((f for f in de_liste if convient(f, True)), None) or next((f for f in de_liste if convient(f, False)), None)
        if cible is None:
            resultat.append(d)
            continue
        prises.add(id(cible))
        cible["_origine"] = "liste+disques"
        cible["emplacements"] = list(dict.fromkeys(list(cible.get("emplacements") or []) + list(d.get("emplacements") or [])))
        for champ in ("resolution", "version", "duree", "taille_go", "date_ajout", "audio", "sous_titres", "realisateur", "genre", "annee", "note"):
            if not cible.get(champ) and d.get(champ):
                cible[champ] = d[champ]
    return resultat


def construire_catalogue(films, liens, fiches, cache, config, essai=False):
    """films : lignes de la liste ou des disques ; liens : {clé: résultat d'associer} ; fiches : {ref: fiche TMDb}."""
    numeros_locaux = lire_json(NUMEROS_LOCAUX, {})
    # Date d'ajout des copies pour lesquelles la liste n'en donne pas : aucune pour celles déjà là à la première
    # construction complète, puis la date du jour où une copie apparaît pour la première fois.
    premiere_fois = not os.path.exists(DATES_AJOUT)
    dates_vues = lire_json(DATES_AJOUT, {})
    aujourdhui = datetime.now().strftime("%Y-%m-%d")

    groupes = defaultdict(list)
    for film in films:
        cle = cle_film(film)
        lien = liens[cle]
        if lien["statut"] == "ignoré":
            continue
        ref = lien["ref"] if lien["ref"] and fiches.get(lien["ref"]) and not fiches[lien["ref"]].get("inconnu") else None
        groupes[ref or "liste:" + cle].append(film)

    brouillons, ecarts = [], []
    deux_sources = all(sources(config))
    for groupe_cle, copies_liste in groupes.items():
        ref = None if groupe_cle.startswith("liste:") else groupe_cle
        fiche = fiches.get(ref) if ref else {}
        if deux_sources:
            copies_liste = rapprocher(copies_liste)
            ecarts += [f for f in copies_liste if f.get("_origine") in ("liste", "disques")]
        copies_liste.sort(key=lambda f: (-rang_resolution(f.get("resolution")), f.get("date_ajout") or ""))
        maitre = copies_liste[0]
        copies = []
        for f in copies_liste:
            repere = f"{cle_film(f)}|{f.get('resolution') or ''}|{plier(f.get('version') or '')}"
            dates_vues.setdefault(repere, None if premiere_fois or essai else aujourdhui)
            copies.append({
                "title": f["titre"],
                "version": f.get("version"),
                "resolution": f.get("resolution"),
                "drives": list(f.get("emplacements") or []),
                "size_gb": f.get("taille_go"),
                "date_added": f.get("date_ajout") or dates_vues[repere],
                "audio": list(f.get("audio") or []),
                "subs": list(f.get("sous_titres") or []),
                "note": f.get("note"),
            })
        realisateurs = ", ".join(fiche.get("realisateurs") or []) or (maitre.get("realisateur") or "")
        # Sans traduction française, TMDb renvoie le titre original, parfois dans une autre écriture : ce n'est pas un titre français
        titre_fr = fiche.get("titre_fr") or ""
        titre_fr = titre_fr if en_lettres_latines(titre_fr) else ""
        original_tmdb = fiche.get("titre_original") or ""
        choisi = {"francais": titre_fr, "original": original_tmdb if en_lettres_latines(original_tmdb) else ""}.get(config["titre_affiche"])
        titre = choisi or maitre["titre"]
        saison = lire_liste.SAISON.search(maitre["titre"]) if choisi else None
        if saison and not lire_liste.SAISON.search(titre):
            titre = f"{titre} {saison.group(0).strip()}"      # « Planète Terre - Saison 1 » : la saison de la liste reste visible
        genres_tmdb = ", ".join(fiche.get("genres") or [])
        # « tmdb » : genres TMDb seulement (ceux de la liste restent visibles sur la fiche, sous « Classement »)
        genres = (maitre.get("genre") or genres_tmdb) if config["genres"] == "liste" else genres_tmdb
        # Tous les titres connus de la liste, pour la recherche
        autres = []
        for f in copies_liste:
            for t in [f["titre"], f.get("titre_original")] + list(f.get("autres_titres") or []):
                if t and t != titre and t not in autres:
                    autres.append(t)
        pays = [PAYS.get(p, p) for p in fiche.get("pays") or []]
        # Sous le titre, le titre original n'est montré que s'il s'écrit en lettres latines ; sinon il sert à la recherche
        original = maitre.get("titre_original") or (original_tmdb if en_lettres_latines(original_tmdb) else None)
        omdb = cache.get("omdb", fiche.get("imdb") or maitre.get("imdb") or "") or {}
        brouillons.append({
            "t": numero_film(ref, cle_film(maitre), numeros_locaux),
            "title": titre,
            "original_title": original,
            "title_native": original_tmdb if original_tmdb and original_tmdb != original else None,
            "title_fr": titre_fr or None,
            "title_en": fiche.get("titre_en") or None,
            "other_titles": autres,
            "version": maitre.get("version"),
            "imdb": fiche.get("imdb") or maitre.get("imdb"),
            "tmdb": ref,
            "director": realisateurs,
            "director_short": "",
            "countries": pays,
            "year": maitre.get("annee") or fiche.get("annee"),
            "genres": genres,
            "list_genre": maitre.get("genre"),
            "duration": maitre.get("duree") or fiche.get("duree"),
            "resolution": maitre.get("resolution"),
            "copies": copies,
            "copy_count": len(copies),
            "summary": fiche.get("resume") or omdb.get("resume_en") or None,
            "trailer_yt": bande_annonce(fiche.get("videos"), config["langues_bandes_annonces"]),
            "cast": fiche.get("distribution") or [],
            "writers": ", ".join(fiche.get("scenario") or []) or None,
            "cinematog": ", ".join(fiche.get("image") or []) or None,
            "composer": ", ".join(fiche.get("musique") or []) or None,
            "poster": fiche.get("affiche"),
            "backdrop": fiche.get("fond"),
            "imdb_rating": omdb.get("imdb"),
            "imdb_votes": omdb.get("votes"),
            "rt_rating": omdb.get("rt"),
            "tmdb_rating": fiche.get("note"),
            "tmdb_votes": fiche.get("votes"),
            "date_added": max((c["date_added"] for c in copies if c["date_added"]), default=None),
            "watched": False,
            "date_watched": None,
        })

    homonymes = defaultdict(set)
    for e in brouillons:
        for nom in [r.strip() for r in e["director"].split(",") if r.strip()]:
            homonymes[nom_de_famille(nom).lower()].add(nom.lower())
    for e in brouillons:
        e["director_short"] = realisateur_court(e["director"], homonymes)

    # Deux fiches ne peuvent pas porter le même numéro
    vus = {}
    for e in brouillons:
        if e["t"] in vus:
            raise SystemExit(f"Deux fiches portent le numéro {e['t']} : « {e['title']} » et « {vus[e['t']]} ».")
        vus[e["t"]] = e["title"]

    if not essai:   # un essai sur une partie de la liste ne laisse pas de trace
        ecrire_json(NUMEROS_LOCAUX, numeros_locaux, indent=1)
        ecrire_json(DATES_AJOUT, dates_vues)
        if deux_sources:
            # Ce que la liste et les disques ne disent pas pareil : à lire avant de corriger l'un ou l'autre
            with open(LISTE_ET_DISQUES, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(["situation", "titre", "année", "résolution", "version", "emplacements"])
                for c in sorted(ecarts, key=lambda c: (c["_origine"], plier(c["titre"]))):
                    w.writerow(["dans la liste, pas vu sur les disques analysés" if c["_origine"] == "liste" else "sur un disque, absent de la liste",
                                c["titre"], c.get("annee") or "", c.get("resolution") or "", c.get("version") or "",
                                ", ".join(c.get("emplacements") or [])])
            n_liste = sum(1 for c in ecarts if c["_origine"] == "liste")
            print(f"  Liste et disques : {n_liste} copies de la liste pas vues sur les disques analysés, "
                  f"{len(ecarts) - n_liste} copies sur disque absentes de la liste → {LISTE_ET_DISQUES}")
    brouillons.sort(key=lambda e: plier(e["title"]))
    return brouillons


def ecrire_a_verifier(films, liens, fiches):
    """La liste des films dont la fiche TMDb n'est pas certaine, à ouvrir dans Excel."""
    lignes, vus = [], set()
    for film in films:
        cle = cle_film(film)
        lien = liens[cle]
        if cle in vus or lien["statut"] in ("sûr", "ignoré", "sans fiche"):
            continue
        vus.add(cle)
        fiche = fiches.get(lien["ref"]) or {} if lien["ref"] else {}
        lignes.append([
            cle, film["titre"], film.get("annee") or "", film.get("realisateur") or "", lien["statut"], lien["raison"],
            lien["ref"] or "", fiche.get("titre_fr") or "", fiche.get("titre_original") or "", fiche.get("annee") or "",
            ", ".join(fiche.get("realisateurs") or []),
            f"https://www.themoviedb.org/{'tv/' + lien['ref'][3:] if (lien['ref'] or '').startswith('tv:') else 'movie/' + lien['ref']}" if lien["ref"] else "",
            " ".join(lien.get("autres") or []),
        ])
    lignes.sort(key=lambda l: (l[4] != "introuvable", l[1].lower()))
    with open(A_VERIFIER, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["clé (à copier dans corrections.json)", "titre de la liste", "année", "réalisateur de la liste", "statut",
                    "raison", "numéro TMDb proposé", "titre TMDb", "titre original TMDb", "année TMDb", "réalisateur TMDb",
                    "page TMDb proposée", "autres candidats (numéros TMDb)"])
        w.writerows(lignes)
    return lignes


# ══════════════════════════════════════════════════════════════
# PAGE
# ══════════════════════════════════════════════════════════════

def json_pour_page(donnees):
    """JSON sur une seule ligne, sans rien qui puisse fermer la balise <script> de la page."""
    def propre(o):
        if isinstance(o, dict):
            return {k: propre(v) for k, v in o.items()}
        if isinstance(o, list):
            return [propre(v) for v in o]
        if isinstance(o, str):
            return o.replace("\r", " ").replace("\n", " ").replace("\t", " ")
        return o
    s = json.dumps(propre(donnees), ensure_ascii=False, separators=(",", ":"))
    return s.replace("<", "\\u003c").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")


def fabriquer_page(catalogue, config):
    with open(MODELE, "r", encoding="utf-8") as f:
        lignes = f.read().split("\n")
    reglages = {
        "title": config["titre_site"],
        "tmdbKey": TMDB_KEY,
        "omdbKey": OMDB_KEY,
        "gistId": GIST_ID,
        "gistFile": FICHIER_SYNCHRO,
        "lists": [str(n) for n in config["listes_a_voir"]][:2] or ["À voir"],
        "driveLabel": config["nom_emplacements"],
        "driveOrder": config["ordre_emplacements"],
    }
    faits = set()
    for n, ligne in enumerate(lignes):
        if ligne.startswith("const SITE_CONFIG = "):
            lignes[n] = "const SITE_CONFIG = " + json_pour_page(reglages) + ";"
            faits.add("config")
        elif ligne.startswith("const CATALOG_DATA = "):
            lignes[n] = "const CATALOG_DATA = " + json_pour_page(catalogue) + ";"
            faits.add("catalogue")
        elif ligne.startswith("<title>"):
            lignes[n] = "<title>" + config["titre_site"].replace("&", "&amp;").replace("<", "&lt;") + "</title>"
    if faits != {"config", "catalogue"}:
        raise SystemExit("modele/page.html n'a plus ses lignes « const SITE_CONFIG = » et « const CATALOG_DATA = ».")
    with open(PAGE_CLAIRE, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(lignes))
    ecrire_json(CATALOGUE_JSON, catalogue)


def ecrire_manifeste(dossier_site, config):
    titre = config["titre_site"]
    ecrire_json(os.path.join(dossier_site, "manifest.json"), {
        "name": titre, "short_name": titre if len(titre) <= 14 else "Films",
        "description": "Catalogue de films personnel.",
        "start_url": "./index.html", "scope": "./", "display": "standalone",
        "background_color": "#0d0d0f", "theme_color": "#0d0d0f",
        "icons": [{"src": "icon-192.png", "sizes": "192x192", "type": "image/png", "purpose": "any"},
                  {"src": "icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "any"}],
    }, indent=2)


# ══════════════════════════════════════════════════════════════
# CHIFFREMENT (StatiCrypt) ET PUBLICATION
# ══════════════════════════════════════════════════════════════

CSS_SOMBRE = """
    <style>
      html.staticrypt-html, html.staticrypt-html body, .staticrypt-content {
        background: #0d0d0f !important; color: #f5f5f5 !important;
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif !important;
        margin: 0 !important; padding: 0 !important; min-height: 100vh !important;
      }
      .staticrypt-page { width: 100% !important; max-width: 420px !important; padding: 12vh 20px 40px !important; margin: 0 auto !important; box-sizing: border-box !important; }
      .staticrypt-form { background: #18181c !important; box-shadow: 0 8px 40px rgba(0,0,0,.5), 0 0 0 1px rgba(200,160,74,.18) !important; border-radius: 14px !important; padding: 44px 32px !important; margin: 0 !important; text-align: center !important; }
      .staticrypt-form h2, .staticrypt-title { color: #fff !important; font-weight: 300 !important; font-size: 24px !important; letter-spacing: .02em !important; margin: 0 0 10px !important; }
      .staticrypt-instructions, .staticrypt-form p { color: rgba(255,255,255,.62) !important; font-size: 14px !important; line-height: 1.5 !important; margin: 0 0 24px !important; }
      .staticrypt-password-container { background: #252528 !important; border: 1px solid #2f2f34 !important; border-radius: 8px !important; margin: 0 0 14px !important; }
      .staticrypt-password-container:focus-within { border-color: #c8a04a !important; }
      .staticrypt-form input[type="password"], .staticrypt-form input[type="text"] { color: #fff !important; background: transparent !important; font-size: 16px !important; padding: 16px 48px 16px 16px !important; border: 0 !important; outline: 0 !important; }
      .staticrypt-toggle-password-visibility { filter: invert(.85) !important; }
      .staticrypt-form .staticrypt-decrypt-button { background: #c8a04a !important; color: #0d0d0f !important; font-weight: 700 !important; letter-spacing: .1em !important; border-radius: 7px !important; margin-top: 6px !important; padding: 14px !important; font-size: 13px !important; border: 0 !important; cursor: pointer !important; text-transform: uppercase !important; }
      .staticrypt-form .staticrypt-decrypt-button:hover { background: #d4ad57 !important; }
      .staticrypt-hr { margin: 20px 0 14px !important; border: 0 !important; border-top: 1px solid #2a2a30 !important; }
      .staticrypt-remember { color: rgba(255,255,255,.55) !important; font-size: 13px !important; }
      .staticrypt-remember input[type="checkbox"] { accent-color: #c8a04a !important; }
      #staticrypt-decrypt-error { color: #e56560 !important; font-size: 13px !important; margin-top: 12px !important; }
      @media (max-width: 480px) {
        .staticrypt-page { padding: 8vh 16px 24px !important; }
        .staticrypt-form { padding: 34px 22px !important; border-radius: 12px !important; }
      }
    </style>
"""

# StatiCrypt remplace tout le <head> de la page par le sien : les balises de l'icône d'écran d'accueil
# doivent donc être ajoutées ici, comme le thème sombre ci-dessus.
ENTETE_SITE = """
    <link rel="manifest" href="manifest.json">
    <link rel="icon" href="favicon.png" type="image/png">
    <link rel="apple-touch-icon" href="apple-touch-icon.png">
    <meta name="theme-color" content="#0d0d0f">
    <meta name="apple-mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
    <meta name="robots" content="noindex">
"""


def est_chiffree(chemin):
    if not os.path.exists(chemin):
        return False
    with open(chemin, "r", encoding="utf-8", errors="replace") as f:
        html = f.read()
    return "staticrypt" in html.lower() and "const CATALOG_DATA" not in html and "const SITE_CONFIG" not in html


def chiffrer(dossier_site, config):
    """Chiffre travail/page.html avec le mot de passe du .env et écrit site/index.html."""
    if not SITE_PASSWORD:
        raise SystemExit("Pas de mot de passe : remplissez SITE_PASSWORD dans le fichier .env (ou lancez avec --local).")
    if len(SITE_PASSWORD) < 12:
        print("  ATTENTION : mot de passe court. Le fichier chiffré est public : choisissez plutôt 4 mots ou 16 caractères.")
    npx = "npx.cmd" if sys.platform == "win32" else "npx"
    destination = os.path.join(dossier_site, "index.html")
    with tempfile.TemporaryDirectory() as tmp:
        prepare = os.path.join(tmp, "index.html")
        shutil.copy2(PAGE_CLAIRE, prepare)
        env = dict(os.environ, STATICRYPT_PASSWORD=SITE_PASSWORD)   # le mot de passe ne passe pas par la ligne de commande
        try:
            res = subprocess.run(
                [npx, "-y", "staticrypt@3", prepare, "--short", "--remember", "3650", "-d", tmp,
                 "--template-title", config["titre_site"],
                 "--template-instructions", "Saisissez le mot de passe pour consulter le catalogue.",
                 "--template-button", "Ouvrir",
                 "--template-placeholder", "Mot de passe",
                 "--template-remember", "Se souvenir de moi sur cet appareil",
                 "--template-error", "Mot de passe incorrect",
                 "--template-toggle-show", "Afficher le mot de passe",
                 "--template-toggle-hide", "Masquer le mot de passe"],
                capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=BASE, env=env)
        except FileNotFoundError:
            raise SystemExit("npx est introuvable : installez Node.js (voir INSTRUCTIONS_POUR_CLAUDE.md), puis relancez.")
        if res.returncode != 0:
            raise SystemExit("Le chiffrement a échoué :\n" + (res.stdout or "")[-600:] + (res.stderr or "")[-600:])
        with open(prepare, "r", encoding="utf-8") as f:
            html = f.read()
    html = html.replace("</head>", CSS_SOMBRE + ENTETE_SITE + "</head>", 1)
    html = html.replace('<html class="staticrypt-html">', '<html class="staticrypt-html" lang="fr">', 1)
    with open(destination, "w", encoding="utf-8", newline="\n") as f:
        f.write(html)
    if not est_chiffree(destination):
        os.remove(destination)
        raise SystemExit("La page produite n'est pas chiffrée : rien n'a été écrit dans le dossier du site.")
    print(f"  Page chiffrée : {destination} ({os.path.getsize(destination) // 1024:,} Ko)".replace(",", " "))


def publier(dossier_site, message):
    """Envoie le dossier du site sur GitHub (git add, commit, push)."""
    if not os.path.isdir(os.path.join(dossier_site, ".git")):
        print("  Le dossier du site n'est pas encore relié à GitHub : voir INSTRUCTIONS_POUR_CLAUDE.md, étape « Publier ».")
        return
    if not est_chiffree(os.path.join(dossier_site, "index.html")):
        raise SystemExit("index.html n'est pas chiffré : rien n'est envoyé.")

    def git(*args):
        return subprocess.run(["git", *args], cwd=dossier_site, capture_output=True, text=True, encoding="utf-8", errors="replace")

    git("add", "-A")
    res = git("commit", "-m", message)
    if res.returncode != 0:
        print("  Rien de nouveau à publier.")
        return
    res = git("push")
    if res.returncode != 0:
        raise SystemExit("L'envoi sur GitHub a échoué :\n" + (res.stderr or res.stdout)[-600:])
    print("  Site publié. La nouvelle version est en ligne dans une minute ou deux.")


# ══════════════════════════════════════════════════════════════
# CONTRÔLE DE L'INSTALLATION
# ══════════════════════════════════════════════════════════════

def verifier():
    """Dit ce qui est prêt et ce qui manque, sans rien construire et sans afficher aucun secret."""
    import importlib.util
    manques = []

    def ligne(etat, texte, conseil=""):
        print(f"  [{'OK' if etat else '!!' if etat is False else '--'}] {texte}" + (f"\n        → {conseil}" if conseil and not etat else ""))
        if etat is False:
            manques.append(texte)

    print("Outils")
    ligne(sys.version_info >= (3, 9), f"Python {sys.version.split()[0]}", "installez Python 3.9 ou plus récent")
    for module in ("requests", "openpyxl", "pyxlsb"):
        ligne(importlib.util.find_spec(module) is not None, f"module Python {module}", "python -m pip install -r requirements.txt")
    for outil, role in (("node", "Node.js, pour chiffrer la page"), ("npx", "npx, livré avec Node.js"),
                        ("git", "Git, pour publier"), ("gh", "GitHub CLI, pour créer le site et la synchronisation")):
        ligne(shutil.which(outil) is not None, role, "à installer (voir INSTRUCTIONS_POUR_CLAUDE.md, étape 1), puis rouvrir le terminal")

    print("Fichier .env (les valeurs ne sont jamais affichées)")
    if not os.path.exists(os.path.join(BASE, ".env")):
        ligne(False, ".env", "copiez .env.exemple sous le nom .env et remplissez-le dans le Bloc-notes")
    else:
        if not TMDB_KEY:
            ligne(False, "TMDB_KEY est vide", "clé gratuite sur themoviedb.org")
        else:
            try:
                r = requests.get("https://api.themoviedb.org/3/configuration", params={"api_key": TMDB_KEY}, timeout=20)
                ligne(r.ok, "TMDB_KEY : " + ("acceptée par TMDb" if r.ok else f"refusée par TMDb (réponse {r.status_code})"),
                      "c'est la clé courte « Clé d'API » qu'il faut, pas le long « jeton d'accès »")
            except requests.RequestException:
                ligne(False, "TMDB_KEY : TMDb ne répond pas", "vérifiez la connexion Internet")
        if not OMDB_KEY:
            ligne(None, "OMDB_KEY est vide : pas de note IMDb ni Rotten Tomatoes (facultatif)")
        else:
            try:
                d = requests.get("https://www.omdbapi.com/", params={"apikey": OMDB_KEY, "i": "tt0111161"}, timeout=20).json()
                bon = d.get("Response") == "True"
                limite = "limit" in (d.get("Error") or "").lower()
                ligne(True if bon or limite else False,
                      "OMDB_KEY : " + ("acceptée par OMDb" if bon else "limite du jour atteinte, la clé est bonne" if limite else "refusée par OMDb"),
                      "la clé doit être activée par le lien reçu par e-mail")
            except (requests.RequestException, ValueError):
                ligne(False, "OMDB_KEY : OMDb ne répond pas", "réessayez plus tard")
        if not SITE_PASSWORD:
            ligne(None, "SITE_PASSWORD est vide : nécessaire seulement au moment de chiffrer la page")
        else:
            ligne(len(SITE_PASSWORD) >= 12, "SITE_PASSWORD : " + ("rempli" if len(SITE_PASSWORD) >= 12 else "trop court"),
                  "au moins 4 mots ou 16 caractères : le fichier chiffré est public")
        ligne(True if GIST_ID else None, "GIST_ID : " + ("rempli" if GIST_ID else "vide, la synchronisation n'est pas encore en place"))

    print("Source des films")
    if not os.path.exists(os.path.join(BASE, "config.json")):
        ligne(False, "config.json", "copiez config.exemple.json sous ce nom et remplissez-le")
    else:
        try:
            config = lire_config()
            avec_liste, avec_disques = sources(config)
            ligne(None, "source : " + ("la liste et les disques" if avec_liste and avec_disques else "la liste" if avec_liste else "les disques"))
            if avec_liste:
                chemin = config["liste"].get("fichier") or ""
                chemin = chemin if os.path.isabs(chemin) else os.path.join(BASE, chemin)
                ligne(os.path.isfile(chemin), f"fichier de la liste : {chemin}", "corrigez « liste » > « fichier » dans config.json")
                ligne(None, "lecture par " + ("ma_liste.py (sur mesure)" if lecteur is not lire_liste else "lire_liste.py (tableau simple)"))
                if os.path.isfile(chemin):
                    films = [f for f in lecteur.lire_films(config) if f.get("titre")]
                    ligne(bool(films), f"{len(films)} lignes de films lues dans la liste", "python lire_liste.py pour voir le détail")
            if avec_disques:
                import lire_disques
                invs = lire_disques.inventaires()
                ligne(bool(invs), f"{len(invs)} disques analysés" + (" : " + ", ".join(i["nom"] for i in invs) if invs else ""),
                      "branchez un disque et lancez  python lire_disques.py E:\\")
                ligne(True if lire_disques.ffprobe() else None,
                      "ffprobe (FFmpeg) " + ("installé" if lire_disques.ffprobe() else "absent : résolution, durée et langues ne sont pas lues dans les fichiers"))
            dossier_site = config["dossier_site"] if os.path.isabs(config["dossier_site"]) else os.path.join(BASE, config["dossier_site"])
            print("Site")
            ligne(True if os.path.isdir(os.path.join(dossier_site, ".git")) else None,
                  "dossier du site " + ("relié à GitHub" if os.path.isdir(os.path.join(dossier_site, ".git")) else "pas encore relié à GitHub"))
            index = os.path.join(dossier_site, "index.html")
            if os.path.exists(index):
                ligne(est_chiffree(index), "page du site " + ("chiffrée" if est_chiffree(index) else "NON CHIFFRÉE : ne la publiez pas"))
        except SystemExit as e:
            ligne(False, str(e))
        except Exception as e:
            ligne(False, f"lecture impossible : {type(e).__name__} : {e}")

    print("\nTout est prêt." if not manques else f"\n{len(manques)} point(s) à régler, marqués [!!]. Les lignes [--] sont facultatives ou viennent plus tard.")


# ══════════════════════════════════════════════════════════════
# DÉROULEMENT
# ══════════════════════════════════════════════════════════════

def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    p = argparse.ArgumentParser(description="Construit le catalogue de films.")
    p.add_argument("--local", action="store_true", help="s'arrêter à la page en clair (aperçu sur ce PC), sans chiffrer")
    p.add_argument("--publier", action="store_true", help="envoyer le site sur GitHub après la construction")
    p.add_argument("--limite", type=int, default=0, help="essai : ne traiter que N films pris dans toute la liste")
    p.add_argument("--sans-reseau", action="store_true", help="n'interroger aucun service")
    p.add_argument("--tout-rechercher", action="store_true", help="oublier les recherches déjà faites")
    p.add_argument("--sans-analyse", action="store_true", help="ne pas réanalyser les disques branchés : s'en tenir à ce qui est en mémoire")
    p.add_argument("--verifier", action="store_true", help="contrôler l'installation sans rien construire")
    args = p.parse_args()
    if args.verifier:
        verifier()
        return

    config = lire_config()
    dossier_site = config["dossier_site"] if os.path.isabs(config["dossier_site"]) else os.path.join(BASE, config["dossier_site"])
    os.makedirs(TRAVAIL, exist_ok=True)
    os.makedirs(dossier_site, exist_ok=True)
    en_ligne = not args.sans_reseau
    if en_ligne and not TMDB_KEY:
        raise SystemExit("Pas de clé TMDb : remplissez TMDB_KEY dans le fichier .env.")
    if args.publier and args.local:
        raise SystemExit("--local et --publier ne vont pas ensemble.")
    if args.publier and args.limite:
        raise SystemExit("--limite sert aux essais : on ne publie pas un catalogue partiel.")

    print("1. Lecture des films")
    films = lire_source(config, analyser=not args.sans_analyse)
    films = [f for f in films if f.get("titre")]
    if args.limite and len(films) > args.limite:
        pas = len(films) / args.limite
        films = [films[int(i * pas)] for i in range(args.limite)]
    print(f"  {len(films)} lignes de films")
    if not films:
        raise SystemExit("Aucun film lu : vérifiez config.json, puis la liste (python lire_liste.py) ou les disques (python lire_disques.py --etat).")

    corrections = {k: v for k, v in lire_json(CORRECTIONS, {}).items() if not k.startswith("_")}
    cache = Cache(CACHE)
    if args.tout_rechercher:
        cache.donnees = {k: v for k, v in cache.donnees.items() if k.startswith("omdb:")}

    print("2. Recherche des films sur TMDb")
    distincts = {}
    for f in films:
        distincts.setdefault(cle_film(f), f)
    liens = {}
    debut = time.time()
    try:
        with ThreadPoolExecutor(max_workers=4 if en_ligne else 1) as ex:
            futurs = {ex.submit(associer, f, corrections, cache, en_ligne): cle for cle, f in distincts.items()}
            for n, fut in enumerate(as_completed(futurs), 1):
                liens[futurs[fut]] = fut.result()
                if n % 200 == 0:
                    cache.enregistrer()
                    print(f"    {n}/{len(distincts)}")
    finally:
        cache.enregistrer()

    print("3. Fiches des films")
    refs = sorted({l["ref"] for l in liens.values() if l["ref"]})
    fiches = {}
    try:
        with ThreadPoolExecutor(max_workers=4 if en_ligne else 1) as ex:
            futurs = {ex.submit(details if en_ligne else (lambda r, c: c.get("fiche", r)), ref, cache): ref for ref in refs}
            for n, fut in enumerate(as_completed(futurs), 1):
                fiche = fut.result()
                if fiche:
                    fiches[futurs[fut]] = fiche
                if n % 400 == 0:
                    cache.enregistrer()
    finally:
        cache.enregistrer()
    inconnues = [ref for ref, fi in fiches.items() if fi.get("inconnu")]
    for cle, lien in liens.items():
        if lien["ref"] in inconnues:
            lien.update(statut="introuvable", raison=f"TMDb ne connaît pas le numéro {lien['ref']}")
    if en_ligne:
        print(f"  {len(fiches) - len(inconnues)} fiches ({time.time() - debut:.0f} s)")

    print("4. Notes")
    if en_ligne and OMDB_KEY:
        etat = {"stop": False, "lus": 0, "message": ""}
        a_noter = [fi["imdb"] for fi in fiches.values() if fi.get("imdb") and cache.get("omdb", fi["imdb"]) is None]
        for n, imdb_id in enumerate(a_noter, 1):
            note_omdb(imdb_id, cache, etat)
            if etat["stop"]:
                break
            if n % 200 == 0:
                cache.enregistrer()
                print(f"    IMDb : {n}/{len(a_noter)}")
        cache.enregistrer()
        reste = sum(1 for fi in fiches.values() if fi.get("imdb") and cache.get("omdb", fi["imdb"]) is None)
        print(f"  IMDb : {etat['lus']} notes lues" + (f" ; {etat['message']}, il reste {reste} films : relancez demain" if etat["stop"] else ""))
    elif en_ligne:
        print("  Pas de clé OMDb dans .env : pas de note IMDb (la note TMDb la remplace).")

    print("5. Catalogue et page")
    catalogue = construire_catalogue(films, liens, fiches, cache, config, essai=bool(args.limite))
    fabriquer_page(catalogue, config)
    douteux = ecrire_a_verifier(films, liens, fiches)
    n_introuvables = sum(1 for l in douteux if l[4] == "introuvable")
    print(f"  {len(catalogue)} fiches pour {len(films)} lignes")
    print(f"  avec affiche : {sum(1 for e in catalogue if e['poster'])}, note IMDb : {sum(1 for e in catalogue if e['imdb_rating'])}, "
          f"note TMDb : {sum(1 for e in catalogue if e['tmdb_rating'])}, bande-annonce : {sum(1 for e in catalogue if e['trailer_yt'])}")
    if douteux:
        print(f"  À VÉRIFIER : {len(douteux)} films ({n_introuvables} introuvables, {len(douteux) - n_introuvables} incertains) → {A_VERIFIER}")
    print(f"  Page en clair pour l'aperçu : {PAGE_CLAIRE}")

    if args.local:
        print("\nTerminé (aperçu local, rien n'est chiffré ni publié).")
        return
    if args.limite:
        print("\nTerminé (essai sur une partie de la liste : pas de chiffrement).")
        return

    print("6. Chiffrement")
    ecrire_manifeste(dossier_site, config)
    chiffrer(dossier_site, config)
    if args.publier:
        print("7. Publication")
        publier(dossier_site, f"Mise à jour du catalogue ({len(catalogue)} films)")
    print("\nTerminé.")


if __name__ == "__main__":
    main()
