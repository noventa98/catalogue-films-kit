#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Lecture de la liste de films (Excel ou CSV).

Ce fichier lit une liste simple, réglée dans config.json. Si la liste demande une lecture sur mesure,
ne modifiez pas ce fichier : créez à côté un fichier ma_liste.py qui définit lire_films(config).
construire.py l'utilise alors à la place, et une mise à jour du kit ne l'écrase pas. ma_liste.py peut
reprendre les outils d'ici :   from lire_liste import lire_feuille, texte, entier, decimal, date_iso, resolution

construire.py appelle lire_films(config) et attend une liste de dictionnaires, un par ligne
de la liste (une ligne = une copie d'un film). Deux copies du même film (par exemple une 4K
et une HD) sont regroupées ensuite sur une seule fiche.

Champs d'un dictionnaire (seul « titre » est obligatoire, les autres peuvent manquer ou valoir None) :

    titre            str        le titre tel qu'il doit s'afficher
    titre_original   str        titre original, s'il est dans une autre colonne
    autres_titres    list[str]  autres titres connus (titre français, titre alternatif) : aident la recherche
    annee            int        année de sortie
    realisateur      str        « Brian De Palma », « De Palma » ou « B.DePalma » : sert à vérifier le bon film
    pays             str        pays du film (« France », « Etats-Unis ») : départage deux films de même titre et de même année
    genre            str        le genre tel que classé dans la liste
    duree            int        durée en minutes
    resolution       str        « 4K », « HD » ou « SD »
    emplacements     list[str]  les disques (ou étagères, boîtes…) où se trouve cette copie
    version          str        « Director's Cut », « Version longue »…
    date_ajout       str        « AAAA-MM-JJ »
    taille_go        float      taille du fichier en Go
    note             str        remarque libre, affichée sur la fiche
    audio            list[str]  langues audio, codes courts : « FR », « EN », « IT »…
    sous_titres      list[str]  langues des sous-titres, mêmes codes
    serie            bool       True si c'est une série ou un épisode : la recherche se fait parmi les séries
    sans_fiche       bool       True pour ce qui n'existe pas sur TMDb (film de famille, montage personnel) : pas de recherche
    tmdb             str        numéro TMDb s'il est déjà connu (« 603 », ou « tv:1396 » pour une série)
    imdb             str        numéro IMDb s'il est déjà connu (« tt0133093 »)

La version livrée ici lit une liste simple : une ligne d'en-têtes, une ligne par film, les colonnes
indiquées dans config.json. Si la liste est plus compliquée (plusieurs blocs dans la même feuille,
lignes de bonus, liste de souhaits mêlée aux films possédés, réalisateur et acteurs dans la même
cellule…), écrivez votre propre lire_films() dans ma_liste.py : seul le format de sortie compte.

Pour contrôler le résultat :   python lire_liste.py
"""

import csv
import io
import json
import os
import random
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta

BASE = os.path.dirname(os.path.abspath(__file__))


# ══════════════════════════════════════════════════════════════
# OUTILS (réutilisables dans une version adaptée)
# ══════════════════════════════════════════════════════════════

def plier(s):
    """Minuscules, sans accents ni ponctuation : sert à comparer des textes."""
    s = unicodedata.normalize("NFKD", str(s or ""))
    s = "".join(c for c in s if not unicodedata.combining(c)).lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def texte(v):
    """Valeur d'une cellule sous forme de texte, None si elle est vide. 1917.0 devient « 1917 »."""
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).replace("\r", " ").replace("\n", " ").strip()
    s = re.sub(r"\s+", " ", s)
    return None if s in ("", "-", "–", "NA", "N/A", "None", "?") else s


def entier(v):
    """Valeur d'une cellule sous forme de nombre entier, None si ce n'en est pas un."""
    try:
        return int(float(str(v).replace(",", ".").strip()))
    except (TypeError, ValueError):
        return None


def decimal(v):
    try:
        return round(float(str(v).replace(",", ".").replace("\u00a0", "").strip()), 2)
    except (TypeError, ValueError):
        return None


def date_iso(v):
    """Date d'une cellule sous la forme « AAAA-MM-JJ ». Accepte une date Excel, un nombre de jours Excel
    (les .xlsb donnent les dates ainsi) ou un texte « JJ/MM/AAAA »."""
    if v is None or v == "":
        return None
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)):
        if 20000 < v < 80000:  # jours écoulés depuis le 30/12/1899 : entre 1954 et 2119
            return (datetime(1899, 12, 30) + timedelta(days=float(v))).strftime("%Y-%m-%d")
        return None
    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            return datetime.strptime(s[:10], fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


def resolution(v):
    """Ramène « UHD 2160p », « Blu-ray », « DD HD », « DVD »… à « 4K », « HD » ou « SD »."""
    s = (texte(v) or "").upper()
    if not s:
        return None
    if re.search(r"4K|UHD|2160", s):
        return "4K"
    if re.search(r"SD|DVD|576|480", s):
        return "SD"
    if re.search(r"HD|1080|720|BLU|\bBD\b", s):
        return "HD"
    return None


def liste_valeurs(v, separateurs=r"[,;/]"):
    """« FR, EN » devient ["FR", "EN"]."""
    s = texte(v)
    return [p.strip() for p in re.split(separateurs, s) if p.strip()] if s else []


def lire_feuille(chemin, feuille=""):
    """Toutes les lignes d'une feuille, chacune sous forme de liste de valeurs.
    Formats : .xlsx, .xlsm, .xlsb, .csv (ou .txt, séparé par des points-virgules, des tabulations ou des virgules).
    La liste n'est jamais modifiée."""
    if not os.path.exists(chemin):
        raise SystemExit(f"Liste introuvable : {chemin}\nVérifiez « liste » > « fichier » dans config.json.")
    ext = os.path.splitext(chemin)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(chemin, read_only=True, data_only=True)
        try:
            ws = wb[feuille] if feuille else wb.worksheets[0]
            return [list(r) for r in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    if ext == ".xlsb":
        from pyxlsb import open_workbook
        with open_workbook(chemin) as wb:
            with wb.get_sheet(feuille or wb.sheets[0]) as sh:
                return [[c.v for c in r] for r in sh.rows()]
    if ext in (".csv", ".txt", ".tsv"):
        contenu = lire_texte(chemin)
        debut = contenu[:8192]
        sep = max(";\t,", key=debut.count)      # le séparateur le plus fréquent au début du fichier
        return [list(r) for r in csv.reader(io.StringIO(contenu, newline=""), delimiter=sep)]
    raise SystemExit(f"Format de liste non pris en charge : {ext}. Enregistrez la liste en .xlsx ou en .csv.")


def lire_texte(chemin):
    """Le contenu d'un fichier texte, quel que soit son codage : UTF-8, UTF-16 (exports « Unicode » de Windows
    et de logiciels de catalogue comme EMDB) ou, à défaut, le codage Windows d'Europe de l'Ouest."""
    with open(chemin, "rb") as f:
        brut = f.read()
    if brut[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return brut.decode("utf-16")
    if brut[:3] == b"\xef\xbb\xbf":
        return brut.decode("utf-8-sig")
    if brut[:400].count(b"\x00") > 40:          # UTF-16 sans marque de début
        return brut.decode("utf-16-le", errors="replace")
    try:
        return brut.decode("utf-8")
    except UnicodeDecodeError:
        return brut.decode("cp1252", errors="replace")


def indice_colonne(repere, entetes):
    """Numéro (à partir de 0) de la colonne désignée par une lettre (« A », « AB ») ou par le texte de son en-tête.
    None si le repère est vide. Erreur claire s'il ne correspond à rien."""
    if not repere:
        return None
    r = str(repere).strip()
    if re.fullmatch(r"[A-Z]{1,3}", r):
        n = 0
        for c in r:
            n = n * 26 + ord(c) - 64
        return n - 1
    cible = plier(r)
    for i, e in enumerate(entetes):
        if plier(e) == cible:
            return i
    raise SystemExit(f"Colonne « {repere} » introuvable dans les en-têtes : {[texte(e) for e in entetes if texte(e)]}")


# ══════════════════════════════════════════════════════════════
# LECTURE — À ADAPTER SI LA LISTE N'EST PAS UN SIMPLE TABLEAU
# ══════════════════════════════════════════════════════════════

SAISON = re.compile(r"\s*[-–:(]\s*(?:saison|season)\s*\d+\s*\)?\s*$", re.IGNORECASE)


def lire_films(config):
    """Retourne la liste des copies de films, au format décrit en tête de ce fichier."""
    reglages = config["liste"]
    chemin = reglages["fichier"]
    if not os.path.isabs(chemin):
        chemin = os.path.join(BASE, chemin)
    lignes = lire_feuille(chemin, reglages.get("feuille") or "")
    n_entetes = int(reglages.get("ligne_entetes") or 1)
    if len(lignes) < n_entetes:
        raise SystemExit("La feuille est vide ou « ligne_entetes » est trop grand.")
    entetes = lignes[n_entetes - 1]
    cols = reglages.get("colonnes") or {}
    i = {nom: indice_colonne(cols.get(nom), entetes) for nom in (
        "titre", "titre_original", "annee", "realisateur", "pays", "genre", "duree", "resolution", "version",
        "date_ajout", "taille_go", "note", "audio", "sous_titres", "tmdb", "imdb")}
    i_autres = [indice_colonne(c, entetes) for c in (cols.get("autres_titres") or [])]
    i_empl = [indice_colonne(c, entetes) for c in (cols.get("emplacements") or [])]
    if i["titre"] is None:
        raise SystemExit("config.json : indiquez au moins la colonne du titre (« liste » > « colonnes » > « titre »).")

    def cellule(ligne, k):
        return ligne[k] if k is not None and k < len(ligne) else None

    films = []
    for ligne in lignes[n_entetes:]:
        titre = texte(cellule(ligne, i["titre"]))
        if not titre:
            continue
        emplacements = []
        for k in i_empl:
            for e in liste_valeurs(cellule(ligne, k), r"[,;]"):
                if e not in emplacements:
                    emplacements.append(e)
        autres = [t for t in (texte(cellule(ligne, k)) for k in i_autres) if t]
        # « Planet Earth II - Saison 01 », « Chernobyl (Season 1) » : une série, à chercher sous son nom seul
        saison = SAISON.search(titre)
        if saison and titre[:saison.start()].strip():
            autres.insert(0, titre[:saison.start()].strip())
        films.append({
            "titre": titre,
            "titre_original": texte(cellule(ligne, i["titre_original"])),
            "autres_titres": autres,
            "serie": bool(saison),
            "annee": entier(cellule(ligne, i["annee"])),
            "realisateur": texte(cellule(ligne, i["realisateur"])),
            "pays": texte(cellule(ligne, i["pays"])),
            "genre": texte(cellule(ligne, i["genre"])),
            "duree": entier(cellule(ligne, i["duree"])),
            "resolution": resolution(cellule(ligne, i["resolution"])),
            "emplacements": emplacements,
            "version": texte(cellule(ligne, i["version"])),
            "date_ajout": date_iso(cellule(ligne, i["date_ajout"])),
            "taille_go": decimal(cellule(ligne, i["taille_go"])),
            "note": texte(cellule(ligne, i["note"])),
            "audio": liste_valeurs(cellule(ligne, i["audio"])),
            "sous_titres": liste_valeurs(cellule(ligne, i["sous_titres"])),
            "tmdb": texte(cellule(ligne, i["tmdb"])),
            "imdb": texte(cellule(ligne, i["imdb"])),
        })
    return films


# ══════════════════════════════════════════════════════════════
# CONTRÔLE :  python lire_liste.py
# ══════════════════════════════════════════════════════════════

def _controle():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    chemin_config = os.path.join(BASE, "config.json")
    if not os.path.exists(chemin_config):
        raise SystemExit("config.json manque : copiez config.exemple.json sous ce nom et remplissez-le.")
    with open(chemin_config, "r", encoding="utf-8") as f:
        config = json.load(f)
    lecture = lire_films
    if os.path.exists(os.path.join(BASE, "ma_liste.py")):
        import ma_liste
        lecture = ma_liste.lire_films
        print("Lecture par ma_liste.py")
    films = lecture(config)
    print(f"{len(films)} lignes de films lues.\n")
    if not films:
        return
    print("Champs remplis :")
    for champ in ("titre", "titre_original", "autres_titres", "annee", "realisateur", "pays", "genre", "duree", "resolution",
                  "emplacements", "version", "date_ajout", "taille_go", "audio", "sous_titres", "tmdb", "imdb"):
        n = sum(1 for f in films if f.get(champ))
        if n:
            print(f"  {champ:15} {n:5}  ({100 * n // len(films)} %)")

    def repartition(titre, valeurs):
        compte = {}
        for v in valeurs:
            compte[v] = compte.get(v, 0) + 1
        if compte:
            print(f"\n{titre} : " + ", ".join(f"{k} ({n})" for k, n in sorted(compte.items(), key=lambda kv: -kv[1])[:30]))

    repartition("Résolutions", [f.get("resolution") or "(vide)" for f in films])
    repartition("Emplacements", [e for f in films for e in (f.get("emplacements") or [])])
    repartition("Genres", [f.get("genre") or "(vide)" for f in films])
    annees = [f["annee"] for f in films if f.get("annee")]
    if annees:
        print(f"\nAnnées : de {min(annees)} à {max(annees)}")
        bizarres = [f for f in films if f.get("annee") and not 1880 <= f["annee"] <= date.today().year + 1]
        if bizarres:
            print(f"  {len(bizarres)} années invraisemblables, par exemple : {bizarres[0]['titre']} ({bizarres[0]['annee']})")
    print("\nQuelques lignes (les 3 premières, puis 5 au hasard) :")
    random.seed(1)
    for f in films[:3] + random.sample(films, min(5, len(films))):
        print("  " + json.dumps({k: v for k, v in f.items() if v}, ensure_ascii=False))


if __name__ == "__main__":
    _controle()
