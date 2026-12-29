#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Lecture des films directement sur les disques durs, à la place ou en plus d'une liste Excel.

    python lire_disques.py E:\\ "F:\\Films"    analyse ces disques ou ces dossiers et s'en souvient
    python lire_disques.py                     analyse les dossiers de config.json (« disques » > « dossiers ») qui sont branchés
    python lire_disques.py --etat              ce qui est en mémoire : disques, films, noms de fichiers non compris
    python lire_disques.py --oublier NOM       oublie un disque (vendu, vidé)
    --rapide                                   les noms seulement, sans lire résolution, durée et langues dans les fichiers

LECTURE SEULE : rien n'est jamais modifié, déplacé ni supprimé sur les disques.

Chaque disque analysé est mémorisé dans travail/disques/ et reconnu par son numéro de série (sa lettre peut changer).
Le catalogue contient tous les disques déjà analysés, branchés ou non : on branche un disque, on l'analyse, on le range.
Relancer l'analyse d'un disque est rapide : un fichier déjà lu (même taille, même date) n'est pas relu.

Résolution, durée, langues audio et sous-titres sont lus dans les fichiers par ffprobe (FFmpeg) s'il est installé.
Sans lui, seuls les noms sont lus.

Noms de fichiers compris :
    GENRE (1985) Titre 4K (P.Weir H.Ford K.McGillis).mkv     genre en capitales, année, titre, réalisateur puis acteurs
    GENRE (1985) Titre + Bonus 01.mkv                        supplément : laissé de côté
    Titre (1985).mkv    Titre (1985) {edition-Director's Cut}.mkv    dossier « Titre (1985) »
    Titre.1985.1080p.BluRay.x264.mkv
    Série S01E03.mkv                                         les épisodes d'une saison font une seule ligne
    [SERIE] dans le nom : série ; [perso] : film de famille, sans fiche TMDb ; [autre mention] : version du film
Si les noms suivent une autre règle, n'éditez pas ce fichier : écrivez analyser_nom(fichier, dossier) dans ma_liste.py,
elle sera utilisée à la place (même format de sortie que la fonction d'ici).

Réglages, dans config.json :
    "source": "liste" | "disques" | "liste+disques"
    "disques": {
        "dossiers": ["E:\\\\", "F:\\\\Films"],        ce que « python lire_disques.py » analyse quand on ne lui dit rien
        "noms": {"BACKUP_RED": "Rouge"},              nom affiché pour un disque (à gauche : son nom Windows ou son n° de série)
        "ignorer": ["perso", "personnel", "privé"],   les dossiers dont le nom contient un de ces mots ne sont jamais ouverts
        "genres": ["POLAR"]                           genres en capitales à reconnaître en plus de la liste ci-dessous
    }
"""

import argparse
import ctypes
import glob
import json
import os
import re
import shutil
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime

from lire_liste import plier

BASE = os.path.dirname(os.path.abspath(__file__))
MEMOIRE = os.path.join(BASE, "travail", "disques")

VIDEO = {".mkv", ".mp4", ".m2ts", ".ts", ".avi", ".m4v", ".mov", ".wmv", ".iso", ".mpg", ".mpeg", ".divx"}
MIN_OCTETS = 20 * 1024 * 1024                    # en dessous : échantillons, menus vides
SYSTEME = {"$recycle.bin", "system volume information", "@recycle", ".@__thumb", "windows", "program files",
           "program files (x86)", "programdata", "recovery", "appdata", "node_modules"}
IGNORER_DEFAUT = ["perso", "personnel", "privé", "prive"]
GENRES_DEFAUT = ["DRAME", "COMEDIE", "THRILLER", "ACTION", "HISTO", "DRAME HISTO", "WAR", "GUERRE", "WESTERN", "SCI-FI",
                 "FANTAST", "FAN FICTION", "HORROR", "EPOUV", "SUSPENS", "THRILLER SERIE", "ANIM", "ANIM JAP", "CARTOON",
                 "DOCU", "MUSIC", "CONCERT", "SPECTACLE", "POLICIER", "AVENTURE", "ROMANCE", "COMEDIE DRAMATIQUE"]
SUFFIXE_PLEX = re.compile(r"-(trailer|interview|behindthescenes|featurette|deleted|short|other|scene)$", re.I)
DOSSIERS_BONUS = {"extras", "featurettes", "behind the scenes", "interviews", "trailers", "deleted scenes", "shorts",
                  "other", "bonus", "supplements", "suppléments"}
LANGUES = {"fra": "fr", "fre": "fr", "eng": "en", "ita": "it", "spa": "es", "deu": "de", "ger": "de", "por": "pt",
           "nld": "nl", "dut": "nl", "jpn": "ja", "swe": "sv", "dan": "da", "rus": "ru", "zho": "zh", "chi": "zh",
           "kor": "ko", "pol": "pl", "ces": "cs", "cze": "cs", "hun": "hu", "nor": "no", "fin": "fi", "ell": "el",
           "gre": "el", "ara": "ar", "heb": "he", "tur": "tr", "vie": "vi", "hin": "hi", "fas": "fa", "per": "fa"}


# ══════════════════════════════════════════════════════════════
# LIRE UN NOM DE FICHIER
# ══════════════════════════════════════════════════════════════

def analyser_nom(fichier, dossier="", genres=GENRES_DEFAUT):
    """Ce qu'un nom de fichier dit du film. Retourne un dictionnaire :
    nature (« film » ou « bonus »), titre, annee, genre, realisateur, resolution (4K, HD, SD ou None),
    version, serie (bool), saison (numéro ou None), sans_fiche (bool)."""
    base, ext = os.path.splitext(fichier)
    if ext.lower() not in VIDEO:
        base = fichier
    r = dict(nature="film", titre="", annee=None, genre=None, realisateur=None, resolution=None, version=None,
             serie=False, saison=None, sans_fiche=False)
    s = re.sub(r"\s+", " ", base).strip()

    def marques(x):
        """Retire du texte, en les notant : [mention], {édition}, 4K, 1080p, DVD…"""
        for crochet, accolade in re.findall(r"\[([^\]]+)\]|\{([^}]+)\}", x):
            mot = (crochet or re.sub(r"^edition-", "", accolade)).strip()
            plie = plier(mot)
            if plie in ("serie", "series", "tv"):
                r["serie"] = True
            elif plie in ("perso", "personnel", "famille"):
                r["sans_fiche"] = True
            elif plie in ("4k", "uhd", "2160p"):
                r["resolution"] = "4K"
            elif plie in ("hd", "1080p", "720p", "bluray", "blu ray"):
                r["resolution"] = r["resolution"] or "HD"
            elif plie in ("dvd", "sd"):
                r["resolution"] = r["resolution"] or "SD"
            elif mot and not r["version"] and not re.fullmatch(r"(tmdb|imdb|tvdb)[ -]?\w+", plie):
                r["version"] = mot
        x = re.sub(r"\[[^\]]*\]|\{[^}]*\}", " ", x)
        if re.search(r"(?<!\w)(4K|2160p|UHD)(?!\w)", x, re.I):
            r["resolution"] = "4K"
        elif re.search(r"(?<!\w)(1080[pi]|720p)(?!\w)", x, re.I):
            r["resolution"] = r["resolution"] or "HD"
        elif re.search(r"(?<!\w)(480p|576p|dvdrip)(?!\w)", x, re.I):
            r["resolution"] = r["resolution"] or "SD"
        x = re.sub(r"(?<!\w)(4K|2160p|1080[pi]|720p|480p|576p|UHD)(?!\w)", " ", x, flags=re.I)
        m = re.search(r"(?:^|\s)((?:DVD|SD|STFRA)(?:\s(?:DVD|SD|STFRA))*)\s*$", x)
        if m:
            if re.search(r"\b(DVD|SD)\b", m[1]):
                r["resolution"] = r["resolution"] or "SD"
            x = x[:m.start()]
        return re.sub(r"\s+", " ", x).strip(" .-")

    def episode(x):
        """« Série S01E03 - Titre » → la série, saison 1. Retourne le texte avant le numéro d'épisode."""
        m = re.search(r"(?i)(?:^|[ ._-]+)S(\d{1,2})[ ._-]?E(\d{1,3})(?!\d).*$", x)
        if not m:
            return x
        r["serie"], r["saison"] = True, int(m[1])
        return x[:m.start()]

    # 1. « GENRE (1985) Titre 4K (P.Weir H.Ford K.McGillis) »
    m = re.match(r"([A-ZÀ-Þ][A-ZÀ-Þ .&'-]*?) \((\d{4})\) (.+)$", s)
    if m and (m[1] in genres or " + " in m[3] or re.search(r"\(\w{1,3}\.\w[^()]*\)", m[3])):
        t, plus, _ = m[3].partition(" + ")
        if plus:
            r["nature"] = "bonus"
        q = re.search(r"\s*\(([^()]*\w\.\w[^()]*)\)", t)
        if q:
            r["realisateur"] = (q[1].split() or [None])[0]
            t = t[:q.start()] + " " + t[q.end():]
        t = marques(episode(t))
        if t:
            r.update(genre=m[1], annee=int(m[2]), titre=t)
            if not r["resolution"]:
                r["resolution"] = "HD"            # dans cette façon de nommer, une copie sans marque est en HD

    # 2. « Titre (1985) », « Titre.1985.1080p.BluRay », ou le nom du dossier
    if not r["titre"]:
        r.update(genre=None, realisateur=None, resolution=None, version=None)
        if SUFFIXE_PLEX.search(s) or dossier.lower() in DOSSIERS_BONUS \
                or re.search(r"\b(bonus|sample|trailer|bande[- ]annonce|making[- ]of)\b", s, re.I):
            r["nature"] = "bonus"
        n = episode(SUFFIXE_PLEX.sub("", s))
        if re.match(r"(?i)4K ", n):
            r["resolution"], n = "4K", n[3:]
        for x, du_dossier in ((n, False), (dossier, True)):
            a = re.match(r"(.+?) ?\((\d{4})\)(.*)$", x)
            if a and du_dossier:                       # dossier « GENRE (1985) Titre »
                g = re.match(r"([A-ZÀ-Þ][A-ZÀ-Þ .&'-]*?) \((\d{4})\) (.+)$", x)
                if g and g[1] in genres:
                    r.update(genre=g[1], annee=int(g[2]), titre=marques(g[3]))
                    break
            if a:
                t = a[1].rsplit(" - ", 1)[-1] if r["nature"] == "bonus" and not du_dossier else a[1]
                marques(a[3])
                r.update(annee=int(a[2]), titre=marques(t))
                break
            a = None if du_dossier else re.match(r"(.+)[ ._\[(]((?:19|20)\d\d)(?=[ ._\])]|$)", x)
            if a and re.search(r"[ ._](\d{3,4}p|bluray|blu-ray|bdrip|brrip|web|remux|x26[45]|h26[45]|hevc|dvdrip)", x, re.I):
                marques(x[a.end():].replace(".", " "))
                r.update(annee=int(a[2]), titre=re.sub(r"[._]+", " ", a[1]).strip(" ([-"))
                break
        else:
            r["titre"] = marques(n if " " in n else re.sub(r"[._]+", " ", n))
    if r["saison"] and not r["version"]:
        r["version"] = f"Saison {r['saison']}"
    return r


try:                                               # une lecture des noms sur mesure remplace celle d'ici
    if os.path.exists(os.path.join(BASE, "ma_liste.py")):
        import ma_liste
        analyser_nom = getattr(ma_liste, "analyser_nom", analyser_nom)
except ImportError:
    pass


# ══════════════════════════════════════════════════════════════
# ANALYSER UN DISQUE
# ══════════════════════════════════════════════════════════════

def langue2(code):
    """fre, fra, fr-FR → FR ; inconnue → chaîne vide."""
    c = (code or "").lower().split("-")[0]
    return "" if c in ("", "und", "mul", "zxx", "mis") else LANGUES.get(c, c).upper()


def ffprobe():
    """Chemin de ffprobe, ou None s'il n'est pas installé."""
    p = shutil.which("ffprobe")
    if p:
        return p
    ici = glob.glob(os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\WinGet\Packages\Gyan.FFmpeg*\*\bin\ffprobe.exe"))
    return ici[0] if ici else None


def volume(chemin):
    """Nom, numéro de série et racine du disque où se trouve un chemin."""
    racine = os.path.splitdrive(chemin)[0] + os.sep
    if racine.startswith("\\\\"):
        return racine.strip("\\").replace("\\", " "), "RESEAU", racine
    if sys.platform != "win32":
        return os.path.basename(os.path.normpath(chemin)) or "Disque", "LOCAL", os.path.abspath(chemin)
    nom, serie = ctypes.create_unicode_buffer(261), ctypes.c_ulong()
    if not ctypes.windll.kernel32.GetVolumeInformationW(racine, nom, 261, ctypes.byref(serie), None, None, None, 0):
        raise SystemExit(f"Disque introuvable ou illisible : {racine}")
    return nom.value or f"Disque {racine[0]}", f"{serie.value:08X}", racine


def pistes(programme, chemin):
    """Résolution, durée, langues et sous-titres d'un fichier (seul l'en-tête est lu)."""
    try:
        res = subprocess.run([programme, "-v", "error", "-show_entries",
                              "format=duration:stream=codec_type,width,height,color_transfer:stream_tags=language"
                              ":stream_disposition=attached_pic", "-of", "json", chemin],
                             capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=180)
        d = json.loads(res.stdout or "{}")
    except Exception as e:
        return {"erreur": str(e)[:100]}
    flux = d.get("streams") or []
    if not flux:
        return {"erreur": (res.stderr.strip() or "fichier illisible")[:100]}
    video = next((s for s in flux if s.get("codec_type") == "video" and not (s.get("disposition") or {}).get("attached_pic")), {})

    def langues(sorte):
        return list(dict.fromkeys(l for l in (langue2((s.get("tags") or {}).get("language")) for s in flux
                                               if s.get("codec_type") == sorte) if l))

    duree = float((d.get("format") or {}).get("duration") or 0)
    return {"largeur": video.get("width") or 0, "hauteur": video.get("height") or 0,
            "duree_min": round(duree / 60, 1) if duree else 0,
            "hdr": video.get("color_transfer") in ("smpte2084", "arib-std-b67"),
            "audio": langues("audio"), "sous_titres": langues("subtitle"), "erreur": ""}


def fichier_memoire(nom, serie):
    return os.path.join(MEMOIRE, f"{re.sub(r'[^A-Za-z0-9]+', '_', nom).strip('_') or 'Disque'}_{serie}.json")


def inventaires():
    """Tous les disques en mémoire."""
    resultat = []
    for chemin in sorted(glob.glob(os.path.join(MEMOIRE, "*.json"))):
        with open(chemin, "r", encoding="utf-8") as f:
            inv = json.load(f)
        inv["_fichier"] = chemin
        resultat.append(inv)
    return resultat


def analyser_disque(cible, reglages, rapide=False):
    """Parcourt un disque ou un dossier et met à jour sa mémoire. Ne modifie rien sur le disque."""
    cible = os.path.abspath(cible + os.sep if re.fullmatch(r"[A-Za-z]:", cible) else cible)
    if not os.path.isdir(cible):
        raise SystemExit(f"Dossier introuvable : {cible}")
    nom, serie, racine = volume(cible)
    mots = [m.lower() for m in (reglages.get("ignorer") if reglages.get("ignorer") is not None else IGNORER_DEFAUT) if m.strip()]

    def ignore(d):
        n = d.lower()
        return n in SYSTEME or n.startswith(".") or n.startswith("$") \
            or any(re.search(rf"(?<!\w){re.escape(m)}(?!\w)", n) for m in mots)

    chemin_memoire = fichier_memoire(nom, serie)
    ancien = {}
    if os.path.exists(chemin_memoire):
        with open(chemin_memoire, "r", encoding="utf-8") as f:
            ancien = {e["dossier"] + "\\" + e["fichier"]: e for e in json.load(f).get("fichiers", [])}

    entrees, sautes, illisibles = [], [], []
    for dp, dn, fn in os.walk(cible, onerror=lambda e: illisibles.append(e.filename)):
        for d in list(dn):
            if os.path.normcase(os.path.join(dp, d)) == os.path.normcase(BASE):      # le kit lui-même
                dn.remove(d)
            elif ignore(d):
                dn.remove(d)
                if d.lower() not in SYSTEME and not d.startswith((".", "$")):
                    sautes.append(os.path.join(dp, d))
        if os.path.basename(dp).upper() in ("BDMV", "VIDEO_TS"):       # copie complète d'un disque : une seule entrée
            total = sum(os.path.getsize(os.path.join(x, f)) for x, _, fs in os.walk(dp) for f in fs)
            film = os.path.dirname(dp)
            entrees.append({"dossier": os.path.relpath(os.path.dirname(film), racine), "fichier": os.path.basename(film),
                            "octets": total, "modifie": f"{datetime.fromtimestamp(os.path.getmtime(dp)):%Y-%m-%d %H:%M}",
                            "complet": os.path.basename(dp).upper()})
            dn[:] = []
            continue
        srt = [f for f in fn if f.lower().endswith(".srt")]
        for f in fn:
            base, ext = os.path.splitext(f)
            if ext.lower() not in VIDEO:
                continue
            p = os.path.join(dp, f)
            try:
                st = os.stat(p)
            except OSError:
                illisibles.append(p)
                continue
            if st.st_size < MIN_OCTETS:
                continue
            a_cote = [langue2(x[len(base):-4].strip(". ").split(".")[-1]) for x in srt if x.lower().startswith(base.lower())]
            entrees.append({"dossier": os.path.relpath(dp, racine), "fichier": f, "octets": st.st_size,
                            "modifie": f"{datetime.fromtimestamp(st.st_mtime):%Y-%m-%d %H:%M}",
                            "srt_a_cote": [l for l in dict.fromkeys(a_cote) if l]})

    programme = None if rapide else ffprobe()
    a_lire = []
    for e in entrees:
        vieux = ancien.get(e["dossier"] + "\\" + e["fichier"])
        if vieux and vieux.get("octets") == e["octets"] and vieux.get("modifie") == e["modifie"] and vieux.get("largeur"):
            e.update({k: vieux[k] for k in ("largeur", "hauteur", "duree_min", "hdr", "audio", "sous_titres", "erreur") if k in vieux})
        elif programme and not e.get("complet") and not e["fichier"].lower().endswith(".iso"):
            a_lire.append(e)
    print(f"{nom} ({racine}) : {len(entrees)} fichiers vidéo" + (f", {len(a_lire)} à lire…" if a_lire else ""), flush=True)
    if not rapide and not programme:
        print("  ffprobe n'est pas installé : seuls les noms sont lus (résolution, durée et langues resteront vides).")
    with ThreadPoolExecutor(4) as ex:
        for i, (e, lu) in enumerate(zip(a_lire, ex.map(lambda e: pistes(programme, os.path.join(racine, e["dossier"], e["fichier"])), a_lire)), 1):
            e.update(lu)
            if i % 100 == 0:
                print(f"  {i}/{len(a_lire)}", flush=True)

    # Analyse d'un seul dossier : on garde ce qu'on savait du reste du disque
    if os.path.normcase(cible) != os.path.normcase(racine):
        rel = os.path.relpath(cible, racine)
        entrees += [e for e in ancien.values() if e["dossier"] != rel and not e["dossier"].startswith(rel + "\\")]
    os.makedirs(MEMOIRE, exist_ok=True)
    tmp = chemin_memoire + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"nom": nom, "serie": serie, "analyse_le": f"{datetime.now():%Y-%m-%d %H:%M}",
                   "fichiers": sorted(entrees, key=lambda e: (e["dossier"].lower(), e["fichier"].lower()))}, f, ensure_ascii=False, indent=0)
    os.replace(tmp, chemin_memoire)
    for d in sautes:
        print("  dossier jamais ouvert (réglage « ignorer ») :", d)
    for d in illisibles:
        print("  ILLISIBLE :", d)
    return nom


# ══════════════════════════════════════════════════════════════
# DES DISQUES AUX FILMS (format attendu par construire.py)
# ══════════════════════════════════════════════════════════════

def resolution_lue(e):
    l, h = e.get("largeur") or 0, e.get("hauteur") or 0
    if not l:
        return None
    return "4K" if l >= 3000 else "HD" if l >= 1200 or h >= 700 else "SD"


def lire_films(config, details=None):
    """Les films de tous les disques en mémoire, au format décrit en tête de lire_liste.py.
    Un même fichier présent sur plusieurs disques fait une seule ligne, avec tous ses emplacements."""
    reglages = config.get("disques") or {}
    noms = reglages.get("noms") or {}
    genres = GENRES_DEFAUT + [g.upper() for g in reglages.get("genres") or []]
    groupes, bonus, sans_annee = {}, 0, []
    for inv in inventaires():
        affiche = noms.get(inv["nom"]) or noms.get(inv["serie"]) or inv["nom"]
        for e in inv.get("fichiers", []):
            info = analyser_nom(e["fichier"], os.path.basename(e["dossier"]), genres)
            if info["nature"] != "film" or not info["titre"]:
                bonus += 1
                continue
            if not info["annee"] and not info["serie"] and not info["sans_fiche"]:
                sans_annee.append(os.path.join(affiche, e["dossier"], e["fichier"]))
            reso = resolution_lue(e) or info["resolution"]
            cle = (plier(info["titre"]), info["annee"], reso, plier(info["version"] or ""))
            g = groupes.setdefault(cle, {"info": info, "resolution": reso, "par_disque": {}, "dates": [], "durees": {},
                                         "audio": [], "sous_titres": [], "hdr": False})
            # Un film en plusieurs fichiers (« pt1 », « pt2 ») : tailles et durées s'additionnent, disque par disque
            g["par_disque"][affiche] = g["par_disque"].get(affiche, 0) + e["octets"]
            g["durees"][affiche] = g["durees"].get(affiche, 0) + (e.get("duree_min") or 0)
            g["dates"].append(e["modifie"][:10])
            g["hdr"] = g["hdr"] or bool(e.get("hdr"))
            for champ, sources in (("audio", [e.get("audio")]), ("sous_titres", [e.get("sous_titres"), e.get("srt_a_cote")])):
                for source in sources:
                    for l in source or []:
                        if l not in g[champ]:
                            g[champ].append(l)
    films = []
    for g in groupes.values():
        info = g["info"]
        films.append({
            "titre": info["titre"],
            "annee": info["annee"],
            "realisateur": info["realisateur"],
            "genre": info["genre"],
            "duree": None if info["serie"] or not max(g["durees"].values()) else round(max(g["durees"].values())),
            "resolution": g["resolution"],
            "emplacements": sorted(g["par_disque"]),
            "version": info["version"],
            "date_ajout": min(g["dates"]) if g["dates"] else None,
            "taille_go": round(max(g["par_disque"].values()) / 1e9, 2),
            "note": "HDR" if g["hdr"] else None,
            "audio": g["audio"],
            "sous_titres": g["sous_titres"],
            "serie": info["serie"],
            "sans_fiche": info["sans_fiche"],
        })
    films.sort(key=lambda f: (plier(f["titre"]), f["annee"] or 0))
    if details is not None:
        details.update(bonus=bonus, sans_annee=sans_annee)
    return films


# ══════════════════════════════════════════════════════════════
# COMMANDES
# ══════════════════════════════════════════════════════════════

def etat(config):
    invs = inventaires()
    if not invs:
        print("Aucun disque en mémoire. Analysez-en un :  python lire_disques.py E:\\")
        return
    noms = (config.get("disques") or {}).get("noms") or {}
    print("Disques en mémoire")
    for inv in invs:
        affiche = noms.get(inv["nom"]) or noms.get(inv["serie"]) or inv["nom"]
        total = sum(e["octets"] for e in inv["fichiers"]) / 1e12
        lus = sum(1 for e in inv["fichiers"] if e.get("largeur"))
        print(f"  {affiche:24} {len(inv['fichiers']):5} fichiers vidéo, {total:5.2f} To, {lus} lus en détail"
              f"   (nom Windows « {inv['nom']} », n° {inv['serie']}, analysé le {inv['analyse_le']})")
    details = {}
    films = lire_films(config, details)
    print(f"\n{len(films)} films ou saisons, {details['bonus']} suppléments laissés de côté.")
    compte = {}
    for f in films:
        compte[f["resolution"] or "(inconnue)"] = compte.get(f["resolution"] or "(inconnue)", 0) + 1
    print("Résolutions : " + ", ".join(f"{k} ({n})" for k, n in sorted(compte.items(), key=lambda kv: -kv[1])))
    for champ in ("annee", "genre", "realisateur", "duree", "audio", "sous_titres"):
        n = sum(1 for f in films if f.get(champ))
        print(f"  {champ:12} {n:5}  ({100 * n // max(len(films), 1)} %)")
    if details["sans_annee"]:
        print(f"\n{len(details['sans_annee'])} noms sans année (la recherche du film sera moins sûre), par exemple :")
        for p in details["sans_annee"][:12]:
            print("  ", p)
    print("\nQuelques films :")
    pas = max(1, len(films) // 8)
    for f in films[::pas][:8]:
        print("  " + json.dumps({k: v for k, v in f.items() if v}, ensure_ascii=False))


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    p = argparse.ArgumentParser(description="Analyse des disques durs (lecture seule).")
    p.add_argument("chemins", nargs="*", help="disques ou dossiers à analyser")
    p.add_argument("--etat", action="store_true", help="montrer ce qui est en mémoire")
    p.add_argument("--oublier", metavar="NOM", help="oublier un disque (nom Windows ou numéro de série)")
    p.add_argument("--rapide", action="store_true", help="les noms seulement")
    args = p.parse_args()
    chemin_config = os.path.join(BASE, "config.json")
    config = {}
    if os.path.exists(chemin_config):
        with open(chemin_config, "r", encoding="utf-8-sig") as f:
            config = json.load(f)
    reglages = config.get("disques") or {}

    if args.oublier:
        for inv in inventaires():
            if args.oublier.lower() in (inv["nom"].lower(), inv["serie"].lower()):
                os.remove(inv["_fichier"])
                print(f"Disque oublié : {inv['nom']} ({inv['serie']}). Rien n'a été touché sur le disque lui-même.")
                break
        else:
            print("Aucun disque de ce nom en mémoire (voir  python lire_disques.py --etat).")
        return
    if args.etat:
        etat(config)
        return

    chemins = args.chemins
    if not chemins:
        prevus = reglages.get("dossiers") or []
        chemins = [c for c in prevus if os.path.isdir(c)]
        for c in prevus:
            if c not in chemins:
                print(f"Pas branché, laissé tel qu'en mémoire : {c}")
        if not chemins:
            raise SystemExit("Rien à analyser. Donnez un disque ou un dossier :  python lire_disques.py E:\\\n"
                             "ou indiquez-les dans config.json (« disques » > « dossiers »).")
    for c in chemins:
        analyser_disque(c, reglages, args.rapide)
    print()
    etat(config)


if __name__ == "__main__":
    main()
