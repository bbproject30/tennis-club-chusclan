"""
Génère le site statique du club de tennis à partir des fichiers
YAML dans content/ et des templates dans templates/.

Usage :
    python build.py

Résultat : le dossier site/ contient le HTML/CSS prêt à héberger.
"""

import shutil
from pathlib import Path

import yaml
from jinja2 import Environment, FileSystemLoader

import json
import re

import csv
import io
import unicodedata
from datetime import datetime, timedelta

from lecteur_resultats import charger_resultats, saison_de

ROOT = Path(__file__).parent
CONTENT_DIR = ROOT / "content"
TEMPLATES_DIR = ROOT / "templates"
STATIC_DIR = ROOT / "static"
OUTPUT_DIR = ROOT / "site"

# Mettez ici le nom de votre dépôt GitHub si vous utilisez GitHub Pages
# en mode "projet" (ex: "https://<user>.github.io/<repo>/").
# Laissez "" si vous utilisez un domaine personnalisé ou Netlify.
BASE_URL = "https://bbproject30.github.io/tennis-club-chusclan/"
SITE_URL = "https://bbproject30.github.io/tennis-club-chusclan"
"""
MOIS_DEBUT_SAISON = 9  # une saison commence en septembre

def saison_de(date_iso):
    annee, mois = int(date_iso[:4]), int(date_iso[5:7])
    debut = annee if mois >= MOIS_DEBUT_SAISON else annee - 1
    return f"{debut}-{debut + 1}"
"""
#BASE_URL = ""

COULEURS_PALETTE = ["#c81d25", "#2f7d4f", "#3498db", "#e67e22", "#8e44ad", "#d4547e", "#16a085", "#b8860b"]

def slugify(texte):
    return re.sub(r'[^a-z0-9]+', '-', texte.lower()).strip('-')


def load_yaml(filename):
    with open(CONTENT_DIR / filename, encoding="utf-8") as f:
        return yaml.safe_load(f)

def _sans_accents(texte):
    texte = unicodedata.normalize("NFD", texte)
    return "".join(c for c in texte if unicodedata.category(c) != "Mn").lower().strip()


def _lire_date(valeur):
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(valeur, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


def _lire_score(valeur):
    if valeur == "":
        return None
    return int(float(valeur.replace(",", ".")))


def load_competitions_csv(filename="competitions.csv"):
    chemin = CONTENT_DIR / filename
    if not chemin.exists():
        raise SystemExit(f"Fichier introuvable : {chemin}\nExportez la Google Sheet en CSV dans content/.")

    brut = chemin.read_bytes()
    try:
        contenu = brut.decode("utf-8-sig")
    except UnicodeDecodeError:
        contenu = brut.decode("cp1252")  # export Excel français

    premiere_ligne = contenu.splitlines()[0] if contenu else ""
    delimiteur = ";" if premiere_ligne.count(";") > premiere_ligne.count(",") else ","

    lecteur = csv.DictReader(io.StringIO(contenu), delimiter=delimiteur)
    lecteur.fieldnames = [_sans_accents(n) for n in (lecteur.fieldnames or [])]

    attendues = {"competition", "date", "adversaire", "score_chusclan", "score_adversaire", "rencontre"}
    manquantes = attendues - set(lecteur.fieldnames)
    if manquantes:
        raise SystemExit(f"Colonnes manquantes dans {filename} : {', '.join(sorted(manquantes))}")

    competitions = []
    for numero, ligne in enumerate(lecteur, start=2):
        ligne = {k: (v or "").strip() for k, v in ligne.items() if k}
        if not any(ligne.values()):
            continue  # ligne vide

        competition = " ".join(ligne["competition"].split())
        adversaire = ligne["adversaire"]
        date = _lire_date(ligne["date"])
        if not competition or not adversaire or date is None:
            print(f"⚠ Ligne {numero} ignorée (competition, adversaire ou date manquant/illisible) : {ligne}")
            continue

        try:
            sc = _lire_score(ligne["score_chusclan"])
            sa = _lire_score(ligne["score_adversaire"])
        except ValueError:
            print(f"⚠ Ligne {numero} : score illisible, match traité comme non joué.")
            sc = sa = None
        if (sc is None) != (sa is None):
            print(f"⚠ Ligne {numero} : un seul des deux scores est rempli, match traité comme non joué.")
            sc = sa = None

        rencontre = _sans_accents(ligne["rencontre"])
        if rencontre.startswith("dom"):
            lieu = "Domicile"
        elif rencontre.startswith("ext"):
            lieu = "Extérieur"
        else:
            print(f"⚠ Ligne {numero} : RENCONTRE doit valoir Domicile ou Extérieur (reçu : '{ligne['rencontre']}').")
            lieu = ""

        competitions.append({
            "date": date,
            "competition": competition,
            "adversaire": adversaire,
            "domicile_exterieur": lieu,
            "score": f"{sc}-{sa}" if sc is not None else None,
            "score_chusclan": sc,
            "score_adversaire": sa,
        })
    return competitions


def build():
    config = load_yaml("config.yaml")
    #tournois = load_yaml("tournois.yaml")
    #evenements = load_yaml("evenements.yaml")
    #equipes = load_yaml("equipes.yaml")
    adhesions = load_yaml("adhesions.yaml")

    #competitions = load_yaml("competitions.yaml")
    #competitions = load_competitions_csv()
    #competitions = charger_resultats(ROOT / "tenup", CONTENT_DIR / "tournois_internes.csv", SAISON_DEBUT, SAISON_FIN)
    #competitions = charger_resultats(ROOT / "tenup", CONTENT_DIR / "tournois_internes.csv")
    competitions, classements = charger_resultats(ROOT / "tenup", CONTENT_DIR / "tournois_internes.csv")

    # Préparation des données pour le graphique statistique par compétition
    for c in competitions:
        c["saison"] = saison_de(c["date"])
    saisons = sorted({c["saison"] for c in competitions})

    stats_par_competition = {}
    matchs_restants_par_competition = {}

    for c in competitions:
        nom, saison = c["competition"], c["saison"]
        if c.get("score_chusclan") is None or c.get("score_adversaire") is None:
            restants = matchs_restants_par_competition.setdefault(nom, {})
            restants[saison] = restants.get(saison, 0) + 1
            continue
        sc, sa = c["score_chusclan"], c["score_adversaire"]
        resultat = "victoire" if sc > sa else ("defaite" if sc < sa else "nul")
        stats_par_competition.setdefault(nom, []).append({
            "date": c["date"],
            "saison": saison,
            "adversaire": c["adversaire"],
            "domicile_exterieur": c.get("domicile_exterieur", "Domicile"),
            "score_chusclan": sc,
            "score_adversaire": sa,
            "resultat": resultat,
            "numero": c["numero"],
        })

    for nom in stats_par_competition:
        stats_par_competition[nom].sort(key=lambda m: m["date"])

    # Fenêtre initiale de la frise : la saison la plus récente
    if saisons:
        dates_recentes = [c["date"] for c in competitions if c["saison"] == saisons[-1]]
        avant = datetime.strptime(min(dates_recentes), "%Y-%m-%d") - timedelta(days=14)
        apres = datetime.strptime(max(dates_recentes), "%Y-%m-%d") + timedelta(days=14)
        timeline_start, timeline_end = avant.strftime("%Y-%m-%d"), apres.strftime("%Y-%m-%d")
    else:
        timeline_start = timeline_end = None

    # Liste des compétitions distinctes, dans l'ordre où elles apparaissent
    noms_competitions = []
    for c in competitions:
        if c["competition"] not in noms_competitions:
            noms_competitions.append(c["competition"])

    couleur_par_competition = {
        nom: COULEURS_PALETTE[i % len(COULEURS_PALETTE)]
        for i, nom in enumerate(noms_competitions)
    }

    timeline_groups = [
        {"id": slugify(nom), "content": nom}
        for nom in noms_competitions
    ]

        # Numéro de chaque rencontre dans sa compétition, saison par saison (1 = première rencontre)
    numero_rencontre = {}
    compteurs = {}
    for i, c in sorted(enumerate(competitions), key=lambda ic: (ic[1]["date"], ic[0])):
        cle = (c["competition"], saison_de(c["date"]))
        compteurs[cle] = compteurs.get(cle, 0) + 1
        numero_rencontre[i] = compteurs[cle]

    timeline_items = []
    for i, c in enumerate(competitions):
        nom = c["competition"]
        couleur = couleur_par_competition[nom]
        date_fr = datetime.strptime(c["date"], "%Y-%m-%d").strftime("%d/%m/%Y")
        tooltip = (
            f"<span class='tooltip-titre'>"
            f"<span class='tooltip-pastille' style='background:{couleur};'></span>"
            f"{nom}</span><br>"
            f"<strong>Club rencontré :</strong> {c['adversaire']}<br>"
            f"<strong>Date :</strong> {date_fr}<br>"
            f"<strong>Rencontre :</strong> {c.get('domicile_exterieur') or '—'}"
        )
        if c.get("score_chusclan") is not None:
            tooltip += f"<br><strong>Score :</strong> Chusclan {c['score_chusclan']} - {c['score_adversaire']} {c['adversaire']}"
        timeline_items.append({
            "id": i,
            "group": slugify(nom),
            "start": c["date"],
            "content": str(numero_rencontre[i]),
            "title": tooltip,
            "style": f"background-color:{couleur}; border-color:{couleur}; color:white;",
        })

    partenaires = load_yaml("partenaires.yaml")
    
    # Nettoyage du dossier de sortie
    if OUTPUT_DIR.exists():
        shutil.rmtree(OUTPUT_DIR, ignore_errors=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # Copie des fichiers statiques (CSS, images)
    shutil.copytree(STATIC_DIR, OUTPUT_DIR / "static")

    env = Environment(loader=FileSystemLoader(TEMPLATES_DIR))

    nb_enfants = config["statistiques"]["adherents"]["enfants"]
    nb_adultes = config["statistiques"]["adherents"]["adultes_femmes"] + config["statistiques"]["adherents"]["adultes_hommes"]
    total_adherents = nb_enfants + nb_adultes
    pct_enfants = round((nb_enfants / total_adherents) * 100, 1) if total_adherents else 0

    classements_par_competition = {}
    for cl in classements:
        classements_par_competition.setdefault(cl["competition"], {}).setdefault(cl["saison"], []).append({
            "etiquette": cl["etiquette"], "rang": cl["rang"],
            "nb_equipes": cl["nb_equipes"], "points": cl["points"],
        })

    context = {
        "config": config,
        "adhesions": adhesions,
        "stats_par_competition_json": json.dumps(stats_par_competition, ensure_ascii=False),
        "matchs_restants_json": json.dumps(matchs_restants_par_competition, ensure_ascii=False),
        "saisons_json": json.dumps(saisons, ensure_ascii=False),
        "timeline_start": timeline_start,
        "timeline_end": timeline_end,
        "partenaires": partenaires,
        "legende_competitions": [{"nom": n, "couleur": c} for n, c in couleur_par_competition.items()],
        "timeline_groups_json": json.dumps(timeline_groups, ensure_ascii=False),
        "timeline_items_json": json.dumps(timeline_items, ensure_ascii=False),
        "total_adherents": total_adherents,
        "pct_enfants": pct_enfants,
        "nb_adultes": nb_adultes,
        "base_url": BASE_URL,
        "site_url": SITE_URL,
        "classements_json": json.dumps(classements_par_competition, ensure_ascii=False),
    }

    pages = {
        "index.html": "index.html",
        "adhesions.html": "adhesions.html",
        "actualites.html": "actualites.html",
        "competitions.html": "competitions.html",
        "partenaires.html": "partenaires.html",
    }

    for template_name, output_name in pages.items():
        template = env.get_template(template_name)
        html = template.render(**context, page_name=output_name)
        (OUTPUT_DIR / output_name).write_text(html, encoding="utf-8")
        print(f"✓ Généré : site/{output_name}")

    print(f"\nSite généré dans {OUTPUT_DIR}/")
    print("Ouvrez site/index.html dans votre navigateur pour prévisualiser.")

        # Sitemap pour Google
    lignes = ['<?xml version="1.0" encoding="UTF-8"?>',
              '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">']
    for page in pages.values():
        lignes.append(f"  <url><loc>{SITE_URL}/{page}</loc></url>")
    lignes.append("</urlset>")
    (OUTPUT_DIR / "sitemap.xml").write_text("\n".join(lignes), encoding="utf-8")
    print("✓ Généré : site/sitemap.xml")


if __name__ == "__main__":
    build()
