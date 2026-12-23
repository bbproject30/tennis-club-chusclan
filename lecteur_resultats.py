"""
Lecture des résultats sportifs pour le site, depuis deux sources :

  1. les exports Excel de Ten'Up (un fichier par poule), déposés dans un dossier ;
  2. un fichier CSV pour les rencontres hors FFT (tournois internes), avec les colonnes
     COMPETITION, DATE, ADVERSAIRE, SCORE_CHUSCLAN, SCORE_ADVERSAIRE, RENCONTRE.

Utilisé par build.py :
    charger_resultats(dossier_tenup, csv_tournois)
renvoie la liste de toutes les rencontres trouvées (toutes années confondues).
"""

import csv
import io
import re
import unicodedata
import warnings
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

warnings.filterwarnings("ignore", message="Workbook contains no default style")

CLUB = "CHUSCLAN"  # repère l'équipe du club dans les noms d'équipes Ten'Up

# Regroupement de compétitions : (motif, nom final).
# Le motif est testé sur le nom Ten'Up en MAJUSCULES et sans accents ; \1, \2... du nom final
# reprennent les groupes entre parenthèses du motif. La première règle qui correspond s'applique.
REGROUPEMENTS = [
    # "DEPT 11/12 ANS GARCONS DECOUVERTE - PRINTEMPS 2023", "DEPT 1314 ans GARCONS Découverte - AUTOMNE 2022"...
    # -> une seule compétition par tranche d'âge, quelles que soient la saison et l'écriture
    (r"^(?=.*GARCONS? DECOUVERTE).*?\b(\d{2})\s*/?\s*(\d{2})\s*ANS\b", r"DEPT Garçons découverte \1-\2 ans"),
]


# ---------------------------------------------------------------- outils communs

def lire_date(texte):
    for fmt in ("%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%y"):
        try:
            return datetime.strptime(texte, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


def _sans_accents(texte):
    texte = unicodedata.normalize("NFD", texte)
    return "".join(c for c in texte if unicodedata.category(c) != "Mn").lower().strip()


def nom_regroupe(nom):
    """Applique les règles de REGROUPEMENTS ; renvoie le nom inchangé si aucune ne correspond."""
    normalise = _sans_accents(nom).upper()
    for motif, modele in REGROUPEMENTS:
        trouve = re.match(motif, normalise)
        if trouve:
            return trouve.expand(modele)
    return nom


def _rencontre(date, competition, adversaire, lieu, sc, sa):
    return {
        "date": date,
        "competition": competition,
        "adversaire": adversaire,
        "domicile_exterieur": lieu,
        "score": f"{sc}-{sa}" if sc is not None else None,
        "score_chusclan": sc,
        "score_adversaire": sa,
    }


# ---------------------------------------------------------------- exports Ten'Up

def _cle_poule(fichier):
    """Identifiant de la poule, pour ne garder qu'un export par poule."""
    trouve = re.search(r"poule_(\d+)", fichier.name)
    if trouve:
        return trouve.group(1)
    return re.sub(r"\s*\(\d+\)$", "", fichier.stem)  # "export (1)" -> "export"


def _lire_export_tenup(fichier):
    """Renvoie les rencontres du club d'un export Ten'Up."""
    try:
        feuille = load_workbook(fichier, data_only=True).active
    except Exception as erreur:
        print(f"⚠ {fichier.name} : fichier illisible ({erreur}), ignoré.")
        return []
    lignes = [["" if c is None else str(c).strip() for c in row] for row in feuille.iter_rows(values_only=True)]

    try:
        i_entete = next(i for i, l in enumerate(lignes) if l and l[0] == "Journée")
    except StopIteration:
        print(f"⚠ {fichier.name} : tableau des rencontres introuvable, fichier ignoré.")
        return []

    titres = [l[0] for l in lignes[:i_entete] if l[0] and not l[0].lower().startswith("calendrier")]
    if not titres:
        print(f"⚠ {fichier.name} : nom de la compétition introuvable, fichier ignoré.")
        return []
    competition = titres[0]

    colonnes = {nom: j for j, nom in enumerate(lignes[i_entete])}
    try:
        j_date, j_dom, j_ext, j_res = (
            colonnes[n] for n in ("Date de la rencontre", "Domicile", "Extérieur", "Résultat")
        )
    except KeyError as manquante:
        print(f"⚠ {fichier.name} : colonne {manquante} introuvable, fichier ignoré.")
        return []

    rencontres = []
    for l in lignes[i_entete + 1:]:
        if not any(l) or l[0] == "Classement":
            break  # fin du tableau des rencontres
        dom, ext = l[j_dom], l[j_ext]
        club_dom, club_ext = CLUB.lower() in dom.lower(), CLUB.lower() in ext.lower()
        if not (club_dom or club_ext):
            continue  # rencontre entre deux autres équipes de la poule
        if club_dom and club_ext:
            print(f"⚠ {fichier.name} : rencontre entre deux équipes du club ignorée ({dom} / {ext}).")
            continue

        date = lire_date(l[j_date])
        if date is None:
            print(f"⚠ {fichier.name} : date illisible '{l[j_date]}', rencontre ignorée.")
            continue

        score = re.fullmatch(r"(\d+)\s*/\s*(\d+)", l[j_res])
        if score:
            s_dom, s_ext = int(score.group(1)), int(score.group(2))
            sc, sa = (s_dom, s_ext) if club_dom else (s_ext, s_dom)
        else:
            sc = sa = None
            if l[j_res]:
                print(f"⚠ {fichier.name} : résultat '{l[j_res]}' non reconnu ({date}), traité comme non joué.")

        rencontres.append(_rencontre(
            date, competition, ext if club_dom else dom,
            "Domicile" if club_dom else "Extérieur", sc, sa,
        ))
    return rencontres


def _lire_dossier_tenup(dossier):
    dossier = Path(dossier)
    if not dossier.exists():
        print(f"⚠ Dossier {dossier} introuvable : aucun export Ten'Up lu.")
        return []

    # Un seul export par poule : celui qui contient le plus de résultats (puis le plus récent)
    meilleurs = {}
    for fichier in sorted(dossier.glob("*.xlsx")):
        if fichier.name.startswith("~$"):
            continue  # fichier temporaire d'Excel
        rencontres = _lire_export_tenup(fichier)
        if not rencontres:
            continue
        jouees = sum(1 for r in rencontres if r["score_chusclan"] is not None)
        note = (jouees, fichier.stat().st_mtime)
        cle = _cle_poule(fichier)
        if cle not in meilleurs or note > meilleurs[cle][0]:
            meilleurs[cle] = (note, rencontres)

    print(f"✓ Ten'Up : {len(meilleurs)} poules lues")
    return [r for _, rencontres in meilleurs.values() for r in rencontres]


# ---------------------------------------------------------------- CSV (tournois internes)

def _lire_csv(chemin):
    chemin = Path(chemin)
    if not chemin.exists():
        return []

    brut = chemin.read_bytes()
    try:
        contenu = brut.decode("utf-8-sig")
    except UnicodeDecodeError:
        contenu = brut.decode("cp1252")  # export Excel français
    if not contenu.strip():
        return []

    premiere = contenu.splitlines()[0]
    delimiteur = ";" if premiere.count(";") > premiere.count(",") else ","
    lecteur = csv.DictReader(io.StringIO(contenu), delimiter=delimiteur)
    lecteur.fieldnames = [_sans_accents(n) for n in (lecteur.fieldnames or [])]

    attendues = {"competition", "date", "adversaire", "score_chusclan", "score_adversaire", "rencontre"}
    manquantes = attendues - set(lecteur.fieldnames)
    if manquantes:
        print(f"⚠ {chemin.name} : colonnes manquantes ({', '.join(sorted(manquantes))}), fichier ignoré.")
        return []

    rencontres = []
    for numero, ligne in enumerate(lecteur, start=2):
        ligne = {k: (v or "").strip() for k, v in ligne.items() if k}
        if not any(ligne.values()):
            continue  # ligne vide

        competition = " ".join(ligne["competition"].split())
        adversaire = ligne["adversaire"]
        date = lire_date(ligne["date"])
        if not competition or not adversaire or date is None:
            print(f"⚠ {chemin.name} ligne {numero} ignorée (competition, adversaire ou date manquant/illisible).")
            continue

        try:
            sc = int(float(ligne["score_chusclan"].replace(",", "."))) if ligne["score_chusclan"] else None
            sa = int(float(ligne["score_adversaire"].replace(",", "."))) if ligne["score_adversaire"] else None
        except ValueError:
            print(f"⚠ {chemin.name} ligne {numero} : score illisible, traité comme non joué.")
            sc = sa = None
        if (sc is None) != (sa is None):
            print(f"⚠ {chemin.name} ligne {numero} : un seul des deux scores est rempli, traité comme non joué.")
            sc = sa = None

        lieu_brut = _sans_accents(ligne["rencontre"])
        if lieu_brut.startswith("dom"):
            lieu = "Domicile"
        elif lieu_brut.startswith("ext"):
            lieu = "Extérieur"
        else:
            print(f"⚠ {chemin.name} ligne {numero} : RENCONTRE doit valoir Domicile ou Extérieur "
                  f"(reçu : '{ligne['rencontre']}').")
            lieu = ""

        rencontres.append(_rencontre(date, competition, adversaire, lieu, sc, sa))
    return rencontres


# ---------------------------------------------------------------- point d'entrée

def charger_resultats(dossier_tenup, csv_tournois):
    """Exports Ten'Up + tournois internes, toutes années confondues, compétitions regroupées."""
    tenup = _lire_dossier_tenup(dossier_tenup)
    internes = _lire_csv(csv_tournois)
    toutes = tenup + internes
    for r in toutes:
        r["competition_origine"] = r["competition"]
        r["competition"] = nom_regroupe(r["competition"])
    print(f"✓ Résultats : {len(tenup)} rencontres Ten'Up et {len(internes)} rencontres internes lues")
    return toutes


if __name__ == "__main__":
    # python lecteur_resultats.py : liste les compétitions trouvées et leurs regroupements
    from collections import Counter
    racine = Path(__file__).parent
    rencontres = charger_resultats(racine / "tenup", racine / "content" / "tournois_internes.csv")
    compte = Counter((r["competition"], r["competition_origine"]) for r in rencontres)
    print()
    for (final, origine), n in sorted(compte.items()):
        suite = f"   <= {origine}" if origine != final else ""
        print(f"{n:3d}  {final}{suite}")
