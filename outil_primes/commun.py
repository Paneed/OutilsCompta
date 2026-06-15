# -*- coding: utf-8 -*-
"""Fonctions partagées de l'outil primes : configuration, lecture des fichiers
source (exports planning) et utilitaires de normalisation."""

import fnmatch
import re
import sys
import unicodedata
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

if getattr(sys, "frozen", False):
    # programme empaqueté en .exe (PyInstaller) : les dossiers de travail
    # vivent à côté de l'exécutable
    DOSSIER_RACINE = Path(sys.executable).resolve().parent
else:
    DOSSIER_RACINE = Path(__file__).resolve().parent.parent
DOSSIER_SOURCES = DOSSIER_RACINE / "sources"
DOSSIER_MODELE = DOSSIER_RACINE / "modele"
DOSSIER_SORTIE = DOSSIER_RACINE / "sortie"
CHEMIN_CONFIG = DOSSIER_RACINE / "config.xlsx"

MOIS_FR = {
    1: "janvier", 2: "février", 3: "mars", 4: "avril", 5: "mai", 6: "juin",
    7: "juillet", 8: "août", 9: "septembre", 10: "octobre",
    11: "novembre", 12: "décembre",
}

TITRES_SECTIONS = {"contrats standards", "forfaits jour", "extras"}

REMPLISSAGE_EDITABLE = PatternFill("solid", fgColor="FFF2A8")
REMPLISSAGE_ENTETE = PatternFill("solid", fgColor="D9D9D9")
POLICE_ENTETE = Font(bold=True)


# ---------------------------------------------------------------- utilitaires

def normaliser(texte):
    """Minuscules, sans accents, espaces simples — pour comparer des noms."""
    if texte is None:
        return ""
    s = str(texte).strip().lower()
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s)


def fmt_fr(nombre):
    """Nombre au format français : 244.32 -> '244,32', 13.0 -> '13'."""
    if nombre is None:
        return ""
    x = float(nombre)
    if x == int(x):
        return str(int(x))
    return f"{x:.2f}".rstrip("0").rstrip(".").replace(".", ",")


def arrondir(x, decimales=2):
    """Arrondi « half-up » comme la fonction ROUND d'Excel (round() de Python
    arrondit au pair le plus proche)."""
    quantum = Decimal(10) ** -decimales
    return float(Decimal(str(x)).quantize(quantum, rounding=ROUND_HALF_UP))


def _num(valeur):
    """Convertit une cellule en nombre ('-', vide, texte -> 0)."""
    if valeur is None:
        return 0.0
    if isinstance(valeur, (int, float)):
        return float(valeur)
    s = str(valeur).strip().replace(" ", "").replace(",", ".")
    if s in ("", "-"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def jetons(texte):
    return set(normaliser(texte).split())


# -------------------------------------------------------------- configuration

PARAMS_DEFAUT = {
    "coefficient_brut": ("Coefficient brut (net -> brut)", 1.27),
    "jours_base": ("Jours de base du mois", 22),
    "heures_par_jour": ("Heures par jour", 8),
    "seuil_prorata": ("Seuil alerte prorata (jours travaillés <)", 18),
    "volume_temps_plein": ("Volume temps plein (h/semaine)", 39),
}


def creer_config_defaut(chemin=CHEMIN_CONFIG):
    """Crée config.xlsx avec les onglets Zones, Alias et Paramètres."""
    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = "Zones"
    ws.append(["Zone", "Motif du fichier source",
               "Onglets du classeur paie (séparés par ;)"])
    ws.append(["Grand Boulevard", "Grand_Boulevard*",
               "2区GB工资;2区GB工资 (2);2区GB工资 (3)"])
    for largeur, lettre in ((22, "A"), (30, "B"), (50, "C")):
        ws.column_dimensions[lettre].width = largeur

    ws = wb.create_sheet("Alias")
    ws.append(["Nom dans le classeur paie", "Nom (source)", "Prénom (source)"])
    ws.append(["chen ruting", "KARAKAS", "Ruting"])
    ws.append(["das shumon", "DAS", "Sumon"])
    for largeur, lettre in ((30, "A"), (20, "B"), (25, "C")):
        ws.column_dimensions[lettre].width = largeur

    ws = wb.create_sheet("Paramètres")
    ws.append(["Paramètre", "Valeur"])
    for cle, (libelle, valeur) in PARAMS_DEFAUT.items():
        ws.append([libelle, valeur])
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 12

    for ws in wb.worksheets:
        for cellule in ws[1]:
            cellule.font = POLICE_ENTETE
            cellule.fill = REMPLISSAGE_ENTETE

    wb.save(chemin)


def lire_config(chemin=CHEMIN_CONFIG):
    """Lit config.xlsx -> {'zones': [...], 'alias': {...}, 'params': {...}}."""
    if not chemin.exists():
        creer_config_defaut(chemin)
        print(f"[i] Fichier de configuration créé : {chemin}")
    wb = openpyxl.load_workbook(chemin, data_only=True)

    zones = []
    for ligne in wb["Zones"].iter_rows(min_row=2, values_only=True):
        if not ligne or not ligne[0]:
            continue
        onglets = [o.strip() for o in str(ligne[2] or "").split(";") if o.strip()]
        zones.append({"zone": str(ligne[0]).strip(),
                      "motif": str(ligne[1] or "").strip(),
                      "onglets": onglets})

    alias = {}
    if "Alias" in wb.sheetnames:
        for ligne in wb["Alias"].iter_rows(min_row=2, values_only=True):
            if not ligne or not ligne[0]:
                continue
            alias[normaliser(ligne[0])] = (str(ligne[1] or "").strip(),
                                           str(ligne[2] or "").strip())

    params = {cle: defaut for cle, (_, defaut) in PARAMS_DEFAUT.items()}
    if "Paramètres" in wb.sheetnames:
        libelles = {normaliser(lib): cle for cle, (lib, _) in PARAMS_DEFAUT.items()}
        for ligne in wb["Paramètres"].iter_rows(min_row=2, values_only=True):
            if not ligne or not ligne[0]:
                continue
            cle = libelles.get(normaliser(ligne[0]))
            if cle:
                params[cle] = _num(ligne[1])

    return {"zones": zones, "alias": alias, "params": params}


def zone_du_fichier(nom_fichier, config):
    """Retrouve la zone d'un fichier source d'après les motifs de config."""
    for z in config["zones"]:
        if z["motif"] and fnmatch.fnmatch(nom_fichier, z["motif"]):
            return z["zone"]
    return None


# ------------------------------------------------------ lecture fichier source

COLONNES_RECAP = {
    "nom": "nom",
    "prenom": "prenom",
    "volume horaire hebdomadaire (h)": "volume_hebdo",
    "volume horaire hebdomadaire (h)*": "volume_hebdo",
    "jours travailles (j)": "jours_travailles",
    "heures travaillees (h)": "heures",
    "absence autorisee (h)": "absence_autorisee_h",
    "jour ferie (h)": "jf_h",
    "primes (€)": "prime",
    "description des primes": "description_prime",
}


def _trouver_recap(wb):
    """L'onglet récapitulatif est celui qui contient un titre de section."""
    for ws in wb.worksheets:
        for r in range(1, min(6, ws.max_row) + 1):
            if normaliser(ws.cell(r, 1).value) in TITRES_SECTIONS:
                return ws
    return wb.worksheets[0]


def _lire_recap(ws):
    employes = []
    lignes_titres = [r for r in range(1, ws.max_row + 1)
                     if normaliser(ws.cell(r, 1).value) in TITRES_SECTIONS]
    for indice, ligne_titre in enumerate(lignes_titres):
        section = str(ws.cell(ligne_titre, 1).value).strip()
        limite = (lignes_titres[indice + 1] if indice + 1 < len(lignes_titres)
                  else ws.max_row + 1)

        ligne_entetes = None
        for r in range(ligne_titre + 1, min(ligne_titre + 6, limite)):
            if normaliser(ws.cell(r, 1).value) == "nom":
                ligne_entetes = r
                break
        if ligne_entetes is None:
            continue

        colonnes = {}
        for c in range(1, ws.max_column + 1):
            cle = COLONNES_RECAP.get(normaliser(ws.cell(ligne_entetes, c).value))
            if cle and cle not in colonnes:
                colonnes[cle] = c

        for r in range(ligne_entetes + 1, limite):
            nom = ws.cell(r, colonnes["nom"]).value
            if nom is None or not str(nom).strip():
                break
            emp = {"section": section}
            for cle, c in colonnes.items():
                valeur = ws.cell(r, c).value
                if cle in ("nom", "prenom", "description_prime"):
                    emp[cle] = str(valeur).strip() if valeur else ""
                else:
                    emp[cle] = _num(valeur)
            for cle in COLONNES_RECAP.values():
                emp.setdefault(cle, 0.0 if cle not in
                               ("nom", "prenom", "description_prime") else "")
            employes.append(emp)
    return employes


def _lire_absences(wb):
    """-> {(nom, prénom) normalisés: {'jf_jours': x, 'cp_jours': y}}."""
    absences = {}
    ws = next((w for w in wb.worksheets if "absence" in normaliser(w.title)), None)
    if ws is None:
        return absences
    for ligne in ws.iter_rows(min_row=2, values_only=True):
        if not ligne or not ligne[0]:
            continue
        cle = (normaliser(ligne[0]), normaliser(ligne[1]))
        type_absence = normaliser(ligne[3] if len(ligne) > 3 else "")
        nb_jours = _num(ligne[7] if len(ligne) > 7 else 0)
        entree = absences.setdefault(cle, {"jf_jours": 0.0, "cp_jours": 0.0})
        if "ferie" in type_absence:
            entree["jf_jours"] += nb_jours
        elif "conge" in type_absence:
            entree["cp_jours"] += nb_jours
    return absences


def _trouver_periode(wb):
    """Cherche '(01/05/2026-31/05/2026)' -> (mois, année), sinon (None, None)."""
    motif = re.compile(r"\((\d{2})/(\d{2})/(\d{4})\s*-\s*\d{2}/\d{2}/\d{4}\)")
    for ws in wb.worksheets:
        for r in range(1, min(8, ws.max_row) + 1):
            m = motif.search(str(ws.cell(r, 1).value or ""))
            if m:
                return int(m.group(2)), int(m.group(3))
    return None, None


def lire_source(chemin):
    """Lit un export planning -> (mois, année, liste d'employés)."""
    wb = openpyxl.load_workbook(chemin, data_only=True)
    employes = _lire_recap(_trouver_recap(wb))
    absences = _lire_absences(wb)
    mois, annee = _trouver_periode(wb)
    for emp in employes:
        entree = absences.get((normaliser(emp["nom"]), normaliser(emp["prenom"])),
                              {"jf_jours": 0.0, "cp_jours": 0.0})
        emp["jf_jours"] = entree["jf_jours"]
        emp["cp_jours"] = entree["cp_jours"]
        # filet de sécurité : des heures JF au récap sans ligne dans l'onglet
        # Absences = au moins 1 jour férié pris
        if emp["jf_jours"] == 0 and emp.get("jf_h", 0) > 0:
            emp["jf_jours"] = 1.0
    wb.close()
    return mois, annee, employes
