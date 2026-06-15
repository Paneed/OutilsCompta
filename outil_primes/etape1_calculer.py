# -*- coding: utf-8 -*-
"""Étape 1 : lit les fichiers source du dossier `sources\\`, calcule les primes
proposées et génère le fichier de validation à vérifier/corriger à la main."""

import sys

import openpyxl
from openpyxl.utils import get_column_letter

from commun import (CHEMIN_CONFIG, DOSSIER_SORTIE, DOSSIER_SOURCES, MOIS_FR,
                    POLICE_ENTETE, REMPLISSAGE_EDITABLE, REMPLISSAGE_ENTETE,
                    lire_config, lire_source, normaliser, zone_du_fichier)

# (en-tête, largeur, éditable)
COLONNES_VALIDATION = [
    ("Zone", 18, False),
    ("Nom", 16, False),
    ("Prénom", 24, False),
    ("Volume hebdo (h)", 9, False),
    ("Jours travaillés", 9, False),
    ("Absence autorisée (h)", 10, False),
    ("Description prime (source)", 42, False),
    ("Heures", 9, True),
    ("Prime (€)", 10, True),
    ("Jours absents", 9, True),
    ("Jours payés (prorata)", 10, True),
    ("Jours fériés (j)", 9, True),
    ("Jours CP", 9, True),
    ("Prime nette (aperçu)", 12, False),
    ("Alerte", 50, False),
]


def _lettre(entete):
    indices = [i for i, (e, _, _) in enumerate(COLONNES_VALIDATION) if e == entete]
    return get_column_letter(indices[0] + 1)

MODE_EMPLOI = [
    "MODE D'EMPLOI — fichier de validation",
    "",
    "1. Vérifiez chaque ligne, en particulier celles avec une Alerte.",
    "2. Les colonnes JAUNES sont celles que vous pouvez corriger :",
    "   - Prime (€) : montant de base de la prime (pré-rempli depuis le planning).",
    "   - Jours absents : jours à déduire (proposés = heures d'absence autorisée / 8).",
    "   - Jours payés (prorata) : prime payée prime/22 x jours payés.",
    "     PRÉ-REMPLIE avec les jours travaillés pour les temps partiels",
    "     (volume hebdo < 39 h) ; à remplir à la main pour les autres cas",
    "     (ex. arrivée ou départ en cours de mois d'un temps plein).",
    "     Si remplie, la colonne Jours absents est ignorée.",
    "   - Jours fériés (j) : jours fériés pris (lus depuis le planning).",
    "   - Jours CP : jours de congés payés du mois (saisie manuelle).",
    "3. La colonne « Prime nette (aperçu) » se recalcule automatiquement.",
    "4. Enregistrez le fichier, puis lancez « 2_Remplir.bat ».",
]


def construire_lignes(config):
    fichiers = [f for f in sorted(DOSSIER_SOURCES.glob("*.xlsx"))
                if not f.name.startswith("~$")]
    if not fichiers:
        print(f"[X] Aucun fichier .xlsx dans {DOSSIER_SOURCES}")
        print("    Déposez-y les exports du planning (un par zone) puis relancez.")
        sys.exit(1)

    params = config["params"]
    lignes, mois, annee = [], None, None
    vus = {}

    for fichier in fichiers:
        zone = zone_du_fichier(fichier.name, config)
        alerte_zone = ""
        if zone is None:
            zone = fichier.stem
            alerte_zone = ("Fichier non rattaché à une zone de config.xlsx "
                           "(onglet Zones) ; ")
        m, a, employes = lire_source(fichier)
        mois, annee = mois or m, annee or a
        print(f"[i] {fichier.name} -> zone « {zone} » : {len(employes)} employés")

        for emp in employes:
            cle = (normaliser(emp["nom"]), normaliser(emp["prenom"]))
            vus.setdefault(cle, []).append(zone)

            volume = emp.get("volume_hebdo", 0)
            temps_partiel = 0 < volume < params["volume_temps_plein"]
            alertes = [alerte_zone] if alerte_zone else []
            if emp["prime"] <= 0:
                alertes.append("Aucune prime dans la source")

            if temps_partiel:
                # temps partiel : prime au prorata des jours travaillés
                jours_absents, jours_payes = None, emp["jours_travailles"]
                alertes.append(f"Temps partiel ({volume:g} h/sem) -> prorata "
                               f"pré-rempli ({emp['jours_travailles']:g} j)")
            else:
                # temps plein : déduction des jours d'absence
                jours_absents = round(emp["absence_autorisee_h"]
                                      / params["heures_par_jour"] * 2) / 2
                jours_payes = None
                if emp["jours_travailles"] < params["seuil_prorata"]:
                    alertes.append("Peu de jours travaillés "
                                   f"({emp['jours_travailles']:g} j) -> prorata ?")
                if jours_absents >= 3:
                    alertes.append(f"Absences élevées ({jours_absents:g} j) "
                                   "— vérifier")

            lignes.append({
                "zone": zone, "nom": emp["nom"], "prenom": emp["prenom"],
                "volume": volume or None,
                "jours_travailles": emp["jours_travailles"],
                "absence_h": emp["absence_autorisee_h"],
                "description": emp["description_prime"],
                "heures": emp["heures"], "prime": emp["prime"],
                "jours_absents": jours_absents,
                "jours_payes": jours_payes,
                "jf_jours": emp["jf_jours"], "cp_jours": emp["cp_jours"],
                "alertes": alertes,
            })

    for ligne in lignes:
        zones = vus[(normaliser(ligne["nom"]), normaliser(ligne["prenom"]))]
        if len(zones) > 1:
            ligne["alertes"].append("Présent dans plusieurs fichiers source : "
                                    + ", ".join(zones))
    return lignes, mois, annee


def ecrire_validation(chemin, lignes, params):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Validation"

    for c, (entete, largeur, editable) in enumerate(COLONNES_VALIDATION, start=1):
        cellule = ws.cell(1, c, entete)
        cellule.font = POLICE_ENTETE
        cellule.fill = REMPLISSAGE_EDITABLE if editable else REMPLISSAGE_ENTETE
        ws.column_dimensions[get_column_letter(c)].width = largeur
    ws.freeze_panes = "A2"

    base = int(params["jours_base"])
    c_prime, c_jabs, c_jpay = (_lettre("Prime (€)"), _lettre("Jours absents"),
                               _lettre("Jours payés (prorata)"))
    for i, ligne in enumerate(lignes, start=2):
        valeurs = [
            ligne["zone"], ligne["nom"], ligne["prenom"],
            ligne["volume"], ligne["jours_travailles"],
            ligne["absence_h"], ligne["description"],
            ligne["heures"], ligne["prime"],
            ligne["jours_absents"] or None,
            ligne["jours_payes"],
            ligne["jf_jours"] or None,
            ligne["cp_jours"] or None,
            (f'=ROUND(IF(${c_jpay}{i}<>"",${c_prime}{i}/{base}*${c_jpay}{i},'
             f'IF(N(${c_jabs}{i})>0,${c_prime}{i}-${c_prime}{i}/{base}'
             f'*${c_jabs}{i},${c_prime}{i})),2)'),
            " ; ".join(ligne["alertes"]),
        ]
        for c, valeur in enumerate(valeurs, start=1):
            cellule = ws.cell(i, c, valeur)
            if COLONNES_VALIDATION[c - 1][2]:
                cellule.fill = REMPLISSAGE_EDITABLE

    ws_aide = wb.create_sheet("Mode d'emploi")
    for r, texte in enumerate(MODE_EMPLOI, start=1):
        ws_aide.cell(r, 1, texte)
    ws_aide.column_dimensions["A"].width = 90

    wb.save(chemin)


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass
    DOSSIER_SORTIE.mkdir(exist_ok=True)
    if not CHEMIN_CONFIG.exists():
        lire_config()  # crée la config par défaut
        print("[!] config.xlsx vient d'être créé — vérifiez l'onglet Zones "
              "puis relancez cette étape.")
    config = lire_config()

    lignes, mois, annee = construire_lignes(config)
    suffixe = f"{annee}-{mois:02d}" if mois and annee else "mois-inconnu"
    chemin = DOSSIER_SORTIE / f"validation_{suffixe}.xlsx"
    ecrire_validation(chemin, lignes, config["params"])

    nb_alertes = sum(1 for l in lignes if l["alertes"])
    print()
    print(f"[OK] {len(lignes)} employés, {nb_alertes} ligne(s) avec alerte.")
    if mois:
        print(f"     Mois détecté : {MOIS_FR[mois]} {annee}")
    print(f"     Fichier de validation : {chemin}")
    print()
    print("Prochaine étape : ouvrez ce fichier, corrigez les colonnes jaunes")
    print("(jours absents, prorata, CP...), enregistrez, puis lancez le")
    print("remplissage (étape 4 de l'interface, ou 2_Remplir.bat)")


if __name__ == "__main__":
    main()
