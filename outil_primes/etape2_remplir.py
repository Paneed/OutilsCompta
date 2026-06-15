# -*- coding: utf-8 -*-
"""Étape 2 : relit le fichier de validation (corrigé à la main), remplit une
COPIE du classeur de paie (l'original de `modele\\` n'est jamais modifié) et
produit un rapport des points à vérifier."""

import re
import sys
from difflib import SequenceMatcher

import openpyxl

from commun import (DOSSIER_MODELE, DOSSIER_SORTIE, MOIS_FR, _num, arrondir,
                    fmt_fr, jetons, lire_config, normaliser)

MARQUEUR_FREELANCE = "自由职业"

COLONNES_REQUISES = {
    "zone": "zone", "nom": "nom", "prenom": "prenom", "heures": "heures",
    "prime (€)": "prime", "jours absents": "jours_absents",
    "jours payes (prorata)": "jours_payes", "jours feries (j)": "jf_jours",
    "jours cp": "cp_jours",
}


# ----------------------------------------------------------- fichiers d'entrée

def trouver_validation():
    fichiers = [f for f in DOSSIER_SORTIE.glob("validation_*.xlsx")
                if not f.name.startswith("~$")]
    if not fichiers:
        print(f"[X] Aucun fichier validation_*.xlsx dans {DOSSIER_SORTIE}")
        print("    Lancez d'abord 1_Calculer.bat")
        sys.exit(1)
    fichier = max(fichiers, key=lambda f: f.stat().st_mtime)
    m = re.search(r"validation_(.+)\.xlsx", fichier.name)
    return fichier, m.group(1)


def trouver_modele():
    fichiers = [f for f in DOSSIER_MODELE.glob("*.xlsx")
                if not f.name.startswith("~$")]
    if len(fichiers) != 1:
        print(f"[X] Le dossier {DOSSIER_MODELE} doit contenir exactement un "
              f"fichier .xlsx (le classeur de paie) — trouvé : {len(fichiers)}")
        sys.exit(1)
    return fichiers[0]


def lire_validation(chemin):
    wb = openpyxl.load_workbook(chemin)
    ws = wb["Validation"]
    colonnes = {}
    for c in range(1, ws.max_column + 1):
        cle = COLONNES_REQUISES.get(normaliser(ws.cell(1, c).value))
        if cle:
            colonnes[cle] = c
    manquantes = set(COLONNES_REQUISES.values()) - set(colonnes)
    if manquantes:
        print(f"[X] Colonnes introuvables dans {chemin.name} : {manquantes}")
        sys.exit(1)

    enregistrements = []
    for r in range(2, ws.max_row + 1):
        nom = ws.cell(r, colonnes["nom"]).value
        prenom = ws.cell(r, colonnes["prenom"]).value
        if not nom and not prenom:
            continue
        brut_jp = ws.cell(r, colonnes["jours_payes"]).value
        enregistrements.append({
            "zone": str(ws.cell(r, colonnes["zone"]).value or "").strip(),
            "nom": str(nom or "").strip(),
            "prenom": str(prenom or "").strip(),
            "heures": _num(ws.cell(r, colonnes["heures"]).value),
            "prime": _num(ws.cell(r, colonnes["prime"]).value),
            "jours_absents": _num(ws.cell(r, colonnes["jours_absents"]).value),
            "jours_payes": (_num(brut_jp)
                            if brut_jp not in (None, "") else None),
            "jf_jours": _num(ws.cell(r, colonnes["jf_jours"]).value),
            "cp_jours": _num(ws.cell(r, colonnes["cp_jours"]).value),
            "utilise": False,
        })
    wb.close()
    return enregistrements


# ------------------------------------------------------------------- calculs

def calculer_prime(rec, params):
    """-> (net NON arrondi, texte de formule) selon les colonnes validées.
    Le net reste non arrondi car la prime brut se calcule dessus (observé dans
    les classeurs du collègue : 477,2727 x 1,27 = 606,14 et non 606,13)."""
    base = int(params["jours_base"])
    prime = rec["prime"]
    if rec["jours_payes"] is not None and rec["jours_payes"] > 0:
        net = prime / base * rec["jours_payes"]
        texte = f"prime {fmt_fr(prime)}/{base}*{fmt_fr(rec['jours_payes'])}"
    elif rec["jours_absents"] > 0:
        net = prime - prime / base * rec["jours_absents"]
        texte = (f"prime {fmt_fr(prime)} - {fmt_fr(prime)}/{base}"
                 f"*{fmt_fr(rec['jours_absents'])}")
    else:
        net = prime
        texte = f"prime {fmt_fr(prime)}"
    return net, texte


def texte_brut(net, rec, params):
    brut = arrondir(net * params["coefficient_brut"])
    texte = f"prime brut {fmt_fr(brut)}"
    if rec["jf_jours"] > 0:
        texte += f" + {fmt_fr(rec['jf_jours'])}jf"
    if rec["cp_jours"] > 0:
        texte += f" + {fmt_fr(rec['cp_jours'])}j cp"
    return texte


# ------------------------------------------------- blocs du classeur de paie

def cellule_ancre(ws, ligne, col):
    """Cellule à écrire en tenant compte des fusions (coin haut-gauche)."""
    for plage in ws.merged_cells.ranges:
        if (plage.min_row <= ligne <= plage.max_row
                and plage.min_col <= col <= plage.max_col):
            return ws.cell(plage.min_row, plage.min_col)
    return ws.cell(ligne, col)


def detecter_blocs(ws):
    """Un bloc employé commence à la ligne dont le libellé est 'heures'."""
    blocs = []
    for col in (1, 10):  # bloc de gauche (A) et bloc de droite (J)
        for r in range(2, ws.max_row + 1):
            if normaliser(ws.cell(r, col).value) != "heures":
                continue
            nom = ws.cell(r - 1, col).value
            if not nom or not str(nom).strip():
                continue
            if "prime" not in normaliser(ws.cell(r + 2, col).value):
                continue
            blocs.append({"ligne_heures": r, "col": col,
                          "nom": str(nom).strip()})
    return blocs


def apparier(nom_bloc, enregistrements, alias):
    """-> (enregistrement, méthode) ou (None, raison)."""
    cible = alias.get(normaliser(nom_bloc))
    if cible:
        nom_a, prenom_a = normaliser(cible[0]), normaliser(cible[1])
        for rec in enregistrements:
            if (normaliser(rec["nom"]) == nom_a
                    and normaliser(rec["prenom"]) == prenom_a):
                return rec, "alias"
        return None, f"alias « {cible[0]} {cible[1]} » absent de la validation"

    jetons_bloc = jetons(nom_bloc)
    if not jetons_bloc:
        return None, "nom vide"

    exacts = [rec for rec in enregistrements
              if jetons_bloc <= jetons(rec["nom"] + " " + rec["prenom"])]
    if len(exacts) == 1:
        return exacts[0], "exact"
    if len(exacts) > 1:
        noms = ", ".join(f"{r['nom']} {r['prenom']}" for r in exacts)
        return None, f"ambigu ({noms}) — ajoutez un alias dans config.xlsx"

    def proche(jeton, jetons_rec):
        return any(SequenceMatcher(None, jeton, j).ratio() >= 0.8
                   for j in jetons_rec)

    flous = [rec for rec in enregistrements
             if all(proche(j, jetons(rec["nom"] + " " + rec["prenom"]))
                    for j in jetons_bloc)]
    if len(flous) == 1:
        return flous[0], "approximatif"
    return None, "aucune correspondance — ajoutez un alias dans config.xlsx"


def remplir_bloc(ws, bloc, rec, params, nom_mois, rapport):
    r, col = bloc["ligne_heures"], bloc["col"]
    net, texte_formule = calculer_prime(rec, params)

    if nom_mois:
        cellule_ancre(ws, r - 1, col + 2).value = nom_mois
    if rec["heures"] > 0:
        cellule_ancre(ws, r, col + 2).value = rec["heures"]
    cellule_ancre(ws, r + 2, col + 2).value = arrondir(net)
    cellule_ancre(ws, r + 2, col + 5).value = texte_formule

    existant = str(ws.cell(r + 6, col).value or "")
    if MARQUEUR_FREELANCE in existant:
        rapport["freelance"].append(
            f"{ws.title} ! {bloc['nom']} : bloc freelance ({MARQUEUR_FREELANCE})"
            " — ligne facture non modifiée, à vérifier à la main")
    elif not existant.strip() or normaliser(existant).startswith("prime brut"):
        cellule_ancre(ws, r + 6, col).value = texte_brut(net, rec, params)
    else:
        rapport["anomalies"].append(
            f"{ws.title} ! {bloc['nom']} : ligne « prime brut » inattendue "
            f"(« {existant[:40]} ») — non modifiée")
    return arrondir(net)


# ---------------------------------------------------------------------- main

def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass
    config = lire_config()
    params = config["params"]

    chemin_validation, suffixe = trouver_validation()
    print(f"[i] Fichier de validation : {chemin_validation.name}")
    enregistrements = lire_validation(chemin_validation)

    nom_mois = None
    m = re.match(r"(\d{4})-(\d{2})", suffixe)
    if m:
        nom_mois = MOIS_FR.get(int(m.group(2)))

    chemin_modele = trouver_modele()
    print(f"[i] Classeur de paie : {chemin_modele.name}")
    wb = openpyxl.load_workbook(chemin_modele)

    rapport = {"remplis": [], "sans_donnees": [], "ignores": [],
               "freelance": [], "anomalies": [], "approximatifs": []}

    for zone_cfg in config["zones"]:
        recs_zone = [rec for rec in enregistrements
                     if normaliser(rec["zone"]) == normaliser(zone_cfg["zone"])]
        if not recs_zone:
            continue
        for nom_onglet in zone_cfg["onglets"]:
            if nom_onglet not in wb.sheetnames:
                rapport["anomalies"].append(
                    f"Onglet « {nom_onglet} » introuvable dans le classeur de paie")
                continue
            ws = wb[nom_onglet]
            for bloc in detecter_blocs(ws):
                rec, methode = apparier(bloc["nom"], recs_zone, config["alias"])
                if rec is None:
                    rapport["sans_donnees"].append(
                        f"{nom_onglet} ! « {bloc['nom']} » : {methode}")
                    continue
                if rec["prime"] <= 0:
                    rapport["ignores"].append(
                        f"{nom_onglet} ! {bloc['nom']} : prime vide ou 0 dans "
                        "la validation — bloc non modifié")
                    rec["utilise"] = True
                    continue
                net = remplir_bloc(ws, bloc, rec, params, nom_mois, rapport)
                rec["utilise"] = True
                rapport["remplis"].append(
                    f"{nom_onglet} ! {bloc['nom']} -> {rec['nom']} "
                    f"{rec['prenom']} : prime nette {fmt_fr(net)}")
                if methode == "approximatif":
                    rapport["approximatifs"].append(
                        f"{nom_onglet} ! « {bloc['nom']} » apparié à "
                        f"{rec['nom']} {rec['prenom']} — à confirmer, puis "
                        "ajoutez un alias dans config.xlsx")

    non_utilises = [rec for rec in enregistrements if not rec["utilise"]]

    DOSSIER_SORTIE.mkdir(exist_ok=True)
    chemin_sortie = DOSSIER_SORTIE / f"工资_{suffixe}_rempli.xlsx"
    wb.save(chemin_sortie)

    chemin_rapport = DOSSIER_SORTIE / f"rapport_{suffixe}.txt"
    with open(chemin_rapport, "w", encoding="utf-8-sig") as fichier:
        def section(titre, lignes, vide="(aucun)"):
            fichier.write(f"=== {titre} ===\n")
            for ligne in lignes or [vide]:
                fichier.write(f"  {ligne}\n")
            fichier.write("\n")

        fichier.write(f"Rapport de remplissage — {suffixe}\n")
        fichier.write(f"Validation : {chemin_validation.name}\n")
        fichier.write(f"Classeur généré : {chemin_sortie.name}\n\n")
        section(f"Blocs remplis ({len(rapport['remplis'])})", rapport["remplis"])
        section("À VÉRIFIER : appariements approximatifs",
                rapport["approximatifs"])
        section("À VÉRIFIER : blocs freelance (ligne facture non touchée)",
                rapport["freelance"])
        section("À VÉRIFIER : blocs sans correspondance (départ ? autre zone ? "
                "alias manquant ?)", rapport["sans_donnees"])
        section("Blocs non modifiés (prime vide ou 0)", rapport["ignores"])
        section("Employés de la validation sans bloc dans le classeur "
                "(nouveaux arrivants -> créer le bloc à la main)",
                [f"{r['zone']} : {r['nom']} {r['prenom']}" for r in non_utilises])
        section("Anomalies", rapport["anomalies"])

    print()
    print(f"[OK] {len(rapport['remplis'])} bloc(s) rempli(s).")
    for cle, libelle in (("approximatifs", "appariement(s) approximatif(s)"),
                         ("freelance", "bloc(s) freelance à vérifier"),
                         ("sans_donnees", "bloc(s) sans correspondance"),
                         ("ignores", "bloc(s) sans prime"),
                         ("anomalies", "anomalie(s)")):
        if rapport[cle]:
            print(f"     {len(rapport[cle])} {libelle}")
    if non_utilises:
        print(f"     {len(non_utilises)} employé(s) sans bloc dans le classeur")
    print()
    print(f"     Classeur rempli : {chemin_sortie}")
    print(f"     Rapport détaillé : {chemin_rapport}")
    print()
    print("L'original du dossier modele\\ n'a pas été modifié.")


if __name__ == "__main__":
    main()
