# -*- coding: utf-8 -*-
"""Interface graphique : guide pas à pas le calcul des primes de fin de mois.
Lancée par Outil_Primes.bat — pensée pour un usage sans aucune connaissance
informatique : bandeau « prochaine action », étapes numérotées, aide intégrée."""

import os
import queue
import threading
import tkinter as tk
import traceback
from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime
from tkinter import messagebox, ttk

import etape1_calculer
import etape2_remplir
from commun import DOSSIER_MODELE, DOSSIER_RACINE, DOSSIER_SORTIE, DOSSIER_SOURCES

VERT, ROUGE, GRIS = "#1a7d1a", "#b00020", "#555555"
BLEU_ACTION, BLEU_SOMBRE, BLEU_DESACTIVE = "#1f6feb", "#1857b8", "#a9c4ee"

# état du processus -> (texte du bandeau, fond, texte)
BANNIERES = {
    "fichiers": ("Commencez : déposez les fichiers du mois (étape 1).",
                 "#e8f0fe", "#1a4f9c"),
    "calculer": ("Fichiers en place. Cliquez sur « Calculer les primes » "
                 "(étape 2).", "#e8f0fe", "#1a4f9c"),
    "verifier": ("Vérifiez le fichier dans Excel (étape 3), puis cliquez sur "
                 "« Remplir le classeur de paie » (étape 4).",
                 "#fff4e0", "#8a5a00"),
    "fini": ("Terminé ! Le classeur rempli et le rapport sont disponibles "
             "(étape 4).", "#e6f4e6", "#1a7d1a"),
    "travail": ("Travail en cours, patientez...", "#ececec", "#333333"),
}

AIDE = [
    ("Le bandeau de couleur (en haut)",
     "Il vous dit à tout moment quelle est la prochaine action à faire. "
     "Bleu : une action est attendue. Orange : vérification dans Excel. "
     "Vert : le mois est terminé."),
    ("Étape 1 — « Ouvrir le dossier des plannings »",
     "Ouvre le dossier « sources » dans l'explorateur Windows. Déposez-y, "
     "chaque mois, les fichiers Excel exportés du logiciel de planning (un "
     "fichier par restaurant/zone) et retirez ceux du mois précédent. Le "
     "voyant à côté du bouton indique combien de fichiers sont prêts."),
    ("Étape 1 — « Ouvrir le dossier du classeur de paie »",
     "Ouvre le dossier « modele ». Déposez-y UNE copie du classeur de paie "
     "du mois (le fichier 工资...). Ce fichier ne sera jamais modifié : "
     "l'outil travaille toujours sur une copie. Le voyant doit être vert "
     "(exactement un fichier)."),
    ("Étape 2 — « Calculer les primes »",
     "Lit tous les plannings déposés et calcule une proposition de prime "
     "pour chaque employé : temps plein (39 h/semaine) = prime moins "
     "prime/22 × jours d'absence ; temps partiel = prime/22 × jours "
     "travaillés (pré-rempli automatiquement). Crée le fichier de "
     "vérification dans le dossier « sortie ». Vous pouvez relancer ce "
     "calcul autant de fois que nécessaire, mais attention : le fichier de "
     "vérification est alors refait à neuf et vos corrections manuelles "
     "précédentes sont perdues."),
    ("Étape 3 — « Ouvrir le fichier de vérification (Excel) »",
     "Ouvre dans Excel le fichier créé à l'étape 2. Seules les cases JAUNES "
     "sont à corriger si besoin : Prime (€), Jours absents, Jours payés "
     "(prorata), Jours fériés, Jours CP (congés payés, toujours à saisir à "
     "la main). La colonne « Prime nette (aperçu) » se recalcule toute "
     "seule pendant que vous corrigez. Regardez en priorité les lignes qui "
     "ont une Alerte. Quand c'est bon : enregistrez (Ctrl+S) et FERMEZ "
     "Excel avant de passer à l'étape 4."),
    ("Étape 4 — « Remplir le classeur de paie »",
     "Relit le fichier de vérification (avec vos corrections) et écrit pour "
     "chaque employé retrouvé dans le classeur de paie : ses heures, sa "
     "prime nette, la formule en texte (ex. prime 250 - 250/22*0,5) et la "
     "ligne « prime brut ... + jf + cp ». Le résultat est une COPIE créée "
     "dans le dossier « sortie » — l'original du dossier « modele » n'est "
     "jamais touché. Un rapport est produit en même temps."),
    ("Étape 4 — « Ouvrir le classeur rempli »",
     "Ouvre dans Excel la copie remplie (工资_AAAA-MM_rempli.xlsx) créée à "
     "l'étape 4. C'est ce fichier qu'il faut transmettre/utiliser pour la "
     "paie, après lecture du rapport."),
    ("Étape 4 — « Ouvrir le rapport »",
     "Ouvre le compte-rendu du remplissage : la liste des employés remplis "
     "et surtout TOUT ce qui demande un œil humain — employés du planning "
     "sans fiche dans le classeur (nouveaux arrivants : créer leur bloc à "
     "la main), fiches sans données (départ ou autre zone), blocs freelance "
     "(自由职业, leur ligne du bas n'est pas touchée). À lire à chaque fois."),
    ("La zone « Messages » (en bas)",
     "Affiche le détail de la dernière opération (fichiers lus, nombre "
     "d'employés, alertes...). En cas de problème, c'est ici que se trouve "
     "l'explication — montrez-la à la personne qui vous aide."),
]


def _xlsx(dossier):
    if not dossier.exists():
        return []
    return [f for f in dossier.glob("*.xlsx") if not f.name.startswith("~$")]


def _plus_recent(motif):
    if not DOSSIER_SORTIE.exists():
        return None
    fichiers = [f for f in DOSSIER_SORTIE.glob(motif)
                if not f.name.startswith("~$")]
    return max(fichiers, key=lambda f: f.stat().st_mtime) if fichiers else None


def _date_fichier(fichier):
    return datetime.fromtimestamp(fichier.stat().st_mtime).strftime(
        "%d/%m/%Y à %H:%M")


class _Redirecteur:
    """Reçoit les print() d'une étape et les renvoie, ligne par ligne, vers
    la file de messages de l'interface."""

    def __init__(self, file_attente):
        self.file_attente = file_attente
        self.reste = ""

    def write(self, texte):
        self.reste += texte
        while "\n" in self.reste:
            ligne, self.reste = self.reste.split("\n", 1)
            self.file_attente.put(("log", ligne.rstrip()))
        return len(texte)

    def flush(self):
        pass

    def terminer(self):
        if self.reste.strip():
            self.file_attente.put(("log", self.reste.rstrip()))
        self.reste = ""


class Application(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Calcul des primes de fin de mois")
        self.resizable(False, False)
        for dossier in (DOSSIER_SOURCES, DOSSIER_MODELE, DOSSIER_SORTIE):
            dossier.mkdir(exist_ok=True)
        self.file_attente = queue.Queue()
        self.en_cours = False
        self.boutons_ttk, self.boutons_action = [], []
        self._construire()
        self._rafraichir()
        self.after(150, self._traiter_messages)
        self.after(2000, self._tic)

    # ------------------------------------------------------------ création

    def _bouton(self, parent, texte, commande):
        bouton = ttk.Button(parent, text=texte, command=commande)
        self.boutons_ttk.append(bouton)
        return bouton

    def _bouton_action(self, parent, texte, commande):
        bouton = tk.Button(parent, text=texte, command=commande,
                           font=("Segoe UI", 11, "bold"), bg=BLEU_ACTION,
                           fg="white", activebackground=BLEU_SOMBRE,
                           activeforeground="white", relief="flat",
                           cursor="hand2", pady=8)
        self.boutons_action.append(bouton)
        return bouton

    def _legende(self, parent, texte):
        tk.Label(parent, text=texte, font=("Segoe UI", 9), fg=GRIS,
                 justify="left", anchor="w").pack(fill="x", pady=(1, 0))

    def _section(self, parent, titre):
        cadre = ttk.LabelFrame(parent, text=titre, padding=(10, 6))
        cadre.pack(fill="x", pady=(0, 7))
        return cadre

    def _construire(self):
        style = ttk.Style(self)
        style.configure("TButton", font=("Segoe UI", 10), padding=(8, 4))
        style.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"))

        contenu = ttk.Frame(self, padding=12)
        contenu.pack(fill="both", expand=True)

        entete = ttk.Frame(contenu)
        entete.pack(fill="x", pady=(0, 6))
        tk.Label(entete, text="Calcul des primes de fin de mois",
                 font=("Segoe UI", 14, "bold")).pack(side="left")
        ttk.Button(entete, text="Aide ?", command=self._aide,
                   ).pack(side="right")

        self.banniere = tk.Label(contenu, font=("Segoe UI", 10, "bold"),
                                 anchor="w", padx=10, pady=7)
        self.banniere.pack(fill="x", pady=(0, 8))

        # --- étape 1
        cadre = self._section(contenu, "Étape 1 — Déposer les fichiers du mois")
        ligne = ttk.Frame(cadre)
        ligne.pack(fill="x")
        self._bouton(ligne, "Ouvrir le dossier des plannings",
                     lambda: os.startfile(DOSSIER_SOURCES)
                     ).pack(side="left", fill="x", expand=True)
        self.etat_sources = tk.Label(ligne, font=("Segoe UI", 10), width=24,
                                     anchor="w")
        self.etat_sources.pack(side="left", padx=(10, 0))
        self._legende(cadre, "Les fichiers Excel du planning, un par "
                      "restaurant. Retirez ceux du mois précédent.")
        ligne = ttk.Frame(cadre)
        ligne.pack(fill="x", pady=(6, 0))
        self._bouton(ligne, "Ouvrir le dossier du classeur de paie",
                     lambda: os.startfile(DOSSIER_MODELE)
                     ).pack(side="left", fill="x", expand=True)
        self.etat_modele = tk.Label(ligne, font=("Segoe UI", 10), width=24,
                                    anchor="w")
        self.etat_modele.pack(side="left", padx=(10, 0))
        self._legende(cadre, "Le classeur 工资 du mois (un seul fichier). "
                      "Il ne sera jamais modifié.")

        # --- étape 2
        cadre = self._section(contenu, "Étape 2 — Calculer")
        self._bouton_action(cadre, "Calculer les primes",
                            self._calculer).pack(fill="x")
        self._legende(cadre, "Lit les plannings et prépare le fichier de "
                      "vérification (rien d'autre n'est modifié).")
        self.info_calcul = tk.Label(cadre, font=("Segoe UI", 9), fg=GRIS,
                                    anchor="w")
        self.info_calcul.pack(fill="x")

        # --- étape 3
        cadre = self._section(contenu, "Étape 3 — Vérifier dans Excel")
        self._bouton(cadre, "Ouvrir le fichier de vérification (Excel)",
                     self._ouvrir_validation).pack(fill="x")
        self._legende(cadre, "Corrigez uniquement les cases JAUNES si besoin, "
                      "enregistrez (Ctrl+S), puis fermez Excel.")

        # --- étape 4
        cadre = self._section(contenu, "Étape 4 — Remplir le classeur de paie")
        self._bouton_action(cadre, "Remplir le classeur de paie",
                            self._remplir).pack(fill="x")
        self._legende(cadre, "Écrit les primes dans une COPIE du classeur "
                      "(dossier « sortie ») et produit un rapport.")
        self.info_rempli = tk.Label(cadre, font=("Segoe UI", 9), fg=GRIS,
                                    anchor="w")
        self.info_rempli.pack(fill="x")
        ligne = ttk.Frame(cadre)
        ligne.pack(fill="x", pady=(4, 0))
        self._bouton(ligne, "Ouvrir le classeur rempli",
                     lambda: self._ouvrir_sortie(
                         "工资_*_rempli.xlsx", "Aucun classeur rempli pour "
                         "l'instant — faites d'abord l'étape 4.")
                     ).pack(side="left", expand=True, fill="x", padx=(0, 4))
        self._bouton(ligne, "Ouvrir le rapport",
                     lambda: self._ouvrir_sortie(
                         "rapport_*.txt", "Aucun rapport pour l'instant — "
                         "faites d'abord l'étape 4.")
                     ).pack(side="left", expand=True, fill="x", padx=(4, 0))

        # --- progression + messages
        self.barre = ttk.Progressbar(contenu, mode="indeterminate")
        self.journal = tk.Text(contenu, height=8, width=78, state="disabled",
                               font=("Consolas", 9), bg="#f5f5f5",
                               relief="solid", borderwidth=1)
        self.journal.pack(fill="both", pady=(2, 0))
        self.journal.tag_configure("erreur", foreground=ROUGE)
        self._log("Bienvenue ! Suivez les étapes 1 à 4, le bandeau du haut "
                  "vous guide. Bouton « Aide ? » pour le détail.")

    # ------------------------------------------------------------- état

    def _etat_processus(self):
        if self.en_cours:
            return "travail"
        validation = _plus_recent("validation_*.xlsx")
        rempli = _plus_recent("工资_*_rempli.xlsx")
        if not _xlsx(DOSSIER_SOURCES) or len(_xlsx(DOSSIER_MODELE)) != 1:
            return "fichiers"
        if validation is None:
            return "calculer"
        if rempli and rempli.stat().st_mtime >= validation.stat().st_mtime:
            return "fini"
        return "verifier"

    def _rafraichir(self):
        nb = len(_xlsx(DOSSIER_SOURCES))
        if nb:
            self.etat_sources.config(text=f"✔ {nb} fichier(s) prêt(s)", fg=VERT)
        else:
            self.etat_sources.config(text="✘ aucun fichier", fg=ROUGE)
        nb = len(_xlsx(DOSSIER_MODELE))
        if nb == 1:
            self.etat_modele.config(text="✔ OK", fg=VERT)
        elif nb == 0:
            self.etat_modele.config(text="✘ aucun fichier", fg=ROUGE)
        else:
            self.etat_modele.config(text=f"✘ {nb} fichiers — n'en garder "
                                    "qu'un", fg=ROUGE)

        validation = _plus_recent("validation_*.xlsx")
        self.info_calcul.config(
            text=("Dernier calcul : " + _date_fichier(validation))
            if validation else "Aucun calcul pour l'instant.")
        rempli = _plus_recent("工资_*_rempli.xlsx")
        self.info_rempli.config(
            text=("Dernier classeur rempli : " + _date_fichier(rempli))
            if rempli else "Aucun classeur rempli pour l'instant.")

        texte, fond, couleur = BANNIERES[self._etat_processus()]
        self.banniere.config(text=texte, bg=fond, fg=couleur)

    def _tic(self):
        if not self.en_cours:
            self._rafraichir()
        self.after(2000, self._tic)

    # ------------------------------------------------------------- helpers

    def _log(self, texte, erreur=False):
        self.journal.configure(state="normal")
        self.journal.insert("end", texte + "\n", ("erreur",) if erreur else ())
        self.journal.see("end")
        self.journal.configure(state="disabled")

    def _activer_boutons(self, actif):
        for bouton in self.boutons_ttk:
            bouton.state(["!disabled"] if actif else ["disabled"])
        for bouton in self.boutons_action:
            bouton.config(state="normal" if actif else "disabled",
                          bg=BLEU_ACTION if actif else BLEU_DESACTIVE)

    def _ouvrir_sortie(self, motif, message_absent):
        fichier = _plus_recent(motif)
        if fichier:
            os.startfile(fichier)
        else:
            messagebox.showwarning("Pas encore disponible", message_absent)

    # ------------------------------------------------------------- actions

    def _calculer(self):
        if not _xlsx(DOSSIER_SOURCES):
            messagebox.showwarning(
                "Dossier des plannings vide",
                "Déposez d'abord les plannings du mois dans le dossier des "
                "plannings (étape 1), puis recommencez.")
            return
        if _plus_recent("validation_*.xlsx") and not messagebox.askyesno(
                "Recommencer le calcul ?",
                "Un fichier de vérification existe déjà.\n\n"
                "Relancer le calcul va le refaire à neuf : les corrections "
                "que vous y avez peut-être faites seront perdues.\n\n"
                "Continuer ?"):
            return
        self._lancer(etape1_calculer, "Calcul des primes",
                     self._apres_calcul)

    def _ouvrir_validation(self):
        fichier = _plus_recent("validation_*.xlsx")
        if fichier:
            os.startfile(fichier)
        else:
            messagebox.showwarning(
                "Pas encore calculé",
                "Cliquez d'abord sur « Calculer les primes » (étape 2).")

    def _remplir(self):
        if not _plus_recent("validation_*.xlsx"):
            messagebox.showwarning(
                "Pas encore calculé",
                "Cliquez d'abord sur « Calculer les primes » (étape 2).")
            return
        if len(_xlsx(DOSSIER_MODELE)) != 1:
            messagebox.showwarning(
                "Classeur de paie",
                "Le dossier du classeur de paie (étape 1) doit contenir "
                "exactement un fichier Excel.")
            return
        if not messagebox.askyesno(
                "Avant de remplir",
                "Avez-vous enregistré (Ctrl+S) et fermé le fichier de "
                "vérification dans Excel ?\n\n"
                "Oui : remplir le classeur de paie maintenant.\n"
                "Non : retournez l'enregistrer d'abord."):
            return
        self._lancer(etape2_remplir, "Remplissage du classeur de paie",
                     self._apres_remplissage)

    def _apres_calcul(self):
        if messagebox.askyesno(
                "Calcul terminé ✔",
                "Les primes sont calculées.\n\n"
                "Ouvrir maintenant le fichier de vérification dans Excel ?\n\n"
                "Dans Excel : corrigez les cases jaunes si besoin, "
                "enregistrez (Ctrl+S), fermez, puis revenez ici pour "
                "l'étape 4."):
            self._ouvrir_validation()

    def _apres_remplissage(self):
        if messagebox.askyesno(
                "Classeur rempli ✔",
                "Le classeur de paie est rempli.\n"
                "(C'est une copie dans le dossier « sortie » — l'original "
                "n'a pas été touché.)\n\n"
                "Ouvrir le rapport pour voir ce qui reste à vérifier ?"):
            self._ouvrir_sortie("rapport_*.txt", "Rapport introuvable.")

    def _aide(self):
        fenetre = tk.Toplevel(self)
        fenetre.title("Aide — à quoi sert chaque bouton")
        fenetre.transient(self)
        texte = tk.Text(fenetre, wrap="word", width=86, height=34,
                        font=("Segoe UI", 10), padx=14, pady=10)
        defilement = ttk.Scrollbar(fenetre, command=texte.yview)
        texte.configure(yscrollcommand=defilement.set)
        texte.tag_configure("titre", font=("Segoe UI", 11, "bold"),
                            spacing1=12, spacing3=3, foreground="#1a4f9c")
        for titre, corps in AIDE:
            texte.insert("end", titre + "\n", "titre")
            texte.insert("end", corps + "\n")
        texte.configure(state="disabled")
        texte.pack(side="left", fill="both", expand=True)
        defilement.pack(side="right", fill="y")

    # ----------------------------------------------------------- exécution

    def _lancer(self, module, titre, apres):
        if self.en_cours:
            return
        self.en_cours = True
        self._activer_boutons(False)
        self.banniere.config(text=BANNIERES["travail"][0],
                             bg=BANNIERES["travail"][1],
                             fg=BANNIERES["travail"][2])
        self.barre.pack(fill="x", pady=(0, 4), before=self.journal)
        self.barre.start(12)
        self._log(f"--- {titre}... ---")
        threading.Thread(target=self._executer,
                         args=(module, apres), daemon=True).start()

    def _executer(self, module, apres):
        # exécution en interne (pas de sous-processus : indispensable une
        # fois empaqueté en .exe, où Python n'existe plus sur le poste)
        redirecteur = _Redirecteur(self.file_attente)
        code = 0
        try:
            with redirect_stdout(redirecteur), redirect_stderr(redirecteur):
                module.main()
        except SystemExit as sortie:
            code = sortie.code if isinstance(sortie.code, int) else 1
        except Exception:
            redirecteur.write(traceback.format_exc())
            code = -1
        redirecteur.terminer()
        self.file_attente.put(("fin", (code, apres)))

    def _traiter_messages(self):
        try:
            while True:
                genre, contenu = self.file_attente.get_nowait()
                if genre == "log":
                    self._log(contenu)
                else:
                    code, apres = contenu
                    self.en_cours = False
                    self.barre.stop()
                    self.barre.pack_forget()
                    self._activer_boutons(True)
                    self._rafraichir()
                    if code == 0:
                        if apres:
                            apres()
                    else:
                        self._log("Une erreur est survenue (détails "
                                  "ci-dessus).", erreur=True)
                        messagebox.showerror(
                            "Erreur",
                            "Une erreur est survenue — les détails sont dans "
                            "la zone « Messages » en bas de la fenêtre.")
        except queue.Empty:
            pass
        self.after(150, self._traiter_messages)


def main():
    try:
        Application().mainloop()
    except Exception:
        import traceback
        chemin = DOSSIER_RACINE / "erreur_interface.txt"
        chemin.write_text(traceback.format_exc(), encoding="utf-8")
        try:
            racine = tk.Tk()
            racine.withdraw()
            messagebox.showerror(
                "Erreur", f"Erreur inattendue — détails dans :\n{chemin}")
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
