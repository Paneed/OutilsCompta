# Outil de calcul des primes de fin de mois

Cet outil automatise le calcul des primes et le remplissage du classeur de
paie (`工资_MM-AA.xlsx`), avec une **étape de validation humaine** entre les
deux : l'outil propose, vous corrigez, l'outil remplit.

## Installation (une seule fois par poste)

### Option recommandée — utiliser l'exécutable

Si vous avez reçu le dossier `dist`, il suffit de double-cliquer sur
**`Outil_Primes.exe`**. Aucun Python n'est nécessaire sur ce poste.

Gardez toujours ces éléments dans le même dossier que l'exécutable :
- `config.xlsx` ;
- les dossiers `sources\`, `modele\` et `sortie\`.

### Option développeur — lancer avec Python

1. Installer **Python 3.12 ou plus** : https://www.python.org/downloads/
   - Pendant l'installation, **cocher la case « Add python.exe to PATH »**.
   - (Ou en ligne de commande : `winget install Python.Python.3.12`)
2. C'est tout — la bibliothèque `openpyxl` s'installe automatiquement au
   premier lancement d'un des fichiers `.bat`.

### Construire l'exécutable

Sur un poste avec Python installé, double-cliquer sur **`Construire_EXE.bat`**.
Le script installe les dépendances (`openpyxl`, `pyinstaller`), construit
l'exécutable avec `Outil_Primes.spec`, puis prépare le dossier **`dist\`** :

- `dist\Outil_Primes.exe` — l'application à lancer ;
- `dist\config.xlsx` — configuration copiée depuis la racine si elle existe ;
- `dist\sources\` — déposer ici les plannings du mois ;
- `dist\modele\` — déposer ici le classeur de paie ;
- `dist\sortie\` — résultats générés par l'outil.

Pour distribuer l'outil, copier le dossier **`dist` complet** sur le poste
utilisateur.

## Utilisation chaque fin de mois

**Le plus simple : double-cliquer sur `Outil_Primes.exe`** si vous utilisez
la version construite, ou sur `Outil_Primes.bat` en mode Python — une fenêtre
s'ouvre et guide pas à pas (boutons pour ouvrir les dossiers, puis ① ② ③).
Les fichiers `1_Calculer.bat` et `2_Remplir.bat` font la même chose sans
fenêtre, pour ceux qui préfèrent et qui utilisent la version Python.

### Préparation
1. Déposer dans le dossier **`sources\`** les exports du planning du mois
   (un fichier `.xlsx` par zone/restaurant, ex. `Grand_Boulevard_mai_2026.xlsx`).
   Supprimer les fichiers du mois précédent.
2. Déposer dans le dossier **`modele\`** le classeur de paie du mois
   (une copie du fichier `工资_...xlsx`). **Un seul fichier** dans ce dossier.

### Étape 1 — Calculer
Double-cliquer sur **`1_Calculer.bat`**. L'outil lit les fichiers source,
calcule les primes proposées et crée `sortie\validation_AAAA-MM.xlsx`.

Règles appliquées :
- **temps plein** (volume hebdo = 39 h) : prime nette = `prime − prime/22 ×
  jours absents` (sans absence : prime entière) ; jours absents proposés =
  heures « Absence autorisée » ÷ 8, arrondi au 0,5 ;
- **temps partiel** (volume hebdo < 39 h) : prime au prorata des jours
  travaillés — la colonne « Jours payés (prorata) » est pré-remplie
  automatiquement avec les jours travaillés (`prime/22 × jours`) ;
- les jours fériés et les retards ne sont jamais déduits.

### Étape 2 — Vérifier (à la main)
Ouvrir `sortie\validation_AAAA-MM.xlsx` et corriger les **colonnes jaunes** :

| Colonne | Quand la modifier |
|---|---|
| Prime (€) | si le montant de base décidé diffère du planning |
| Jours absents | si le nombre de jours à déduire est différent du calcul |
| Jours payés (prorata) | pré-rempli pour les temps partiels ; à remplir à la main pour les autres cas (arrivée/départ en cours de mois d'un temps plein) — si rempli, « Jours absents » est ignoré |
| Jours fériés (j) | si les jours fériés pris sont mal détectés |
| Jours CP | jours de congés payés du mois (toujours saisis à la main) |

La colonne « Prime nette (aperçu) » se recalcule en direct. Traiter en
priorité les lignes avec une **Alerte**. Enregistrer et fermer le fichier.

### Étape 3 — Remplir
Double-cliquer sur **`2_Remplir.bat`**. L'outil :
- remplit pour chaque employé : heures, prime nette, formule en texte
  (ex. `prime 250 - 250/22*0,5`) et ligne `prime brut ... [+ Xjf] [+ Xj cp]`
  (brut = net × 1,27) ;
- ne touche jamais aux formules `=SUM(...)`, au salaire de base, ni à la
  ligne facture des blocs freelance (自由职业) ;
- écrit le résultat dans **`sortie\工资_AAAA-MM_rempli.xlsx`**
  (l'original de `modele\` n'est jamais modifié) ;
- produit **`sortie\rapport_AAAA-MM.txt`** : liste des blocs remplis et de
  tout ce qui demande une vérification à la main (employés non trouvés,
  nouveaux arrivants, blocs freelance...).

**Toujours lire le rapport avant d'utiliser le classeur rempli.**

## L'interface en détail — à quoi sert chaque bouton

Le **bandeau de couleur** en haut indique à tout moment la prochaine action :
bleu = une action est attendue, orange = vérification dans Excel en attente,
vert = mois terminé. Les voyants ✔/✘ se mettent à jour automatiquement.

| Bouton | Ce qu'il fait |
|---|---|
| **Ouvrir le dossier des plannings** (étape 1) | Ouvre le dossier `sources` dans l'explorateur. On y dépose les exports du planning du mois (un par restaurant) et on retire ceux du mois précédent. Le voyant indique le nombre de fichiers prêts. |
| **Ouvrir le dossier du classeur de paie** (étape 1) | Ouvre le dossier `modele`. On y dépose UNE copie du classeur 工资 du mois. Ce fichier n'est jamais modifié par l'outil. Le voyant doit être vert (exactement un fichier). |
| **Calculer les primes** (étape 2) | Lit tous les plannings et calcule une proposition de prime par employé (temps plein : déduction des absences ; temps partiel : prorata pré-rempli). Crée le fichier de vérification dans `sortie`. Si un fichier de vérification existe déjà, demande confirmation avant de l'écraser (les corrections manuelles seraient perdues). |
| **Ouvrir le fichier de vérification (Excel)** (étape 3) | Ouvre le fichier créé à l'étape 2. Seules les cases **jaunes** sont à corriger : Prime, Jours absents, Jours payés (prorata), Jours fériés, Jours CP. L'aperçu de la prime nette se recalcule en direct. Enregistrer (Ctrl+S) et fermer Excel avant l'étape 4. |
| **Remplir le classeur de paie** (étape 4) | Demande d'abord confirmation que le fichier de vérification est enregistré et fermé, puis relit les valeurs corrigées et écrit heures, prime nette, formule en texte et ligne « prime brut » dans une **copie** du classeur (`sortie\工资_AAAA-MM_rempli.xlsx`) + produit le rapport. |
| **Ouvrir le classeur rempli** | Ouvre la copie remplie dans Excel — c'est le fichier à utiliser pour la paie, après lecture du rapport. |
| **Ouvrir le rapport** | Ouvre le compte-rendu : blocs remplis et tout ce qui demande un œil humain (nouveaux arrivants sans fiche, fiches sans données, blocs freelance). À lire à chaque fois. |
| **Aide ?** | Affiche ces explications directement dans l'outil. |

La zone **Messages** en bas affiche le détail de la dernière opération ; en
cas d'erreur, l'explication s'y trouve (en rouge).

## Configuration (`config.xlsx`)

Créé automatiquement au premier lancement, modifiable dans Excel :

- **Zones** : fait le lien entre un fichier source et les onglets du classeur
  de paie. Une ligne par zone : nom de la zone, motif du nom de fichier
  (ex. `Grand_Boulevard*`), onglets séparés par `;`.
  *Pour ajouter un restaurant : ajouter une ligne ici, rien d'autre à faire.*
- **Alias** : à compléter quand le rapport signale « aucune correspondance » —
  fait le lien entre le nom écrit dans le classeur de paie (ex. `chen ruting`)
  et le Nom + Prénom du planning (ex. `KARAKAS` / `Ruting`). À faire une
  seule fois par personne.
- **Paramètres** : coefficient brut (1,27), jours de base (22), heures par
  jour (8), seuil d'alerte prorata (18 jours travaillés), volume temps
  plein (39 h/semaine — en dessous, le prorata est pré-rempli).

## Limites connues

- Les **congés payés** ne figurent pas dans les exports du planning : ils se
  saisissent à la main dans la colonne « Jours CP » de la validation.
- Les **nouveaux employés** sans bloc dans le classeur de paie sont listés
  dans le rapport : créer leur bloc à la main (copier un bloc existant).
- Les blocs **freelance** (mention 自由职业) : la prime est remplie d'après la
  colonne « Prime (€) » de la validation (mettre le montant *facture*, ex.
  900 et non 600) ; la ligne du bas n'est pas touchée.
- Si le classeur de paie contient des graphiques ou images, ils ne sont pas
  conservés dans la copie générée (aucun n'a été détecté dans le classeur
  actuel).
