"""
chemins.py - Tous les chemins du projet, en un seul endroit
==========================================================

Organisation du dossier :

    code_python/
    ├── code/           scripts Python, classés par étape (ce dossier)
    ├── donnees/        sources en lecture seule (jamais modifiées)
    └── sorties/        tout ce que produisent les scripts (classeurs, figures, journaux)

Les chemins sont relatifs à la racine du projet : le dossier peut être copié
n'importe où.
"""

from pathlib import Path

RACINE = Path(__file__).resolve().parent.parent
CODE = RACINE / "code"
DONNEES = RACINE / "donnees"
SORTIES = RACINE / "sorties"
FIGURES = SORTIES / "figures"
JOURNAUX = SORTIES / "journaux"
ARCHIVES = RACINE / "archives"

# --- Sources (lecture seule) -------------------------------------------------
CLASSEUR_SOURCE = DONNEES / "MCS2023_finale_BUT_U99.xlsx"   # MCS 2023 avec BUT et U99 traité
MCS_V1 = DONNEES / "MCS_PEP_2023.xlsx"                      # MCS PEP v1 (un ménage)
REPRO = DONNEES / "Reproduction_MCS_finale"                  # dossier de construction de la MCS source
CSV_CONTROLE = REPRO / "calcul" / "results" / "MCS_agg12.csv"
JSON_S14 = REPRO / "calcul" / "data" / "reference_s14.json"
PROFILS_ENNVM = REPRO / "calcul" / "data" / "profils_ennvm.json"
MICRO_ENNVM = REPRO / "phase_S14" / "data" / "micro_aggregates.csv"
CLES_S14 = REPRO / "phase_S14" / "data" / "ENNVM_Consommation_Cles_S14.xlsx"
TABULATION_ENNVM = REPRO / "donnees_originales" / "ENNVM_2022_2023_tabulation.xlsx"

# --- Sorties -------------------------------------------------------------------
MCS_V2 = SORTIES / "MCS_PEP_2023_v2.xlsx"                    # données du modèle (étapes 1 à 3)
TEST_CHOC = SORTIES / "test_choc_v2.xlsx"                    # étape 2, test C13
RESULTATS_SCENARIOS = SORTIES / "resultats_scenarios.xlsx"   # étape 4
SENSIBILITE = SORTIES / "sensibilite.xlsx"                   # étape 5
DOSSIER_C4 = SORTIES / "sensibilite_C4"                      # étape 5, MCS de la variante C4
RESULTATS_EXTER = SORTIES / "resultats.xlsx"                 # python code/exter.py
ARCHIVE_AVANT_ETA = ARCHIVES / "avant_elasticites_ENNVM" / "resultats_scenarios.xlsx"
# Résultats calculés avec l'ASD encore imposée (avant la modification de EQ35 et EQ48)
ARCHIVE_AVANT_EXONERATION = ARCHIVES / "avant_exoneration_ASD" / "sorties" / "resultats_scenarios.xlsx"


def creer_dossiers():
    for d in (SORTIES, FIGURES, JOURNAUX):
        d.mkdir(parents=True, exist_ok=True)
