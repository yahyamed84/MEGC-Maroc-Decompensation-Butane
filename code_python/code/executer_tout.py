"""
executer_tout.py - Enchaîne toutes les étapes du projet, dans l'ordre
=====================================================================

    1  etape1_construire_mcs.py       MCS PEP 4D                (sorties/MCS_PEP_2023_v2.xlsx)
    2  etape2_verifier_mcs.py         14 tests de la MCS et du modèle
    3  etape3_estimer_elasticites.py  élasticités-revenu ENNVM dans PAR
    4  etape4_scenarios.py            scénarios S1 à S5, S4_perte (sorties/resultats_scenarios.xlsx)
    5  etape5_sensibilite.py          variantes C1 à C5         (sorties/sensibilite.xlsx)
    6  etape6_figures.py              7 figures                 (sorties/figures/)
    +  exter.py                       calibration et scénario S4 (sorties/resultats.xlsx)

Chaque étape tourne dans un processus séparé (un modèle par processus) ; son
journal est écrit dans sorties/journaux/. La chaîne s'arrête à la première
étape en échec.

Exécution : python code/executer_tout.py      (environ 15 minutes)
"""

import os
import subprocess
import sys
import time

import chemins

ETAPES = [
    ("etape1_construire_mcs.py", "Construction de la MCS PEP 4D"),
    ("etape2_verifier_mcs.py", "14 tests de la MCS et du modèle"),
    ("etape3_estimer_elasticites.py", "Élasticités-revenu ENNVM"),
    ("etape4_scenarios.py", "Scénarios S1 à S5 et S4_perte"),
    ("etape5_sensibilite.py", "Variantes de sensibilité C1 à C5"),
    ("etape6_figures.py", "Figures"),
    ("exter.py", "Modèle seul : calibration et scénario S4"),
]


def executer(script, titre):
    """Lance un script de code/ ; renvoie (code de retour, durée, journal)."""
    journal = chemins.JOURNAUX / (script.replace(".py", ".log"))
    debut = time.time()
    with open(journal, "w", encoding="utf-8") as f:
        p = subprocess.run([sys.executable, str(chemins.CODE / script)], cwd=chemins.CODE, stdout=f,
                           stderr=subprocess.STDOUT, env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    return p.returncode, time.time() - debut, journal


def main(etapes=ETAPES):
    chemins.creer_dossiers()
    for script, titre in etapes:
        code, duree, journal = executer(script, titre)
        print(f"{'OK   ' if code == 0 else 'ÉCHEC'} {script:32s} {titre:42s} {duree:5.0f} s   "
              f"journal : {journal.relative_to(chemins.RACINE)}")
        if code != 0:
            print("\n".join(journal.read_text(encoding="utf-8").splitlines()[-15:]))
            sys.exit(code)


if __name__ == "__main__":
    main()
