# Décompensation du butane et aide sociale directe au Maroc

Projet du cours de modèles d'équilibre général calculable (INSEA, Pr. Nouzha Zaoujal).
Auteurs : Sidi Abdoullah Lalla, Yahya Mohamed Yahya, Sidi Mohamed Mohamed. Novembre 2026.

## Contenu du dossier

| Élément | Contenu |
|---|---|
| `Rapport_MEGC_Decompensation_butane_ASD_Lalla_Yahya_Mohamed.pdf` | Rapport du projet. |
| `MCS_Maroc_2023_desagregee.xlsx` | MCS du Maroc 2023 utilisée par le modèle (feuille `MCS_2023`) : 12 produits, 10 branches, 4 groupes de ménages (HR40, HR60, HU40, HU60) et ISBL, en millions de DH. La ligne 53 donne les totaux en colonne, la colonne AX les totaux en ligne et la ligne 54 l'écart, qui est nul. |
| `code_python/` | Code Python (GAMSPy) et données d'entrée nécessaires pour refaire tous les résultats du rapport. |

## Le code

`code_python/code/` :

| Fichier | Rôle |
|---|---|
| `exter.py` | Modèle PEP-1-1 v2.1 (EXTER), traduit de GAMS en GAMSPy, avec l'aide sociale directe (équation EQASD, EQ35, EQ48 et EQ50 modifiées). |
| `donnees.py` | Lecture de la MCS et des paramètres (remplace les appels GDXXRW). |
| `etape1_construire_mcs.py` | Conversion de la MCS au format PEP (`sorties/MCS_PEP_2023_v2.xlsx`). |
| `etape2_verifier_mcs.py` | 14 tests de la MCS et du modèle (annexe A du rapport). |
| `etape3_estimer_elasticites.py` | Élasticités-revenu par groupe (courbes d'Engel sur l'ENNVM 2022/2023). |
| `etape4_scenarios.py` | Scénarios S1 à S5 et S4_perte (`sorties/resultats_scenarios.xlsx`). |
| `etape5_sensibilite.py` | Variantes C1 à C5 (`sorties/sensibilite.xlsx`). |
| `etape6_figures.py` | Figures (`sorties/figures/`). |
| `outils_simulation.py` | Outils communs aux étapes 4 et 5 : résolution, contrôles, recalibration du LES, variation équivalente. |
| `construire_mcs.py`, `chemins.py` | Hypothèses de construction de la MCS ; chemins du projet. |
| `executer_tout.py` | Enchaîne les étapes 1 à 6 puis `exter.py`. |

`code_python/donnees/` contient les données sources (MCS 2023 du HCP, tabulations de l'ENNVM 2022/2023, clés de répartition). Les scripts ne les modifient pas.

## Exécution

Avec Python 3.12 :

```
cd code_python
python -m pip install -r requirements.txt
gamspy install license <licence académique GAMSPy>
python code/executer_tout.py
```

L'exécution complète prend environ 15 minutes. Les classeurs de résultats, les figures et le journal de chaque étape sont écrits dans `code_python/sorties/`. Le dossier `sorties/` fourni contient déjà le résultat d'une exécution.
