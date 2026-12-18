# Décompensation du butane et aide sociale directe au Maroc

**Modélisation en équilibre général calculable (MEGC) sur la MCS du Maroc 2023**

Projet académique réalisé à l'**Institut National de Statistique et d'Économie Appliquée (INSEA)** dans le cadre du cours de modèles d'équilibre général calculable.


[Rapport complet](Rapport_MEGC_Decompensation_butane_ASD.pdf) · [Présentation](presentation_MEGC_butane_intuitions.pdf) · [MCS désagrégée](MCS_Maroc_2023_desagregee.xlsx)

---

## 1. Contexte et objectif

La subvention du gaz butane représente une dépense publique importante au Maroc. En 2023, année de référence du modèle, elle s'élevait à 16 737 millions de dirhams (MDH), pour un prix de 40 DH par bonbonne de 12 kg.

Ce projet évalue les effets d'une réduction ou d'une suppression de cette subvention et du redéploiement des économies budgétaires vers l'aide sociale directe (ASD).

**Problématique :** comment réformer la subvention du butane tout en conciliant équilibre budgétaire, protection du pouvoir d'achat et efficacité économique ?

L'analyse porte sur :

- Les effets macroéconomiques de la réforme.
- Les impacts sur la production sectorielle.
- Les conséquences distributives sur les ménages.
- Les effets sur les finances publiques.
- L'évaluation comparative des mécanismes de compensation.

## 2. Approche méthodologique

Le modèle repose sur le cadre PEP-1-1 (EXTER), traduit de GAMS en Python avec GAMSPy et étendu pour intégrer un mécanisme d'aide sociale directe à budget neutre.

| Étape | Méthode |
|---|---|
| Construction des données | Désagrégation de la matrice de comptabilité sociale (MCS) du Maroc 2023, isolement du butane et retraitement de la correction territoriale U99 |
| Calibration | Calibration des paramètres structurels du MEGC |
| Estimation économétrique | Estimation des élasticités-revenu par groupe de ménages à partir des courbes d'Engel |
| Modélisation | Adaptation du modèle PEP-1-1 et intégration de l'ASD |
| Validation | 14 tests de cohérence de la MCS et du modèle |
| Simulation | Évaluation de six scénarios de politique publique |
| Robustesse | Analyses de sensibilité aux paramètres et hypothèses structurelles |

### Désagrégation des ménages

La MCS comprend 12 produits, 10 branches d'activité, quatre groupes de ménages et les institutions sans but lucratif (ISBL).

| Groupe | Définition |
|---|---|
| HR40 | 40 % des ménages les plus modestes du milieu rural |
| HR60 | 60 % restants du milieu rural |
| HU40 | 40 % des ménages les plus modestes du milieu urbain |
| HU60 | 60 % restants du milieu urbain |

### Sources de données

- Matrice de comptabilité sociale du Maroc 2023 — Haut-Commissariat au Plan (HCP).
- Enquête nationale sur le niveau de vie des ménages (ENNVM 2022/2023).
- Données et clés de répartition documentées dans le rapport et le dossier de reproduction de la MCS.

## 3. Scénarios de simulation

| Scénario | Prix cible du butane | Politique de compensation |
|---|---:|---|
| S1 | 50 DH | Aucune compensation |
| S2 | 70 DH | Aucune compensation |
| S3 | 111,5 DH | Suppression intégrale de la subvention |
| S4 | 111,5 DH | ASD ciblée sur HR40 et HU40 |
| S5 | 111,5 DH | ASD uniforme pour tous les ménages |
| S4_perte | 111,5 DH | ASD proportionnelle aux pertes estimées en S3 |

Les prix cibles sont exprimés par bonbonne de 12 kg. Les scénarios avec compensation recyclent les économies budgétaires sous forme de transferts sociaux, en maintenant une neutralité budgétaire nominale dans la configuration centrale.

## 4. Principaux résultats

Les résultats constituent des simulations conditionnelles aux hypothèses du modèle, et non des prévisions observées.

- Sans compensation, la perte annuelle de bien-être se situe entre **1 072 et 1 402 DH par ménage**, selon le groupe.
- Les ménages ruraux modestes enregistrent la perte relative la plus importante, soit **2,45 % de leur consommation de référence**.
- La production agricole diminue de **1,74 %** dans le scénario de suppression intégrale sans compensation.
- L'aide sociale directe compatible avec la neutralité budgétaire atteint **15 427 MDH** dans le scénario S4.
- L'aide ciblée améliore davantage le bien-être des ménages modestes, tandis que l'aide uniforme compense les quatre groupes en moyenne.

### Effets distributifs

Variation équivalente en pourcentage de la consommation de référence :

| Groupe | S4 : ASD ciblée | S5 : ASD uniforme |
|---|---:|---:|
| HR40 | +7,70 % | +0,83 % |
| HR60 | -1,81 % | +0,13 % |
| HU40 | +4,93 % | +0,33 % |
| HU60 | -0,90 % | +0,09 % |

![Variation équivalente des ménages selon les scénarios](code_python/sorties/figures/1_variation_equivalente_menages.png)

Ces résultats mettent en évidence un arbitrage entre redistribution en faveur des ménages modestes et compensation de l'ensemble des groupes.

## 5. Structure du dépôt

```text
MEGC-Maroc-Decompensation-Butane/
│
├── README.md
├── LISEZMOI.md
├── Rapport_MEGC_Decompensation_butane_ASD.pdf
├── presentation_MEGC_butane_intuitions.pdf
├── MCS_Maroc_2023_desagregee.xlsx
│
└── code_python/
    ├── requirements.txt
    │
    ├── code/
    │   ├── chemins.py
    │   ├── construire_mcs.py
    │   ├── donnees.py
    │   ├── exter.py
    │   ├── outils_simulation.py
    │   ├── etape1_construire_mcs.py
    │   ├── etape2_verifier_mcs.py
    │   ├── etape3_estimer_elasticites.py
    │   ├── etape4_scenarios.py
    │   ├── etape5_sensibilite.py
    │   ├── etape6_figures.py
    │   └── executer_tout.py
    │
    ├── donnees/
    │   └── Reproduction_MCS_finale/
    │
    └── sorties/
        ├── figures/
        ├── journaux/
        ├── resultats.xlsx
        ├── resultats_scenarios.xlsx
        └── sensibilite.xlsx
```

## 6. Technologies utilisées

- Python 3.12
- GAMSPy
- GAMS
- NumPy
- Pandas
- Matplotlib
- OpenPyXL
- Jupyter

## 7. Installation et reproduction des résultats

### Cloner le dépôt

```bash
git clone https://github.com/yahyamed84/MEGC-Maroc-Decompensation-Butane.git
cd MEGC-Maroc-Decompensation-Butane/code_python
```

### Installer les dépendances

```bash
python -m pip install -r requirements.txt
```

### Configurer la licence GAMSPy

```bash
gamspy install license VOTRE_IDENTIFIANT_DE_LICENCE
```

Une licence compatible avec la résolution du modèle est nécessaire. Ne pas publier ses identifiants de licence.

### Exécuter le projet

```bash
python code/executer_tout.py
```

Le programme exécute automatiquement les étapes suivantes :

1. Construction de la MCS au format PEP.
2. Vérification et validation du modèle.
3. Estimation des élasticités-revenu.
4. Simulation des scénarios.
5. Analyse de sensibilité.
6. Génération des graphiques.
7. Exécution du modèle EXTER.

Les résultats sont sauvegardés dans le dossier `code_python/sorties/`.

Le temps d'exécution documenté est d'environ 15 minutes, selon l'environnement.

## 8. Analyses de sensibilité

La robustesse des conclusions est étudiée à travers plusieurs variantes :

| Variante | Hypothèse étudiée |
|---|---|
| C1 | Paramètre de Frisch et sensibilité de la demande |
| C2 | Neutralité budgétaire réelle |
| C3 | Immobilité sectorielle du capital |
| C4 | Répartition sectorielle de la consommation du butane |
| C5 | Règle alternative de redistribution |

Les principales conclusions distributives restent stables dans les configurations testées.

## 9. Limites et perspectives

- Caractère statique du modèle MEGC.
- Hétérogénéité individuelle non entièrement représentée par les quatre groupes de ménages.
- Estimation des élasticités sur des moyennes de déciles.
- Hypothèses restrictives de substitution énergétique dans l'agriculture.
- Dépendance des effets macroéconomiques aux règles de fermeture du modèle.

Les prolongements envisagés comprennent le couplage avec une microsimulation des ménages, l'intégration de possibilités de substitution énergétique et le développement d'un MEGC dynamique récursif.

## 10. Documentation

- [Rapport académique](Rapport_MEGC_Decompensation_butane_ASD.pdf)
- [Présentation du projet](presentation_MEGC_butane_intuitions.pdf)
- [Matrice de comptabilité sociale désagrégée](MCS_Maroc_2023_desagregee.xlsx)
- [Résultats des simulations](code_python/sorties/resultats_scenarios.xlsx)
- [Analyses de sensibilité](code_python/sorties/sensibilite.xlsx)

---

**Mots-clés :** MEGC, CGE, PEP-1-1, GAMSPy, politique publique, économie appliquée, subventions, aide sociale directe, Maroc, analyse distributive, matrice de comptabilité sociale.
