"""
Étape 3 - Élasticités-revenu par groupe de ménages, estimées sur l'ENNVM
========================================================================

Projet MEGC (INSEA), partie B. Remplace, pour les 4 groupes HR40, HR60, HU40 et
HU60, les élasticités-revenu « À VALIDER » de la feuille PAR (valeurs du ménage
unique de la v1) par des élasticités estimées sur les déciles de l'ENNVM
2022-2023. ISBL garde ses valeurs (pas de données d'enquête).

Données (dossier donnees/, voir chemins.py) :
  Reproduction_MCS_finale/phase_S14/data/ENNVM_Consommation_Cles_S14.xlsx
      Deciles_sources  : dépense annuelle moyenne par personne (DH), déciles
                         D1-D10 propres à chaque milieu, par rubrique ENNVM ;
      Raccordement_MCS : correspondance rubriques ENNVM -> produits HCP utilisée
                         par la phase S14 pour les clés de consommation des ménages.
  Reproduction_MCS_finale/donnees_originales/ENNVM_2022_2023_tabulation.xlsx
      tabulation du HCP : contrôle cellule par cellule des déciles extraits.
  Reproduction_MCS_finale/calcul/data/profils_ennvm.json
      moyennes de groupe des rubriques gaz (D04_017) et voyages (D07_013 + D09_009),
      clés de compute_mcs.py pour BUT et TOUR_EXT (contrôle).
  Reproduction_MCS_finale/phase_S14/data/micro_aggregates.csv
      population par décile et milieu (pondération des déciles).
  sorties/MCS_PEP_2023_v2.xlsx : parts budgétaires des ménages (feuille SAM).

Méthode (courbes d'Engel en coupe, séparément pour le rural et l'urbain) :
    ln c(i,d) = a_i + b_i ln x_d + c_i (ln x_d)^2     (moindres carrés pondérés
                                                       par la population des déciles)
    eta_i(x) = b_i + 2 c_i ln x, évaluée à la dépense moyenne du groupe
    (déciles 1-4 : groupe 40 ; déciles 5-10 : groupe 60).
Forme linéaire (c_i = 0) si la forme quadratique est instable : signe de
eta(x) qui change sur la plage des déciles, eta hors de ]0 ; 3] à la moyenne
d'un groupe, ou écart de plus de 1 avec la forme linéaire.

Agrégation d'Engel : exter.py normalise DÉJÀ les élasticités de chaque ménage
(section 4 : sigma_Y = sigma_Y x CTHO / somme(sigma_Y x PCO x CO), d'où
somme(w x eta) = 1). On écrit donc les élasticités BRUTES dans PAR et on se
contente d'afficher la somme avant correction et le facteur que le modèle
appliquera : pas de double normalisation.

Contrôles de plausibilité (arrêt si l'un échoue) : eta > 0 ; eta < 1 pour AGR,
IAA et BUT ; eta > 1 pour TOUR_EXT ; aucune eta > 3 ; écart à l'agrégation
d'Engel avant correction < 15 %.

Sorties : sorties/MCS_PEP_2023_v2.xlsx, feuille PAR (bloc PARAG, colonnes HR40 à HU60,
statut « estimé ENNVM ») et feuille Elasticites_ENNVM (correspondance, séries,
régressions, élasticités, agrégation, contrôles).

Exécution : python code/etape3_estimer_elasticites.py   (après les étapes 1 et 2)
"""

import json
import sys
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

import donnees

import chemins

CLES_S14 = chemins.CLES_S14
TABULATION = chemins.TABULATION_ENNVM
PROFILS = chemins.PROFILS_ENNVM
MICRO = chemins.MICRO_ENNVM
CLASSEUR = chemins.MCS_V2
PLAGE_SAM = "A4:AW52"

GROUPES = {"Rural": ("hr40", "hr60"), "Urbain": ("hu40", "hu60")}
# Agrégation des produits HCP en 12 produits : celle de compute_mcs.py (AGGMAP),
# qui a construit MCS_projet12. BUT, PPR et TOUR_EXT sont traités à part :
#   BUT      = rubrique 452-Gaz (D04_017) : clé gaz de compute_mcs.py (ligne 65) ;
#   PPR      = CD0 (D04_017 + D04_018 + D07_006) moins le gaz : dans la MCS, PPR des
#              ménages est le complément de BUT dans CD0, cellule par cellule ;
#   TOUR_EXT = D07_013 (transport ferroviaire, aérien, maritime) + D09_009 (vacances à
#              forfait) : clé voyages de compute_mcs.py (ligne 66).
AGREGATION = {"agr": ["A00", "A05"], "min": ["B00"], "iaa": ["CA0"],
              "ind": ["CB0", "CC0", "CE0", "CF0", "CG0", "CH0", "CI0", "CJ0", "CK0", "CL0", "CM0"],
              "ppr": ["CD0"], "ene": ["DE0"], "btp": ["F00"], "ctr": ["G00", "H00"],
              "ser": ["I00", "J00", "K00", "L68", "MN0", "RS0"], "snm": ["O84", "PQ8"]}
GAZ, VOYAGES = "D04_017", ["D07_013", "D09_009"]
PRODUITS = ["agr", "min", "iaa", "ind", "ppr", "but", "ene", "btp", "ctr", "ser", "snm", "tour_ext"]
CONSOMMATION = [f"G{n:02d}" for n in range(1, 14)]   # G14 (impôts, transferts) exclu, comme en S14
BORNE_ETA, TOL_ENGEL = 3.0, 0.15
BLEU = PatternFill("solid", fgColor="DDEBF7")        # estimé ENNVM
GRAS, ENTETE = Font(bold=True), PatternFill("solid", fgColor="DCE6F1")
SOURCE_ETA = ("Estimé ENNVM 2022-2023 (étape 3, etape3_estimer_elasticites.py) : courbes d'Engel par milieu sur les "
              "déciles, ln c = a + b ln x + c (ln x)^2 pondéré par la population, eta = b + 2c ln x à la "
              "dépense moyenne du groupe ; voir la feuille Elasticites_ENNVM")


def arreter(message):
    print("\n*** ARRÊT (partie B) ***\n" + message + "\nPAR n'est pas modifiée. Correction à proposer.")
    sys.exit(1)


def nombre(v):
    """Valeur de la tabulation : nombre, ou texte au format français ('2 738,4')."""
    if isinstance(v, (int, float)):
        return float(v)
    if v is None:
        return np.nan
    t = str(v).replace(" ", "").replace("\xa0", "").replace(" ", "").replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return np.nan


# ---------------------------------------------------------------------------
# 1. Données
# ---------------------------------------------------------------------------
def lire_deciles():
    """{(ID, milieu): 10 valeurs} et références (feuille, plage) de la tabulation."""
    ws = openpyxl.load_workbook(CLES_S14, data_only=True, read_only=True)["Deciles_sources"]
    dec, libelle, refs = {}, {}, {}
    for r in list(ws.iter_rows(values_only=True))[8:]:
        if r[0] is None:
            continue
        dec[(r[0], r[4])] = np.array([nombre(v) for v in r[5:15]])
        libelle[r[0]] = r[3]
        refs[(r[0], r[4])] = (r[16], r[18])
    return dec, libelle, refs


def controler_tabulation(dec, refs):
    """Écart maximal entre l'extrait Deciles_sources et la tabulation du HCP."""
    tab = openpyxl.load_workbook(TABULATION, data_only=True)
    pire = 0.0
    for cle, (feuille, plage) in refs.items():
        cellules = tab[feuille][plage.split()[0]][0]
        if len(cellules) == 19:                      # partie 3 : une colonne sur deux
            cellules = cellules[::2]
        valeurs = np.array([nombre(c.value) for c in cellules])
        attendu = dec[cle]
        if len(valeurs) == 9:                        # D7 absent de la source
            attendu = np.delete(attendu, 6)
        pire = max(pire, float(np.nanmax(np.abs(valeurs - attendu))))
    return pire


def lire_correspondance():
    """Lignes « Produit HCP | rubrique | coefficient | ID » et profils de groupe S14."""
    lignes = list(openpyxl.load_workbook(CLES_S14, data_only=True, read_only=True)["Raccordement_MCS"]
                  .iter_rows(values_only=True))
    k = next(n for n, r in enumerate(lignes) if r[0] == "Produit" and r[1] == "Rubrique ENNVM")
    corresp = [(r[0], r[1], float(r[2]), r[3]) for r in lignes[k + 1:] if r[0]]
    profils = {r[0]: [float(v) for v in r[3:7]] for r in lignes[6:k]
               if r[0] and isinstance(r[3], (int, float)) and not str(r[0]).startswith("T_")}
    return corresp, profils


def series_produits(dec, corresp, milieu):
    """Dépense par personne des 12 produits, par décile du milieu."""
    def somme(codes):
        s = np.zeros(10)
        for code, _, coef, rid in corresp:
            if code in codes:
                s = s + coef * dec[(rid, milieu)]
        return s
    s = {i: somme(codes) for i, codes in AGREGATION.items()}
    s["but"] = dec[(GAZ, milieu)].copy()
    s["ppr"] = s["ppr"] - s["but"]
    s["tour_ext"] = sum(dec[(rid, milieu)] for rid in VOYAGES)
    return {i: s[i] for i in PRODUITS}


# ---------------------------------------------------------------------------
# 2. Estimation
# ---------------------------------------------------------------------------
def mcp(X, y, w):
    """Moindres carrés pondérés : coefficients."""
    rw = np.sqrt(w)
    return np.linalg.lstsq(X * rw[:, None], y * rw, rcond=None)[0]


def estimer(dec, corresp, poids):
    lignes = []
    for milieu, (g40, g60) in GROUPES.items():
        x = sum(dec[(g, milieu)] for g in CONSOMMATION)
        w = poids[milieu]
        moyennes = {g40: np.average(x[:4], weights=w[:4]), g60: np.average(x[4:], weights=w[4:])}
        for i, c in series_produits(dec, corresp, milieu).items():
            ok = np.isfinite(c) & (c > 0) & np.isfinite(x)
            exclus = [f"D{n + 1}" for n in range(10) if not ok[n]]
            if ok.sum() < 4:
                for g in (g40, g60):
                    lignes.append({"Milieu": milieu, "Groupe": g, "Produit": i, "Points": int(ok.sum()),
                                   "Déciles exclus": ", ".join(exclus), "Forme": "non estimé",
                                   "Motif": "moins de 4 déciles avec une dépense > 0 (pas de données)"})
                continue
            lx, lc, ww = np.log(x[ok]), np.log(c[ok]), w[ok]
            a2, b2, c2 = mcp(np.column_stack([np.ones_like(lx), lx, lx ** 2]), lc, ww)
            a1, b1 = mcp(np.column_stack([np.ones_like(lx), lx]), lc, ww)
            eta_d = b2 + 2 * c2 * lx
            for g in (g40, g60):
                eq = b2 + 2 * c2 * np.log(moyennes[g])
                motifs = []
                if np.sign(eta_d).min() != np.sign(eta_d).max():
                    motifs.append("signe de eta(x) variable sur les déciles")
                if not 0 < eq <= BORNE_ETA:
                    motifs.append(f"eta quadratique hors de ]0 ; {BORNE_ETA:g}]")
                if abs(eq - b1) > 1:
                    motifs.append("écart > 1 avec la forme linéaire")
                lineaire = bool(motifs)
                lignes.append({"Milieu": milieu, "Groupe": g, "Produit": i, "Points": int(ok.sum()),
                               "Déciles exclus": ", ".join(exclus) + (" (dépense nulle)" if exclus else ""),
                               "a (quadr.)": a2, "b (quadr.)": b2, "c (quadr.)": c2,
                               "a (lin.)": a1, "b (lin.)": b1,
                               "Dépense moyenne du groupe (DH/pers.)": moyennes[g],
                               "eta quadratique": eq, "eta linéaire": b1,
                               "Forme": "linéaire" if lineaire else "quadratique",
                               "Motif": "; ".join(motifs), "eta retenue": b1 if lineaire else eq})
    return pd.DataFrame(lignes)


# ---------------------------------------------------------------------------
# 3. Écriture
# ---------------------------------------------------------------------------
def ecrire_par(wb, eta):
    """Bloc PARAG de la feuille PAR : colonnes HR40 à HU60 des lignes produits.
    La ligne d'en-tête du bloc donne les colonnes ; la colonne de statut (en-tête
    vide, non lue par donnees.lire_val_par) reçoit la source."""
    ws = wb["PAR"]
    titre = next(r for r in range(1, ws.max_row + 1)
                 if str(ws.cell(r, 1).value or "").strip().lower() == "parameters indexed in ag")
    entete = {str(ws.cell(titre + 1, c).value).lower(): c for c in range(2, ws.max_column + 1)
              if ws.cell(titre + 1, c).value}
    col_statut = max(entete.values()) + 2
    r = titre + 2
    while ws.cell(r, 1).value is not None:
        produit = str(ws.cell(r, 1).value).lower()
        if produit in eta.index:
            estimes = [g for g in eta.columns if np.isfinite(eta.loc[produit, g])]
            for g in estimes:
                cellule = ws.cell(r, entete[g])
                cellule.value = float(eta.loc[produit, g])
                cellule.fill = BLEU
            if estimes:
                ws.cell(r, col_statut).value = (f"{SOURCE_ETA} ({', '.join(g.upper() for g in estimes)}) ; "
                                                "ISBL : valeur v1 conservée, À VALIDER")
                ws.cell(r, col_statut).fill = BLEU
            else:
                ws.cell(r, col_statut).value = ("Non estimé : aucune donnée ENNVM (rubrique B00 nulle) ; valeur v1 "
                                                "À VALIDER, sans effet (consommation nulle des ménages)")
        r += 1
    ws.cell(2, 1).value = (str(ws.cell(2, 1).value) + " Bleu = estimé ENNVM (étape 3).")


def ecrire_feuille(wb, corresp, profils, series, est, eta, anciennes, engel, controles, ecarts):
    if "Elasticites_ENNVM" in wb.sheetnames:
        del wb["Elasticites_ENNVM"]
    ws = wb.create_sheet("Elasticites_ENNVM")
    ws["A1"] = "Élasticités-revenu par groupe, estimées sur l'ENNVM 2022-2023 (étape 3, etape3_estimer_elasticites.py)"
    ws["A1"].font = Font(bold=True, size=13, color="1F4E79")
    ws["A2"] = ("Courbes d'Engel en coupe sur les déciles de chaque milieu : ln c = a + b ln x + c (ln x)^2, "
                "pondérées par la population des déciles (micro_aggregates.csv) ; x = dépense de consommation "
                "par personne (divisions G01 à G13) ; eta = b + 2c ln x à la dépense moyenne du groupe.")
    r = 4

    def tableau(titre, df, formats=None):
        nonlocal r
        ws.cell(r, 1, titre).font = GRAS
        r += 1
        for k, colonne in enumerate(df.columns):
            c = ws.cell(r, 1 + k, str(colonne))
            c.font, c.fill = GRAS, ENTETE
        for ligne in df.itertuples(index=False):
            r += 1
            for k, v in enumerate(ligne):
                v = None if isinstance(v, float) and not np.isfinite(v) else v
                c = ws.cell(r, 1 + k, v)
                if isinstance(v, float):
                    c.number_format = (formats or {}).get(df.columns[k], "0.000")
        r += 2

    tableau("1. Élasticités retenues (12 produits x 4 groupes) et anciennes valeurs (v1, ménage unique)",
            pd.concat([eta.add_suffix(" estimée"), anciennes.add_suffix(" v1")], axis=1)
            .reset_index().rename(columns={"index": "Produit"}))
    tableau("2. Agrégation d'Engel : somme des w(i,h) x eta(i,h), w = parts budgétaires de la MCS. "
            "exter.py normalise déjà (section 4) : facteur appliqué par le modèle = 1 / somme", engel,
            {"Somme avant correction": "0.0000", "Écart": "0.00%", "Facteur appliqué par exter.py": "0.0000"})
    tableau("3. Contrôles de plausibilité (arrêt si un contrôle échoue)", controles)
    tableau("4. Régressions par milieu, groupe et produit", est,
            {"Dépense moyenne du groupe (DH/pers.)": "#,##0"})
    tableau("5. Correspondance « rubriques ENNVM -> produits » (phase S14, feuille Raccordement_MCS) "
            "et agrégation en 12 produits (compute_mcs.py)",
            pd.DataFrame([{"Produit modèle": next((i.upper() for i, c in AGREGATION.items() if code in c), ""),
                           "Produit HCP": code, "Rubrique ENNVM": lib, "Coefficient": coef, "ID": rid}
                          for code, lib, coef, rid in corresp]
                         + [{"Produit modèle": "BUT", "Produit HCP": "CD0 (part gaz)", "Rubrique ENNVM": "452-Gaz",
                             "Coefficient": 1.0, "ID": GAZ},
                            {"Produit modèle": "PPR", "Produit HCP": "CD0 moins le gaz", "Rubrique ENNVM": "452-Gaz",
                             "Coefficient": -1.0, "ID": GAZ}]
                         + [{"Produit modèle": "TOUR_EXT", "Produit HCP": "clé voyages (compute_mcs.py)",
                             "Rubrique ENNVM": lib, "Coefficient": 1.0, "ID": rid}
                            for rid, lib in zip(VOYAGES, ["Transport ferroviaire, aérien, maritime",
                                                          "98-Vacances à forfait"])]),
            {"Coefficient": "0"})
    tableau("6. Séries par décile (DH par personne et par an)", series, {})
    tableau("7. Contrôles des données", ecarts, {"Écart max": "0.0E+00"})
    ws.column_dimensions["A"].width = 26
    for col in "BCDEFGHIJKLMNOP":
        ws.column_dimensions[col].width = 14


# ---------------------------------------------------------------------------
# Programme principal
# ---------------------------------------------------------------------------
def main():
    dec, libelle, refs = lire_deciles()
    corresp, profils = lire_correspondance()
    ecarts = []
    # a) l'extrait Deciles_sources reproduit la tabulation du HCP
    e_tab = controler_tabulation(dec, refs)
    ecarts.append(("Deciles_sources = tabulation ENNVM du HCP (toutes les cellules)", e_tab))
    # b) même correspondance que la phase S14 : les moyennes de groupe des séries
    #    reconstruites redonnent les profils HR40..HU60 de Raccordement_MCS
    e_prof = 0.0
    for code, prof in profils.items():
        for n, (milieu, (g40, g60)) in enumerate(GROUPES.items()):
            s = sum(coef * dec[(rid, milieu)] for c, _, coef, rid in corresp if c == code) \
                if any(c == code for c, *_ in corresp) else np.zeros(10)
            e_prof = max(e_prof, abs(np.nanmean(s[:4]) - prof[2 * n]), abs(np.nanmean(s[4:]) - prof[2 * n + 1]))
    ecarts.append(("Moyennes de groupe reconstruites = profils S14 (Raccordement_MCS)", e_prof))
    # c) clés gaz et voyages de compute_mcs.py (profils_ennvm.json)
    recs = {r["id"]: r for r in json.loads(PROFILS.read_text(encoding="utf-8"))["records"]}
    e_cles = 0.0
    for rid in [GAZ] + VOYAGES:
        for milieu, (g40, g60) in GROUPES.items():
            for g, sl in ((g40, slice(0, 4)), (g60, slice(4, 10))):
                e_cles = max(e_cles, abs(np.nanmean(dec[(rid, milieu)][sl]) - recs[rid]["group_means"][g.upper()]))
    ecarts.append(("Moyennes gaz et voyages = profils_ennvm.json (clés de compute_mcs.py)", e_cles))
    for nom, e in ecarts:
        print(f"  {nom:75s} écart max {e:.1e}")
    if max(e for _, e in ecarts) > 1e-6:
        arreter("Les données ENNVM lues ne reproduisent pas les sources de la phase S14.")

    micro = pd.read_csv(MICRO)
    poids = {m: micro[micro["milieu"] == m].sort_values("decile")["pop_weighted_2014"].to_numpy()
             for m in GROUPES}
    est = estimer(dec, corresp, poids)
    eta = est.pivot(index="Produit", columns="Groupe", values="eta retenue").reindex(PRODUITS)[
        [g for gg in GROUPES.values() for g in gg]]
    import etape1_construire_mcs as c2           # anciennes valeurs (v1, ménage unique)
    anciennes = pd.DataFrame({g: {i: c2.ELAST_REVENU.get(i, c2.ELAST_REVENU[c2.PROCHE_TOUR]) for i in PRODUITS}
                              for g in eta.columns}).reindex(PRODUITS)

    # Agrégation d'Engel avec les parts budgétaires de la MCS
    rec, _ = donnees.lire_mcs(CLASSEUR, "SAM", PLAGE_SAM)
    conso = rec[(rec["cat_ligne"] == "I") & (rec["cat_col"] == "AG")].pivot_table(
        index="compte_ligne", columns="compte_col", values="value", aggfunc="sum").fillna(0.0)
    engel = []
    for g in eta.columns:
        w = conso[g] / conso[g].sum()
        somme = sum(w.get(i, 0.0) * eta.loc[i, g] for i in PRODUITS if w.get(i, 0.0) > 0)
        sans_donnees = [i for i in PRODUITS if w.get(i, 0.0) > 0 and not np.isfinite(eta.loc[i, g])]
        engel.append({"Groupe": g.upper(), "Somme avant correction": somme, "Écart": somme - 1,
                      "Facteur appliqué par exter.py": 1 / somme,
                      "Produits consommés sans estimation": ", ".join(sans_donnees) or "aucun"})
    engel = pd.DataFrame(engel)

    # Contrôles de plausibilité
    estimes = eta.stack().dropna()
    controles = [
        ("eta > 0 pour tous les produits estimés", float(estimes.min()), "> 0", estimes.min() > 0),
        ("eta < 1 pour AGR, IAA et BUT", float(eta.loc[["agr", "iaa", "but"]].max().max()), "< 1",
         eta.loc[["agr", "iaa", "but"]].max().max() < 1),
        ("eta > 1 pour TOUR_EXT", float(eta.loc["tour_ext"].min()), "> 1", eta.loc["tour_ext"].min() > 1),
        (f"aucune eta > {BORNE_ETA:g}", float(estimes.max()), f"<= {BORNE_ETA:g}", estimes.max() <= BORNE_ETA),
        ("écart à l'agrégation d'Engel avant correction", float(engel["Écart"].abs().max()),
         f"< {TOL_ENGEL:.0%}", engel["Écart"].abs().max() < TOL_ENGEL),
        ("produits consommés sans estimation", 0.0 if (engel["Produits consommés sans estimation"] == "aucun").all()
         else 1.0, "aucun", (engel["Produits consommés sans estimation"] == "aucun").all()),
    ]
    controles = pd.DataFrame(controles, columns=["Contrôle", "Valeur", "Attendu", "OK"])
    controles["OK"] = controles["OK"].map(lambda b: "OK" if b else "ÉCHEC")

    print("\nÉlasticités-revenu estimées (eta retenue) :")
    print(eta.round(3).to_string())
    print("\nForme retenue :", est.groupby("Forme").size().to_dict())
    print("\nAgrégation d'Engel (avant correction ; exter.py normalise déjà) :")
    print(engel.round(4).to_string(index=False))
    print("\nContrôles :")
    print(controles.to_string(index=False))
    if (controles["OK"] == "ÉCHEC").any():
        arreter("Contrôle de plausibilité en échec :\n" + controles[controles["OK"] == "ÉCHEC"].to_string(index=False))

    series = []
    for milieu in GROUPES:
        x = sum(dec[(g, milieu)] for g in CONSOMMATION)
        series.append({"Milieu": milieu, "Série": "Dépense totale x (G01-G13)", **{f"D{n + 1}": x[n] for n in range(10)}})
        for i, s in series_produits(dec, corresp, milieu).items():
            series.append({"Milieu": milieu, "Série": i.upper(), **{f"D{n + 1}": s[n] for n in range(10)}})
    wb = openpyxl.load_workbook(CLASSEUR)
    ecrire_par(wb, eta)
    ecrire_feuille(wb, corresp, profils, pd.DataFrame(series), est, eta.rename(columns=str.upper),
                   anciennes.rename(columns=str.upper), engel, controles,
                   pd.DataFrame(ecarts, columns=["Contrôle", "Écart max"]))
    wb.save(CLASSEUR)
    print(f"\nÉlasticités écrites dans {CLASSEUR.name} (PAR, bloc PARAG ; feuille Elasticites_ENNVM).")


if __name__ == "__main__":
    main()
