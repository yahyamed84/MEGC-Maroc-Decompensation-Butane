"""
Étape 5 - Analyses de sensibilité (sorties/sensibilite.xlsx)
============================================================

Bornes de test, pas des estimations. Chaque variante part de la base
recalibrée et refait S0, le modèle carré et l'homogénéité avant de simuler.

    C1  Frisch : F_bas -1,5 ; F_haut -6 ; F_diff -6 (HR40, HU40) et -2 (HR60, HU60)   S3, S4, S5
    C2  neutralité budgétaire réelle SG = SGO x PIXINV (second gp.Model)              S4, S5
    C3  capital fixe par branche (kmob = 0)                                           S3, S4, S5
    C4  agriculture à 29 % des emplois de butane : MCS régénérée par
        compute_mcs.py (dossier donnees/Reproduction_MCS_finale, non modifié),
        puis reconvertie par l'étape 1, dans un processus séparé                      S3, S4
    C5  S4_perte : ASD au prorata des pertes de S3 (même fermeture que S4)

Rapporté pour chaque variante : EV par groupe (% et DH par ménage), ASDT,
PIB réel aux prix de base, IPC, FBCF réelle. La feuille Synthese donne, pour
l'EV de chaque groupe en S4 et S5, la valeur centrale, le minimum et le maximum.

Exécution : python code/etape5_sensibilite.py   (environ 5 minutes, après l'étape 3)
"""

import json
import os
import re
import subprocess
import sys

import gamspy as gp
import numpy as np
import openpyxl
import pandas as pd
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

import chemins
import etape1_construire_mcs as c2
import outils_simulation as o
from outils_simulation import (FRISCH_C1, GROUPES, MENAGES, NEG, POS, SCENARIOS, TOL, controle, ecart, g,
                               information, variation_equivalente)

CONTEXTES = {"C1": ["C1_F_bas", "C1_F_haut", "C1_F_diff"], "C2": ["C2_SGreel"], "C3": ["C3_kmob0"],
             "C4": ["C4_agri29"], "C5": []}
SCENARIOS_FEUILLE = {"C1": ["S3", "S4", "S5"], "C2": ["S4", "S5"], "C3": ["S3", "S4", "S5"],
                     "C4": ["S3", "S4"], "C5": ["S4", "S4_perte"]}
LIBELLES = {"central": "Central (élasticités ENNVM, Frisch -3,54)",
            "C1_F_bas": "C1 F_bas : Frisch -1,5 (borne de test)",
            "C1_F_haut": "C1 F_haut : Frisch -6 (borne de test)",
            "C1_F_diff": "C1 F_diff : -6 (HR40, HU40), -2 (HR60, HU60) (borne de test)",
            "C2_SGreel": "C2 : SG = SGO x PIXINV (neutralité réelle)",
            "C3_kmob0": "C3 : capital fixe par branche (kmob = 0)",
            "C4_agri29": "C4 : agriculture 29 % des emplois de butane (MCS régénérée)"}
DESCRIPTIONS = {
    "C1": "C1 - Paramètre de Frisch : BORNES DE TEST, pas des estimations (S3, S4, S5)",
    "C2": "C2 - Neutralité budgétaire réelle : SG = SGO x PIXINV au lieu de SG = SGO (second gp.Model, S4, S5)",
    "C3": "C3 - Capital fixe par branche, kmob = 0 (S3, S4, S5)",
    "C4": "C4 - Agriculture 29 % des emplois de butane au lieu de 39 %, le reste au prorata des autres usages : "
          "MCS régénérée par compute_mcs.py puis étape 1 (sorties/sensibilite_C4/) (S3, S4)",
    "C5": "C5 - S4_perte : même fermeture que S4 (SG = SGO), part(h) = perte de h en S3 / perte totale"}


# ---------------------------------------------------------------------------
# Variantes
# ---------------------------------------------------------------------------
def central(sgo, N0, gam, cmin):
    """Valeurs centrales de référence : S3, S4, S5 et S4_perte (C5)."""
    sens, ev_s3 = {}, None
    for nom in ("S3", "S4", "S5", "S4_perte"):
        R = o.simuler("central", nom, o.parts_du_scenario(nom, ev_s3), sgo=sgo)
        if nom == "S3":
            ev_s3 = {h: variation_equivalente(R["N"], h, N0, gam, cmin) for h in MENAGES}
        sens[("central", nom)] = o.indicateurs_sens(R, N0, gam, cmin)
    return sens


def variante_c1(sigma_c, frisch_c, sgo):
    """Frisch modifié : seuls sigma_Y normalisé, gamma_LES et CMIN sont recalibrés."""
    sens = {}
    for variante, frisch in FRISCH_C1.items():
        ctx = f"C1_{variante}"
        o.recalibrer_les(sigma_c, {**frisch_c, **frisch})
        n0 = o.tests_base(ctx)
        gam, cmin = o.gamma_actuel(), o.cmin_actuel()
        negatifs = sorted({h for (i, h), v in cmin.items() if v < 0 and h in GROUPES})
        if negatifs:
            information(ctx, "base", "CMIN < 0 pour des produits à élasticité > |Frisch|",
                        ", ".join(f"{h.upper()} : {sum(1 for (i, hh), v in cmin.items() if hh == h and v < 0)} produit(s)"
                                  for h in negatifs),
                        "LES : CMIN > 0 exige sigma_Y normalisée < -Frisch ; borne de test, le modèle reste résolu")
        for nom in ("S3", "S4", "S5"):
            R = o.simuler(ctx, nom, o.parts_du_scenario(nom), sgo=sgo)
            sens[(ctx, nom)] = o.indicateurs_sens(R, n0, gam, cmin)
    o.recalibrer_les(sigma_c, frisch_c)                  # retour aux paramètres centraux
    o.tests_base("central (retour)")
    return sens


def variante_c3(x, sgo, gam, cmin):
    """Capital fixe par branche : kmob = 0 (KD fixé, KS libre)."""
    sens = {}
    x.CONFIG["kmob"] = 0
    n0 = o.tests_base("C3_kmob0")
    for nom in ("S3", "S4", "S5"):
        R = o.simuler("C3_kmob0", nom, o.parts_du_scenario(nom), sgo=sgo)
        sens[("C3_kmob0", nom)] = o.indicateurs_sens(R, n0, gam, cmin)
    x.CONFIG["kmob"] = 1
    o.tests_base("central (retour)")
    return sens


def variante_c2(x, N0, sgo, gam, cmin):
    """Second modèle : équation SG = SGO x PIXINV en plus, SG libre (le modèle
    principal PEP11 n'est pas modifié)."""
    eq_sg = gp.Equation(x.m, "EQSG_REEL", description="Government savings constant in investment goods")
    eq_sg[...] = x.SG == x.SGO * x.PIXINV
    modele = gp.Model(x.m, "PEP11_SGREEL", problem="CNS", equations=x.m.getEquations(),
                      description="PEP11 + SG = SGO x PIXINV (variante C2)")
    # Réplication du second modèle sans choc (ASDT libre)
    o.repartir_de_la_base()
    x.recyclage_asd(x.parts_asd(["hr40", "hu40"]))
    x.SG.lo[...] = NEG
    x.SG.up[...] = POS
    R = o.resoudre("C2_SGreel", "S0", modele)
    o.controles_resolution("C2_SGreel", "S0", R)
    pire = max(ecart(R["N"][k], N0.get(k, 0.0)) for k in N0)
    controle("C2_SGreel", "S0", "réplication du second modèle (ASDT libre, sans choc)",
             f"{pire:.1e} ; ASDT {g(R['N'], 'ASDT'):.1e}", f"< {TOL}", pire < TOL)
    sens = {}
    for nom in ("S4", "S5"):
        R = o.simuler("C2_SGreel", nom, o.parts_du_scenario(nom), modele=modele, sgo=sgo)
        sens[("C2_SGreel", nom)] = o.indicateurs_sens(R, N0, gam, cmin)
    return sens


def variante_c4_processus():
    """Lance la variante C4 dans un processus séparé (un seul modèle par processus)."""
    print("\n--- C4 : processus séparé (MCS régénérée) ---")
    p = subprocess.run([sys.executable, str(chemins.CODE / "etape5_sensibilite.py"), "--variante-C4"],
                       cwd=chemins.CODE, capture_output=True, encoding="utf-8", errors="replace",
                       env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    trouve = re.search(r"RESULTAT_C4 (\{.*\})", p.stdout)
    if not trouve:
        o.arreter("Variante C4 en échec :\n" + (p.stdout[-3000:] + p.stderr[-3000:]))
    c4 = json.loads(trouve.group(1))
    o.CONTROLES.extend(c4["controles"])
    o.RESOLUTIONS.extend(c4["resolutions"])
    return {("C4_agri29", nom): d for nom, d in c4["resultats"].items()}


def variante_c4():
    """Régénère la MCS avec compute_mcs.py (part agricole 29 %, les 10 points
    répartis au prorata des ménages et des autres usages ; rien d'autre ne
    change), la reconvertit (étape 1) dans sorties/sensibilite_C4/, reprend PAR
    (élasticités estimées), recalibre, teste et simule S3 et S4. Le résultat est
    imprimé en JSON pour le processus principal."""
    sys.path.insert(0, str(chemins.REPRO / "calcul"))
    import compute_mcs as cm
    lire = lambda nom: json.loads((chemins.REPRO / "calcul" / "data" / nom).read_text(encoding="utf-8"))
    ref, en, p = lire("reference_s14.json"), lire("profils_ennvm.json"), lire("parametres.json")

    # 1) Contrôle : avec les paramètres de référence, compute_mcs.py redonne MCS_agg12.csv
    a0 = cm.aggregate(cm.run(ref, en, p)["final"])
    attendu = c2.lire_csv(c2.CSV_CONTROLE)
    obtenu = {(r, c): v for r, ligne in zip(a0["ids"], a0["matrix"]) for c, v in zip(a0["ids"], ligne) if v != 0}
    e_ref = max(abs(obtenu.get(k, 0.0) - attendu.get(k, 0.0)) for k in set(obtenu) | set(attendu))

    # 2) Variante : agriculture 29 %, les 10 points au prorata des ménages et des autres usages
    h0, o0 = p["household_share"], p["other_share"]
    reste = (1 - h0 - o0) - 0.29
    h1, o1 = h0 + reste * h0 / (h0 + o0), o0 + reste * o0 / (h0 + o0)
    a1 = cm.aggregate(cm.run(ref, en, p, {"household_share": h1, "other_share": o1})["final"])
    chemins.DOSSIER_C4.mkdir(parents=True, exist_ok=True)
    csv_c4 = chemins.DOSSIER_C4 / "MCS_agg12_C4.csv"
    cm.writecsv(csv_c4, a1["ids"], a1["matrix"])
    xlsx_c4 = chemins.DOSSIER_C4 / "MCS_PEP_2023_v2_C4.xlsx"
    c2.construire(csv_c4, xlsx_c4, variante="C4")
    src, dst = openpyxl.load_workbook(chemins.MCS_V2), openpyxl.load_workbook(xlsx_c4)
    for ligne in src["PAR"].iter_rows():                  # même PAR que la MCS centrale
        for c in ligne:
            dst["PAR"].cell(c.row, c.column).value = c.value
    dst.save(xlsx_c4)

    x = o.charger_modele({"fichier_mcs": str(xlsx_c4), "fichier_par": str(xlsx_c4),
                          "ecrire_gdx": False, "fichier_lst": None})
    controle("C4", "MCS", "compute_mcs.py (paramètres de référence) = MCS_agg12.csv", f"{e_ref:.1e}", f"< {TOL}",
             e_ref < TOL, "le pipeline de régénération reproduit la MCS centrale")
    rec = x.mcs.set_index(["cat_ligne", "compte_ligne", "cat_col", "compte_col"])["value"]
    usage = {k: float(rec.get(("I", "but", "J", k), 0.0)) for k in ("agr", "iaa", "ser")}
    usage_men = sum(float(rec.get(("I", "but", "AG", h), 0.0)) for h in GROUPES)
    total = usage_men + sum(usage.values())
    information("C4", "MCS", "Parts des emplois de BUT dans la MCS régénérée",
                f"agriculture {100 * usage['agr'] / total:.1f} % ; ménages {100 * usage_men / total:.1f} % ; "
                f"autres {100 * (usage['iaa'] + usage['ser']) / total:.1f} %",
                f"compute_mcs.py : household_share {h1:.6f}, other_share {o1:.6f} (agriculture 0,29) ; "
                "seules ces deux valeurs changent")
    N0 = o.tests_base("C4")
    gam, cmin = o.gamma_actuel(), o.cmin_actuel()
    sgo = g(N0, "SG")
    res = {}
    for nom in ("S3", "S4"):
        R = o.simuler("C4", nom, o.parts_du_scenario(nom), sgo=sgo)
        res[nom] = o.indicateurs_sens(R, N0, gam, cmin)
    print("RESULTAT_C4 " + json.dumps({"resultats": res, "controles": o.CONTROLES, "resolutions": o.RESOLUTIONS},
                                      default=float))


# ---------------------------------------------------------------------------
# Classeur sensibilite.xlsx
# ---------------------------------------------------------------------------
def synthese(SENS):
    """EV de chaque groupe en S4 et S5 : centrale, minimum, maximum (C1 à C4)."""
    toutes = sum(CONTEXTES.values(), [])
    lignes = []
    for s in ("S4", "S5"):
        for h in GROUPES:
            for unite in ("% de CTHO", "DH/ménage/an"):
                cle = f"EV {h.upper()} ({unite})"
                vals = {c: SENS[(c, s)][cle] for c in toutes if (c, s) in SENS}
                centre = SENS[("central", s)][cle]
                lignes.append({"Scénario": s, "Groupe": h.upper(), "Unité": unite, "Central": centre,
                               "Minimum (C1-C4)": min([centre, *vals.values()]),
                               "Maximum (C1-C4)": max([centre, *vals.values()]),
                               "Variante du minimum": min(vals, key=vals.get) if vals else "",
                               "Variante du maximum": max(vals, key=vals.get) if vals else "",
                               "Signe stable": "oui" if all(np.sign(v) == np.sign(centre) for v in vals.values()) else "NON",
                               "S4_perte (C5, autre règle de recyclage)": SENS[("central", "S4_perte")][cle] if s == "S4" else None})
    return pd.DataFrame(lignes)


def classement(SENS):
    """Pour chaque contexte et chaque groupe : S4 ou S5 donne-t-il la meilleure EV ?"""
    lignes = []
    for c in ["central"] + sum(CONTEXTES.values(), []):
        if (c, "S4") in SENS and (c, "S5") in SENS:
            for h in GROUPES:
                e4, e5 = SENS[(c, "S4")][f"EV {h.upper()} (% de CTHO)"], SENS[(c, "S5")][f"EV {h.upper()} (% de CTHO)"]
                lignes.append({"Contexte": LIBELLES.get(c, c), "Groupe": h.upper(), "EV S4 (% CTHO)": e4,
                               "EV S5 (% CTHO)": e5, "Meilleur pour le groupe": "S4" if e4 > e5 else "S5"})
    return pd.DataFrame(lignes)


def ecrire_classeur(SENS):
    indicateurs = list(SENS[("central", "S4")].keys())
    synth = synthese(SENS)
    with pd.ExcelWriter(chemins.SENSIBILITE, engine="openpyxl") as xl:
        synth.to_excel(xl, sheet_name="Synthese", index=False)
        classement(SENS).to_excel(xl, sheet_name="Synthese", index=False, startrow=len(synth) + 3)
        for feuille, ctxs in CONTEXTES.items():
            colonnes = {}
            for s in SCENARIOS_FEUILLE[feuille]:
                colonnes[f"central {s}"] = SENS[("central", s)]
                for c in ctxs:
                    if (c, s) in SENS:
                        colonnes[f"{c} {s}"] = SENS[(c, s)]
            pd.DataFrame(colonnes).reindex(indicateurs).to_excel(xl, sheet_name=feuille, startrow=2)
        o.ecrire_controles(xl, "Controles", pd.DataFrame(o.CONTROLES), pd.DataFrame(o.RESOLUTIONS))
        wb = xl.book
        for feuille, texte in DESCRIPTIONS.items():
            ws = wb[feuille]
            ws["A1"] = texte
            ws["A1"].font = Font(bold=True)
            ws["A2"] = ("Colonnes : contexte et scénario. " + " ; ".join(f"{c} = {LIBELLES[c]}" for c in CONTEXTES[feuille])
                        if CONTEXTES[feuille] else "Colonnes : scénario central S4 et variante S4_perte.")
            ws.column_dimensions["A"].width = 36
            for k in range(2, 14):
                ws.column_dimensions[get_column_letter(k)].width = 17
            for row in ws.iter_rows(min_row=4):
                for c in row[1:]:
                    if isinstance(c.value, float):
                        c.number_format = ("#,##0" if ("DH/ménage" in str(row[0].value) or "MDH" in str(row[0].value))
                                           else "0.000")
        o.mettre_en_forme(wb["Synthese"], {"A": 10, "B": 9, "C": 14, "D": 12, "E": 14, "F": 14, "G": 22, "H": 22,
                                           "I": 10, "J": 22},
                          formats={"Central": "0.00", "Minimum (C1-C4)": "0.00", "Maximum (C1-C4)": "0.00",
                                   "S4_perte (C5, autre règle de recyclage)": "0.00"})
    return synth


# ---------------------------------------------------------------------------
# Programme principal
# ---------------------------------------------------------------------------
def main():
    chemins.creer_dossiers()
    x = o.charger_modele()
    sigma_c, frisch_c = o.par_brut()
    N0 = o.tests_base("central")
    sgo = g(N0, "SG")
    gam, cmin = o.gamma_actuel(), o.cmin_actuel()

    SENS = central(sgo, N0, gam, cmin)
    SENS.update(variante_c1(sigma_c, frisch_c, sgo))
    SENS.update(variante_c3(x, sgo, gam, cmin))
    SENS.update(variante_c2(x, N0, sgo, gam, cmin))
    SENS.update(variante_c4_processus())
    synth = ecrire_classeur(SENS)
    print(f"\nÉcrit : {chemins.SENSIBILITE.relative_to(chemins.RACINE)}")
    with pd.option_context("display.width", 220, "display.max_columns", 12):
        print(synth.round(2).to_string(index=False))


if __name__ == "__main__":
    if "--variante-C4" in sys.argv:
        variante_c4()
    else:
        main()
