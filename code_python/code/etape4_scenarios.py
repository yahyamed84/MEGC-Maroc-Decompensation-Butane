"""
Étape 4 - Scénarios de décompensation du butane et d'ASD (sorties/resultats_scenarios.xlsx)
==========================================================================================

Scénarios (chaque scénario part de l'équilibre de base) :
    S1        prix de la bonbonne 40 -> 50 DH, sans recyclage (SG endogène)
    S2        prix 40 -> 70 DH, sans recyclage
    S3        suppression de la subvention (environ 111,5 DH), sans recyclage
    S4        S3 + ASD ciblée sur HR40 et HU40, budget neutre (SG = SGO, ASDT libre)
    S5        S3 + transfert uniforme aux 4 groupes, budget neutre
    S4_perte  S3 + ASD au prorata des pertes de S3, budget neutre (variante C5)
Avant / après : S3, S4, S5 recalculés avec les élasticités-revenu v1.
Correction ASD : S4, S5, S4_perte avant (ASD imposée, archive) et après l'exonération
de l'ASD (EQ35 et EQ48 portent sur YH - ASD depuis le 08/11/2026).

Indicateurs : macroéconomie, butane et budget, branches, ménages, variation
équivalente (EV), taux de compensation, bien-être pondéré (Atkinson, epsilon = 1).

Exécution : python code/etape4_scenarios.py   (environ 2 minutes, après les étapes 1 à 3)
"""

import pandas as pd
from openpyxl.styles import Font

import chemins
import donnees
import etape1_construire_mcs as c2       # cellules de la feuille Butane, élasticités v1
import outils_simulation as o
from outils_simulation import (GROUPES, MENAGES, NB, NOMS, PRIX_BASE, SCENARIOS, TOL, controle, g,
                               information, variation_equivalente)


# ---------------------------------------------------------------------------
# 1. Calculs
# ---------------------------------------------------------------------------
def taux_butane(x):
    """Décomposition du taux net ttic('but') = t - s (feuille Butane du classeur source)."""
    butane = c2.ouvrir_classeur(c2.SOURCE)["Butane"]
    subv_c14, taxes_c42, nette_c43 = (float(butane[a].value) for a in ("C14", "C42", "C43"))
    ttic0 = float(x.tticO.records.set_index("I").loc["but", "value"])
    s_taux, t_taux = -ttic0 * subv_c14 / -nette_c43, -ttic0 * taxes_c42 / -nette_c43
    controle("central", "S0", "tticO = t - s ; s > 0 ; t > 0",
             f"tticO {ttic0:.6f} ; s {s_taux:.6f} ; t {t_taux:.6f}", "t - s = tticO",
             abs(ttic0 - (t_taux - s_taux)) < TOL and s_taux > 0 and t_taux > 0,
             f"Butane!C14 = {subv_c14}, C42 = {taxes_c42:.3f}, C43 = {nette_c43:.3f}")
    return ttic0, t_taux


def verifier_recalibration(sigma_c, frisch_c):
    """recalibrer_les(PAR) doit redonner exactement la calibration de exter.py."""
    gam_ref, cmin_ref = o.gamma_actuel(), o.cmin_actuel()
    o.recalibrer_les(sigma_c, frisch_c)
    e = max(max(abs(o.gamma_actuel()[k] - v) for k, v in gam_ref.items()),
            max(abs(o.cmin_actuel()[k] - v) for k, v in cmin_ref.items()))
    controle("central", "S0", "recalibrer_les(PAR) = calibration de exter.py", f"{e:.1e}", "< 1e-12",
             e < 1e-12, "valide la fonction utilisée pour C1 et les anciennes élasticités")


def scenarios_centraux(N0, gam, cmin, sgo):
    """S1 à S5, puis S4_perte (parts au prorata des pertes de S3)."""
    RES, EV = {}, {}
    for nom in ("S1", "S2", "S3", "S4", "S5"):
        RES[nom] = o.simuler("central", nom, o.parts_du_scenario(nom), sgo=sgo)
        EV[nom] = {h: variation_equivalente(RES[nom]["N"], h, N0, gam, cmin) for h in MENAGES}
    RES["S4_perte"] = o.simuler("central", "S4_perte", o.parts_du_scenario("S4_perte", EV["S3"]), sgo=sgo)
    EV["S4_perte"] = {h: variation_equivalente(RES["S4_perte"]["N"], h, N0, gam, cmin) for h in MENAGES}
    return RES, EV


def avant_apres(sigma_c, frisch_c, sgo):
    """S3, S4, S5 avec les élasticités-revenu v1 (ménage unique), même Frisch."""
    sigma_v1 = {(i, h): (c2.ELAST_REVENU.get(i, c2.ELAST_REVENU[c2.PROCHE_TOUR]) if h in GROUPES else v)
                for (i, h), v in sigma_c.items()}
    o.recalibrer_les(sigma_v1, frisch_c)
    N0_v1 = o.tests_base("eta_v1")
    gam_v1, cmin_v1 = o.gamma_actuel(), o.cmin_actuel()
    AVANT = {}
    for nom in ("S3", "S4", "S5"):
        R = o.simuler("eta_v1", nom, o.parts_du_scenario(nom), sgo=sgo)
        AVANT[nom] = {h: variation_equivalente(R["N"], h, N0_v1, gam_v1, cmin_v1) for h in MENAGES}
    if chemins.ARCHIVE_AVANT_ETA.exists():
        # Contrôle contre les résultats archivés, sur S3 seulement : l'archive a été
        # calculée avec l'ASD imposée ; depuis l'exonération (EQ35, EQ48), les EV de S4
        # et S5 diffèrent normalement de l'archive. S3 n'a pas d'ASD et doit être identique.
        # Écart jugé relativement au budget CTHO (critère validé par l'utilisateur le
        # 08/11/2026) : ASD dans EQ35/EQ48 change la jacobienne, donc le chemin de PATH ;
        # la solution exacte est la même, l'écart restant est du bruit de résolution.
        arch = pd.read_excel(chemins.ARCHIVE_AVANT_ETA, sheet_name="BienEtre")
        arch = arch[arch["Mesure"] == "EV (MDH)"]
        e = max(abs(float(arch[arch["Ménage"].str.startswith(h.upper())]["S3"].iloc[0]) - AVANT["S3"][h])
                / g(N0_v1, "CTH", h) for h in GROUPES)
        controle("eta_v1", "S3", "EV recalculées = résultats archivés (archives/avant_elasticites_ENNVM), / CTHO",
                 f"{e:.1e}", f"< {TOL}", e < TOL,
                 "la recalibration redonne les anciens résultats ; écart rapporté à CTHO (bruit de résolution) ; "
                 "S3 seulement, car S4 et S5 de l'archive ont été calculés avec l'ASD imposée (avant "
                 "l'exonération du 08/11/2026)")
    o.recalibrer_les(sigma_c, frisch_c)           # retour aux paramètres centraux
    return AVANT


# ---------------------------------------------------------------------------
# 2. Tableaux détaillés
# ---------------------------------------------------------------------------
def tableau(definitions, N, N0):
    """definitions : [(bloc, indicateur, indice, fonction niveaux -> valeur)] ->
    DataFrame : Base, niveaux simulés et variations en %."""
    lignes = []
    for bloc, ind, idx, f in definitions:
        base = f(N0)
        d = {"Bloc": bloc, "Indicateur": ind, "Indice": idx, "Base": base}
        for s in NOMS:
            d[s] = f(N[s])
        for s in NOMS:
            d[f"Var. {s} (%)"] = 100 * (d[s] / base - 1) if abs(base) > 1e-12 else float("nan")
        lignes.append(d)
    return pd.DataFrame(lignes)


def but_menages(n):
    return sum(g(n, "C", "but", h) for h in MENAGES)


def but_total(n):
    return but_menages(n) + g(n, "DIT", "but")


def tableaux_detailles(x, N, N0, t_taux, ttic0):
    produits, branches = list(x.ens["I"]), list(x.ens["J"])
    glob = tableau([
        ("Global", "PIB réel aux prix de base (indicateur principal)", "GDP_BP_REAL", lambda n: g(n, "GDP_BP_REAL")),
        ("Global", "PIB réel aux prix du marché (déflaté par l'IPC)", "GDP_MP_REAL", lambda n: g(n, "GDP_MP_REAL")),
        ("Global", "Indice des prix à la consommation", "PIXCON", lambda n: g(n, "PIXCON")),
        ("Global", "Déflateur du PIB", "PIXGDP", lambda n: g(n, "PIXGDP")),
        ("Global", "FBCF réelle", "GFCF_REAL", lambda n: g(n, "GFCF_REAL")),
        ("Global", "Épargne publique", "SG", lambda n: g(n, "SG")),
        ("Global", "Recettes de l'État", "YG", lambda n: g(n, "YG")),
        ("Global", "Subvention au butane payée (MDH)", "s' x assiette", lambda n: o.butane_fiscal(n, t_taux)[0]),
        ("Global", "Autres taxes sur le butane (MDH)", "t x assiette", lambda n: o.butane_fiscal(n, t_taux)[1]),
        ("Global", "ASD totale (MDH)", "ASDT", lambda n: g(n, "ASDT")),
        ("Global", "Importations totales (MDH, prix mondiaux)", "somme e.PWM.IM",
         lambda n: sum(g(n, "e") * g(n, "PWM", i) * g(n, "IM", i) for i in produits)),
        ("Global", "Exportations totales (MDH, FAB)", "somme PE_FOB.EXD",
         lambda n: sum(g(n, "PE_FOB", i) * g(n, "EXD", i) for i in produits)),
        ("Global", "Taux de salaire", "W(trav)", lambda n: g(n, "W", "trav")),
        ("Global", "Rendement du capital (capital mobile)", "RK(cap)", lambda n: g(n, "RK", "cap")),
    ], N, N0)
    but = tableau(
        [("Butane", "Prix acheteur du butane", "PC(but)", lambda n: g(n, "PC", "but")),
         ("Butane", "Prix de la bonbonne simulé (DH)", "40 x PC/PCO",
          lambda n: PRIX_BASE * g(n, "PC", "but") / g(N0, "PC", "but")),
         ("Butane", "Prix de la bonbonne implicite (DH)", "40 x (1+ttic)/(1+tticO)",
          lambda n: PRIX_BASE * (1 + g(n, "ttic", "but")) / (1 + ttic0)),
         ("Butane", "Taux net ttic(but)", "ttic", lambda n: g(n, "ttic", "but")),
         ("Butane", "Quantité totale demandée", "Q(but)", lambda n: g(n, "Q", "but")),
         ("Butane", "Demande finale des ménages (5 agents)", "somme C(but,h)", but_menages),
         ("Butane", "Importations", "IM(but)", lambda n: g(n, "IM", "but"))]
        + [("Butane", f"Demande des ménages {h.upper()}", f"C(but,{h})", lambda n, h=h: g(n, "C", "but", h))
           for h in GROUPES]
        + [("Butane", f"Demande intermédiaire {j.upper()}", f"DI(but,{j})", lambda n, j=j: g(n, "DI", "but", j))
           for j in branches if g(N0, "DI", "but", j) > 0], N, N0)

    def sectoriel(n, var, j):
        if var == "LD":
            return g(n, "LD", "trav", j)
        if var == "EX":
            return sum(g(n, "EX", j, i) for i in produits)
        return g(n, var, j)

    sect = tableau(
        [(f"Branche {j.upper()}", lib, f"{var}({j})", lambda n, var=var, j=j: sectoriel(n, var, j))
         for j in branches
         for var, lib in [("PP", "Coût unitaire PP"), ("PD", "Prix intérieur PD (produit de la branche)"),
                          ("XST", "Production XST"), ("VA", "Valeur ajoutée VA"), ("LD", "Travail LD"),
                          ("EX", "Exportations EX (somme sur i)")]]
        + [(f"Produit {i.upper()}", "Importations IM", f"IM({i})", lambda n, i=i: g(n, "IM", i)) for i in produits],
        N, N0)
    men = tableau(
        [(h.upper() + (" (hors bien-être)" if h == "isbl" else ""), lib, f"{var}({h}{',gvt' if var == 'TR' else ''})",
          lambda n, var=var, h=h: g(n, var, h, "gvt") if var == "TR" else g(n, var, h))
         for h in MENAGES
         for var, lib in [("YH", "Revenu total YH"), ("YDH", "Revenu disponible YDH"),
                          ("TR", "Transferts reçus de l'État TR(h,gvt)"), ("ASD", "dont ASD(h)"),
                          ("CTH", "Consommation CTH"), ("CTH_REAL", "Consommation réelle CTH_REAL"),
                          ("SH", "Épargne SH")]], N, N0)
    return {"Global": glob, "Butane": but, "Sectoriel": sect, "Menages": men}


def bien_etre(EV, N, N0):
    """Partie D : EV, taux de compensation (EV_s - EV_S3) / (-EV_S3), bien-être
    pondéré W = somme N_h ev_h (c̄ / c̄_h) (Atkinson, epsilon = 1) et somme non pondérée."""
    cth0 = {h: g(N0, "CTH", h) for h in MENAGES}
    cbar_h = {h: cth0[h] * 1e6 / NB[h] for h in GROUPES}                 # DH par ménage
    cbar = sum(cth0[h] for h in GROUPES) * 1e6 / sum(NB[h] for h in GROUPES)
    taux_comp = {s: {h: 100 * (EV[s][h] - EV["S3"][h]) / (-EV["S3"][h]) for h in GROUPES}
                 for s in ("S3", "S4", "S5", "S4_perte")}
    W = {s: sum(EV[s][h] * cbar / cbar_h[h] for h in GROUPES) for s in NOMS}
    W_np = {s: sum(EV[s][h] for h in GROUPES) for s in NOMS}
    lignes = []
    for h in MENAGES:
        mesures = [("EV (MDH)", lambda s: EV[s][h]), ("EV (% de CTHO)", lambda s: 100 * EV[s][h] / cth0[h])]
        if h != "isbl":
            mesures += [("EV (DH par ménage et par an)", lambda s: EV[s][h] * 1e6 / NB[h]),
                        ("ASD (DH par ménage et par an)", lambda s: g(N[s], "ASD", h) * 1e6 / NB[h]),
                        ("Taux de compensation (%)", lambda s: taux_comp[s][h] if s in taux_comp else float("nan"))]
        for mesure, f in mesures:
            lignes.append({"Ménage": h.upper() + (" (hors bien-être)" if h == "isbl" else ""), "Mesure": mesure,
                           **{s: f(s) for s in NOMS}})
    lignes.append({"Ménage": "4 GROUPES", "Mesure": "Somme non pondérée des EV (MDH)", **W_np})
    lignes.append({"Ménage": "4 GROUPES", "Mesure": "Bien-être pondéré W (MDH, Atkinson epsilon = 1)", **W})
    return pd.DataFrame(lignes), W, W_np


def table_avant_apres(AVANT, EV, N0):
    lignes = []
    for s in ("S3", "S4", "S5"):
        for h in GROUPES:
            cth0 = g(N0, "CTH", h)
            lignes.append({"Scénario": s, "Groupe": h.upper(),
                           "EV avant, élasticités v1 (% CTHO)": 100 * AVANT[s][h] / cth0,
                           "EV après, élasticités ENNVM (% CTHO)": 100 * EV[s][h] / cth0,
                           "EV avant (DH/ménage/an)": AVANT[s][h] * 1e6 / NB[h],
                           "EV après (DH/ménage/an)": EV[s][h] * 1e6 / NB[h],
                           "Écart (points de %)": 100 * (EV[s][h] - AVANT[s][h]) / cth0})
    return pd.DataFrame(lignes)


def synthese(EV, N, N0, subv, subv0, W, W_np, ttic0):
    """20 indicateurs clés (D3 : le PIB réel aux prix de base est l'indicateur principal)."""
    def v_pct(f):
        return {s: 100 * (f(N[s]) / f(N0) - 1) for s in NOMS}

    lignes = [
        ("Prix de la bonbonne implicite (DH)", {s: PRIX_BASE * (1 + g(N[s], "ttic", "but")) / (1 + ttic0) for s in NOMS}, "0.0"),
        ("Subvention au butane payée (MDH)", subv, "#,##0"),
        ("Subvention économisée (MDH)", {s: subv0 - subv[s] for s in NOMS}, "#,##0"),
        ("ASD totale ASDT (MDH)", {s: g(N[s], "ASDT") for s in NOMS}, "#,##0"),
        ("Demande de butane des ménages (var. %)", v_pct(but_menages), "0.0"),
        ("Épargne publique SG (var. %)", v_pct(lambda n: g(n, "SG")), "0.0"),
        ("PIB réel aux prix de base (var. %) - indicateur principal", v_pct(lambda n: g(n, "GDP_BP_REAL")), "0.00"),
        ("PIB réel aux prix du marché (var. %) - déflaté par l'IPC, qui monte avec le butane",
         v_pct(lambda n: g(n, "GDP_MP_REAL")), "0.00"),
        ("IPC PIXCON (var. %)", v_pct(lambda n: g(n, "PIXCON")), "0.00"),
        ("FBCF réelle (var. %)", v_pct(lambda n: g(n, "GFCF_REAL")), "0.00"),
    ]
    lignes += [(f"EV {h.upper()} (% de la consommation de base)",
                {s: 100 * EV[s][h] / g(N0, "CTH", h) for s in NOMS}, "0.00") for h in GROUPES]
    lignes += [(f"EV {h.upper()} (DH par ménage et par an)", {s: EV[s][h] * 1e6 / NB[h] for s in NOMS}, "#,##0")
               for h in GROUPES]
    lignes += [("Bien-être pondéré W des 4 groupes (MDH)", W, "#,##0"),
               ("Somme non pondérée des EV des 4 groupes (MDH)", W_np, "#,##0")]
    return lignes


def tableaux_rapport(N, N0, gam, cmin, t_taux, branches):
    """Partie E4 : 4 tableaux prêts pour le rapport, RECALCULÉS indépendamment
    des feuilles détaillées depuis les niveaux (vérifiés en F2). Chaque ligne
    porte une référence (feuille, indice[, niveau]) vers la valeur détaillée."""
    def pc(var, *ind):
        return {s: 100 * (g(N[s], var, *ind) / g(N0, var, *ind) - 1) for s in NOMS}

    T = []

    def bloc(titre, unite, lignes):
        T.append(("titre", titre, unite, {}))
        for lib, vals, ref in lignes:
            T.append(("ligne", lib, unite, vals, ref))

    bloc("Tableau 1 - Effets macroéconomiques", "variation en % par rapport à l'équilibre de base", [
        ("PIB réel aux prix de base", pc("GDP_BP_REAL"), ("Global", "GDP_BP_REAL")),
        ("PIB réel aux prix du marché (déflaté par l'IPC)", pc("GDP_MP_REAL"), ("Global", "GDP_MP_REAL")),
        ("Indice des prix à la consommation", pc("PIXCON"), ("Global", "PIXCON")),
        ("Déflateur du PIB", pc("PIXGDP"), ("Global", "PIXGDP")),
        ("FBCF réelle", pc("GFCF_REAL"), ("Global", "GFCF_REAL")),
        ("Épargne publique", pc("SG"), ("Global", "SG")),
        ("Recettes de l'État", pc("YG"), ("Global", "YG")),
        ("Taux de salaire", pc("W", "trav"), ("Global", "W(trav)")),
        ("Rendement du capital", pc("RK", "cap"), ("Global", "RK(cap)"))])
    bloc("Tableau 2 - Butane et budget de l'État", "variation en %, sauf unité indiquée", [
        ("Prix de la bonbonne de 12 kg (DH)", {s: PRIX_BASE * g(N[s], "PC", "but") / g(N0, "PC", "but") for s in NOMS},
         ("Butane", "40 x PC/PCO", "niveau")),
        ("Prix acheteur du butane", pc("PC", "but"), ("Butane", "PC(but)")),
        ("Demande de butane des ménages", {s: 100 * (sum(g(N[s], "C", "but", h) for h in MENAGES)
                                                     / sum(g(N0, "C", "but", h) for h in MENAGES) - 1) for s in NOMS},
         ("Butane", "somme C(but,h)")),
        ("Importations de butane", pc("IM", "but"), ("Butane", "IM(but)")),
        ("Subvention au butane payée (MDH)", {s: (t_taux - g(N[s], "ttic", "but")) * g(N[s], "TIC", "but")
                                              / g(N[s], "ttic", "but") for s in NOMS},
         ("Global", "s' x assiette", "niveau")),
        ("ASD totale (MDH)", {s: g(N[s], "ASDT") for s in NOMS}, ("Global", "ASDT", "niveau"))])
    bloc("Tableau 3 - Production par branche", "variation en % de la production XST",
         [(j.upper(), pc("XST", j), ("Sectoriel", f"XST({j})")) for j in branches])
    lignes4 = []
    for h in GROUPES:
        lignes4 += [
            (f"{h.upper()} : revenu disponible (%)", pc("YDH", h), ("Menages", f"YDH({h})")),
            (f"{h.upper()} : consommation réelle (%)", pc("CTH_REAL", h), ("Menages", f"CTH_REAL({h})")),
            (f"{h.upper()} : EV (% de la consommation de base)",
             {s: 100 * variation_equivalente(N[s], h, N0, gam, cmin) / g(N0, "CTH", h) for s in NOMS},
             ("BienEtre", h.upper(), "EV (% de CTHO)")),
            (f"{h.upper()} : EV (DH par ménage et par an)",
             {s: variation_equivalente(N[s], h, N0, gam, cmin) * 1e6 / NB[h] for s in NOMS},
             ("BienEtre", h.upper(), "EV (DH par ménage et par an)"))]
    bloc("Tableau 4 - Ménages et bien-être", "variation en %, EV en % ou en DH", lignes4)
    return T


def verifier_tableaux_rapport(T, detail, BIENETRE):
    """F2 : chaque valeur des tableaux du rapport = valeur des feuilles détaillées."""
    pire = 0.0
    for t in T:
        if t[0] != "ligne":
            continue
        vals, ref = t[3], t[4]
        if ref[0] == "BienEtre":
            ligne = BIENETRE[(BIENETRE["Ménage"] == ref[1]) & (BIENETRE["Mesure"] == ref[2])].iloc[0]
            attendu = {s: ligne[s] for s in NOMS}
        else:
            ligne = detail[ref[0]][detail[ref[0]]["Indice"] == ref[1]].iloc[0]
            attendu = {s: ligne[s] if len(ref) == 3 else ligne[f"Var. {s} (%)"] for s in NOMS}
        pire = max(pire, max(abs(vals[s] - attendu[s]) for s in NOMS))
    controle("central", "tous", "Tableaux_rapport = feuilles détaillées (recalcul indépendant)",
             f"{pire:.1e}", "< 1e-9", pire < 1e-9, "F2")


def coherence_et_explications(x, EV, N, N0, subv, subv0, sgo, W, W_np):
    """Contrôles de cohérence économique (signalés, jamais corrigés) et
    explications chiffrées des résultats contre-intuitifs."""
    print("\n" + "=" * 78 + "\nCohérence économique\n" + "=" * 78)
    fmt = lambda v: f"{v:,.0f}".replace(",", " ")
    dem = {s: but_total(N[s]) for s in NOMS}
    controle("central", "S1-S3", "demande totale de butane décroissante",
             " > ".join(fmt(v) for v in [but_total(N0), dem["S1"], dem["S2"], dem["S3"]]),
             "décroissante", but_total(N0) > dem["S1"] > dem["S2"] > dem["S3"], technique=False)
    controle("central", "S1-S3", "subvention payée décroissante (S3 = 0)",
             " > ".join(fmt(v) for v in [subv0, subv["S1"], subv["S2"], subv["S3"]]),
             "décroissante", subv0 > subv["S1"] > subv["S2"] and abs(subv["S3"]) < TOL, technique=False)
    controle("central", "S1-S3", "SG croissante",
             " < ".join(fmt(v) for v in [sgo] + [g(N[s], "SG") for s in ("S1", "S2", "S3")]),
             "croissante", sgo < g(N["S1"], "SG") < g(N["S2"], "SG") < g(N["S3"], "SG"), technique=False)
    for s in ("S1", "S2", "S3"):
        controle("central", s, "EV < 0 pour les 4 groupes sans recyclage",
                 " ; ".join(f"{h.upper()} {fmt(EV[s][h])}" for h in GROUPES), "< 0",
                 all(EV[s][h] < 0 for h in GROUPES), technique=False)
    for s in NOMS:
        dq = 100 * (but_menages(N[s]) / but_menages(N0) - 1)
        dp = 100 * (g(N[s], "PC", "but") / g(N0, "PC", "but") - 1)
        controle("central", s, "élasticité-prix implicite de la demande de butane des ménages",
                 f"{dq / dp:.3f} ({dq:+.2f} % / {dp:+.2f} %)", f"pour information : {o.ELASTICITE_REF}", True,
                 "Verme et El-Massnaoui (2015) ; LES : élasticités ENNVM, Frisch -3,54 (littérature)",
                 technique=False)

    n3 = N["S3"]
    tr = lambda n: sum(g(n, "TR", a, x.gvt) for a in x.ens["AGNG"])
    information("central", "S3", "Gain d'épargne publique inférieur à la subvention économisée",
                f"dSG {fmt(g(n3, 'SG') - sgo)} ; subvention économisée {fmt(subv0 - subv['S3'])} ; hausse des "
                f"transferts publics {fmt(tr(n3) - tr(N0))}",
                "Les transferts de l'État sont indexés sur PIXCON (EQ50, eta = 1) ; G est fixe en valeur nominale.")
    information("central", "S1-S5", "PIB réel aux prix du marché en baisse, PIB réel aux prix de base stable",
                f"S3 : GDP_MP_REAL {100 * (g(n3, 'GDP_MP_REAL') / g(N0, 'GDP_MP_REAL') - 1):+.3f} % ; "
                f"GDP_BP_REAL {100 * (g(n3, 'GDP_BP_REAL') / g(N0, 'GDP_BP_REAL') - 1):+.3f} %",
                "GDP_MP_REAL = GDP_MP / PIXCON (EQ97) : effet de déflateur ; l'indicateur principal est le PIB "
                "réel aux prix de base (D3).")
    ecart_asd_et_subvention(x, N, N0, subv, subv0)
    information("central", "S1-S5", "Demande intermédiaire de butane presque insensible au prix",
                f"S3 : DI(but,agr) {100 * (g(n3, 'DI', 'but', 'agr') / g(N0, 'DI', 'but', 'agr') - 1):+.2f} % ; "
                f"PD(agr) {100 * (g(n3, 'PD', 'agr') / g(N0, 'PD', 'agr') - 1):+.2f} %",
                "Consommations intermédiaires en Leontief (EQ9) : pas de substitution.")
    ordre_w = sorted(("S4", "S5", "S4_perte"), key=lambda s: -W[s])
    ordre_np = sorted(("S4", "S5", "S4_perte"), key=lambda s: -W_np[s])
    information("central", "S4/S5", "Classement selon la pondération du bien-être",
                f"pondéré : {' > '.join(ordre_w)} ; non pondéré : {' > '.join(ordre_np)}",
                "Atkinson epsilon = 1 : un dirham reçu par un ménage deux fois plus pauvre compte deux fois plus.")


def lire_archive_exoneration():
    """Synthese et BienEtre de l'archive calculée avec l'ASD imposée (avant EQ35 et EQ48 sur YH - ASD)."""
    synth = pd.read_excel(chemins.ARCHIVE_AVANT_EXONERATION, sheet_name="Synthese").set_index("Indicateur")
    synth.columns = [c.split(" - ")[0] for c in synth.columns]
    return synth, pd.read_excel(chemins.ARCHIVE_AVANT_EXONERATION, sheet_name="BienEtre")


def ecart_asd_et_subvention(x, N, N0, subv, subv0):
    """INFO : ASD totale et subvention économisée, après l'exonération de l'ASD.

    Avec SG = SGO et G fixe, le budget de l'État (EQ22, EQ43) donne exactement :
    ASDT - subvention économisée = (hausse des recettes, hors subvention du butane)
                                   - (hausse des autres transferts publics, indexés sur PIXCON).
    """
    fmt = lambda v: f"{v:+,.0f}".replace(",", " ")
    tr_gvt = lambda n: sum(g(n, "TR", a, x.gvt) for a in x.ens["AGNG"]) - g(n, "ASDT")   # hors ASD
    vers = lambda n: sum(g(n, "TR", x.gvt, h) for h in MENAGES)
    postes = [("impôts sur les produits hors subvention du butane (taxes sur la dépense, dont celle de l'ASD)",
               lambda n: g(n, "TPRCTS"), True),
              ("impôt sur le revenu des ménages", lambda n: g(n, "TDHT"), False),
              ("versements des ménages à l'État", vers, False),
              ("impôt sur les sociétés", lambda n: g(n, "TDFT"), False),
              ("impôts sur la production", lambda n: g(n, "TPRODN"), False),
              ("revenus du capital de l'État", lambda n: g(n, "YGK"), False),
              ("autres transferts reçus par l'État", lambda n: g(n, "YGTR") - vers(n), False),
              ("transferts publics hors ASD, indexés sur PIXCON (signe -)", lambda n: -tr_gvt(n), False),
              ("consommation publique G (signe -)", lambda n: -g(n, "G"), False),
              ("épargne publique SG (signe -)", lambda n: -g(n, "SG"), False)]
    synth_avant = lire_archive_exoneration()[0] if chemins.ARCHIVE_AVANT_EXONERATION.exists() else None
    for s in ("S4", "S5", "S4_perte"):
        economie = subv0 - subv[s]
        ecart = g(N[s], "ASDT") - economie
        contrib = [(lib, f(N[s]) - f(N0) - (economie if hors_subv else 0)) for lib, f, hors_subv in postes]
        residu = ecart - sum(v for _, v in contrib)
        controle("central", s, "décomposition de ASDT - subvention économisée (budget de l'État)",
                 f"{residu:.1e}", f"< {TOL}", abs(residu) < TOL, "identité comptable EQ22 + EQ43")
        avant = ""
        if synth_avant is not None:
            e_av = synth_avant.loc["ASD totale ASDT (MDH)", s] - synth_avant.loc["Subvention économisée (MDH)", s]
            avant = f" ; avant exonération (ASD imposée) : {fmt(e_av)}"
        verdict = ("l'ASD totale reste supérieure à la subvention économisée" if ecart > 0 else
                   "l'ASD totale devient inférieure à la subvention économisée")
        principaux = sorted((c for c in contrib if abs(c[1]) >= 0.5), key=lambda c: -abs(c[1]))
        information("central", s, "ASD totale et subvention économisée (ASD exonérée d'IR et de versements)",
                    f"ASDT - subvention économisée = {fmt(ecart)} MDH{avant}",
                    f"Après exonération, {verdict}. Avec SG = SGO et G fixe, l'écart est exactement : "
                    + " ; ".join(f"{lib} {fmt(v)}" for lib, v in principaux) + ".")


def correction_asd(N, BIENETRE):
    """Tableau avant / après l'exonération de l'ASD (S4, S5, S4_perte) et contrôle :
    S1 à S3 n'ont pas d'ASD et doivent être identiques à l'archive."""
    if not chemins.ARCHIVE_AVANT_EXONERATION.exists():
        return pd.DataFrame()
    synth_av, be_av = lire_archive_exoneration()
    # Contrôle : la correction ne touche que les scénarios avec ASD
    be_ap = BIENETRE.set_index(["Ménage", "Mesure"])
    be_av_i = be_av.set_index(["Ménage", "Mesure"])
    e = max(abs(be_ap.loc[k, s] - be_av_i.loc[k, s]) / max(1.0, abs(be_av_i.loc[k, s]))
            for k in be_ap.index for s in ("S1", "S2", "S3") if pd.notna(be_av_i.loc[k, s]))
    controle("central", "S1-S3", "S1 à S3 identiques aux résultats avant exonération (pas d'ASD)",
             f"{e:.1e}", f"< {TOL}", e < TOL, f"archive : {chemins.ARCHIVE_AVANT_EXONERATION.relative_to(chemins.RACINE)}")

    lignes = []

    def ajouter(s, indicateur, groupe, avant, apres):
        lignes.append({"Scénario": s, "Indicateur": indicateur, "Groupe": groupe,
                       "Avant : ASD imposée": avant, "Après : ASD exonérée": apres, "Écart": apres - avant})

    for s in ("S4", "S5", "S4_perte"):
        ajouter(s, "ASD totale ASDT (MDH)", "total", synth_av.loc["ASD totale ASDT (MDH)", s], g(N[s], "ASDT"))
        for mesure in ("ASD (DH par ménage et par an)", "EV (% de CTHO)", "EV (DH par ménage et par an)",
                       "Taux de compensation (%)"):
            for h in GROUPES:
                ajouter(s, mesure, h.upper(), be_av_i.loc[(h.upper(), mesure), s], be_ap.loc[(h.upper(), mesure), s])
        for mesure in ("Bien-être pondéré W (MDH, Atkinson epsilon = 1)", "Somme non pondérée des EV (MDH)"):
            ajouter(s, mesure, "4 groupes", be_av_i.loc[("4 GROUPES", mesure), s], be_ap.loc[("4 GROUPES", mesure), s])
    return pd.DataFrame(lignes)


def hypotheses_restantes(x):
    """Paramètres PAR encore « À VALIDER » (cellules orange ou rouges de PAR)."""
    import openpyxl
    ws = openpyxl.load_workbook(chemins.RACINE / x.CONFIG["fichier_par"])[x.CONFIG["feuille_par"]]
    lignes, bloc, entete, col_statut = [], None, {}, None
    for r in range(1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and "indexed in" in a:
            bloc = {"j": "PARJ", "i": "PARI", "j,i": "PARJI", "ag": "PARAG"}[a.split("indexed in")[1].strip().lower()]
            entete = {c: ws.cell(r + 1, c).value for c in range(2, ws.max_column + 1) if ws.cell(r + 1, c).value}
            col_statut = max(entete) + 2
            continue
        if bloc is None or a is None:
            continue
        a_valider = [str(entete[c]) for c in entete if str(ws.cell(r, c).fill.fgColor.rgb)[-6:] in ("FCE4D6", "F4B084")]
        if a_valider:
            role = ("Sans effet dans ces résultats" if bloc in ("PARI", "PARJI") else
                    "Détermine CMIN, donc l'élasticité-prix des ménages (LES) et l'EV" if a == "frisch" else
                    "Sans effet : consommation nulle des ménages" if str(a).upper() == "MIN" else
                    "Élasticité-revenu d'ISBL (agent hors bien-être) : parts marginales d'ISBL")
            lignes.append({"Bloc": bloc, "Paramètre / ligne": a, "Agents ou colonnes": ", ".join(a_valider),
                           "Valeur": ws.cell(r, min(c for c in entete if str(entete[c]) in a_valider)).value,
                           "Statut / source": ws.cell(r, col_statut).value, "Rôle dans ces résultats": role})
    return pd.DataFrame(lignes)


def parametres_asd(RES, N):
    p = o.EFFECTIFS.reset_index().rename(columns={
        "groupe": "Groupe", "milieu": "Milieu", "population_2014": "Population pondérée 2014 (personnes)",
        "menages_2014": "Ménages estimés 2014 (pop x ménages/personnes de l'échantillon)",
        "taille_moyenne": "Taille moyenne estimée", "part_dans_milieu": "Part des ménages du milieu",
        "menages_milieu_rgph2024": "Ménages du milieu, RGPH 2024", "effectif_2024": "Ménages retenus (2024)"})
    p["Groupe"] = p["Groupe"].str.upper()
    for s in ("S4", "S5", "S4_perte"):
        p[f"part(h) {s}"] = [RES[s]["parts"][h] for h in GROUPES]
        p[f"ASD {s} (DH par ménage et par an)"] = [g(N[s], "ASD", h) * 1e6 / NB[h] for h in GROUPES]
    return p


NOTES_ASD = [
    ("Sources", True),
    ("Ménages par milieu : " + donnees.SOURCE_RGPH_2024 + ".", False),
    (f"Répartition 40/60 dans chaque milieu : {chemins.MICRO_ENNVM.relative_to(chemins.RACINE)} (ENNVM 2014, "
     "phase S14) : population pondérée par décile et milieu, effectifs d'échantillon de personnes et de ménages.", False),
    ("Méthode : ménages(décile) = population pondérée 2014 x ménages / personnes de l'échantillon ; part du "
     "groupe dans son milieu appliquée aux ménages RGPH 2024 (choix de l'utilisateur). Estimation, pas un "
     "comptage officiel par groupe.", False),
    ("Note de méthode (A2) : les groupes 40/60 sont définis À L'INTÉRIEUR de chaque milieu (40 % les plus "
     "modestes des ruraux, 40 % les plus modestes des urbains, en personnes), alors que l'ASD réelle cible un "
     "seuil national (score RSU). Le modèle aide "
     f"{(NB['hr40'] + NB['hu40']) / 1e6:.2f} millions de ménages (HR40 + HU40) en S4.".replace(".", ",", 1), False),
    ("S4 : part(h) proportionnelle aux ménages de HR40 et HU40 ; S5 : aux ménages des 4 groupes ; S4_perte : "
     "à la perte de S3 (-EV) ; isbl : 0. Dans S4 et S5, chaque ménage d'un groupe aidé reçoit le même montant.", False),
    ("L'ASD est exonérée d'impôt sur le revenu et de versements à l'État : EQ35 et EQ48 portent sur YH - ASD "
     "(modification du 08/11/2026 ; résultats antérieurs dans archives/avant_exoneration_ASD).", False)]


# ---------------------------------------------------------------------------
# 3. Classeur resultats_scenarios.xlsx
# ---------------------------------------------------------------------------
def ecrire_classeur(SYNTHESE, detail, BIENETRE, AVANT_APRES, CORRECTION, params, hyp, T):
    mf = o.mettre_en_forme
    ctrl, resol = pd.DataFrame(o.CONTROLES), pd.DataFrame(o.RESOLUTIONS)
    with pd.ExcelWriter(chemins.RESULTATS_SCENARIOS, engine="openpyxl") as xl:
        pd.DataFrame([{"Indicateur": n, **v} for n, v, _ in SYNTHESE]).to_excel(xl, sheet_name="Synthese", index=False)
        for nom, df in detail.items():
            df.to_excel(xl, sheet_name=nom, index=False)
        BIENETRE.to_excel(xl, sheet_name="BienEtre", index=False)
        AVANT_APRES.to_excel(xl, sheet_name="Avant_apres", index=False)
        CORRECTION.to_excel(xl, sheet_name="Correction_ASD", index=False)
        params.to_excel(xl, sheet_name="Parametres_ASD", index=False)
        o.ecrire_controles(xl, "Controles", ctrl, resol)
        hyp.to_excel(xl, sheet_name="Hypotheses_restantes", index=False)
        wb = xl.book

        ws = wb["Synthese"]
        mf(ws, {"A": 62, **{chr(66 + k): 16 for k in range(6)}})
        for r, (_, _, fmt) in enumerate(SYNTHESE, start=2):
            for c in range(2, 2 + len(NOMS)):
                ws.cell(r, c).number_format = fmt
        for k, s in enumerate(NOMS):
            ws.cell(1, 2 + k).value = f"{s} - {SCENARIOS[s]['libelle']}"
        ws.row_dimensions[1].height = 75
        for nom in detail:
            mf(wb[nom], {"A": 22, "B": 46, "C": 24, **{chr(68 + k): 13 for k in range(13)}})
        mf(wb["BienEtre"], {"A": 24, "B": 46, **{chr(67 + k): 14 for k in range(6)}})
        mf(wb["Avant_apres"], {chr(65 + k): 22 for k in range(7)})
        mf(wb["Correction_ASD"], {"A": 11, "B": 46, "C": 11, "D": 20, "E": 20, "F": 14})
        ws = wb["Parametres_ASD"]
        mf(ws, {chr(65 + k): 20 for k in range(15)},
           formats={"Part des ménages du milieu": "0.0000", "part(h) S4": "0.0000", "part(h) S5": "0.0000",
                    "part(h) S4_perte": "0.0000", "Taille moyenne estimée": "0.000"})
        r = ws.max_row + 2
        for texte, gras in NOTES_ASD:
            ws.cell(r, 1, texte).font = Font(bold=gras)
            r += 1
        mf(wb["Hypotheses_restantes"], {"A": 8, "B": 14, "C": 34, "D": 10, "E": 80, "F": 80})
        ecrire_tableaux_rapport(wb, T)


def ecrire_tableaux_rapport(wb, T):
    ws = wb.create_sheet("Tableaux_rapport", 1)
    ws["A1"] = "Tableaux pour le rapport (variations en %, 1 décimale) - calculés indépendamment des feuilles détaillées"
    ws["A1"].font = Font(bold=True, size=12)
    r = 3
    for t in T:
        if t[0] == "titre":
            r += 1
            ws.cell(r, 1, f"{t[1]} ({t[2]})").font = Font(bold=True, size=11, color="1F4E79")
            r += 1
            ws.cell(r, 1, "Indicateur")
            for k, s in enumerate(NOMS):
                ws.cell(r, 2 + k, s)
            for c in ws[r]:
                c.font, c.fill = o.GRAS, o.ENTETE
        else:
            r += 1
            ws.cell(r, 1, t[1])
            for k, s in enumerate(NOMS):
                c = ws.cell(r, 2 + k, t[3][s])
                c.number_format = "0.0" if "DH par ménage" not in t[1] and "MDH" not in t[1] else "#,##0"
    r += 2
    for note in ["Scénarios : " + " ; ".join(f"{s} = {SCENARIOS[s]['libelle']}" for s in NOMS),
                 "Le PIB réel aux prix du marché est déflaté par l'IPC, qui monte avec le prix du butane ; "
                 "l'indicateur principal est le PIB réel aux prix de base.",
                 "EV : variation équivalente (LES), en % de la consommation de base du groupe ou en DH par "
                 "ménage et par an (effectifs RGPH 2024 x ENNVM 2014)."]:
        ws.cell(r, 1, note)
        r += 1
    ws.column_dimensions["A"].width = 58
    for k in range(len(NOMS)):
        ws.column_dimensions[chr(66 + k)].width = 12


# ---------------------------------------------------------------------------
# Programme principal
# ---------------------------------------------------------------------------
def main():
    chemins.creer_dossiers()
    x = o.charger_modele()

    print("=" * 78 + "\n0. Taux du butane et paramètres\n" + "=" * 78)
    ttic0, t_taux = taux_butane(x)
    sigma_c, frisch_c = o.par_brut()
    verifier_recalibration(sigma_c, frisch_c)
    N0 = o.tests_base("central")
    sgo = g(N0, "SG")
    gam, cmin = o.gamma_actuel(), o.cmin_actuel()

    print("\n" + "=" * 78 + "\n1. Scénarios centraux\n" + "=" * 78)
    RES, EV = scenarios_centraux(N0, gam, cmin, sgo)

    print("\n" + "=" * 78 + "\n2. Avant / après (élasticités v1)\n" + "=" * 78)
    AVANT = avant_apres(sigma_c, frisch_c, sgo)

    print("\n" + "=" * 78 + "\n3. Indicateurs et classeur\n" + "=" * 78)
    N = {s: RES[s]["N"] for s in NOMS}
    subv0 = o.butane_fiscal(N0, t_taux)[0]
    subv = {s: o.butane_fiscal(N[s], t_taux)[0] for s in NOMS}
    detail = tableaux_detailles(x, N, N0, t_taux, ttic0)
    BIENETRE, W, W_np = bien_etre(EV, N, N0)
    T = tableaux_rapport(N, N0, gam, cmin, t_taux, list(x.ens["J"]))
    verifier_tableaux_rapport(T, detail, BIENETRE)
    coherence_et_explications(x, EV, N, N0, subv, subv0, sgo, W, W_np)
    CORRECTION = correction_asd(N, BIENETRE)
    SYNTHESE = synthese(EV, N, N0, subv, subv0, W, W_np, ttic0)
    ecrire_classeur(SYNTHESE, detail, BIENETRE, table_avant_apres(AVANT, EV, N0), CORRECTION,
                    parametres_asd(RES, N), hypotheses_restantes(x), T)
    print(f"\nÉcrit : {chemins.RESULTATS_SCENARIOS.relative_to(chemins.RACINE)}")
    with pd.option_context("display.width", 220, "display.max_columns", 10):
        print(pd.DataFrame([{"Indicateur": n, **v} for n, v, _ in SYNTHESE]).set_index("Indicateur").round(2).to_string())


if __name__ == "__main__":
    main()
