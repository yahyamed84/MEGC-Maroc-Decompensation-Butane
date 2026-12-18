"""
construire_mcs.py - Passage de la MCS 2023 du HCP au format PEP « 4D »
========================================================================

Projet MEGC INSEA : décompensation du gaz butane et aide sociale directe (ASD).

Entrée  : MCS2023B14.xlsx (MCS 2023 du HCP, base 2014, millions de DH)
Sorties : MCS_PEP_2023.xlsx
            - feuille SAM          : MCS agrégée au format PEP (lue par exter.py)
            - feuille PAR          : paramètres libres (même structure que VAL_PAR)
            - feuille Hypotheses   : toutes les hypothèses chiffrées et leurs sources
            - feuille Controles    : équilibre des comptes, PIB, solde budgétaire
            - feuille Correspondance : codes HCP -> comptes du modèle

Version 1 : UN SEUL ménage (MEN = S14 + S15). Le découpage en 4 ménages
(HRP, HUP, HRR, HUR) viendra dans la version 2, à partir de l'ENNVM 2022.

Étapes (chaque étape conserve l'équilibre de la MCS) :
  1. lecture de la MCS du HCP ;
  2. reclassements préalables : variation de stocks, taxes sur produits
     (TI / TM), impôts directs (TD) ;
  3. agrégation (10 branches, 10 produits) et regroupement des secteurs
     institutionnels en agents (MEN, FIRM, GVT, ROW) et du bloc capital en INV ;
     suppression des flux internes à un même agent ;
  4. séparation du produit CD0 en BUT (butane) et PPR (autres produits
     pétroliers) ;
  5. exportations : passage des ventes au RDM en comptes J x X et X x ROW
     (les réexportations sont déduites des importations) ;
  6. contrôles et écriture du fichier Excel.

Usage : python construire_mcs.py [chemin_MCS_HCP] [fichier_sortie]
"""

import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ============================================================================
# 0. HYPOTHÈSES (modifiables) - chaque valeur est documentée dans la feuille
#    « Hypotheses » du fichier produit
# ============================================================================
HYP = {
    # --- Butane (année 2023) -------------------------------------------------
    "bonbonnes_12kg": 234.2e6,     # équivalent bonbonnes de 12 kg consommées
    "prix_12kg": 40.0,             # prix de vente réglementé (DH)
    "subvention_but": 16700.0,     # charge de compensation butane (MDH)
    "part_marges_prix": 0.438,     # marges d'emplissage et de distribution
                                   # en part du prix de vente (Cour des comptes)
    # Répartition des emplois de butane (au prix d'acquisition)
    "usages_but": {"men": 0.80, "agr": 0.15, "ser": 0.03, "iaa": 0.01, "ind": 0.01},
    # --- Fiscalité 2023 (TGR, recettes nettes, MDH) --------------------------
    "IS": 62293.0,                 # impôt sur les sociétés -> TD des entreprises
    "IR": 50731.0,                 # impôt sur le revenu -> TD des ménages
    "droits_douane": 15578.0,      # droits de douane -> compte TM
    "produits_tm": ["agr", "iaa", "ind"],  # produits portant les droits de douane
    # --- Exportations ---------------------------------------------------------
    # Part maximale de la production d'un produit pouvant être exportée ; au-delà,
    # l'excédent est traité comme une réexportation (déduite des importations).
    "part_max_export": 0.95,
}

# ============================================================================
# Correspondances HCP -> modèle
# ============================================================================
PRODUITS = {
    "A00": "agr", "A05": "agr", "B00": "min", "CA0": "iaa",
    "CB0": "ind", "CC0": "ind", "CD0": "ppr", "CE0": "ind", "CF0": "ind",
    "CG0": "ind", "CH0": "ind", "CI0": "ind", "CJ0": "ind", "CK0": "ind",
    "CL0": "ind", "CM0": "ind", "DE0": "ene", "F00": "btp",
    "G00": "ctr", "H00": "ctr",
    "I00": "ser", "J00": "ser", "K00": "ser", "L68": "ser", "MN0": "ser",
    "RS0": "ser", "U99": "ser", "O84": "snm", "PQ8": "snm",
}
LIBELLES = {
    "agr": "Agriculture, sylviculture et pêche",
    "min": "Industries extractives",
    "iaa": "Industries alimentaires et tabac",
    "ind": "Autres industries manufacturières",
    "ppr": "Produits pétroliers raffinés (hors butane)",
    "but": "Gaz butane",
    "ene": "Électricité, gaz et eau",
    "btp": "Bâtiment et travaux publics",
    "ctr": "Commerce et transport (services de marges)",
    "ser": "Autres services marchands",
    "snm": "Administration publique, éducation, santé",
}
BRANCHES = ["agr", "min", "iaa", "ind", "ppr", "ene", "btp", "ctr", "ser", "snm"]
BIENS = BRANCHES[:4] + ["ppr", "but"] + BRANCHES[5:]
SECTEURS = {"S11": "firm", "S12": "firm", "S13": "gvt", "S14": "men", "S15": "men"}

ICI = Path(__file__).resolve().parent


# ============================================================================
# 1. Lecture de la MCS du HCP
# ============================================================================
def lire_mcs_hcp(fichier):
    """Retourne un dict {(compte_ligne, compte_col): valeur}, comptes = (bloc, code).

    Blocs : P (produits), A (activités), F (facteurs), PI (revenus primaires),
    SD (distribution secondaire), UI (utilisation du revenu), CAP (capital),
    AN2, FBCF, FIN (financier), RDM (Courant / Capital).
    """
    ws = openpyxl.load_workbook(fichier, data_only=True)["Feuil1"]
    blocs = {
        "Biens et service": "P", "Biens et services": "P", "Production": "A",
        "Exploitation": "F", "Affactation du revenu primaire": "PI",
        "Affectation des revenus primaires": "PI",
        "Distribution secondaire du revenu": "SD", "Utilisation du revenu": "UI",
        "Capital": "CAP", "AN2": "AN2", "FBCF": "FBCF", "Financier": "FIN",
        "RDM": "RDM", "Reste du monde": "RDM",
    }
    synonymes = {"Autr.I-sub": "Autr I -sub", "courant": "Courant",
                 "capital": "Capital", "Besoin. fin": "Cap.fin"}

    colonnes, bloc = {}, None
    for c in range(3, 95):
        if ws.cell(4, c).value:
            bloc = blocs[ws.cell(4, c).value.strip()]
        code = ws.cell(5, c).value
        if bloc == "FBCF":
            colonnes[c] = ("FBCF", "FBCF")
        elif code is not None and str(code).strip() != "Total":
            code = str(code).strip()
            colonnes[c] = (bloc, synonymes.get(code, code))
    lignes, bloc = {}, None
    for r in range(6, 99):
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        if a:
            bloc = blocs[a.strip()]
        if bloc in ("AN2", "FBCF"):
            lignes[r] = (bloc, bloc)
        elif b is not None and str(b).strip() != "Total":
            b = str(b).strip()
            lignes[r] = (bloc, synonymes.get(b, b))

    mcs = defaultdict(float)
    for r, lig in lignes.items():
        for c, col in colonnes.items():
            v = ws.cell(r, c).value
            if isinstance(v, (int, float)) and v != 0:
                mcs[(lig, col)] += float(v)
    return mcs


def totaux(mcs):
    lig, col = defaultdict(float), defaultdict(float)
    for (r, c), v in mcs.items():
        lig[r] += v
        col[c] += v
    return lig, col


def verifier_equilibre(mcs, etape, tol=0.5):
    lig, col = totaux(mcs)
    ecarts = {k: lig[k] - col[k] for k in set(lig) | set(col)
              if abs(lig[k] - col[k]) > tol}
    if ecarts:
        raise ValueError(f"MCS déséquilibrée après « {etape} » : {ecarts}")


# ============================================================================
# 2. Reclassements préalables (sur la MCS du HCP)
# ============================================================================
def reclasser(mcs, hyp):
    m = defaultdict(float, mcs)
    S13PI, TI, TM, TD = ("PI", "S13"), ("TAX", "TI"), ("TAX", "TM"), ("TAX", "TD")
    VSTK = ("VSTK", "VSTK")

    # a) Variation de stocks : Produit x Capital(Sk) -> Produit x VSTK, VSTK x Capital(Sk)
    for (r, c), v in list(m.items()):
        if r[0] == "P" and c[0] == "CAP":
            del m[(r, c)]
            m[(r, VSTK)] += v
            m[(VSTK, c)] += v

    # b) Impôts nets sur les produits : S13 x Produit -> TI x Produit, S13 x TI
    for (r, c), v in list(m.items()):
        if r == S13PI and c[0] == "P":
            del m[(r, c)]
            m[(TI, c)] += v
            m[(S13PI, TI)] += v

    # c) Droits de douane (TM) : répartis au prorata des importations des
    #    produits listés, prélevés sur leurs impôts nets
    imports = {}
    for code, prod in PRODUITS.items():
        if prod in hyp["produits_tm"]:
            imports[code] = m.get((("RDM", "Courant"), ("P", code)), 0.0)
    base = sum(imports.values())
    for code, imp in imports.items():
        tm = hyp["droits_douane"] * imp / base
        m[(TI, ("P", code))] -= tm
        m[(TM, ("P", code))] += tm
        m[(S13PI, TI)] -= tm
        m[(S13PI, TM)] += tm

    # d) Impôts directs (TD) : extraits des versements courants à S13
    #    IS au prorata des versements de S11 et S12, IR versé par S14
    S13SD = ("SD", "S13")
    vers_firm = {s: m[(S13SD, ("SD", s))] for s in ("S11", "S12")}
    for s, v in vers_firm.items():
        td = hyp["IS"] * v / sum(vers_firm.values())
        m[(S13SD, ("SD", s))] -= td
        m[(TD, ("SD", s))] += td
        m[(S13SD, TD)] += td
    m[(S13SD, ("SD", "S14"))] -= hyp["IR"]
    m[(TD, ("SD", "S14"))] += hyp["IR"]
    m[(S13SD, TD)] += hyp["IR"]

    m = defaultdict(float, {k: v for k, v in m.items() if abs(v) > 1e-9})
    verifier_equilibre(m, "reclassements")
    return m


# ============================================================================
# 3. Agrégation et regroupement des agents
# ============================================================================
def compte_modele(compte):
    bloc, code = compte
    if bloc == "P":
        return ("I", PRODUITS[code])
    if bloc == "A":
        return ("J", PRODUITS[code])
    if bloc == "F":
        return {"R.salariés": ("L", "trav"), "EBE": ("K", "cap"),
                "Autr I -sub": ("AG", "gvt")}[code]
    if bloc in ("PI", "SD", "UI"):
        return ("AG", SECTEURS[code])
    if bloc in ("CAP", "AN2", "FBCF", "FIN"):
        return ("OTH", "inv")
    if bloc == "RDM":
        return ("AG", "row") if code == "Courant" else ("OTH", "inv")
    if bloc == "VSTK":
        return ("OTH", "vstk")
    if bloc == "TAX":
        return ("AG", code.lower())
    raise KeyError(compte)


def agreger(mcs):
    agg = defaultdict(float)
    for (r, c), v in mcs.items():
        r2, c2 = compte_modele(r), compte_modele(c)
        if r2 != c2:                       # flux interne à un même compte : supprimé
            agg[(r2, c2)] += v
    agg = defaultdict(float, {k: v for k, v in agg.items() if abs(v) > 1e-9})
    verifier_equilibre(agg, "agrégation")
    return agg


# ============================================================================
# 4. Séparation du butane (BUT) du reste de CD0 (PPR)
# ============================================================================
def separer_butane(m, hyp):
    I_PPR, I_BUT = ("I", "ppr"), ("I", "but")
    valeur = hyp["bonbonnes_12kg"] * hyp["prix_12kg"] / 1e6          # MDH, prix d'acquisition
    marges = hyp["part_marges_prix"] * valeur
    subv = hyp["subvention_but"]
    imports = valeur - marges + subv                                 # coût CAF implicite

    # Colonne BUT (ressources) : importations, marges (CTR), subvention (TI < 0)
    for ligne, v in [(("AG", "row"), imports), (("I", "ctr"), marges), (("AG", "ti"), -subv)]:
        m[(ligne, I_BUT)] += v
        m[(ligne, I_PPR)] -= v
        if m[(ligne, I_PPR)] < -1e-6 and ligne != ("AG", "ti"):
            raise ValueError(f"PPR négatif pour {ligne}")
    # Ligne BUT (emplois)
    for qui, part in hyp["usages_but"].items():
        col = ("AG", qui) if qui == "men" else ("J", qui)
        v = part * valeur
        m[(I_BUT, col)] += v
        m[(I_PPR, col)] -= v
        if m[(I_PPR, col)] < -1e-6:
            raise ValueError(f"Emploi de PPR négatif pour {col}")
    verifier_equilibre(m, "séparation du butane")
    return {"valeur": valeur, "marges": marges, "subvention": subv, "importations": imports}


# ============================================================================
# 5. Exportations au format PEP (J x X, X x ROW)
# ============================================================================
def traiter_exportations(m, hyp):
    ROW = ("AG", "row")
    journal = []
    for i in BIENS:
        I = ("I", i)
        E = m.pop((I, ROW), 0.0)
        if E == 0:
            continue
        prod = {j: m.get((("J", j), I), 0.0) for j in BRANCHES}
        total = sum(v for v in prod.values() if v > 0)
        reexport = max(0.0, E - hyp["part_max_export"] * total)
        if reexport > 0:                     # réexportations : déduites des importations
            if m[(ROW, I)] < reexport:
                raise ValueError(f"Réexportations de {i} > importations")
            m[(ROW, I)] -= reexport
        Ex = E - reexport
        for j, v in prod.items():
            if v > 0:
                ex_j = Ex * v / total
                m[(("J", j), I)] -= ex_j
                m[(("J", j), ("X", i))] += ex_j
        m[(("X", i), ROW)] += Ex
        journal.append((i, E, Ex, reexport, total))
    verifier_equilibre(m, "exportations")
    return journal


# ============================================================================
# 6. Contrôles macroéconomiques
# ============================================================================
def controles(m):
    g = lambda r, c: m.get((r, c), 0.0)
    J = [("J", j) for j in BRANCHES]
    I = [("I", i) for i in BIENS]
    VA = sum(g(("L", "trav"), j) + g(("K", "cap"), j) for j in J)
    TIP = sum(g(("AG", "gvt"), j) for j in J)
    TPRCTS = sum(g(("AG", "ti"), i) + g(("AG", "tm"), i) for i in I)
    pib_rev = VA + TIP + TPRCTS
    agents = [("AG", a) for a in ("men", "gvt")]
    C = sum(g(i, a) for i in I for a in agents)
    INV = sum(g(i, ("OTH", "inv")) + g(i, ("OTH", "vstk")) for i in I)
    EX = sum(v for (r, c), v in m.items() if r[0] == "X" and c == ("AG", "row"))
    IM = sum(g(("AG", "row"), i) for i in I)
    pib_dep = C + INV + EX - IM
    epargne = {a: g(("OTH", "inv"), ("AG", a)) for a in ("men", "firm", "gvt", "row")}
    return {
        "Valeur ajoutée (coût des facteurs)": VA,
        "Autres impôts nets sur la production (TIP)": TIP,
        "Impôts nets sur les produits (TI + TM)": TPRCTS,
        "PIB optique revenus": pib_rev,
        "Consommation finale (ménages + APU)": C,
        "FBCF + variation de stocks": INV,
        "Exportations": EX,
        "Importations": IM,
        "PIB optique dépenses": pib_dep,
        "Écart PIB revenus - dépenses": pib_rev - pib_dep,
        **{f"Épargne {a.upper()}": v for a, v in epargne.items()},
        "Investissement total": sum(g(i, ("OTH", "inv")) for i in I)
                                + g(("OTH", "vstk"), ("OTH", "inv")),
    }


# ============================================================================
# 7. Écriture du fichier Excel
# ============================================================================
ORDRE = ([("L", "trav"), ("K", "cap")]
         + [("AG", a) for a in ("men", "firm", "gvt", "row", "td", "ti", "tm")]
         + [("J", j) for j in BRANCHES] + [("I", i) for i in BIENS])

GRAS = Font(bold=True)
ENTETE = PatternFill("solid", fgColor="DCE6F1")
TITRE = Font(bold=True, size=13, color="1F4E79")


def ecrire_sam(ws, m):
    comptes = ORDRE + [("X", i) for i in BIENS if (("X", i), ("AG", "row")) in m] \
        + [("OTH", "inv"), ("OTH", "vstk")]
    ws["A1"] = "MCS Maroc 2023 au format PEP (millions de DH) - version 1 : un ménage"
    ws["A1"].font = TITRE
    ws["A2"] = "Source : MCS 2023 (base 2014) du HCP, retraitée - voir feuilles Hypotheses et Correspondance"
    r0, c0 = 4, 3                        # en-têtes : lignes 4-5, colonnes A-B
    for k, (cat, cpt) in enumerate(comptes):
        ws.cell(r0, c0 + k, cat.upper()).font = GRAS
        ws.cell(r0 + 1, c0 + k, cpt.upper()).font = GRAS
        ws.cell(r0 + 2 + k, 1, cat.upper()).font = GRAS
        ws.cell(r0 + 2 + k, 2, cpt.upper()).font = GRAS
    for k in range(len(comptes)):
        for cell in (ws.cell(r0, c0 + k), ws.cell(r0 + 1, c0 + k),
                     ws.cell(r0 + 2 + k, 1), ws.cell(r0 + 2 + k, 2)):
            cell.fill = ENTETE
    for a, ra in enumerate(comptes):
        for b, cb in enumerate(comptes):
            v = m.get((ra, cb), 0.0)
            if abs(v) > 1e-9:
                ws.cell(r0 + 2 + a, c0 + b, round(v, 3))
    # Totaux (hors plage lue par exter.py) et écarts
    n = len(comptes)
    rt, ct = r0 + 2 + n, c0 + n
    ws.cell(rt, 2, "TOTAL").font = GRAS
    ws.cell(r0 + 1, ct, "TOTAL").font = GRAS
    ws.cell(rt + 1, 2, "Écart").font = GRAS
    for k in range(n):
        col = get_column_letter(c0 + k)
        ws.cell(rt, c0 + k, f"=SUM({col}{r0 + 2}:{col}{r0 + 1 + n})")
        ligne = r0 + 2 + k
        ws.cell(ligne, ct, f"=SUM({get_column_letter(c0)}{ligne}:{get_column_letter(c0 + n - 1)}{ligne})")
        ws.cell(rt + 1, c0 + k, f"={get_column_letter(ct)}{r0 + 2 + k}-{col}{rt}")
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 8
    for k in range(n + 1):
        ws.column_dimensions[get_column_letter(c0 + k)].width = 10
    ws.freeze_panes = ws.cell(r0 + 2, c0)
    plage = f"A{r0}:{get_column_letter(c0 + n - 1)}{r0 + 1 + n}"
    ws["A3"] = f"Plage à lire (CONFIG['plage_mcs']) : {plage}"
    return plage, comptes


SIGMA_M = {"agr": 0.5, "min": 0.9, "iaa": 0.5, "ind": 1.5, "ppr": 0.9, "but": 0.9,
           "ene": 0.5, "btp": 0.5, "ctr": 0.5, "ser": 0.5, "snm": 0.5}
ELAST_REVENU = {"agr": 0.6, "min": 1.0, "iaa": 0.8, "ind": 1.2, "ppr": 1.2, "but": 0.7,
                "ene": 0.9, "btp": 1.0, "ctr": 1.1, "ser": 1.3, "snm": 1.0}


def ecrire_par(ws, menages=("men",)):
    """Feuille PAR : même structure de blocs que VAL_PAR.xlsx (lue par titres).

    Les sources sont écrites sur la ligne de titre de chaque bloc (colonne C),
    que donnees.lire_val_par ignore : une colonne « source » dans le bloc serait
    lue comme un paramètre.
    """
    ws["A1"] = "Paramètres libres - MCS Maroc 2023 (version 1)"
    ws["A1"].font = TITRE
    ws["A2"] = "Sources : sur la ligne de titre de chaque bloc. Ne jamais mettre une élasticité CES égale à 1."

    def titre(r, texte, source):
        ws.cell(r, 1, texte).font = GRAS
        ws.cell(r, 3, "Source : " + source).font = Font(italic=True, color="5A6270")

    r = 4
    titre(r, "Parameters indexed in j",
          "sigma_VA 0,8 (Annabi, Cockburn et Decaluwé 2006 ; variantes 0,5 et 1,5) ; "
          "sigma_KD, sigma_LD, sigma_XT sans effet ici (un type de facteur, un produit par branche) mais différents de 1")
    for k, e in enumerate(["sigma_KD", "sigma_LD", "sigma_VA", "sigma_XT"]):
        ws.cell(r + 1, 2 + k, e).font = GRAS
    for n, j in enumerate(BRANCHES):
        ws.cell(r + 2 + n, 1, j.upper())
        for k, v in enumerate([0.8, 0.8, 0.8, 2]):
            ws.cell(r + 2 + n, 2 + k, v)
    r = r + 2 + len(BRANCHES) + 1

    titre(r, "Parameters indexed in i",
          "sigma_M : Devarajan, Go et Robinson (2023), Maroc 0,889 ; Ministère du Commerce extérieur (2011) ; "
          "Abdelkhalek (1996) ; sigma_XD = 2 (défaut PEP, variantes 1 à 5)")
    ws.cell(r + 1, 2, "sigma_M").font = GRAS
    ws.cell(r + 1, 3, "sigma_XD").font = GRAS
    for n, i in enumerate(BIENS):
        ws.cell(r + 2 + n, 1, i.upper())
        ws.cell(r + 2 + n, 2, SIGMA_M[i])
        ws.cell(r + 2 + n, 3, 2)
    r = r + 2 + len(BIENS) + 1

    titre(r, "Parameters indexed in j,i",
          "sigma_X (CET) = 0,8 : Devarajan et al. (2023), pays en développement 0,59 ; Faini (1994), Maroc < 1 ; variantes 0,5 à 2")
    for k, i in enumerate(BIENS):
        ws.cell(r + 1, 2 + k, i.upper()).font = GRAS
    for n, j in enumerate(BRANCHES):
        ws.cell(r + 2 + n, 1, j.upper())
        for k in range(len(BIENS)):
            ws.cell(r + 2 + n, 2 + k, 0.8)
    r = r + 2 + len(BRANCHES) + 1

    titre(r, "Parameters indexed in ag",
          "Frisch -3,54 (Hertel et al. 1997, via Annabi et al. 2006, Afrique du Nord et Moyen-Orient) ; "
          "élasticités-revenu PROVISOIRES, à estimer avec l'ENNVM 2022 (BUT : 0,2 x |Frisch|) ; "
          "sh0O, tr0O, ttdh0O, ttdf0O = 0 (taux marginal = taux moyen)")
    cols = list(menages) + ["firm"]
    for k, a in enumerate(cols):
        ws.cell(r + 1, 2 + k, a.upper()).font = GRAS
    lignes = [("frisch", {h: -3.54 for h in menages})]
    lignes += [(i.upper(), {h: ELAST_REVENU[i] for h in menages}) for i in BIENS]
    lignes += [(nom, {h: 0 for h in menages}) for nom in ("sh0O", "tr0O", "ttdh0O")]
    lignes.append(("ttdf0O", {"firm": 0}))
    for n, (nom, valeurs) in enumerate(lignes):
        ws.cell(r + 2 + n, 1, nom)
        for k, a in enumerate(cols):
            if a in valeurs:
                ws.cell(r + 2 + n, 2 + k, valeurs[a])
    ws.column_dimensions["A"].width = 30


def ecrire_hypotheses(ws, hyp, but, journal_ex):
    ws["A1"] = "Hypothèses de construction de la MCS (version 1)"
    ws["A1"].font = TITRE
    lignes = [
        ("Butane", "", "", ""),
        ("Consommation 2023 (équivalent bonbonnes de 12 kg)", hyp["bonbonnes_12kg"], "bonbonnes", "Hespress, d'après la Caisse de compensation"),
        ("Prix de vente de la bonbonne de 12 kg", hyp["prix_12kg"], "DH", "Prix réglementé avant mai 2024"),
        ("Valeur au prix d'acquisition (emplois de BUT)", but["valeur"], "MDH", "= bonbonnes x prix"),
        ("Subvention (TI négatif sur BUT)", -but["subvention"], "MDH", "Charge de compensation butane 2023 (16,7 Md DH)"),
        ("Part des marges dans le prix de vente", hyp["part_marges_prix"], "", "Cour des comptes (2014), marges d'emplissage et de distribution, 12 kg"),
        ("Marges de BUT (commerce et transport, CTR)", but["marges"], "MDH", "= part x valeur"),
        ("Importations de BUT (valeur CAF implicite)", but["importations"], "MDH", "= valeur - marges + subvention ; cohérent avec 23 936 MDH de « gaz de pétrole et autres hydrocarbures » (Office des changes 2023)"),
        ("Répartition des emplois de BUT", "", "", "HYPOTHÈSE À DISCUTER : ménages 93 % des volumes selon le ministère de l'Énergie (MEMDD) ; agriculture de 3 % à 40 % selon les sources (IISD 2014, Doukkali et Lejar 2015 : 22 % de la subvention)"),
    ]
    for qui, part in hyp["usages_but"].items():
        lignes.append((f"   part {qui.upper()}", part, "", ""))
    lignes += [
        ("Fiscalité", "", "", ""),
        ("Impôt sur les sociétés -> TD des entreprises", hyp["IS"], "MDH", "TGR, BSFP décembre 2023 (net)"),
        ("Impôt sur le revenu -> TD des ménages", hyp["IR"], "MDH", "TGR, BSFP décembre 2023 (net)"),
        ("Droits de douane -> TM", hyp["droits_douane"], "MDH", "TGR, BSFP décembre 2023 (net) ; répartis au prorata des importations de " + ", ".join(p.upper() for p in hyp["produits_tm"])),
        ("Le reste des versements courants des agents à l'État (cotisations sociales, autres impôts courants) reste en transferts TR(GVT, agent).", "", "", ""),
        ("Regroupements", "", "", ""),
        ("Entreprises FIRM = S11 + S12 ; État GVT = S13 ; Ménages MEN = S14 + S15 (ISBLSM) ; ROW = RDM opérations courantes", "", "", ""),
        ("Les comptes capital, AN2, FBCF, financier et RDM capital sont regroupés en OTH,INV (épargne = investissement) ; les transferts en capital et la capacité de financement s'y annulent.", "", "", ""),
        ("Variation de stocks : flux Produits x Capital(Sk) du HCP -> OTH,VSTK", "", "", ""),
        ("Autres impôts nets sur la production (Autr. I-sub) -> AG,GVT x J (TIP)", "", "", ""),
        ("Les flux entre les étapes d'un même secteur (revenu primaire -> secondaire -> utilisation) sont supprimés.", "", "", ""),
        ("Exportations", "", "", ""),
        ("Les ventes au RDM (lignes produits) passent en J x X (branche productrice, au prorata de sa production) et X x ROW. Les marges sur exportations (I x X) sont nulles.", "", "", ""),
        (f"Si les exportations dépassent {hyp['part_max_export']:.0%} de la production, l'excédent est une réexportation déduite des importations.", "", "", ""),
    ]
    for i, E, Ex, rx, tot in journal_ex:
        lignes.append((f"   {i.upper()} : exportations {E:,.0f} ; retenues {Ex:,.0f} ; réexportations {rx:,.0f} ; production {tot:,.0f}".replace(",", " "), "", "", ""))
    ws.append([])
    ws.append(["Hypothèse", "Valeur", "Unité", "Source / commentaire"])
    for c in ws[3]:
        c.font = GRAS
        c.fill = ENTETE
    for l in lignes:
        ws.append(list(l))
        if l[1] == "" and l[2] == "" and l[3] == "" and not l[0].startswith(" ") and len(l[0]) < 15:
            ws.cell(ws.max_row, 1).font = GRAS
    ws.column_dimensions["A"].width = 60
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["D"].width = 90
    for row in ws.iter_rows(min_row=4):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
        if isinstance(row[1].value, float) and abs(row[1].value) > 10:
            row[1].number_format = "#,##0"


def ecrire_controles(ws, ctrl, comptes, m):
    ws["A1"] = "Contrôles de cohérence"
    ws["A1"].font = TITRE
    ws.append([])
    ws.append(["Indicateur", "MDH"])
    for c in ws[3]:
        c.font = GRAS
        c.fill = ENTETE
    for k, v in ctrl.items():
        ws.append([k, round(v, 1)])
    ws.append([])
    ws.append(["Compte", "Total ligne", "Total colonne", "Écart"])
    for c in ws[ws.max_row]:
        c.font = GRAS
        c.fill = ENTETE
    lig, col = totaux(m)
    for k in comptes:
        ws.append([f"{k[0]},{k[1].upper()}", round(lig[k], 1), round(col[k], 1), round(lig[k] - col[k], 3)])
    ws.column_dimensions["A"].width = 45
    for x in "BCD":
        ws.column_dimensions[x].width = 15


def ecrire_correspondance(ws):
    ws["A1"] = "Correspondance des comptes HCP -> modèle"
    ws["A1"].font = TITRE
    ws.append([])
    ws.append(["Code HCP", "Compte du modèle", "Libellé"])
    for c in ws[3]:
        c.font = GRAS
        c.fill = ENTETE
    for code, p in PRODUITS.items():
        ws.append([code, p.upper(), LIBELLES[p]])
    ws.append(["CD0 (part butane)", "BUT", LIBELLES["but"]])
    for s, a in SECTEURS.items():
        ws.append([s, a.upper(), "secteur institutionnel"])
    for a, b, c in [("R.salariés", "L,TRAV", "travail"), ("EBE", "K,CAP", "capital (EBE et revenu mixte)"),
                    ("Autr. I-sub", "AG,GVT x J", "autres impôts nets sur la production"),
                    ("RDM courant", "AG,ROW", "reste du monde"), ("Capital, FBCF, AN2, Financier, RDM capital", "OTH,INV", "accumulation"),
                    ("Produits x Capital(Sk)", "OTH,VSTK", "variation de stocks")]:
        ws.append([a, b, c])
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 50


# ============================================================================
# Programme principal
# ============================================================================
def construire(fichier_hcp, sortie, hyp=HYP):
    hcp = lire_mcs_hcp(fichier_hcp)
    verifier_equilibre(hcp, "lecture")
    m = reclasser(hcp, hyp)
    m = agreger(m)
    but = separer_butane(m, hyp)
    journal = traiter_exportations(m, hyp)
    m = {k: v for k, v in m.items() if abs(v) > 1e-9}
    ctrl = controles(m)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SAM"
    plage, comptes = ecrire_sam(ws, m)
    ecrire_par(wb.create_sheet("PAR"))
    ecrire_hypotheses(wb.create_sheet("Hypotheses"), hyp, but, journal)
    ecrire_controles(wb.create_sheet("Controles"), ctrl, comptes, m)
    ecrire_correspondance(wb.create_sheet("Correspondance"))
    wb.save(sortie)
    return m, plage, ctrl, but, journal


if __name__ == "__main__":
    entree = sys.argv[1] if len(sys.argv) > 1 else ICI / "MCS2023B14.xlsx"
    sortie = sys.argv[2] if len(sys.argv) > 2 else ICI / "MCS_PEP_2023.xlsx"
    m, plage, ctrl, but, journal = construire(entree, sortie)
    print(f"MCS écrite dans {sortie} ; plage à lire : {plage}")
    for k, v in ctrl.items():
        print(f"  {k:45s} {v:12,.0f}".replace(",", " "))
