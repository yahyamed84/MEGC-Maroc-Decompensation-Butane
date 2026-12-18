"""
Étape 1 - Construction de la MCS PEP 4D (sorties/MCS_PEP_2023_v2.xlsx)
======================================================================

Projet MEGC INSEA : décompensation du gaz butane et aide sociale directe (ASD).

Rôle : convertir la MCS 2023 « BUT + U99 » (feuille MCS_projet12 : 10 branches,
12 produits, 4 étapes institutionnelles par secteur) au format PEP « 4D » lu par
exter.py, avec 4 groupes de ménages (HR40, HR60, HU40, HU60) et les ISBL.

Entrées (donnees/) :
  MCS2023_finale_BUT_U99.xlsx, feuille MCS_projet12 (millions de DH)
  Reproduction_MCS_finale/calcul/results/MCS_agg12.csv     contrôle croisé
  Reproduction_MCS_finale/calcul/data/reference_s14.json   clé de l'IR par groupe
Sortie (sorties/MCS_PEP_2023_v2.xlsx) :
  SAM            MCS au format PEP (même mise en page que la v1)
  PAR            paramètres libres (blocs PARJ, PARI, PARJI, PARAG)
  Hypotheses     hypothèses chiffrées et leurs sources
  Correspondance une ligne par cellule PEP non nulle -> cellules source
  Controles      contrôles de construction (complétés par l'étape 2)

Étapes du calcul (chaque étape garde l'équilibre ; sinon arrêt, sans rééquilibrage) :
  1. lecture de MCS_projet12 et contrôle avec le CSV ;
  2. reclassements de la v1 : stocks -> VSTK, impôts nets sur produits -> TI,
     droits de douane -> TM, IS et IR -> TD ;
  3. regroupement en comptes PEP : fusion des étapes PRIM/SEC/USE d'un même
     agent, compte capital -> INV, flux internes supprimés ;
  4. exportations J x X et X x ROW, réexportations au-delà de 95 % de la production ;
  5. écriture du classeur.

Différences avec construire_mcs.py (v1, un ménage) : la source est déjà agrégée
et le butane déjà séparé ; chaque cellule PEP garde la trace de ses cellules
source (feuille Correspondance).

Usage : python code/etape1_construire_mcs.py
"""

import csv
import json
import shutil
import sys
import tempfile
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# Réutilisation de la v1 par import (le bloc __main__ de construire_mcs.py est
# protégé : l'import ne reconstruit pas la v1). On ne réutilise que ce qui ne
# dépend pas des variables globales de la v1 (BIENS, ORDRE, « men ») ; les
# fonctions qui en dépendent sont réécrites ici avec des paramètres explicites.
import construire_mcs as v1
from construire_mcs import ELAST_REVENU, ENTETE, GRAS, HYP, SIGMA_M, TITRE, totaux

import chemins

ICI = chemins.RACINE                     # les chemins affichés sont relatifs à la racine
SOURCE = chemins.CLASSEUR_SOURCE
FEUILLE = "MCS_projet12"
CSV_CONTROLE = chemins.CSV_CONTROLE
JSON_S14 = chemins.JSON_S14
SORTIE = chemins.MCS_V2

# Tolérance des contrôles d'équilibre : 1e-6 MDH (la source est équilibrée à
# 2e-10 près). La v1 utilisait 0,5 MDH sur une MCS HCP arrondie à l'unité.
TOL = 1e-6

# ============================================================================
# Comptes
# ============================================================================
GROUPES = ["HR40", "HR60", "HU40", "HU60"]          # 4 groupes de S14
BRANCHES = list(v1.BRANCHES)                         # mêmes 10 branches qu'en v1
PRODUITS = list(v1.BIENS) + ["tour_ext"]             # 11 produits v1 + TOUR_EXT
# Agents : les ménages d'abord (comme MEN en v1), puis ISBL (option a validée :
# agent séparé de catégorie « menage »), entreprises, État, RDM.
MENAGES = [g.lower() for g in GROUPES] + ["isbl"]
AGENTS = MENAGES + ["firm", "gvt", "row"]

# Secteur institutionnel -> agent. S11 et S12 sont fusionnés en FIRM comme en v1
# (le modèle n'a qu'un type d'entreprise dans la v1 ; rien dans la source ne
# justifie de les séparer). S15 reste distinct (décision n° 5).
SECTEUR_AGENT = {"S11": "firm", "S12": "firm", "S13": "gvt", "S15": "isbl",
                 **{g: g.lower() for g in GROUPES}}
ETAPES = ("PRIM_", "SEC_", "USE_")                   # étapes du compte courant

LIBELLES = {**v1.LIBELLES,
            "tour_ext": "Voyages des résidents à l'étranger (produit importé)"}

ORDRE = ([("L", "trav"), ("K", "cap")]
         + [("AG", a) for a in AGENTS + ["td", "ti", "tm"]]
         + [("J", j) for j in BRANCHES] + [("I", i) for i in PRODUITS])


def compte_pep(x):
    """Compte de MCS_projet12 -> compte PEP (catégorie, compte).

    Choix non évidents :
    - PRODTAX (autres impôts nets sur la production) -> AG,GVT : comme
      « Autr. I-sub » en v1, la ligne PRODTAX x A_j devient AG,GVT x J,j, que le
      modèle lit comme TIPO(j). La colonne PRIM_S13 x PRODTAX (l'État reçoit ces
      impôts) devient alors un flux interne à GVT et disparaît.
    - CAP_*, AN2, FBCF, FIN et ROW_CAP -> OTH,INV : tout le compte de capital
      est regroupé, comme en v1 (épargne = investissement). Les transferts en
      capital (D9), la capacité ou le besoin de financement (B9) et les flux
      financiers deviennent internes à INV et disparaissent.
    - ROW_CUR -> AG,ROW : seules les opérations courantes du RDM sont un agent ;
      ROW_CAP x ROW_CUR (solde courant) devient l'épargne du RDM, OTH,INV x AG,ROW.
    - Les étapes PRIM_, SEC_ et USE_ d'un secteur sont un seul agent : les flux
      entre étapes d'un même agent (soldes B5, B6...) disparaissent, comme en v1.
    """
    if x.startswith("P_"):
        return ("I", x[2:].lower())
    if x.startswith("A_"):
        return ("J", x[2:].lower())
    if x == "LAB":
        return ("L", "trav")
    if x == "CAPITAL":
        return ("K", "cap")
    if x == "PRODTAX":
        return ("AG", "gvt")
    if x in ("TI", "TM", "TD"):                 # comptes créés par les reclassements
        return ("AG", x.lower())
    if x == "VSTK":
        return ("OTH", "vstk")
    if x == "ROW_CUR":
        return ("AG", "row")
    if x.startswith("CAP_") or x in ("AN2", "FBCF", "FIN", "ROW_CAP"):
        return ("OTH", "inv")
    for etape in ETAPES:
        if x.startswith(etape):
            return ("AG", SECTEUR_AGENT[x[len(etape):]])
    raise KeyError(f"Compte source sans correspondance PEP : {x}")


def nom(cle):
    """('AG', 'hr40') -> 'AG,HR40'."""
    return f"{cle[0]},{cle[1].upper()}"


def fr(x, d=3):
    """Nombre au format français dans les textes : 16 737,000 (on ne remplace
    les virgules que dans le nombre, jamais dans le texte qui l'entoure)."""
    return f"{x:,.{d}f}".replace(",", " ").replace(".", ",")


def pct(x, d=1):
    return f"{fr(100 * x, d)} %"


# ============================================================================
# Matrice « tracée » : chaque cellule garde ses contributions
# ============================================================================
class MatriceTracee:
    """MCS de travail. Chaque cellule est une liste de contributions
    (montant, origine, opérations) : la valeur est la somme des montants,
    l'origine est une cellule source (ou une hypothèse), les opérations sont
    les règles appliquées. Cela permet d'écrire la feuille Correspondance sans
    recalcul et de vérifier que rien n'est perdu."""

    def __init__(self):
        self.c = defaultdict(list)

    def ajouter(self, cle, montant, origine, operations=()):
        if montant != 0:
            self.c[cle].append((montant, origine, tuple(operations)))

    def valeur(self, cle):
        return sum(x[0] for x in self.c.get(cle, ()))

    def retirer(self, cle):
        return self.c.pop(cle, [])

    def deplacer(self, de, vers, part, operation):
        """Déplace la fraction « part » de la cellule « de » vers « vers »."""
        contributions = self.c.get(de, [])
        reste = []
        for montant, origine, ops in contributions:
            self.ajouter(vers, montant * part, origine, ops + (operation,))
            if part != 1:
                reste.append((montant * (1 - part), origine, ops))
        if part == 1:
            self.c.pop(de, None)
        else:
            self.c[de] = reste

    def valeurs(self):
        res = {}
        for cle, contributions in self.c.items():
            v = sum(x[0] for x in contributions)
            if abs(v) > 1e-9:
                res[cle] = v
        return res


def verifier_equilibre(valeurs, etape, tol=TOL):
    """Arrêt si un compte est déséquilibré (pas de rééquilibrage silencieux)."""
    lig, col = totaux(valeurs)
    ecarts = {k: lig[k] - col[k] for k in set(lig) | set(col)
              if abs(lig[k] - col[k]) > tol}
    if ecarts:
        lignes = "\n".join(f"  {k}: ligne {lig[k]:,.6f} - colonne {col[k]:,.6f} = {e:,.6f}"
                           for k, e in sorted(ecarts.items(), key=lambda t: -abs(t[1])))
        raise ValueError(f"MCS déséquilibrée après « {etape} » (tolérance {tol}) :\n{lignes}\n"
                         "Aucun rééquilibrage n'est appliqué : corriger la source ou "
                         "désigner les cellules à rééquilibrer.")
    return max((abs(lig[k] - col[k]) for k in set(lig) | set(col)), default=0.0)


# ============================================================================
# 1. Lecture de MCS_projet12
# ============================================================================
def ouvrir_classeur(fichier):
    """Ouvre le classeur en lecture (valeurs). Excel garde souvent le classeur
    source verrouillé : dans ce cas on lit une copie temporaire. Le classeur
    source n'est jamais modifié."""
    try:
        return openpyxl.load_workbook(fichier, data_only=True)
    except PermissionError:
        copie = Path(tempfile.mkdtemp()) / Path(fichier).name
        shutil.copy2(fichier, copie)
        return openpyxl.load_workbook(copie, data_only=True)


def lire_projet12(fichier=SOURCE, feuille=FEUILLE):
    """Lit MCS_projet12 en ignorant les lignes et colonnes « Sous-total » et
    « Total ».

    Retourne (cellules, lignes, colonnes, adresses) :
    - cellules : {(compte_ligne, compte_colonne): valeur} (cellules non nulles) ;
    - lignes, colonnes : comptes dans l'ordre de la feuille ;
    - adresses : {(compte_ligne, compte_colonne): 'MCS_projet12!F12'}.
    """
    ws = ouvrir_classeur(fichier)[feuille]
    colonnes = {}
    for c in range(3, ws.max_column + 1):            # en-têtes : ligne 5 dès C
        v = ws.cell(5, c).value
        if v is None:
            continue
        v = str(v).strip()
        if v.startswith("Total") or v == "Sous-total":
            continue
        colonnes[c] = v
    lignes = {}
    for r in range(6, ws.max_row + 1):               # comptes : colonne B dès 6
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        if b is None or str(b).strip() == "Sous-total" or (a and str(a).startswith("Total")):
            continue
        lignes[r] = str(b).strip()
    cellules, adresses = {}, {}
    for r, rn in lignes.items():
        for c, cn in colonnes.items():
            v = ws.cell(r, c).value
            if isinstance(v, (int, float)) and v != 0:
                cellules[(rn, cn)] = float(v)
                adresses[(rn, cn)] = f"{feuille}!{get_column_letter(c)}{r}"
    return cellules, list(lignes.values()), list(colonnes.values()), adresses


def lire_csv(fichier=CSV_CONTROLE):
    """MCS_agg12.csv (virgule, point décimal, UTF-8 avec BOM) -> {(ligne, col): v}."""
    with open(fichier, encoding="utf-8-sig", newline="") as f:
        lecteur = csv.reader(f)
        entete = next(lecteur)[1:]
        res = {}
        for ligne in lecteur:
            for col, x in zip(entete, ligne[1:]):
                if x and float(x) != 0:
                    res[(ligne[0], col)] = float(x)
    return res


def comparer_csv(cellules, csv_cellules):
    """Écart maximal entre la feuille et le CSV ; arrêt au-delà de TOL."""
    cles = set(cellules) | set(csv_cellules)
    ecarts = {k: cellules.get(k, 0.0) - csv_cellules.get(k, 0.0) for k in cles}
    pire = max(ecarts.items(), key=lambda t: abs(t[1]))
    if abs(pire[1]) > TOL:
        mauvais = {k: e for k, e in ecarts.items() if abs(e) > TOL}
        raise ValueError(f"MCS_projet12 diffère de MCS_agg12.csv : {mauvais}")
    return len(cles), abs(pire[1])


def lire_cle_ir(fichier=JSON_S14):
    """Clé de répartition de l'IR entre les 4 groupes (décision n° 6).

    Source : reference_s14.json, instantané de la phase S14 qui a servi à
    construire le classeur. La clé « TAX » (profil ENNVM D14_001) est celle qui
    ventile D5 (impôts courants versés à S13) dans la phase S14 ; on vérifie
    qu'elle redonne bien les montants D5 enregistrés (ledger, id D5)."""
    ref = json.loads(Path(fichier).read_text(encoding="utf-8"))
    cle = [float(x) for x in ref["keys"]["TAX"]]
    d5 = next(q for q in ref["ledger"] if q["id"] == "D5")
    total = sum(d5["values"])
    if any(abs(k - x / total) > 1e-12 for k, x in zip(cle, d5["values"])):
        raise ValueError("reference_s14.json : la clé TAX ne redonne pas D5")
    if abs(sum(cle) - 1) > 1e-12:
        raise ValueError("reference_s14.json : la clé TAX ne somme pas à 1")
    return cle, d5


# ============================================================================
# 2. Reclassements (règles v1, sur les comptes de la source)
# ============================================================================
def reclasser(m, hyp, cle_ir, adresses):
    """Applique les reclassements de la v1 (construire_mcs.reclasser) sur une
    MatriceTracee aux comptes de MCS_projet12. Chaque étape garde l'équilibre."""
    journal = {}

    # a) Variation de stocks : P x CAP_s -> P x VSTK et VSTK x CAP_s.
    #    Même règle que la v1 : dans la source, les achats de produits par le
    #    compte de capital autres que la FBCF sont les variations de stocks
    #    (P51 est dans la colonne FBCF).
    stocks = [k for k in list(m.c) if k[0].startswith("P_") and k[1].startswith("CAP_")]
    for r, c in stocks:
        contributions = m.retirer((r, c))
        for montant, origine, ops in contributions:
            m.ajouter((r, "VSTK"), montant, origine, ops + ("stocks : P x CAP -> I x VSTK (v1)",))
            m.ajouter(("VSTK", c), montant, origine, ops + ("stocks : contrepartie VSTK x CAP (v1)",))
    journal["stocks"] = len(stocks)
    verifier_equilibre(m.valeurs(), "stocks")

    # b) Impôts nets sur les produits : PRIM_S13 x P -> TI x P et PRIM_S13 x TI.
    #    La subvention BUT (-14 325,977 net) passe ici, sans hypothèse : c'est la
    #    cellule PRIM_S13 x P_BUT de la source (feuille Butane, C43).
    for r, c in [k for k in list(m.c) if k[0] == "PRIM_S13" and k[1].startswith("P_")]:
        for montant, origine, ops in m.retirer((r, c)):
            m.ajouter(("TI", c), montant, origine, ops + ("impôts nets sur produits -> TI (v1)",))
            m.ajouter(("PRIM_S13", "TI"), montant, origine, ops + ("TI : contrepartie PRIM_S13 x TI (v1)",))

    # c) Droits de douane (TM) : HYP droits_douane (TGR) au prorata des
    #    importations des produits listés, prélevés sur leurs impôts nets.
    #    Les importations AGR, IAA, IND de la source sont celles de la v1 :
    #    la répartition est donc identique à la v1.
    produits_tm = ["P_" + p.upper() for p in hyp["produits_tm"]]
    imports = {p: m.valeur(("ROW_CUR", p)) for p in produits_tm}
    base = sum(imports.values())
    journal["TM"] = {}
    for p, x in imports.items():
        tm = hyp["droits_douane"] * x / base
        origine = (f"HYP droits_douane = {fr(hyp['droits_douane'], 0)} (TGR, construire_mcs.py) "
                   f"x importations {p} ({adresses[('ROW_CUR', p)]}) / {fr(base)}")
        op = "droits de douane TM au prorata des importations (v1)"
        m.ajouter(("TM", p), tm, origine, (op,))
        m.ajouter(("TI", p), -tm, origine, (op + " : déduits de TI",))
        m.ajouter(("PRIM_S13", "TI"), -tm, origine, (op + " : contrepartie",))
        m.ajouter(("PRIM_S13", "TM"), tm, origine, (op + " : contrepartie",))
        journal["TM"][p] = tm

    # d) Impôts directs (TD), extraits des versements courants à S13 :
    #    - IS au prorata des versements de S11 et S12 (v1) ;
    #    - IR des 4 groupes = HYP IR (TGR, v1) x clé TAX de reference_s14.json
    #      (décision n° 6). S15 ne paie pas d'IR (aucun D5 pour S15).
    #    Le reste des versements (cotisations, autres transferts) reste en
    #    TR(GVT, agent), comme en v1.
    journal["TD"] = {}
    vers = {s: m.valeur(("SEC_S13", "SEC_" + s)) for s in ("S11", "S12")}
    for s, x in vers.items():
        td = hyp["IS"] * x / sum(vers.values())
        origine = (f"HYP IS = {fr(hyp['IS'], 0)} (TGR, construire_mcs.py) x versements "
                   f"SEC_{s} -> SEC_S13 ({adresses[('SEC_S13', 'SEC_' + s)]}) / {fr(sum(vers.values()), 0)}")
        _extraire_td(m, "SEC_" + s, td, origine, "IS au prorata des versements de S11 et S12 (v1)")
        journal["TD"][s] = td
    for g, k in zip(GROUPES, cle_ir):
        td = hyp["IR"] * k
        origine = (f"HYP IR = {fr(hyp['IR'], 0)} (TGR, construire_mcs.py) x clé TAX[{g}] = "
                   f"{fr(k, 9)} (reference_s14.json, keys.TAX)")
        _extraire_td(m, "SEC_" + g, td, origine, "IR TGR réparti par la clé TAX de la phase S14")
        journal["TD"][g] = td
    verifier_equilibre(m.valeurs(), "reclassements")
    return journal


def _extraire_td(m, secteur, td, origine, operation):
    if m.valeur(("SEC_S13", secteur)) < td:
        raise ValueError(f"TD de {secteur} ({td:,.1f}) > versements à S13")
    m.ajouter(("SEC_S13", secteur), -td, origine, (operation + " : déduit de TR(GVT)",))
    m.ajouter(("TD", secteur), td, origine, (operation,))
    m.ajouter(("SEC_S13", "TD"), td, origine, (operation + " : contrepartie",))


# ============================================================================
# 3. Regroupement des comptes en comptes PEP
# ============================================================================
def agreger(m):
    """Passe aux comptes PEP. Les flux dont la ligne et la colonne deviennent
    le même compte PEP sont supprimés (flux internes), comme dans
    construire_mcs.agreger ; ils sont gardés dans un journal."""
    pep = MatriceTracee()
    internes = defaultdict(list)
    for (r, c), contributions in m.c.items():
        a, b = compte_pep(r), compte_pep(c)
        for montant, origine, ops in contributions:
            if a == b:
                internes[a].append((montant, origine, ops, (r, c)))
            else:
                pep.ajouter((a, b), montant, origine, ops)
    verifier_equilibre(pep.valeurs(), "agrégation")
    return pep, internes


# ============================================================================
# 4. Exportations (construire_mcs.traiter_exportations, généralisée)
# ============================================================================
def traiter_exportations(m, hyp, produits=PRODUITS, branches=BRANCHES):
    """Ventes au RDM I x ROW -> J x X (branche productrice, au prorata de sa
    production) et X x ROW. Au-delà de part_max_export de la production,
    l'excédent est une réexportation déduite des importations (règle v1).

    Réécrite plutôt qu'importée : la fonction v1 lit les globales BIENS et
    BRANCHES (11 produits) ; ici la liste des produits est passée en argument.
    Pour BUT, la production est nulle : les 0,0096 MDH exportés sont donc
    entièrement réexportés (décision n° 7), sinon EXD(BUT) > 0 sans branche
    productrice rendrait EQ89 impossible."""
    ROW = ("AG", "row")
    journal = []
    for i in produits:
        I = ("I", i)
        E = m.valeur((I, ROW))
        if E == 0:
            continue
        prod = {j: m.valeur((("J", j), I)) for j in branches}
        total = sum(v for v in prod.values() if v > 0)
        reexport = max(0.0, E - hyp["part_max_export"] * total)
        Ex = E - reexport
        if reexport > 0:
            if m.valeur((ROW, I)) < reexport:
                raise ValueError(f"Réexportations de {i} > importations")
            # Les contributions de la cellule I x ROW (ventes au RDM) sont
            # reportées en négatif sur ROW x I (importations).
            for montant, origine, ops in m.c[(I, ROW)]:
                m.ajouter((ROW, I), -montant * reexport / E, origine,
                          ops + (f"réexportation (exportations > {hyp['part_max_export']:.0%} "
                                 "de la production) déduite des importations (v1)",))
        if Ex > 0:
            for j, v in prod.items():
                if v > 0:
                    m.deplacer((("J", j), I), (("J", j), ("X", i)), Ex / total,
                               f"part exportée : production x exportations retenues {fr(Ex)} "
                               f"/ production totale {fr(total)} (v1)")
            m.deplacer((I, ROW), (("X", i), ROW), Ex / E, "exportations retenues -> X x ROW (v1)")
        m.c.pop((I, ROW), None)
        journal.append((i, E, Ex, reexport, total))
    verifier_equilibre(m.valeurs(), "exportations")
    return journal


# ============================================================================
# 5. Contrôles macroéconomiques (construire_mcs.controles, généralisée)
# ============================================================================
def controles(v):
    g = lambda r, c: v.get((r, c), 0.0)
    J = [("J", j) for j in BRANCHES]
    I = [("I", i) for i in PRODUITS]
    X = [k for k in {r for r, _ in v} if k[0] == "X"]
    ROW, INV, VSTK = ("AG", "row"), ("OTH", "inv"), ("OTH", "vstk")
    production = sum(g(j, i) for j in J for i in I + X)
    ci = sum(g(i, j) for i in I for j in J)
    L = sum(g(("L", "trav"), j) for j in J)
    K = sum(g(("K", "cap"), j) for j in J)
    TIP = sum(g(("AG", "gvt"), j) for j in J)
    TPRCTS = sum(g(("AG", "ti"), i) + g(("AG", "tm"), i) for i in I)
    C = {a: sum(g(i, ("AG", a)) for i in I) for a in MENAGES + ["gvt"]}
    INVT = sum(g(i, INV) for i in I)
    VS = sum(g(i, VSTK) for i in I)
    EX = sum(g(x, ROW) for x in X)
    IM = sum(g(ROW, i) for i in I)
    epargne = {a: g(INV, ("AG", a)) for a in AGENTS}
    res = {
        "Production (prix de base)": production,
        "Consommations intermédiaires": ci,
        "PIB optique production": production - ci + TPRCTS,
        "PIB optique revenus (L + K + TIP + TI + TM)": L + K + TIP + TPRCTS,
        "PIB optique dépenses (C + G + FBCF + VSTK + X - M)":
            sum(C.values()) + INVT + VS + EX - IM,
        "Rémunération du travail": L,
        "Revenu du capital": K,
        "Autres impôts nets sur la production (TIP)": TIP,
        "Impôts nets sur les produits (TI + TM)": TPRCTS,
        **{f"Consommation finale {a.upper()}": x for a, x in C.items()},
        "Consommation des 4 groupes S14": sum(C[g.lower()] for g in GROUPES),
        "FBCF": INVT,
        "Variation de stocks": VS,
        "Exportations (hors réexportations)": EX,
        "Importations (hors réexportations)": IM,
        **{f"Épargne {a.upper()}": x for a, x in epargne.items()},
        "Épargne totale (y c. RDM)": sum(epargne.values()),
        "Investissement total (FBCF + VSTK)": INVT + VS,
    }
    res["Écart épargne - investissement"] = res["Épargne totale (y c. RDM)"] - res["Investissement total (FBCF + VSTK)"]
    return res


# ============================================================================
# 6. Écriture du classeur
# ============================================================================
ORANGE = PatternFill("solid", fgColor="FCE4D6")      # À VALIDER
ROUGE = PatternFill("solid", fgColor="F4B084")       # À VALIDER et signalé
VERT = PatternFill("solid", fgColor="E2EFDA")        # repris de la v1 avec sa source
GRIS = PatternFill("solid", fgColor="EDEDED")        # sans effet dans le modèle
ITALIQUE = Font(italic=True, color="5A6270")


def comptes_sam(v):
    """Ordre des comptes : celui de la v1, plus TOUR_EXT, ISBL et les 4 groupes ;
    X seulement pour les produits exportés (comme la v1)."""
    return (ORDRE + [("X", i) for i in PRODUITS if (("X", i), ("AG", "row")) in v]
            + [("OTH", "inv"), ("OTH", "vstk")])


def ecrire_sam(ws, v):
    """Même mise en page que construire_mcs.ecrire_sam (en-têtes lignes 4-5 dès
    la colonne C, catégories en A et comptes en B dès la ligne 6, TOTAL hors de
    la plage lue). Différence voulue : les valeurs ne sont PAS arrondies à
    3 décimales (la v1 arrondissait), sinon l'équilibre par compte ne tiendrait
    qu'à quelques 1e-4 près et le test A1 (tolérance 1e-6) échouerait."""
    comptes = comptes_sam(v)
    ws["A1"] = ("MCS Maroc 2023 au format PEP (millions de DH) - version 2 : "
                "12 produits, 4 groupes de ménages et ISBL")
    ws["A1"].font = TITRE
    ws["A2"] = (f"Source : {SOURCE.name}, feuille {FEUILLE} (BUT et TOUR_EXT, U99 traité), "
                "retraitée - voir feuilles Hypotheses et Correspondance")
    r0, c0 = 4, 3
    for k, (cat, cpt) in enumerate(comptes):
        for cell, texte in ((ws.cell(r0, c0 + k), cat), (ws.cell(r0 + 1, c0 + k), cpt),
                            (ws.cell(r0 + 2 + k, 1), cat), (ws.cell(r0 + 2 + k, 2), cpt)):
            cell.value = texte.upper()
            cell.font = GRAS
            cell.fill = ENTETE
    for a, ra in enumerate(comptes):
        for b, cb in enumerate(comptes):
            x = v.get((ra, cb), 0.0)
            if abs(x) > 1e-9:
                ws.cell(r0 + 2 + a, c0 + b, x).number_format = "#,##0.000"
    n = len(comptes)
    rt, ct = r0 + 2 + n, c0 + n
    ws.cell(rt, 2, "TOTAL").font = GRAS
    ws.cell(r0 + 1, ct, "TOTAL").font = GRAS
    ws.cell(rt + 1, 2, "Écart").font = GRAS
    for k in range(n):
        col = get_column_letter(c0 + k)
        ws.cell(rt, c0 + k, f"=SUM({col}{r0 + 2}:{col}{r0 + 1 + n})").number_format = "#,##0.000"
        ligne = r0 + 2 + k
        ws.cell(ligne, ct, f"=SUM({get_column_letter(c0)}{ligne}:"
                           f"{get_column_letter(c0 + n - 1)}{ligne})").number_format = "#,##0.000"
        ws.cell(rt + 1, c0 + k, f"={get_column_letter(ct)}{r0 + 2 + k}-{col}{rt}").number_format = "0.000000"
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 10
    for k in range(n + 1):
        ws.column_dimensions[get_column_letter(c0 + k)].width = 11
    ws.freeze_panes = ws.cell(r0 + 2, c0)
    plage = f"A{r0}:{get_column_letter(c0 + n - 1)}{r0 + 1 + n}"
    ws["A3"] = f"Plage à lire (CONFIG['plage_mcs']) : {plage}"
    return plage, comptes


# --- Paramètres libres --------------------------------------------------------
SOURCE_V1_VA = "sigma_VA 0,8 (Annabi, Cockburn et Decaluwé 2006 ; variantes 0,5 et 1,5)"
SOURCE_V1_M = ("sigma_M : Devarajan, Go et Robinson (2023), Maroc 0,889 ; Ministère du Commerce "
               "extérieur (2011) ; Abdelkhalek (1996) ; sigma_XD = 2 (défaut PEP, variantes 1 à 5)")
SOURCE_V1_X = ("sigma_X (CET) = 0,8 : Devarajan et al. (2023), pays en développement 0,59 ; "
               "Faini (1994), Maroc < 1 ; variantes 0,5 à 2")
SOURCE_V1_FRISCH = ("Frisch -3,54 (Hertel et al. 1997, via Annabi et al. 2006, Afrique du Nord "
                    "et Moyen-Orient), estimé pour un ménage unique")
SOURCE_V1_ELAST = "élasticités-revenu PROVISOIRES de la v1 (« à estimer avec l'ENNVM 2022 »)"
# Compte v1 le plus proche de TOUR_EXT : SER. Dans Projet11 (feuille Nomenclature
# du classeur source), P_TOUR_EXT est regroupé dans P_SER.
PROCHE_TOUR = "ser"
VALEUR_SIGMA_XD = 2


def ecrire_par(ws):
    """Feuille PAR : mêmes blocs que la v1 (titres « Parameters indexed in ... »,
    lus par donnees.lire_val_par), étendus à TOUR_EXT et aux 5 agents ménages.

    Colonne « source / statut » : donnees.lire_val_par lit toutes les colonnes
    dont la ligne d'en-tête du bloc est remplie (une colonne de texte y ferait
    échouer float()). La colonne de statut a donc un en-tête VIDE ; son titre
    est écrit sur la ligne de titre du bloc, que la fonction ne lit qu'en
    colonne A. Une colonne vide la sépare des valeurs.
    Retourne la liste des valeurs « À VALIDER » (pour le rapport)."""
    a_valider = []
    ws["A1"] = "Paramètres libres - MCS Maroc 2023 (version 2 : 12 produits, 4 ménages + ISBL)"
    ws["A1"].font = TITRE
    ws["A2"] = ("Couleurs : vert = valeur v1 avec sa source ; orange = À VALIDER (valeur v1 du compte "
                "le plus proche ou valeur v1 sans source) ; rouge = À VALIDER et signalé ; gris = sans "
                "effet dans le modèle. Les zéros sont lus en EPS. Ne jamais mettre une élasticité CES égale à 1.")
    ws["A2"].alignment = Alignment(wrap_text=False)

    def titre(r, texte, col_statut):
        ws.cell(r, 1, texte).font = GRAS
        ws.cell(r, col_statut, "Source / statut (colonne non lue : en-tête vide)").font = ITALIQUE

    def statut(r, col, texte, remplissage):
        c = ws.cell(r, col, texte)
        c.fill = remplissage
        c.alignment = Alignment(wrap_text=False)

    # --- PARJ : 10 branches, identiques à la v1 ---------------------------------
    r = 4
    noms = ["sigma_KD", "sigma_LD", "sigma_VA", "sigma_XT"]
    cs = 2 + len(noms) + 1
    titre(r, "Parameters indexed in j", cs)
    for k, e in enumerate(noms):
        ws.cell(r + 1, 2 + k, e).font = GRAS
    for n, j in enumerate(BRANCHES):
        ws.cell(r + 2 + n, 1, j.upper())
        for k, x in enumerate([0.8, 0.8, 0.8, 2]):
            c = ws.cell(r + 2 + n, 2 + k, x)
            c.fill = VERT if noms[k] == "sigma_VA" else GRIS
        statut(r + 2 + n, cs, f"v1 : {SOURCE_V1_VA} ; sigma_KD, sigma_LD, sigma_XT sans effet "
               "(un type de facteur, un produit par branche) mais différents de 1", VERT)
    r = r + 2 + len(BRANCHES) + 1

    # --- PARI : 12 produits ----------------------------------------------------
    cs = 5
    titre(r, "Parameters indexed in i", cs)
    ws.cell(r + 1, 2, "sigma_M").font = GRAS
    ws.cell(r + 1, 3, "sigma_XD").font = GRAS
    for n, i in enumerate(PRODUITS):
        ligne = r + 2 + n
        ws.cell(ligne, 1, i.upper())
        if i == "tour_ext":
            vals = (SIGMA_M[PROCHE_TOUR], VALEUR_SIGMA_XD)
            for k, x in enumerate(vals):
                ws.cell(ligne, 2 + k, x).fill = ORANGE
            statut(ligne, cs, f"À VALIDER : valeurs v1 de {PROCHE_TOUR.upper()} (compte le plus proche : "
                   "TOUR_EXT est dans P_SER en Projet11) ; sans effet : pas de production locale "
                   "(rho_M = -1) ni d'exportation", ORANGE)
            a_valider += [("PARI", "TOUR_EXT", "sigma_M", vals[0], "valeur v1 de SER ; sans effet"),
                          ("PARI", "TOUR_EXT", "sigma_XD", vals[1], "valeur v1 de SER ; sans effet")]
        else:
            ws.cell(ligne, 2, SIGMA_M[i]).fill = GRIS if i == "but" else VERT
            ws.cell(ligne, 3, VALEUR_SIGMA_XD).fill = GRIS if i == "but" else VERT
            texte = f"v1 : {SOURCE_V1_M}"
            if i == "but":
                texte += " ; sans effet pour BUT : pas de production locale ni d'exportation"
            statut(ligne, cs, texte, GRIS if i == "but" else VERT)
    r = r + 2 + len(PRODUITS) + 1

    # --- PARJI : 10 branches x 12 produits -------------------------------------
    cs = 2 + len(PRODUITS) + 1
    titre(r, "Parameters indexed in j,i", cs)
    for k, i in enumerate(PRODUITS):
        ws.cell(r + 1, 2 + k, i.upper()).font = GRAS
    for n, j in enumerate(BRANCHES):
        for k, i in enumerate(PRODUITS):
            c = ws.cell(r + 2 + n, 2 + k, 0.8)
            c.fill = ORANGE if i == "tour_ext" else (GRIS if i == "but" else VERT)
        ws.cell(r + 2 + n, 1, j.upper())
        statut(r + 2 + n, cs, f"v1 : {SOURCE_V1_X} ; colonnes BUT et TOUR_EXT sans effet (aucune "
               "production) ; TOUR_EXT À VALIDER (valeur v1 de SER)", VERT)
    a_valider.append(("PARJI", "10 branches", "TOUR_EXT", 0.8, "valeur v1 de SER ; sans effet"))
    r = r + 2 + len(BRANCHES) + 1

    # --- PARAG : 4 groupes + ISBL + FIRM ----------------------------------------
    cols = MENAGES + ["firm"]
    cs = 2 + len(cols) + 1
    titre(r, "Parameters indexed in ag", cs)
    for k, a in enumerate(cols):
        ws.cell(r + 1, 2 + k, a.upper()).font = GRAS
    # Frisch : valeur centrale validée par l'utilisateur le 08/11/2026 (vert)
    lignes = [("frisch", {h: -3.54 for h in MENAGES}, VERT,
               "Valeur de la littérature ; conclusions robustes de -1,5 à -6 (variante C1). "
               f"Source : {SOURCE_V1_FRISCH} ; même valeur pour les 4 groupes et ISBL")]
    for i in PRODUITS:
        if i == "tour_ext":
            e = ELAST_REVENU[PROCHE_TOUR]
            lignes.append((i.upper(), {h: e for h in MENAGES}, ROUGE,
                           f"À VALIDER - SIGNALÉ : {fr(e, 1)} = valeur v1 de SER (compte le plus proche) ; "
                           "élasticité > 1 : bien de luxe, cohérent avec la concentration des voyages "
                           "sur HU60 (86 %, feuille Budgets M10/M11)"))
        else:
            lignes.append((i.upper(), {h: ELAST_REVENU[i] for h in MENAGES}, ORANGE,
                           f"À VALIDER : {SOURCE_V1_ELAST}, même valeur pour les 4 groupes et ISBL "
                           "(ISBL ne consomme que SER et SNM)"))
    for p in ("sh0O", "tr0O", "ttdh0O"):
        lignes.append((p, {h: 0 for h in MENAGES}, VERT,
                       "v1 : 0 (taux marginal = taux moyen), lu en EPS"))
    lignes.append(("ttdf0O", {"firm": 0}, VERT, "v1 : 0 (taux marginal = taux moyen), lu en EPS"))
    for n, (nom_p, valeurs, remplissage, texte) in enumerate(lignes):
        ligne = r + 2 + n
        ws.cell(ligne, 1, nom_p)
        for k, a in enumerate(cols):
            if a in valeurs:
                ws.cell(ligne, 2 + k, valeurs[a]).fill = remplissage
        statut(ligne, cs, texte, remplissage)
        if remplissage in (ORANGE, ROUGE):
            for h in MENAGES:
                a_valider.append(("PARAG", nom_p, h.upper(), valeurs[h], texte.split(" : ", 1)[1][:90]))
    r = r + 2 + len(lignes) + 1
    ws.cell(r, 1, "Notes (hors blocs, non lues) :").font = GRAS
    ws.cell(r + 1, 1, "- ISBL (S15) est un agent de type « menage » : ses paramètres LES sont "
                      "fictifs ; il est exclu de l'ASD et de l'analyse de bien-être.")
    ws.cell(r + 2, 1, "- exter.py normalise sigma_Y pour chaque ménage (somme des parts "
                      "marginales = 1) : seules les valeurs relatives comptent.")
    ws.column_dimensions["A"].width = 14
    return a_valider


# --- Hypothèses -----------------------------------------------------------------
def ecrire_hypotheses(ws, hyp, cle_ir, d5, journal_rc, journal_ex, internes, v):
    ws["A1"] = "Hypothèses de construction de la MCS (version 2)"
    ws["A1"].font = TITRE
    g = lambda r, c: v.get((r, c), 0.0)
    but_ti = g(("AG", "ti"), ("I", "but"))
    L = []

    def section(t):
        L.append((t, None, None, None, None))

    def ligne(h, val=None, unite="", source="", statut=""):
        L.append((h, val, unite, source, statut))

    section("Source")
    ligne(f"Classeur {SOURCE.name}, feuille {FEUILLE}", None, "", "Lignes et colonnes « Sous-total » "
          "et « Total » ignorées ; MCS_projet11 non utilisée", "source")
    ligne("Contrôle croisé : MCS_agg12.csv identique à la feuille", None, "",
          str(CSV_CONTROLE.relative_to(ICI)), "contrôle")

    section("Butane (BUT) : la source fait foi (décision n° 4)")
    ligne("Compensation BUT (subvention)", -16737.0, "MDH", "Butane!C14 (observation budgétaire)", "source")
    ligne("   TVA non déductible BUT", 2274.182241876364, "MDH", "Butane!C39", "source")
    ligne("   TIC BUT", 127.05338, "MDH", "Butane!C40", "source")
    ligne("   Droits à l'importation BUT", 9.787329738649449, "MDH", "Butane!C41 (restent dans TI : TM "
          "ne porte que sur AGR, IAA, IND, règle v1)", "source")
    ligne("   Impôts positifs BUT (TVA + TIC + droits)", 2411.0229516150134, "MDH", "Butane!C42", "source")
    ligne("Impôts nets BUT = TI(BUT) de la MCS PEP", but_ti, "MDH", "Butane!C43 = MCS_projet12 PRIM_S13 x "
          "P_BUT ; = -C14 + C42", "source")
    ligne("Importations BUT (MCS PEP, après réexportation)", g(("AG", "row"), ("I", "but")), "MDH",
          "Butane!C34 (16 406,056) - réexportation Butane!C35 (0,0096)", "source + règle v1")
    ligne("Marges BUT (commerce 4 527,6 + transport 2 760,4)", g(("I", "ctr"), ("I", "but")), "MDH",
          "Butane!C44 (C45 + C46)", "source")
    ligne("Emplois de BUT au prix d'acquisition", sum(g(("I", "but"), k) for k in comptes_sam(v)),
          "MDH", "Butane!C33 = 234,2 M de bonbonnes x 40 DH (C7, C8)", "source")
    ligne("Subventions CD0 laissées dans PPR", 2500.0, "MDH", "Butane!C56 : reliquat non réaffecté "
          "(information ; reste dans TI(PPR))", "source")
    ligne("Choquer la SUBVENTION seule (sans programmer de scénario) :", None, "",
          "ttic(BUT) = t_sub + t_tax, avec t_sub = tticO(but) x 16737 / 14325,977 et t_tax = tticO(but) x "
          "(-2411,023) / 14325,977 (assiette commune). Baisse de x % de la subvention unitaire, TVA et "
          "autres taxes gardées à leur taux : ttic.fx['but'] = tticO['but'] x (1 - x x 16737 / 14325,977). "
          "Prix cible P1/P0 (ex. 50/40) : ttic.fx['but'] = (1 + tticO['but']) x P1/P0 - 1, toute la "
          "variation étant imputée à la subvention. Voir le commentaire dans exter.py, simulation().",
          "méthode")

    section("Hypothèses v1 remplacées par la source (la source fait foi)")
    usages = {"MEN (4 groupes)": sum(g(("I", "but"), ("AG", h)) for h in MENAGES),
              "AGR": g(("I", "but"), ("J", "agr")), "IAA": g(("I", "but"), ("J", "iaa")),
              "SER": g(("I", "but"), ("J", "ser")), "IND": g(("I", "but"), ("J", "ind"))}
    total_but = sum(usages.values())
    ligne(f"subvention_but v1 = {fr(hyp['subvention_but'], 0)} -> compensation 16 737 (Butane!C14), "
          "TI nette -14 325,977 (C43)", None, "", "construire_mcs.py HYP", "remplacée")
    ligne(f"part_marges_prix v1 = {fr(hyp['part_marges_prix'])} (marges 4 103,2) -> marges 7 287,93 "
          f"(Butane!C44), soit {pct(g(('I', 'ctr'), ('I', 'but')) / total_but)} des emplois", None, "",
          "construire_mcs.py HYP ; Cour des comptes (2014)", "remplacée")
    ligne("Importations BUT v1 = 21 964,8 (valeur - marges + subvention) -> 16 406,056 (Butane!C34)",
          None, "", "construire_mcs.py separer_butane", "remplacée")
    for qui, x in usages.items():
        cle_v1 = "men" if qui.startswith("MEN") else qui.lower()
        ligne(f"usages_but v1 {cle_v1.upper()} = {pct(hyp['usages_but'][cle_v1], 0)} -> "
              f"{fr(x)} MDH soit {pct(x / total_but)}", None, "",
              "Butane!C15, C47 (ménages), C48 (AGR), D79 (IAA), D96 + autres (SER) ; feuille MCS_projet12",
              "remplacée")
    ligne("Conservées de la v1 : bonbonnes (234,2 M) et prix (40 DH), identiques à Butane!C7 et C8 ; "
          "IS, IR, droits_douane, produits_tm, part_max_export", None, "", "construire_mcs.py HYP", "v1")

    section("Fiscalité (hypothèses v1, TGR)")
    ligne("Impôt sur les sociétés -> TD des entreprises (FIRM)", hyp["IS"], "MDH",
          "TGR, BSFP décembre 2023 (net) ; au prorata des versements SEC_S11 et SEC_S12 -> SEC_S13", "v1")
    for s in ("S11", "S12"):
        ligne(f"   dont {s}", journal_rc["TD"][s], "MDH", "", "v1")
    ligne("Impôt sur le revenu -> TD des 4 groupes", hyp["IR"], "MDH",
          "TGR, BSFP décembre 2023 (net) ; total identique à la v1 (contrôle A4)", "v1")
    for gr, k in zip(GROUPES, cle_ir):
        ligne(f"   {gr} : clé TAX = {fr(k, 9)}", journal_rc["TD"][gr], "MDH",
              f"{JSON_S14.relative_to(ICI)}, champ keys.TAX (profil ENNVM D14_001) ; = ledger D5 "
              f"{fr(d5['values'][GROUPES.index(gr)])} / {fr(sum(d5['values']), 0)}",
              "source S14 (décision n° 6)")
    ligne("D5 du HCP pour S14 (impôts courants)", float(d5["national"]), "MDH",
          f"reference_s14.json, ledger D5 ({d5['source_cell']} de MCS2023B14) : l'IR TGR (50 731) "
          "est extrait à la place, comme en v1 ; l'écart de 5 482 reste déduit des TR(GVT, ménage)",
          "information")
    ligne("ISBL (S15) ne paie pas d'IR : aucun D5 pour S15 dans la source", 0.0, "MDH", "", "choix")
    ligne("Droits de douane -> TM", hyp["droits_douane"], "MDH",
          "TGR, BSFP décembre 2023 (net) ; au prorata des importations de "
          + ", ".join(p.upper() for p in hyp["produits_tm"]) + " (identiques à la v1)", "v1")
    for p, x in journal_rc["TM"].items():
        ligne(f"   {p}", x, "MDH", "", "v1")
    ligne("Le reste des versements courants à l'État (cotisations, autres impôts courants) reste en "
          "transferts TR(GVT, agent).", None, "", "", "v1")

    section("Agents et regroupements")
    ligne("FIRM = S11 + S12 ; GVT = S13 ; ROW = ROW_CUR ; HR40, HR60, HU40, HU60 = groupes S14", None,
          "", "Étapes PRIM_, SEC_, USE_ fusionnées ; flux internes supprimés", "v1 étendue")
    ligne("ISBL = S15 (ISBLSM), agent séparé de catégorie « menage » (option a)", None, "",
          "Décision n° 5. EXCLU de l'ASD et de l'analyse de bien-être (variation équivalente). "
          "Sa consommation (SER, SNM) entre dans PIXCON (EQ81 somme sur tous les ménages)", "décision")
    ligne("PRODTAX x A_j -> AG,GVT x J,j (TIP), comme « Autr. I-sub » en v1", None, "", "", "v1")
    ligne("Variation de stocks : P x CAP_s -> I x OTH,VSTK et OTH,VSTK x OTH,INV", None, "", "", "v1")
    ligne("Revenus des facteurs : PRIM_x x LAB -> AG,x x L ; PRIM_x x CAPITAL -> AG,x x K", None, "",
          "Le travail ne va qu'aux 4 groupes (le modèle ne lit AG x L que pour les ménages)", "v1")
    ligne("D8 (USE_S12 -> USE_h, droits à pension, 4 068) -> TR(h, FIRM)", None, "",
          "Budgets!C11 ; même traitement qu'en v1 (UI S12 -> UI S14)", "v1")
    ligne("Transferts entre groupes de ménages -> TR(h, h')", None, "", "admis par EQ47", "v2")

    section("Compte de capital (identique à la v1, décision n° 8)")
    ligne("CAP_*, AN2, FBCF, FIN et ROW_CAP -> OTH,INV", None, "", "construire_mcs.compte_modele : "
          "CAP, AN2, FBCF, FIN et RDM capital -> OTH,INV", "v1")
    ligne("Épargne de chaque agent = B8 brute = CAP_x x USE_x -> OTH,INV x AG,x", None, "",
          "Budgets!H7:H10 pour les 4 groupes (contrôle A4)", "v1")
    inv = internes.get(("OTH", "inv"), [])
    d9_res = sum(x[0] for x in inv if x[3][0].startswith("CAP_") and x[3][1].startswith("CAP_"))
    d9_rdm = sum(x[0] for x in inv if "ROW_CAP" in x[3] and any(s.startswith("CAP_") for s in x[3]))
    ligne("Transferts en capital D9 entre secteurs résidents (cellules CAP x CAP) : internes à INV, "
          "supprimés", d9_res, "MDH", "Exactement comme en v1 (bloc Capital regroupé en INV)", "v1")
    ligne("Transferts en capital D9 avec le RDM (ROW_CAP x CAP et CAP x ROW_CAP) : internes à INV, "
          "supprimés", d9_rdm, "MDH", "Exactement comme en v1 (RDM capital regroupé en INV)", "v1")
    ligne("Besoin de financement B9 de HR60 (-6 993,02) : absorbé dans INV ; ce n'est pas une épargne",
          -6993.021190926382, "MDH", "Budgets!J8 ; épargne B8 de HR60 = +4 527,08 (Budgets!H8)", "v1")
    ligne("Aucune épargne négative n'est attendue (test B5)", None, "", "", "contrôle")

    section("Exportations (règle v1)")
    ligne("Ventes au RDM -> J x X (branche productrice au prorata de sa production) et X x ROW ; "
          "marges sur exportations nulles", None, "", "construire_mcs.traiter_exportations", "v1")
    ligne(f"Exportations > {hyp['part_max_export']:.0%} de la production : l'excédent est une "
          "réexportation déduite des importations", hyp["part_max_export"], "", "", "v1")
    for i, E, Ex, rx, tot in journal_ex:
        ligne(f"   {i.upper()} : exportations {fr(E, 4)} ; retenues {fr(Ex, 4)} ; réexportations "
              f"{fr(rx, 4)} ; production {fr(tot)}", None, "", "", "v1")
    ligne("BUT : 0,0096 MDH exportés, production nulle -> réexportation (décision n° 7)", None, "",
          "Butane!C35 « flux minime conservé »", "décision")

    section("Flux internes supprimés (lignes et colonnes du même compte PEP)")
    for cle, contributions in sorted(internes.items(), key=lambda t: t[0]):
        ligne(f"   {nom(cle)} : {len(contributions)} cellules", sum(x[0] for x in contributions),
              "MDH", "CTR x CTR = diagonale négative des marges (convention SUT)" if cle == ("I", "ctr")
              else "", "v1")

    section("Écriture")
    ligne("Valeurs de la feuille SAM non arrondies (la v1 arrondissait à 3 décimales)", None, "",
          "Équilibre par compte à 1e-6 près (test A1)", "v2")

    ws.append([])
    ws.append(["Hypothèse", "Valeur", "Unité", "Source / commentaire", "Statut"])
    for c in ws[3]:
        c.font = GRAS
        c.fill = ENTETE
    for h, val, unite, source, statut in L:
        if val is None and unite is None:
            ws.append([h])
            ws.cell(ws.max_row, 1).font = GRAS
            ws.cell(ws.max_row, 1).fill = ENTETE
            continue
        ws.append([h, val, unite, source, statut])
        if statut in ("remplacée",):
            ws.cell(ws.max_row, 5).fill = ORANGE
        if isinstance(val, float):
            ws.cell(ws.max_row, 2).number_format = "#,##0.000" if abs(val) > 1 else "0.000000"
    ws.column_dimensions["A"].width = 80
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["D"].width = 100
    ws.column_dimensions["E"].width = 16
    for row in ws.iter_rows(min_row=4):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")


# --- Correspondance ---------------------------------------------------------------
def raison(r, c):
    """Raison de la correspondance, selon le type de cellule PEP."""
    (cr, xr), (cc, xc) = r, c
    if cr == "I" and cc == "J":
        return "Consommation intermédiaire : copie du bloc P x A"
    if cr == "J" and cc == "I":
        return "Production vendue sur le marché intérieur (A x P), moins la part exportée"
    if cr == "J" and cc == "X":
        return "Exportations rattachées à la branche productrice au prorata de sa production (v1)"
    if cr == "X":
        return "Exportations retenues (ventes au RDM dans la limite de 95 % de la production, v1)"
    if cr in ("L", "K") and cc == "J":
        return "Rémunération des facteurs : copie LAB x A / CAPITAL x A"
    if r == ("AG", "gvt") and cc == "J":
        return "Autres impôts nets sur la production (PRODTAX x A) -> TIPO, comme « Autr. I-sub » en v1"
    if r == ("AG", "ti"):
        return "Impôts nets sur les produits (PRIM_S13 x P) moins les droits de douane (v1)"
    if r == ("AG", "tm"):
        return "Droits de douane TGR au prorata des importations AGR, IAA, IND (v1)"
    if r == ("AG", "row") and cc == "I":
        return "Importations (ROW_CUR x P), moins les réexportations (v1)"
    if cr == "I" and cc == "I":
        return "Marges de commerce et transport (P_CTR x P) ; la diagonale CTR x CTR est supprimée (v1)"
    if cr == "I" and cc == "AG":
        return ("Consommation publique (USE_S13 x P)" if xc == "gvt"
                else "Consommation finale (USE_x x P)")
    if cr == "I" and c == ("OTH", "inv"):
        return "FBCF (P x FBCF)"
    if cr == "I" and c == ("OTH", "vstk"):
        return "Variation de stocks (P x CAP_s), comme en v1"
    if r == ("OTH", "vstk"):
        return "Contrepartie des stocks (VSTK x CAP_s regroupés en INV), non lue par le modèle"
    if cr == "AG" and cc in ("L", "K"):
        return "Répartition des revenus des facteurs (PRIM_x x LAB / CAPITAL), étapes fusionnées"
    if r == ("AG", "td"):
        return "IS / IR (TGR, v1) extraits des versements courants à S13"
    if r == ("AG", "gvt") and xc in ("td", "ti", "tm"):
        return "Recettes fiscales versées à l'État (contrepartie, non lue par le modèle)"
    if r == ("OTH", "inv") and c == ("AG", "row"):
        return "Épargne du RDM = solde courant (ROW_CAP x ROW_CUR)"
    if r == ("OTH", "inv"):
        return "Épargne brute B8 (CAP_x x USE_x) ; capital, D9, B9, FIN, ROW_CAP internes à INV (v1)"
    if cr == "AG" and cc == "AG":
        return "Transferts courants entre agents (étapes PRIM/SEC/USE et ROW_CUR fusionnées)"
    return "Voir Hypotheses"


def ecrire_correspondance(ws, m, comptes):
    ws["A1"] = "Correspondance : une ligne par cellule non nulle de la MCS PEP"
    ws["A1"].font = TITRE
    ws["A2"] = ("Cellules source : adresse dans le classeur source (ou hypothèse) et montant affecté. "
                "Une même cellule source peut alimenter deux cellules PEP (reclassement + contrepartie).")
    ws.append(["Ligne PEP", "Colonne PEP", "Valeur (MDH)", "Nb contributions",
               "Cellules source = montant", "Opérations", "Raison"])
    for c in ws[3]:
        c.font = GRAS
        c.fill = ENTETE
    for r in comptes:
        for c in comptes:
            contributions = m.c.get((r, c), [])
            val = sum(x[0] for x in contributions)
            if abs(val) <= 1e-9:
                continue
            par_origine = defaultdict(float)
            ops = []
            for montant, origine, op in contributions:
                par_origine[origine] += montant
                for o in op:
                    if o not in ops:
                        ops.append(o)
            sources = "; ".join(f"{o} = {fr(x, 6)}" for o, x in par_origine.items())
            if not ops:
                ops = ["copie" if len(par_origine) == 1 else f"somme de {len(par_origine)} cellules"]
            elif len(par_origine) > 1:
                ops.insert(0, f"somme de {len(par_origine)} cellules")
            ws.append([nom(r), nom(c), val, len(par_origine), sources[:32000], " | ".join(ops),
                       raison(r, c)])
            ws.cell(ws.max_row, 3).number_format = "#,##0.000"
    ws.auto_filter.ref = f"A3:G{ws.max_row}"
    ws.freeze_panes = "A4"
    for col, largeur in zip("ABCDEFG", (12, 12, 14, 8, 90, 60, 70)):
        ws.column_dimensions[col].width = largeur


def ecrire_controles(ws, ctrl, comptes, v, ecart_source, ecart_csv, n_csv, negatifs):
    ws["A1"] = "Contrôles de construction (les 14 tests sont ajoutés par l'étape 2, etape2_verifier_mcs.py)"
    ws["A1"].font = TITRE
    ws.append([])
    ws.append(["Indicateur", "MDH"])
    for c in ws[3]:
        c.font = GRAS
        c.fill = ENTETE
    ws.append(["Équilibre de la source (écart max ligne - colonne)", ecart_source])
    ws.append([f"Source = MCS_agg12.csv ({n_csv} cellules) : écart max", ecart_csv])
    for k, x in ctrl.items():
        ws.append([k, x])
        ws.cell(ws.max_row, 2).number_format = "#,##0.000"
    ws.append(["Cellules négatives", "; ".join(f"{nom(r)} x {nom(c)} = {x:,.3f}" for (r, c), x in negatifs)])
    ws.append([])
    ws.append(["Compte", "Total ligne", "Total colonne", "Écart"])
    for c in ws[ws.max_row]:
        c.font = GRAS
        c.fill = ENTETE
    lig, col = totaux(v)
    for k in comptes:
        ws.append([nom(k), lig[k], col[k], lig[k] - col[k]])
        for x in (2, 3):
            ws.cell(ws.max_row, x).number_format = "#,##0.000"
    ws.column_dimensions["A"].width = 55
    for x in "BCD":
        ws.column_dimensions[x].width = 18


# ============================================================================
# Programme principal
# ============================================================================
def lire_projet12_csv(fichier):
    """Variante de sensibilité C4 : MCS à 12 produits régénérée par
    Reproduction_MCS_finale/calcul/compute_mcs.py au format de MCS_agg12.csv.
    Même sortie que lire_projet12 ; les adresses sont « fichier[ligne;colonne] »."""
    cellules = lire_csv(fichier)
    with open(fichier, encoding="utf-8-sig", newline="") as f:
        lecteur = csv.reader(f)
        colonnes = next(lecteur)[1:]
        lignes = [l[0] for l in lecteur]
    adresses = {k: f"{Path(fichier).name}[{k[0]};{k[1]}]" for k in cellules}
    return cellules, lignes, colonnes, adresses


def construire(source=SOURCE, sortie=SORTIE, hyp=HYP, ecrire=True, variante=None):
    """variante : None pour la MCS centrale (classeur source, toutes les
    feuilles) ; sinon (sensibilité C4) la source est un CSV au format
    MCS_agg12.csv, sans contrôle croisé, et seules SAM, PAR et Controles sont
    écrites."""
    # 1. Lecture et contrôles de la source (arrêt si déséquilibre : pas de
    #    rééquilibrage silencieux)
    if variante is None:
        cellules, lignes, colonnes, adresses = lire_projet12(source)
    else:
        cellules, lignes, colonnes, adresses = lire_projet12_csv(source)
    attendus = (["P_" + i.upper() for i in PRODUITS] + ["A_" + j.upper() for j in BRANCHES])
    manquants = [x for x in attendus if x not in lignes]
    if manquants or any("U99" in x for x in lignes + colonnes):
        raise ValueError(f"Comptes inattendus dans {FEUILLE} : manquants {manquants} ou U99 présent")
    ecart_source = verifier_equilibre(cellules, "lecture de la source")
    n_csv, ecart_csv = comparer_csv(cellules, lire_csv()) if variante is None else (0, float("nan"))
    cle_ir, d5 = lire_cle_ir()

    m = MatriceTracee()
    for (r, c), x in cellules.items():
        m.ajouter((r, c), x, f"{adresses[(r, c)]} ({r} x {c})")

    # 2 à 4. Reclassements, regroupement, exportations
    journal_rc = reclasser(m, hyp, cle_ir, adresses)
    pep, internes = agreger(m)
    journal_ex = traiter_exportations(pep, hyp)
    v = pep.valeurs()
    ctrl = controles(v)
    negatifs = sorted(((k, x) for k, x in v.items() if x < 0), key=lambda t: t[1])

    resultat = {"valeurs": v, "matrice": pep, "internes": internes, "journal_ex": journal_ex,
                "journal_rc": journal_rc, "cle_ir": cle_ir, "d5": d5, "controles": ctrl,
                "ecart_source": ecart_source, "ecart_csv": ecart_csv, "negatifs": negatifs,
                "source": cellules, "adresses": adresses}
    if not ecrire:
        return resultat

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SAM"
    plage, comptes = ecrire_sam(ws, v)
    if variante is not None:
        ws["A1"] = f"MCS Maroc 2023 au format PEP - VARIANTE DE SENSIBILITÉ {variante} (pas la MCS centrale)"
        ws["A2"] = f"Source : {Path(source).name}, régénéré par compute_mcs.py (voir sensibilite.xlsx)"
    a_valider = ecrire_par(wb.create_sheet("PAR"))
    if variante is None:
        ecrire_hypotheses(wb.create_sheet("Hypotheses"), hyp, cle_ir, d5, journal_rc, journal_ex,
                          internes, v)
        ecrire_correspondance(wb.create_sheet("Correspondance"), pep, comptes)
    ecrire_controles(wb.create_sheet("Controles"), ctrl, comptes, v, ecart_source, ecart_csv,
                     n_csv, negatifs)
    wb.save(sortie)
    resultat.update(plage=plage, comptes=comptes, a_valider=a_valider)
    return resultat


if __name__ == "__main__":
    chemins.creer_dossiers()
    source = Path(sys.argv[1]) if len(sys.argv) > 1 else SOURCE
    sortie = Path(sys.argv[2]) if len(sys.argv) > 2 else SORTIE
    res = construire(source, sortie)
    print(f"MCS écrite dans {sortie.name} ; plage à lire : {res['plage']} "
          f"({len(res['comptes'])} comptes, {len(res['valeurs'])} cellules non nulles)")
    print(f"  source équilibrée à {res['ecart_source']:.1e} ; identique au CSV à {res['ecart_csv']:.1e}")
    for k, x in res["controles"].items():
        print(f"  {k:55s} {fr(x):>16s}")
    print("  cellules négatives :")
    for (r, c), x in res["negatifs"]:
        print(f"    {nom(r)} x {nom(c)} = {fr(x)}")
    print(f"  valeurs PAR « À VALIDER » : {len(res['a_valider'])}")
