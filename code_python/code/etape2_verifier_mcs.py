"""
Étape 2 - 14 tests de la MCS v2 (sorties/MCS_PEP_2023_v2.xlsx) et du modèle exter.py
=====================================================================================

A. Comptabilité de la MCS
   A1 équilibre de chaque compte ; A2 conservation par rapport à la source ;
   A3 PIB par les 3 optiques et épargne = investissement ; A4 chiffres repères.
B. Cohérence économique
   B5 cellules négatives ; B6 valeur ajoutée des branches ; B7 BUT et TOUR_EXT ;
   B8 budget des ménages et paramètres LES.
C. Modèle exter.py
   C9 lecture par donnees.py ; C10 taille ; C11 réplication ; C12 homogénéité ;
   C13 choc butane 40 -> 50 DH (test_choc_v2.xlsx) ; C14 non-régression v1.

Chaque test donne la valeur, la tolérance et OK / ÉCHEC. Les résultats sont
aussi écrits dans la feuille Controles de sorties/MCS_PEP_2023_v2.xlsx ; le choc
C13 est détaillé dans sorties/test_choc_v2.xlsx.
Aucune correction n'est appliquée : un ÉCHEC est seulement signalé.

Écart utilisé pour les variables du modèle (comme verification.py) :
|x - x_ref| / max(|x_ref|, 1).

Exécution : python code/etape2_verifier_mcs.py      (environ 4 minutes : deux modèles)
"""

import ast
import json
import math
import re
import subprocess
import sys
import tempfile
import time
import types
from collections import defaultdict
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

ICI = Path(__file__).resolve().parent
TOL = 1e-6
PIB_SOURCE = 1485635.0
PRIX_AVANT, PRIX_APRES = 40.0, 50.0          # DH la bonbonne de 12 kg (choc C13)
import chemins                   # noqa: E402
RACINE = chemins.RACINE
SORTIE_CHOC = chemins.TEST_CHOC
FICHIER_V1 = chemins.MCS_V1

# Classement des variables (repris de verification.py, test 4)
VOLUMES = {"C", "CG", "CI", "CMIN", "CTH_REAL", "DD", "DI", "DIT", "DS", "EX", "EXD",
           "G_REAL", "GDP_BP_REAL", "GDP_MP_REAL", "GFCF_REAL", "IM", "INV", "KD",
           "KDC", "KS", "LD", "LDC", "LS", "MRGN", "Q", "VA", "VSTK", "XS", "XST"}
PRIX = {"e", "P", "PC", "PCI", "PD", "PE", "PE_FOB", "PIXCON", "PIXGDP", "PIXGVT",
        "PIXINV", "PL", "PM", "PP", "PT", "PVA", "R", "RC", "RK", "RTI", "W", "WC", "WTI"}
NOMINAL = {"CAB", "CTH", "G", "GDP_BP", "GDP_FD", "GDP_IB", "GDP_MP", "GFCF", "IT",
           "SF", "SG", "SH", "SROW", "TDF", "TDFT", "TDH", "TDHT", "TIC", "TICT", "TIK",
           "TIKT", "TIM", "TIMT", "TIP", "TIPT", "TIW", "TIWT", "TIX", "TIXT", "TPRCTS",
           "TPRODN", "TR", "YDF", "YDH", "YF", "YFK", "YFTR", "YG", "YGK", "YGTR", "YH",
           "YHK", "YHL", "YHTR", "YROW",
           # Ajout ASD dans exter.py : montants en MDH, donc nominaux
           "ASD", "ASDT"}
INCHANGES = {"PWM", "PWX", "sh0", "sh1", "tr0", "tr1", "ttdf0", "ttdf1", "ttdh0",
             "ttdh1", "ttic", "ttik", "ttim", "ttip", "ttiw", "ttix", "LEON"}


# ---------------------------------------------------------------------------
# Outils
# ---------------------------------------------------------------------------
def lire_config(fichier=ICI / "exter.py"):
    """CONFIG de exter.py, lu sans exécuter le modèle (ast.literal_eval)."""
    arbre = ast.parse(Path(fichier).read_text(encoding="utf-8"))
    for noeud in arbre.body:
        if isinstance(noeud, ast.Assign) and any(getattr(t, "id", "") == "CONFIG" for t in noeud.targets):
            return ast.literal_eval(noeud.value)
    raise ValueError("CONFIG introuvable dans exter.py")


def charger_exter(remplacements=None, nom_module="exter_variante"):
    """Exécute exter.py avec un CONFIG modifié EN MÉMOIRE (le fichier n'est pas
    touché) : le code est coupé juste après CONFIG, CONFIG est mis à jour, puis
    le reste du modèle est exécuté. Le bloc __main__ ne s'exécute pas."""
    chemin = ICI / "exter.py"
    source = chemin.read_text(encoding="utf-8")
    debut, fin = source.split("\nm = gp.Container()\n", 1)
    module = types.ModuleType(nom_module)
    module.__file__ = str(chemin)
    exec(compile(debut, str(chemin), "exec"), module.__dict__)
    module.CONFIG.update(remplacements or {})
    exec(compile("m = gp.Container()\n" + fin, str(chemin), "exec"), module.__dict__)
    return module


def ecart(x, x_ref):
    return abs(x - x_ref) / max(abs(x_ref), 1.0)


def cle(nom, valeurs):
    return (nom.lower(), tuple(str(v).lower() for v in valeurs))


def valeurs_symboles(symboles, colonne):
    res = {}
    for s in symboles:
        rec = s.records
        if rec is None or rec.empty:
            continue
        pos = rec.columns.get_loc(colonne)
        for ligne in rec.itertuples(index=False, name=None):
            res[cle(s.name, ligne[:s.dimension])] = float(ligne[pos])
    return res


def pire_par_variable(a, ref):
    """Écart maximal par variable : {nom: (écart, indices)}."""
    res = {}
    for c in set(a) | set(ref):
        e = ecart(a.get(c, 0.0), ref.get(c, 0.0))
        if c[0] not in res or e > res[c[0]][0]:
            res[c[0]] = (e, ".".join(c[1]))
    return res


def residu_max(module):
    """Résidu maximal des équations après résolution : |niveau - second membre|."""
    pire = (0.0, "")
    for eq in module.m.getEquations():
        rec = eq.records
        if rec is None or rec.empty:
            continue
        r = (rec["level"] - rec["lower"]).abs()
        k = int(r.values.argmax())
        if r.iloc[k] > pire[0]:
            pire = (float(r.iloc[k]), f"{eq.name}({'.'.join(map(str, rec.iloc[k, :eq.dimension]))})")
    return pire


def fmt(x, d=6):
    if isinstance(x, float):
        if x != 0 and (abs(x) < 1e-3 or abs(x) >= 1e7):
            return f"{x:.3e}"
        return f"{x:,.{d}f}".replace(",", " ")
    return str(x)


RESULTATS = []


def verdict(num, groupe, intitule, valeur, tolerance, ok, detail=""):
    RESULTATS.append({"N°": num, "Groupe": groupe, "Test": intitule, "Valeur": valeur,
                      "Tolérance": tolerance, "Résultat": "OK" if ok else "ÉCHEC", "Détail": detail})
    print(f"--> {num} {intitule} : {'OK' if ok else 'ÉCHEC'} | valeur {fmt(valeur) if isinstance(valeur, float) else valeur}"
          f" | tolérance {tolerance}\n    {detail}")


def titre(t):
    print("\n" + "=" * 78 + f"\n{t}\n" + "=" * 78)


# ===========================================================================
# Lecture : la MCS telle que le modèle la lit (donnees.py) et la source
# ===========================================================================
import etape1_construire_mcs as c2   # noqa: E402
import donnees                   # noqa: E402

CONFIG = lire_config()
records, comptes = donnees.lire_mcs(RACINE / CONFIG["fichier_mcs"], CONFIG["feuille_mcs"],
                                    CONFIG["plage_mcs"])
V = {((r.cat_ligne, r.compte_ligne), (r.cat_col, r.compte_col)): r.value
     for r in records.itertuples(index=False)}
P = lambda r, c: V.get((r, c), 0.0)
SRC, LIGNES_SRC, COLONNES_SRC, ADRESSES = c2.lire_projet12()
S = lambda r, c: SRC.get((r, c), 0.0)
WB_SRC = c2.ouvrir_classeur(c2.SOURCE)
cellule = lambda f, a: float(WB_SRC[f][a].value)
CONS = c2.construire(ecrire=False)          # journaux de construction (réexportations...)
REEXPORT = {i: rx for i, E, Ex, rx, tot in CONS["journal_ex"]}
MEN, GRP = c2.MENAGES, [g.lower() for g in c2.GROUPES]
I_, J_ = c2.PRODUITS, c2.BRANCHES
AG = lambda a: ("AG", a)

# ===========================================================================
titre("A. Comptabilité de la MCS")
# ===========================================================================
# A1 - équilibre de chaque compte
lig, col = defaultdict(float), defaultdict(float)
for (r, c), x in V.items():
    lig[r] += x
    col[c] += x
ecarts = {k: lig[k] - col[k] for k in set(lig) | set(col)}
k_pire = max(ecarts, key=lambda k: abs(ecarts[k]))
verdict("A1", "A", "Équilibre de chaque compte (max |ligne - colonne|)", abs(ecarts[k_pire]), TOL,
        abs(ecarts[k_pire]) < TOL, f"{len(ecarts)} comptes ; pire : {c2.nom(k_pire)}")

# A2 - conservation par rapport à la source
cons = []


def conserver(intitule, paires):
    """paires : liste de (valeur PEP, valeur source, libellé)."""
    pire = max(paires, key=lambda t: abs(t[0] - t[1]), default=(0.0, 0.0, "-"))
    cons.append((intitule, abs(pire[0] - pire[1]), len(paires), pire[2]))


SECT_CONSO = {**{g.lower(): "USE_" + g for g in c2.GROUPES}, "isbl": "USE_S15", "gvt": "USE_S13"}
conserver("Consommation finale USE_x x P = I x AG", [
    (P(("I", i), AG(a)), S("P_" + i.upper(), u), f"{i}/{a}") for a, u in SECT_CONSO.items() for i in I_])
conserver("Aucune consommation finale des entreprises (USE_S11/S12 x P = 0)", [
    (0.0, S("P_" + i.upper(), u), f"{i}/{u}") for u in ("USE_S11", "USE_S12") for i in I_])
conserver("Consommations intermédiaires P x A = I x J", [
    (P(("I", i), ("J", j)), S("P_" + i.upper(), "A_" + j.upper()), f"{i}/{j}") for i in I_ for j in J_])
conserver("Production A x P = J x I + J x X", [
    (P(("J", j), ("I", i)) + P(("J", j), ("X", i)), S("A_" + j.upper(), "P_" + i.upper()), f"{j}/{i}")
    for i in I_ for j in J_])
conserver("Facteurs et TIP : LAB, CAPITAL, PRODTAX x A", [
    (P(pep, ("J", j)), S(src, "A_" + j.upper()), f"{src}/{j}")
    for pep, src in ((("L", "trav"), "LAB"), (("K", "cap"), "CAPITAL"), (AG("gvt"), "PRODTAX"))
    for j in J_])
conserver("FBCF P x FBCF = I x INV", [
    (P(("I", i), ("OTH", "inv")), S("P_" + i.upper(), "FBCF"), i) for i in I_])
conserver("Stocks somme des P x CAP_s = I x VSTK", [
    (P(("I", i), ("OTH", "vstk")), sum(x for (r, c), x in SRC.items()
                                       if r == "P_" + i.upper() and c.startswith("CAP_")), i) for i in I_])
conserver("Marges P_CTR x P (hors diagonale) = I,CTR x I", [
    (P(("I", "ctr"), ("I", i)), S("P_CTR", "P_" + i.upper()), i) for i in I_ if i != "ctr"])
conserver("Impôts nets PRIM_S13 x P = TI + TM", [
    (P(AG("ti"), ("I", i)) + P(AG("tm"), ("I", i)), S("PRIM_S13", "P_" + i.upper()), i) for i in I_])
conserver("Importations ROW_CUR x P = ROW x I + réexportations", [
    (P(AG("row"), ("I", i)) + REEXPORT.get(i, 0.0), S("ROW_CUR", "P_" + i.upper()), i) for i in I_])
conserver("Exportations P x ROW_CUR = X x ROW + réexportations", [
    (P(("X", i), AG("row")) + REEXPORT.get(i, 0.0), S("P_" + i.upper(), "ROW_CUR"), i) for i in I_])
agent_src = {x: c2.compte_pep(x)[1] for x in LIGNES_SRC + COLONNES_SRC
             if c2.compte_pep(x)[0] == "AG" and c2.compte_pep(x)[1] in c2.AGENTS}
conserver("Revenus des facteurs par agent (PRIM_x / ROW_CUR x LAB, CAPITAL)", [
    (P(AG(a), pep), sum(x for (r, c), x in SRC.items() if c == src and agent_src.get(r) == a), f"{a}/{src}")
    for a in c2.AGENTS for pep, src in ((("L", "trav"), "LAB"), (("K", "cap"), "CAPITAL"))])
conserver("Épargne B8 CAP_x x USE_x = INV x AG (et ROW_CAP x ROW_CUR)", [
    (P(("OTH", "inv"), AG(a)), sum(x for (r, c), x in SRC.items()
                                   if c2.compte_pep(r) == ("OTH", "inv") and agent_src.get(c) == a), a)
    for a in c2.AGENTS])
conserver("Transferts courants entre agents (+ TD pour l'État)", [
    (P(AG(a), AG(b)) + (P(AG("td"), AG(b)) if a == "gvt" else 0.0),
     sum(x for (r, c), x in SRC.items() if agent_src.get(r) == a and agent_src.get(c) == b), f"{a}<-{b}")
    for a in c2.AGENTS for b in c2.AGENTS if a != b])
n_csv, ecart_csv = c2.comparer_csv(SRC, c2.lire_csv())
cons.append(("Source MCS_projet12 = MCS_agg12.csv", ecart_csv, n_csv, "-"))
for intitule, e, n, ou in cons:
    print(f"    {intitule:68s} {n:4d} cellules, écart max {e:.2e} ({ou})")
pire_a2 = max(cons, key=lambda t: t[1])
verdict("A2", "A", "Conservation par rapport à la source (14 blocs + CSV)", pire_a2[1], TOL,
        pire_a2[1] < TOL, f"pire bloc : {pire_a2[0]} ({pire_a2[3]})")

# A3 - PIB par 3 optiques ; épargne + épargne étrangère = investissement
ctrl = c2.controles(V)
pibs = {k: ctrl[k] for k in ctrl if k.startswith("PIB")}
e_pib = max(abs(x - PIB_SOURCE) for x in pibs.values())
e_si = abs(ctrl["Écart épargne - investissement"])
verdict("A3", "A", "PIB 3 optiques = 1 485 635 ; épargne (y c. RDM) = investissement",
        max(e_pib, e_si), TOL, max(e_pib, e_si) < TOL,
        "PIB " + " / ".join(fmt(x, 3) for x in pibs.values())
        + f" (Controles!B11, B12, B17 = {fmt(cellule('Controles', 'B11'), 0)}) ; "
        f"S - I = {e_si:.1e} ; épargne RDM {fmt(ctrl['Épargne ROW'], 0)}")

# A4 - chiffres repères
reperes = []


def repere(intitule, pep, ref, ou):
    reperes.append((intitule, pep, ref, abs(pep - ref), ou))


cle_ir = CONS["cle_ir"]
repere("Subvention nette BUT : TI(BUT)", P(AG("ti"), ("I", "but")), cellule("Butane", "C43"), "Butane!C43")
repere("TI(BUT) = -compensation + impôts positifs", P(AG("ti"), ("I", "but")),
       -cellule("Butane", "C14") + cellule("Butane", "C42"), "Butane!C14, C42")
repere("Importations BUT + réexportation", P(AG("row"), ("I", "but")) + REEXPORT["but"],
       cellule("Butane", "C34"), "Butane!C34")
repere("Réexportation BUT (règle v1)", REEXPORT["but"], cellule("Butane", "C35"), "Butane!C35")
repere("Marges BUT", P(("I", "ctr"), ("I", "but")), cellule("Butane", "C44"), "Butane!C44")
repere("Emplois de BUT au prix d'acquisition", sum(x for (r, c), x in V.items() if r == ("I", "but")),
       cellule("Butane", "C33"), "Butane!C33")
repere("BUT consommé par l'agriculture", P(("I", "but"), ("J", "agr")), cellule("Butane", "C48"), "Butane!C48")
for n, g in enumerate(GRP):
    repere(f"Consommation de BUT {g.upper()}", P(("I", "but"), AG(g)), cellule("Budgets", f"K{7 + n}"),
           f"Budgets!K{7 + n}")
repere("Consommation des 4 groupes", sum(P(("I", i), AG(g)) for i in I_ for g in GRP),
       cellule("Controles", "B21"), "Controles!B21")
for n, g in enumerate(GRP):
    repere(f"Consommation {g.upper()}", sum(P(("I", i), AG(g)) for i in I_), cellule("Budgets", f"E{7 + n}"),
           f"Budgets!E{7 + n}")
repere("TOUR_EXT consommé par les ménages", sum(P(("I", "tour_ext"), AG(g)) for g in GRP),
       cellule("Controles", "B25"), "Controles!B25")
for n, g in enumerate(GRP):
    repere(f"TOUR_EXT {g.upper()}", P(("I", "tour_ext"), AG(g)), cellule("Budgets", f"M{7 + n}"),
           f"Budgets!M{7 + n}")
for n, g in enumerate(GRP):
    repere(f"Épargne {g.upper()} = B8 de la source", P(("OTH", "inv"), AG(g)), cellule("Budgets", f"H{7 + n}"),
           f"Budgets!H{7 + n}")
repere("Épargne ISBL = B8 de S15", P(("OTH", "inv"), AG("isbl")), S("CAP_S15", "USE_S15"),
       ADRESSES[("CAP_S15", "USE_S15")])
repere("IS : TD(FIRM) = TGR v1", P(AG("td"), AG("firm")), c2.HYP["IS"], "construire_mcs.py HYP['IS']")
repere("IR : somme des TD(ménages) = TGR v1", sum(P(AG("td"), AG(h)) for h in MEN), c2.HYP["IR"],
       "construire_mcs.py HYP['IR']")
for g, k in zip(GRP, cle_ir):
    repere(f"IR {g.upper()} = 50 731 x clé TAX", P(AG("td"), AG(g)), c2.HYP["IR"] * k,
           "reference_s14.json keys.TAX")
repere("Pas d'IR pour ISBL", P(AG("td"), AG("isbl")), 0.0, "choix (aucun D5 S15)")
for t in reperes:
    print(f"    {t[0]:48s} PEP {fmt(t[1], 4):>16s}  repère {fmt(t[2], 4):>16s}  écart {t[3]:.1e}  {t[4]}")
pire_a4 = max(reperes, key=lambda t: t[3])
verdict("A4", "A", f"Chiffres repères ({len(reperes)} : BUT, conso, TOUR_EXT, épargne B8, IS/IR)",
        pire_a4[3], TOL, pire_a4[3] < TOL, f"pire : {pire_a4[0]} ({pire_a4[4]})")

# ===========================================================================
titre("B. Cohérence économique")
# ===========================================================================
# B5 - cellules négatives : autorisées = subvention BUT + négatifs déjà dans la v1
rec_v1, _ = donnees.lire_mcs(FICHIER_V1, "SAM", "A4:AR47")
neg_v1 = {((r.cat_ligne, r.compte_ligne), (r.cat_col, r.compte_col))
          for r in rec_v1.itertuples(index=False) if r.value < 0}
autorises = neg_v1 | {(AG("ti"), ("I", "but"))}
negatifs = {k: x for k, x in V.items() if x < 0}
interdits = {k: x for k, x in negatifs.items() if k not in autorises}
epargne_neg = {a: P(("OTH", "inv"), AG(a)) for a in c2.AGENTS if P(("OTH", "inv"), AG(a)) < 0}
verdict("B5", "B", "Cellules négatives (autorisées : TI(BUT) et négatifs de la v1 ; aucune épargne < 0)",
        float(len(negatifs)), "liste fermée", not interdits and not epargne_neg,
        "; ".join(f"{c2.nom(r)} x {c2.nom(c)} = {fmt(x, 3)}{'' if (r, c) in autorises else ' (NON AUTORISÉ)'}"
                  for (r, c), x in sorted(negatifs.items(), key=lambda t: t[1]))
        + f" ; épargnes négatives : {epargne_neg or 'aucune'} ; SH(HR60) = {fmt(P(('OTH', 'inv'), AG('hr60')), 3)}")

# B6 - valeur ajoutée des branches
va = {j: (P(("L", "trav"), ("J", j)), P(("K", "cap"), ("J", j))) for j in J_}
mauvais = [j for j, (l, k) in va.items() if not (l > 0 and k > 0)]
j_min = min(va, key=lambda j: min(va[j]))
verdict("B6", "B", "Chaque branche : VA > 0 avec L > 0 et K > 0", min(min(x) for x in va.values()), "> 0",
        not mauvais, f"plus petit facteur : {j_min.upper()} (L {fmt(va[j_min][0], 1)}, K {fmt(va[j_min][1], 1)})"
        + (f" ; en défaut : {mauvais}" if mauvais else ""))

# B7 - BUT et TOUR_EXT
pb = []
for i in ("but", "tour_ext"):
    prod = sum(P(("J", j), ("I", i)) + P(("J", j), ("X", i)) for j in J_)
    if prod != 0:
        pb.append(f"{i} produit {prod}")
    if ("X", i) in {k[0] for k in V} | {k[1] for k in V}:
        pb.append(f"compte X,{i} présent")
    if P(("I", i), AG("row")) != 0:
        pb.append(f"{i} vendu au RDM")
    if P(AG("row"), ("I", i)) <= 0:
        pb.append(f"{i} sans importation")
emplois_tour = {c: x for (r, c), x in V.items() if r == ("I", "tour_ext")}
hors_menages = [c2.nom(c) for c in emplois_tour if c not in [AG(g) for g in GRP]]
if hors_menages:
    pb.append(f"TOUR_EXT utilisé hors des 4 groupes : {hors_menages}")
u99 = [x for x in LIGNES_SRC + COLONNES_SRC + [c for l in comptes.values() for c in l] if "u99" in x.lower()]
if u99:
    pb.append(f"U99 présent : {u99}")
verdict("B7", "B", "BUT et TOUR_EXT : ni production ni exportation, importations > 0, TOUR_EXT = 4 groupes, pas d'U99",
        float(len(pb)), 0, not pb,
        "; ".join(pb) or f"IM(BUT) {fmt(P(AG('row'), ('I', 'but')), 3)} ; IM(TOUR_EXT) "
        f"{fmt(P(AG('row'), ('I', 'tour_ext')), 3)} ; emplois TOUR_EXT : {', '.join(c2.nom(c) for c in emplois_tour)}")

# ===========================================================================
titre("C. Modèle exter.py (MCS v2)")
# ===========================================================================
t0 = time.time()
erreur_c9 = None
try:
    import exter          # construit les sections 1 à 6.2 avec le CONFIG du fichier (v2)
except Exception as exc:  # noqa: BLE001 - toute erreur de lecture ou de calibration
    erreur_c9 = exc
print(f"  modèle construit en {time.time() - t0:.0f} s")

if erreur_c9 is not None:
    verdict("C9", "C", "donnees.py lit la v2 (10 J, 12 I, pas d'erreur 116)", 0.0, "-", False,
            f"{type(erreur_c9).__name__} : {str(erreur_c9)[:300]}")
    for n in ("B8", "C10", "C11", "C12", "C13"):
        verdict(n, "C", "non exécuté", 0.0, "-", False, "C9 en échec")
else:
    import gamspy as gp
    ens = exter.ens
    par = exter.par
    attendu = ([("frisch", h) for h in ens["H"]] + [(p, h) for p in ("sh0O", "tr0O", "ttdh0O") for h in ens["H"]]
               + [("ttdf0O", f) for f in ens["F"]] + [(i, h) for i in ens["I"] for h in ens["H"]])
    presentes = set(zip(par["PARAG"]["dim1"], par["PARAG"]["dim2"]))
    manquantes = [x for x in attendu if x not in presentes]
    # EPS comptés dans les paramètres chargés par exter.py (le GDX des données
    # n'est plus écrit par défaut : CONFIG["ecrire_gdx"] = False)
    n_eps = sum(int(p.records["value"].map(gp.SpecialValues.isEps).sum())
                for p in (exter.PARJ, exter.PARI, exter.PARJI, exter.PARAG))
    ok9 = len(ens["J"]) == 10 and len(ens["I"]) == 12 and not manquantes and n_eps > 0
    verdict("C9", "C", "donnees.py lit la v2 (10 J, 12 I, pas d'erreur 116)", float(len(ens["I"])), "10 J, 12 I",
            ok9, f"J {len(ens['J'])}, I {len(ens['I'])}, H {ens['H']}, F {ens['F']} ; {len(records)} cellules ; "
            f"étiquettes PARAG manquantes : {manquantes or 'aucune'} ; {n_eps} EPS dans PARJ, PARI, PARJI, PARAG")

    # B8 - budget des ménages (MCS) et paramètres LES (calibrés par exter.py)
    budget = {}
    for h in MEN:
        yh = P(AG(h), ("L", "trav")) + P(AG(h), ("K", "cap")) + sum(P(AG(h), AG(a)) for a in c2.AGENTS)
        ydh = yh - P(AG("td"), AG(h)) - P(AG("gvt"), AG(h))
        cth = ydh - P(("OTH", "inv"), AG(h)) - sum(P(AG(a), AG(h)) for a in c2.AGENTS if a != "gvt")
        budget[h] = cth - sum(P(("I", i), AG(h)) for i in I_)
    gam = exter.gamma_LES.records
    cmin = {(r.I, r.H): r.value for r in exter.CMINO.records.itertuples(index=False)}
    co = {(r.I, r.H): r.value for r in exter.CO.records.itertuples(index=False)}
    pb8 = []
    for (i, h), c in co.items():
        if c > 0 and not (0 < cmin.get((i, h), 0.0) < c):
            pb8.append(f"CMIN({i},{h}) = {cmin.get((i, h), 0.0):.3f} hors ]0, C = {c:.3f}[")
    g_pos = gam[gam["value"] <= 0]
    somme_g = gam.groupby("H")["value"].sum()
    if not g_pos.empty:
        pb8.append(f"{len(g_pos)} parts marginales <= 0")
    if (somme_g - 1).abs().max() > TOL:
        pb8.append("somme des parts marginales != 1")
    ratio = min(cmin[k] / co[k] for k in co if co[k] > 0)
    e_budget = max(abs(x) for x in budget.values())
    verdict("B8", "B", "Budget des ménages (Y - TD - TR - S = C) ; LES : parts > 0, 0 < CMIN < C",
            e_budget, TOL, e_budget < TOL and not pb8,
            f"écart budgétaire max {e_budget:.1e} ; parts marginales : {len(gam)} > 0, somme 1 à "
            f"{(somme_g - 1).abs().max():.1e} ; CMIN/C entre {ratio:.3f} et "
            f"{max(cmin[k] / co[k] for k in co if co[k] > 0):.3f}" + (" ; " + " ; ".join(pb8) if pb8 else ""))

    # C11 (résolution de calibration) puis C10 (taille, connue après résolution)
    initiaux = valeurs_symboles(exter.m.getVariables(), "level")
    statut = exter.resoudre(RACINE / CONFIG["fichier_lst"] if CONFIG.get("fichier_lst") else None)
    n_eq, n_var = int(exter.PEP11.num_equations), int(exter.PEP11.num_variables)
    iterations = int(exter.PEP11.num_iterations)
    leon = exter.LEON.toValue()
    residu = residu_max(exter)
    base = valeurs_symboles(exter.m.getVariables(), "level")
    pires = pire_par_variable(base, initiaux)
    var_pire = max(pires, key=lambda n: pires[n][0])
    licence = subprocess.run([str(Path(sys.executable).with_name("gamspy.exe")), "show", "license"],
                             capture_output=True, text=True, encoding="utf-8", errors="replace").stdout
    academique = "ACADEMIC" in licence.upper()
    # Licence académique GAMSPy : pas de limite de taille. Licence communautaire :
    # 2 500 lignes et colonnes pour un modèle non linéaire ; mode démo : 1 000.
    limite = math.inf if academique else 2500
    verdict("C10", "C", "Modèle carré et taille sous la limite de licence", float(n_eq),
            "n_eq = n_var <= limite", n_eq == n_var and n_eq <= limite and statut.name == "Solved",
            f"{n_eq} équations, {n_var} variables ; licence {'GAMSPy académique (sans limite)' if academique else 'non académique (limite 2 500)'}"
            f" ; au-delà de la limite du mode démo de GAMS (1 000) : {'oui' if n_eq > 1000 else 'non'}")
    verdict("C11", "C", "Réplication (statut, itérations, résidu, LEON, écart par variable)",
            pires[var_pire][0], TOL,
            statut.name == "Solved" and abs(leon) < TOL and residu[0] < TOL and pires[var_pire][0] < TOL,
            f"statut {statut.name} ; {iterations} itération(s) ; résidu max {residu[0]:.1e} ({residu[1]}) ; "
            f"LEON {leon:.1e} ; pire variable {var_pire}({pires[var_pire][1]}) "
            f"; 5 plus grands écarts : " + ", ".join(
                f"{n} {e:.1e}" for n, (e, _) in sorted(pires.items(), key=lambda t: -t[1][0])[:5]))
    ECARTS_C11 = pd.DataFrame([(n, e, ind) for n, (e, ind) in pires.items()],
                              columns=["Variable", "Écart max", "Indices"]).sort_values("Écart max", ascending=False)

    # Colonnes du modèle (variables présentes dans une équation), lues dans le
    # « Column Listing » du .lst, comme dans verification.py (test 4)
    dossier = Path(tempfile.mkdtemp())
    liste = dossier / "colonnes_v2.lst"
    exter.PEP11.solve(solver=exter.CONFIG["solveur"], options=gp.Options(
        hold_fixed_variables=True, variable_listing_limit=100000, listing_file=str(liste)))
    section = (liste.read_text(encoding="latin-1").split("Column Listing", 1)[1]
               .split("Model Statistics", 1)[0])
    noms_var = {v.name.lower() for v in exter.m.getVariables()}
    colonnes = set()
    for ligne in section.splitlines():
        t = re.fullmatch(r"([A-Za-z_]\w*)(?:\(([^)]*)\))?\s*", ligne)
        if t and t.group(1).lower() in noms_var:
            colonnes.add(cle(t.group(1), t.group(2).split(",") if t.group(2) else []))

    def simuler(choc):
        exter.initialiser_variables()
        exter.fermetures()
        choc()
        st = exter.resoudre()
        return st, valeurs_symboles(exter.m.getVariables(), "level")

    def fixees():
        res = set()
        for var in exter.m.getVariables():
            rec = var.records
            if rec is not None and not rec.empty:
                fx = rec[rec["lower"] == rec["upper"]]
                res |= {cle(var.name, t) for t in fx.iloc[:, :var.dimension].to_numpy().tolist()}
        return res

    # C12 - homogénéité : numéraire x 2 (avec G et CAB, nominaux exogènes)
    def choc_homogene():
        exter.e.fx[...] = 2
        exter.G.fx[...] = exter.GO * 2
        exter.CAB.fx[...] = exter.CABO * 2

    st12, niv = simuler(choc_homogene)
    garder = colonnes | fixees()
    facteur = {**{n.lower(): 1.0 for n in VOLUMES | INCHANGES}, **{n.lower(): 2.0 for n in PRIX | NOMINAL}}
    inconnues = {v.name for v in exter.m.getVariables()} - (VOLUMES | PRIX | NOMINAL | INCHANGES)
    pires12 = pire_par_variable({c: x for c, x in niv.items() if c in garder},
                                {c: facteur[c[0]] * x for c, x in base.items() if c in garder})
    v12 = max(pires12, key=lambda n: pires12[n][0])
    verdict("C12", "C", "Homogénéité : e x 2 (G et CAB x 2) -> prix et valeurs x 2, volumes inchangés",
            pires12[v12][0], TOL, st12.name == "Solved" and pires12[v12][0] < TOL and not inconnues,
            f"statut {st12.name} ; {len(colonnes)} colonnes ; pire {v12}({pires12[v12][1]})"
            + (f" ; variables non classées : {inconnues}" if inconnues else ""))

    # C13 - choc butane : prix 40 -> 50 DH via ttic(BUT)
    ttic0 = float(exter.tticO.records.set_index("I").loc["but", "value"])
    ttic1 = (1 + ttic0) * PRIX_APRES / PRIX_AVANT - 1

    def choc_butane():
        exter.ttic.fx["but"] = ttic1

    st13, niv13 = simuler(choc_butane)
    lv = lambda niv, n, *ind: niv.get(cle(n, ind), 0.0)
    pc0 = {i: lv(base, "PC", i) for i in I_}
    pc1 = {i: lv(niv13, "PC", i) for i in I_}
    gam_d = {(r.I, r.H): r.value for r in gam.itertuples(index=False)}
    lignes_m = []
    for h in MEN:
        cth0, cth1 = lv(base, "CTH", h), lv(niv13, "CTH", h)
        engage0 = sum(pc0[i] * cmin.get((i, h), 0.0) for i in I_)
        engage1 = sum(pc1[i] * cmin.get((i, h), 0.0) for i in I_)
        # Variation équivalente LES : (CTH1 - sum PC1 CMIN) * prod (PC0/PC1)^gamma - (CTH0 - sum PC0 CMIN)
        ve = ((cth1 - engage1) * math.prod((pc0[i] / pc1[i]) ** gam_d.get((i, h), 0.0) for i in I_)
              - (cth0 - engage0))
        lignes_m.append({
            "Ménage": h.upper() + (" (exclu du bien-être)" if h == "isbl" else ""),
            "CTH base": cth0, "CTH choc": cth1,
            "CTH réel base": lv(base, "CTH_REAL", h), "CTH réel choc": lv(niv13, "CTH_REAL", h),
            "Var. CTH réel (%)": 100 * (lv(niv13, "CTH_REAL", h) / lv(base, "CTH_REAL", h) - 1),
            "YDH/PIXCON var. (%)": 100 * ((lv(niv13, "YDH", h) / lv(niv13, "PIXCON"))
                                          / (lv(base, "YDH", h) / lv(base, "PIXCON")) - 1),
            "C(BUT) base": lv(base, "C", "but", h), "C(BUT) choc": lv(niv13, "C", "but", h),
            "Var. C(BUT) (%)": 100 * (lv(niv13, "C", "but", h) / lv(base, "C", "but", h) - 1)
            if lv(base, "C", "but", h) else float("nan"),
            "Variation équivalente (MDH)": ve, "VE / CTH base (%)": 100 * ve / cth0})
    menages = pd.DataFrame(lignes_m)
    assiette0 = lv(base, "TIC", "but") / ttic0
    assiette1 = lv(niv13, "TIC", "but") / ttic1
    # Part subvention de ttic(BUT) : t_sub = ttic0 x compensation / |impôts nets|
    t_sub0 = ttic0 * cellule("Butane", "C14") / -cellule("Butane", "C43")
    t_tax = ttic0 - t_sub0
    synthese = pd.DataFrame([
        ("Prix de la bonbonne (DH)", PRIX_AVANT, PRIX_APRES, "hypothèse du test : HYP prix_12kg (v1) -> 50"),
        ("ttic(BUT)", ttic0, ttic1, "(1 + ttic0) x 50/40 - 1, hausse imputée à la subvention"),
        ("   dont taux de subvention t_sub", t_sub0, ttic1 - t_tax, "t_tax gardé (TVA, TIC, droits)"),
        ("   dont taux des impôts positifs t_tax", t_tax, t_tax, "Butane!C42 / assiette"),
        ("Subvention BUT (MDH)", t_sub0 * assiette0, (ttic1 - t_tax) * assiette1, "t_sub x assiette"),
        ("TIC(BUT) net (MDH)", lv(base, "TIC", "but"), lv(niv13, "TIC", "but"), ""),
        ("PC(BUT)", pc0["but"], pc1["but"], "prix acheteur"),
        ("Demande de BUT des ménages (volume)", sum(lv(base, "C", "but", h) for h in MEN),
         sum(lv(niv13, "C", "but", h) for h in MEN), ""),
        ("DI(BUT, AGR) (volume)", lv(base, "DI", "but", "agr"), lv(niv13, "DI", "but", "agr"), ""),
        ("Importations de BUT IM (volume)", lv(base, "IM", "but"), lv(niv13, "IM", "but"), ""),
        ("Épargne publique SG", lv(base, "SG"), lv(niv13, "SG"), ""),
        ("Revenu de l'État YG", lv(base, "YG"), lv(niv13, "YG"), ""),
        ("Investissement IT", lv(base, "IT"), lv(niv13, "IT"), ""),
        ("PIXCON", lv(base, "PIXCON"), lv(niv13, "PIXCON"), ""),
        ("PIB réel aux prix du marché", lv(base, "GDP_MP_REAL"), lv(niv13, "GDP_MP_REAL"), ""),
        ("LEON", lv(base, "LEON"), lv(niv13, "LEON"), ""),
    ], columns=["Indicateur", "Base", "Choc", "Commentaire"])
    synthese["Variation (%)"] = [100 * (c / b - 1) if b else float("nan")
                                 for b, c in zip(synthese["Base"], synthese["Choc"])]
    d_but = sum(lv(niv13, "C", "but", h) for h in MEN) < sum(lv(base, "C", "but", h) for h in MEN)
    d_im = lv(niv13, "IM", "but") < lv(base, "IM", "but")
    d_sg = lv(niv13, "SG") > lv(base, "SG")
    d_reel = {h: lv(niv13, "CTH_REAL", h) < lv(base, "CTH_REAL", h) for h in ("hr40", "hu40")}
    # LEON après un choc : PATH s'arrête à un résidu de l'ordre de 1e-5 MDH sur des
    # marchés de 1e5 MDH ; on juge donc LEON relativement au marché de Walras.
    leon_rel = abs(lv(niv13, "LEON")) / max(lv(base, "Q", exter.i_walras), 1.0)
    ok13 = (st13.name == "Solved" and leon_rel < TOL and d_but and d_im and d_sg
            and all(d_reel.values()))
    var_but = 100 * (sum(lv(niv13, "C", "but", h) for h in MEN) / sum(lv(base, "C", "but", h) for h in MEN) - 1)
    verdict("C13", "C", "Choc butane 40 -> 50 DH via ttic(BUT) : demande BUT -, épargne publique +, revenu réel HR40/HU40 -",
            var_but, "signes attendus", ok13,
            f"statut {st13.name} ; LEON {lv(niv13, 'LEON'):.1e} (relatif {leon_rel:.1e}) ; "
            f"ttic {ttic0:.4f} -> {ttic1:.4f} ; C(BUT) ménages {var_but:+.2f} % ; "
            f"IM(BUT) {100 * (lv(niv13, 'IM', 'but') / lv(base, 'IM', 'but') - 1):+.2f} % ; "
            f"SG {fmt(lv(base, 'SG'), 0)} -> {fmt(lv(niv13, 'SG'), 0)} ; CTH réel : "
            + ", ".join(f"{r['Ménage'].split()[0]} {r['Var. CTH réel (%)']:+.3f} %" for r in lignes_m)
            + f" ; résultats : {SORTIE_CHOC.name}")
    toutes = pd.DataFrame([(n, ".".join(ind), base.get((n, ind), 0.0), niv13.get((n, ind), 0.0))
                           for (n, ind) in sorted(set(base) | set(niv13))],
                          columns=["Variable", "Indices", "Base", "Choc"])
    toutes["Variation (%)"] = [100 * (c / b - 1) if b else float("nan")
                               for b, c in zip(toutes["Base"], toutes["Choc"])]
    try:
        with pd.ExcelWriter(SORTIE_CHOC, engine="openpyxl") as xl:
            synthese.to_excel(xl, sheet_name="Synthese", index=False)
            menages.to_excel(xl, sheet_name="Menages", index=False)
            toutes.to_excel(xl, sheet_name="Variables", index=False)
            pd.DataFrame({"Note": [
                "Test C13 de etape2_verifier_mcs.py : choc de vérification, pas un scénario de politique.",
                f"ttic(BUT) passe de {ttic0:.6f} à {ttic1:.6f} : le prix acheteur augmenterait de 25 % à coûts inchangés.",
                "Toute la hausse est imputée à la subvention ; TVA, TIC et droits gardent leur taux (t_tax).",
                "Fermetures de exter.py (6.2) : e, CAB, G, LS, KS, VSTK, CMIN et taux fixés.",
                "ISBL (S15) est exclu de l'analyse de bien-être (décision n° 5).",
                "Variation équivalente LES : (CTH1 - somme PC1.CMIN) x prod (PC0/PC1)^gamma - (CTH0 - somme PC0.CMIN)."]}
            ).to_excel(xl, sheet_name="Notes", index=False)
    except PermissionError:
        print(f"  {SORTIE_CHOC.name} est ouvert dans Excel : résultats non écrits")
    exter.initialiser_variables()
    exter.fermetures()

# ---------------------------------------------------------------------------
# C14 - non-régression : la v1 (MCS_PEP_2023.xlsx) se calibre toujours
# ---------------------------------------------------------------------------
REMPLACEMENTS_V1 = {
    "fichier_mcs": str(FICHIER_V1), "feuille_mcs": "SAM", "plage_mcs": "A4:AR47",
    "fichier_par": str(FICHIER_V1), "feuille_par": "PAR",
    "agents": {"men": "menage", "firm": "entreprise", "gvt": "gvt", "row": "row"},
}


def non_regression_v1():
    """Exécuté dans un processus séparé (python code/etape2_verifier_mcs.py --v1) : un
    seul modèle par processus. Sorties GAMS dans un dossier temporaire."""
    dossier = Path(tempfile.mkdtemp())
    module = charger_exter({**REMPLACEMENTS_V1, "gdx_donnees": str(dossier / "MCS_v1.gdx"),
                            "fichier_lst": None, "ecrire_gdx": False,
                            "fichier_resultats": str(dossier / "resultats_v1.xlsx")})
    init = valeurs_symboles(module.m.getVariables(), "level")
    st = module.resoudre()
    niv = valeurs_symboles(module.m.getVariables(), "level")
    pires = pire_par_variable(niv, init)
    v = max(pires, key=lambda n: pires[n][0])
    return {"statut": st.name, "leon": module.LEON.toValue(), "ecart": pires[v][0],
            "variable": f"{v}({pires[v][1]})", "n_eq": int(module.PEP11.num_equations),
            "n_var": int(module.PEP11.num_variables), "I": len(module.ens["I"]), "H": module.ens["H"]}


if __name__ == "__main__" and "--v1" in sys.argv:
    print("RESULTAT_V1 " + json.dumps(non_regression_v1()))
    sys.exit(0)

if __name__ == "__main__":
    titre("C14 - Non-régression v1")
    p = subprocess.run([sys.executable, str(Path(__file__).resolve()), "--v1"], cwd=ICI,
                       capture_output=True, encoding="utf-8", errors="replace",
                       env={**__import__("os").environ, "PYTHONIOENCODING": "utf-8"})
    trouve = re.search(r"RESULTAT_V1 (\{.*\})", p.stdout)
    config_apres = lire_config()
    retour_v2 = config_apres["fichier_mcs"] == "sorties/MCS_PEP_2023_v2.xlsx" and config_apres == CONFIG
    if trouve:
        r = json.loads(trouve.group(1))
        verdict("C14", "C", "Non-régression : la v1 se calibre avec CONFIG v1, puis retour au CONFIG v2",
                r["ecart"], TOL, r["statut"] == "Solved" and abs(r["leon"]) < TOL and r["ecart"] < TOL and retour_v2,
                f"v1 : statut {r['statut']}, {r['n_eq']} équations / {r['n_var']} variables, I = {r['I']}, "
                f"H = {r['H']}, LEON {r['leon']:.1e}, pire {r['variable']} ; CONFIG v1 appliqué en mémoire "
                f"(exter.py inchangé) ; exter.py pointe toujours sur la v2 : {'oui' if retour_v2 else 'NON'}")
    else:
        verdict("C14", "C", "Non-régression : la v1 se calibre avec CONFIG v1", 0.0, TOL, False,
                (p.stderr or p.stdout)[-600:])

    # -----------------------------------------------------------------------
    titre("Bilan")
    ordre = ["A1", "A2", "A3", "A4", "B5", "B6", "B7", "B8", "C9", "C10", "C11", "C12", "C13", "C14"]
    RESULTATS.sort(key=lambda t: ordre.index(t["N°"]))
    for t in RESULTATS:
        print(f"  {t['N°']:4s} {t['Résultat']:6s} {t['Test']}")

    # Feuille Controles du classeur v2 : tests, puis contrôles de construction
    chemin = RACINE / CONFIG["fichier_mcs"]
    wb = openpyxl.load_workbook(chemin)
    position = wb.sheetnames.index("Controles") if "Controles" in wb.sheetnames else len(wb.sheetnames)
    if "Controles" in wb.sheetnames:
        del wb["Controles"]
    ws = wb.create_sheet("Controles", position)
    ws["A1"] = "Contrôles de la MCS v2 et du modèle (étape 2, etape2_verifier_mcs.py)"
    ws["A1"].font = c2.TITRE
    ws["A2"] = f"Exécution du {time.strftime('%d/%m/%Y %H:%M')} ; tolérance par défaut {TOL}"
    entete = ["N°", "Groupe", "Test", "Valeur", "Tolérance", "Résultat", "Détail"]
    ws.append([])
    ws.append(entete)
    for c in ws[4]:
        c.font = c2.GRAS
        c.fill = c2.ENTETE
    for t in RESULTATS:
        ws.append([t[k] if not isinstance(t[k], float) or math.isfinite(t[k]) else str(t[k]) for k in entete])
        ws.cell(ws.max_row, 6).fill = PatternFill("solid", fgColor="C6EFCE" if t["Résultat"] == "OK" else "FFC7CE")
        for c in ws[ws.max_row]:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.append([])
    ws.append(["A2 - conservation par bloc", "", "Bloc", "Écart max", "Cellules", "", "Pire cellule"])
    for c in ws[ws.max_row]:
        c.font = c2.GRAS
    for intitule, e, n, ou in cons:
        ws.append(["", "", intitule, e, n, "", ou])
    ws.append([])
    ws.append(["A4 - chiffres repères", "", "Repère", "PEP", "Référence", "Écart", "Cellule de référence"])
    for c in ws[ws.max_row]:
        c.font = c2.GRAS
    for intitule, pep, ref, e, ou in reperes:
        ws.append(["", "", intitule, pep, ref, e, ou])
    ws.append([])
    ws.append(["Contrôles de construction", "", "Indicateur", "MDH"])
    for c in ws[ws.max_row]:
        c.font = c2.GRAS
    for k, x in ctrl.items():
        ws.append(["", "", k, x])
    ws.append([])
    ws.append(["Équilibre par compte", "", "Compte", "Total ligne", "Total colonne", "Écart"])
    for c in ws[ws.max_row]:
        c.font = c2.GRAS
    for k in c2.comptes_sam(V):
        ws.append(["", "", c2.nom(k), lig[k], col[k], lig[k] - col[k]])
    for colonne, largeur in zip("ABCDEFG", (6, 8, 60, 16, 16, 10, 110)):
        ws.column_dimensions[colonne].width = largeur
    try:
        wb.save(chemin)
        print(f"\nRésultats écrits dans {chemin.name}, feuille Controles ; choc : {SORTIE_CHOC.name}")
    except PermissionError:
        secours = chemin.with_name(chemin.stem + "_controles.xlsx")
        wb.save(secours)
        print(f"\n{chemin.name} est ouvert dans Excel : résultats écrits dans {secours.name}")
    sys.exit(0 if all(t["Résultat"] == "OK" for t in RESULTATS) else 1)
