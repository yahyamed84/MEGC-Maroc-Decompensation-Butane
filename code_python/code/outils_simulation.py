"""
outils_simulation.py - Outils communs aux étapes 4 (scénarios) et 5 (sensibilité)
================================================================================

Ce module ne lance aucun calcul à l'import. Il fournit :

  - les définitions des scénarios et des variantes ;
  - le chargement du modèle exter.py (central ou avec un CONFIG modifié) ;
  - la remise à l'état de base, la résolution et les contrôles (règles 3 à 5) ;
  - la recalibration du système de dépense LES (Frisch, élasticités-revenu) ;
  - les tests de base : réplication S0, modèle carré, homogénéité ;
  - la variation équivalente (EV) et le lancement d'un scénario.

Règles appliquées partout :
  - chaque scénario part de l'équilibre de base (repartir_de_la_base) ;
  - après toute modification de paramètres, tests_base() refait S0, le test du
    modèle carré et l'homogénéité avant de simuler ;
  - un échec de résolution ou d'un contrôle technique arrête le script, sans
    correction ; un contrôle de cohérence économique est seulement signalé.
"""

import math
import re
import sys
import tempfile
import types
from pathlib import Path

import gamspy as gp
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

import chemins
import donnees

# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------
TOL = 1e-6                 # résidu, réplication, homogénéité, égalités (MDH)
TOL_LEON_REL = 1e-8        # LEON relatif au marché du produit de Walras (agr)
NEG, POS = gp.SpecialValues.NEGINF, gp.SpecialValues.POSINF
GROUPES = ["hr40", "hr60", "hu40", "hu60"]     # analyse de bien-être
MENAGES = GROUPES + ["isbl"]                   # isbl : hors bien-être, part ASD = 0
PRIX_BASE = 40.0                               # DH la bonbonne de 12 kg (Butane!C8)
ELASTICITE_REF = -0.2                          # Verme et El-Massnaoui (2015), pour information

# Effectifs de ménages (RGPH 2024 x ENNVM 2014), voir donnees.effectifs_menages
EFFECTIFS = donnees.effectifs_menages(chemins.MICRO_ENNVM)
NB = EFFECTIFS["effectif_2024"].to_dict()

# Scénarios : prix cible de la bonbonne (None = suppression de la subvention)
# et bénéficiaires de l'ASD (None = pas de recyclage ; "perte" = au prorata des pertes de S3)
SCENARIOS = {
    "S1": {"libelle": "Prix 40 -> 50 DH, sans recyclage", "prix": 50.0, "asd": None},
    "S2": {"libelle": "Prix 40 -> 70 DH, sans recyclage", "prix": 70.0, "asd": None},
    "S3": {"libelle": "Suppression de la subvention, sans recyclage", "prix": None, "asd": None},
    "S4": {"libelle": "Suppression + ASD ciblée HR40, HU40 (budget neutre)", "prix": None,
           "asd": ["hr40", "hu40"]},
    "S5": {"libelle": "Suppression + transfert uniforme 4 groupes (budget neutre)", "prix": None,
           "asd": GROUPES},
    "S4_perte": {"libelle": "Suppression + ASD au prorata des pertes de S3 (budget neutre, C5)",
                 "prix": None, "asd": "perte"},
}
NOMS = list(SCENARIOS)

# Variante C1 : valeurs du paramètre de Frisch (BORNES DE TEST, pas des estimations)
FRISCH_C1 = {"F_bas": {h: -1.5 for h in GROUPES}, "F_haut": {h: -6.0 for h in GROUPES},
             "F_diff": {"hr40": -6.0, "hu40": -6.0, "hr60": -2.0, "hu60": -2.0}}

# Classement des variables pour le test d'homogénéité (repris de verification.py)
VOLUMES = {"C", "CG", "CI", "CMIN", "CTH_REAL", "DD", "DI", "DIT", "DS", "EX", "EXD", "G_REAL",
           "GDP_BP_REAL", "GDP_MP_REAL", "GFCF_REAL", "IM", "INV", "KD", "KDC", "KS", "LD", "LDC",
           "LS", "MRGN", "Q", "VA", "VSTK", "XS", "XST"}
PRIX = {"e", "P", "PC", "PCI", "PD", "PE", "PE_FOB", "PIXCON", "PIXGDP", "PIXGVT", "PIXINV", "PL",
        "PM", "PP", "PT", "PVA", "R", "RC", "RK", "RTI", "W", "WC", "WTI"}
INCHANGES = {"PWM", "PWX", "sh0", "sh1", "tr0", "tr1", "ttdf0", "ttdf1", "ttdh0", "ttdh1", "ttic",
             "ttik", "ttim", "ttip", "ttiw", "ttix", "LEON"}

x = None                   # module exter chargé (modèle central ou variante)
CONTROLES, RESOLUTIONS = [], []


# ---------------------------------------------------------------------------
# Chargement du modèle
# ---------------------------------------------------------------------------
def charger_exter(remplacements=None, nom_module="exter_variante"):
    """Exécute exter.py avec un CONFIG modifié EN MÉMOIRE (fichier inchangé) :
    le code est coupé juste après CONFIG, CONFIG est mis à jour, puis le reste
    du modèle est exécuté. Le bloc __main__ ne s'exécute pas."""
    chemin = chemins.CODE / "exter.py"
    source = chemin.read_text(encoding="utf-8")
    debut, fin = source.split("\nm = gp.Container()\n", 1)
    module = types.ModuleType(nom_module)
    module.__file__ = str(chemin)
    exec(compile(debut, str(chemin), "exec"), module.__dict__)
    module.CONFIG.update(remplacements or {})
    exec(compile("m = gp.Container()\n" + fin, str(chemin), "exec"), module.__dict__)
    return module


def charger_modele(remplacements=None):
    """Construit et calibre le modèle (exter.py), puis le rend disponible aux
    fonctions de ce module."""
    global x
    if remplacements is None:
        import exter
        x = exter
    else:
        x = charger_exter(remplacements)
    return x


# ---------------------------------------------------------------------------
# Lecture des niveaux et contrôles
# ---------------------------------------------------------------------------
def niveaux():
    """Niveaux de toutes les variables : {(nom, indices): niveau}."""
    res = {}
    for v in x.m.getVariables():
        rec = v.records
        if rec is None or rec.empty:
            continue
        for ligne in rec.itertuples(index=False, name=None):
            res[(v.name, tuple(str(e) for e in ligne[:v.dimension]))] = float(ligne[v.dimension])
    return res


def g(N, nom, *ind):
    """Niveau d'une variable dans un dictionnaire de niveaux (0 si absent)."""
    return N.get((nom, tuple(ind)), 0.0)


def residu_max():
    """Plus grand |niveau - second membre| des équations après résolution."""
    pire = (0.0, "-")
    for eq in x.m.getEquations():
        rec = eq.records
        if rec is None or rec.empty:
            continue
        r = (rec["level"] - rec["lower"]).abs()
        k = int(r.values.argmax())
        if r.iloc[k] > pire[0]:
            pire = (float(r.iloc[k]), f"{eq.name}({','.join(map(str, rec.iloc[k, :eq.dimension]))})")
    return pire


def ecart(a, b):
    """Écart relatif, absolu pour les valeurs inférieures à 1 (comme verification.py)."""
    return abs(a - b) / max(abs(b), 1.0)


def arreter(message):
    """Règle 5 : arrêt, diagnostic, aucune correction appliquée."""
    print("\n*** ARRÊT ***\n" + message + "\nAucun résultat n'est écrit. Correction à proposer.")
    sys.exit(1)


def controle(contexte, scenario, nom, valeur, attendu, ok, commentaire="", technique=True):
    """technique=True : un échec arrête le script. Sinon contrôle de cohérence :
    un échec est signalé « À EXPLIQUER », jamais corrigé."""
    resultat = "OK" if ok else ("ÉCHEC" if technique else "À EXPLIQUER")
    CONTROLES.append({"Contexte": contexte, "Scénario": scenario, "Contrôle": nom, "Valeur": valeur,
                      "Attendu": attendu, "Résultat": resultat, "Commentaire": commentaire})
    print(f"  [{resultat:11s}] {contexte:10s} {scenario:9s} {nom} : {valeur} (attendu {attendu}) {commentaire}")
    if technique and not ok:
        arreter(f"Contrôle « {nom} » en échec ({contexte}, {scenario}) : valeur {valeur}, "
                f"attendu {attendu}. {commentaire}")


def information(contexte, scenario, nom, valeur, commentaire):
    """Résultat contre-intuitif ou fait notable, expliqué (jamais corrigé)."""
    CONTROLES.append({"Contexte": contexte, "Scénario": scenario, "Contrôle": nom, "Valeur": valeur,
                      "Attendu": "explication", "Résultat": "INFO", "Commentaire": commentaire})
    print(f"  [INFO       ] {contexte:10s} {scenario:9s} {nom} : {valeur}\n                {commentaire}")


# ---------------------------------------------------------------------------
# État de base et résolution
# ---------------------------------------------------------------------------
def repartir_de_la_base():
    """Remet le modèle dans l'état de base (règle 3) : bornes de SG, ASDT, KD
    et KS libérées (les scénarios et la variante C3 les modifient), part(h) = 0,
    niveaux initiaux (section 6.1) et fermetures de base (section 6.2)."""
    for var in (x.SG, x.ASDT):
        var.lo[...] = NEG
        var.up[...] = POS
    x.KD.lo[x.k, x.j] = NEG
    x.KD.up[x.k, x.j] = POS
    x.KS.lo[x.k] = NEG
    x.KS.up[x.k] = POS
    x.part[x.h] = 0
    x.initialiser_variables()
    x.fermetures()


def resoudre(contexte, scenario, modele=None, listing=None):
    """Résout le modèle central (exter.resoudre) ou une variante de modèle et
    consigne ce qu'aurait donné le listing GAMS : statut, taille, itérations,
    résidu, LEON (feuilles Controles)."""
    if modele is None:
        statut = x.resoudre(listing)
        modele = x.PEP11
    else:
        modele.solve(solver=x.CONFIG["solveur"], options=gp.Options(hold_fixed_variables=True))
        statut = modele.status
    N = niveaux()
    residu = residu_max()
    q_walras = g(N, "Q", x.i_walras)
    R = {"statut": statut.name, "iterations": int(modele.num_iterations), "n_eq": int(modele.num_equations),
         "n_var": int(modele.num_variables), "residu": residu, "N": N, "leon": g(N, "LEON"),
         "leon_rel": abs(g(N, "LEON")) / q_walras}
    RESOLUTIONS.append({"Contexte": contexte, "Scénario": scenario, "Statut": R["statut"],
                        "Itérations": R["iterations"], "Équations": R["n_eq"], "Variables": R["n_var"],
                        "Résidu max": residu[0], "Équation": residu[1], "LEON": R["leon"],
                        "LEON relatif": R["leon_rel"]})
    return R


def controles_resolution(contexte, scenario, R):
    if R["statut"] != "Solved":
        arreter(f"{contexte} {scenario} : résolution en échec ({R['statut']}). Diagnostic à faire : "
                "variables à leur borne, choc, fermeture ; relancer avec un listing GAMS "
                "(CONFIG['fichier_lst']).")
    controle(contexte, scenario, "statut, carré, résidu, LEON relatif",
             f"{R['statut']} ; {R['n_eq']} x {R['n_var']} ; {R['residu'][0]:.1e} ; {R['leon_rel']:.1e}",
             f"Solved ; carré ; < {TOL} ; < {TOL_LEON_REL}",
             R["n_eq"] == R["n_var"] and R["residu"][0] < TOL and R["leon_rel"] < TOL_LEON_REL,
             f"{R['iterations']} itération(s) ; résidu max sur {R['residu'][1]}")


# ---------------------------------------------------------------------------
# Paramètres du système de dépense LES
# ---------------------------------------------------------------------------
def par_brut():
    """Élasticités-revenu et Frisch BRUTS lus dans PAR (bloc PARAG)."""
    rec = x.PARAG.records
    rec = rec.set_index(list(rec.columns[:2]))["value"]
    sigma = {(i, h): float(rec[(i, h)]) for i in x.ens["I"] for h in x.ens["H"] if (i, h) in rec.index}
    frisch = {h: float(rec[("frisch", h)]) for h in x.ens["H"]}
    return sigma, frisch


def recalibrer_les(sigma_brut, frisch_brut):
    """Refait, avec les mêmes écritures, les seules affectations de la section 4
    de exter.py qui dépendent des élasticités-revenu et du Frisch :
        sigma_Y   = sigma_Y x CTHO / somme(sigma_Y x PCO x CO)   (normalisation d'Engel)
        gamma_LES = PCO x CO x sigma_Y / CTHO                    (parts marginales)
        CMINO     = CO + gamma_LES x CTHO / (PCO x frisch)       (consommations minimales)
    Aucun autre paramètre calibré n'en dépend ; exter.py n'est pas modifié."""
    x.sigma_Y.setRecords([(i, h, v) for (i, h), v in sigma_brut.items()])
    x.sigma_Y[x.i, x.h] = (x.sigma_Y[x.i, x.h] * x.CTHO[x.h]
                           / gp.Sum(x.ij, x.sigma_Y[x.ij, x.h] * x.PCO[x.ij] * x.CO[x.ij, x.h]))
    x.gamma_LES[x.i, x.h] = x.PCO[x.i] * x.CO[x.i, x.h] * x.sigma_Y[x.i, x.h] / x.CTHO[x.h]
    x.frisch.setRecords([(h, v) for h, v in frisch_brut.items()])
    x.CMINO[x.i, x.h] = x.CO[x.i, x.h] + x.gamma_LES[x.i, x.h] * (x.CTHO[x.h] / (x.PCO[x.i] * x.frisch[x.h]))


def gamma_actuel():
    return {(r[0], r[1]): r[2] for r in x.gamma_LES.records.itertuples(index=False, name=None)}


def cmin_actuel():
    return {(r[0], r[1]): r[2] for r in x.CMINO.records.itertuples(index=False, name=None)}


# ---------------------------------------------------------------------------
# Tests de base (règle 4) : S0, modèle carré, homogénéité
# ---------------------------------------------------------------------------
def colonnes_du_modele():
    """Variables présentes dans une équation, lues dans le « Column Listing »
    d'un listing temporaire (même méthode que verification.py)."""
    liste = Path(tempfile.mkdtemp()) / "colonnes.lst"
    x.PEP11.solve(solver=x.CONFIG["solveur"], options=gp.Options(
        hold_fixed_variables=True, variable_listing_limit=100000, listing_file=str(liste)))
    section = liste.read_text(encoding="latin-1").split("Column Listing", 1)[1].split("Model Statistics", 1)[0]
    noms = {v.name.lower(): v.name for v in x.m.getVariables()}
    colonnes = set()
    for ligne in section.splitlines():
        t = re.fullmatch(r"([A-Za-z_]\w*)(?:\(([^)]*)\))?\s*", ligne)
        if t and t.group(1).lower() in noms:
            colonnes.add((noms[t.group(1).lower()],
                          tuple(e.strip("'\"").lower() for e in t.group(2).split(",")) if t.group(2) else ()))
    return colonnes


def tests_base(contexte):
    """S0 (réplication), modèle carré, homogénéité (e x 2, G et CAB x 2) et
    contrôles de la variation équivalente. Renvoie les niveaux de base."""
    print(f"\n--- {contexte} : tests de base (S0, carré, homogénéité) ---")
    repartir_de_la_base()
    init = niveaux()
    R0 = resoudre(contexte, "S0")
    controles_resolution(contexte, "S0", R0)
    N0 = R0["N"]
    pire = max(((ecart(N0[k], init.get(k, 0.0)), k) for k in N0), key=lambda t: t[0])
    controle(contexte, "S0", "réplication : variables = niveaux de base", f"{pire[0]:.1e}", f"< {TOL}",
             pire[0] < TOL, f"pire : {pire[1][0]}({'.'.join(pire[1][1])}) ; {len(N0)} valeurs")

    # Homogénéité : numéraire x 2, avec les nominaux exogènes G et CAB x 2
    colonnes = colonnes_du_modele()
    repartir_de_la_base()
    x.e.fx[...] = 2
    x.G.fx[...] = x.GO * 2
    x.CAB.fx[...] = x.CABO * 2
    RH = resoudre(contexte, "homogénéité")
    fixees = set()
    for v in x.m.getVariables():
        rec = v.records
        if rec is not None and not rec.empty:
            fx = rec[rec["lower"] == rec["upper"]]
            fixees |= {(v.name, tuple(str(e).lower() for e in t)) for t in fx.iloc[:, :v.dimension].to_numpy().tolist()}
    nominal = {v.name for v in x.m.getVariables()} - VOLUMES - PRIX - INCHANGES     # dont ASD et ASDT
    NH = {(n, tuple(e.lower() for e in i)): v for (n, i), v in RH["N"].items()}
    N0l = {(n, tuple(e.lower() for e in i)): v for (n, i), v in N0.items()}
    # LEON (excès d'offre du marché de Walras) est jugé comme dans la règle 4 :
    # relativement au marché agr (< 1e-8). Critère validé par l'utilisateur le
    # 08/11/2026 : en absolu, LEON atteint 1,7e-6 MDH (6,5e-12 en relatif).
    garder = (set(NH) & (colonnes | fixees)) - {("LEON", ())}
    pire_h = max(((ecart(NH[k], (2.0 if k[0] in PRIX | nominal else 1.0) * N0l[k]), k) for k in garder),
                 key=lambda t: t[0])
    leon_rel = abs(g(RH["N"], "LEON")) / g(RH["N"], "Q", x.i_walras)
    controle(contexte, "homogénéité", "e x 2 : prix et valeurs x 2, volumes inchangés ; LEON relatif",
             f"{pire_h[0]:.1e} ; LEON relatif {leon_rel:.1e} ; {RH['statut']} ; {RH['n_eq']} x {RH['n_var']}",
             f"< {TOL} ; < {TOL_LEON_REL}",
             RH["statut"] == "Solved" and pire_h[0] < TOL and leon_rel < TOL_LEON_REL and RH["n_eq"] == RH["n_var"],
             f"{len(garder)} valeurs hors LEON ; pire {pire_h[1][0]}({'.'.join(pire_h[1][1])})")

    # Variation équivalente : EV = 0 en S0 et dans le cas synthétique (prix et CTH x 2)
    gam, cmin = gamma_actuel(), cmin_actuel()
    ev0 = max(abs(variation_equivalente(N0, h, N0, gam, cmin)) for h in MENAGES)
    synth = dict(N0)
    for i in x.ens["I"]:
        synth[("PC", (i,))] = 2 * g(N0, "PC", i)
    for h in MENAGES:
        synth[("CTH", (h,))] = 2 * g(N0, "CTH", h)
    evs = max(abs(variation_equivalente(synth, h, N0, gam, cmin)) for h in MENAGES)
    controle(contexte, "S0", "EV = 0 en S0 et dans le cas synthétique (prix et CTH x 2)",
             f"{ev0:.1e} ; {evs:.1e}", f"< {TOL}", ev0 < TOL and evs < TOL)
    # EV sur la solution d'homogénéité, jugée relativement à CTHO, comme LEON
    # (critère validé par l'utilisateur le 08/11/2026)
    evh = max(abs(variation_equivalente(RH["N"], h, N0, gam, cmin)) / g(N0, "CTH", h) for h in MENAGES)
    controle(contexte, "homogénéité", "EV / CTHO = 0 sur la solution d'homogénéité", f"{evh:.1e}", f"< {TOL}",
             evh < TOL,
             "Critère relatif validé : avec e x 2, PC = 2.PC0 et CTH = 2.CTH0 ; comme somme_i gamma_LES(i,h) = 1, "
             "EV = (1/2)^1 x 2 (CTH0 - somme PC0.CMIN) - (CTH0 - somme PC0.CMIN) = 0 exactement ; tout écart "
             "est du bruit numérique proportionnel au budget du ménage, d'où EV / CTHO")
    return N0


# ---------------------------------------------------------------------------
# Variation équivalente, scénarios, indicateurs
# ---------------------------------------------------------------------------
def variation_equivalente(N, h, N0, gam, cmin):
    """Variation équivalente LES du ménage h (MDH, aux prix de base) :
    EV = prod_i (PCO/PC)^gamma(i,h) x (CTH - somme PC.CMIN) - (CTHO - somme PCO.CMIN)."""
    produits = x.ens["I"]
    pc0 = {i: g(N0, "PC", i) for i in produits}
    pc1 = {i: g(N, "PC", i) for i in produits}
    s1 = g(N, "CTH", h) - sum(pc1[i] * cmin.get((i, h), 0.0) for i in produits)
    s0 = g(N0, "CTH", h) - sum(pc0[i] * cmin.get((i, h), 0.0) for i in produits)
    return math.prod((pc0[i] / pc1[i]) ** gam.get((i, h), 0.0) for i in produits) * s1 - s0


def parts_selon_perte(ev_s3):
    """Variante C5 : part(h) = perte de h en S3 / perte totale des 4 groupes."""
    perte = {h: -ev_s3[h] for h in GROUPES}
    if any(p <= 0 for p in perte.values()):
        arreter(f"S4_perte : un groupe ne perd pas en S3 ({perte}) ; parts au prorata des pertes impossibles.")
    total = sum(perte.values())
    return {h: (perte[h] / total if h in GROUPES else 0.0) for h in MENAGES}


def parts_du_scenario(nom, ev_s3=None):
    asd = SCENARIOS[nom]["asd"]
    if asd is None:
        return None
    return parts_selon_perte(ev_s3) if asd == "perte" else x.parts_asd(asd)


def simuler(contexte, nom, parts=None, modele=None, sgo=None, listing=None):
    """Un scénario à partir de la base : choc sur ttic('but') (exter.choc_butane),
    puis, si parts est donné, recyclage à budget neutre (exter.recyclage_asd).
    modele = variante C2 : SG redevient libre et l'équation SG = SGO x PIXINV
    s'ajoute."""
    repartir_de_la_base()
    x.choc_butane(SCENARIOS[nom]["prix"])
    if parts:
        x.recyclage_asd(parts)
        if modele is not None:
            x.SG.lo[...] = NEG
            x.SG.up[...] = POS
    R = resoudre(contexte, nom, modele, listing)
    controles_resolution(contexte, nom, R)
    N = R["N"]
    asd = {h: g(N, "ASD", h) for h in MENAGES}
    if parts:
        if modele is None:
            controle(contexte, nom, "SG = SGO", f"{abs(g(N, 'SG') - sgo):.1e}", f"< {TOL}", abs(g(N, "SG") - sgo) < TOL)
        else:
            e_sg = abs(g(N, "SG") - sgo * g(N, "PIXINV"))
            controle(contexte, nom, "SG = SGO x PIXINV", f"{e_sg:.1e}", f"< {TOL}", e_sg < TOL)
        e_asd = abs(sum(asd.values()) - g(N, "ASDT"))
        controle(contexte, nom, "somme ASD(h) = ASDT ; somme part = 1",
                 f"{e_asd:.1e} ; {sum(parts.values()):.12f}", f"< {TOL} ; 1",
                 e_asd < TOL and abs(sum(parts.values()) - 1) < 1e-12)
        nuls = [h for h in MENAGES if parts.get(h, 0) == 0]
        controle(contexte, nom, "ASD nulle hors bénéficiaires (dont isbl)",
                 f"{max(abs(asd[h]) for h in nuls):.1e} ({', '.join(nuls)})", "0",
                 max(abs(asd[h]) for h in nuls) < TOL)
    else:
        controle(contexte, nom, "ASDT = 0 et ASD(isbl) = 0", f"{abs(g(N, 'ASDT')):.1e} ; {abs(asd['isbl']):.1e}",
                 "0", abs(g(N, "ASDT")) < TOL and abs(asd["isbl"]) < TOL)
    R["parts"] = parts or {h: 0.0 for h in MENAGES}
    return R


def butane_fiscal(N, t_taux):
    """Subvention payée et autres taxes sur le butane : s' = t - ttic,
    assiette = TIC('but') / ttic('but')."""
    ttic = g(N, "ttic", "but")
    assiette = g(N, "TIC", "but") / ttic
    return (t_taux - ttic) * assiette, t_taux * assiette


def indicateurs_sens(R, N0, gam, cmin):
    """Indicateurs rapportés pour chaque variante de sensibilité (partie C)."""
    N = R["N"]
    d = {}
    for h in GROUPES:
        ev = variation_equivalente(N, h, N0, gam, cmin)
        d[f"EV {h.upper()} (% de CTHO)"] = 100 * ev / g(N0, "CTH", h)
        d[f"EV {h.upper()} (DH/ménage/an)"] = ev * 1e6 / NB[h]
    d["ASDT (MDH)"] = g(N, "ASDT")
    for nom, var in (("PIB réel aux prix de base (var. %)", "GDP_BP_REAL"), ("IPC (var. %)", "PIXCON"),
                     ("FBCF réelle (var. %)", "GFCF_REAL")):
        d[nom] = 100 * (g(N, var) / g(N0, var) - 1)
    return d


# ---------------------------------------------------------------------------
# Mise en forme des classeurs Excel
# ---------------------------------------------------------------------------
GRAS, ENTETE = Font(bold=True), PatternFill("solid", fgColor="DCE6F1")
COULEURS_RESULTAT = {"OK": "C6EFCE", "ÉCHEC": "FFC7CE", "À EXPLIQUER": "FFEB9C", "INFO": "DDEBF7"}


def mettre_en_forme(ws, largeurs, formats=None, ligne_entete=1):
    """En-tête en gras, volets figés, largeurs et formats numériques."""
    for c in ws[ligne_entete]:
        c.font, c.fill = GRAS, ENTETE
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = ws.cell(ligne_entete + 1, 1)
    for col, w in largeurs.items():
        ws.column_dimensions[col].width = w
    for ligne in ws.iter_rows(min_row=ligne_entete + 1):
        for c in ligne:
            if isinstance(c.value, float):
                entete = str(ws.cell(ligne_entete, c.column).value)
                c.number_format = (formats or {}).get(entete) or ("0.000" if "%" in entete else "#,##0.000")


def ecrire_controles(xl, nom_feuille, controles, resolutions):
    """Feuille Controles : liste des contrôles, puis tableau des résolutions
    (informations utiles des listings GAMS)."""
    controles.to_excel(xl, sheet_name=nom_feuille, index=False)
    debut = len(controles) + 3
    resolutions.to_excel(xl, sheet_name=nom_feuille, index=False, startrow=debut)
    ws = xl.book[nom_feuille]
    mettre_en_forme(ws, {"A": 16, "B": 12, "C": 58, "D": 46, "E": 26, "F": 13, "G": 80})
    for row in ws.iter_rows(min_row=2):
        if row[5].value in COULEURS_RESULTAT:
            row[5].fill = PatternFill("solid", fgColor=COULEURS_RESULTAT[row[5].value])
    ws.cell(debut, 1, "Résolutions (informations des listings GAMS)").font = GRAS
    for c in ws[debut + 1]:
        c.font, c.fill = GRAS, ENTETE
