"""
donnees.py - Lecture des données Excel du modèle PEP-1-1 (EXTER)
=================================================================

Remplace les deux appels GDXXRW de MEG_Exter.gms :

    $CALL GDXXRW.EXE SAM-V2_0.xls par=SAM rng=SAM!A4:AJ39 Rdim=2 Cdim=2
    $CALL GDXXRW.EXE VAL_PAR.xlsx squeeze='no' par=PARJ ... par=PARAG ...

- La MCS (format PEP « 4D ») est lue dans une plage : 2 colonnes d'en-tête en
  ligne (catégorie, compte) et 2 lignes d'en-tête en colonne. Les lignes et
  colonnes TOT sont ignorées ; les cases vides ou nulles ne sont pas gardées
  (comportement par défaut de GDXXRW, squeeze=yes).
- Les blocs de VAL_PAR (PARJ, PARI, PARJI, PARAG) sont repérés grâce à leur
  titre « Parameters indexed in ... », et non grâce à des plages fixes.
  Les zéros y sont écrits en EPS, comme GDXXRW avec squeeze='no' : sinon les
  étiquettes sh0O, tr0O, ttdh0O, ttdf0O n'existent pas pour GAMS (erreur 116).
- Les ensembles J, I, L, K, AG (et H, F, AGNG, AGD, I1) sont déduits des
  en-têtes de la MCS.

Utilisation autonome (écrit le GDX des données importées) :
    python donnees.py [fichier_sortie.gdx]
"""

import re
import sys
from pathlib import Path

import gamspy as gp
import pandas as pd
from openpyxl.utils.cell import range_boundaries

# Comptes de la catégorie AG qui ne sont pas des agents : impôts directs (TD),
# droits de douane (TM) et taxes indirectes (TI). Les comptes AG portant le nom
# d'un facteur (usk, sk, cap, land) sont les taxes sur ce facteur. Ces noms sont
# imposés par les équations du modèle (SAM('AG','TD',...), etc.).
COMPTES_TAXES = ("td", "tm", "ti")
COMPTES_TOTAUX = ("tot", "total")

# Titre de bloc dans VAL_PAR -> nom du paramètre GAMS
BLOCS_VAL_PAR = {"j": "PARJ", "i": "PARI", "j,i": "PARJI", "ag": "PARAG"}

# Catégories d'agents acceptées dans CONFIG["agents"]
CATEGORIES_AGENTS = ("menage", "entreprise", "gvt", "row")


def _moteur(fichier):
    """Moteur pandas selon l'extension : .xls -> xlrd, .xlsx -> openpyxl."""
    return "xlrd" if Path(fichier).suffix.lower() == ".xls" else "openpyxl"


def _texte(etiquette):
    """Étiquette Excel -> chaîne propre ('68.0' devient '68')."""
    if isinstance(etiquette, float) and etiquette.is_integer():
        etiquette = int(etiquette)
    return str(etiquette).strip()


def _vide(valeur):
    return pd.isna(valeur) or _texte(valeur) == ""


def lire_feuille(fichier, feuille):
    """Feuille Excel brute, sans en-tête (indices 0 = ligne 1 / colonne A)."""
    return pd.read_excel(fichier, sheet_name=feuille, header=None,
                         engine=_moteur(fichier))


# ---------------------------------------------------------------------------
# 1. Matrice de comptabilité sociale
# ---------------------------------------------------------------------------
def lire_mcs(fichier, feuille="SAM", plage="A4:AJ39"):
    """Lit la MCS au format 4D.

    Retourne (records, comptes) :
    - records : DataFrame [cat_ligne, compte_ligne, cat_col, compte_col, value],
      prêt pour un paramètre GAMSPy de domaine ["*"]*4 ;
    - comptes : dict catégorie -> liste ordonnée des comptes lus dans les
      en-têtes (lignes puis colonnes), sans les totaux.
    Les catégories sont mises en majuscules (L, K, AG, J, I, X, OTH) et les
    comptes en minuscules (agr, hrp, gvt, td...). GAMS ne distingue pas les
    majuscules dans les étiquettes : 'GVT' et 'gvt' désignent le même élément.
    """
    col_min, lig_min, col_max, lig_max = range_boundaries(plage)
    brut = lire_feuille(fichier, feuille)
    bloc = brut.iloc[lig_min - 1:lig_max, col_min - 1:col_max]

    # En-têtes : catégorie (complétée vers le bas / la droite si cellule
    # fusionnée) et compte
    cat_col = bloc.iloc[0, 2:].ffill()
    cpt_col = bloc.iloc[1, 2:]
    cat_lig = bloc.iloc[2:, 0].ffill()
    cpt_lig = bloc.iloc[2:, 1]
    valeurs = bloc.iloc[2:, 2:].apply(pd.to_numeric, errors="coerce")

    def entetes(categories, comptes):
        res = []
        for cat, cpt in zip(categories, comptes):
            if _vide(cat) or _vide(cpt):
                res.append(None)
                continue
            cat, cpt = _texte(cat).upper(), _texte(cpt).lower()
            total = cat.lower() in COMPTES_TOTAUX or cpt in COMPTES_TOTAUX
            res.append(None if total else (cat, cpt))
        return res

    lignes = entetes(cat_lig, cpt_lig)
    colonnes = entetes(cat_col, cpt_col)

    enregistrements = []
    for r, ligne in enumerate(lignes):
        if ligne is None:
            continue
        for c, colonne in enumerate(colonnes):
            if colonne is None:
                continue
            x = valeurs.iat[r, c]
            if pd.notna(x) and x != 0:
                enregistrements.append((*ligne, *colonne, float(x)))

    records = pd.DataFrame(enregistrements, columns=[
        "cat_ligne", "compte_ligne", "cat_col", "compte_col", "value"])
    doublons = records.duplicated(records.columns[:4].tolist())
    if doublons.any():
        raise ValueError("MCS : cellules en double\n"
                         + records[doublons].to_string())

    comptes = {}
    for entete in lignes + colonnes:
        if entete is not None and entete[1] not in comptes.setdefault(entete[0], []):
            comptes[entete[0]].append(entete[1])
    return records, comptes


def deduire_ensembles(comptes, agents, produit_walras):
    """Ensembles du modèle déduits des en-têtes de la MCS.

    agents : dict agent -> 'menage' | 'entreprise' | 'gvt' | 'row'
    Retourne un dict de listes : J, I, I1, L, K, AG, AGNG, AGD, H, F,
    plus les noms 'gvt' et 'row' des agents correspondants.
    """
    agents = {a.lower(): cat for a, cat in agents.items()}
    for cle in ("J", "I", "L", "K", "AG"):
        if cle not in comptes:
            raise ValueError(f"MCS : aucune catégorie '{cle}' dans les en-têtes")

    J, I, L, K = comptes["J"], comptes["I"], comptes["L"], comptes["K"]
    non_agents = set(COMPTES_TAXES) | set(L) | set(K)
    AG = [a for a in comptes["AG"] if a not in non_agents]

    inconnus = [a for a in AG if a not in agents]
    absents = [a for a in agents if a not in AG]
    mauvaises = {a: c for a, c in agents.items() if c not in CATEGORIES_AGENTS}
    if inconnus or absents or mauvaises:
        raise ValueError(
            "CONFIG['agents'] ne correspond pas à la MCS :\n"
            f"  agents de la MCS sans catégorie : {inconnus}\n"
            f"  agents de CONFIG absents de la MCS : {absents}\n"
            f"  catégories invalides : {mauvaises} (attendu {CATEGORIES_AGENTS})")

    gvt = [a for a in AG if agents[a] == "gvt"]
    row = [a for a in AG if agents[a] == "row"]
    if len(gvt) != 1 or len(row) != 1:
        raise ValueError("Il faut exactement un agent 'gvt' et un agent 'row'")
    walras = produit_walras.lower()
    if walras not in I:
        raise ValueError(f"Produit de Walras '{walras}' absent de I = {I}")

    return {
        "J": J, "I": I, "I1": [x for x in I if x != walras],
        "L": L, "K": K, "AG": AG,
        "AGNG": [a for a in AG if a != gvt[0]],
        "AGD": [a for a in AG if a != row[0]],
        "H": [a for a in AG if agents[a] == "menage"],
        "F": [a for a in AG if agents[a] == "entreprise"],
        "gvt": gvt[0], "row": row[0], "walras": walras,
    }


# ---------------------------------------------------------------------------
# 2. Paramètres libres (VAL_PAR)
# ---------------------------------------------------------------------------
def lire_val_par(fichier, feuille="PAR", elements=()):
    """Lit les blocs PARJ, PARI, PARJI et PARAG de la feuille de paramètres.

    Un bloc commence à la cellule de la colonne A contenant
    « Parameters indexed in <domaine> » ; la ligne non vide suivante porte les
    en-têtes de colonnes, puis viennent les lignes de données jusqu'à la
    première ligne vide. Cellule vide -> pas d'enregistrement ; cellule nulle
    -> EPS (squeeze='no').
    elements : comptes de la MCS ; une étiquette qui en fait partie est mise en
    minuscules (AGR -> agr), les noms de paramètres (sigma_KD, sh0O...) restent
    tels quels.
    """
    elements = {e.lower() for e in elements}

    def etiquette(x):
        s = _texte(x)
        return s.lower() if s.lower() in elements else s

    brut = lire_feuille(fichier, feuille)
    n = len(brut)
    titres = {}
    for r in range(n):
        x = brut.iat[r, 0]
        if isinstance(x, str):
            trouve = re.search(r"indexed\s+in\s+(.+)", x, flags=re.IGNORECASE)
            if trouve:
                domaine = re.sub(r"\s+", "", trouve.group(1)).lower()
                if domaine not in BLOCS_VAL_PAR:
                    raise ValueError(f"VAL_PAR : bloc inconnu « {x.strip()} »")
                titres[r] = BLOCS_VAL_PAR[domaine]

    blocs = {}
    for r_titre, nom in titres.items():
        r = r_titre + 1
        while r < n and brut.iloc[r].isna().all():
            r += 1
        entete = {c: etiquette(brut.iat[r, c])
                  for c in range(1, brut.shape[1]) if not _vide(brut.iat[r, c])}
        enregistrements = []
        r += 1
        while r < n and r not in titres and not brut.iloc[r].isna().all():
            ligne = etiquette(brut.iat[r, 0])
            for c, colonne in entete.items():
                x = brut.iat[r, c]
                if _vide(x):
                    continue
                x = float(x)
                enregistrements.append(
                    (ligne, colonne, gp.SpecialValues.EPS if x == 0 else x))
            r += 1
        blocs[nom] = pd.DataFrame(enregistrements, columns=["dim1", "dim2", "value"])

    manquants = set(BLOCS_VAL_PAR.values()) - set(blocs)
    if manquants:
        raise ValueError(f"VAL_PAR : blocs introuvables {sorted(manquants)}")
    return blocs


# ---------------------------------------------------------------------------
# 2 bis. Effectifs de ménages par groupe (répartition de l'ASD) - projet MEGC
# ---------------------------------------------------------------------------
# Ajout : utilisé par exter.simulation() (scénario S4 par défaut) et par
# simulations.py, pour que les parts de l'ASD viennent d'un seul calcul.
# Source officielle des totaux par milieu : HCP, note sur les résultats du
# RGPH 2024 (population légale et ménages), https://www.hcp.ma/file/242227.
RGPH_2024_MENAGES = {"Rural": 3101108, "Urbain": 6173930}
SOURCE_RGPH_2024 = ("HCP, note sur les résultats du RGPH 2024 (population légale et ménages), "
                    "https://www.hcp.ma/file/242227 : 9 275 038 ménages, dont 6 173 930 urbains "
                    "et 3 101 108 ruraux")
GROUPES_S14 = ("hr40", "hr60", "hu40", "hu60")


def effectifs_menages(fichier_micro):
    """Nombre de ménages par groupe (2024), DataFrame indexé par groupe.

    Le RGPH 2024 donne les ménages par milieu, pas par décile. Dans chaque
    milieu, ils sont répartis entre les 40 % les plus modestes (déciles 1 à 4
    de PERSONNES du milieu, définition des groupes S14) et les 60 % restants,
    selon la taille moyenne des ménages de chaque décile dans l'échantillon
    ENNVM 2014 (micro_aggregates.csv de la phase S14) :
        ménages(décile) = population pondérée x ménages / personnes de l'échantillon.
    C'est une estimation : ratio d'échantillon non pondéré, pas un comptage."""
    d = pd.read_csv(fichier_micro)
    d["menages_2014"] = d["pop_weighted_2014"] * d["households_sample_2014"] / d["persons_sample_2014"]
    d["groupe"] = [("hr" if m == "Rural" else "hu") + ("40" if dec <= 4 else "60")
                   for m, dec in zip(d["milieu"], d["decile"])]
    g = d.groupby("groupe").agg(milieu=("milieu", "first"),
                                population_2014=("pop_weighted_2014", "sum"),
                                menages_2014=("menages_2014", "sum")).reindex(list(GROUPES_S14))
    g["taille_moyenne"] = g["population_2014"] / g["menages_2014"]
    g["part_dans_milieu"] = g["menages_2014"] / g.groupby("milieu")["menages_2014"].transform("sum")
    g["menages_milieu_rgph2024"] = g["milieu"].map(RGPH_2024_MENAGES)
    g["effectif_2024"] = g["part_dans_milieu"] * g["menages_milieu_rgph2024"]
    return g


# ---------------------------------------------------------------------------
# 3. Écriture autonome d'un GDX des données importées
# ---------------------------------------------------------------------------
def ecrire_gdx(fichier_gdx, fichier_mcs="SAM-V2_0.xls", feuille_mcs="SAM",
               plage_mcs="A4:AJ39", fichier_par="VAL_PAR.xlsx",
               feuille_par="PAR"):
    """Écrit SAM, PARJ, PARI, PARJI et PARAG dans un GDX (EPS conservés)."""
    records, comptes = lire_mcs(fichier_mcs, feuille_mcs, plage_mcs)
    tous = [c for liste in comptes.values() for c in liste]
    par = lire_val_par(fichier_par, feuille_par, tous)

    m = gp.Container()
    gp.Parameter(m, "SAM", domain=["*"] * 4, records=records)
    for nom, df in par.items():
        gp.Parameter(m, nom, domain=["*", "*"], records=df)
    m.write(str(fichier_gdx), eps_to_zero=False)
    return fichier_gdx


if __name__ == "__main__":
    ici = Path(__file__).resolve().parent
    sortie = sys.argv[1] if len(sys.argv) > 1 else ici / "MCS.gdx"
    ecrire_gdx(sortie, ici / "SAM-V2_0.xls", fichier_par=ici / "VAL_PAR.xlsx")
    print(f"Données écrites dans {sortie}")
