"""
Étape 6 - Figures (sorties/figures/*.png)
=========================================

Les 7 figures sont tracées à partir des classeurs produits par les étapes 3 à 5,
sans relancer le modèle :

    1  EV en % de la consommation de base, par groupe, S1 à S5
    2  variation de la production par branche, S3, S4, S5
    3  prix de la bonbonne et demande de butane, S1 à S3
    4  gain budgétaire et ASD distribuée par groupe, S4 et S5
    5  EV en S4 et S5 avec l'étendue min-max des variantes C1 à C4
    6  taux de compensation par groupe, S4, S5, S4_perte
    7  élasticités-revenu estimées sur l'ENNVM (BUT, AGR, IAA, SER, TOUR_EXT)

Couleurs : palette catégorielle validée (daltonisme, contraste), une couleur
fixe par scénario dans toutes les figures ; légendes et étiquettes en français.

Exécution : python code/etape6_figures.py
"""

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt                     # noqa: E402
import matplotlib.ticker                            # noqa: E402
import pandas as pd                                 # noqa: E402
from matplotlib.lines import Line2D                 # noqa: E402
from matplotlib.patches import Patch                # noqa: E402

import chemins                                      # noqa: E402
import donnees                                      # noqa: E402
from outils_simulation import GROUPES, PRIX_BASE, SCENARIOS   # noqa: E402

COULEURS = {"S1": "#2a78d6", "S2": "#eb6834", "S3": "#1baf7a", "S4": "#eda100", "S5": "#e87ba4",
            "S4_perte": "#008300"}
COULEURS_GROUPES = {"HR40": "#2a78d6", "HR60": "#eb6834", "HU40": "#1baf7a", "HU60": "#eda100"}
G = [h.upper() for h in GROUPES]
BRANCHES = ["agr", "min", "iaa", "ind", "ppr", "ene", "btp", "ctr", "ser", "snm"]

plt.rcParams.update({"font.size": 10, "axes.edgecolor": "#c3c2b7", "axes.labelcolor": "#52514e",
                     "xtick.color": "#52514e", "ytick.color": "#52514e", "text.color": "#0b0b0b",
                     "axes.titleweight": "bold", "axes.titlesize": 12, "figure.facecolor": "#fcfcfb",
                     "axes.facecolor": "#fcfcfb", "axes.grid": True, "grid.color": "#e6e5e0",
                     "grid.linewidth": 0.6, "axes.axisbelow": True, "legend.frameon": False,
                     "axes.spines.top": False, "axes.spines.right": False})


# ---------------------------------------------------------------------------
# Outils de tracé
# ---------------------------------------------------------------------------
def fr(v, d=0):
    """Nombre au format français : 17 218 ; -2,4."""
    return f"{v:,.{d}f}".replace(",", " ").replace(".", ",")


def legende_scenarios(ax, scenarios, extra=(), **kw):
    """Légende construite à partir de la couleur fixe de chaque scénario."""
    ax.legend(handles=[Patch(facecolor=COULEURS[s], label=f"{s} : {SCENARIOS[s]['libelle']}") for s in scenarios]
              + list(extra), **kw)


def barres(ax, categories, series, couleurs, horizontal=False, etiquettes=False, d=0, yerr=None):
    """Barres groupées fines, espace de 2 px entre barres voisines."""
    n = len(series)
    w = 0.8 / n
    for k, (s, vals) in enumerate(series.items()):
        pos = [c + (k - (n - 1) / 2) * w for c in range(len(categories))]
        kw = dict(color=couleurs[s], edgecolor="#fcfcfb", linewidth=1.5)
        if yerr is not None:
            kw.update(yerr=yerr[s], ecolor="#52514e", capsize=3, error_kw={"linewidth": 1})
        b = ax.barh(pos, vals, height=w, **kw) if horizontal else ax.bar(pos, vals, width=w, **kw)
        if etiquettes:
            ax.bar_label(b, labels=[fr(v, d) for v in vals], fontsize=8, color="#52514e", padding=2)
    (ax.set_yticks if horizontal else ax.set_xticks)(range(len(categories)))
    (ax.set_yticklabels if horizontal else ax.set_xticklabels)(categories)
    (ax.axvline if horizontal else ax.axhline)(0, color="#52514e", linewidth=0.8)


def sauver(fig, nom):
    fig.tight_layout()
    fig.savefig(chemins.FIGURES / nom, dpi=160)
    plt.close(fig)


# ---------------------------------------------------------------------------
# Lecture des résultats
# ---------------------------------------------------------------------------
def lire_scenarios():
    """Toutes les feuilles de sorties/resultats_scenarios.xlsx (étape 4)."""
    return pd.read_excel(chemins.RESULTATS_SCENARIOS, sheet_name=None)


def lire_sensibilite():
    """Premier tableau de la feuille Synthese de sorties/sensibilite.xlsx (étape 5)."""
    return pd.read_excel(chemins.SENSIBILITE, sheet_name="Synthese", nrows=2 * 4 * 2)


def lire_elasticites():
    """Élasticités-revenu brutes du bloc PARAG de la feuille PAR (étape 3)."""
    elements = ["agr", "min", "iaa", "ind", "ppr", "but", "ene", "btp", "ctr", "ser", "snm", "tour_ext"] \
        + GROUPES + ["isbl", "firm"]
    parag = donnees.lire_val_par(chemins.MCS_V2, "PAR", elements)["PARAG"]
    return {(r.dim1, r.dim2): float(r.value) for r in parag.itertuples(index=False)}


def ligne(df, colonne, valeur):
    return df[df[colonne] == valeur].iloc[0]


def bien_etre(rs, mesure, groupe):
    be = rs["BienEtre"]
    return be[(be["Ménage"] == groupe) & (be["Mesure"] == mesure)].iloc[0]


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------
def figure_ev(rs):
    scen = ["S1", "S2", "S3", "S4", "S5"]
    fig, ax = plt.subplots(figsize=(10, 5.2))
    barres(ax, G, {s: [bien_etre(rs, "EV (% de CTHO)", h)[s] for h in G] for s in scen}, COULEURS)
    ax.set_title("Variation équivalente par groupe de ménages (% de la consommation de base)")
    ax.set_ylabel("% de la consommation de base")
    legende_scenarios(ax, scen, loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=2, fontsize=8.5)
    sauver(fig, "1_variation_equivalente_menages.png")


def figure_production(rs):
    trio = ["S3", "S4", "S5"]
    sect = rs["Sectoriel"]
    fig, ax = plt.subplots(figsize=(9, 6.2))
    barres(ax, [j.upper() for j in BRANCHES],
           {s: [ligne(sect, "Indice", f"XST({j})")[f"Var. {s} (%)"] for j in BRANCHES] for s in trio},
           COULEURS, horizontal=True)
    ax.invert_yaxis()
    ax.set_title("Variation de la production par branche (XST, %)")
    ax.set_xlabel("% par rapport à l'équilibre de base")
    legende_scenarios(ax, trio, loc="lower center", bbox_to_anchor=(0.5, -0.24), ncol=1, fontsize=8.5)
    sauver(fig, "2_production_par_branche.png")


def figure_butane(rs):
    """Deux panneaux (pas de double axe) : prix de la bonbonne, demande de butane."""
    trio = ["S1", "S2", "S3"]
    but = rs["Butane"]
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10, 4.6))
    prix = [ligne(but, "Indice", "40 x PC/PCO")[s] for s in trio]
    b = a1.bar(trio, prix, color=[COULEURS[s] for s in trio], edgecolor="#fcfcfb", linewidth=1.5, width=0.6)
    a1.bar_label(b, labels=[f"{fr(p, 1)} DH" for p in prix], fontsize=9, padding=2)
    a1.axhline(PRIX_BASE, color="#52514e", linewidth=1, linestyle="--", label="prix de base : 40 DH")
    a1.legend(loc="upper left", fontsize=8.5)
    a1.set_title("Prix simulé de la bonbonne de 12 kg (DH)")
    dq_m = [ligne(but, "Indice", "somme C(but,h)")[f"Var. {s} (%)"] for s in trio]
    dq_t = [ligne(but, "Indice", "Q(but)")[f"Var. {s} (%)"] for s in trio]
    w = 0.36
    b1 = a2.bar([k - w / 2 for k in range(3)], dq_m, width=w, color=[COULEURS[s] for s in trio],
                edgecolor="#fcfcfb", linewidth=1.5)
    b2 = a2.bar([k + w / 2 for k in range(3)], dq_t, width=w, color=[COULEURS[s] for s in trio],
                edgecolor="#fcfcfb", linewidth=1.5, hatch="///", alpha=0.75)
    a2.bar_label(b1, labels=[f"{fr(v, 1)} %" for v in dq_m], fontsize=8.5, padding=2)
    a2.bar_label(b2, labels=[f"{fr(v, 1)} %" for v in dq_t], fontsize=8.5, padding=2)
    a2.set_xticks(range(3))
    a2.set_xticklabels(trio)
    a2.axhline(0, color="#52514e", linewidth=0.8)
    a2.set_title("Demande de butane (variation en %)")
    a2.legend(handles=[Patch(facecolor="#9b9a94", label="ménages"),
                       Patch(facecolor="#9b9a94", hatch="///", label="totale (ménages + branches)")],
              loc="lower left", fontsize=8.5)
    fig.suptitle("Butane : prix et demande, scénarios sans recyclage", fontweight="bold")
    sauver(fig, "3_prix_et_demande_butane.png")


def figure_budget(rs):
    duo = ["S4", "S5"]
    glob, men = rs["Global"], rs["Menages"]
    subv = ligne(glob, "Indice", "s' x assiette")
    asdt = ligne(glob, "Indice", "ASDT")
    asd = men[men["Indicateur"] == "dont ASD(h)"].set_index("Bloc")
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(11, 4.8), gridspec_kw={"width_ratios": [1, 1.6]})
    barres(a1, ["Subvention\néconomisée", "ASD totale\n(ASDT)"],
           {s: [subv["Base"] - subv[s], asdt[s]] for s in duo}, COULEURS, etiquettes=True)
    a1.set_title("Gain budgétaire et ASD (MDH)")
    a1.set_ylabel("MDH")
    barres(a2, G, {s: [asd.loc[h, s] for h in G] for s in duo}, COULEURS, etiquettes=True)
    a2.set_title("ASD reçue par groupe (MDH)")
    for a in (a1, a2):
        legende_scenarios(a, duo, loc="upper left", fontsize=8)
        a.set_ylim(0, a.get_ylim()[1] * 1.18)
        a.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: fr(v)))
    sauver(fig, "4_gain_budgetaire_et_asd.png")


def figure_sensibilite(sens):
    duo = ["S4", "S5"]
    fig, ax = plt.subplots(figsize=(9.5, 5))
    vals, yerr = {}, {}
    for s in duo:
        sub = sens[(sens["Scénario"] == s) & (sens["Unité"] == "% de CTHO")].set_index("Groupe").reindex(G)
        vals[s] = sub["Central"].tolist()
        yerr[s] = [(sub["Central"] - sub["Minimum (C1-C4)"]).tolist(), (sub["Maximum (C1-C4)"] - sub["Central"]).tolist()]
    barres(ax, G, vals, COULEURS, yerr=yerr)
    ax.set_title("Variation équivalente en S4 et S5\nvaleur centrale et étendue min-max des variantes C1 à C4")
    ax.set_ylabel("% de la consommation de base")
    legende_scenarios(ax, duo, loc="upper right", fontsize=8.5)
    sauver(fig, "5_ev_S4_S5_sensibilite.png")


def figure_compensation(rs):
    trio = ["S4", "S5", "S4_perte"]
    fig, ax = plt.subplots(figsize=(10, 5))
    barres(ax, G, {s: [bien_etre(rs, "Taux de compensation (%)", h)[s] for h in G] for s in trio},
           COULEURS, etiquettes=True)
    ax.axhline(100, color="#52514e", linewidth=1, linestyle="--")
    ax.set_title("Taux de compensation de la perte de S3 par groupe (%)")
    ax.set_ylabel("% de la perte de S3 compensée")
    legende_scenarios(ax, trio, extra=[Line2D([], [], color="#52514e", linestyle="--",
                                               label="compensation exacte (100 %)")],
                      loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=1, fontsize=8.5)
    sauver(fig, "6_taux_de_compensation.png")


def figure_elasticites(eta):
    produits = ["but", "agr", "iaa", "ser", "tour_ext"]
    fig, ax = plt.subplots(figsize=(10, 5))
    barres(ax, [p.upper() for p in produits], {hg: [eta[(p, hg.lower())] for p in produits] for hg in G},
           COULEURS_GROUPES, etiquettes=True, d=2)
    ax.axhline(1, color="#52514e", linewidth=1, linestyle="--")
    ax.set_title("Élasticités-revenu estimées sur l'ENNVM 2022-2023, par groupe de ménages")
    ax.set_ylabel("élasticité-revenu (avant normalisation d'Engel)")
    ax.legend(handles=[Patch(facecolor=c, label=hg) for hg, c in COULEURS_GROUPES.items()]
              + [Line2D([], [], color="#52514e", linestyle="--", label="élasticité unitaire (eta = 1)")],
              loc="upper left", fontsize=8.5)
    sauver(fig, "7_elasticites_estimees.png")


def figures_scenarios():
    """Figures 1, 2, 3, 4 et 6 (résultats de l'étape 4)."""
    rs = lire_scenarios()
    figure_ev(rs)
    figure_production(rs)
    figure_butane(rs)
    figure_budget(rs)
    figure_compensation(rs)


def main():
    chemins.creer_dossiers()
    figures_scenarios()
    figure_sensibilite(lire_sensibilite())
    figure_elasticites(lire_elasticites())
    print(f"7 figures écrites dans {chemins.FIGURES.relative_to(chemins.RACINE)}")


if __name__ == "__main__":
    main()
