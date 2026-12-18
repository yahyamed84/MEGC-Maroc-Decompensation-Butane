"""
exter.py - Modèle PEP standard 1-1, version 2.1 (EXTER), en GAMSPy
====================================================================

Traduction fidèle de MEG_Exter.gms (Decaluwé, Lemelin, Robichaud, Maisonnave).
Les sections, l'ordre des affectations et les noms des symboles sont ceux du
fichier GAMS, pour permettre une comparaison ligne à ligne :

    1 Ensembles  2 Paramètres  3 Données  4 Calibration  5 Modèle  6 Résolution

Les libellés des symboles (description=...) reprennent le texte anglais du
.gms ; les commentaires sont en français.

Projet MEGC : la MCS est celle du Maroc 2023 (sorties/MCS_PEP_2023_v2.xlsx) et
l'aide sociale directe (ASD) est ajoutée au modèle (section 5, « AJOUT ASD »).

Exécution :  python code/exter.py   (calibration, puis scénario central S4)
Sortie    :  sorties/resultats.xlsx (base, simulation, variation % ; Controles).
 
"""

from pathlib import Path

import gamspy as gp
import numpy as np
import pandas as pd

import donnees

# x**y en GAMS équivaut à rPower(x,y). Par défaut GAMSPy écrit x**0.5 en sqrt(x)
# et x**n en power(x,n) ; avec cette option, tout ** devient rPower comme en GAMS.
gp.set_options({"STRICT_POWER_OPERATOR": 1})

ICI = Path(__file__).resolve().parent
# Racine du projet : les chemins de CONFIG lui sont relatifs (dossiers donnees/ et sorties/)
RACINE = ICI.parent

# ---------------------------------------------------------------------------
# Configuration : seuls ces réglages changent d'une MCS à l'autre
# ---------------------------------------------------------------------------
CONFIG = {
    # Fichiers de données (format GDXXRW : feuille et plage de la MCS)
    # MCS Maroc 2023, version 2 (construire_mcs_v2.py) : 10 branches, 12 produits
    # (dont BUT et TOUR_EXT), 4 groupes de ménages et ISBL. PAR est dans le même
    # classeur.
    # Valeurs précédentes, gardées pour mémoire :
    #   exemple de la prof (fichiers absents du dossier au 08/11/2026) :
    #     "fichier_mcs": "SAM-V2_0.xls", "feuille_mcs": "SAM", "plage_mcs": "A4:AJ39",
    #     "fichier_par": "VAL_PAR.xlsx", "feuille_par": "PAR",
    #     "gdx_donnees": "MCS.gdx", "fichier_lst": "exter.lst",
    #     "fichier_resultats": "resultats.xlsx",
    #     agents : hrp, hup, hrr, hur (menage), firm (entreprise), gvt, row
    #   MCS Maroc 2023 v1 (un ménage) : "fichier_mcs": "donnees/MCS_PEP_2023.xlsx",
    #     "plage_mcs": "A4:AR47", "fichier_par": "donnees/MCS_PEP_2023.xlsx",
    # Tous les chemins sont relatifs à la racine du projet (dossier parent de code/).
    #     agents : men (menage), firm (entreprise), gvt, row
    "fichier_mcs": "sorties/MCS_PEP_2023_v2.xlsx",
    "feuille_mcs": "SAM",
    "plage_mcs": "A4:AW52",
    "fichier_par": "sorties/MCS_PEP_2023_v2.xlsx",
    "feuille_par": "PAR",
    # Fichiers de sortie. MODIFIÉ (partie E) : les livrables sont en Python et
    # Excel ; le GDX des données et le listing GAMS ne sont plus produits par
    # défaut (débogage seulement : "ecrire_gdx": True, "fichier_lst": "sorties/exter.lst").
    # Statut, taille, résidu et LEON sont écrits dans resultats.xlsx (Controles).
    "ecrire_gdx": False,
    "gdx_donnees": "sorties/MCS_v2.gdx",
    "fichier_lst": None,
    "fichier_resultats": "sorties/resultats.xlsx",
    # Effectifs de ménages pour répartir l'ASD (scénario S4 par défaut) :
    # population par décile de l'ENNVM 2014 (phase S14), chemin relatif au code
    "fichier_effectifs": "donnees/Reproduction_MCS_finale/phase_S14/data/micro_aggregates.csv",
    # Catégorie de chaque agent de la MCS : 'menage', 'entreprise', 'gvt', 'row'
    # ISBL (S15) est un agent de type 'menage' : exclu de l'ASD et de l'analyse
    # de bien-être (voir la feuille Hypotheses du classeur v2).
    "agents": {
        "hr40": "menage",
        "hr60": "menage",
        "hu40": "menage",
        "hu60": "menage",
        "isbl": "menage",
        "firm": "entreprise",
        "gvt": "gvt",
        "row": "row",
    },
    # Produit dont l'équilibre est retiré (loi de Walras) : I1 = I \ {agr}
    "produit_walras": "agr",
    # 1 si le capital est mobile entre branches
    "kmob": 1,
    # Élasticité-prix des transferts et paramètres indexés (1 pour l'homogénéité)
    "eta": 1,
    # Solveur CNS : "PATH" (défaut de GAMSPy) ou "CONOPT"
    "solveur": "PATH",
}

m = gp.Container()

# Lecture de la MCS : ses en-têtes donnent les ensembles du modèle
mcs, comptes = donnees.lire_mcs(RACINE / CONFIG["fichier_mcs"],
                                CONFIG["feuille_mcs"], CONFIG["plage_mcs"])
ens = donnees.deduire_ensembles(comptes, CONFIG["agents"],
                                CONFIG["produit_walras"])
# Noms des comptes écrits en dur dans le .gms ('gvt', 'row', 'agr')
gvt, row, i_walras = ens["gvt"], ens["row"], ens["walras"]

# ===========================================================================
# * 1 Set definition
# ===========================================================================
# ** 1.1 Sectors and commodities
j = gp.Set(m, "J", records=ens["J"], description="All industries")
i = gp.Set(m, "I", records=ens["I"], description="All commodities")
i1 = gp.Set(m, "I1", domain=i, records=ens["I1"],
            description=f"All commodities except {i_walras}")
# ** 1.2 Production factors
l = gp.Set(m, "L", records=ens["L"], description="Labor categories")
k = gp.Set(m, "K", records=ens["K"], description="Capital categories")
# ** 1.3 Agents
ag = gp.Set(m, "AG", records=ens["AG"], description="All agents")
agng = gp.Set(m, "AGNG", domain=ag, records=ens["AGNG"],
              description="Non governmental agents")
agd = gp.Set(m, "AGD", domain=ag, records=ens["AGD"],
             description="Domestic agents")
h = gp.Set(m, "H", domain=ag, records=ens["H"], description="Households")
f = gp.Set(m, "F", domain=ag, records=ens["F"], description="Firms")

jj = gp.Alias(m, "jj", j)
ij = gp.Alias(m, "ij", i)
agj = gp.Alias(m, "agj", ag)
hj = gp.Alias(m, "hj", h)
lj = gp.Alias(m, "lj", l)
kj = gp.Alias(m, "kj", k)

# ===========================================================================
# * 2 Parameters and benchmark variables definition
# ===========================================================================
# ** 2.1 Parameters
aij = gp.Parameter(m, "aij", domain=[i, j], description="Input output coefficient")
B_KD = gp.Parameter(m, "B_KD", domain=j, description="Scale parameter (CES - composite capital)")
B_LD = gp.Parameter(m, "B_LD", domain=j, description="Scale parameter (CES - composite labor)")
B_M = gp.Parameter(m, "B_M", domain=i, description="Scale parameter (CES - composite commodity)")
B_VA = gp.Parameter(m, "B_VA", domain=j, description="Scale parameter (CES - value added)")
B_X = gp.Parameter(m, "B_X", domain=[j, i], description="Scale parameter (CET - exports and local sales)")
B_XT = gp.Parameter(m, "B_XT", domain=j, description="Scale parameter (CET - total output)")
beta_KD = gp.Parameter(m, "beta_KD", domain=[k, j], description="Share parameter (CES - composite capital)")
beta_LD = gp.Parameter(m, "beta_LD", domain=[l, j], description="Share parameter (CES - composite labor)")
beta_M = gp.Parameter(m, "beta_M", domain=i, description="Share parameter (CES - composite commodity)")
beta_VA = gp.Parameter(m, "beta_VA", domain=j, description="Share parameter (CES - value added)")
beta_X = gp.Parameter(m, "beta_X", domain=[j, i], description="Share parameter (CET - exports and local sales)")
beta_XT = gp.Parameter(m, "beta_XT", domain=[j, i], description="Share parameter (CET - total output)")
eta = gp.Parameter(m, "eta", description="Price elasticity of indexed transfers and parameters")
frisch = gp.Parameter(m, "frisch", domain=h, description="Frisch parameter (LES function)")
gamma_GVT = gp.Parameter(m, "gamma_GVT", domain=i, description="Share of commodity i in total current public expenditures on goods and services")
gamma_INV = gp.Parameter(m, "gamma_INV", domain=i, description="Share of commodity i in total investment expenditures")
gamma_LES = gp.Parameter(m, "gamma_LES", domain=[i, h], description="Marginal share of commodity i in household h consumption budget")
io = gp.Parameter(m, "io", domain=j, description="Coefficient (Leontief - intermediate consumption)")
kmob = gp.Parameter(m, "kmob", description="Flag parameter (1 if capital is mobile)")
lambda_RK = gp.Parameter(m, "lambda_RK", domain=[ag, k], description="Share of type k capital income received by agent ag")
lambda_TR = gp.Parameter(m, "lambda_TR", domain=[ag, agj], description="Share parameter (transfer functions)")
lambda_WL = gp.Parameter(m, "lambda_WL", domain=[h, l], description="Share of type l labor income received by type h households")
rho_KD = gp.Parameter(m, "rho_KD", domain=j, description="Elasticity parameter (CES - composite capital)")
rho_LD = gp.Parameter(m, "rho_LD", domain=j, description="Elasticity parameter (CES - composite labor)")
rho_M = gp.Parameter(m, "rho_M", domain=i, description="Elasticity parameter (CES - composite commodity)")
rho_VA = gp.Parameter(m, "rho_VA", domain=j, description="Elasticity parameter (CES - value added)")
rho_X = gp.Parameter(m, "rho_X", domain=[j, i], description="Elasticity parameter (CET - exports and local sales)")
rho_XT = gp.Parameter(m, "rho_XT", domain=j, description="Elasticity parameter (CET - total output)")
sigma_KD = gp.Parameter(m, "sigma_KD", domain=j, description="Elasticity (CES - composite capital)")
sigma_LD = gp.Parameter(m, "sigma_LD", domain=j, description="Elasticity (CES - composite labor)")
sigma_M = gp.Parameter(m, "sigma_M", domain=i, description="Elasticity (CES - composite commodity)")
sigma_VA = gp.Parameter(m, "sigma_VA", domain=j, description="Elasticity (CES - value added)")
sigma_X = gp.Parameter(m, "sigma_X", domain=[j, i], description="Elasticity (CET - exports and local sales)")
sigma_XT = gp.Parameter(m, "sigma_XT", domain=j, description="Elasticity (CET - total output)")
sigma_XD = gp.Parameter(m, "sigma_XD", domain=i, description="Price elasticity of the world demand for exports of product i")
sigma_Y = gp.Parameter(m, "sigma_Y", domain=[i, h], description="Income elasticity of consumption")
tmrg = gp.Parameter(m, "tmrg", domain=[i, ij], description="Rate of margin i applied to commodity ij")
tmrg_X = gp.Parameter(m, "tmrg_X", domain=[i, ij], description="Rate of margin i applied to exported commodity i")
v = gp.Parameter(m, "v", domain=j, description="Coefficient (Leontief - value added)")
# ** 2.2 Variables - Benchmark
# **  2.2.1 Volume variables
CO = gp.Parameter(m, "CO", domain=[i, h], description="Consumption of commodity i by type h households")
CGO = gp.Parameter(m, "CGO", domain=i, description="Public consumption of commodity i")
CIO = gp.Parameter(m, "CIO", domain=j, description="Total intermediate consumption of industry j")
CMINO = gp.Parameter(m, "CMINO", domain=[i, h], description="Minimum consumption of commodity i by type h households")
CTH_REALO = gp.Parameter(m, "CTH_REALO", domain=h, description="Real consumption budget of type h households")
DDO = gp.Parameter(m, "DDO", domain=i, description="Domestic demand for commodity i produced locally")
DIO = gp.Parameter(m, "DIO", domain=[i, j], description="Intermediate consumption of commodity i by industry j")
DITO = gp.Parameter(m, "DITO", domain=i, description="Total intermediate demand for commodity i")
DSO = gp.Parameter(m, "DSO", domain=[j, i], description="Supply of commodity i by sector j to the domestic market")
EXO = gp.Parameter(m, "EXO", domain=[j, i], description="Quantity of product i exported by sector j")
EXDO = gp.Parameter(m, "EXDO", domain=i, description="World demand for exports of product i")
G_REALO = gp.Parameter(m, "G_REALO", description="Real current government expenditures on goods and services")
GDP_BP_REALO = gp.Parameter(m, "GDP_BP_REALO", description="Real GDP at basic prices")
GDP_MP_REALO = gp.Parameter(m, "GDP_MP_REALO", description="Real GDP at market prices")
GFCF_REALO = gp.Parameter(m, "GFCF_REALO", description="Real gross fixed capital formation")
IMO = gp.Parameter(m, "IMO", domain=i, description="Quantity of product i imported")
INVO = gp.Parameter(m, "INVO", domain=i, description="Final demand of commodity i for investment purposes (GFCF)")
KDO = gp.Parameter(m, "KDO", domain=[k, j], description="Demand for type k capital by industry j")
KDCO = gp.Parameter(m, "KDCO", domain=j, description="Industry j demand for composite capital")
KSO = gp.Parameter(m, "KSO", domain=k, description="Supply of type k capital")
LDO = gp.Parameter(m, "LDO", domain=[l, j], description="Demand for type l labor by industry j")
LDCO = gp.Parameter(m, "LDCO", domain=j, description="Industry j demand for composite labor")
LSO = gp.Parameter(m, "LSO", domain=l, description="Supply of type l labor")
MRGNO = gp.Parameter(m, "MRGNO", domain=i, description="Demand for commodity i as a trade or transport margin")
QO = gp.Parameter(m, "QO", domain=i, description="Quantity demanded of composite commodity i")
VAO = gp.Parameter(m, "VAO", domain=j, description="Value added of industry j")
VSTKO = gp.Parameter(m, "VSTKO", domain=i, description="Inventory change of commodity i")
XSO = gp.Parameter(m, "XSO", domain=[j, i], description="Industry j production of commodity i")
XSTO = gp.Parameter(m, "XSTO", domain=j, description="Total aggregate output of industry j")
# **  2.2.2 Price variables
eO = gp.Parameter(m, "eO", description="Exchange rate (price of foreign currency in local currency)")
PO = gp.Parameter(m, "PO", domain=[j, i], description="Basic price of industry j's production of commodity i")
PCO = gp.Parameter(m, "PCO", domain=i, description="Purchaser price of composite comodity i (including all taxes and margins)")
PCIO = gp.Parameter(m, "PCIO", domain=j, description="Intermediate consumption price index of industry j")
PDO = gp.Parameter(m, "PDO", domain=i, description="Price of local product i sold on the domestic market (including all taxes and margins)")
PEO = gp.Parameter(m, "PEO", domain=i, description="Price received for exported commodity i (excluding export taxes)")
PE_FOBO = gp.Parameter(m, "PE_FOBO", domain=i, description="FOB price of exported commodity i (in local currency)")
PIXCONO = gp.Parameter(m, "PIXCONO", description="Consumer price index")
PIXGDPO = gp.Parameter(m, "PIXGDPO", description="GDP deflator")
PIXGVTO = gp.Parameter(m, "PIXGVTO", description="Public expenditures price index")
PIXINVO = gp.Parameter(m, "PIXINVO", description="Investment price index")
PLO = gp.Parameter(m, "PLO", domain=i, description="Price of local product i (excluding all taxes on products)")
PMO = gp.Parameter(m, "PMO", domain=i, description="Price of imported product i (including all taxes and tariffs)")
PPO = gp.Parameter(m, "PPO", domain=j, description="Industry j unit cost including taxes directly related to the use of capital and labor but excluding other taxes on production")
PTO = gp.Parameter(m, "PTO", domain=j, description="Basic price of industry j's output")
PVAO = gp.Parameter(m, "PVAO", domain=j, description="Price of industry j value added (including taxes on production directly related to the use of capital and labor)")
PWMO = gp.Parameter(m, "PWMO", domain=i, description="World price of imported product i (expressed in foreign currency)")
PWXO = gp.Parameter(m, "PWXO", domain=i, description="World price of exported product i (expressed in foreign currency)")
RO = gp.Parameter(m, "RO", domain=[k, j], description="Rental rate of type k capital in industry j")
RCO = gp.Parameter(m, "RCO", domain=j, description="Rental rate of industry j composite capital")
RKO = gp.Parameter(m, "RKO", domain=k, description="Rental rate of type k capital (if capital is mobile)")
RTIO = gp.Parameter(m, "RTIO", domain=[k, j], description="Rental rate paid by industry j for type k capital including capital taxes")
WO = gp.Parameter(m, "WO", domain=l, description="Wage rate of type l labor")
WCO = gp.Parameter(m, "WCO", domain=j, description="Wage rate of industry j composite labor")
WTIO = gp.Parameter(m, "WTIO", domain=[l, j], description="Wage rate paid by industry j for type l labor including payroll taxes")
# **  2.2.3 Nominal (value) variables
CABO = gp.Parameter(m, "CABO", description="Current account balance")
CTHO = gp.Parameter(m, "CTHO", domain=h, description="Consumption budget of type h households")
GO = gp.Parameter(m, "GO", description="Current government expenditures on goods and services")
GDP_BPO = gp.Parameter(m, "GDP_BPO", description="GDP at basic prices")
GDP_FDO = gp.Parameter(m, "GDP_FDO", description="GDP at purchasers' prices from the perspective of final demand")
GDP_IBO = gp.Parameter(m, "GDP_IBO", description="GDP at market prices (income-based)")
GDP_MPO = gp.Parameter(m, "GDP_MPO", description="GDP at market prices")
GFCFO = gp.Parameter(m, "GFCFO", description="Gross fixed capital formation")
ITO = gp.Parameter(m, "ITO", description="Total investment expenditures")
SFO = gp.Parameter(m, "SFO", domain=f, description="Savings of type f businesses")
SGO = gp.Parameter(m, "SGO", description="Government savings")
SHO = gp.Parameter(m, "SHO", domain=h, description="Savings of type h households")
SROWO = gp.Parameter(m, "SROWO", description="Rest-of-the-world savings")
TDFO = gp.Parameter(m, "TDFO", domain=f, description="Income taxes of type f businesses")
TDFTO = gp.Parameter(m, "TDFTO", description="Total government revenue from business income taxes")
TDHO = gp.Parameter(m, "TDHO", domain=h, description="Income taxes of type h households")
TDHTO = gp.Parameter(m, "TDHTO", description="Total government revenue from household income taxes")
TICO = gp.Parameter(m, "TICO", domain=i, description="Government revenue from indirect taxes on product i")
TICTO = gp.Parameter(m, "TICTO", description="Total government receipts of indirect taxes on commodities")
TIKO = gp.Parameter(m, "TIKO", domain=[k, j], description="Government revenue from taxes on type k capital used by industry j")
TIKTO = gp.Parameter(m, "TIKTO", description="Total government revenue from from taxes on capital")
TIMO = gp.Parameter(m, "TIMO", domain=i, description="Government revenue from import duties on product i")
TIMTO = gp.Parameter(m, "TIMTO", description="Total government revenue from import duties")
TIPO = gp.Parameter(m, "TIPO", domain=j, description="Government revenue from taxes on industry j production (excluding taxes directly related to the use of capital and labor)")
TIPTO = gp.Parameter(m, "TIPTO", description="Total government revenue from production taxes (excluding taxes directly related to the use of capital and labor)")
TIWO = gp.Parameter(m, "TIWO", domain=[l, j], description="Government revenue from payroll taxes on type l labor in industry j")
TIWTO = gp.Parameter(m, "TIWTO", description="Total government revenue from payroll taxes")
TIXO = gp.Parameter(m, "TIXO", domain=i, description="Government revenue from export taxes on product i")
TIXTO = gp.Parameter(m, "TIXTO", description="Total government revenue from export taxes")
TPRCTSO = gp.Parameter(m, "TPRCTSO", description="Total government revenue from taxes on products and imports")
TPRODNO = gp.Parameter(m, "TPRODNO", description="Total government revenue from other taxes on production")
TRO = gp.Parameter(m, "TRO", domain=[ag, agj], description="Transfers from agent agj to agent ag")
YDFO = gp.Parameter(m, "YDFO", domain=f, description="Disposable income of type f businesses")
YDHO = gp.Parameter(m, "YDHO", domain=h, description="Disposable income of type h households")
YFO = gp.Parameter(m, "YFO", domain=f, description="Total income of type f businesses")
YFKO = gp.Parameter(m, "YFKO", domain=f, description="Capital income of type f businesses")
YFTRO = gp.Parameter(m, "YFTRO", domain=f, description="Transfer income of type f businesses")
YGO = gp.Parameter(m, "YGO", description="Total government income")
YGKO = gp.Parameter(m, "YGKO", description="Government capital income")
YGTRO = gp.Parameter(m, "YGTRO", description="Government transfer income")
YHO = gp.Parameter(m, "YHO", domain=h, description="Total income of type h households")
YHKO = gp.Parameter(m, "YHKO", domain=h, description="Capital income of type h households")
YHLO = gp.Parameter(m, "YHLO", domain=h, description="Labor income of type h households")
YHTRO = gp.Parameter(m, "YHTRO", domain=h, description="Transfer income of type h households")
YROWO = gp.Parameter(m, "YROWO", description="Rest-of-the-world income")
# **  2.2.4 Rates and intercepts
sh0O = gp.Parameter(m, "sh0O", domain=h, description="Intercept (type h household savings)")
sh1O = gp.Parameter(m, "sh1O", domain=h, description="Slope (type h household savings)")
tr0O = gp.Parameter(m, "tr0O", domain=h, description="Intercept (transfers by type h households to government)")
tr1O = gp.Parameter(m, "tr1O", domain=h, description="Marginal rate of transfers by type h households to government")
ttdf0O = gp.Parameter(m, "ttdf0O", domain=f, description="Intercept (income taxes of type f businesses)")
ttdf1O = gp.Parameter(m, "ttdf1O", domain=f, description="Marginal income tax rate of type f businesses")
ttdh0O = gp.Parameter(m, "ttdh0O", domain=h, description="Intercept (income taxes of type h households)")
ttdh1O = gp.Parameter(m, "ttdh1O", domain=h, description="Marginal income tax rate of type h households")
tticO = gp.Parameter(m, "tticO", domain=i, description="Tax rate on commodity i")
ttikO = gp.Parameter(m, "ttikO", domain=[k, j], description="Tax rate on type k capital used in industry j")
ttimO = gp.Parameter(m, "ttimO", domain=i, description="Rate of taxes and duties on imports of commodity i")
ttipO = gp.Parameter(m, "ttipO", domain=j, description="Tax rate on the production of industry j")
ttiwO = gp.Parameter(m, "ttiwO", domain=[l, j], description="Tax rate on type l worker compensation in industry j")
ttixO = gp.Parameter(m, "ttixO", domain=i, description="Export tax rate on exported commodity i")

# ===========================================================================
# * 3 Data
# ===========================================================================
# MCS lue par donnees.py (remplace $CALL GDXXRW ... Rdim=2 Cdim=2 / $LOAD SAM)
SAM = gp.Parameter(m, "SAM", domain=["*"] * 4, records=mcs,
                   description="Social accounting matrix (4D)")
CO[i, h] = SAM["I", i, "AG", h]
CGO[i] = SAM["I", i, "AG", gvt]
DSO[j, i] = SAM["J", j, "I", i]
DDO[i] = gp.Sum(j, DSO[j, i])
DIO[i, j] = SAM["I", i, "J", j]
EXO[j, i] = SAM["J", j, "X", i]
EXDO[i] = SAM["X", i, "AG", row]
INVO[i] = SAM["I", i, "OTH", "inv"]
VSTKO[i] = SAM["I", i, "OTH", "vstk"]
IMO[i] = SAM["AG", row, "I", i]
KDO[k, j] = SAM["K", k, "J", j]
LDO[l, j] = SAM["L", l, "J", j]
SFO[f] = SAM["OTH", "inv", "AG", f]
SGO[...] = SAM["OTH", "inv", "AG", gvt]
SHO[h] = SAM["OTH", "inv", "AG", h]
SROWO[...] = SAM["OTH", "inv", "AG", row]
TDFO[f] = SAM["AG", "td", "AG", f]
TDHO[h] = SAM["AG", "td", "AG", h]
TICO[i] = SAM["AG", "ti", "I", i]
TIKO[k, j] = SAM["AG", k, "J", j]
TIMO[i] = SAM["AG", "tm", "I", i]
TIPO[j] = SAM["AG", gvt, "J", j]
TIXO[i] = SAM["AG", gvt, "X", i]
TIWO[l, j] = SAM["AG", l, "J", j]
TRO[ag, agj] = SAM["AG", ag, "AG", agj]
lambda_RK[ag, k] = SAM["AG", ag, "K", k]
lambda_WL[h, l] = SAM["AG", h, "L", l]
tmrg[i, ij] = SAM["I", i, "I", ij]
tmrg_X[i, ij] = SAM["I", i, "X", ij]

# ** 3.2 Other data
# Blocs de VAL_PAR repérés par leur titre ; zéros écrits en EPS (squeeze='no')
par = donnees.lire_val_par(RACINE / CONFIG["fichier_par"], CONFIG["feuille_par"],
                           [c for liste in comptes.values() for c in liste])
PARJ = gp.Parameter(m, "PARJ", domain=[j, "*"], records=par["PARJ"])
PARI = gp.Parameter(m, "PARI", domain=[i, "*"], records=par["PARI"])
PARJI = gp.Parameter(m, "PARJI", domain=[j, i], records=par["PARJI"])
PARAG = gp.Parameter(m, "PARAG", domain=["*", "*"], records=par["PARAG"])

# Données importées -> GDX (eps_to_zero=False : les EPS restent des EPS).
# MODIFIÉ (partie E) : écriture optionnelle, désactivée par défaut (débogage).
if CONFIG.get("ecrire_gdx"):
    m.write(str(RACINE / CONFIG["gdx_donnees"]),
            symbol_names=["J", "I", "SAM", "PARJ", "PARI", "PARJI", "PARAG"],
            eps_to_zero=False)

# ** CES and CET elasticities
sigma_KD[j] = PARJ[j, "sigma_KD"]
sigma_LD[j] = PARJ[j, "sigma_LD"]
sigma_M[i] = PARI[i, "sigma_M"]
sigma_VA[j] = PARJ[j, "sigma_VA"]
sigma_X[j, i] = PARJI[j, i]
sigma_XT[j] = PARJ[j, "sigma_XT"]
# ** Elasticity of international demand for exported commodity i
sigma_XD[i] = PARI[i, "sigma_XD"]
# ** LES parameters
frisch[h] = PARAG["frisch", h]
sigma_Y[i, h] = PARAG[i, h]
sh0O[h] = PARAG["sh0O", h]
tr0O[h] = PARAG["tr0O", h]
ttdf0O[f] = PARAG["ttdf0O", f]
ttdh0O[h] = PARAG["ttdh0O", h]
# ** Price elasticity (should be set equal to one when verifying model homogeneity)
eta[...] = CONFIG["eta"]
# ** Also we need to assign values to some prices
PLO[i] = 1
PEO[i] = 1
eO[...] = 1
PWMO[i] = 1
WO[l] = 1
RKO[k] = 1
RO[k, j] = RKO[k]

# ===========================================================================
# * 4 Calibration
# ===========================================================================
# ATTENTION : l'ordre des affectations est celui du .gms. Plusieurs paramètres
# (DDO, IMO, tmrg, EXO, LDO, KDO, TRO, lambda_RK, sigma_Y...) sont d'abord des
# valeurs de la MCS puis sont redéfinis (division par les prix, parts...).
YHKO[h] = gp.Sum(k, lambda_RK[h, k])
YHLO[h] = gp.Sum(l, lambda_WL[h, l])
YHTRO[h] = gp.Sum(ag, TRO[h, ag])
YHO[h] = YHLO[h] + YHKO[h] + YHTRO[h]
YDHO[h] = YHO[h] - TDHO[h] - TRO[gvt, h]
CTHO[h] = YDHO[h] - SHO[h] - gp.Sum(agng, TRO[agng, h])
YFKO[f] = gp.Sum(k, lambda_RK[f, k])
YFTRO[f] = gp.Sum(ag, TRO[f, ag])
YFO[f] = YFKO[f] + YFTRO[f]
YDFO[f] = YFO[f] - TDFO[f]
YGKO[...] = gp.Sum(k, lambda_RK[gvt, k])
TDHTO[...] = gp.Sum(h, TDHO[h])
TDFTO[...] = gp.Sum(f, TDFO[f])
TICTO[...] = gp.Sum(i, TICO[i])
TIMTO[...] = gp.Sum(i, TIMO[i])
TIXTO[...] = gp.Sum(i, TIXO[i])
TIWTO[...] = gp.Sum([l, j], TIWO[l, j])
TIKTO[...] = gp.Sum([k, j], TIKO[k, j])
TIPTO[...] = gp.Sum(j, TIPO[j])
TPRODNO[...] = TIKTO + TIWTO + TIPTO
TPRCTSO[...] = TICTO + TIMTO + TIXTO
YGTRO[...] = gp.Sum(ag, TRO[gvt, ag])
YGO[...] = YGKO + TDHTO + TDFTO + TPRODNO + TPRCTSO + YGTRO
YROWO[...] = (gp.Sum(i, IMO[i]) + gp.Sum(k, lambda_RK[row, k])
              + gp.Sum(ag, TRO[row, ag]))
CABO[...] = -SROWO
ITO[...] = gp.Sum(h, SHO[h]) + gp.Sum(f, SFO[f]) + SGO + SROWO
lambda_RK[ag, k] = lambda_RK[ag, k] / gp.Sum(j, KDO[k, j])
lambda_WL[h, l] = lambda_WL[h, l] / gp.Sum(j, LDO[l, j])
lambda_TR[agng, h] = TRO[agng, h] / YDHO[h]
lambda_TR[ag, f] = TRO[ag, f] / YDFO[f]
sh1O[h] = (SHO[h] - sh0O[h]) / YDHO[h]
tr1O[h] = (TRO[gvt, h] - tr0O[h]) / YHO[h]
gamma_GVT[i] = CGO[i] / gp.Sum(ij, CGO[ij])
gamma_INV[i] = INVO[i] / gp.Sum(ij, INVO[ij])
ttdf1O[f] = (TDFO[f] - ttdf0O[f]) / YFKO[f]
ttdh1O[h] = (TDHO[h] - ttdh0O[h]) / YHO[h]
PCO[i] = ((DDO[i] + IMO[i] + gp.Sum(ij, tmrg[ij, i]) + TICO[i] + TIMO[i])
          / (DDO[i] + IMO[i]))
tmrg[i, ij] = tmrg[i, ij] / PCO[i]
tmrg_X[i, ij] = tmrg_X[i, ij] / PCO[i]
DDO[i] = DDO[i] / PLO[i]
IMO[i] = IMO[i] / (PWMO[i] * eO)
tmrg[i, ij] = tmrg[i, ij] / (DDO[ij] + IMO[ij])
tticO[i] = TICO[i] / ((PLO[i] + gp.Sum(ij, PCO[ij] * tmrg[ij, i])) * DDO[i]
                      + (eO * PWMO[i] + gp.Sum(ij, PCO[ij] * tmrg[ij, i])) * IMO[i]
                      + TIMO[i])
PDO[i] = (PLO[i] + gp.Sum(ij, PCO[ij] * tmrg[ij, i])) * (1 + tticO[i])
ttimO[i].where[IMO[i]] = TIMO[i] / (eO * PWMO[i] * IMO[i])
PMO[i] = (((1 + ttimO[i]) * eO * PWMO[i] + gp.Sum(ij, PCO[ij] * tmrg[ij, i]))
          * (1 + tticO[i]))
EXO[j, i] = EXO[j, i] / PEO[i]
tmrg_X[ij, i].where[EXDO[i]] = tmrg_X[ij, i] / gp.Sum(j, EXO[j, i])
ttixO[i].where[EXDO[i]] = TIXO[i] / (EXDO[i] - TIXO[i])
PE_FOBO[i] = (1 + ttixO[i]) * (PEO[i] + gp.Sum(ij, PCO[ij] * tmrg_X[ij, i]))
PWXO[i] = PE_FOBO[i] / eO
EXDO[i] = EXDO[i] / (PWXO[i] * eO)
DSO[j, i] = DSO[j, i] / PLO[i]
XSO[j, i] = DSO[j, i] + EXO[j, i]
PO[j, i].where[XSO[j, i]] = (PLO[i] * DSO[j, i] + PEO[i] * EXO[j, i]) / XSO[j, i]
XSTO[j] = gp.Sum(i, XSO[j, i])
PTO[j] = gp.Sum(i.where[XSO[j, i]], PO[j, i] * XSO[j, i]) / XSTO[j]
QO[i] = (PMO[i] * IMO[i] + PDO[i] * DDO[i]) / PCO[i]
MRGNO[i] = (gp.Sum(ij, tmrg[i, ij] * DDO[ij])
            + gp.Sum(ij, tmrg[i, ij] * IMO[ij])
            + gp.Sum([j, ij], tmrg_X[i, ij] * EXO[j, ij]))
CO[i, h] = CO[i, h] / PCO[i]
CGO[i] = CGO[i] / PCO[i]
DIO[i, j] = DIO[i, j] / PCO[i]
INVO[i] = INVO[i] / PCO[i]
VSTKO[i] = VSTKO[i] / PCO[i]
GFCFO[...] = ITO - gp.Sum(i, PCO[i] * VSTKO[i])
CIO[j] = gp.Sum(i, DIO[i, j])
DITO[i] = gp.Sum(j, DIO[i, j])
GO[...] = gp.Sum(i, PCO[i] * CGO[i])
PCIO[j] = gp.Sum(i, PCO[i] * DIO[i, j]) / CIO[j]
ttiwO[l, j].where[LDO[l, j]] = TIWO[l, j] / LDO[l, j]
WTIO[l, j] = WO[l] * (1 + ttiwO[l, j])
ttikO[k, j].where[KDO[k, j]] = TIKO[k, j] / KDO[k, j]
RTIO[k, j] = RO[k, j] * (1 + ttikO[k, j])
LDO[l, j] = LDO[l, j] / WO[l]
LDCO[j] = gp.Sum(l, LDO[l, j])
LSO[l] = gp.Sum(j, LDO[l, j])
WCO[j].where[LDCO[j]] = gp.Sum(l, WTIO[l, j] * LDO[l, j]) / LDCO[j]
KDO[k, j] = KDO[k, j] / RO[k, j]
KDCO[j] = gp.Sum(k, KDO[k, j])
KSO[k] = gp.Sum(j, KDO[k, j])
RCO[j].where[KDCO[j]] = gp.Sum(k, RTIO[k, j] * KDO[k, j]) / KDCO[j]
VAO[j] = LDCO[j] + KDCO[j]
PVAO[j] = (WCO[j] * LDCO[j] + RCO[j] * KDCO[j]) / VAO[j]
ttipO[j] = TIPO[j] / (PVAO[j] * VAO[j] + gp.Sum(i, PCO[i] * DIO[i, j]))
PPO[j] = PTO[j] / (1 + ttipO[j])
PIXGDPO[...] = 1
PIXCONO[...] = 1
PIXGVTO[...] = 1
PIXINVO[...] = 1
TRO[agd, row] = TRO[agd, row] / PIXCONO ** eta
TRO[agng, gvt] = TRO[agng, gvt] / PIXCONO ** eta
ttdf0O[f] = ttdf0O[f] / PIXCONO ** eta
ttdh0O[h] = ttdh0O[h] / PIXCONO ** eta
sh0O[h] = sh0O[h] / PIXCONO ** eta
tr0O[h] = tr0O[h] / PIXCONO ** eta
io[j] = CIO[j] / XSTO[j]
v[j] = VAO[j] / XSTO[j]
aij[i, j] = DIO[i, j] / CIO[j]
rho_XT[j] = (1 + sigma_XT[j]) / sigma_XT[j]
beta_XT[j, i].where[XSO[j, i]] = (
    PO[j, i] * XSO[j, i] ** (1 - rho_XT[j])
    / gp.Sum(ij.where[XSO[j, ij]], PO[j, ij] * XSO[j, ij] ** (1 - rho_XT[j])))
B_XT[j] = (XSTO[j]
           / gp.Sum(i.where[XSO[j, i]], beta_XT[j, i] * XSO[j, i] ** rho_XT[j])
           ** (1 / rho_XT[j]))
rho_X[j, i].where[EXO[j, i] & DSO[j, i]] = (1 + sigma_X[j, i]) / sigma_X[j, i]
rho_X[j, i].where[(~EXO[j, i]) | (~DSO[j, i])] = 1
beta_X[j, i].where[XSO[j, i]] = (
    PEO[i] * EXO[j, i] ** (1 - rho_X[j, i])
    / (PEO[i] * EXO[j, i] ** (1 - rho_X[j, i])
       + PLO[i] * DSO[j, i] ** (1 - rho_X[j, i])))
B_X[j, i].where[XSO[j, i]] = (
    XSO[j, i]
    / (beta_X[j, i] * EXO[j, i] ** rho_X[j, i]
       + (1 - beta_X[j, i]) * DSO[j, i] ** rho_X[j, i])
    ** (1 / rho_X[j, i]))
rho_M[i].where[IMO[i] & DDO[i]] = (1 - sigma_M[i]) / sigma_M[i]
rho_M[i].where[(~IMO[i]) | (~DDO[i])] = -1
beta_M[i].where[QO[i]] = (
    PMO[i] * IMO[i] ** (rho_M[i] + 1)
    / (PMO[i] * IMO[i] ** (rho_M[i] + 1)
       + PDO[i] * DDO[i] ** (rho_M[i] + 1)))
B_M[i].where[QO[i]] = (
    QO[i]
    / (beta_M[i] * IMO[i] ** (-rho_M[i])
       + (1 - beta_M[i]) * DDO[i] ** (-rho_M[i]))
    ** (-1 / rho_M[i]))
rho_KD[j].where[KDCO[j]] = (1 - sigma_KD[j]) / sigma_KD[j]
beta_KD[k, j].where[KDO[k, j]] = (
    RTIO[k, j] * KDO[k, j] ** (rho_KD[j] + 1)
    / gp.Sum(kj, RTIO[kj, j] * KDO[kj, j] ** (rho_KD[j] + 1)))
B_KD[j].where[KDCO[j]] = (
    KDCO[j]
    / gp.Sum(k.where[KDO[k, j]], beta_KD[k, j] * KDO[k, j] ** (-rho_KD[j]))
    ** (-1 / rho_KD[j]))
rho_LD[j] = (1 - sigma_LD[j]) / sigma_LD[j]
beta_LD[l, j].where[LDO[l, j]] = (
    WTIO[l, j] * LDO[l, j] ** (rho_LD[j] + 1)
    / gp.Sum(lj, WTIO[lj, j] * LDO[lj, j] ** (rho_LD[j] + 1)))
# .gms : SUM[l,beta_LD(l,j)$LDO(l,j)*LDO(l,j)**(-rho_LD(j))]
# GAMS évalue ce produit de façon creuse : si LDO(l,j) = 0, le facteur
# conditionné est nul et LDO**(-rho_LD) n'est pas calculé. GAMSPy écrit **
# sous la forme rPower(), que GAMS calcule toujours : 0**(-0.25) -> erreur
# « rPower: FUNC DOMAIN ». On place donc la condition sur l'indice de la somme,
# ce qui donne exactement la valeur calculée par GAMS (même écriture que B_KD
# et EQ5) ; B_LD est contrôlé contre la référence GAMS dans verification.py.
B_LD[j].where[LDCO[j]] = (
    LDCO[j]
    / gp.Sum(l.where[LDO[l, j]], beta_LD[l, j] * LDO[l, j] ** (-rho_LD[j]))
    ** (-1 / rho_LD[j]))
rho_VA[j].where[KDCO[j] & LDCO[j]] = (1 - sigma_VA[j]) / sigma_VA[j]
rho_VA[j].where[(~KDCO[j]) | (~LDCO[j])] = -1
beta_VA[j] = (WCO[j] * LDCO[j] ** (rho_VA[j] + 1)
              / (WCO[j] * LDCO[j] ** (rho_VA[j] + 1)
                 + RCO[j] * KDCO[j] ** (rho_VA[j] + 1)))
B_VA[j] = (VAO[j]
           / (beta_VA[j] * LDCO[j] ** (-rho_VA[j])
              + (1 - beta_VA[j]) * KDCO[j] ** (-rho_VA[j]))
           ** (-1 / rho_VA[j]))
sigma_Y[i, h] = (sigma_Y[i, h] * CTHO[h]
                 / gp.Sum(ij, sigma_Y[ij, h] * PCO[ij] * CO[ij, h]))
gamma_LES[i, h] = PCO[i] * CO[i, h] * sigma_Y[i, h] / CTHO[h]
CMINO[i, h] = CO[i, h] + gamma_LES[i, h] * (CTHO[h] / (PCO[i] * frisch[h]))
GDP_BPO[...] = gp.Sum(j, PVAO[j] * VAO[j]) + TIPTO
GDP_MPO[...] = GDP_BPO + TPRCTSO
GDP_IBO[...] = (gp.Sum([l, j], WO[l] * LDO[l, j]) + gp.Sum([k, j], RO[k, j] * KDO[k, j])
                + TPRODNO + TPRCTSO)
GDP_FDO[...] = (gp.Sum(i, PCO[i] * (gp.Sum(h, CO[i, h]) + CGO[i] + INVO[i] + VSTKO[i]))
                + gp.Sum(i, PE_FOBO[i] * EXDO[i]) - gp.Sum(i, PWMO[i] * eO * IMO[i]))
CTH_REALO[h] = CTHO[h] / PIXCONO
G_REALO[...] = GO / PIXGVTO
GDP_BP_REALO[...] = GDP_BPO / PIXGDPO
GDP_MP_REALO[...] = GDP_MPO / PIXCONO
GFCF_REALO[...] = GFCFO / PIXINVO

# ===========================================================================
# * 5 Model
# ===========================================================================
# ** 5.1 Variable definition (toutes libres, comme VARIABLES dans le .gms)
C = gp.Variable(m, "C", domain=[i, h], description="Consumption of commodity i by type h households")
CG = gp.Variable(m, "CG", domain=i, description="Public final consumption of commodity i")
CI = gp.Variable(m, "CI", domain=j, description="Total intermediate consumption of industry j")
CMIN = gp.Variable(m, "CMIN", domain=[i, h], description="Minimum consumption of commodity i by type h households")
CTH_REAL = gp.Variable(m, "CTH_REAL", domain=h, description="Real consumption budget of type h households")
DD = gp.Variable(m, "DD", domain=i, description="Domestic demand for commodity i produced locally")
DI = gp.Variable(m, "DI", domain=[i, j], description="Intermediate consumption of commodity i by industry j")
DIT = gp.Variable(m, "DIT", domain=i, description="Total intermediate demand for commodity i")
DS = gp.Variable(m, "DS", domain=[j, i], description="Supply of commodity i by sector j to the domestic market")
EX = gp.Variable(m, "EX", domain=[j, i], description="Quantity of product i exported by sector j")
EXD = gp.Variable(m, "EXD", domain=i, description="World demand for exports of product x")
G_REAL = gp.Variable(m, "G_REAL", description="Real current government expenditures on goods and services")
GDP_BP_REAL = gp.Variable(m, "GDP_BP_REAL", description="Real GDP at basic prices")
GDP_MP_REAL = gp.Variable(m, "GDP_MP_REAL", description="Real GDP at market prices")
GFCF_REAL = gp.Variable(m, "GFCF_REAL", description="Real gross fixed capital formation")
IM = gp.Variable(m, "IM", domain=i, description="Quantity of product i imported")
INV = gp.Variable(m, "INV", domain=i, description="Final demand of commodity i for investment purposes (GFCF)")
KD = gp.Variable(m, "KD", domain=[k, j], description="Demand for type k capital by industry j")
KDC = gp.Variable(m, "KDC", domain=j, description="Industry j demand for composite capital")
KS = gp.Variable(m, "KS", domain=k, description="Supply of type k capital")
LD = gp.Variable(m, "LD", domain=[l, j], description="Demand for type l labor by industry j")
LDC = gp.Variable(m, "LDC", domain=j, description="Industry j demand for composite labor")
LS = gp.Variable(m, "LS", domain=l, description="Supply of type l labor")
MRGN = gp.Variable(m, "MRGN", domain=i, description="Demand for commodity i as a trade or transport margin")
Q = gp.Variable(m, "Q", domain=i, description="Quantity demanded of composite commodity i")
VA = gp.Variable(m, "VA", domain=j, description="Value added of industry j")
VSTK = gp.Variable(m, "VSTK", domain=i, description="Inventory change of commodity i")
XS = gp.Variable(m, "XS", domain=[j, i], description="Industry j production of commodity i")
XST = gp.Variable(m, "XST", domain=j, description="Total aggregate output of industry j")
e = gp.Variable(m, "e", description="Exchange rate (price of foreign currency in local currency)")
P = gp.Variable(m, "P", domain=[j, i], description="Basic price of industry j's production of commodity i")
PC = gp.Variable(m, "PC", domain=i, description="Purchaser price of composite comodity i (including all taxes and margins)")
PCI = gp.Variable(m, "PCI", domain=j, description="Intermediate consumption price index of industry j")
PD = gp.Variable(m, "PD", domain=i, description="Price of local product i sold on the domestic market (including all taxes and margins)")
PE = gp.Variable(m, "PE", domain=i, description="Price received for exported commodity i (excluding export taxes)")
PE_FOB = gp.Variable(m, "PE_FOB", domain=i, description="FOB price of exported commodity i (in local currency)")
PIXCON = gp.Variable(m, "PIXCON", description="Consumer price index")
PIXGDP = gp.Variable(m, "PIXGDP", description="GDP deflator")
PIXGVT = gp.Variable(m, "PIXGVT", description="Public expenditures price index")
PIXINV = gp.Variable(m, "PIXINV", description="Investment price index")
PL = gp.Variable(m, "PL", domain=i, description="Price of local product i (excluding all taxes on products)")
PM = gp.Variable(m, "PM", domain=i, description="Price of imported product i (including all taxes and tariffs)")
PP = gp.Variable(m, "PP", domain=j, description="Industry j unit cost including taxes directly related to the use of capital and labor but excluding other taxes on production")
PT = gp.Variable(m, "PT", domain=j, description="Basic price of industry j's output")
PVA = gp.Variable(m, "PVA", domain=j, description="Price of industry j value added (including taxes on production directly related to the use of capital and labor)")
PWM = gp.Variable(m, "PWM", domain=i, description="World price of imported product i (expressed in foreign currency)")
PWX = gp.Variable(m, "PWX", domain=i, description="World price of exported product i (expressed in foreign currency)")
R = gp.Variable(m, "R", domain=[k, j], description="Rental rate of type k capital in industry j")
RC = gp.Variable(m, "RC", domain=j, description="Rental rate of industry j composite capital")
RK = gp.Variable(m, "RK", domain=k, description="Rental rate of type k capital (if capital is mobile)")
RTI = gp.Variable(m, "RTI", domain=[k, j], description="Rental rate paid by industry j for type k capital including capital taxes")
W = gp.Variable(m, "W", domain=l, description="Wage rate of type l labor")
WC = gp.Variable(m, "WC", domain=j, description="Wage rate of industry j composite labor")
WTI = gp.Variable(m, "WTI", domain=[l, j], description="Wage rate paid by industry j for type l labor including payroll taxes")
CAB = gp.Variable(m, "CAB", description="Current account balance")
CTH = gp.Variable(m, "CTH", domain=h, description="Consumption budget of type h households")
G = gp.Variable(m, "G", description="Current government expenditures on goods and services")
GDP_BP = gp.Variable(m, "GDP_BP", description="GDP at basic prices")
GDP_FD = gp.Variable(m, "GDP_FD", description="GDP at purchasers' prices from the perspective of final demand")
GDP_IB = gp.Variable(m, "GDP_IB", description="GDP at market prices (income-based)")
GDP_MP = gp.Variable(m, "GDP_MP", description="GDP at market prices")
GFCF = gp.Variable(m, "GFCF", description="Gross fixed capital formation")
IT = gp.Variable(m, "IT", description="Total investment expenditures")
SF = gp.Variable(m, "SF", domain=f, description="Savings of type f businesses")
SG = gp.Variable(m, "SG", description="Government savings")
SH = gp.Variable(m, "SH", domain=h, description="Savings of type h households")
SROW = gp.Variable(m, "SROW", description="Rest-of-the-world savings")
TDF = gp.Variable(m, "TDF", domain=f, description="Income taxes of type f businesses")
TDFT = gp.Variable(m, "TDFT", description="Total government revenue from business income taxes")
TDH = gp.Variable(m, "TDH", domain=h, description="Income taxes of type h households")
TDHT = gp.Variable(m, "TDHT", description="Total government revenue from household income taxes")
TIC = gp.Variable(m, "TIC", domain=i, description="Government revenue from indirect taxes on product i")
TICT = gp.Variable(m, "TICT", description="Total government receipts of indirect taxes on commodities")
TIK = gp.Variable(m, "TIK", domain=[k, j], description="Government revenue from taxes on type k capital used by industry j")
TIKT = gp.Variable(m, "TIKT", description="Total government revenue from from taxes on capital")
TIM = gp.Variable(m, "TIM", domain=i, description="Government revenue from import duties on product i")
TIMT = gp.Variable(m, "TIMT", description="Total government revenue from import duties")
TIP = gp.Variable(m, "TIP", domain=j, description="Government revenue from taxes on industry j production (excluding taxes directly related to the use of capital and labor)")
TIPT = gp.Variable(m, "TIPT", description="Total government revenue from production taxes (excluding taxes directly related to the use of capital and labor)")
TIW = gp.Variable(m, "TIW", domain=[l, j], description="Government revenue from payroll taxes on type l labor in industry j")
TIWT = gp.Variable(m, "TIWT", description="Total government revenue from payroll taxes")
TIX = gp.Variable(m, "TIX", domain=i, description="Government revenue from export taxes on product i")
TIXT = gp.Variable(m, "TIXT", description="Total government revenue from export taxes")
TPRCTS = gp.Variable(m, "TPRCTS", description="Total government revenue from taxes on products and imports")
TPRODN = gp.Variable(m, "TPRODN", description="Total government revenue from other taxes on production")
TR = gp.Variable(m, "TR", domain=[ag, agj], description="Transfers from agent agj to agent ag")
YDF = gp.Variable(m, "YDF", domain=f, description="Disposable income of type f businesses")
YDH = gp.Variable(m, "YDH", domain=h, description="Disposable income of type h households")
YF = gp.Variable(m, "YF", domain=f, description="Total income of type f businesses")
YFK = gp.Variable(m, "YFK", domain=f, description="Capital income of type f businesses")
YFTR = gp.Variable(m, "YFTR", domain=f, description="Transfer income of type f businesses")
YG = gp.Variable(m, "YG", description="Total government income")
YGK = gp.Variable(m, "YGK", description="Government capital income")
YGTR = gp.Variable(m, "YGTR", description="Government transfer income")
YH = gp.Variable(m, "YH", domain=h, description="Total income of type h households")
YHK = gp.Variable(m, "YHK", domain=h, description="Capital income of type h households")
YHL = gp.Variable(m, "YHL", domain=h, description="Labor income of type h households")
YHTR = gp.Variable(m, "YHTR", domain=h, description="Transfer income of type h households")
YROW = gp.Variable(m, "YROW", description="Rest-of-the-world income")
sh0 = gp.Variable(m, "sh0", domain=h, description="Intercept (type h household savings)")
sh1 = gp.Variable(m, "sh1", domain=h, description="Slope (type h household savings)")
tr0 = gp.Variable(m, "tr0", domain=h, description="Intercept (transfers by type h households to government)")
tr1 = gp.Variable(m, "tr1", domain=h, description="Marginal rate of transfers by type h households to government")
ttdf0 = gp.Variable(m, "ttdf0", domain=f, description="Intercept (income taxes of type f businesses)")
ttdf1 = gp.Variable(m, "ttdf1", domain=f, description="Marginal income tax rate of type f businesses")
ttdh0 = gp.Variable(m, "ttdh0", domain=h, description="Intercept (income taxes of type h households)")
ttdh1 = gp.Variable(m, "ttdh1", domain=h, description="Marginal income tax rate of type h households")
ttic = gp.Variable(m, "ttic", domain=i, description="Tax rate on commodity i")
ttik = gp.Variable(m, "ttik", domain=[k, j], description="Tax rate on type k capital used in industry j")
ttim = gp.Variable(m, "ttim", domain=i, description="Rate of taxes and duties on imports of commodity i")
ttip = gp.Variable(m, "ttip", domain=j, description="Tax rate on the production of industry j")
ttiw = gp.Variable(m, "ttiw", domain=[l, j], description="Tax rate on type l worker compensation in industry j")
ttix = gp.Variable(m, "ttix", domain=i, description="Export tax rate on exported commodity i")
LEON = gp.Variable(m, "LEON", description="Excess supply on the last market")

# ---------------------------------------------------------------------------
# AJOUT ASD (aide sociale directe) - projet MEGC, décompensation du butane.
# Quoi : un paramètre part(h), deux variables ASDT et ASD(h), une équation
# EQASD(h), et EQ50 modifiée pour les ménages (section 5.3). EQ35 (impôt sur
# le revenu) et EQ48 (versements à l'État) portent sur YH - ASD : l'ASD est
# exonérée d'IR et de versements à l'État (modification du 08/11/2026).
# Pourquoi : le gain budgétaire de la décompensation peut être reversé aux
# ménages sous forme de transferts directs de l'État, répartis selon part(h).
# Base : ASDT est fixé à 0 (section 6.2), donc l'équilibre de base est inchangé.
# part(h) est fixé par chaque scénario (outils_simulation.py), avec somme = 1 et
# part('isbl') = 0 ; tant que ASDT = 0, ses valeurs sont sans effet (0 par défaut).
# ---------------------------------------------------------------------------
part = gp.Parameter(m, "part", domain=h, description="Share of type h households in total direct social aid (ASD)")
ASDT = gp.Variable(m, "ASDT", description="Total direct social aid (ASD)")
ASD = gp.Variable(m, "ASD", domain=h, description="Direct social aid received by type h households")

# ** 5.2 Equation definition
EQ1 = gp.Equation(m, "EQ1", domain=j, description="Value added demand in industry j (Leontief)")
EQ2 = gp.Equation(m, "EQ2", domain=j, description="Total intermediate consumption demand in industry j (Leontief)")
EQ3 = gp.Equation(m, "EQ3", domain=j, description="CES between of composite labor and capital")
EQ4 = gp.Equation(m, "EQ4", domain=j, description="Relative demand for composite labor and capital by industry j(CES)")
EQ5 = gp.Equation(m, "EQ5", domain=j, description="CES between labor categories")
EQ6 = gp.Equation(m, "EQ6", domain=[l, j], description="Demand for type l labor by industry j (CES)")
EQ7 = gp.Equation(m, "EQ7", domain=j, description="CES between capital categories")
EQ8 = gp.Equation(m, "EQ8", domain=[k, j], description="Demand for type k capital by industry j (CES)")
EQ9 = gp.Equation(m, "EQ9", domain=[i, j], description="Intermediate consumption of commodity i by industry j (Leontief)")
EQ10 = gp.Equation(m, "EQ10", domain=h, description="Total income of type h households")
EQ11 = gp.Equation(m, "EQ11", domain=h, description="Labor income of type h households")
EQ12 = gp.Equation(m, "EQ12", domain=h, description="Capital income of type h households")
EQ13 = gp.Equation(m, "EQ13", domain=h, description="Transfer income of type h households")
EQ14 = gp.Equation(m, "EQ14", domain=h, description="Disposable income of type h households")
EQ15 = gp.Equation(m, "EQ15", domain=h, description="Consumption budget of type h households")
EQ16 = gp.Equation(m, "EQ16", domain=h, description="Savings of type h households")
EQ17 = gp.Equation(m, "EQ17", domain=f, description="Total income of type f businesses")
EQ18 = gp.Equation(m, "EQ18", domain=f, description="Capital income of type f businesses")
EQ19 = gp.Equation(m, "EQ19", domain=f, description="Transfer income of type f businesses")
EQ20 = gp.Equation(m, "EQ20", domain=f, description="Disposable income of type f businesses")
EQ21 = gp.Equation(m, "EQ21", domain=f, description="Savings of type f businesses")
EQ22 = gp.Equation(m, "EQ22", description="Total government income")
EQ23 = gp.Equation(m, "EQ23", description="Government capital income")
EQ24 = gp.Equation(m, "EQ24", description="Total government revenue from household income taxes")
EQ25 = gp.Equation(m, "EQ25", description="Total government revenue from business income taxes")
EQ26 = gp.Equation(m, "EQ26", description="Total government revenue from other taxes on production")
EQ27 = gp.Equation(m, "EQ27", description="Total government receipts of indirect taxes on wages")
EQ28 = gp.Equation(m, "EQ28", description="Total government receipts of indirect taxes on capital")
EQ29 = gp.Equation(m, "EQ29", description="Total government revenue from production taxes")
EQ30 = gp.Equation(m, "EQ30", description="Total government revenue from taxes on products and imports")
EQ31 = gp.Equation(m, "EQ31", description="Total government receipts of indirect taxes on commodities")
EQ32 = gp.Equation(m, "EQ32", description="Total government revenue from import duties")
EQ33 = gp.Equation(m, "EQ33", description="Total government revenue from export taxes")
EQ34 = gp.Equation(m, "EQ34", description="Government transfer income")
EQ35 = gp.Equation(m, "EQ35", domain=h, description="Income taxes of type h households")
EQ36 = gp.Equation(m, "EQ36", domain=f, description="Income taxes of type f businesses")
EQ37 = gp.Equation(m, "EQ37", domain=[l, j], description="Government revenue from payroll taxes on type l labor in industry j")
EQ38 = gp.Equation(m, "EQ38", domain=[k, j], description="Government revenue from taxes on type k capital used by industry j")
EQ39 = gp.Equation(m, "EQ39", domain=j, description="Government revenue from taxes on industry j production")
EQ40 = gp.Equation(m, "EQ40", domain=i, description="Government revenue from indirect taxes on product i")
EQ41 = gp.Equation(m, "EQ41", domain=i, description="Government revenue from import duties on product i")
EQ42 = gp.Equation(m, "EQ42", domain=i, description="Government revenue from export taxes on product i")
EQ43 = gp.Equation(m, "EQ43", description="Government savings")
EQ44 = gp.Equation(m, "EQ44", description="Rest-of-the-world income")
EQ45 = gp.Equation(m, "EQ45", description="Rest-of-the-world savings")
EQ46 = gp.Equation(m, "EQ46", description="Equivalence between current account balance and ROW savings")
EQ47 = gp.Equation(m, "EQ47", domain=[agng, h], description="Transfers from household h to agent agng")
EQ48 = gp.Equation(m, "EQ48", domain=h, description="Transfers from household h to government")
EQ49 = gp.Equation(m, "EQ49", domain=[ag, f], description="Transfers from type f businesses to agent ag")
EQ50 = gp.Equation(m, "EQ50", domain=agng, description="Public transfers")
EQ51 = gp.Equation(m, "EQ51", domain=agd, description="Transfers from abroad")
EQ52 = gp.Equation(m, "EQ52", domain=[i, h], description="Consumption of commodity i by type h households")
EQ53 = gp.Equation(m, "EQ53", description="Gross fixed capital formation")
EQ54 = gp.Equation(m, "EQ54", domain=i, description="Final demand of commodity i for investment purposes (GFCF)")
EQ55 = gp.Equation(m, "EQ55", domain=i, description="Public final consumption of commodity i")
EQ56 = gp.Equation(m, "EQ56", domain=i, description="Total intermediate demand for commodity i")
EQ57 = gp.Equation(m, "EQ57", domain=i, description="Demand for commodity i as a trade or transport margin")
EQ58 = gp.Equation(m, "EQ58", domain=j, description="CET between different commodities produced by industry j")
EQ59 = gp.Equation(m, "EQ59", domain=[j, i], description="Industry j production of commodity i (CET)")
EQ60 = gp.Equation(m, "EQ60", domain=[j, i], description="CET between exports and local commodity")
EQ61 = gp.Equation(m, "EQ61", domain=[j, i], description="Relative supply of exports and local commodity (CET)")
EQ62 = gp.Equation(m, "EQ62", domain=i, description="World demand for exports of product i")
EQ63 = gp.Equation(m, "EQ63", domain=i, description="CES between imports and local production")
EQ64 = gp.Equation(m, "EQ64", domain=i, description="Demand for imports (CES)")
EQ65 = gp.Equation(m, "EQ65", domain=j, description="Industry j unit cost")
EQ66 = gp.Equation(m, "EQ66", domain=j, description="Basic price of industry j's production of commodity i")
EQ67 = gp.Equation(m, "EQ67", domain=j, description="Intermediate consumption price index of industry j")
EQ68 = gp.Equation(m, "EQ68", domain=j, description="Price of industry j value added")
EQ70 = gp.Equation(m, "EQ70", domain=[l, j], description="Wage rate paid by industry j for type l labor including payroll taxes")
EQ72 = gp.Equation(m, "EQ72", domain=[k, j], description="Rental rate paid by industry j for type k capital including capital taxes")
EQ73 = gp.Equation(m, "EQ73", domain=[k, j], description="Rental rate of type k capital (if capital is mobile)")
EQ74 = gp.Equation(m, "EQ74", domain=[j, i], description="Total producer price is equal to P if there is only one product")
EQ75 = gp.Equation(m, "EQ75", domain=[j, i], description="Basic price of industry j's production of commodity i")
EQ76 = gp.Equation(m, "EQ76", domain=i, description="Price received for exported commodity i (excluding export taxes)")
EQ77 = gp.Equation(m, "EQ77", domain=i, description="Price of local product i sold on the domestic market (including all taxes and margins)")
EQ78 = gp.Equation(m, "EQ78", domain=i, description="Price of imported product i (including all taxes and tariffs)")
EQ79 = gp.Equation(m, "EQ79", domain=i, description="Purchaser price of composite comodity i")
EQ80 = gp.Equation(m, "EQ80", description="GDP deflator (Fischer index)")
EQ81 = gp.Equation(m, "EQ81", description="Consumer price index (Laspeyres)")
EQ82 = gp.Equation(m, "EQ82", description="Investment price index (derived from investment function)")
EQ83 = gp.Equation(m, "EQ83", description="Public expenditures price index")
EQ84 = gp.Equation(m, "EQ84", domain=i1, description="Domestic absorbtion")
EQ85 = gp.Equation(m, "EQ85", domain=l, description="Labor supply equals labor demand")
EQ86 = gp.Equation(m, "EQ86", domain=k, description="Capital supply equals capital demand")
EQ87 = gp.Equation(m, "EQ87", description="Total investment equals total savings")
EQ88 = gp.Equation(m, "EQ88", domain=i, description="Supply of domestic production equals local demand")
EQ89 = gp.Equation(m, "EQ89", domain=i, description="Supply of exports equals international world demand")
EQ90 = gp.Equation(m, "EQ90", description="GDP at basic prices")
EQ91 = gp.Equation(m, "EQ91", description="GDP at market prices")
EQ92 = gp.Equation(m, "EQ92", description="GDP at market prices (income-based)")
EQ93 = gp.Equation(m, "EQ93", description="GDP at purchasers' prices from the perspective of final demand")
EQ94 = gp.Equation(m, "EQ94", domain=h, description="Real consumption budget of type h households")
EQ95 = gp.Equation(m, "EQ95", description="Real current government expenditures on goods and services")
EQ96 = gp.Equation(m, "EQ96", description="Real GDP at basic prices")
EQ97 = gp.Equation(m, "EQ97", description="Real GDP at market prices")
EQ98 = gp.Equation(m, "EQ98", description="Real gross fixed capital formation")
WALRAS = gp.Equation(m, "WALRAS", description="Walras law verification")
# AJOUT ASD : répartition de l'ASD totale entre les ménages
EQASD = gp.Equation(m, "EQASD", domain=h, description="Direct social aid received by type h households")

# ** 5.3 Equations
# Correspondance : $cond -> .where[cond] ; SUM -> gp.Sum ; PROD -> gp.Product ;
# =e= -> == ; and/or/not -> & | ~ ; un scalaire se note X[...] à gauche.
EQ1[j] = VA[j] == v[j] * XST[j]
EQ2[j] = CI[j] == io[j] * XST[j]
EQ3[j] = VA[j] == B_VA[j] * (
    (beta_VA[j] * LDC[j] ** (-rho_VA[j])).where[LDCO[j]]
    + ((1 - beta_VA[j]) * KDC[j] ** (-rho_VA[j])).where[KDCO[j]]
) ** (-1 / rho_VA[j])
EQ4[j].where[LDCO[j] & KDCO[j]] = (
    LDC[j] == ((beta_VA[j] / (1 - beta_VA[j])) * (RC[j] / WC[j])) ** sigma_VA[j] * KDC[j])
EQ5[j].where[LDCO[j]] = (
    LDC[j] == B_LD[j] * gp.Sum(l.where[LDO[l, j]], beta_LD[l, j] * LD[l, j] ** (-rho_LD[j]))
    ** (-1 / rho_LD[j]))
EQ6[l, j].where[LDO[l, j]] = (
    LD[l, j] == (beta_LD[l, j] * WC[j] / WTI[l, j]) ** sigma_LD[j]
    * B_LD[j] ** (sigma_LD[j] - 1) * LDC[j])
EQ7[j].where[KDCO[j]] = (
    KDC[j] == B_KD[j] * gp.Sum(k.where[KDO[k, j]], beta_KD[k, j] * KD[k, j] ** (-rho_KD[j]))
    ** (-1 / rho_KD[j]))
EQ8[k, j].where[KDO[k, j]] = (
    KD[k, j] == (beta_KD[k, j] * RC[j] / RTI[k, j]) ** sigma_KD[j]
    * B_KD[j] ** (sigma_KD[j] - 1) * KDC[j])
EQ9[i, j] = DI[i, j] == aij[i, j] * CI[j]
EQ10[h] = YH[h] == YHL[h] + YHK[h] + YHTR[h]
EQ11[h] = YHL[h] == gp.Sum(l, lambda_WL[h, l] * W[l] * gp.Sum(j.where[LDO[l, j]], LD[l, j]))
EQ12[h] = YHK[h] == gp.Sum(k, lambda_RK[h, k] * gp.Sum(j.where[KDO[k, j]], R[k, j] * KD[k, j]))
EQ13[h] = YHTR[h] == gp.Sum(ag, TR[h, ag])
EQ14[h] = YDH[h] == YH[h] - TDH[h] - TR[gvt, h]
EQ15[h] = CTH[h] == YDH[h] - SH[h] - gp.Sum(agng, TR[agng, h])
EQ16[h] = SH[h] == PIXCON ** eta * sh0[h] + sh1[h] * YDH[h]
EQ17[f] = YF[f] == YFK[f] + YFTR[f]
EQ18[f] = YFK[f] == gp.Sum(k, lambda_RK[f, k] * gp.Sum(j.where[KDO[k, j]], R[k, j] * KD[k, j]))
EQ19[f] = YFTR[f] == gp.Sum(ag, TR[f, ag])
EQ20[f] = YDF[f] == YF[f] - TDF[f]
EQ21[f] = SF[f] == YDF[f] - gp.Sum(ag, TR[ag, f])
EQ22[...] = YG == YGK + TDHT + TDFT + TPRODN + TPRCTS + YGTR
EQ23[...] = YGK == gp.Sum(k, lambda_RK[gvt, k] * gp.Sum(j.where[KDO[k, j]], R[k, j] * KD[k, j]))
EQ24[...] = TDHT == gp.Sum(h, TDH[h])
EQ25[...] = TDFT == gp.Sum(f, TDF[f])
EQ26[...] = TPRODN == TIWT + TIKT + TIPT
EQ27[...] = TIWT == gp.Sum(gp.Domain(l, j).where[LDO[l, j]], TIW[l, j])
EQ28[...] = TIKT == gp.Sum(gp.Domain(k, j).where[KDO[k, j]], TIK[k, j])
EQ29[...] = TIPT == gp.Sum(j, TIP[j])
EQ30[...] = TPRCTS == TICT + TIMT + TIXT
EQ31[...] = TICT == gp.Sum(i, TIC[i])
EQ32[...] = TIMT == gp.Sum(i.where[IMO[i]], TIM[i])
EQ33[...] = TIXT == gp.Sum(i.where[EXDO[i]], TIX[i])
EQ34[...] = YGTR == gp.Sum(agng, TR[gvt, agng])
# MODIFICATION ASD (08/11/2026, demande de l'utilisateur) : l'ASD n'est pas
# imposable. L'impôt sur le revenu porte sur YH(h) - ASD(h) au lieu de YH(h).
# En base ASD = 0 : la calibration (ttdh1O = TDHO / YHO) est inchangée.
EQ35[h] = TDH[h] == PIXCON ** eta * ttdh0[h] + ttdh1[h] * (YH[h] - ASD[h])
EQ36[f] = TDF[f] == PIXCON ** eta * ttdf0[f] + ttdf1[f] * YFK[f]
EQ37[l, j].where[LDO[l, j]] = TIW[l, j] == ttiw[l, j] * W[l] * LD[l, j]
EQ38[k, j].where[KDO[k, j]] = TIK[k, j] == ttik[k, j] * R[k, j] * KD[k, j]
EQ39[j] = TIP[j] == ttip[j] * PP[j] * XST[j]
EQ40[i] = TIC[i] == ttic[i] * (
    ((PL[i] + gp.Sum(ij, PC[ij] * tmrg[ij, i])) * DD[i]).where[DDO[i]]
    + (((1 + ttim[i]) * e * PWM[i] + gp.Sum(ij, PC[ij] * tmrg[ij, i])) * IM[i]).where[IMO[i]])
EQ41[i].where[IMO[i]] = TIM[i] == ttim[i] * e * PWM[i] * IM[i]
EQ42[i].where[EXDO[i]] = (
    TIX[i] == ttix[i] * (PE[i] + gp.Sum(ij, PC[ij] * tmrg_X[ij, i])) * EXD[i])
EQ43[...] = SG == YG - gp.Sum(agng, TR[agng, gvt]) - G
EQ44[...] = YROW == (
    e * gp.Sum(i.where[IMO[i]], PWM[i] * IM[i])
    + gp.Sum(k, lambda_RK[row, k] * gp.Sum(j.where[KDO[k, j]], R[k, j] * KD[k, j]))
    + gp.Sum(agd, TR[row, agd]))
EQ45[...] = SROW == (YROW - gp.Sum(i.where[EXDO[i]], PE_FOB[i] * EXD[i])
                     - gp.Sum(agd, TR[agd, row]))
EQ46[...] = SROW == -CAB
EQ47[agng, h] = TR[agng, h] == lambda_TR[agng, h] * YDH[h]
# MODIFICATION ASD (08/11/2026, demande de l'utilisateur) : l'ASD n'est pas
# soumise aux versements des ménages à l'État, qui portent sur YH(h) - ASD(h).
# En base ASD = 0 : la calibration (tr1O = TRO(gvt,h) / YHO) est inchangée.
EQ48[h] = TR[gvt, h] == PIXCON ** eta * tr0[h] + tr1[h] * (YH[h] - ASD[h])
EQ49[ag, f] = TR[ag, f] == lambda_TR[ag, f] * YDF[f]
# MODIFIÉ (ASD). Équation d'origine : TR(agng,gvt) = PIXCON**eta * TRO(agng,gvt).
# Pour un ménage, l'État verse en plus l'ASD : TR(h,gvt) = PIXCON**eta*TRO(h,gvt) + ASD(h).
# Le terme gp.Sum(h.where[h.sameAs(agng)], ASD[h]) vaut ASD(agng) si agng est un
# ménage et 0 sinon (GAMS : SUM(h$SAMEAS(h,agng), ASD(h))) : les autres agents non
# publics (firm, row) gardent exactement l'équation d'origine.
# L'ASD passe ensuite par TR dans YHTR (EQ13), donc YH, TDH, YDH et CTH, et dans les
# dépenses de l'État (EQ43 : SG = YG - somme des TR(agng,gvt) - G).
EQ50[agng] = TR[agng, gvt] == (PIXCON ** eta * TRO[agng, gvt]
                               + gp.Sum(h.where[h.sameAs(agng)], ASD[h]))
EQ51[agd] = TR[agd, row] == PIXCON ** eta * TRO[agd, row]
EQ52[i, h] = PC[i] * C[i, h] == (
    PC[i] * CMIN[i, h] + gamma_LES[i, h] * (CTH[h] - gp.Sum(ij, PC[ij] * CMIN[ij, h])))
EQ53[...] = GFCF == IT - gp.Sum(i, PC[i] * VSTK[i])
EQ54[i] = PC[i] * INV[i] == gamma_INV[i] * GFCF
EQ55[i] = PC[i] * CG[i] == gamma_GVT[i] * G
EQ56[i] = DIT[i] == gp.Sum(j, DI[i, j])
EQ57[i] = MRGN[i] == (gp.Sum(ij.where[DDO[ij]], tmrg[i, ij] * DD[ij])
                      + gp.Sum(ij.where[IMO[ij]], tmrg[i, ij] * IM[ij])
                      + gp.Sum(ij.where[EXDO[ij]], tmrg_X[i, ij] * EXD[ij]))
EQ58[j] = XST[j] == B_XT[j] * gp.Sum(
    i.where[XSO[j, i]], beta_XT[j, i] * XS[j, i] ** rho_XT[j]) ** (1 / rho_XT[j])
EQ59[j, i].where[XSO[j, i] & (XSO[j, i] != XSTO[j])] = (
    XS[j, i] == XST[j] / B_XT[j] ** (1 + sigma_XT[j])
    * (P[j, i] / (beta_XT[j, i] * PT[j])) ** sigma_XT[j])
EQ60[j, i].where[XSO[j, i]] = XS[j, i] == B_X[j, i] * (
    (beta_X[j, i] * EX[j, i] ** rho_X[j, i]).where[EXO[j, i]]
    + ((1 - beta_X[j, i]) * DS[j, i] ** rho_X[j, i]).where[DSO[j, i]]
) ** (1 / rho_X[j, i])
EQ61[j, i].where[EXO[j, i] & DSO[j, i]] = (
    EX[j, i] == (((1 - beta_X[j, i]) / beta_X[j, i]) * (PE[i] / PL[i])) ** sigma_X[j, i]
    * DS[j, i])
EQ62[i].where[EXDO[i]] = EXD[i] == EXDO[i] * (e * PWX[i] / PE_FOB[i]) ** sigma_XD[i]
EQ63[i] = Q[i] == B_M[i] * (
    (beta_M[i] * IM[i] ** (-rho_M[i])).where[IMO[i]]
    + ((1 - beta_M[i]) * DD[i] ** (-rho_M[i])).where[DDO[i]]
) ** (-1 / rho_M[i])
EQ64[i].where[IMO[i] & DDO[i]] = (
    IM[i] == ((beta_M[i] / (1 - beta_M[i])) * (PD[i] / PM[i])) ** sigma_M[i] * DD[i])
EQ65[j] = PP[j] * XST[j] == PVA[j] * VA[j] + PCI[j] * CI[j]
EQ66[j] = PT[j] == (1 + ttip[j]) * PP[j]
EQ67[j] = PCI[j] * CI[j] == gp.Sum(i, PC[i] * DI[i, j])
EQ68[j] = PVA[j] * VA[j] == ((WC[j] * LDC[j]).where[LDCO[j]]
                            + (RC[j] * KDC[j]).where[KDCO[j]])
EQ70[l, j] = WTI[l, j] == W[l] * (1 + ttiw[l, j])
EQ72[k, j].where[KDO[k, j]] = RTI[k, j] == R[k, j] * (1 + ttik[k, j])
EQ73[k, j].where[kmob & KDO[k, j]] = R[k, j] == RK[k]
EQ74[j, i].where[XSO[j, i] == XSTO[j]] = P[j, i] == PT[j]
EQ75[j, i].where[XSO[j, i]] = P[j, i] * XS[j, i] == (
    (PE[i] * EX[j, i]).where[EXO[j, i]] + (PL[i] * DS[j, i]).where[DSO[j, i]])
EQ76[i].where[EXDO[i]] = (
    PE_FOB[i] == (1 + ttix[i]) * (PE[i] + gp.Sum(ij, PC[ij] * tmrg_X[ij, i])))
EQ77[i].where[DDO[i]] = (
    PD[i] == (1 + ttic[i]) * (PL[i] + gp.Sum(ij, PC[ij] * tmrg[ij, i])))
EQ78[i].where[IMO[i]] = PM[i] == (1 + ttic[i]) * (
    (1 + ttim[i]) * e * PWM[i] + gp.Sum(ij, PC[ij] * tmrg[ij, i]))
EQ79[i] = PC[i] * Q[i] == (PM[i] * IM[i]).where[IMO[i]] + (PD[i] * DD[i]).where[DDO[i]]
EQ80[...] = PIXGDP == (
    gp.Sum(j, ((PVA[j] * VA[j] + TIP[j]) / VA[j]) * VAO[j])
    / gp.Sum(j, ((PVAO[j] * VAO[j] + TIPO[j]) / VAO[j]) * VAO[j])
    * gp.Sum(j, ((PVA[j] * VA[j] + TIP[j]) / VA[j]) * VA[j])
    / gp.Sum(j, ((PVAO[j] * VAO[j] + TIPO[j]) / VAO[j]) * VA[j])) ** 0.5
EQ81[...] = PIXCON == (gp.Sum(i, PC[i] * gp.Sum(h, CO[i, h]))
                       / gp.Sum(i, PCO[i] * gp.Sum(h, CO[i, h])))
EQ82[...] = PIXINV == gp.Product(i.where[gamma_INV[i]], (PC[i] / PCO[i]) ** gamma_INV[i])
EQ83[...] = PIXGVT == gp.Product(i.where[gamma_GVT[i]], (PC[i] / PCO[i]) ** gamma_GVT[i])
EQ84[i1] = Q[i1] == (gp.Sum(h, C[i1, h]) + CG[i1] + INV[i1] + VSTK[i1] + DIT[i1]
                     + MRGN[i1])
EQ85[l] = LS[l] == gp.Sum(j.where[LDO[l, j]], LD[l, j])
EQ86[k] = KS[k] == gp.Sum(j.where[KDO[k, j]], KD[k, j])
EQ87[...] = IT == gp.Sum(h, SH[h]) + gp.Sum(f, SF[f]) + SG + SROW
EQ88[i].where[DDO[i]] = gp.Sum(j.where[DSO[j, i]], DS[j, i]) == DD[i]
EQ89[i].where[EXDO[i]] = gp.Sum(j.where[EXO[j, i]], EX[j, i]) == EXD[i]
EQ90[...] = GDP_BP == gp.Sum(j, PVA[j] * VA[j]) + TIPT
EQ91[...] = GDP_MP == GDP_BP + TPRCTS
EQ92[...] = GDP_IB == (gp.Sum(gp.Domain(l, j).where[LDO[l, j]], W[l] * LD[l, j])
                       + gp.Sum(gp.Domain(k, j).where[KDO[k, j]], R[k, j] * KD[k, j])
                       + TPRODN + TPRCTS)
EQ93[...] = GDP_FD == (gp.Sum(i, PC[i] * (gp.Sum(h, C[i, h]) + CG[i] + INV[i] + VSTK[i]))
                       + gp.Sum(i.where[EXDO[i]], PE_FOB[i] * EXD[i])
                       - gp.Sum(i.where[IMO[i]], PWM[i] * e * IM[i]))
EQ94[h] = CTH_REAL[h] == CTH[h] / PIXCON
EQ95[...] = G_REAL == G / PIXGVT
EQ96[...] = GDP_BP_REAL == GDP_BP / PIXGDP
EQ97[...] = GDP_MP_REAL == GDP_MP / PIXCON
EQ98[...] = GFCF_REAL == GFCF / PIXINV
WALRAS[...] = LEON == (Q[i_walras] - gp.Sum(h, C[i_walras, h]) - CG[i_walras]
                       - INV[i_walras] - VSTK[i_walras] - DIT[i_walras]
                       - MRGN[i_walras])
# AJOUT ASD : chaque ménage reçoit la part part(h) de l'ASD totale
EQASD[h] = ASD[h] == part[h] * ASDT


# ===========================================================================
# * 6 Numerical resolution
# ===========================================================================
# **6.1 Variables initialisation
def initialiser_variables():
    """Section 6.1 : niveaux initiaux = valeurs de base (réutilisable entre
    deux simulations)."""
    C.l[i, h] = CO[i, h]
    CG.l[i] = CGO[i]
    CI.l[j] = CIO[j]
    CMIN.l[i, h] = CMINO[i, h]
    DD.l[i] = DDO[i]
    DI.l[i, j] = DIO[i, j]
    DIT.l[i] = DITO[i]
    DS.l[j, i] = DSO[j, i]
    EX.l[j, i] = EXO[j, i]
    EXD.l[i] = EXDO[i]
    IM.l[i] = IMO[i]
    INV.l[i] = INVO[i]
    KD.l[k, j] = KDO[k, j]
    KDC.l[j] = KDCO[j]
    KS.l[k] = KSO[k]
    LD.l[l, j] = LDO[l, j]
    LDC.l[j] = LDCO[j]
    LS.l[l] = LSO[l]
    MRGN.l[i] = MRGNO[i]
    Q.l[i] = QO[i]
    VA.l[j] = VAO[j]
    VSTK.l[i] = VSTKO[i]
    XS.l[j, i] = XSO[j, i]
    XST.l[j] = XSTO[j]
    e.l[...] = eO
    P.l[j, i] = PO[j, i]
    PC.l[i] = PCO[i]
    PCI.l[j] = PCIO[j]
    PD.l[i] = PDO[i]
    PE.l[i] = PEO[i]
    PE_FOB.l[i] = PE_FOBO[i]
    PIXCON.l[...] = PIXCONO
    PIXGDP.l[...] = PIXGDPO
    PIXGVT.l[...] = PIXGVTO
    PIXINV.l[...] = PIXINVO
    PL.l[i] = PLO[i]
    PM.l[i] = PMO[i]
    PP.l[j] = PPO[j]
    PT.l[j] = PTO[j]
    PVA.l[j] = PVAO[j]
    PWM.l[i] = PWMO[i]
    PWX.l[i] = PWXO[i]
    R.l[k, j] = RO[k, j]
    RC.l[j] = RCO[j]
    RK.l[k] = RKO[k]
    RTI.l[k, j] = RTIO[k, j]
    W.l[l] = WO[l]
    WC.l[j] = WCO[j]
    WTI.l[l, j] = WTIO[l, j]
    CAB.l[...] = CABO
    CTH.l[h] = CTHO[h]
    G.l[...] = GO
    GDP_BP.l[...] = GDP_BPO
    GDP_FD.l[...] = GDP_FDO
    GDP_IB.l[...] = GDP_IBO
    GDP_MP.l[...] = GDP_MPO
    GFCF.l[...] = GFCFO
    IT.l[...] = ITO
    SF.l[f] = SFO[f]
    SG.l[...] = SGO
    SH.l[h] = SHO[h]
    SROW.l[...] = SROWO
    TDF.l[f] = TDFO[f]
    TDFT.l[...] = TDFTO
    TDH.l[h] = TDHO[h]
    TDHT.l[...] = TDHTO
    TIC.l[i] = TICO[i]
    TICT.l[...] = TICTO
    TIK.l[k, j] = TIKO[k, j]
    TIKT.l[...] = TIKTO
    TIM.l[i] = TIMO[i]
    TIMT.l[...] = TIMTO
    TIP.l[j] = TIPO[j]
    TIPT.l[...] = TIPTO
    TIW.l[l, j] = TIWO[l, j]
    TIWT.l[...] = TIWTO
    TIX.l[i] = TIXO[i]
    TIXT.l[...] = TIXTO
    TPRCTS.l[...] = TPRCTSO
    TPRODN.l[...] = TPRODNO
    TR.l[ag, agj] = TRO[ag, agj]
    YDF.l[f] = YDFO[f]
    YDH.l[h] = YDHO[h]
    YF.l[f] = YFO[f]
    YFK.l[f] = YFKO[f]
    YFTR.l[f] = YFTRO[f]
    YG.l[...] = YGO
    YGK.l[...] = YGKO
    YGTR.l[...] = YGTRO
    YH.l[h] = YHO[h]
    YHK.l[h] = YHKO[h]
    YHL.l[h] = YHLO[h]
    YHTR.l[h] = YHTRO[h]
    YROW.l[...] = YROWO
    CTH_REAL.l[h] = CTH_REALO[h]
    G_REAL.l[...] = G_REALO
    GDP_BP_REAL.l[...] = GDP_BP_REALO
    GDP_MP_REAL.l[...] = GDP_MP_REALO
    GFCF_REAL.l[...] = GFCF_REALO
    sh0.l[h] = sh0O[h]
    sh1.l[h] = sh1O[h]
    tr0.l[h] = tr0O[h]
    tr1.l[h] = tr1O[h]
    ttdf0.l[f] = ttdf0O[f]
    ttdf1.l[f] = ttdf1O[f]
    ttdh0.l[h] = ttdh0O[h]
    ttdh1.l[h] = ttdh1O[h]
    ttic.l[i] = tticO[i]
    ttik.l[k, j] = ttikO[k, j]
    ttim.l[i] = ttimO[i]
    ttip.l[j] = ttipO[j]
    ttiw.l[l, j] = ttiwO[l, j]
    ttix.l[i] = ttixO[i]
    LEON.l[...] = 0
    # AJOUT ASD : pas d'ASD dans l'équilibre de base
    ASDT.l[...] = 0
    ASD.l[h] = 0
    kmob[...] = CONFIG["kmob"]
    KD.fx[k, j].where[kmob == 0] = KDO[k, j]
    KS.fx[k].where[kmob] = KSO[k]


# ** 6.2 Closures
def fermetures():
    """Section 6.2 : variables exogènes fixées à leur valeur de base."""
    e.fx[...] = 1
    CAB.fx[...] = CABO
    CMIN.fx[i, h] = CMINO[i, h]
    G.fx[...] = GO
    LS.fx[l] = LSO[l]
    PWM.fx[i] = PWMO[i]
    PWX.fx[i] = PWXO[i]
    VSTK.fx[i] = VSTKO[i]
    sh0.fx[h] = sh0O[h]
    sh1.fx[h] = sh1O[h]
    tr0.fx[h] = tr0O[h]
    tr1.fx[h] = tr1O[h]
    ttdf0.fx[f] = ttdf0O[f]
    ttdf1.fx[f] = ttdf1O[f]
    ttdh0.fx[h] = ttdh0O[h]
    ttdh1.fx[h] = ttdh1O[h]
    ttic.fx[i] = tticO[i]
    ttik.fx[k, j] = ttikO[k, j]
    ttim.fx[i] = ttimO[i]
    ttip.fx[j] = ttipO[j]
    ttiw.fx[l, j] = ttiwO[l, j]
    ttix.fx[i] = ttixO[i]
    # AJOUT ASD : fermeture de base, ASD totale nulle. Avec hold_fixed_variables,
    # ASDT fixé est une constante : +5 variables ASD(h), +5 équations EQASD(h),
    # le système reste carré. Pour un recyclage à budget neutre, un scénario
    # fixe SG à SGO et libère ASDT (échange de fermeture, toujours carré).
    ASDT.fx[...] = 0


initialiser_variables()
fermetures()


# ** 6.3 Simulations
# MODIFIÉ (projet MEGC) : le choc d'exemple de la prof (G.fx = GO*1.2, hausse de
# 20 % des dépenses publiques) est supprimé ; il n'est appliqué dans aucun
# scénario. Le choc par défaut est le scénario central S4 (partie E) :
# suppression de la subvention au butane et ASD ciblée sur HR40 et HU40, à
# budget neutre. simulations.py réutilise choc_butane(), parts_asd() et
# recyclage_asd() pour tous les scénarios et variantes.
def choc_butane(prix_cible=None):
    """Choc sur ttic('but'), taux NET sur l'assiette (coût d'importation + marges) :
    ttic = t - s, avec (feuille Butane du classeur MCS2023_finale_BUT_U99.xlsx)
      s = -tticO('but') * 16737 / 14325.977      taux de subvention (> 0), C14 / C43
      t = -tticO('but') * 2411.023 / 14325.977   taux des autres taxes (> 0), C42 / C43
    prix_cible = None : suppression totale de la subvention : ttic = tticO + s = t ;
    prix_cible = P1 (DH la bonbonne de 12 kg, base 40 DH, Butane!C8) :
      ttic = (1 + tticO) * P1 / 40 - 1, toute la hausse étant imputée à la subvention.
    Après résolution : subvention payée = s' * assiette et autres taxes = t * assiette,
    avec s' = t - ttic.l('but') et assiette = TIC.l('but') / ttic.l('but')."""
    subvention, taxe_nette, prix_base = 16737.0, 14325.977048384986, 40.0
    if prix_cible is None:
        ttic.fx["but"] = tticO["but"] * (1 - subvention / taxe_nette)
    else:
        ttic.fx["but"] = (1 + tticO["but"]) * prix_cible / prix_base - 1


def parts_asd(beneficiaires):
    """part(h) proportionnelle au nombre de ménages des groupes bénéficiaires
    (chaque ménage aidé reçoit le même montant) ; 0 pour les autres et isbl.
    Effectifs : donnees.effectifs_menages (RGPH 2024 x ENNVM 2014)."""
    nb = donnees.effectifs_menages(RACINE / CONFIG["fichier_effectifs"])["effectif_2024"]
    total = sum(nb[b] for b in beneficiaires)
    return {a: (float(nb[a]) / total if a in beneficiaires else 0.0) for a in ens["H"]}


def recyclage_asd(parts):
    """Fermeture à budget neutre : l'épargne publique reste à son niveau de base
    (SG.fx = SGO) et l'ASD totale ASDT devient endogène, répartie selon part(h).
    Échange de fermeture SG <-> ASDT : le système reste carré."""
    part[h] = 0
    part.setRecords([(a, p) for a, p in parts.items() if p > 0])
    SG.fx[...] = SGO
    ASDT.lo[...] = gp.SpecialValues.NEGINF
    ASDT.up[...] = gp.SpecialValues.POSINF


def simulation():
    """Choc par défaut (section 6.3) : scénario central S4."""
    # *  25% decrease of the indirect tax rates on all commodities
    # ttix.fx[i] = ttixO[i] * 0.75
    # *  20% increase of public expenditures (exemple de la prof, NON appliqué)
    # G.fx[...] = GO * 1.2
    choc_butane()
    recyclage_asd(parts_asd(["hr40", "hu40"]))


# ** 6.4 Resolution
# OPTION NLP = conopt3 : sans effet sur un modèle CNS (et CONOPT3 n'existe
# plus) ; le solveur CNS est choisi dans CONFIG["solveur"].
PEP11 = gp.Model(m, "PEP11", problem="CNS", equations=m.getEquations(),
                 description="Standard PEP static model version 2_1")


def resoudre(listing=None):
    """SOLVE PEP11 USING CNS, avec PEP11.HOLDFIXED=1 et option limrow=10000.
    listing : chemin du fichier .lst à écrire (None : pas de listing)."""
    options = gp.Options(hold_fixed_variables=True,      # PEP11.HOLDFIXED = 1
                         equation_listing_limit=10000,   # option limrow = 10000
                         listing_file=str(listing) if listing else None)
    PEP11.solve(solver=CONFIG["solveur"], options=options)
    return PEP11.status


# ---------------------------------------------------------------------------
# Résultats
# ---------------------------------------------------------------------------
def niveaux():
    """Niveaux de toutes les variables : DataFrame [Variable, Indices, Niveau]."""
    morceaux = []
    for var in m.getVariables():
        rec = var.records
        if rec is None or rec.empty:
            continue
        dims = list(rec.columns[:var.dimension])
        if dims:
            # Tri dans l'ordre des éléments de chaque ensemble (ordre de la MCS)
            rang = {c: {x: n for n, x in enumerate(d.records.iloc[:, 0])}
                    for c, d in zip(dims, var.domain)}
            rec = rec.sort_values(dims, key=lambda col: col.astype(str).map(rang[col.name]))
        indices = rec[dims].astype(str).agg(".".join, axis=1) if dims else ""
        morceaux.append(pd.DataFrame({"Variable": var.name, "Indices": indices,
                                      "Niveau": rec["level"].to_numpy()}))
    return pd.concat(morceaux, ignore_index=True)


def bilan_resolution(etape):
    """AJOUT (partie E) : informations utiles du listing GAMS, reportées dans
    Excel : statut, taille, itérations, résidu maximal des équations, LEON
    (absolu et relatif au marché du produit de Walras)."""
    residu, ou = 0.0, "-"
    for eq in m.getEquations():
        rec = eq.records
        if rec is None or rec.empty:
            continue
        r = (rec["level"] - rec["lower"]).abs()
        k = int(r.values.argmax())
        if r.iloc[k] > residu:
            residu, ou = float(r.iloc[k]), f"{eq.name}({','.join(map(str, rec.iloc[k, :eq.dimension]))})"
    leon = LEON.toValue()
    q = float(Q.records.set_index(Q.records.columns[0]).loc[i_walras, "level"])
    return {"Étape": etape, "Statut": PEP11.status.name, "Équations": int(PEP11.num_equations),
            "Variables": int(PEP11.num_variables), "Itérations": int(PEP11.num_iterations),
            "Résidu max": residu, "Équation du résidu max": ou, "LEON": leon,
            "LEON relatif": abs(leon) / q}


def ecrire_resultats(base, sim, chemin, controles=None):
    """resultats.xlsx : niveau de base, niveau simulé et variation en %.
    MODIFIÉ (partie E) : feuille Controles (bilan_resolution) en plus."""
    # Jointure à gauche : garde l'ordre des éléments de la MCS (agr, food...)
    res = base.merge(sim, on=["Variable", "Indices"], how="left",
                     suffixes=(" base", " simulé")).fillna({"Niveau simulé": 0.0})
    res = res.rename(columns={"Niveau base": "Base", "Niveau simulé": "Simulation"})
    with np.errstate(divide="ignore", invalid="ignore"):
        res["Variation (%)"] = np.where(res["Base"] != 0,
                                        100 * (res["Simulation"] / res["Base"] - 1),
                                        np.nan)
    ordre = {v.name: n for n, v in enumerate(m.getVariables())}
    res = res.sort_values("Variable", key=lambda s: s.map(ordre), kind="stable")
    with pd.ExcelWriter(chemin, engine="openpyxl") as xl:
        res.to_excel(xl, sheet_name="resultats", index=False)
        feuille = xl.sheets["resultats"]
        feuille.freeze_panes = "A2"
        feuille.auto_filter.ref = feuille.dimensions
        for col, largeur in zip("ABCDE", (14, 18, 16, 16, 14)):
            feuille.column_dimensions[col].width = largeur
        for ligne in feuille.iter_rows(min_row=2, min_col=3, max_col=5):
            for cellule in ligne:
                cellule.number_format = "0.000000" if cellule.column < 5 else "0.0000"
        if controles is not None:
            pd.DataFrame(controles).to_excel(xl, sheet_name="Controles", index=False)
            xl.sheets["Controles"].column_dimensions["A"].width = 22
            xl.sheets["Controles"].column_dimensions["G"].width = 24
    return res


if __name__ == "__main__":
    # Calibration : résolution sans choc, la solution doit reproduire la MCS.
    # Listing GAMS seulement si CONFIG["fichier_lst"] est renseigné (débogage).
    statut = resoudre(RACINE / CONFIG["fichier_lst"] if CONFIG["fichier_lst"] else None)
    controles = [bilan_resolution("Calibration (S0)")]
    print(f"Calibration : {statut.name}, LEON = {LEON.toValue():.2e}, "
          f"{PEP11.num_equations:.0f} équations, {PEP11.num_variables:.0f} variables")
    base = niveaux()

    # Simulation : choc par défaut de la section 6.3 (S4), à partir de la base
    simulation()
    statut = resoudre()
    controles.append(bilan_resolution("Simulation (S4)"))
    print(f"Simulation  : {statut.name}, LEON = {LEON.toValue():.2e}")
    sim = niveaux()

    ecrire_resultats(base, sim, RACINE / CONFIG["fichier_resultats"], controles)
    print(f"Écrit : {CONFIG['fichier_resultats']} (feuilles resultats et Controles)")
