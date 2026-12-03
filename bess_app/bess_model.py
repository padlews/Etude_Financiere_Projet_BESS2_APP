"""
Moteur de calcul financier pour un projet BESS (Battery Energy Storage System) stand-alone.

Ce module reproduit fidèlement la logique du modèle Excel de référence
(« Tilt _ Exemple de business Plan - Stand-Alone - Copie.xlsx »), à savoir :
  - dégradation annuelle de l'énergie / DoD / rendement (RTE) / disponibilité,
  - décote de marché MECAPA en fonction du stock équivalent (coefficient de stock / coefficient filière),
  - coûts TURPE (BT/HTA, part fixe + part variable) indexés,
  - revenus de marché MECAPA / Trading (DA-ID-MA) / Services Système (SSY),
  - coûts O&M, auxiliaires, pertes électriques, assurance, frais d'agrégation Tilt.

Deux autres agrégateurs peuvent être sélectionnés, à partir de leurs propres prévisionnels :
  - Symphonics (modèle BERLAND, scénario central, établi en BT), voir _symphonics_market() ;
  - Bohr Energie, options A et B (étude 1 MW / 2 MWh, scénario médian, établie en HTA), voir _bohr_market().

Deux écarts volontaires et documentés par rapport au fichier source sont appliqués
(cf. ANNEXE_NOTES) :
  1. Le TURPE est actif uniquement pendant la période d'exploitation (le fichier Excel
     source laissait le TURPE se poursuivre plusieurs années après la fin d'exploitation
     par effet de bord d'une formule non bornée).
  2. Le poste "Autres coûts" est correctement borné à la période d'exploitation (le fichier
     source référençait par erreur une cellule vide, ce qui annulait toujours ce poste).

Le module ajoute la brique absente du fichier Excel : le financement (fonds propres /
dette bancaire), le service de la dette et les indicateurs de rentabilité côté investisseur
(TRI actionnaire, VAN actionnaire, DSCR, payback, MOIC).
"""

from __future__ import annotations

import copy
from dataclasses import dataclass, field

import numpy as np
import numpy_financial as npf
import pandas as pd

# ---------------------------------------------------------------------------
# Données par défaut extraites du fichier Excel de référence
# (feuille "BP FTM - 2h 1,5 cycles", scénario 2h / 1,5 cycle par jour)
# ---------------------------------------------------------------------------

CALENDAR_YEARS = list(range(2026, 2051))

# Indexation TURPE cumulée (multiplicateur appliqué à la part fixe du TURPE)
DEFAULT_TURPE_INDEX = [
    1, 1, 1.021151434642245, 1.0447571938363003, 1.0709496097153959, 1.09987146150923,
    1.1316766184727554, 1.1665307332237405, 1.1912252320501329, 1.2190453284042717,
    1.250100807408142, 1.2845157443973987, 1.3224287716725778, 1.3639934459038348,
    1.4093787118659824, 1.4587694596267418, 1.512367173558738, 1.570390672637403,
    1.628207841642726, 1.6855762341451073, 1.742520114693817, 1.7990620295515212,
    1.8552229561483249, 1.9110224372033722, 1.966478701318279,
]

DEFAULT_TURPE_BT_FIXED = [
    15.127, 15.0306, 15.0065, 14.9824, 14.97517, 14.96794, 14.96071, 14.95348, 14.94625,
    14.93902, 15.0306, 15.0306, 15.0306, 15.0306, 15.0306, 15.0306, 15.0306, 15.0306,
    15.0306, 15.0306, 15.0306, 15.0306, 15.0306, 15.0306, 15.0306,
]
DEFAULT_TURPE_BT_VAR = [
    22.61, 29.248, 30.9075, 32.567, 33.06485, 33.5627, 34.06055, 34.5584, 35.05625,
    35.5541, 29.248, 29.248, 29.248, 29.248, 29.248, 29.248, 29.248, 29.248, 29.248,
    29.248, 29.248, 29.248, 29.248, 29.248, 29.248,
]
DEFAULT_TURPE_HTA_FIXED = [
    13.0652, 13.0439, 13.038575, 13.03325, 13.0316525, 13.030055, 13.0284575, 13.02686,
    13.0252625, 13.023665, 13.0439, 13.0439, 13.0439, 13.0439, 13.0439, 13.0439, 13.0439,
    13.0439, 13.0439, 13.0439, 13.0439, 13.0439, 13.0439, 13.0439, 13.0439,
]
DEFAULT_TURPE_HTA_VAR = [
    21.504, 20.756, 20.569, 20.382, 20.3259, 20.2698, 20.2137, 20.1576, 20.1015, 20.0454,
    20.756, 20.756, 20.756, 20.756, 20.756, 20.756, 20.756, 20.756, 20.756, 20.756,
    20.756, 20.756, 20.756, 20.756, 20.756,
]

# Revenus de marché nets de SoC (k€/MW/an) - hypothèses fournies/validées par l'agrégateur TILT
# Source déclarée dans le fichier : Clean Horizon, S1 2026
DEFAULT_MECAPA = [
    10, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30, 30,
    30, 30, 30, 30,
]
DEFAULT_TRADING = [
    0, 44.244, 97.802, 113.78, 104.586, 105.889, 108.21, 109.869, 101.204, 106.858,
    90.222, 75.106, 74.321, 74.266, 76.723, 76.766, 72.013, 68.839, 72.965, 72.965,
    72.965, 72.965, 72.965, 72.965, 72.965,
]
DEFAULT_SSY = [
    335, 149.407, 61.044, 34.9, 28.852, 22.323, 28.657, 28.42, 25.955, 29.101, 26.906,
    21.13, 14.866, 15.392, 15.965, 15.835, 14.305, 13.229, 12.994, 12.994, 12.994,
    12.994, 12.994, 12.994, 12.994,
]

# Dégradation annuelle (indexée par année d'exploitation depuis la COD, 1 = 1ère année)
DEFAULT_OP_YEARS = list(range(1, 16))
DEFAULT_ENERGY_DEGRADATION = [1, 0.98, 0.95, 0.93, 0.9, 0.88, 0.85, 0.83, 0.8, 0.78, 0.75, 0.73, 0.7, 0.68, 0.65]
DEFAULT_DEGRADATION_RATE = 0.025  # perte annuelle moyenne de la courbe TILT ci-dessus
DEFAULT_DOD = [0.95, 0.94, 0.94, 0.94, 0.94, 0.94, 0.94, 0.94, 0.94, 0.94, 0.94, 0.93, 0.93, 0.93, 0.93]
DEFAULT_RTE = [
    0.88, 0.8775, 0.875, 0.8725, 0.87, 0.8675, 0.865, 0.8625, 0.86, 0.8575, 0.855, 0.8525,
    0.85, 0.8475, 0.845,
]
DEFAULT_AVAILABILITY = [0.98] * 15

# Table de décote de marché MECAPA en fonction du stock équivalent (h)
DEFAULT_STOCK_H = [1, 2, 3, 4, 5, 6]
DEFAULT_COEF_STOCK = [0.35, 0.58, 0.75, 0.86, 0.97, 1.0]
DEFAULT_COEF_FILIERE = [0.45, 0.45, 0.45, 0.45, 0.45, 0.45]

REPAYMENT_MODES = ["Annuité constante", "Amortissement linéaire", "In fine (bullet)"]

# ---------------------------------------------------------------------------
# Agrégateur Symphonics : prévisionnel 2027-2041, batterie 2h, scénario central
# ---------------------------------------------------------------------------
AGGREGATORS = ["TILT", "Symphonics", "Bohr Energie B", "Bohr Energie A"]
AGGREGATOR_LABELS = {
    "Bohr Energie B": "Bohr Energie - Option B (risque faible)",
    "Bohr Energie A": "Bohr Energie - Option A (risque plus élevé)",
}

SYMPHONICS_YEARS = list(range(2027, 2042))
# Revenus de marché bruts, avant coût de recharge (k€/MW/an), hors dégradation
SYMPHONICS_REVENUE = [
    216.06, 192.44, 198.7, 208.27, 210.75, 210.36, 202.97, 198.07, 199.32, 189.3, 169.08,
    166.68, 179.09, 175.45, 171.18,
]
# Achat de l'électricité de recharge (k€/MW/an)
SYMPHONICS_RECHARGE = [
    29.26, 35.71, 38.49, 45.08, 45.32, 46.57, 44.23, 41.75, 41.45, 40.19, 37.3, 36.67, 38.11,
    36.6, 34.79,
]
# TURPE BT, parts fixe et variable + CTA (k€/MW/an)
SYMPHONICS_TURPE_BT = [37, 42, 44, 47, 49, 49, 49, 50, 51, 50, 48, 48, 51, 51, 52]
SYMPHONICS_REFERENCE_H = 2.0  # durée de stockage pour laquelle les courbes sont établies

# Agrégateur Bohr Energie : étude d'octobre 2026, 1 MW / 2 MWh en HTA, scénario médian (k€/MW/an).
# Disponibilité de 98 % et vieillissement de 2 %/an déjà compris.
BOHR_YEARS = list(range(2027, 2037))
BOHR_MECAPA = [4.8, 4.2, 3.6, 3.0, 2.6, 2.6, 2.6, 2.5, 2.5, 2.6]
BOHR_TRADING = [48.9, 45.9, 43.8, 41.8, 41.1, 39.9, 38.7, 37.6, 36.3, 35.1]
BOHR_SSY = [249.9, 179.0, 148.9, 118.9, 102.5, 102.2, 102.0, 101.8, 101.5, 101.3]
BOHR_TURPE_HTA = [34.3, 34.9, 35.6, 36.3, 37.0, 37.7, 38.5, 39.3, 40.0, 40.8]
# Option B : revenu de marché minimum garanti (30 % du scénario bas)
BOHR_FLOOR = [64.5, 40.1, 36.7, 33.4, 30.0, 29.7, 29.4, 29.0, 28.7, 28.4]
BOHR_AVAILABILITY = 0.98
BOHR_MIN_POWER_MW = 1.0  # pas minimal des réserves RTE

FEES_BASIS = {
    "TILT": "revenus bruts nets de TURPE variable",
    "Symphonics": "revenus bruts",
    "Bohr Energie B": "revenus de marché hors MECAPA",
    "Bohr Energie A": "revenus de marché hors MECAPA",
}
_BOHR_SOURCE = (
    "Étude de revenus Bohr Energie d'octobre 2026, scénario médian, batterie 1 MW / 2 MWh en HTA. "
    "Le TURPE BT est une estimation : TURPE HTA de Bohr x ratio BT/HTA de la grille TILT. "
)
MARKET_SOURCE = {
    "TILT": "Hypothèses fournies/validées par l'agrégateur TILT (source déclarée : Clean Horizon, S1 2026).",
    "Symphonics": (
        "Prévisionnel Symphonics du 09/11/2026, scénario central, batterie 2h en BT. "
        "Le TURPE HTA est une estimation : TURPE BT de Symphonics x ratio HTA/BT de la grille TILT."
    ),
    "Bohr Energie B": _BOHR_SOURCE + "Option B : frais de 20 %, avec un revenu de marché minimum garanti.",
    "Bohr Energie A": _BOHR_SOURCE + "Option A : frais de 10 %, sans minimum garanti.",
}

# Regroupement du tableau financier de synthèse par section (dates en colonnes)
FINANCIAL_SECTIONS = {
    "Échéancier emprunt": [
        "Tirage dette (k€)",
        "Intérêts dette (k€)",
        "Principal remboursé (k€)",
        "Service de la dette (k€)",
        "Solde de dette restant (k€)",
    ],
    "Revenus": [
        "Revenus MECAPA (k€)",
        "Revenus Trading (k€)",
        "Revenus SSY (k€)",
        "Revenus bruts (k€)",
    ],
    "Charges": [
        "CAPEX (k€)",
        "TURPE (k€)",
        "O&M (k€)",
        "Frais d'agrégation (k€)",
        "Auxiliaires & pertes (k€)",
        "Assurance (k€)",
        "Autres coûts (k€)",
        "Total coûts (k€)",
    ],
    "Résultat Financier": [
        "EBITDA (k€)",
        "Amortissement (k€)",
    ],
    "Cash flow & Trésorerie": [
        "IS Actionnaire (k€)",
        "Cash-flow Actionnaire (k€)",
        "Cash-flow Actionnaire cumulé (k€)",
    ],
}


# Libellés d'affichage pour le tableau financier (le mot « Actionnaire » est omis dans la
# section « Cash flow & Trésorerie » : dans cette perspective, seule la trésorerie actionnaire
# est présentée, la précision est donc redondante).
DISPLAY_LABEL_OVERRIDES = {
    "IS Actionnaire (k€)": "IS (k€)",
    "Cash-flow Actionnaire (k€)": "Cash-flow (k€)",
    "Cash-flow Actionnaire cumulé (k€)": "Cash-flow cumulé (k€)",
}


def financial_sections(aggregator: str) -> dict:
    """Sections du tableau financier, avec les postes propres à l'agrégateur retenu."""
    sections = {name: list(items) for name, items in FINANCIAL_SECTIONS.items()}
    if aggregator == "Symphonics":
        # Le prévisionnel Symphonics ne détaille pas les revenus par marché
        sections["Revenus"] = ["Revenus bruts (k€)"]
        charges = sections["Charges"]
        charges.insert(charges.index("TURPE (k€)"), "Recharge batterie (k€)")
    return sections


def revenue_series(aggregator: str) -> list[tuple[str, str]]:
    """(libellé, colonne) des revenus à représenter graphiquement."""
    if aggregator == "Symphonics":
        return [("Revenus de marché (tous marchés)", "Revenus bruts (k€)")]
    return [
        ("MECAPA", "Revenus MECAPA (k€)"),
        ("Trading (DA/ID/MA)", "Revenus Trading (k€)"),
        ("Services Système (SSY)", "Revenus SSY (k€)"),
    ]


def cost_series(aggregator: str) -> list[tuple[str, str]]:
    """(libellé, colonne) des coûts d'exploitation à représenter graphiquement."""
    series = [
        ("TURPE", "TURPE (k€)"),
        ("O&M", "O&M (k€)"),
        (f"Frais {aggregator}", "Frais d'agrégation (k€)"),
        ("Aux. & pertes", "Auxiliaires & pertes (k€)"),
        ("Assurance", "Assurance (k€)"),
        ("Autres coûts", "Autres coûts (k€)"),
    ]
    if aggregator == "Symphonics":
        series.append(("Recharge", "Recharge batterie (k€)"))
    return series


def build_section_table(df: pd.DataFrame, items: list[str]) -> pd.DataFrame:
    """Transpose une sélection de colonnes du tableau financier : postes en lignes, années en colonnes."""
    sub = df[items].T
    sub.columns = [str(y) for y in sub.columns]
    sub.index = [DISPLAY_LABEL_OVERRIDES.get(i, i) for i in sub.index]
    sub.index.name = "Poste"
    return sub


def default_curves_df() -> pd.DataFrame:
    return pd.DataFrame({
        "Année": CALENDAR_YEARS,
        "Indexation TURPE (coeff.)": DEFAULT_TURPE_INDEX,
        "TURPE BT fixe (k€/MW/an)": DEFAULT_TURPE_BT_FIXED,
        "TURPE BT variable (€/MWh)": DEFAULT_TURPE_BT_VAR,
        "TURPE HTA fixe (k€/MW/an)": DEFAULT_TURPE_HTA_FIXED,
        "TURPE HTA variable (€/MWh)": DEFAULT_TURPE_HTA_VAR,
        "MECAPA (k€/MW/an)": DEFAULT_MECAPA,
        "Trading DA/ID/MA (k€/MW/an)": DEFAULT_TRADING,
        "Services Système - SSY (k€/MW/an)": DEFAULT_SSY,
    })


def default_degradation_df() -> pd.DataFrame:
    return pd.DataFrame({
        "Année d'exploitation": DEFAULT_OP_YEARS,
        "Dégradation énergie (%)": DEFAULT_ENERGY_DEGRADATION,
        "DoD (%)": DEFAULT_DOD,
        "Rendement aller-retour RTE (%)": DEFAULT_RTE,
        "Disponibilité (%)": DEFAULT_AVAILABILITY,
    })


def set_degradation_rate(state: dict, rate: float) -> None:
    """Fixe la dégradation annuelle et recalcule la capacité restante (courbe TILT mise à l'échelle)."""
    scale = rate / DEFAULT_DEGRADATION_RATE
    state["degradation_rate"] = rate
    state["degradation"] = state["degradation"].assign(**{
        "Dégradation énergie (%)": [max(0.0, 1 - (1 - c) * scale) for c in DEFAULT_ENERGY_DEGRADATION],
    })


def default_stock_table_df() -> pd.DataFrame:
    return pd.DataFrame({
        "Stock équivalent (h)": DEFAULT_STOCK_H,
        "Coefficient de stock": DEFAULT_COEF_STOCK,
        "Coefficient filière": DEFAULT_COEF_FILIERE,
    })


def _turpe_hta_bt_ratio(year: int) -> float:
    """Ratio TURPE HTA / BT de la grille TILT, pour un actif 2h à 1,5 cycle/jour (1 095 MWh/MW/an)."""
    i = CALENDAR_YEARS.index(year)
    mwh = 2.0 * 1.5 * 365 / 1000.0
    bt = DEFAULT_TURPE_INDEX[i] * DEFAULT_TURPE_BT_FIXED[i] + DEFAULT_TURPE_BT_VAR[i] * mwh
    hta = DEFAULT_TURPE_INDEX[i] * DEFAULT_TURPE_HTA_FIXED[i] + DEFAULT_TURPE_HTA_VAR[i] * mwh
    return hta / bt


def symphonics_curves_df() -> pd.DataFrame:
    return pd.DataFrame({
        "Année": SYMPHONICS_YEARS,
        "Revenus de marché bruts (k€/MW/an)": SYMPHONICS_REVENUE,
        "Coût de recharge (k€/MW/an)": SYMPHONICS_RECHARGE,
        "TURPE BT (k€/MW/an)": [float(v) for v in SYMPHONICS_TURPE_BT],
        "TURPE HTA estimé (k€/MW/an)": [
            round(v * _turpe_hta_bt_ratio(y), 1) for y, v in zip(SYMPHONICS_YEARS, SYMPHONICS_TURPE_BT)
        ],
    })


def bohr_curves_df() -> pd.DataFrame:
    return pd.DataFrame({
        "Année": BOHR_YEARS,
        "MECAPA (k€/MW/an)": BOHR_MECAPA,
        "Trading DA/ID (k€/MW/an)": BOHR_TRADING,
        "Services Système - SSY (k€/MW/an)": BOHR_SSY,
        "TURPE HTA (k€/MW/an)": BOHR_TURPE_HTA,
        "TURPE BT estimé (k€/MW/an)": [
            round(v / _turpe_hta_bt_ratio(y), 1) for y, v in zip(BOHR_YEARS, BOHR_TURPE_HTA)
        ],
        "Minimum garanti option B (k€/MW/an)": BOHR_FLOOR,
    })


def is_bohr(aggregator: str) -> bool:
    return aggregator.startswith("Bohr")


def market_family(aggregator: str) -> str:
    """Les deux options Bohr partagent les mêmes courbes de marché."""
    return "Bohr Energie" if is_bohr(aggregator) else aggregator


def aggregator_defaults(aggregator: str) -> dict:
    """Hypothèses par défaut propres à un agrégateur."""
    if aggregator == "Symphonics":
        return {"aggregator_fees_pct": 0.10, "curves": symphonics_curves_df()}
    if is_bohr(aggregator):
        return {"aggregator_fees_pct": 0.20 if aggregator == "Bohr Energie B" else 0.10, "curves": bohr_curves_df()}
    base = default_state()
    return {k: base[k] for k in ("aggregator_fees_pct", "curves")}


def switch_aggregator(state: dict, aggregator: str) -> None:
    """Change d'agrégateur en conservant les ajustements faits sur celui que l'on quitte."""
    saved = state["aggregator_saved"]
    saved["fees", state["aggregator"]] = state["aggregator_fees_pct"]
    saved["curves", market_family(state["aggregator"])] = state["curves"]
    defaults = aggregator_defaults(aggregator)
    state["aggregator_fees_pct"] = saved.get(("fees", aggregator), defaults["aggregator_fees_pct"])
    state["curves"] = saved.get(("curves", market_family(aggregator)), defaults["curves"])
    state["aggregator"] = aggregator


def default_state() -> dict:
    """Retourne l'ensemble des hypothèses par défaut (scalaires + courbes) de l'application."""
    return {
        # --- Identité du projet ---
        "project_name": "Projet BESS Stand-Alone",

        # --- Agrégateur ---
        "aggregator": "TILT",
        "aggregator_saved": {},

        # --- Typologie / données techniques du BESS ---
        "n_batteries": 1,
        "power_mw": 0.5,
        "storage_h": 2.0,
        "cycles_per_day": 1.5,
        "connection": "BT",
        "cod_year": 2027,
        "lifetime_years": 10,
        "first_year_capture_share": 1.0,

        # --- Coûts statiques ---
        "capex_k_eur_per_mwh": 150.0,
        "connection_cost_k_eur": 0.0,
        "opex_om_k_eur_per_mwh_installed": 3.5,
        "aux_volume_mwh_per_mw": 20.0,
        "aux_cost_eur_per_mwh": 60.0,
        "loss_cost_eur_per_mwh": 30.0,
        "insurance_k_eur_per_mwh": 1.0,
        "other_costs_k_eur_per_mwh": 0.0,
        "aggregator_fees_pct": 0.10,
        "om_inflation_rate": 0.01,
        "degradation_rate": DEFAULT_DEGRADATION_RATE,

        # --- Financement ---
        "equity_share": 0.20,
        "debt_duration_years": 10,
        "interest_rate": 0.05,
        "repayment_mode": "Annuité constante",
        "discount_rate_equity": 0.08,
        "discount_rate_project": 0.06,

        # --- Fiscalité ---
        "is_tax_rate": 0.25,
        "depreciation_years": 10,

        # --- Courbes (éditables) ---
        "curves": default_curves_df(),
        "degradation": default_degradation_df(),
        "stock_table": default_stock_table_df(),
    }


# ---------------------------------------------------------------------------
# Fonctions utilitaires de lookup / interpolation
# ---------------------------------------------------------------------------

def _clamped_year_lookup(df: pd.DataFrame, year: int, column: str) -> float:
    years = df["Année"].to_numpy()
    y = int(np.clip(year, years.min(), years.max()))
    idx = np.searchsorted(years, y)
    return float(df.iloc[idx][column])


def _degradation_row(deg_df: pd.DataFrame, op_year_index: int) -> dict:
    op_years = deg_df["Année d'exploitation"].to_numpy()
    idx_val = int(np.clip(op_year_index, op_years.min(), op_years.max()))
    row = deg_df[deg_df["Année d'exploitation"] == idx_val].iloc[0]
    return {
        "energy_degradation": float(row["Dégradation énergie (%)"]),
        "dod": float(row["DoD (%)"]),
        "rte": float(row["Rendement aller-retour RTE (%)"]),
        "availability": float(row["Disponibilité (%)"]),
    }


def _interp_stock_table(stock_df: pd.DataFrame, stock_h: float) -> tuple[float, float]:
    x = stock_df["Stock équivalent (h)"].to_numpy(dtype=float)
    y_stock = stock_df["Coefficient de stock"].to_numpy(dtype=float)
    y_fil = stock_df["Coefficient filière"].to_numpy(dtype=float)
    xc = float(np.clip(stock_h, x.min(), x.max()))
    coef_stock = float(np.interp(xc, x, y_stock))
    coef_filiere = float(np.interp(xc, x, y_fil))
    return coef_stock, coef_filiere


# ---------------------------------------------------------------------------
# Moteur de calcul principal
# ---------------------------------------------------------------------------

def _irr(cash_flows) -> float:
    """TRI. Si les dernières années sont déficitaires, l'équation a plusieurs solutions : on retient
    la plus élevée, qui prolonge le TRI obtenu sans ces déficits."""
    roots = np.roots(np.asarray(cash_flows, dtype=float)[::-1])
    real = roots[np.abs(roots.imag) < 1e-9].real
    rates = 1 / real[real > 0] - 1
    return float(rates.max()) if rates.size else float("nan")


def _symphonics_market(s: dict, year: int, eff_power: float) -> tuple[float, float, float]:
    """Revenus bruts, recharge et TURPE annuels Symphonics (k€, coûts négatifs).

    Sous 2h de stockage, la puissance valorisable est réduite au prorata de la durée.
    """
    curves = s["curves"]
    market_power = eff_power * min(1.0, s["storage_h"] / SYMPHONICS_REFERENCE_H)
    turpe_col = "TURPE BT (k€/MW/an)" if s["connection"] == "BT" else "TURPE HTA estimé (k€/MW/an)"
    return (
        market_power * _clamped_year_lookup(curves, year, "Revenus de marché bruts (k€/MW/an)"),
        -market_power * _clamped_year_lookup(curves, year, "Coût de recharge (k€/MW/an)"),
        -market_power * _clamped_year_lookup(curves, year, turpe_col),
    )


def _bohr_market(s: dict, year: int, eff_power: float, first_year: float, wear: float) -> tuple[float, ...]:
    """MECAPA, trading, SSY, TURPE et frais annuels Bohr Energie (k€, coûts négatifs)."""
    power = eff_power / BOHR_AVAILABILITY * min(1.0, s["storage_h"] / 2.0)

    def value(column: str) -> float:
        return power * _clamped_year_lookup(s["curves"], year, column)

    mecapa = value("MECAPA (k€/MW/an)") * first_year
    trading = value("Trading DA/ID (k€/MW/an)") * first_year * wear
    ssy = value("Services Système - SSY (k€/MW/an)") * first_year * wear
    turpe = -value("TURPE BT estimé (k€/MW/an)" if s["connection"] == "BT" else "TURPE HTA (k€/MW/an)")
    fees = -(trading + ssy) * s["aggregator_fees_pct"]
    if s["aggregator"] == "Bohr Energie B":
        # Si le marché rapporte moins que le minimum garanti, Bohr verse la différence (frais positifs)
        fees = max(fees, value("Minimum garanti option B (k€/MW/an)") * first_year - (trading + ssy))
    return mecapa, trading, ssy, turpe, fees


def compute_financials(state: dict) -> tuple[pd.DataFrame, dict]:
    s = state
    cod = int(s["cod_year"])
    lifetime = int(s["lifetime_years"])
    end_year = cod + lifetime  # exclusif, comme dans le fichier source (H17)
    investment_year = cod - 1

    curves = s["curves"]
    deg = s["degradation"]
    stock_table = s["stock_table"]

    n_batteries = s["n_batteries"]
    power_mw_unit = s["power_mw"]
    storage_h = s["storage_h"]
    cycles = s["cycles_per_day"]
    is_bt = s["connection"] == "BT"
    is_symphonics = s["aggregator"] == "Symphonics"

    nameplate_power = n_batteries * power_mw_unit
    nameplate_energy_unit = power_mw_unit * storage_h  # MWh par batterie
    connection_cost = float(s.get("connection_cost_k_eur", 0.0))  # k€ - coût de raccordement au réseau
    total_capex = (
        s["capex_k_eur_per_mwh"] * nameplate_energy_unit * n_batteries + connection_cost
    )  # k€ (équipement BESS + raccordement réseau)

    years = list(range(investment_year, end_year))
    rows = []

    for y in years:
        op_active = (y >= cod) and (y < end_year)
        is_first_year = (y == cod)
        op_year_index = y - cod + 1

        if op_active:
            d = _degradation_row(deg, op_year_index)
            eff_power = nameplate_power * d["availability"]
            eff_energy = (
                nameplate_energy_unit * n_batteries
                * d["energy_degradation"] * d["rte"] * d["availability"] * d["dod"]
            )
            charged_mwh = (
                nameplate_energy_unit * n_batteries * cycles * 365
                * d["energy_degradation"] * d["dod"] * np.sqrt(d["rte"]) * d["availability"]
            )
            discharged_mwh = charged_mwh * np.sqrt(d["rte"])
            stock_eq = eff_energy / eff_power if eff_power > 0 else 0.0
            coef_stock, coef_filiere = _interp_stock_table(stock_table, stock_eq)
        else:
            eff_power = eff_energy = charged_mwh = discharged_mwh = stock_eq = 0.0
            coef_stock = coef_filiere = 0.0

        first_year_factor = s["first_year_capture_share"] if is_first_year else 1.0
        # Les revenus de marché sont établis pour l'usure TILT : seule une usure plus forte les réduit
        wear_factor = 1.0
        if op_active:
            tilt_capacity = DEFAULT_ENERGY_DEGRADATION[min(op_year_index, len(DEFAULT_ENERGY_DEGRADATION)) - 1]
            wear_factor = min(1.0, d["energy_degradation"] / tilt_capacity)
        market_factor = first_year_factor * wear_factor

        # CAPEX (uniquement l'année d'investissement, COD - 1)
        capex_cf = -total_capex if y == investment_year else 0.0

        recharge_cost = 0.0
        if is_symphonics:
            rev_mecapa = rev_trading = rev_ssy = 0.0  # non détaillés par Symphonics
            gross_revenue = turpe_cost = 0.0
            if op_active:
                gross_revenue, recharge_cost, turpe_cost = _symphonics_market(s, y, eff_power)
                gross_revenue *= market_factor
                recharge_cost *= market_factor
            aggregator_fees = -gross_revenue * s["aggregator_fees_pct"]
        elif is_bohr(s["aggregator"]):
            rev_mecapa = rev_trading = rev_ssy = turpe_cost = aggregator_fees = 0.0
            if op_active:
                rev_mecapa, rev_trading, rev_ssy, turpe_cost, aggregator_fees = _bohr_market(
                    s, y, eff_power, first_year_factor, wear_factor
                )
            gross_revenue = rev_mecapa + rev_trading + rev_ssy
        else:
            mecapa_price = _clamped_year_lookup(curves, y, "MECAPA (k€/MW/an)")
            trading_price = _clamped_year_lookup(curves, y, "Trading DA/ID/MA (k€/MW/an)")
            ssy_price = _clamped_year_lookup(curves, y, "Services Système - SSY (k€/MW/an)")

            rev_mecapa = eff_power * mecapa_price * coef_stock * (1 - coef_filiere) * first_year_factor if op_active else 0.0
            rev_trading = eff_power * trading_price * market_factor if op_active else 0.0
            rev_ssy = eff_power * ssy_price * market_factor if op_active else 0.0
            gross_revenue = rev_mecapa + rev_trading + rev_ssy

            # TURPE (part fixe indexée + part variable), actif uniquement en exploitation
            turpe_index = _clamped_year_lookup(curves, y, "Indexation TURPE (coeff.)")
            if is_bt:
                turpe_fixed_rate = _clamped_year_lookup(curves, y, "TURPE BT fixe (k€/MW/an)")
                turpe_var_rate = _clamped_year_lookup(curves, y, "TURPE BT variable (€/MWh)")
            else:
                turpe_fixed_rate = _clamped_year_lookup(curves, y, "TURPE HTA fixe (k€/MW/an)")
                turpe_var_rate = _clamped_year_lookup(curves, y, "TURPE HTA variable (€/MWh)")
            turpe_var_component = turpe_var_rate * charged_mwh / 1000.0
            turpe_cost = -(eff_power * turpe_index * turpe_fixed_rate + turpe_var_component) if op_active else 0.0

            # Frais d'agrégation (appliqués aux revenus nets de la part variable du TURPE)
            aggregator_fees = -(gross_revenue - turpe_var_component) * s["aggregator_fees_pct"] if op_active else 0.0

        # O&M (indexé sur l'inflation depuis la 1ère année d'exploitation)
        om_inflation_mult = (1 + s["om_inflation_rate"]) ** op_year_index if op_active else 1.0
        om_cost = -(s["opex_om_k_eur_per_mwh_installed"] * eff_energy) * om_inflation_mult if op_active else 0.0

        # Auxiliaires + pertes électriques
        aux_loss_cost = -(
            s["aux_volume_mwh_per_mw"] * eff_power * s["aux_cost_eur_per_mwh"] / 1000.0
            + s["loss_cost_eur_per_mwh"] / 1000.0 * (charged_mwh - discharged_mwh)
        ) * first_year_factor if op_active else 0.0

        # Assurance
        insurance_cost = -(s["insurance_k_eur_per_mwh"] * eff_energy) * first_year_factor if op_active else 0.0

        # Autres coûts
        other_costs = -(s["other_costs_k_eur_per_mwh"] * eff_energy) * first_year_factor if op_active else 0.0

        total_costs = (
            capex_cf + recharge_cost + turpe_cost + om_cost + aggregator_fees
            + aux_loss_cost + insurance_cost + other_costs
        )
        ebitda = gross_revenue + (total_costs - capex_cf)

        # Amortissement du CAPEX (linéaire) et IS projet (non levier, sans économie d'impôt liée aux intérêts)
        depreciation_years = max(int(s["depreciation_years"]), 1)
        depreciation = -(total_capex / depreciation_years) if (op_active and op_year_index <= depreciation_years) else 0.0
        taxable_income_projet = ebitda + depreciation
        is_projet = -s["is_tax_rate"] * max(taxable_income_projet, 0.0) if op_active else 0.0

        project_cf = gross_revenue + total_costs + is_projet

        rows.append({
            "Année": y,
            "Année d'exploitation": op_year_index if op_active else None,
            "Puissance effective (MW)": eff_power,
            "Énergie effective (MWh)": eff_energy,
            "Stock équivalent (h)": stock_eq,
            "Revenus MECAPA (k€)": rev_mecapa,
            "Revenus Trading (k€)": rev_trading,
            "Revenus SSY (k€)": rev_ssy,
            "Revenus bruts (k€)": gross_revenue,
            "CAPEX (k€)": capex_cf,
            "Recharge batterie (k€)": recharge_cost,
            "TURPE (k€)": turpe_cost,
            "O&M (k€)": om_cost,
            "Frais d'agrégation (k€)": aggregator_fees,
            "Auxiliaires & pertes (k€)": aux_loss_cost,
            "Assurance (k€)": insurance_cost,
            "Autres coûts (k€)": other_costs,
            "Total coûts (k€)": total_costs,
            "EBITDA (k€)": ebitda,
            "Amortissement (k€)": depreciation,
            "IS Projet (k€)": is_projet,
            "Cash-flow Projet (k€)": project_cf,
        })

    df = pd.DataFrame(rows).set_index("Année")

    # -----------------------------------------------------------------
    # Financement : dette bancaire / fonds propres
    # -----------------------------------------------------------------
    equity_share = s["equity_share"]
    debt_share = 1 - equity_share
    equity_amount = total_capex * equity_share
    debt_amount = total_capex * debt_share
    rate = s["interest_rate"]
    debt_years = int(s["debt_duration_years"])
    mode = s["repayment_mode"]

    debt_service = pd.Series(0.0, index=df.index)
    interest_series = pd.Series(0.0, index=df.index)
    principal_series = pd.Series(0.0, index=df.index)
    balance_series = pd.Series(0.0, index=df.index)

    balance = debt_amount
    repayment_years = [y for y in years if investment_year < y <= investment_year + debt_years]
    if mode == "Annuité constante" and rate > 0 and debt_years > 0:
        annuity = debt_amount * rate / (1 - (1 + rate) ** (-debt_years))
    else:
        annuity = debt_amount / debt_years if debt_years > 0 else 0.0

    for y in repayment_years:
        interest = balance * rate
        if mode == "Amortissement linéaire":
            principal = debt_amount / debt_years
        elif mode == "In fine (bullet)":
            principal = debt_amount if y == repayment_years[-1] else 0.0
        else:  # Annuité constante
            principal = annuity - interest
        principal = min(principal, balance)
        service = interest + principal
        balance -= principal

        interest_series.loc[y] = -interest
        principal_series.loc[y] = -principal
        debt_service.loc[y] = -service
        balance_series.loc[y] = balance

    df["Intérêts dette (k€)"] = interest_series
    df["Principal remboursé (k€)"] = principal_series
    df["Service de la dette (k€)"] = debt_service
    df["Solde de dette restant (k€)"] = balance_series

    # IS actionnaire (levier) : le bouclier fiscal lié aux intérêts d'emprunt est pris en compte,
    # contrairement à l'IS projet (non levier) calculé ci-dessus.
    is_actionnaire = pd.Series(0.0, index=df.index)
    for y in years:
        if y != investment_year:
            taxable_income_levered = df.loc[y, "EBITDA (k€)"] + df.loc[y, "Amortissement (k€)"] + interest_series.loc[y]
            is_actionnaire.loc[y] = -s["is_tax_rate"] * max(taxable_income_levered, 0.0)
    df["IS Actionnaire (k€)"] = is_actionnaire

    equity_cf = pd.Series(0.0, index=df.index)
    equity_cf.loc[investment_year] = -equity_amount
    for y in years:
        if y != investment_year:
            equity_cf.loc[y] = df.loc[y, "EBITDA (k€)"] + debt_service.loc[y] + is_actionnaire.loc[y]
    df["Tirage dette (k€)"] = 0.0
    df.loc[investment_year, "Tirage dette (k€)"] = debt_amount
    df["Cash-flow Actionnaire (k€)"] = equity_cf
    df["Cash-flow Actionnaire cumulé (k€)"] = equity_cf.cumsum()
    df["Cash-flow Projet cumulé (k€)"] = df["Cash-flow Projet (k€)"].cumsum()

    # -----------------------------------------------------------------
    # Indicateurs clés (perspective investisseur)
    # -----------------------------------------------------------------
    project_cfs = df["Cash-flow Projet (k€)"].to_numpy()
    equity_cfs = equity_cf.to_numpy()

    project_irr = _irr(project_cfs)
    equity_irr = _irr(equity_cfs)
    npv_equity = npf.npv(s["discount_rate_equity"], equity_cfs)
    npv_project = npf.npv(s["discount_rate_project"], project_cfs)

    cum = np.cumsum(equity_cfs)
    payback_year = None
    for i, c in enumerate(cum):
        if c >= 0:
            if i == 0:
                payback_year = years[0]
            else:
                prev = cum[i - 1]
                frac = -prev / (c - prev) if (c - prev) != 0 else 0
                payback_year = years[i - 1] + frac
            break

    dscr_mask = debt_service.to_numpy() < 0
    if dscr_mask.any():
        dscr_values = df.loc[dscr_mask, "EBITDA (k€)"].to_numpy() / (-debt_service.to_numpy()[dscr_mask])
        dscr_min = float(np.min(dscr_values))
        dscr_avg = float(np.mean(dscr_values))
    else:
        dscr_min = dscr_avg = float("nan")

    positive_equity_flows = equity_cfs[equity_cfs > 0].sum()
    moic = positive_equity_flows / equity_amount if equity_amount > 0 else float("nan")

    kpis = {
        "total_capex": total_capex,
        "connection_cost": connection_cost,
        "bess_equipment_capex": total_capex - connection_cost,
        "equity_amount": equity_amount,
        "debt_amount": debt_amount,
        "equity_share": equity_share,
        "debt_share": debt_share,
        "project_irr": project_irr,
        "equity_irr": equity_irr,
        "npv_equity": npv_equity,
        "npv_project": npv_project,
        "payback_year": payback_year,
        "payback_duration": (payback_year - investment_year) if payback_year is not None else None,
        "dscr_min": dscr_min,
        "dscr_avg": dscr_avg,
        "moic": moic,
        "investment_year": investment_year,
        "end_year": end_year - 1,
        "total_revenue": df["Revenus bruts (k€)"].sum(),
        "total_costs": df["Total coûts (k€)"].sum(),
        "total_is_actionnaire": df["IS Actionnaire (k€)"].sum(),
        "total_is_projet": df["IS Projet (k€)"].sum(),
    }

    return df, kpis
