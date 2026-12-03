"""
Application Streamlit — Évaluation de la pertinence financière d'un projet BESS stand-alone.
Développée pour Andromède Consulting, sur la base de la modélisation financière fournie
dans « Tilt _ Exemple de business Plan - Stand-Alone - Copie.xlsx ».
"""

import importlib
import os

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import bess_model as bm
import pdf_report
import user_guide

# Après une mise à jour, Streamlit Cloud peut garder en mémoire l'ancienne version de ces modules
for _module in (bm, pdf_report, user_guide):
    _mtime = os.path.getmtime(_module.__file__)
    if getattr(_module, "_loaded_mtime", None) != _mtime:
        importlib.reload(_module)
        _module._loaded_mtime = _mtime

# ---------------------------------------------------------------------------
# Palette (cf. skill dataviz - palette catégorielle validée)
# ---------------------------------------------------------------------------
C_BLUE = "#2a78d6"
C_ORANGE = "#eb6834"
C_AQUA = "#1baf7a"
C_YELLOW = "#eda100"
C_MAGENTA = "#e87ba4"
C_GREEN = "#008300"
C_VIOLET = "#4a3aa7"
C_RED = "#e34948"
C_MUTED = "#898781"
C_GRID = "#e1e0d9"

APP_DIR = os.path.dirname(os.path.abspath(__file__))
LOGO_PATH = os.path.join(APP_DIR, "Andromde.png")

st.set_page_config(
    page_title="BESS Stand-Alone — Analyse financière",
    page_icon="🔋",
    layout="wide",
)

PLOTLY_LAYOUT = dict(
    template="plotly_white",
    font=dict(family="system-ui, -apple-system, 'Segoe UI', sans-serif", color="#0b0b0b"),
    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
    margin=dict(l=10, r=10, t=40, b=10),
    plot_bgcolor="rgba(0,0,0,0)",
    paper_bgcolor="rgba(0,0,0,0)",
    hovermode="x unified",
)


def style_axes(fig):
    fig.update_xaxes(showgrid=False, showline=True, linecolor=C_GRID, tickfont=dict(color=C_MUTED))
    fig.update_yaxes(showgrid=True, gridcolor=C_GRID, zeroline=True, zerolinecolor="#c3c2b7", tickfont=dict(color=C_MUTED))
    return fig


# ---------------------------------------------------------------------------
# Initialisation de l'état
# ---------------------------------------------------------------------------
if "state" not in st.session_state:
    st.session_state.state = bm.default_state()
else:
    # Complète les clés manquantes si une session existante (ouverte avant un déploiement
    # qui a ajouté/renommé des hypothèses) ne les a pas encore.
    for _key, _default_value in bm.default_state().items():
        st.session_state.state.setdefault(_key, _default_value)

state = st.session_state.state

# ---------------------------------------------------------------------------
# En-tête
# ---------------------------------------------------------------------------
st.title("Analyse financière — Projet BESS Stand-Alone")
state["project_name"] = st.text_input("Nom du projet", value=state["project_name"], key="project_name")

st.caption(
    "Outil d'aide à la décision — pertinence financière d'un projet de stockage par batteries (BESS) "
    "stand-alone, perspective investisseur. Revenus et coûts selon l'agrégateur sélectionné : TILT, Symphonics ou Bohr Energie."
)
st.divider()

# ---------------------------------------------------------------------------
# Barre latérale — hypothèses ajustables
# ---------------------------------------------------------------------------
with st.sidebar:
    if os.path.exists(LOGO_PATH):
        st.image(LOGO_PATH)
    st.header("Hypothèses du projet")

    aggregator = st.radio(
        "Agrégateur", options=bm.AGGREGATORS, key="aggregator_choice",
        format_func=lambda name: bm.AGGREGATOR_LABELS.get(name, name),
        help="Charge les revenus de marché, le TURPE et les frais propres à l'agrégateur. "
        "Les OPEX, la dégradation, le CAPEX et le financement sont communs à tous. "
        "Bohr Energie : l'option B garantit un revenu minimum contre des frais de 20 % ; l'option A prend 10 %, sans garantie.",
    )
    if aggregator != state["aggregator"]:
        bm.switch_aggregator(state, aggregator)
    if aggregator == "Symphonics" and state["connection"] == "HTA":
        st.caption("⚠️ Symphonics n'a chiffré que la BT : le TURPE HTA est une estimation.")
    if bm.is_bohr(aggregator):
        if state["connection"] == "BT":
            st.caption("⚠️ Bohr n'a chiffré que la HTA : le TURPE BT est une estimation.")
        if state["n_batteries"] * state["power_mw"] < bm.BOHR_MIN_POWER_MW:
            st.caption(
                "⚠️ Les revenus Bohr supposent au moins 1 MW, seuil d'accès à la réserve aFRR. "
                "En dessous, le site doit être regroupé avec d'autres : à confirmer avec Bohr."
            )

    with st.expander("🔋 Typologie du BESS", expanded=True):
        state["n_batteries"] = st.number_input("Nombre de batteries", min_value=1, max_value=50, value=state["n_batteries"], step=1, key="n_batteries")
        state["power_mw"] = st.number_input("Puissance unitaire (MW)", min_value=0.1, value=float(state["power_mw"]), step=0.1, format="%.2f", key="power_mw")
        state["storage_h"] = st.number_input(
            "Stock (h)", min_value=0.5, max_value=8.0, value=float(state["storage_h"]), step=0.5,
            help="Durée de stockage. Les courbes de prix et de dégradation par défaut sont calibrées pour un actif 2h.",
            key="storage_h",
        )
        state["cycles_per_day"] = st.number_input(
            "Cyclage (cycle/jour)", min_value=0.5, max_value=3.0, value=float(state["cycles_per_day"]), step=0.1,
            help="Les hypothèses de revenus par défaut sont calibrées pour 1,5 cycle/jour.",
            key="cycles_per_day",
        )
        state["connection"] = st.radio("Raccordement", options=["BT", "HTA"], index=["BT", "HTA"].index(state["connection"]), horizontal=True, key="connection")

    with st.expander("📅 Calendrier du projet", expanded=True):
        state["cod_year"] = st.number_input("Année de mise en service (COD)", min_value=2024, max_value=2045, value=state["cod_year"], step=1, key="cod_year")
        state["lifetime_years"] = st.number_input("Durée de vie (années)", min_value=1, max_value=25, value=state["lifetime_years"], step=1, key="lifetime_years")
        state["first_year_capture_share"] = st.slider(
            "Part captée la 1ère année (%)", min_value=0, max_value=100, value=int(state["first_year_capture_share"] * 100),
            help="Prorata de revenus de la première année selon le mois de mise en service.",
            key="first_year_capture_share",
        ) / 100.0
        st.caption(f"Fin d'exploitation : **{state['cod_year'] + state['lifetime_years'] - 1}**")

    with st.expander("💰 CAPEX / OPEX", expanded=False):
        state["capex_k_eur_per_mwh"] = st.number_input("CAPEX (k€/MWh)", min_value=0.0, value=float(state["capex_k_eur_per_mwh"]), step=5.0, key="capex_k_eur_per_mwh")
        state["connection_cost_k_eur"] = st.number_input(
            "Coût de raccordement (k€)", min_value=0.0, value=float(state["connection_cost_k_eur"]), step=10.0,
            help="Coût forfaitaire de raccordement au réseau électrique (montant total en k€). "
            "Ajouté au CAPEX l'année d'investissement : financé selon la structure fonds propres / dette "
            "et amorti sur la durée d'amortissement du CAPEX.",
            key="connection_cost_k_eur",
        )
        state["opex_om_k_eur_per_mwh_installed"] = st.number_input("OPEX O&M (k€/MWh installé/an)", min_value=0.0, value=float(state["opex_om_k_eur_per_mwh_installed"]), step=0.1, key="opex_om_k_eur_per_mwh_installed")
        state["om_inflation_rate"] = st.number_input("Inflation O&M (%/an)", min_value=0.0, max_value=10.0, value=float(state["om_inflation_rate"]) * 100, step=0.1, key="om_inflation_rate") / 100.0
        state["aux_volume_mwh_per_mw"] = st.number_input("Consommation auxiliaire (MWh/MW/an)", min_value=0.0, value=float(state["aux_volume_mwh_per_mw"]), step=1.0, key="aux_volume_mwh_per_mw")
        state["aux_cost_eur_per_mwh"] = st.number_input("Coût de l'énergie auxiliaire (€/MWh)", min_value=0.0, value=float(state["aux_cost_eur_per_mwh"]), step=1.0, key="aux_cost_eur_per_mwh")
        state["loss_cost_eur_per_mwh"] = st.number_input("Coût des pertes électriques (€/MWh)", min_value=0.0, value=float(state["loss_cost_eur_per_mwh"]), step=1.0, key="loss_cost_eur_per_mwh")
        state["insurance_k_eur_per_mwh"] = st.number_input("Assurance (k€/MWh installé/an)", min_value=0.0, value=float(state["insurance_k_eur_per_mwh"]), step=0.1, key="insurance_k_eur_per_mwh")
        state["other_costs_k_eur_per_mwh"] = st.number_input("Autres coûts (k€/MWh installé/an)", min_value=0.0, value=float(state["other_costs_k_eur_per_mwh"]), step=0.5, key="other_costs_k_eur_per_mwh")
        degradation_pct = st.number_input(
            "Dégradation & vieillissement (%/an)", min_value=0.0, max_value=10.0, value=float(state["degradation_rate"]) * 100, step=0.5,
            help="Perte annuelle de capacité de la batterie, commune à tous les agrégateurs. Valeur TILT par défaut : 2,5 %/an. "
            "Au-delà, les revenus de marché baissent aussi ; en dessous, ils n'augmentent pas.",
            key="degradation_rate",
        )
        bm.set_degradation_rate(state, degradation_pct / 100.0)
        state["aggregator_fees_pct"] = st.number_input(
            f"Frais d'agrégation {aggregator} (% des {bm.FEES_BASIS[aggregator]})", min_value=0.0, max_value=50.0,
            value=float(state["aggregator_fees_pct"]) * 100, step=0.5, key=f"aggregator_fees_pct_{aggregator}",
        ) / 100.0

    with st.expander("🏦 Financement (fonds propres / dette)", expanded=True):
        equity_pct = st.slider("Part fonds propres (%)", min_value=0, max_value=100, value=int(state["equity_share"] * 100), step=5, key="equity_pct")
        state["equity_share"] = equity_pct / 100.0
        st.caption(f"Fonds propres : **{equity_pct}%** — Dette bancaire : **{100 - equity_pct}%**")
        state["debt_duration_years"] = st.number_input("Durée de la dette (années)", min_value=1, max_value=30, value=state["debt_duration_years"], step=1, key="debt_duration_years")
        state["interest_rate"] = st.number_input("Taux d'intérêt de la dette (%/an)", min_value=0.0, max_value=20.0, value=float(state["interest_rate"]) * 100, step=0.1, key="interest_rate") / 100.0
        state["repayment_mode"] = st.selectbox("Modalité de remboursement", options=bm.REPAYMENT_MODES, index=bm.REPAYMENT_MODES.index(state["repayment_mode"]), key="repayment_mode")
        state["discount_rate_equity"] = st.number_input("Taux d'actualisation actionnaire (%)", min_value=0.0, max_value=30.0, value=float(state["discount_rate_equity"]) * 100, step=0.5, key="discount_rate_equity") / 100.0
        state["discount_rate_project"] = st.number_input("Taux d'actualisation projet (%)", min_value=0.0, max_value=30.0, value=float(state["discount_rate_project"]) * 100, step=0.5, key="discount_rate_project") / 100.0

    with st.expander("🧾 Fiscalité (IS)", expanded=True):
        state["is_tax_rate"] = st.number_input("Taux d'IS (%)", min_value=0.0, max_value=50.0, value=float(state["is_tax_rate"]) * 100, step=0.5, key="is_tax_rate") / 100.0
        state["depreciation_years"] = st.number_input("Durée d'amortissement du CAPEX (années)", min_value=1, max_value=30, value=int(state["depreciation_years"]), step=1, key="depreciation_years")
        st.caption(
            "Amortissement linéaire du CAPEX. IS Projet calculé sans bouclier fiscal lié aux intérêts "
            "(base non levier) ; IS Actionnaire déduit les intérêts d'emprunt (base levier). "
            "Pas de report en avant des déficits (IS = 0 si résultat imposable négatif)."
        )

    st.caption("Les hypothèses de marché, de dégradation et de TURPE sont modifiables dans l'onglet « Hypothèses de marché ».")

# ---------------------------------------------------------------------------
# Calcul
# ---------------------------------------------------------------------------
df, kpis = bm.compute_financials(state)

# ---------------------------------------------------------------------------
# Export PDF
# ---------------------------------------------------------------------------
pdf_bytes = pdf_report.generate_pdf_report(state, df, kpis, logo_path=LOGO_PATH if os.path.exists(LOGO_PATH) else None)
btn_col1, btn_col2 = st.columns(2)
with btn_col1:
    st.download_button(
        "🖨️ Imprimer / Télécharger le rapport PDF",
        data=pdf_bytes,
        file_name=f"rapport_{state['project_name'].replace(' ', '_')}.pdf",
        mime="application/pdf",
        type="primary",
        use_container_width=True,
    )
with btn_col2:
    guide_pdf_bytes = user_guide.generate_user_guide_pdf(logo_path=LOGO_PATH if os.path.exists(LOGO_PATH) else None)
    st.download_button(
        "📖 Télécharger le mode d'emploi (PDF)",
        data=guide_pdf_bytes,
        file_name="mode_emploi_simulateur_BESS.pdf",
        mime="application/pdf",
        use_container_width=True,
    )

# ---------------------------------------------------------------------------
# Onglets
# ---------------------------------------------------------------------------
tab_results, tab_table, tab_market, tab_annexe = st.tabs([
    "📊 Résultats & KPIs", "📅 Tableau financier", "🌐 Hypothèses de marché", "📎 Annexe",
])

# ===========================================================================
# TAB — Résultats & KPIs
# ===========================================================================
with tab_results:
    st.subheader(f"{state['project_name']} — Synthèse investisseur")

    fmt_pct = lambda x: f"{x * 100:.1f} %" if x is not None and pd.notna(x) else "n/a"
    fmt_keur = lambda x: f"{x:,.0f} k€".replace(",", " ")
    fmt_year = lambda x: f"{x:.1f} ans" if x is not None and pd.notna(x) else "> durée de vie"

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("TRI Actionnaire (Equity IRR)", fmt_pct(kpis["equity_irr"]))
    k2.metric("VAN Actionnaire", fmt_keur(kpis["npv_equity"]))
    k3.metric("Payback actionnaire", fmt_year(kpis["payback_duration"]))
    k4.metric("MOIC actionnaire", f"{kpis['moic']:.2f}x" if pd.notna(kpis["moic"]) else "n/a")

    k5, k6, k7, k8 = st.columns(4)
    k5.metric("CAPEX total", fmt_keur(kpis["total_capex"]))
    k6.metric("Fonds propres investis", fmt_keur(kpis["equity_amount"]), f"{kpis['equity_share']*100:.0f}%")
    k7.metric("Dette bancaire", fmt_keur(kpis["debt_amount"]), f"{kpis['debt_share']*100:.0f}%")
    k8.metric("DSCR minimum", f"{kpis['dscr_min']:.2f}x" if pd.notna(kpis["dscr_min"]) else "n/a")

    k9, k10, k11, k12 = st.columns(4)
    k9.metric("Trésorerie cumulée (distribuable)", fmt_keur(df["Cash-flow Actionnaire cumulé (k€)"].iloc[-1]))
    k10.metric("Revenus cumulés (durée de vie)", fmt_keur(kpis["total_revenue"]))
    k11.metric("Coûts cumulés (durée de vie)", fmt_keur(kpis["total_costs"]))
    k12.metric("IS cumulé (durée de vie)", fmt_keur(kpis["total_is_actionnaire"]))

    if pd.notna(kpis["dscr_min"]) and kpis["dscr_min"] < 1.2:
        st.warning(
            f"Le DSCR minimum ({kpis['dscr_min']:.2f}x) est inférieur au seuil usuel de 1,20x retenu par "
            "les prêteurs bancaires pour ce type d'actif — la structure de financement mérite d'être revue."
        )

    st.divider()

    years = df.index.tolist()

    col_a, col_b = st.columns(2)

    with col_a:
        st.markdown("**Revenus bruts par source (k€/an)**")
        fig = go.Figure()
        for (label, column), color in zip(bm.revenue_series(aggregator), [C_BLUE, C_ORANGE, C_AQUA]):
            fig.add_bar(x=years, y=df[column], name=label, marker_color=color)
        fig.update_layout(barmode="stack", **PLOTLY_LAYOUT)
        style_axes(fig)
        st.plotly_chart(fig, use_container_width=True)

    with col_b:
        st.markdown("**Coûts d'exploitation par poste (k€/an)**")
        fig = go.Figure()
        cost_colors = [C_YELLOW, C_MAGENTA, C_GREEN, C_VIOLET, C_RED, C_MUTED, C_ORANGE]
        for (label, column), color in zip(bm.cost_series(aggregator), cost_colors):
            fig.add_bar(x=years, y=-df[column], name=label, marker_color=color)
        fig.update_layout(barmode="stack", **PLOTLY_LAYOUT)
        style_axes(fig)
        st.plotly_chart(fig, use_container_width=True)

    col_c, col_d = st.columns(2)

    with col_c:
        st.markdown("**Cash-flow Actionnaire (k€/an)**")
        fig = go.Figure()
        fig.add_bar(x=years, y=df["Cash-flow Actionnaire (k€)"], name="Cash-flow Actionnaire", marker_color=C_BLUE)
        fig.update_layout(**PLOTLY_LAYOUT)
        style_axes(fig)
        st.plotly_chart(fig, use_container_width=True)

    with col_d:
        st.markdown("**Trésorerie cumulée nette d'IS (k€) — distribuable, Payback**")
        fig = go.Figure()
        fig.add_scatter(
            x=years, y=df["Cash-flow Actionnaire cumulé (k€)"], mode="lines+markers",
            name="Cumulé actionnaire", line=dict(color=C_BLUE, width=2), marker=dict(size=8),
        )
        fig.add_hline(y=0, line_color="#c3c2b7", line_width=1)
        fig.update_layout(**PLOTLY_LAYOUT)
        style_axes(fig)
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("**Service de la dette (k€/an) et solde restant dû (k€)**")
    fig = go.Figure()
    fig.add_bar(x=years, y=-df["Intérêts dette (k€)"], name="Intérêts", marker_color=C_ORANGE)
    fig.add_bar(x=years, y=-df["Principal remboursé (k€)"], name="Principal", marker_color=C_BLUE)
    fig.add_scatter(
        x=years, y=df["Solde de dette restant (k€)"], mode="lines+markers", name="Solde restant dû",
        line=dict(color=C_VIOLET, width=2, dash="dot"), marker=dict(size=6),
    )
    fig.update_layout(barmode="stack", **PLOTLY_LAYOUT)
    style_axes(fig)
    st.plotly_chart(fig, use_container_width=True)

# ===========================================================================
# TAB — Tableau financier
# ===========================================================================
with tab_table:
    st.subheader(f"Tableau financier de synthèse — horizon {kpis['investment_year']}–{kpis['end_year']}")
    st.caption(
        "Couvre l'intégralité de la durée de vie du projet sélectionnée, depuis l'année d'investissement (CAPEX). "
        "Années en colonnes, postes en lignes, regroupés par section."
    )

    for section_name, items in bm.financial_sections(aggregator).items():
        st.markdown(f"**{section_name}**")
        section_df = bm.build_section_table(df, items)
        st.dataframe(
            section_df.style.format("{:,.1f}"),
            use_container_width=True,
            height=(len(items) + 1) * 36,
        )

    st.divider()

    display_df = df.copy()
    display_df.insert(0, "Année", display_df.index)
    display_df["Année d'exploitation"] = display_df["Année d'exploitation"].apply(
        lambda v: "—" if pd.isna(v) else f"{int(v)}"
    )
    csv = display_df.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig")
    st.download_button(
        "⬇️ Télécharger le détail complet (CSV)",
        data=csv,
        file_name=f"tableau_financier_{state['project_name'].replace(' ', '_')}.csv",
        mime="text/csv",
    )

# ===========================================================================
# TAB — Hypothèses de marché (éditables) — dégradation, TURPE, prix, stock
# ===========================================================================
with tab_market:
    st.subheader("Hypothèses de marché, de dégradation et de TURPE")
    st.caption(
        f"{bm.MARKET_SOURCE[aggregator]} Elles peuvent être ajustées directement dans les tableaux ci-dessous."
    )

    st.markdown("**Courbes annuelles de marché et de TURPE** (par année calendaire)")
    state["curves"] = st.data_editor(
        state["curves"], use_container_width=True, hide_index=True, key=f"curves_editor_{bm.market_family(aggregator)}",
        num_rows="fixed",
    )

    st.markdown("**Courbe de dégradation** (par année d'exploitation depuis la COD)")
    state["degradation"] = st.data_editor(
        state["degradation"], use_container_width=True, hide_index=True, key="degradation_editor",
        num_rows="fixed", disabled=["Dégradation énergie (%)"],
    )
    st.caption(
        "La dégradation énergie se règle avec « Dégradation & vieillissement » (barre latérale, CAPEX / OPEX). "
        "Au-delà de la dernière année renseignée, les hypothèses de dégradation sont maintenues constantes "
        "(dernière valeur connue)."
    )

    if aggregator == "TILT":
        st.markdown("**Table de décote de marché MECAPA en fonction du stock équivalent**")
        state["stock_table"] = st.data_editor(
            state["stock_table"], use_container_width=True, hide_index=True, key="stock_table_editor",
            num_rows="fixed",
        )

# ===========================================================================
# TAB — Annexe
# ===========================================================================
with tab_annexe:
    st.subheader("Annexe — Hypothèses retenues")

    st.markdown("### 1. Typologie du BESS")
    typo_df = pd.DataFrame({
        "Paramètre": [
            "Agrégateur", "Nombre de batteries", "Puissance unitaire (MW)", "Puissance installée totale (MW)",
            "Stock (h)", "Énergie installée totale (MWh)", "Cyclage (cycle/jour)", "Raccordement",
            "Année de mise en service (COD)", "Durée de vie (années)", "Fin d'exploitation",
        ],
        "Valeur": [
            aggregator, state["n_batteries"], f"{state['power_mw']:.2f}", f"{state['n_batteries']*state['power_mw']:.2f}",
            f"{state['storage_h']:.1f}", f"{state['n_batteries']*state['power_mw']*state['storage_h']:.2f}",
            f"{state['cycles_per_day']:.1f}", state["connection"],
            state["cod_year"], state["lifetime_years"], kpis["end_year"],
        ],
    })
    st.dataframe(typo_df, hide_index=True, use_container_width=True)

    st.markdown("### 2. Hypothèses financières")
    fin_df = pd.DataFrame({
        "Paramètre": [
            "CAPEX", "Coût de raccordement", "OPEX O&M", "Inflation O&M", "Consommation auxiliaire", "Coût énergie auxiliaire",
            "Coût des pertes électriques", "Assurance", "Autres coûts", "Dégradation & vieillissement", f"Frais d'agrégation {aggregator}",
            "CAPEX total", "Part fonds propres", "Part dette bancaire", "Montant fonds propres",
            "Montant dette bancaire", "Durée de la dette", "Taux d'intérêt", "Modalité de remboursement",
            "Taux d'actualisation actionnaire", "Taux d'actualisation projet",
            "Taux d'IS", "Durée d'amortissement du CAPEX",
        ],
        "Valeur": [
            f"{state['capex_k_eur_per_mwh']:.1f} k€/MWh", fmt_keur(state['connection_cost_k_eur']),
            f"{state['opex_om_k_eur_per_mwh_installed']:.2f} k€/MWh installé/an",
            f"{state['om_inflation_rate']*100:.1f} %/an", f"{state['aux_volume_mwh_per_mw']:.1f} MWh/MW/an",
            f"{state['aux_cost_eur_per_mwh']:.1f} €/MWh", f"{state['loss_cost_eur_per_mwh']:.1f} €/MWh",
            f"{state['insurance_k_eur_per_mwh']:.2f} k€/MWh installé/an", f"{state['other_costs_k_eur_per_mwh']:.1f} k€/MWh installé/an",
            f"{state['degradation_rate']*100:.1f} %/an",
            f"{state['aggregator_fees_pct']*100:.1f} % des {bm.FEES_BASIS[aggregator]}",
            fmt_keur(kpis["total_capex"]), f"{kpis['equity_share']*100:.0f} %", f"{kpis['debt_share']*100:.0f} %",
            fmt_keur(kpis["equity_amount"]), fmt_keur(kpis["debt_amount"]), f"{state['debt_duration_years']} ans",
            f"{state['interest_rate']*100:.2f} %/an", state["repayment_mode"],
            f"{state['discount_rate_equity']*100:.1f} %", f"{state['discount_rate_project']*100:.1f} %",
            f"{state['is_tax_rate']*100:.1f} %", f"{state['depreciation_years']} ans",
        ],
    })
    st.dataframe(fin_df, hide_index=True, use_container_width=True)

    st.markdown(f"### 3. Hypothèses de revenus ({aggregator})")
    st.caption(bm.MARKET_SOURCE[aggregator])
    st.dataframe(state["curves"], hide_index=True, use_container_width=True)

    st.markdown("### 4. Dégradation" + (" et table de décote MECAPA" if aggregator == "TILT" else ""))
    col1, col2 = st.columns(2)
    with col1:
        st.dataframe(state["degradation"], hide_index=True, use_container_width=True)
    if aggregator == "TILT":
        with col2:
            st.dataframe(state["stock_table"], hide_index=True, use_container_width=True)

    st.markdown("### 5. Choix de modélisation et écarts documentés par rapport au fichier Excel source")
    st.markdown(
        """
- **Perspective investisseur uniquement** : le projet étant systématiquement financé par emprunt bancaire,
  les indicateurs et tableaux ne présentent que la perspective actionnaire (après service de la dette et IS).
  Les métriques théoriques d'un projet financé à 100 % en fonds propres (TRI/VAN « non levier », IS Projet,
  Cash-flow Projet) ne sont pas affichées, afin de garder l'analyse centrée sur ce qui est réellement
  distribuable à l'investisseur.
- **Agrégateur Symphonics** : revenus, recharge, TURPE et marge repris de son modèle BT
  (250 kW / 522 kWh, scénario central). Les OPEX et la dégradation sont ceux de TILT, pour comparer les deux
  offres sur la même batterie ; la dégradation de 3 %/an du modèle Symphonics n'est donc pas appliquée. Les revenus bruts sont présentés avant coût de recharge, alors que ceux
  de TILT en sont déjà nets : comparer les deux offres sur l'EBITDA ou le TRI, pas sur les revenus bruts.
  Au-delà de 2041, la dernière valeur connue est reconduite. En HTA, le TURPE est estimé.
- **Dégradation & vieillissement** : perte annuelle de capacité, commune à tous les agrégateurs (2,5 %/an par défaut,
  valeur TILT). Les revenus de marché (hors MECAPA) sont supposés établis pour cette usure : une valeur plus élevée
  les réduit en proportion de la capacité perdue, une valeur plus faible ne les augmente pas.
- **Agrégateur Bohr Energie** : revenus, TURPE et frais repris de son étude 1 MW / 2 MWh en HTA (scénario médian,
  2027-2036 ; au-delà, la dernière valeur est reconduite). Son vieillissement de 2 %/an est déjà compris dans les
  revenus. Le forfait de certification, non chiffré par Bohr, n'est pas compté. En option B, si le marché rapporte moins
  que le minimum garanti, Bohr verse la différence : les frais d'agrégation deviennent alors positifs.
- **Financement** : le fichier Excel source ne modélisait pas de dette bancaire ; la présente application
  ajoute la brique fonds propres / dette (par défaut 20 % / 80 %), avec dette ajustable en durée, taux et
  modalité de remboursement (annuité constante, amortissement linéaire ou in fine).
- **Horizon du tableau de synthèse** : la période d'exploitation (COD à fin de durée de vie) détermine tous
  les postes de revenus et de coûts, y compris le TURPE. Le fichier Excel source laissait le TURPE se
  poursuivre plusieurs années après la fin d'exploitation par effet de bord d'une formule non bornée ; ce
  comportement a été corrigé par souci de cohérence de l'horizon.
- **Poste « Autres coûts »** : le fichier Excel source référençait par erreur une cellule vide, ce qui
  annulait systématiquement ce poste (valeur par défaut nulle, donc sans impact numérique) ; la présente
  application applique correctement ce coût lorsqu'il est renseigné.
- **Impôt sur les sociétés (IS)** : modélisé avec amortissement linéaire du CAPEX sur la durée renseignée.
  L'IS Actionnaire déduit les intérêts d'emprunt de la base imposable (bouclier fiscal de la dette) et
  vient directement réduire la trésorerie actionnaire. Aucun report en avant des déficits n'est modélisé
  (IS nul si le résultat imposable est négatif une année donnée).
- **Extrapolation des courbes** : au-delà des bornes des courbes de marché/TURPE (2026–2050) ou de la table
  de dégradation (15 années d'exploitation), la dernière valeur connue est reconduite.
        """
    )

    st.markdown("### 6. Glossaire")
    glossary = {
        "MECAPA": "Mécanisme de capacité géré par RTE",
        "DA": "Marché Day-Ahead",
        "ID": "Marché Intraday (auction et continuous)",
        "MA": "Mécanisme d'Ajustement — réserve tertiaire",
        "SSY": "Services Système — réserves primaire et secondaire (FCR et aFRR)",
        "SOH": "State of Health",
        "DoD": "Depth of Discharge (profondeur de décharge)",
        "TURPE": "Tarif d'Utilisation du Réseau Public d'Électricité",
        "COD": "Commercial Operation Date (mise en service)",
        "DSCR": "Debt Service Coverage Ratio (EBITDA / service de la dette)",
        "MOIC": "Multiple on Invested Capital (multiple de capital investi)",
        "TRI": "Taux de Rentabilité Interne (IRR)",
        "VAN": "Valeur Actuelle Nette (NPV)",
    }
    st.dataframe(pd.DataFrame({"Terme": glossary.keys(), "Définition": glossary.values()}), hide_index=True, use_container_width=True)

st.divider()
st.caption("Andromède Consulting — Outil interne d'analyse financière de projets BESS. Document confidentiel.")
