"""
Génération du rapport PDF imprimable — Analyse financière projet BESS.
Contenu : paramètres du projet, résultats & KPI, tableau financier de synthèse
(par section, années en colonnes), annexe (hypothèses de marché + dégradation).
Implémenté en pur Python (fpdf2) pour rester déployable sans dépendance système
(compatible Streamlit Community Cloud).
"""

from __future__ import annotations

import datetime
import io
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from fpdf import FPDF
from fpdf.fonts import FontFace

import bess_model as bm

INK = (11, 11, 11)
MUTED = (95, 95, 90)
GRID = (225, 224, 217)
ACCENT = (42, 120, 214)

# Palette catégorielle — cohérente avec les graphiques de l'application Streamlit
C_BLUE = "#2a78d6"
C_ORANGE = "#eb6834"
C_AQUA = "#1baf7a"
C_YELLOW = "#eda100"
C_MAGENTA = "#e87ba4"
C_GREEN = "#008300"
C_VIOLET = "#4a3aa7"
C_RED = "#e34948"
C_AXIS = "#898781"
C_GRIDLINE = "#e1e0d9"
C_SPINE = "#c3c2b7"
INK_HEX = "#0b0b0b"


def _style_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(C_SPINE)
    ax.spines["bottom"].set_color(C_SPINE)
    ax.tick_params(colors=C_AXIS, labelsize=6.5)
    ax.yaxis.grid(True, color=C_GRIDLINE, linewidth=0.6)
    ax.xaxis.grid(False)
    ax.set_axisbelow(True)


def _fig_to_stream(fig) -> io.BytesIO:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=200, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf


def _stacked_bar_chart(years, series: list[tuple[str, list, str]], title: str, width_mm: float, height_mm: float) -> io.BytesIO:
    """series: list of (label, values, color)."""
    fig, ax = plt.subplots(figsize=(width_mm / 25.4, height_mm / 25.4))
    bottom = [0.0] * len(years)
    for label, values, color in series:
        ax.bar(years, values, bottom=bottom, color=color, label=label, width=0.65)
        bottom = [b + v for b, v in zip(bottom, values)]
    _style_ax(ax)
    ax.set_title(title, fontsize=8.5, fontweight="bold", color=INK_HEX, loc="left")
    ax.tick_params(axis="x", rotation=90, labelsize=6)
    ax.legend(fontsize=6, frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.22), ncol=min(len(series), 3))
    fig.tight_layout()
    return _fig_to_stream(fig)


def _single_bar_chart(years, values, color: str, title: str, width_mm: float, height_mm: float) -> io.BytesIO:
    fig, ax = plt.subplots(figsize=(width_mm / 25.4, height_mm / 25.4))
    ax.bar(years, values, color=color, width=0.65)
    ax.axhline(0, color=C_SPINE, linewidth=0.7)
    _style_ax(ax)
    ax.set_title(title, fontsize=8.5, fontweight="bold", color=INK_HEX, loc="left")
    ax.tick_params(axis="x", rotation=90, labelsize=6)
    fig.tight_layout()
    return _fig_to_stream(fig)


def _debt_service_chart(years, interest_values, principal_values, balance_values, title: str, width_mm: float, height_mm: float) -> io.BytesIO:
    fig, ax = plt.subplots(figsize=(width_mm / 25.4, height_mm / 25.4))
    ax.bar(years, interest_values, color=C_ORANGE, label="Intérêts", width=0.65)
    ax.bar(years, principal_values, bottom=interest_values, color=C_BLUE, label="Principal", width=0.65)
    ax.plot(years, balance_values, color=C_VIOLET, marker="o", markersize=3, linewidth=1.5, linestyle="--", label="Solde restant dû")
    _style_ax(ax)
    ax.set_title(title, fontsize=8.5, fontweight="bold", color=INK_HEX, loc="left")
    ax.tick_params(axis="x", rotation=90, labelsize=6)
    ax.legend(fontsize=6, frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.22), ncol=3)
    fig.tight_layout()
    return _fig_to_stream(fig)


class ReportPDF(FPDF):
    def __init__(self, project_name: str, logo_path: str | None, **kwargs):
        super().__init__(**kwargs)
        self.project_name = project_name
        self.logo_path = logo_path
        self.core_fonts_encoding = "cp1252"
        self.set_auto_page_break(auto=True, margin=16)
        self.set_margins(10, 20, 10)

    def header(self):
        if self.logo_path and os.path.exists(self.logo_path):
            try:
                self.image(self.logo_path, x=10, y=5, h=17)
            except Exception:
                pass
        self.set_draw_color(*GRID)
        self.set_line_width(0.3)
        self.line(10, 25, self.w - 10, 25)
        self.set_y(29)

    def footer(self):
        self.set_y(-13)
        self.set_font("Helvetica", "I", 7.5)
        self.set_text_color(*MUTED)
        self.cell(0, 8, f"Andromède Consulting — Document confidentiel — Page {self.page_no()}", align="C")


def _section_title(pdf: ReportPDF, text: str):
    pdf.set_font("Helvetica", "B", 12.5)
    pdf.set_text_color(*INK)
    pdf.cell(0, 9, text, new_x="LMARGIN", new_y="NEXT")
    pdf.set_draw_color(*ACCENT)
    pdf.set_line_width(0.6)
    y = pdf.get_y()
    pdf.line(10, y, 40, y)
    pdf.ln(3)


def _subsection_title(pdf: ReportPDF, text: str):
    pdf.set_font("Helvetica", "B", 10)
    pdf.set_text_color(*INK)
    pdf.cell(0, 7, text, new_x="LMARGIN", new_y="NEXT")
    pdf.ln(1)


def _kv_table(pdf: ReportPDF, rows: list[tuple[str, str]], col_widths=(95, 85)):
    pdf.set_font("Helvetica", "", 7.2)
    with pdf.table(
        col_widths=col_widths,
        text_align=("LEFT", "RIGHT"),
        first_row_as_headings=False,
        borders_layout="HORIZONTAL_LINES",
        line_height=3.6,
        padding=0.75,
    ) as table:
        for label, value in rows:
            row = table.row()
            row.cell(label)
            row.cell(value)
    pdf.ln(1.5)


def _chunk(seq, size):
    return [seq[i:i + size] for i in range(0, len(seq), size)]


def _wide_table(pdf: ReportPDF, row_label_header: str, columns: list, data_rows: list[tuple[str, list]], max_cols=11, fmt="{:,.1f}"):
    """data_rows: list of (label, values) where values aligns with `columns`."""
    col_chunks = _chunk(list(range(len(columns))), max_cols)
    for chunk_idx in col_chunks:
        header = [row_label_header] + [str(columns[i]) for i in chunk_idx]
        rows = [header]
        for label, values in data_rows:
            row = [label] + [fmt.format(values[i]) if values[i] is not None and pd.notna(values[i]) else "—" for i in chunk_idx]
            rows.append(row)
        label_w = 40
        other_w = (pdf.epw - label_w) / len(chunk_idx)
        col_widths = [label_w] + [other_w] * len(chunk_idx)
        pdf.set_font("Helvetica", "", 6.8)
        with pdf.table(
            rows=rows,
            col_widths=col_widths,
            text_align=("LEFT",) + ("RIGHT",) * len(chunk_idx),
            first_row_as_headings=True,
            headings_style=FontFace(emphasis="BOLD", fill_color=(240, 240, 238), size_pt=7),
            borders_layout="HORIZONTAL_LINES",
            line_height=4.2,
            padding=1.0,
        ):
            pass
        pdf.ln(3)


def generate_pdf_report(state: dict, df: pd.DataFrame, kpis: dict, logo_path: str | None = None) -> bytes:
    pdf = ReportPDF(project_name=state["project_name"], logo_path=logo_path, orientation="P", unit="mm", format="A4")

    fmt_pct = lambda x: f"{x * 100:.1f} %" if x is not None and pd.notna(x) else "n/a"
    fmt_keur = lambda x: f"{x:,.0f} k€".replace(",", " ")
    fmt_year = lambda x: f"{x:.1f} ans" if x is not None and pd.notna(x) else "> durée de vie"

    # -----------------------------------------------------------------
    # Page 1 — Titre + Paramètres du projet
    # -----------------------------------------------------------------
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.set_text_color(*INK)
    pdf.cell(0, 12, state["project_name"], new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(*MUTED)
    pdf.cell(0, 7, "Analyse financière — Projet BESS Stand-Alone (perspective investisseur)", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 6, f"Généré le {datetime.date.today().strftime('%d/%m/%Y')}", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)

    _section_title(pdf, "1. Paramètres du projet")

    aggregator = state["aggregator"]
    _subsection_title(pdf, "Typologie du BESS")
    _kv_table(pdf, [
        ("Agrégateur", aggregator),
        ("Nombre de batteries", str(state["n_batteries"])),
        ("Puissance unitaire (MW)", f"{state['power_mw']:.2f}"),
        ("Puissance installée totale (MW)", f"{state['n_batteries'] * state['power_mw']:.2f}"),
        ("Stock (h)", f"{state['storage_h']:.1f}"),
        ("Énergie installée totale (MWh)", f"{state['n_batteries'] * state['power_mw'] * state['storage_h']:.2f}"),
        ("Cyclage (cycle/jour)", f"{state['cycles_per_day']:.1f}"),
        ("Raccordement", state["connection"]),
        ("Année de mise en service (COD)", str(state["cod_year"])),
        ("Durée de vie (années)", str(state["lifetime_years"])),
        ("Fin d'exploitation", str(kpis["end_year"])),
    ])

    _subsection_title(pdf, "Hypothèses financières")
    _kv_table(pdf, [
        ("CAPEX", f"{state['capex_k_eur_per_mwh']:.1f} k€/MWh"),
        ("Coût de raccordement", fmt_keur(kpis["connection_cost"])),
        ("OPEX O&M", f"{state['opex_om_k_eur_per_mwh_installed']:.2f} k€/MWh installé/an"),
        ("Inflation O&M", f"{state['om_inflation_rate'] * 100:.1f} %/an"),
        ("Consommation auxiliaire", f"{state['aux_volume_mwh_per_mw']:.1f} MWh/MW/an"),
        ("Coût énergie auxiliaire", f"{state['aux_cost_eur_per_mwh']:.1f} €/MWh"),
        ("Coût des pertes électriques", f"{state['loss_cost_eur_per_mwh']:.1f} €/MWh"),
        ("Assurance", f"{state['insurance_k_eur_per_mwh']:.2f} k€/MWh installé/an"),
        ("Autres coûts", f"{state['other_costs_k_eur_per_mwh']:.1f} k€/MWh installé/an"),
        ("Dégradation & vieillissement", f"{state['degradation_rate'] * 100:.1f} %/an"),
        (f"Frais d'agrégation {aggregator}", f"{state['aggregator_fees_pct'] * 100:.1f} % des {bm.FEES_BASIS[aggregator]}"),
    ])

    _subsection_title(pdf, "Financement")
    _kv_table(pdf, [
        ("CAPEX équipement BESS", fmt_keur(kpis["bess_equipment_capex"])),
        ("Coût de raccordement", fmt_keur(kpis["connection_cost"])),
        ("CAPEX total (équipement + raccordement)", fmt_keur(kpis["total_capex"])),
        ("Part fonds propres", f"{kpis['equity_share'] * 100:.0f} %"),
        ("Part dette bancaire", f"{kpis['debt_share'] * 100:.0f} %"),
        ("Montant fonds propres", fmt_keur(kpis["equity_amount"])),
        ("Montant dette bancaire", fmt_keur(kpis["debt_amount"])),
        ("Durée de la dette", f"{state['debt_duration_years']} ans"),
        ("Taux d'intérêt", f"{state['interest_rate'] * 100:.2f} %/an"),
        ("Modalité de remboursement", state["repayment_mode"]),
        ("Taux d'actualisation actionnaire", f"{state['discount_rate_equity'] * 100:.1f} %"),
        ("Taux d'actualisation projet", f"{state['discount_rate_project'] * 100:.1f} %"),
        ("Taux d'IS", f"{state['is_tax_rate'] * 100:.1f} %"),
        ("Durée d'amortissement du CAPEX", f"{state['depreciation_years']} ans"),
    ])

    # -----------------------------------------------------------------
    # Résultats & KPIs
    # -----------------------------------------------------------------
    pdf.add_page()
    _section_title(pdf, "2. Résultats & KPIs")
    _kv_table(pdf, [
        ("TRI Actionnaire (Equity IRR)", fmt_pct(kpis["equity_irr"])),
        ("VAN Actionnaire", fmt_keur(kpis["npv_equity"])),
        ("Payback actionnaire", fmt_year(kpis["payback_duration"])),
        ("MOIC actionnaire", f"{kpis['moic']:.2f}x" if pd.notna(kpis["moic"]) else "n/a"),
        ("DSCR minimum", f"{kpis['dscr_min']:.2f}x" if pd.notna(kpis["dscr_min"]) else "n/a"),
        ("DSCR moyen", f"{kpis['dscr_avg']:.2f}x" if pd.notna(kpis["dscr_avg"]) else "n/a"),
        ("Revenus cumulés (durée de vie)", fmt_keur(kpis["total_revenue"])),
        ("Coûts cumulés (durée de vie)", fmt_keur(kpis["total_costs"])),
        ("IS Actionnaire cumulé (durée de vie)", fmt_keur(kpis["total_is_actionnaire"])),
    ])

    years = df.index.tolist()
    revenues_series = [
        (label, df[column].tolist(), color)
        for (label, column), color in zip(bm.revenue_series(aggregator), [C_BLUE, C_ORANGE, C_AQUA])
    ]
    costs_series = [
        (label, (-df[column]).tolist(), color)
        for (label, column), color in zip(
            bm.cost_series(aggregator), [C_YELLOW, C_MAGENTA, C_GREEN, C_VIOLET, C_RED, C_AXIS, C_ORANGE]
        )
    ]

    gap = 4
    chart_w = (pdf.epw - gap) / 2
    y0 = pdf.get_y() + 3
    remaining_h = pdf.h - pdf.b_margin - y0
    row_h = max((remaining_h - gap) / 2, 45)
    x_left, x_right = pdf.l_margin, pdf.l_margin + chart_w + gap

    img = _stacked_bar_chart(years, revenues_series, "Revenus bruts par source (k€/an)", chart_w, row_h)
    pdf.image(img, x=x_left, y=y0, w=chart_w, h=row_h)
    img = _stacked_bar_chart(years, costs_series, "Coûts d'exploitation par poste (k€/an)", chart_w, row_h)
    pdf.image(img, x=x_right, y=y0, w=chart_w, h=row_h)

    y1 = y0 + row_h + gap
    img = _single_bar_chart(years, df["Cash-flow Actionnaire (k€)"].tolist(), C_BLUE, "Cash-flow Net (k€/an)", chart_w, row_h)
    pdf.image(img, x=x_left, y=y1, w=chart_w, h=row_h)
    img = _debt_service_chart(
        years, (-df["Intérêts dette (k€)"]).tolist(), (-df["Principal remboursé (k€)"]).tolist(),
        df["Solde de dette restant (k€)"].tolist(), "Service de la dette et solde restant (k€)", chart_w, row_h,
    )
    pdf.image(img, x=x_right, y=y1, w=chart_w, h=row_h)

    pdf.set_y(y1 + row_h)

    # -----------------------------------------------------------------
    # Tableau financier de synthèse (paysage, années en colonnes, par section)
    # -----------------------------------------------------------------
    pdf.add_page(orientation="L")
    _section_title(pdf, f"3. Tableau financier de synthèse — {years[0]}–{years[-1]}")

    for section_name, items in bm.financial_sections(aggregator).items():
        if pdf.get_y() > pdf.eph - 40:
            pdf.add_page(orientation="L")
        _subsection_title(pdf, section_name)
        data_rows = [(bm.DISPLAY_LABEL_OVERRIDES.get(item, item).replace(" (k€)", ""), df[item].tolist()) for item in items]
        _wide_table(pdf, "Poste (k€)", years, data_rows)

    # -----------------------------------------------------------------
    # Annexe : hypothèses de marché + dégradation
    # -----------------------------------------------------------------
    pdf.add_page(orientation="L")
    _section_title(pdf, "4. Annexe — Hypothèses")

    _subsection_title(pdf, f"Hypothèses de marché et TURPE ({aggregator})")
    pdf.set_font("Helvetica", "I", 7.5)
    pdf.set_text_color(*MUTED)
    pdf.multi_cell(0, 4, bm.MARKET_SOURCE[aggregator], new_x="LMARGIN", new_y="NEXT")
    pdf.set_text_color(*INK)
    pdf.ln(1)
    curves = state["curves"]
    curve_cols = [c for c in curves.columns if c != "Année"]
    data_rows = [(c, curves[c].tolist()) for c in curve_cols]
    _wide_table(pdf, "Année", curves["Année"].tolist(), data_rows, max_cols=13)

    pdf.ln(2)
    _subsection_title(pdf, "Dégradation")
    deg = state["degradation"]
    deg_cols = [c for c in deg.columns if c != "Année d'exploitation"]
    data_rows = [(c, [v * 100 for v in deg[c].tolist()]) for c in deg_cols]
    _wide_table(pdf, "Année d'exploitation", deg["Année d'exploitation"].tolist(), data_rows, max_cols=15, fmt="{:,.1f}%")

    return bytes(pdf.output())
