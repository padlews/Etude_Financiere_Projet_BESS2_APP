"""
Génération du mode d'emploi PDF de l'application — Simulateur d'analyse financière
projet BESS Stand-Alone (Andromède Consulting).
Document indépendant du projet en cours : décrit l'usage général de l'outil
(objet, paramètres ajustables, résultats/KPI, tableau financier, annexe des
hypothèses complémentaires), et non les résultats d'une simulation particulière.
Réutilise le style graphique et l'infrastructure fpdf2 de pdf_report.py.
"""

from __future__ import annotations

import datetime

import bess_model as bm
from fpdf.fonts import FontFace
from pdf_report import ACCENT, INK, MUTED, ReportPDF, _section_title, _subsection_title


def _desc_table(pdf: ReportPDF, rows: list[tuple[str, str]], col_widths=(48, 132)):
    pdf.set_font("Helvetica", "", 8)
    with pdf.table(
        col_widths=col_widths,
        text_align=("LEFT", "LEFT"),
        first_row_as_headings=False,
        borders_layout="HORIZONTAL_LINES",
        line_height=4.2,
        padding=1.2,
    ) as table:
        for label, desc in rows:
            row = table.row()
            row.cell(label)
            row.cell(desc)
    pdf.ln(2)


def _desc_table_3col(pdf: ReportPDF, rows: list[tuple[str, str, str]], col_widths=(46, 110, 24)):
    pdf.set_font("Helvetica", "", 7.6)
    with pdf.table(
        rows=[("Paramètre", "Description", "Défaut")] + rows,
        col_widths=col_widths,
        text_align=("LEFT", "LEFT", "RIGHT"),
        first_row_as_headings=True,
        headings_style=FontFace(emphasis="BOLD", fill_color=(240, 240, 238)),
        borders_layout="HORIZONTAL_LINES",
        line_height=4.0,
        padding=1.1,
    ):
        pass
    pdf.ln(2)


def generate_user_guide_pdf(logo_path: str | None = None) -> bytes:
    d = bm.default_state()
    pdf = ReportPDF(project_name="Mode d'emploi", logo_path=logo_path, orientation="P", unit="mm", format="A4")

    # -----------------------------------------------------------------
    # Page de garde
    # -----------------------------------------------------------------
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.set_text_color(*INK)
    pdf.cell(0, 12, "Mode d'emploi", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(*MUTED)
    pdf.cell(0, 7, "Simulateur d'analyse financière — Projet BESS Stand-Alone", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 6, f"Généré le {datetime.date.today().strftime('%d/%m/%Y')}", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)

    _section_title(pdf, "1. Objet du simulateur")
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(*INK)
    pdf.multi_cell(
        0, 4.6,
        "Cet outil évalue la pertinence financière d'un projet de stockage par batteries (BESS) "
        "stand-alone, du point de vue de l'investisseur (actionnaire). Il s'appuie sur la modélisation "
        "technico-économique du business plan de référence Tilt Energy (revenus de marché MECAPA, Trading "
        "DA/ID/MA et Services Système, dégradation annuelle, coûts TURPE, O&M, auxiliaires et pertes) et y "
        "ajoute la brique financement (fonds propres / dette bancaire) et fiscalité (impôt sur les sociétés), "
        "absentes du fichier Excel source. Symphonics ou Bohr Energie peuvent être sélectionnés à la place de TILT, "
        "avec son propre prévisionnel de revenus, de recharge et de TURPE.\n\n"
        "Le projet étant systématiquement financé par emprunt bancaire, tous les indicateurs de rentabilité "
        "et tableaux de trésorerie sont présentés selon la seule perspective actionnaire (après service de "
        "la dette et IS) : c'est la trésorerie réellement distribuable sous forme de dividendes.\n\n"
        "L'application se compose d'une barre latérale d'hypothèses ajustables et de quatre onglets : "
        "Résultats & KPIs, Tableau financier, Hypothèses de marché et Annexe. Un bouton permet à tout moment "
        "d'exporter un rapport PDF complet de la simulation en cours.",
    )
    pdf.ln(3)

    # -----------------------------------------------------------------
    # Paramètres ajustables
    # -----------------------------------------------------------------
    pdf.add_page()
    _section_title(pdf, "2. Paramètres ajustables (barre latérale)")

    _subsection_title(pdf, "Agrégateur")
    _desc_table_3col(pdf, [
        ("Agrégateur (TILT / Symphonics / Bohr Energie)", "Charge les revenus de marché, le TURPE et les frais propres à l'agrégateur. Les OPEX et la dégradation sont communs à tous. Bohr option B : revenu minimum garanti, frais de 20 % ; option A : frais de 10 %, sans garantie. TURPE estimé pour Symphonics en HTA et Bohr en BT", d["aggregator"]),
    ])

    _subsection_title(pdf, "Typologie du BESS")
    _desc_table_3col(pdf, [
        ("Nombre de batteries", "Nombre d'unités de stockage identiques composant le projet", str(d["n_batteries"])),
        ("Puissance unitaire (MW)", "Puissance nominale d'une batterie", f"{d['power_mw']:.2f}"),
        ("Stock (h)", "Durée de stockage (énergie/puissance) ; courbes de prix et dégradation par défaut calibrées pour 2h", f"{d['storage_h']:.1f}"),
        ("Cyclage (cycle/jour)", "Nombre de cycles de charge/décharge quotidiens ; hypothèses de revenus par défaut calibrées pour 1,5 cycle/j", f"{d['cycles_per_day']:.1f}"),
        ("Raccordement (BT/HTA)", "Niveau de tension du raccordement réseau ; détermine le barème TURPE appliqué", d["connection"]),
    ])

    _subsection_title(pdf, "Calendrier du projet")
    _desc_table_3col(pdf, [
        ("Année de mise en service (COD)", "Année de démarrage de l'exploitation commerciale", str(d["cod_year"])),
        ("Durée de vie (années)", "Durée d'exploitation du projet ; détermine l'horizon du tableau financier", str(d["lifetime_years"])),
        ("Part captée 1ère année (%)", "Prorata des revenus perçus la 1ère année, selon le mois de mise en service", f"{d['first_year_capture_share']*100:.0f} %"),
    ])

    _subsection_title(pdf, "CAPEX / OPEX")
    _desc_table_3col(pdf, [
        ("CAPEX (k€/MWh)", "Coût d'investissement initial par MWh installé (équipement BESS)", f"{d['capex_k_eur_per_mwh']:.1f}"),
        ("Coût de raccordement (k€)", "Coût forfaitaire de raccordement au réseau électrique (montant total en k€). Ajouté au CAPEX l'année d'investissement, financé selon la structure fonds propres / dette et amorti sur la durée d'amortissement du CAPEX", f"{d['connection_cost_k_eur']:.0f}"),
        ("OPEX O&M (k€/MWh installé/an)", "Coût de maintenance annuel", f"{d['opex_om_k_eur_per_mwh_installed']:.2f}"),
        ("Inflation O&M (%/an)", "Taux d'inflation appliqué au coût O&M chaque année d'exploitation", f"{d['om_inflation_rate']*100:.1f} %"),
        ("Consommation auxiliaire (MWh/MW/an)", "Énergie consommée par les systèmes auxiliaires (refroidissement, etc.)", f"{d['aux_volume_mwh_per_mw']:.1f}"),
        ("Coût énergie auxiliaire (€/MWh)", "Coût unitaire de l'énergie auxiliaire consommée", f"{d['aux_cost_eur_per_mwh']:.1f}"),
        ("Coût des pertes électriques (€/MWh)", "Coût unitaire lié aux pertes de conversion (charge/décharge)", f"{d['loss_cost_eur_per_mwh']:.1f}"),
        ("Assurance (k€/MWh installé/an)", "Coût d'assurance annuel", f"{d['insurance_k_eur_per_mwh']:.2f}"),
        ("Autres coûts (k€/MWh installé/an)", "Poste de coût optionnel additionnel", f"{d['other_costs_k_eur_per_mwh']:.1f}"),
        ("Dégradation & vieillissement (%/an)", "Perte annuelle de capacité de la batterie, commune à tous les agrégateurs (valeur TILT par défaut). Au-delà de cette valeur, les revenus de marché baissent aussi", f"{d['degradation_rate']*100:.1f} %"),
        ("Frais d'agrégation (%)", "Commission de l'agrégateur, appliquée aux revenus bruts nets de la part variable du TURPE (TILT), aux revenus bruts (Symphonics) ou aux revenus hors MECAPA (Bohr)", f"{d['aggregator_fees_pct']*100:.1f} %"),
    ])

    pdf.add_page()
    _subsection_title(pdf, "Financement (fonds propres / dette)")
    _desc_table_3col(pdf, [
        ("Part fonds propres (%)", "Part du CAPEX financée en fonds propres (le solde est financé par dette bancaire)", f"{d['equity_share']*100:.0f} %"),
        ("Durée de la dette (années)", "Durée de remboursement de l'emprunt", f"{d['debt_duration_years']} ans"),
        ("Taux d'intérêt (%/an)", "Taux d'intérêt annuel de la dette bancaire", f"{d['interest_rate']*100:.2f} %"),
        ("Modalité de remboursement", "Annuité constante, amortissement linéaire, ou in fine (bullet)", d["repayment_mode"]),
        ("Taux d'actualisation actionnaire (%)", "Taux utilisé pour le calcul de la VAN Actionnaire", f"{d['discount_rate_equity']*100:.1f} %"),
        ("Taux d'actualisation projet (%)", "Taux utilisé pour le calcul de la VAN Projet (non levier, calcul interne)", f"{d['discount_rate_project']*100:.1f} %"),
    ])

    _subsection_title(pdf, "Fiscalité (IS)")
    _desc_table_3col(pdf, [
        ("Taux d'IS (%)", "Taux d'impôt sur les sociétés", f"{d['is_tax_rate']*100:.1f} %"),
        ("Durée d'amortissement du CAPEX (années)", "Durée d'amortissement linéaire comptable du CAPEX, base du calcul de l'IS", f"{d['depreciation_years']} ans"),
    ])
    pdf.set_font("Helvetica", "I", 7.5)
    pdf.set_text_color(*MUTED)
    pdf.multi_cell(
        0, 4,
        "L'IS déduit les intérêts d'emprunt de la base imposable (bouclier fiscal de la dette) et réduit "
        "directement la trésorerie actionnaire. Aucun report en avant des déficits n'est modélisé.",
    )
    pdf.ln(2)

    _subsection_title(pdf, "Hypothèses de marché (onglet dédié, non dans la barre latérale)")
    pdf.set_font("Helvetica", "", 8)
    pdf.set_text_color(*INK)
    pdf.multi_cell(
        0, 4.4,
        "Éditables sous forme de tableaux dans l'onglet « Hypothèses de marché » : courbes annuelles "
        "2026-2050 (indexation TURPE, TURPE BT/HTA fixe et variable, prix MECAPA/Trading/SSY — fournies/"
        "validées par l'agrégateur TILT), courbe de dégradation sur 15 années d'exploitation (énergie, DoD, "
        "rendement aller-retour, disponibilité), et table de décote de marché MECAPA selon le stock "
        "équivalent (h). Avec Symphonics, les courbes couvrent 2027-2041 : revenus bruts, coût de recharge et "
        "TURPE. Au-delà des bornes de ces tables, la dernière valeur connue est reconduite.",
    )
    pdf.ln(2)

    # -----------------------------------------------------------------
    # Résultats & KPI
    # -----------------------------------------------------------------
    pdf.add_page()
    _section_title(pdf, "3. Résultats & KPIs")
    pdf.set_font("Helvetica", "", 8)
    pdf.set_text_color(*INK)
    pdf.multi_cell(0, 4.4, "Synthèse investisseur affichée en haut de l'onglet « Résultats & KPIs » :")
    pdf.ln(1)

    _desc_table(pdf, [
        ("TRI Actionnaire (Equity IRR)", "Taux de rentabilité interne des flux de trésorerie actionnaire (après dette et IS)"),
        ("VAN Actionnaire", "Valeur actuelle nette des flux actionnaire, au taux d'actualisation actionnaire"),
        ("Payback actionnaire", "Durée nécessaire pour que la trésorerie actionnaire cumulée redevienne positive"),
        ("MOIC actionnaire", "Multiple sur capital investi : total des distributions perçues / fonds propres investis"),
        ("CAPEX total", "Coût d'investissement total du projet"),
        ("Fonds propres investis / Dette bancaire", "Répartition du financement du CAPEX"),
        ("DSCR minimum", "Ratio de couverture du service de la dette (EBITDA / service de la dette) le plus faible sur la durée"),
        ("Trésorerie cumulée (distribuable)", "Cash-flow actionnaire cumulé net d'IS sur toute la durée de vie — montant distribuable en dividendes"),
        ("Revenus cumulés / Coûts cumulés", "Total des revenus bruts et des coûts d'exploitation sur la durée de vie"),
        ("IS cumulé (durée de vie)", "Total de l'impôt sur les sociétés payé sur la durée de vie"),
    ], col_widths=(52, 128))

    pdf.ln(1)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.set_text_color(*INK)
    pdf.cell(0, 6, "Graphiques associés :", new_x="LMARGIN", new_y="NEXT")
    _desc_table(pdf, [
        ("Revenus bruts par source", "Répartition annuelle MECAPA / Trading (DA/ID/MA) / Services Système (SSY) ; total seul pour Symphonics"),
        ("Coûts d'exploitation par poste", "Répartition annuelle TURPE / O&M / Frais d'agrégation / Auxiliaires & pertes / Assurance / Autres coûts (et recharge pour Symphonics)"),
        ("Cash-flow Net", "Cash-flow actionnaire annuel (après dette et IS)"),
        ("Service de la dette et solde restant", "Intérêts et principal remboursés chaque année, et solde de dette restant dû"),
    ], col_widths=(52, 128))

    # -----------------------------------------------------------------
    # Tableau financier
    # -----------------------------------------------------------------
    pdf.add_page()
    _section_title(pdf, "4. Tableau financier de synthèse")
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(*INK)
    pdf.multi_cell(
        0, 4.6,
        "Dans l'onglet « Tableau financier », les années sont présentées en colonnes et les postes en "
        "lignes, regroupés en 5 sections couvrant l'intégralité de la durée de vie du projet, depuis "
        "l'année d'investissement (CAPEX) :",
    )
    pdf.ln(2)
    _desc_table(pdf, [
        ("Échéancier emprunt", "Tirage de la dette, intérêts, principal remboursé, service de la dette, solde restant dû"),
        ("Revenus", "Revenus MECAPA, Trading, Services Système et total des revenus bruts"),
        ("Charges", "CAPEX, TURPE, O&M, frais d'agrégation, recharge (Symphonics), auxiliaires & pertes, assurance, autres coûts, total des coûts"),
        ("Résultat Financier", "EBITDA et amortissement du CAPEX"),
        ("Cash flow & Trésorerie", "IS, Cash-flow et Cash-flow cumulé — perspective actionnaire uniquement"),
    ], col_widths=(48, 132))
    pdf.ln(2)
    pdf.set_font("Helvetica", "", 8.5)
    pdf.multi_cell(
        0, 4.6,
        "Le détail complet (y compris les données techniques et le calcul non-levier interne) est "
        "téléchargeable au format CSV via le bouton en bas de cet onglet. Un bouton « Imprimer / Télécharger "
        "le rapport PDF », accessible depuis n'importe quel onglet, génère un rapport complet de la "
        "simulation en cours (paramètres, résultats & KPI, tableau financier, annexe des hypothèses de "
        "marché et de dégradation).",
    )

    # -----------------------------------------------------------------
    # Annexe
    # -----------------------------------------------------------------
    pdf.add_page()
    _section_title(pdf, "5. Annexe — Autres hypothèses et paramètres (synthèse)")
    _desc_table(pdf, [
        ("Source des données de marché", "TILT : Clean Horizon, S1 2026. Symphonics : prévisionnel du 09/11/2026, scénario central. Bohr Energie : étude d'octobre 2026, scénario médian"),
        ("Horizon des courbes de marché/TURPE", "2026–2050 ; au-delà, la dernière valeur connue est reconduite"),
        ("Horizon de la courbe de dégradation", "15 années d'exploitation ; au-delà, la dernière valeur connue est maintenue constante"),
        ("Table de décote MECAPA", "Coefficient de stock et coefficient filière, interpolés selon le stock équivalent (h) du projet"),
        ("Typologie de référence", "Actif 2h / 1,5 cycle par jour (les courbes par défaut sont calibrées pour ce profil)"),
        ("Perspective de calcul", "Actionnaire uniquement (le projet est systématiquement financé par emprunt bancaire)"),
        ("Impôt sur les sociétés", "Amortissement linéaire du CAPEX ; pas de report en avant des déficits fiscaux"),
        ("Écarts vs fichier Excel source", "TURPE et « Autres coûts » bornés à la période d'exploitation (le fichier source laissait le TURPE se poursuivre après la fin d'exploitation par effet de bord d'une formule non bornée)"),
        ("Document confidentiel", "Andromède Consulting — usage interne"),
    ], col_widths=(48, 132))

    pdf.ln(2)
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_text_color(*INK)
    pdf.cell(0, 7, "Glossaire", new_x="LMARGIN", new_y="NEXT")
    glossary = [
        ("MECAPA", "Mécanisme de capacité géré par RTE"),
        ("DA / ID / MA", "Marchés Day-Ahead / Intraday / Mécanisme d'Ajustement (réserve tertiaire)"),
        ("SSY", "Services Système — réserves primaire et secondaire (FCR et aFRR)"),
        ("DoD", "Depth of Discharge — profondeur de décharge"),
        ("TURPE", "Tarif d'Utilisation du Réseau Public d'Électricité"),
        ("COD", "Commercial Operation Date — mise en service"),
        ("DSCR", "Debt Service Coverage Ratio — EBITDA / service de la dette"),
        ("MOIC", "Multiple on Invested Capital"),
        ("TRI / VAN", "Taux de Rentabilité Interne / Valeur Actuelle Nette (IRR / NPV)"),
        ("IS", "Impôt sur les Sociétés"),
    ]
    _desc_table(pdf, glossary, col_widths=(35, 145))

    return bytes(pdf.output())
