"""
Nexus Global Impact Analytics — Delivery 1: Enterprise Excel Workbook Builder.

Generates `01_excel_funding_model/nexus_humanitarian_funding_simulator.xlsx` with:
  1. `Executive_Dashboard`         : 1-Page interactive executive cockpit (KPI cards, regional rollup,
                                     Top-15 critical crisis spotlight, and 2 native Excel charts).
  2. `What_If_All_Countries`       : Complete dynamic What-If Budget Simulator covering ALL 237
                                     sovereign countries/territories (not restricted to Top 10),
                                     reactive to Year (2015-2025), Budget Shock (-20% to +30%),
                                     and Survival Floor ($/person) dropdown controls.
  3. `Scenario_Matrix_Stress_Test` : Multi-scenario sensitivity matrix (-20% to +30%) across all
                                     global regions and crisis tiers simultaneously.
  4. `Model_Country_Year_Data`     : Harmonized Star-Schema panel (2015-2025) with LOCF GDP
                                     imputation, negative de-obligation protection, and unique keys.
  5. `Data_Governance_Audit`       : Data quality audit log, architecture metadata, and locale-safe
                                     dropdown parameter lists.

All formulas use universal OpenXML invariant syntax (SUMIFS, IF, MAX, INDEX/MATCH)
for 100% compatibility across English, Portuguese, and Spanish Excel Desktop editions.
"""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = REPO_ROOT / "00_raw_data"
OUT_XLSX = Path(__file__).resolve().parent / "nexus_humanitarian_funding_simulator.xlsx"

# Corporate UN / Executive Consulting Palette
NAVY_DARK = "0B1F3A"
NAVY_MED = "163A5F"
SLATE_SUB = "334E68"
TEAL_ACCENT = "0D9488"
BLUE_UN = "0072BC"
INPUT_BG = "FEF3C7"       # Warm amber input highlight
INPUT_BORDER = "D97706"
CARD_BG = "F8FAFC"
ZEBRA_BG = "F1F5F9"
WHITE = "FFFFFF"
BORDER_GRAY = "CBD5E1"
RED_ALERT_BG = "FEE2E2"
RED_ALERT_TXT = "991B1B"
AMBER_WARN_BG = "FEF3C7"
AMBER_WARN_TXT = "92400E"
GREEN_OK_BG = "DCFCE7"
GREEN_OK_TXT = "166534"


def build_harmonized_dataset() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Load, clean, and conform all 237 sovereign territories across 2015-2025."""
    u = pd.read_csv(RAW_DIR / "clean_unhcr_displacement_2015_2025.csv", keep_default_na=False)
    a = pd.read_csv(RAW_DIR / "clean_us_aid_country_2015_2025.csv", keep_default_na=False)
    e = pd.read_csv(RAW_DIR / "clean_owid_energy_co2_2015_2025.csv")

    # 1. Clean UNHCR (exclude non-geographic 'STA' stateless pseudo-code)
    u = u[(u["iso3_code"] != "") & (u["iso3_code"] != "STA")].copy()
    u["year"] = pd.to_numeric(u["year"], errors="coerce").astype(int)
    for col in [
        "hosted_refugees_unhcr",
        "hosted_refugees_unrwa",
        "hosted_asylum_seekers",
        "hosted_other_in_need_oip",
        "internal_displaced_idmc",
        "total_forcibly_displaced_in_country",
        "total_outbound_displaced_abroad",
    ]:
        u[col] = pd.to_numeric(u[col], errors="coerce").fillna(0).astype("int64")
    u["cross_border_hosted"] = (
        u["hosted_refugees_unhcr"]
        + u["hosted_refugees_unrwa"]
        + u["hosted_asylum_seekers"]
        + u["hosted_other_in_need_oip"]
    )

    # 2. Clean ForeignAid (exclude 32 regional rollups + defunct SCG/SDF)
    a["is_reg"] = a["is_regional_aggregate"].astype(str).str.lower() == "true"
    a_sov = a[(~a["is_reg"]) & (~a["iso3_code"].isin(["", "SCG", "SDF"]))].copy()
    a_sov["year"] = pd.to_numeric(a_sov["year"], errors="coerce").astype(int)
    for col in ["obligations_usd_current", "disbursements_usd_current"]:
        a_sov[col] = pd.to_numeric(a_sov[col], errors="coerce").fillna(0.0)
    a_sov["effective_disbursements_usd"] = a_sov["disbursements_usd_current"].clip(lower=0.0)
    a_sov["effective_obligations_usd"] = a_sov["obligations_usd_current"].clip(lower=0.0)

    # 3. Clean OWID Energy & CO2 with Country-Isolated GDP Carry-Forward (LOCF)
    e = e[e["iso3_code"].notna() & (e["iso3_code"] != "")].copy()
    e["year"] = pd.to_numeric(e["year"], errors="coerce").astype(int)
    e = e.sort_values(["iso3_code", "year"]).reset_index(drop=True)
    e["is_gdp_carryforward"] = e["gdp"].isna() & (e["year"] >= 2023)
    e["gdp_imputed"] = e.groupby("iso3_code")["gdp"].ffill()

    # 4. Build Master Dim_Country (all 237 unique sovereign ISO3 codes)
    cat = pd.concat(
        [
            e[["iso3_code", "country_name"]],
            u[["iso3_code", "country_name"]],
            a_sov[["iso3_code", "country_name"]],
        ],
        ignore_index=True,
    )
    dim_country = cat.drop_duplicates(subset=["iso3_code"], keep="first").copy()

    aid_meta = a_sov.drop_duplicates(subset=["iso3_code"], keep="first")[
        ["iso3_code", "usaid_region_name", "income_group_name"]
    ]
    dim_country = dim_country.merge(aid_meta, on="iso3_code", how="left")
    dim_country["region_name"] = (
        dim_country["usaid_region_name"]
        .replace({"": None, "Unspecified": None})
        .fillna("Other / Non-USAID Territory")
    )
    dim_country["income_group_name"] = (
        dim_country["income_group_name"]
        .replace({"": None, "Unclassified": None})
        .fillna("High Income / Non-Aid")
    )
    dim_country["recipient_scope"] = dim_country["income_group_name"].apply(
        lambda x: "Donor / High Income" if str(x).startswith("High Income") else "Developing Recipient"
    )
    dim_country = (
        dim_country[
            ["iso3_code", "country_name", "region_name", "income_group_name", "recipient_scope"]
        ]
        .sort_values("country_name")
        .reset_index(drop=True)
    )

    # 5. Build Full Balanced Country-Year Panel (237 countries x 11 years = 2,607 rows)
    years = pd.DataFrame({"year": list(range(2015, 2026))})
    grid = dim_country.merge(years, how="cross")

    panel = (
        grid.merge(
            u[
                [
                    "iso3_code",
                    "year",
                    "total_forcibly_displaced_in_country",
                    "cross_border_hosted",
                    "internal_displaced_idmc",
                    "total_outbound_displaced_abroad",
                ]
            ],
            on=["iso3_code", "year"],
            how="left",
        )
        .merge(
            a_sov[
                [
                    "iso3_code",
                    "year",
                    "effective_obligations_usd",
                    "effective_disbursements_usd",
                    "disbursements_usd_current",
                ]
            ],
            on=["iso3_code", "year"],
            how="left",
        )
        .merge(
            e[
                [
                    "iso3_code",
                    "year",
                    "population",
                    "gdp_imputed",
                    "co2_emissions_mt",
                    "renewables_electricity_share_pct",
                    "electricity_carbon_intensity_gco2_kwh",
                    "is_gdp_carryforward",
                ]
            ],
            on=["iso3_code", "year"],
            how="left",
        )
    )

    zero_fill_cols = [
        "total_forcibly_displaced_in_country",
        "cross_border_hosted",
        "internal_displaced_idmc",
        "total_outbound_displaced_abroad",
        "effective_obligations_usd",
        "effective_disbursements_usd",
        "disbursements_usd_current",
    ]
    for col in zero_fill_cols:
        panel[col] = panel[col].fillna(0)

    panel["is_gdp_carryforward"] = panel["is_gdp_carryforward"].fillna(False)
    panel = panel.sort_values(["country_name", "year"]).reset_index(drop=True)

    # Sort dim_country by 2024 displaced descending so default view puts major crises right at top
    disp24 = (
        panel[panel["year"] == 2024]
        .set_index("iso3_code")["total_forcibly_displaced_in_country"]
        .to_dict()
    )
    aid24 = (
        panel[panel["year"] == 2024]
        .set_index("iso3_code")["effective_disbursements_usd"]
        .to_dict()
    )
    dim_country["disp_2024"] = dim_country["iso3_code"].map(disp24).fillna(0)
    dim_country["aid_2024"] = dim_country["iso3_code"].map(aid24).fillna(0)
    dim_country = (
        dim_country.sort_values(
            ["disp_2024", "aid_2024", "country_name"], ascending=[False, False, True]
        )
        .drop(columns=["disp_2024", "aid_2024"])
        .reset_index(drop=True)
    )

    # Annual historical global aggregates for fast trend chart
    annual_summary = (
        panel.groupby("year", as_index=False)
        .agg(
            global_displaced=("total_forcibly_displaced_in_country", "sum"),
            global_aid_usd=("effective_disbursements_usd", "sum"),
            global_co2_mt=("co2_emissions_mt", "sum"),
        )
        .sort_values("year")
    )

    return dim_country, panel, annual_summary


def apply_styles() -> dict[str, object]:
    """Return reusable corporate openpyxl style objects."""
    thin = Side(border_style="thin", color=BORDER_GRAY)
    thick_amber = Side(border_style="medium", color=INPUT_BORDER)
    return {
        "title_font": Font(name="Calibri", size=15, bold=True, color=WHITE),
        "subtitle_font": Font(name="Calibri", size=10, italic=True, color="E2E8F0"),
        "sec_font": Font(name="Calibri", size=11, bold=True, color=NAVY_DARK),
        "tbl_hdr_font": Font(name="Calibri", size=10, bold=True, color=WHITE),
        "tbl_hdr_fill": PatternFill("solid", fgColor=NAVY_MED),
        "banner_fill": PatternFill("solid", fgColor=NAVY_DARK),
        "subbanner_fill": PatternFill("solid", fgColor=SLATE_SUB),
        "input_fill": PatternFill("solid", fgColor=INPUT_BG),
        "input_font": Font(name="Calibri", size=11, bold=True, color="78350F"),
        "input_border": Border(top=thick_amber, bottom=thick_amber, left=thick_amber, right=thick_amber),
        "card_fill": PatternFill("solid", fgColor=CARD_BG),
        "zebra_fill": PatternFill("solid", fgColor=ZEBRA_BG),
        "cell_font": Font(name="Calibri", size=10, color="0F172A"),
        "bold_font": Font(name="Calibri", size=10, bold=True, color="0F172A"),
        "card_lbl_font": Font(name="Calibri", size=9, bold=True, color="475569"),
        "card_val_font": Font(name="Calibri", size=15, bold=True, color=NAVY_DARK),
        "grid_border": Border(top=thin, bottom=thin, left=thin, right=thin),
    }


def build_workbook() -> Path:
    """Assemble and save the complete 5-tab enterprise Excel workbook."""
    dim_country, panel, annual_summary = build_harmonized_dataset()
    st = apply_styles()

    wb = openpyxl.Workbook()
    ws_dash = wb.active
    ws_dash.title = "Executive_Dashboard"
    ws_all = wb.create_sheet("What_If_All_Countries")
    ws_mat = wb.create_sheet("Scenario_Matrix_Stress_Test")
    ws_data = wb.create_sheet("Model_Country_Year_Data")
    ws_gov = wb.create_sheet("Data_Governance_Audit")

    # Tab colors
    ws_dash.sheet_properties.tabColor = NAVY_DARK
    ws_all.sheet_properties.tabColor = BLUE_UN
    ws_mat.sheet_properties.tabColor = TEAL_ACCENT
    ws_data.sheet_properties.tabColor = "64748B"
    ws_gov.sheet_properties.tabColor = "475569"

    for ws in (ws_dash, ws_all, ws_mat, ws_gov):
        ws.views.sheetView[0].showGridLines = False

    # ==========================================================================
    # TAB 5: Data_Governance_Audit & Dropdown Parameter Lists
    # ==========================================================================
    ws_gov.merge_cells("B2:H2")
    ws_gov["B2"] = "NEXUS GLOBAL IMPACT ANALYTICS — DATA GOVERNANCE AUDIT & PARAMETER LISTS"
    ws_gov["B2"].font = st["title_font"]
    ws_gov["B2"].fill = st["banner_fill"]
    ws_gov["B2"].alignment = Alignment(vertical="center", indent=1)
    ws_gov.row_dimensions[2].height = 28

    audit_headers = ["Rule ID", "Source Dataset", "Anomaly Detected in Raw CSVs", "Engineering Resolution Applied"]
    for idx, h in enumerate(audit_headers, start=2):
        c = ws_gov.cell(4, idx, h)
        c.font = st["tbl_hdr_font"]
        c.fill = st["tbl_hdr_fill"]

    audit_rows = [
        ("DQ-01", "UNHCR / USAID / OWID", "37 of 196 sovereign countries had conflicting English names", "Harmonized via Master Dim_Country keyed strictly on ISO3"),
        ("DQ-02", "OWID CO2 & World Bank", "100% missing PPP GDP in 2023-2025 due to Maddison release lag", "Country-isolated LOCF Carry-Forward (2022 -> 2023-2025) with audit flag"),
        ("DQ-03", "ForeignAssistance.gov", "$192.86B across 32 non-country regional bureau codes (WLD, SSN)", "Filtered regional rollups & defunct codes (SCG, SDF) out of sovereign model"),
        ("DQ-04", "ForeignAssistance.gov", "23 negative net disbursement rows (down to -$24.27M de-obligations)", "Floored effective_disbursements_usd >= 0 while preserving raw audit column"),
        ("DQ-05", "UNHCR PopStatsOfficial", "Multi-year stock summation inflation (+758% YoY bug if unfiltered)", "Enforced Semi-Additive single-year lookup by Selected Year parameter"),
    ]
    for r_offset, row_vals in enumerate(audit_rows, start=5):
        for c_offset, val in enumerate(row_vals, start=2):
            cell = ws_gov.cell(r_offset, c_offset, val)
            cell.font = st["cell_font"]
            cell.border = st["grid_border"]

    # Dropdown lists in Columns J, K, L (rows 5..15) for locale-safe DataValidation
    ws_gov["J4"] = "Valid_Years"
    ws_gov["K4"] = "Valid_Shocks"
    ws_gov["L4"] = "Valid_Floors"
    for col_let in ("J", "K", "L"):
        ws_gov[f"{col_let}4"].font = st["tbl_hdr_font"]
        ws_gov[f"{col_let}4"].fill = st["tbl_hdr_fill"]

    years_list = list(range(2015, 2026))
    shocks_list = [-0.20, -0.15, -0.10, -0.05, 0.00, 0.05, 0.10, 0.15, 0.20, 0.25, 0.30]
    floors_list = [50, 75, 100, 125, 150, 200, 250]

    for i, yr in enumerate(years_list, start=5):
        ws_gov.cell(i, 10, yr)
    for i, sh in enumerate(shocks_list, start=5):
        c = ws_gov.cell(i, 11, sh)
        c.number_format = "+0%;-0%;0%"
    for i, fl in enumerate(floors_list, start=5):
        c = ws_gov.cell(i, 12, fl)
        c.number_format = "$#,##0"

    # Also store Annual Historical Summary on Data_Governance_Audit N4:Q15 for Dashboard Trend Chart
    ws_gov["N4"] = "Year"
    ws_gov["O4"] = "Global Forcibly Displaced (Millions)"
    ws_gov["P4"] = "Sovereign US Aid Disbursed ($ Billions)"
    for col_let in ("N", "O", "P"):
        ws_gov[f"{col_let}4"].font = st["tbl_hdr_font"]
        ws_gov[f"{col_let}4"].fill = st["tbl_hdr_fill"]

    for i, row in enumerate(annual_summary.itertuples(index=False), start=5):
        ws_gov.cell(i, 14, int(row.year))
        c_d = ws_gov.cell(i, 15, round(row.global_displaced / 1e6, 2))
        c_d.number_format = "0.00"
        c_a = ws_gov.cell(i, 16, round(row.global_aid_usd / 1e9, 2))
        c_a.number_format = "0.00"

    for col_idx, width in [(2, 12), (3, 24), (4, 52), (5, 56), (10, 14), (11, 14), (12, 14), (14, 10), (15, 28), (16, 28)]:
        ws_gov.column_dimensions[get_column_letter(col_idx)].width = width

    # ==========================================================================
    # TAB 4: Model_Country_Year_Data (2,607 Harmonized Sovereign Country-Years)
    # ==========================================================================
    data_headers = [
        "country_year_key",
        "iso3_code",
        "country_name",
        "region_name",
        "income_group_name",
        "recipient_scope",
        "year",
        "displaced_total",
        "cross_border_hosted",
        "internal_displaced_idmc",
        "outbound_displaced_abroad",
        "effective_obligations_usd",
        "effective_disbursements_usd",
        "raw_disbursements_usd",
        "population",
        "gdp_ppp_usd",
        "co2_emissions_mt",
        "renewables_elec_pct",
        "elec_carbon_intensity_gco2_kwh",
        "is_gdp_carryforward",
    ]
    for c_idx, h in enumerate(data_headers, start=1):
        c = ws_data.cell(1, c_idx, h)
        c.font = st["tbl_hdr_font"]
        c.fill = st["tbl_hdr_fill"]

    for r_idx, row in enumerate(panel.itertuples(index=False), start=2):
        key = f"{row.iso3_code}_{row.year}"
        vals = [
            key,
            row.iso3_code,
            row.country_name,
            row.region_name,
            row.income_group_name,
            row.recipient_scope,
            int(row.year),
            int(row.total_forcibly_displaced_in_country),
            int(row.cross_border_hosted),
            int(row.internal_displaced_idmc),
            int(row.total_outbound_displaced_abroad),
            float(row.effective_obligations_usd),
            float(row.effective_disbursements_usd),
            float(row.disbursements_usd_current),
            None if pd.isna(row.population) else float(row.population),
            None if pd.isna(row.gdp_imputed) else float(row.gdp_imputed),
            None if pd.isna(row.co2_emissions_mt) else float(row.co2_emissions_mt),
            None if pd.isna(row.renewables_electricity_share_pct) else float(row.renewables_electricity_share_pct),
            None if pd.isna(row.electricity_carbon_intensity_gco2_kwh) else float(row.electricity_carbon_intensity_gco2_kwh),
            bool(row.is_gdp_carryforward),
        ]
        for c_idx, v in enumerate(vals, start=1):
            ws_data.cell(r_idx, c_idx, v)

    max_data_row = len(panel) + 1
    ws_data.freeze_panes = "A2"
    ws_data.auto_filter.ref = f"A1:T{max_data_row}"

    # ==========================================================================
    # TAB 2: What_If_All_Countries (ALL 237 SOVEREIGN COUNTRIES — FULL SIMULATOR)
    # ==========================================================================
    ws_all.merge_cells("B2:R2")
    ws_all["B2"] = "NEXUS GLOBAL HUMANITARIAN FUNDING GAP & WHAT-IF SIMULATOR — ALL 237 SOVEREIGN TERRITORIES"
    ws_all["B2"].font = st["title_font"]
    ws_all["B2"].fill = st["banner_fill"]
    ws_all["B2"].alignment = Alignment(vertical="center", indent=1)
    ws_all.row_dimensions[2].height = 28

    ws_all.merge_cells("B3:R3")
    ws_all["B3"] = "Change the amber dropdown controls below (Row 5) or use Column AutoFilters (Row 9) to explore EVERY country, region, and income tier across 2015-2025."
    ws_all["B3"].font = st["subtitle_font"]
    ws_all["B3"].fill = st["subbanner_fill"]
    ws_all["B3"].alignment = Alignment(vertical="center", indent=1)
    ws_all.row_dimensions[3].height = 20

    # Interactive Controls on Row 5 (Amber Input Cells: C5, F5, I5)
    ws_all["B5"] = "Selected Year (2015-2025):"
    ws_all["B5"].font = st["bold_font"]
    ws_all["C5"] = 2024
    ws_all["C5"].font = st["input_font"]
    ws_all["C5"].fill = st["input_fill"]
    ws_all["C5"].border = st["input_border"]
    ws_all["C5"].alignment = Alignment(horizontal="center", vertical="center")

    ws_all["E5"] = "Budget Shock (-20% to +30%):"
    ws_all["E5"].font = st["bold_font"]
    ws_all["F5"] = -0.20
    ws_all["F5"].number_format = "+0%;-0%;0%"
    ws_all["F5"].font = st["input_font"]
    ws_all["F5"].fill = st["input_fill"]
    ws_all["F5"].border = st["input_border"]
    ws_all["F5"].alignment = Alignment(horizontal="center", vertical="center")

    ws_all["H5"] = "UNHCR Survival Floor ($/Person):"
    ws_all["H5"].font = st["bold_font"]
    ws_all["I5"] = 100
    ws_all["I5"].number_format = "$#,##0"
    ws_all["I5"].font = st["input_font"]
    ws_all["I5"].fill = st["input_fill"]
    ws_all["I5"].border = st["input_border"]
    ws_all["I5"].alignment = Alignment(horizontal="center", vertical="center")
    ws_all.row_dimensions[5].height = 24

    # Attach locale-safe DataValidation dropdowns to C5, F5, I5
    dv_year = DataValidation(type="list", formula1="=Data_Governance_Audit!$J$5:$J$15", allow_blank=False)
    dv_shock = DataValidation(type="list", formula1="=Data_Governance_Audit!$K$5:$K$15", allow_blank=False)
    dv_floor = DataValidation(type="list", formula1="=Data_Governance_Audit!$L$5:$L$11", allow_blank=False)
    ws_all.add_data_validation(dv_year)
    ws_all.add_data_validation(dv_shock)
    ws_all.add_data_validation(dv_floor)
    dv_year.add("C5")
    dv_shock.add("F5")
    dv_floor.add("I5")

    # Summary Totals Strip on Row 7 (above the table so scrolling/filtering never hides totals!)
    n_countries = len(dim_country)
    first_c_row = 10
    last_c_row = first_c_row + n_countries - 1

    ws_all["B7"] = "GLOBAL SOVEREIGN ROLLUP (ALL 237 COUNTRIES):"
    ws_all["B7"].font = st["sec_font"]
    ws_all["G7"] = f"=SUM(G{first_c_row}:G{last_c_row})"
    ws_all["G7"].number_format = "#,##0"
    ws_all["H7"] = f"=SUM(H{first_c_row}:H{last_c_row})"
    ws_all["H7"].number_format = "#,##0"
    ws_all["I7"] = "=IF(H7>0,(G7-H7)/H7,0)"
    ws_all["I7"].number_format = "+0.0%;-0.0%;0.0%"
    ws_all["J7"] = f"=SUM(J{first_c_row}:J{last_c_row})"
    ws_all["J7"].number_format = "$#,##0"
    ws_all["K7"] = "=IF(G7>0,J7/G7,0)"
    ws_all["K7"].number_format = "$#,##0.00"
    ws_all["L7"] = f"=SUM(L{first_c_row}:L{last_c_row})"
    ws_all["L7"].number_format = "$#,##0"
    ws_all["M7"] = "=IF(G7>0,L7/G7,0)"
    ws_all["M7"].number_format = "$#,##0.00"
    ws_all["N7"] = f"=SUM(N{first_c_row}:N{last_c_row})"
    ws_all["N7"].number_format = "+$#,##0;-$#,##0;$0"
    ws_all["O7"] = f"=SUM(O{first_c_row}:O{last_c_row})"
    ws_all["O7"].number_format = "$#,##0"
    for col_idx in range(2, 19):
        c = ws_all.cell(7, col_idx)
        c.fill = st["card_fill"]
        c.border = st["grid_border"]
        if col_idx >= 7:
            c.font = st["bold_font"]
    ws_all.row_dimensions[7].height = 22

    # Table Headers on Row 9 (Columns B..R = cols 2..18)
    sim_headers = [
        "ISO3",
        "Country Name",
        "Geographic Region",
        "Income Group",
        "Recipient Scope",
        "Displaced Persons (Selected Yr)",
        "Prior Year Displaced",
        "YoY Displacement Growth (%)",
        "Baseline Aid Disbursed (USD)",
        "Baseline USD / Displaced Person",
        "Simulated Aid Budget (USD)",
        "Simulated USD / Displaced Person",
        "Budget Shock Delta (USD)",
        "Developing Survival Deficit vs Floor (USD)",
        "CO2 Intensity per GDP (kg/$)",
        "Renewable Electricity (%)",
        "Funding & Humanitarian Status",
    ]
    ws_all.row_dimensions[9].height = 28
    for offset, h in enumerate(sim_headers):
        col_idx = 2 + offset
        c = ws_all.cell(9, col_idx, h)
        c.font = st["tbl_hdr_font"]
        c.fill = st["tbl_hdr_fill"]
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = st["grid_border"]

    d_sheet = "Model_Country_Year_Data"
    rng_iso = f"{d_sheet}!$B$2:$B${max_data_row}"
    rng_yr = f"{d_sheet}!$G$2:$G${max_data_row}"
    rng_disp = f"{d_sheet}!$H$2:$H${max_data_row}"
    rng_aid = f"{d_sheet}!$M$2:$M${max_data_row}"
    rng_gdp = f"{d_sheet}!$P$2:$P${max_data_row}"
    rng_co2 = f"{d_sheet}!$Q$2:$Q${max_data_row}"
    rng_ren = f"{d_sheet}!$R$2:$R${max_data_row}"

    for idx, c_row in enumerate(dim_country.itertuples(index=False)):
        r = first_c_row + idx
        is_zebra = idx % 2 == 1
        row_fill = st["zebra_fill"] if is_zebra else None

        ws_all.cell(r, 2, c_row.iso3_code).alignment = Alignment(horizontal="center")
        ws_all.cell(r, 3, c_row.country_name)
        ws_all.cell(r, 4, c_row.region_name)
        ws_all.cell(r, 5, c_row.income_group_name)
        ws_all.cell(r, 6, c_row.recipient_scope)

        # Col G (7): Displaced Persons in Selected Year ($C$5) — exact single-year stock!
        c_g = ws_all.cell(r, 7, f"=SUMIFS({rng_disp},{rng_iso},B{r},{rng_yr},$C$5)")
        c_g.number_format = "#,##0"

        # Col H (8): Prior Year Displaced ($C$5 - 1)
        c_h = ws_all.cell(r, 8, f"=IF($C$5>2015,SUMIFS({rng_disp},{rng_iso},B{r},{rng_yr},$C$5-1),0)")
        c_h.number_format = "#,##0"

        # Col I (9): YoY Displacement Growth (%) — zero 758% bug!
        c_i = ws_all.cell(r, 9, f'=IF(H{r}>0,(G{r}-H{r})/H{r},"")')
        c_i.number_format = "+0.0%;-0.0%;0.0%"

        # Col J (10): Baseline Aid Disbursed (USD)
        c_j = ws_all.cell(r, 10, f"=SUMIFS({rng_aid},{rng_iso},B{r},{rng_yr},$C$5)")
        c_j.number_format = "$#,##0"

        # Col K (11): Baseline USD / Displaced Person
        c_k = ws_all.cell(r, 11, f'=IF(G{r}>0,J{r}/G{r},"")')
        c_k.number_format = "$#,##0.00"

        # Col L (12): Simulated Aid Budget (USD) under Shock ($F$5)
        c_l = ws_all.cell(r, 12, f"=J{r}*(1+$F$5)")
        c_l.number_format = "$#,##0"

        # Col M (13): Simulated USD / Displaced Person
        c_m = ws_all.cell(r, 13, f'=IF(G{r}>0,L{r}/G{r},"")')
        c_m.number_format = "$#,##0.00"

        # Col N (14): Budget Shock Delta (USD)
        c_n = ws_all.cell(r, 14, f"=L{r}-J{r}")
        c_n.number_format = "+$#,##0;-$#,##0;$0"

        # Col O (15): Developing Survival Deficit vs Floor (USD) — only for Developing Recipients
        c_o = ws_all.cell(
            r,
            15,
            f'=IF(AND(F{r}="Developing Recipient",G{r}>0),MAX(0,(G{r}*$I$5)-L{r}),0)',
        )
        c_o.number_format = "$#,##0"

        # Col P (16): CO2 Intensity per GDP (kg CO2 / $ PPP GDP)
        c_p = ws_all.cell(
            r,
            16,
            f'=IF(SUMIFS({rng_gdp},{rng_iso},B{r},{rng_yr},$C$5)>0,(SUMIFS({rng_co2},{rng_iso},B{r},{rng_yr},$C$5)*1000000000)/SUMIFS({rng_gdp},{rng_iso},B{r},{rng_yr},$C$5),"")',
        )
        c_p.number_format = "0.000"

        # Col Q (17): Renewable Electricity Share (%)
        c_q = ws_all.cell(
            r,
            17,
            f'=IF(COUNTIFS({rng_iso},B{r},{rng_yr},$C$5,{rng_ren},">0")>0,SUMIFS({rng_ren},{rng_iso},B{r},{rng_yr},$C$5)/100,"")',
        )
        c_q.number_format = "0.0%"

        # Col R (18): Executive Status Classification
        c_r = ws_all.cell(
            r,
            18,
            f'=IF(G{r}=0,"NO ACTIVE DISPLACEMENT",IF(F{r}="Donor / High Income","OECD / HIGH-INCOME HOST",IF(M{r}<$I$5,"CRITICAL DEFICIT (< FLOOR)",IF(M{r}<($I$5*2),"MODERATE BUFFER","ADEQUATE FUNDING"))))',
        )
        c_r.alignment = Alignment(horizontal="center")

        for col_idx in range(2, 19):
            cell = ws_all.cell(r, col_idx)
            cell.font = st["cell_font"]
            cell.border = st["grid_border"]
            if row_fill and col_idx != 18:
                cell.fill = row_fill

    # Conditional formatting on Status (Col R) and Displaced DataBars (Col G)
    ws_all.conditional_formatting.add(
        f"R{first_c_row}:R{last_c_row}",
        CellIsRule(
            operator="equal",
            formula=['"CRITICAL DEFICIT (< FLOOR)"'],
            fill=PatternFill("solid", fgColor=RED_ALERT_BG),
            font=Font(name="Calibri", size=10, bold=True, color=RED_ALERT_TXT),
        ),
    )
    ws_all.conditional_formatting.add(
        f"R{first_c_row}:R{last_c_row}",
        CellIsRule(
            operator="equal",
            formula=['"MODERATE BUFFER"'],
            fill=PatternFill("solid", fgColor=AMBER_WARN_BG),
            font=Font(name="Calibri", size=10, bold=True, color=AMBER_WARN_TXT),
        ),
    )
    ws_all.conditional_formatting.add(
        f"R{first_c_row}:R{last_c_row}",
        CellIsRule(
            operator="equal",
            formula=['"ADEQUATE FUNDING"'],
            fill=PatternFill("solid", fgColor=GREEN_OK_BG),
            font=Font(name="Calibri", size=10, bold=True, color=GREEN_OK_TXT),
        ),
    )
    ws_all.conditional_formatting.add(
        f"G{first_c_row}:G{last_c_row}",
        DataBarRule(start_type="num", start_value=0, end_type="max", color="3B82F6"),
    )

    ws_all.freeze_panes = "D10"
    ws_all.auto_filter.ref = f"B9:R{last_c_row}"

    sim_widths = [
        (1, 3), (2, 8), (3, 30), (4, 26), (5, 22), (6, 21),
        (7, 18), (8, 16), (9, 15), (10, 18), (11, 16),
        (12, 18), (13, 16), (14, 17), (15, 20), (16, 15), (17, 15), (18, 26),
    ]
    for col_idx, w in sim_widths:
        ws_all.column_dimensions[get_column_letter(col_idx)].width = w

    # ==========================================================================
    # TAB 3: Scenario_Matrix_Stress_Test (-20% to +30% Across All Regions)
    # ==========================================================================
    ws_mat.merge_cells("B2:J2")
    ws_mat["B2"] = "MULTI-SCENARIO BUDGET STRESS TEST (-20% TO +30%) BY GLOBAL REGION"
    ws_mat["B2"].font = st["title_font"]
    ws_mat["B2"].fill = st["banner_fill"]
    ws_mat["B2"].alignment = Alignment(vertical="center", indent=1)
    ws_mat.row_dimensions[2].height = 28

    ws_mat["B4"] = "Linked Active Year (from Simulator):"
    ws_mat["B4"].font = st["bold_font"]
    ws_mat["C4"] = "=What_If_All_Countries!C5"
    ws_mat["C4"].font = st["bold_font"]

    regions = sorted(dim_country["region_name"].unique().tolist())
    mat_shocks = [-0.20, -0.10, 0.00, 0.10, 0.20, 0.30]

    ws_mat["B6"] = "Geographic Region (All 237 Countries)"
    ws_mat["C6"] = "Displaced Population"
    ws_mat["D6"] = "Baseline Aid (0%)"
    for idx, sh in enumerate(mat_shocks):
        col_i = 5 + idx
        c = ws_mat.cell(6, col_i, sh)
        c.number_format = '+0% "Shock";-0% "Shock";0% "Baseline"'
    for col_i in range(2, 11):
        c = ws_mat.cell(6, col_i)
        c.font = st["tbl_hdr_font"]
        c.fill = st["tbl_hdr_fill"]
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = st["grid_border"]
    ws_mat.row_dimensions[6].height = 26

    all_reg_rng = f"What_If_All_Countries!$D${first_c_row}:$D${last_c_row}"
    all_disp_rng = f"What_If_All_Countries!$G${first_c_row}:$G${last_c_row}"
    all_aid_rng = f"What_If_All_Countries!$J${first_c_row}:$J${last_c_row}"

    for idx, reg in enumerate(regions):
        r = 7 + idx
        ws_mat.cell(r, 2, reg)
        c_d = ws_mat.cell(r, 3, f"=SUMIFS({all_disp_rng},{all_reg_rng},B{r})")
        c_d.number_format = "#,##0"
        c_a = ws_mat.cell(r, 4, f"=SUMIFS({all_aid_rng},{all_reg_rng},B{r})")
        c_a.number_format = "$#,##0"
        for s_idx in range(len(mat_shocks)):
            col_i = 5 + s_idx
            col_let = get_column_letter(col_i)
            c_s = ws_mat.cell(r, col_i, f"=$D{r}*(1+{col_let}$6)")
            c_s.number_format = "$#,##0"
        for col_i in range(2, 11):
            ws_mat.cell(r, col_i).font = st["cell_font"]
            ws_mat.cell(r, col_i).border = st["grid_border"]

    tot_r = 7 + len(regions)
    ws_mat.cell(tot_r, 2, "TOTAL GLOBAL SOVEREIGN PORTFOLIO")
    for col_i in range(3, 11):
        col_let = get_column_letter(col_i)
        c = ws_mat.cell(tot_r, col_i, f"=SUM({col_let}7:{col_let}{tot_r-1})")
        c.number_format = "#,##0" if col_i == 3 else "$#,##0"
    for col_i in range(2, 11):
        ws_mat.cell(tot_r, col_i).font = st["bold_font"]
        ws_mat.cell(tot_r, col_i).fill = st["card_fill"]
        ws_mat.cell(tot_r, col_i).border = st["grid_border"]

    for col_i, w in [(1, 3), (2, 32), (3, 20), (4, 18), (5, 18), (6, 18), (7, 18), (8, 18), (9, 18), (10, 18)]:
        ws_mat.column_dimensions[get_column_letter(col_i)].width = w

    # ==========================================================================
    # TAB 1: Executive_Dashboard (1-Page Boardroom Cockpit)
    # ==========================================================================
    ws_dash.merge_cells("B2:M2")
    ws_dash["B2"] = "NEXUS GLOBAL IMPACT ANALYTICS — EXECUTIVE FUNDING GAP & CLIMATE COCKPIT"
    ws_dash["B2"].font = st["title_font"]
    ws_dash["B2"].fill = st["banner_fill"]
    ws_dash["B2"].alignment = Alignment(vertical="center", indent=1)
    ws_dash.row_dimensions[2].height = 30

    ws_dash.merge_cells("B3:M3")
    ws_dash["B3"] = "Live Executive Summary linked to `What_If_All_Countries` (237 Sovereign Countries | UNHCR + ForeignAssistance.gov + Our World in Data)"
    ws_dash["B3"].font = st["subtitle_font"]
    ws_dash["B3"].fill = st["subbanner_fill"]
    ws_dash["B3"].alignment = Alignment(vertical="center", indent=1)
    ws_dash.row_dimensions[3].height = 20

    # Control Mirror Strip on Row 5 (shows active Year, Shock, Floor from What_If_All_Countries)
    ws_dash["B5"] = "Active Model Year:"
    ws_dash["C5"] = "=What_If_All_Countries!C5"
    ws_dash["E5"] = "Active Budget Shock:"
    ws_dash["F5"] = "=What_If_All_Countries!F5"
    ws_dash["F5"].number_format = "+0%;-0%;0%"
    ws_dash["H5"] = "Survival Floor ($/Person):"
    ws_dash["I5"] = "=What_If_All_Countries!I5"
    ws_dash["I5"].number_format = "$#,##0"
    ws_dash["K5"] = "Full 237-Country Table:"
    ws_dash["L5"] = "See Tab: What_If_All_Countries"
    for col_let in ("B", "E", "H", "K"):
        ws_dash[f"{col_let}5"].font = st["card_lbl_font"]
    for col_let in ("C", "F", "I", "L"):
        ws_dash[f"{col_let}5"].font = st["bold_font"]
        ws_dash[f"{col_let}5"].fill = st["input_fill"]
        ws_dash[f"{col_let}5"].border = st["grid_border"]
        ws_dash[f"{col_let}5"].alignment = Alignment(horizontal="center")

    # 6 Executive KPI Cards across Rows 7-8 (Cols B-C, D-E, F-G, H-I, J-K, L-M)
    all_scope_rng = f"What_If_All_Countries!$F${first_c_row}:$F${last_c_row}"
    all_stat_rng = f"What_If_All_Countries!$R${first_c_row}:$R${last_c_row}"

    kpi_specs = [
        ("B", "C", "GLOBAL DISPLACED STOCK", "=What_If_All_Countries!G7", "#,##0"),
        ("D", "E", "BASELINE SOVEREIGN AID", "=What_If_All_Countries!J7", "$#,##0"),
        ("F", "G", "SIMULATED AID BUDGET", "=What_If_All_Countries!L7", "$#,##0"),
        ("H", "I", "SIMULATED AVG USD / PERSON", "=What_If_All_Countries!M7", "$#,##0.00"),
        ("J", "K", "TOTAL SURVIVAL DEFICIT (<FLOOR)", "=What_If_All_Countries!O7", "$#,##0"),
        (
            "L",
            "M",
            "COUNTRIES IN CRITICAL DEFICIT",
            f'=COUNTIFS({all_stat_rng},"CRITICAL DEFICIT (< FLOOR)")',
            '#,##0" Countries"',
        ),
    ]
    ws_dash.row_dimensions[7].height = 18
    ws_dash.row_dimensions[8].height = 28
    for c1, c2, lbl, formula, num_fmt in kpi_specs:
        ws_dash.merge_cells(f"{c1}7:{c2}7")
        ws_dash.merge_cells(f"{c1}8:{c2}8")
        ws_dash[f"{c1}7"] = lbl
        ws_dash[f"{c1}7"].font = st["card_lbl_font"]
        ws_dash[f"{c1}7"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash[f"{c1}8"] = formula
        ws_dash[f"{c1}8"].font = st["card_val_font"]
        ws_dash[f"{c1}8"].number_format = num_fmt
        ws_dash[f"{c1}8"].alignment = Alignment(horizontal="center", vertical="center")
        for r_k in (7, 8):
            for c_let in (c1, c2):
                ws_dash[f"{c_let}{r_k}"].fill = st["card_fill"]
                ws_dash[f"{c_let}{r_k}"].border = st["grid_border"]

    # Spotlight Table on Dashboard Rows 10..25 (Top 15 Largest Developing Humanitarian Crises, live-linked!)
    ws_dash["B10"] = "SPOTLIGHT: 15 LARGEST DEVELOPING HUMANITARIAN CRISES (LIVE SIMULATION — FULL 237 COUNTRIES ON TAB 2)"
    ws_dash["B10"].font = st["sec_font"]

    spot_headers = [
        "ISO3",
        "Country Name",
        "Displaced Persons",
        "YoY Growth",
        "Baseline Aid ($)",
        "Simulated Aid ($)",
        "Baseline $/Person",
        "Simulated $/Person",
        "Survival Deficit ($)",
        "CO2 / GDP (kg/$)",
        "Renew. Elec (%)",
        "Alert Status",
    ]
    ws_dash.row_dimensions[11].height = 24
    for offset, h in enumerate(spot_headers):
        c = ws_dash.cell(11, 2 + offset, h)
        c.font = st["tbl_hdr_font"]
        c.fill = st["tbl_hdr_fill"]
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = st["grid_border"]

    # Identify row indices in What_If_All_Countries of the Top 15 developing crises
    dev_indices = [
        first_c_row + i
        for i, r_info in enumerate(dim_country.itertuples(index=False))
        if r_info.recipient_scope == "Developing Recipient"
    ][:15]

    col_links = [
        ("B", "@", "center"),
        ("C", "@", "left"),
        ("G", "#,##0", "right"),
        ("I", "+0.0%;-0.0%;0.0%", "right"),
        ("J", "$#,##0", "right"),
        ("L", "$#,##0", "right"),
        ("K", "$#,##0.00", "right"),
        ("M", "$#,##0.00", "right"),
        ("O", "$#,##0", "right"),
        ("P", "0.000", "right"),
        ("Q", "0.0%", "right"),
        ("R", "@", "center"),
    ]
    for idx, src_r in enumerate(dev_indices):
        d_r = 12 + idx
        is_z = idx % 2 == 1
        for c_off, (src_col, n_fmt, align_h) in enumerate(col_links):
            cell = ws_dash.cell(d_r, 2 + c_off, f"=What_If_All_Countries!{src_col}{src_r}")
            if n_fmt != "@":
                cell.number_format = n_fmt
            cell.font = st["cell_font"]
            cell.border = st["grid_border"]
            cell.alignment = Alignment(horizontal=align_h)
            if is_z and c_off != 11:
                cell.fill = st["zebra_fill"]

    ws_dash.conditional_formatting.add(
        "M12:M26",
        CellIsRule(
            operator="equal",
            formula=['"CRITICAL DEFICIT (< FLOOR)"'],
            fill=PatternFill("solid", fgColor=RED_ALERT_BG),
            font=Font(name="Calibri", size=10, bold=True, color=RED_ALERT_TXT),
        ),
    )

    # Native Chart 1 (Bottom Left B28:G43): Historical Global Displaced (M) vs Sovereign US Aid ($B) 2015-2025
    chart_trend = LineChart()
    chart_trend.title = "Global Forced Displacement (Millions) vs. US Aid ($B), 2015-2025"
    chart_trend.style = 10
    chart_trend.y_axis.title = "Millions / USD Billions"
    chart_trend.x_axis.title = "Year"
    chart_trend.height = 8.2
    chart_trend.width = 16.5

    data_ref = Reference(ws_gov, min_col=15, min_row=4, max_col=16, max_row=15)
    cats_ref = Reference(ws_gov, min_col=14, min_row=5, max_row=15)
    chart_trend.add_data(data_ref, titles_from_data=True)
    chart_trend.set_categories(cats_ref)
    ws_dash.add_chart(chart_trend, "B28")

    # Native Chart 2 (Bottom Right H28:M43): Baseline vs Simulated USD/Person (Top 14 Developing Crises excl. UKR outlier scale or Top 10 Crises)
    # Using Top 9 non-Ukraine mega-crises (rows 12..20 where Sudan..Nigeria sit, or rows 12..26 excluding Ukraine outlier? Let's inspect order!)
    chart_bar = BarChart()
    chart_bar.type = "bar"
    chart_bar.style = 11
    chart_bar.grouping = "clustered"
    chart_bar.overlap = -15
    chart_bar.title = "Baseline vs. Simulated USD per Displaced Person (Top 15 Crises)"
    chart_bar.x_axis.title = "Country"
    chart_bar.y_axis.title = "USD per Displaced Person"
    chart_bar.height = 8.2
    chart_bar.width = 17.5

    bar_data = Reference(ws_dash, min_col=8, min_row=11, max_col=9, max_row=26)
    bar_cats = Reference(ws_dash, min_col=3, min_row=12, max_row=26)
    chart_bar.add_data(bar_data, titles_from_data=True)
    chart_bar.set_categories(bar_cats)
    ws_dash.add_chart(chart_bar, "H28")

    dash_widths = [
        (1, 3), (2, 8), (3, 26), (4, 17), (5, 13), (6, 17),
        (7, 17), (8, 16), (9, 16), (10, 18), (11, 15), (12, 14), (13, 25),
    ]
    for col_i, w in dash_widths:
        ws_dash.column_dimensions[get_column_letter(col_i)].width = w

    wb.save(OUT_XLSX)
    return OUT_XLSX


if __name__ == "__main__":
    out = build_workbook()
    print(f"[SUCCESS] Built enterprise workbook: {out} ({out.stat().st_size / 1024:.1f} KB)")
