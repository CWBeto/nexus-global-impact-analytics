"""
Nexus Global Impact Analytics — Delivery 1 (v2.0):
196-Sovereign Smart Humanitarian & Climate Capital Allocation Engine.

Builds BOTH:
  1. `nexus_humanitarian_funding_simulator.xlsx` (Corporate English — International Portfolio)
  2. `nexus_decisao_196_paises_PTBR.xlsx`        (Clear Portuguese — Executive Study Twin)

Key Innovations:
  - Strictly scoped to the 196 Sovereign Nations (193 UN Member States + PSE + XKX + TWN),
    removing 41 non-sovereign island dependencies.
  - 99.5% (195/196) real official GDP coverage (2015-2025) integrating World Bank WDI
    (`NY.GDP.MKTP.PP.KD` & `NY.GDP.MKTP.KD`), Penn World Table 10.01 (`rgdpo`), and Maddison.
  - Integrates BOTH U.S. Bilateral Aid (`ForeignAssistance.gov`) AND Total All-Donor Global
    Official Aid (`OECD-DAC`) to measure `US Single-Donor Dependency Risk (%)`.
  - Budget-Neutral Smart Reallocation Engine comparing 3 Live Policy Modes:
      Mode 1: Status Quo (Geopolitical Inertia)
      Mode 2: Survival Floor Shield (Zero-Collapse Triage)
      Mode 3: NEXUS Smart Formula (GDP Strain + Crisis Velocity + Clean-Grid Bonus)
  - Dedicated `Official_Data_Sources` credibility ledger with clickable institutional URLs.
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
OUT_DIR = Path(__file__).resolve().parent
OUT_EN = OUT_DIR / "nexus_humanitarian_funding_simulator.xlsx"
OUT_PT = OUT_DIR / "nexus_decisao_196_paises_PTBR.xlsx"

# Executive Palette
NAVY_DARK = "0B1F3A"
NAVY_MED = "163A5F"
SLATE_SUB = "334E68"
BLUE_UN = "0072BC"
TEAL_ACCENT = "0D9488"
GOLD_SOURCES = "B45309"
INPUT_BG = "FEF3C7"
INPUT_BORDER = "D97706"
CARD_BG = "F8FAFC"
ZEBRA_BG = "F1F5F9"
WHITE = "FFFFFF"
BORDER_GRAY = "CBD5E1"

RED_BG, RED_TXT = "FEE2E2", "991B1B"
AMBER_BG, AMBER_TXT = "FEF3C7", "92400E"
GREEN_BG, GREEN_TXT = "DCFCE7", "166534"
BLUE_BG, BLUE_TXT = "DBEAFE", "1E40AF"


def load_196_sovereign_panel() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Assemble balanced 196-sovereign x 11-year (2,156 rows) enriched analytical panel."""
    u = pd.read_csv(RAW_DIR / "clean_unhcr_displacement_2015_2025.csv", keep_default_na=False)
    a = pd.read_csv(RAW_DIR / "clean_us_aid_country_2015_2025.csv", keep_default_na=False)
    m = pd.read_csv(RAW_DIR / "clean_macro_oda_196_sovereign_2015_2025.csv")
    e = pd.read_csv(RAW_DIR / "clean_owid_energy_co2_2015_2025.csv")
    wb_meta = pd.read_csv(RAW_DIR / "ESGCountry.csv")

    sov_codes = sorted(m["iso3_code"].unique().tolist())

    u["year"] = pd.to_numeric(u["year"], errors="coerce").astype(int)
    for col in [
        "hosted_refugees_unhcr", "hosted_refugees_unrwa", "hosted_asylum_seekers",
        "hosted_other_in_need_oip", "internal_displaced_idmc",
        "total_forcibly_displaced_in_country", "total_outbound_displaced_abroad",
    ]:
        u[col] = pd.to_numeric(u[col], errors="coerce").fillna(0).astype("int64")
    u["cross_border_hosted"] = (
        u["hosted_refugees_unhcr"] + u["hosted_refugees_unrwa"]
        + u["hosted_asylum_seekers"] + u["hosted_other_in_need_oip"]
    )

    a["year"] = pd.to_numeric(a["year"], errors="coerce").astype(int)
    for col in ["obligations_usd_current", "disbursements_usd_current"]:
        a[col] = pd.to_numeric(a[col], errors="coerce").fillna(0.0)
    a["us_aid_effective_usd"] = a["disbursements_usd_current"].clip(lower=0.0)

    e["year"] = pd.to_numeric(e["year"], errors="coerce").astype(int)

    # Canonical Sovereign Dimension (196 states)
    name_cat = pd.concat(
        [
            e[["iso3_code", "country_name"]].dropna(),
            u[["iso3_code", "country_name"]].dropna(),
            a[["iso3_code", "country_name"]].dropna(),
            wb_meta[["Country Code", "Short Name"]].rename(columns={"Country Code": "iso3_code", "Short Name": "country_name"}).dropna(),
        ],
        ignore_index=True,
    )
    name_map = name_cat.drop_duplicates("iso3_code", keep="first").set_index("iso3_code")["country_name"].to_dict()
    name_map["XKX"] = "Kosovo"
    name_map["PSE"] = "State of Palestine"
    name_map["TWN"] = "Taiwan"

    wb_reg = wb_meta.set_index("Country Code")["Region"].dropna().to_dict()
    wb_inc = wb_meta.set_index("Country Code")["Income Group"].dropna().to_dict()
    aid_reg = a.drop_duplicates("iso3_code").set_index("iso3_code")["usaid_region_name"].to_dict()
    aid_inc = a.drop_duplicates("iso3_code").set_index("iso3_code")["income_group_name"].to_dict()

    dim_rows = []
    for iso in sov_codes:
        reg = wb_reg.get(iso) or aid_reg.get(iso) or ("Middle East & North Africa" if iso == "PSE" else "East Asia & Pacific")
        reg = str(reg).replace("&", "and")
        inc = wb_inc.get(iso) or aid_inc.get(iso) or ("High income" if iso in ("TWN", "MCO", "LIE", "SMR", "AND", "NRU") else "Lower middle income")
        inc_norm = (
            "High Income" if "high" in str(inc).lower()
            else "Upper Middle Income" if "upper" in str(inc).lower()
            else "Lower Middle Income" if "lower" in str(inc).lower()
            else "Low Income"
        )
        scope = "OECD / High-Income Donor" if inc_norm == "High Income" else "Developing Sovereign"
        dim_rows.append(
            {
                "iso3_code": iso,
                "country_name": name_map.get(iso, iso),
                "region_name": reg,
                "income_group": inc_norm,
                "sovereign_tier": scope,
            }
        )
    dim_c = pd.DataFrame(dim_rows)

    panel = (
        m.merge(dim_c, on="iso3_code", how="left")
        .merge(
            u[["iso3_code", "year", "total_forcibly_displaced_in_country", "cross_border_hosted", "internal_displaced_idmc"]],
            on=["iso3_code", "year"],
            how="left",
        )
        .merge(
            a[["iso3_code", "year", "us_aid_effective_usd", "obligations_usd_current"]],
            on=["iso3_code", "year"],
            how="left",
        )
        .merge(
            e[["iso3_code", "year", "population", "co2_emissions_mt", "renewables_electricity_share_pct", "electricity_carbon_intensity_gco2_kwh"]],
            on=["iso3_code", "year"],
            how="left",
        )
    )

    for col in ["total_forcibly_displaced_in_country", "cross_border_hosted", "internal_displaced_idmc", "us_aid_effective_usd", "obligations_usd_current"]:
        panel[col] = panel[col].fillna(0)

    # Global All-Donor Official Aid = MAX(OECD-DAC Net Total Official Aid, US Effective Bilateral Disbursements)
    panel["oecd_raw_usd"] = panel["oecd_global_oda_net_usd"].clip(lower=0.0).fillna(0.0)
    panel["global_all_donors_aid_usd"] = panel[["oecd_raw_usd", "us_aid_effective_usd"]].max(axis=1)
    panel["non_us_donors_aid_usd"] = (panel["global_all_donors_aid_usd"] - panel["us_aid_effective_usd"]).clip(lower=0.0)

    # Fill missing renewable % within country across years if 2024/2025 lags by 1 yr
    panel = panel.sort_values(["iso3_code", "year"]).reset_index(drop=True)
    panel["renewables_electricity_share_pct"] = panel.groupby("iso3_code")["renewables_electricity_share_pct"].transform(lambda s: s.ffill().bfill())
    panel["population"] = panel.groupby("iso3_code")["population"].transform(lambda s: s.ffill().bfill())

    # Rank Dim_Country by 2024 Macroeconomic Strain & Displaced Volume so top real crises appear first!
    p24 = panel[panel["year"] == 2024].set_index("iso3_code")
    dim_c["d24"] = dim_c["iso3_code"].map(p24["total_forcibly_displaced_in_country"]).fillna(0)
    dim_c["g24"] = dim_c["iso3_code"].map(p24["gdp_ppp_official_usd"]).fillna(1e12)
    dim_c["strain24"] = (dim_c["d24"] / (dim_c["g24"] / 1e9)).where(dim_c["d24"] >= 100000, 0)
    dim_c = (
        dim_c.sort_values(["d24", "strain24", "country_name"], ascending=[False, False, True])
        .drop(columns=["d24", "g24", "strain24"])
        .reset_index(drop=True)
    )

    ann = (
        panel.groupby("year", as_index=False)
        .agg(
            displaced_m=("total_forcibly_displaced_in_country", lambda s: round(s.sum() / 1e6, 2)),
            global_oda_b=("global_all_donors_aid_usd", lambda s: round(s.sum() / 1e9, 2)),
            us_aid_b=("us_aid_effective_usd", lambda s: round(s.sum() / 1e9, 2)),
        )
        .sort_values("year")
    )

    return dim_c, panel, ann


def styles() -> dict[str, object]:
    thin = Side(border_style="thin", color=BORDER_GRAY)
    amber_med = Side(border_style="medium", color=INPUT_BORDER)
    return {
        "title_font": Font(name="Calibri", size=14, bold=True, color=WHITE),
        "sub_font": Font(name="Calibri", size=10, italic=True, color="E2E8F0"),
        "sec_font": Font(name="Calibri", size=11, bold=True, color=NAVY_DARK),
        "hdr_font": Font(name="Calibri", size=10, bold=True, color=WHITE),
        "hdr_fill": PatternFill("solid", fgColor=NAVY_MED),
        "ban_fill": PatternFill("solid", fgColor=NAVY_DARK),
        "sub_fill": PatternFill("solid", fgColor=SLATE_SUB),
        "inp_fill": PatternFill("solid", fgColor=INPUT_BG),
        "inp_font": Font(name="Calibri", size=10, bold=True, color="78350F"),
        "inp_bdr": Border(top=amber_med, bottom=amber_med, left=amber_med, right=amber_med),
        "card_fill": PatternFill("solid", fgColor=CARD_BG),
        "zeb_fill": PatternFill("solid", fgColor=ZEBRA_BG),
        "cell_font": Font(name="Calibri", size=10, color="0F172A"),
        "bold_font": Font(name="Calibri", size=10, bold=True, color="0F172A"),
        "link_font": Font(name="Calibri", size=10, underline="single", color="0369A1"),
        "klbl_font": Font(name="Calibri", size=9, bold=True, color="475569"),
        "kval_font": Font(name="Calibri", size=14, bold=True, color=NAVY_DARK),
        "bdr": Border(top=thin, bottom=thin, left=thin, right=thin),
    }


def generate_single_workbook(lang: str, out_path: Path, dim_c: pd.DataFrame, panel: pd.DataFrame, ann: pd.DataFrame) -> None:
    """Render complete 6-tab workbook in 'EN' (Corporate English) or 'PT' (Clear Portuguese)."""
    is_pt = lang == "PT"
    st = styles()
    wb = openpyxl.Workbook()

    t_names = (
        {
            "dash": "Painel_Decisao_Executiva",
            "sim": "Simulador_196_Paises_Soberanos",
            "pol": "Comparativo_3_Politicas",
            "data": "Base_196_Paises_Soberanos",
            "src": "Fontes_Oficiais_Auditaveis",
        }
        if is_pt
        else {
            "dash": "Executive_Dashboard",
            "sim": "Smart_Simulator_196_States",
            "pol": "Policy_Comparison_Matrix",
            "data": "Model_196_Sovereign_Panel",
            "src": "Official_Data_Sources",
        }
    )

    ws_dash = wb.active
    ws_dash.title = t_names["dash"]
    ws_sim = wb.create_sheet(t_names["sim"])
    ws_pol = wb.create_sheet(t_names["pol"])
    ws_data = wb.create_sheet(t_names["data"])
    ws_src = wb.create_sheet(t_names["src"])

    ws_dash.sheet_properties.tabColor = NAVY_DARK
    ws_sim.sheet_properties.tabColor = BLUE_UN
    ws_pol.sheet_properties.tabColor = TEAL_ACCENT
    ws_data.sheet_properties.tabColor = "64748B"
    ws_src.sheet_properties.tabColor = GOLD_SOURCES

    for ws in (ws_dash, ws_sim, ws_pol, ws_src):
        ws.views.sheetView[0].showGridLines = False

    reg_pt = {
        "Sub-Saharan Africa": "África Subsaariana",
        "Middle East and North Africa": "Oriente Médio e Norte da África",
        "Latin America and Caribbean": "América Latina e Caribe",
        "Western Hemisphere": "Américas",
        "Europe and Central Asia": "Europa e Ásia Central",
        "Europe and Eurasia": "Europa e Eurásia",
        "South Asia": "Sul da Ásia",
        "South and Central Asia": "Sul e Centro da Ásia",
        "East Asia and Pacific": "Leste Asiático e Pacífico",
        "North America": "América do Norte",
    }
    inc_pt = {
        "Low Income": "Baixa Renda",
        "Lower Middle Income": "Renda Média-Baixa",
        "Upper Middle Income": "Renda Média-Alta",
        "High Income": "Alta Renda (OCDE/Doador)",
    }
    tier_dev = "Soberano em Desenvolvimento" if is_pt else "Developing Sovereign"
    tier_oecd = "Doador / Alta Renda" if is_pt else "OECD / High-Income Donor"

    pol_1 = "1 - Status Quo (Inércia Atual)" if is_pt else "1 - Status Quo (Current Inertia)"
    pol_2 = "2 - Escudo Piso Vital (Salvar Colapsos)" if is_pt else "2 - Survival Triage (Floor First)"
    pol_3 = "3 - Fórmula NEXUS (Sobrecarga PIB + Clima)" if is_pt else "3 - NEXUS Smart Formula (GDP + Climate)"

    act_1 = "1. TRIAGEM VITAL URGENTE (Colapso PIB)" if is_pt else "1. URGENT SURVIVAL TRIAGE (GDP Crush)"
    act_2 = "2. BLINDAR CORTE EUA (>=40% Dep. EUA)" if is_pt else "2. SHIELD US-CUT RISK (>=40% US Dep.)"
    act_3 = "3. TÍTULO VERDE INFRA (Matriz >=60% Limpa)" if is_pt else "3. GREEN-GRID HOST BOND (>=60% Renew.)"
    act_4 = "4. MICRO-REDE SOLAR (Crise Fóssil <25%)" if is_pt else "4. SOLAR MICROGRID RETROFIT (<25% Renew.)"
    act_5 = "5. SOBERANO ESTÁVEL / AUTOFINANCIADO" if is_pt else "5. STABLE SOVEREIGN / SELF-FINANCED"

    # ==========================================================================
    # TAB 5: Official_Data_Sources / Fontes_Oficiais_Auditaveis
    # ==========================================================================
    ws_src.merge_cells("B2:H2")
    ws_src["B2"] = (
        "REGISTRO INSTITUCIONAL DE FONTES OFICIAIS AUDITÁVEIS & PARÂMETROS DE GOVERNANÇA (196 PAÍSES SOBERANOS)"
        if is_pt
        else "INSTITUTIONAL REGISTRY OF VERIFIED OFFICIAL DATA SOURCES & GOVERNANCE PARAMETERS (196 SOVEREIGN STATES)"
    )
    ws_src["B2"].font = st["title_font"]
    ws_src["B2"].fill = st["ban_fill"]
    ws_src["B2"].alignment = Alignment(vertical="center", indent=1)
    ws_src.row_dimensions[2].height = 28

    src_hdrs = (
        ["ID", "Instituição Oficial", "Série / Indicador Oficial", "Cobertura (196 Países)", "Período", "Papel na Tomada de Decisão", "Link Oficial Auditável (Clique)"]
        if is_pt
        else ["ID", "Official Institution", "Authoritative Series / Indicator ID", "Sovereign Coverage", "Horizon", "Decision-Model Role", "Verifiable Official Endpoint (Click)"]
    )
    ws_src.row_dimensions[4].height = 24
    for i, h in enumerate(src_hdrs, start=2):
        c = ws_src.cell(4, i, h)
        c.font = st["hdr_font"]
        c.fill = st["hdr_fill"]
        c.alignment = Alignment(horizontal="center", vertical="center")

    sources_meta = [
        (
            "SRC-01",
            "UNHCR (ACNUR / ONU)" if is_pt else "UNHCR (United Nations Refugee Agency)",
            "PopStatsOfficial SDMX v0 (REF, ASY, OIP, IDP_IDMC)",
            "196 / 196 (100.0%)",
            "2015-2025",
            "Estoque anual real de refugiados, asilo e deslocados internos sem dupla contagem" if is_pt else "Non-overlapping annual stocks of refugees, asylum-seekers, OIP, and conflict IDPs",
            "https://api-data.unhcr.org/api/v0/data/export/PopStatsOfficial",
        ),
        (
            "SRC-02",
            "Governo dos EUA (USAID / Dept. Estado)" if is_pt else "U.S. Government (State Dept / USAID)",
            "ForeignAssistance.gov Official Country & Sector Disbursements",
            "196 / 196 (100.0%)",
            "2015-2025",
            "Desembolsos bilaterais efetivos dos EUA (exclui US$ 192,8B de pacotes regionais WLD)" if is_pt else "Actual sovereign U.S. bilateral disbursements (excludes $192.8B regional rollups)",
            "https://foreignassistance.gov/data",
        ),
        (
            "SRC-03",
            "OCDE — Comitê de Ajuda ao Desenvolvimento (OECD-DAC)" if is_pt else "OECD Development Assistance Committee (OECD-DAC)",
            "Net Official Development Assistance Received (All Global Donors)",
            "141 / 141 Elegíveis (100%)" if is_pt else "141 / 141 ODA-Eligible (100%)",
            "2015-2025",
            "Soma de TODOS os doadores mundiais (UE, ONU, Banco Mundial, Japão, EUA) p/ medir Dependência dos EUA" if is_pt else "Total global aid across ALL bilateral/multilateral donors to measure U.S. Single-Donor Dependency",
            "https://ourworldindata.org/grapher/foreign-aid-received-net",
        ),
        (
            "SRC-04",
            "Banco Mundial (World Bank WDI)" if is_pt else "World Bank Open Data (WDI National Accounts)",
            "Real PPP GDP (NY.GDP.MKTP.PP.KD) & Constant USD GDP (NY.GDP.MKTP.KD)",
            "191 / 196 Direto (97.4%)" if is_pt else "191 / 196 Direct WDI (97.4%)",
            "2015-2025",
            "Capacidade econômica real do país anfitrião p/ calcular Sobrecarga (Deslocados por US$ 1 Bi de PIB)" if is_pt else "Host macroeconomic carrying capacity powering `Displaced per $1B Real GDP` strain metric",
            "https://data.worldbank.org/indicator/NY.GDP.MKTP.PP.KD",
        ),
        (
            "SRC-05",
            "Penn World Table 10.01 & Maddison Project" if is_pt else "Penn World Table 10.01 (UC Davis / GGDC) & Maddison",
            "Output-Side Real PPP GDP (`rgdpo`) — Conflict & Non-WB Supplement",
            "Completa 195 / 196 (99.5%)" if is_pt else "Completes 195 / 196 (99.5%)",
            "2015-2024",
            "Preenche PIB oficial de economias fora do WDI (Síria, Sudão do Sul, Iêmen, Taiwan, Coreia do Norte; só Eritreia suspendeu desde 2011)" if is_pt else "Provides official PPP GDP for SYR, SSD, YEM, TWN, PRK (only Eritrea suspended NSO reporting since 2011)",
            "https://www.rug.nl/ggdc/productivity/pwt/",
        ),
        (
            "SRC-06",
            "Our World in Data / Ember / Global Carbon Project",
            "Primary Energy Mix, Renewable Electricity (%) & Territorial CO2 (Mt)",
            "194 / 196 (99.0%)",
            "2015-2025",
            "Identifica Anfitriões de Matriz Limpa (Títulos Verdes) vs. Crises Fósseis (Micro-Redes Solares)" if is_pt else "Classifies Clean-Grid Refugee Hosts (Green Bonds) vs. Fossil-Locked Crises (Solar Microgrids)",
            "https://catalog.ourworldindata.org/energy/owid_energy/owid_energy.csv",
        ),
        (
            "SRC-07",
            "IBGE — Governo Federal do Brasil (SIDRA API v3)" if is_pt else "IBGE — Brazilian Institute of Geography & Statistics",
            "Localidades v1 + Tabela 5938 (PIB Municipal) + Tabela 6579 (População)",
            "5.571 Municípios (100%)" if is_pt else "5,571 Municipalities (100%)",
            "2023-2026",
            "Ponte subnacional (`iso3_code = BRA` -> `ibge_code`) p/ alocação territorial no Brasil/Itaipu" if is_pt else "Sub-national drill-down (`iso3_code = BRA` -> `ibge_code`) for municipal capital allocation",
            "https://servicodados.ibge.gov.br/api/docs/agregados?versao=3",
        ),
    ]
    for r_off, s_row in enumerate(sources_meta, start=5):
        ws_src.row_dimensions[r_off].height = 24
        for c_off, val in enumerate(s_row, start=2):
            c = ws_src.cell(r_off, c_off)
            if c_off == 8:
                c.value = f'=HYPERLINK("{val}","{val}")'
                c.font = st["link_font"]
            else:
                c.value = val
                c.font = st["bold_font"] if c_off in (2, 3) else st["cell_font"]
            c.border = st["bdr"]
            c.alignment = Alignment(vertical="center", wrap_text=True)

    # Sovereign Perimeter Note on Row 13
    ws_src.merge_cells("B13:H13")
    ws_src["B13"] = (
        "NOTA METODOLÓGICA (POR QUE EXATAMENTE 196 PAÍSES SOBERANOS?): O modelo utiliza os 193 Estados-Membros da ONU + Estado da Palestina (PSE, Observador ONU) + Kosovo (XKX, reconhecido pelo Banco Mundial/FMI) + Taiwan (TWN) = 196 Nações Soberanas, eliminando 41 territórios insulares/colônias ultramarinas (Cayman, Bermudas, Aruba, Gibraltar, Guam...) que distorciam médias globais."
        if is_pt
        else "METHODOLOGY NOTE (WHY EXACTLY 196 SOVEREIGN STATES?): Enforces the 193 UN Member States + State of Palestine (PSE, UN Observer) + Kosovo (XKX, World Bank/IMF Member) + Taiwan (TWN) = 196 Sovereign Nations, excluding 41 dependent overseas island territories (Cayman Islands, Bermuda, Aruba, Gibraltar, Guam...) that distort sovereign cross-country rankings."
    )
    ws_src["B13"].font = st["bold_font"]
    ws_src["B13"].fill = st["inp_fill"]
    ws_src["B13"].border = st["bdr"]
    ws_src["B13"].alignment = Alignment(vertical="center", wrap_text=True)
    ws_src.row_dimensions[13].height = 34

    # Dropdown Parameter Lists in Columns J, K, L, M (rows 5..15) + Historical Series in O, P, Q, R
    ws_src["J4"], ws_src["K4"], ws_src["L4"], ws_src["M4"] = "Years", "Shocks", "Policies", "Floors"
    for i, yr in enumerate(range(2015, 2026), start=5):
        ws_src.cell(i, 10, yr)
    for i, sh in enumerate([-0.30, -0.20, -0.15, -0.10, -0.05, 0.00, 0.05, 0.10, 0.15, 0.20, 0.30], start=5):
        c = ws_src.cell(i, 11, sh)
        c.number_format = "+0%;-0%;0%"
    for i, pol in enumerate([pol_1, pol_2, pol_3], start=5):
        ws_src.cell(i, 12, pol)
    for i, fl in enumerate([150, 200, 250, 300, 400, 500], start=5):
        c = ws_src.cell(i, 13, fl)
        c.number_format = "$#,##0"

    ws_src["O4"] = "Ano" if is_pt else "Year"
    ws_src["P4"] = "Deslocados à Força (Milhões)" if is_pt else "Global Displaced (Millions)"
    ws_src["Q4"] = "Ajuda Mundial OCDE-DAC (US$ Bi)" if is_pt else "Global All-Donor ODA ($B)"
    ws_src["R4"] = "Ajuda Bilateral EUA (US$ Bi)" if is_pt else "U.S. Bilateral Aid ($B)"
    for i, r_a in enumerate(ann.itertuples(index=False), start=5):
        ws_src.cell(i, 15, int(r_a.year))
        ws_src.cell(i, 16, float(r_a.displaced_m)).number_format = "0.00"
        ws_src.cell(i, 17, float(r_a.global_oda_b)).number_format = "0.00"
        ws_src.cell(i, 18, float(r_a.us_aid_b)).number_format = "0.00"

    for c_i, w in [(2, 10), (3, 34), (4, 38), (5, 22), (6, 13), (7, 52), (8, 52), (12, 36)]:
        ws_src.column_dimensions[get_column_letter(c_i)].width = w

    # ==========================================================================
    # TAB 4: Model_196_Sovereign_Panel / Base_196_Paises_Soberanos (2,156 rows)
    # ==========================================================================
    d_hdrs = [
        "iso_year_key", "iso3_code", "country_name", "region_name", "income_group",
        "sovereign_tier", "year", "displaced_total", "cross_border_hosted", "internal_idps",
        "us_aid_usd", "global_all_donors_oda_usd", "non_us_donors_oda_usd",
        "gdp_ppp_official_usd", "gdp_market_const_usd", "gdp_authoritative_source",
        "population", "co2_emissions_mt", "renewables_elec_pct", "elec_carbon_gco2_kwh",
    ]
    for c_i, h in enumerate(d_hdrs, start=1):
        c = ws_data.cell(1, c_i, h)
        c.font = st["hdr_font"]
        c.fill = st["hdr_fill"]

    for r_i, row in enumerate(panel.itertuples(index=False), start=2):
        reg_lbl = reg_pt.get(row.region_name, row.region_name) if is_pt else row.region_name
        inc_lbl = inc_pt.get(row.income_group, row.income_group) if is_pt else row.income_group
        tier_lbl = tier_dev if row.sovereign_tier == "Developing Sovereign" else tier_oecd
        vals = [
            f"{row.iso3_code}_{row.year}",
            row.iso3_code,
            row.country_name,
            reg_lbl,
            inc_lbl,
            tier_lbl,
            int(row.year),
            int(row.total_forcibly_displaced_in_country),
            int(row.cross_border_hosted),
            int(row.internal_displaced_idmc),
            float(row.us_aid_effective_usd),
            float(row.global_all_donors_aid_usd),
            float(row.non_us_donors_aid_usd),
            None if pd.isna(row.gdp_ppp_official_usd) else float(row.gdp_ppp_official_usd),
            None if pd.isna(row.wb_gdp_market_const_usd) else float(row.wb_gdp_market_const_usd),
            str(row.gdp_authoritative_source),
            None if pd.isna(row.population) else float(row.population),
            None if pd.isna(row.co2_emissions_mt) else float(row.co2_emissions_mt),
            None if pd.isna(row.renewables_electricity_share_pct) else float(row.renewables_electricity_share_pct),
            None if pd.isna(row.electricity_carbon_intensity_gco2_kwh) else float(row.electricity_carbon_intensity_gco2_kwh),
        ]
        for c_i, v in enumerate(vals, start=1):
            ws_data.cell(r_i, c_i, v)

    max_d_row = len(panel) + 1
    ws_data.freeze_panes = "A2"
    ws_data.auto_filter.ref = f"A1:T{max_d_row}"

    # ==========================================================================
    # TAB 2: Smart_Simulator_196_States / Simulador_196_Paises_Soberanos
    # ==========================================================================
    ws_sim.merge_cells("B2:U2")
    ws_sim["B2"] = (
        "MOTOR DE DECISÃO E REALOCAÇÃO INTELIGENTE NEXUS — TODOS OS 196 PAÍSES SOBERANOS (PIB REAL + TODOS OS DOADORES + CLIMA)"
        if is_pt
        else "NEXUS SMART HUMANITARIAN & CLIMATE CAPITAL ALLOCATION ENGINE — ALL 196 SOVEREIGN NATIONS (REAL GDP + GLOBAL ODA + ENERGY)"
    )
    ws_sim["B2"].font = st["title_font"]
    ws_sim["B2"].fill = st["ban_fill"]
    ws_sim["B2"].alignment = Alignment(vertical="center", indent=1)
    ws_sim.row_dimensions[2].height = 28

    ws_sim.merge_cells("B3:U3")
    ws_sim["B3"] = (
        "Compare a Inércia Atual vs. Realocação Inteligente (mesmo orçamento total, zero custo extra!) trocando a Política em I5, o Corte/Aumento dos EUA em F5 e o Ano em C5."
        if is_pt
        else "Compare Status Quo Inertia vs. Budget-Neutral Smart Reallocation (exact same post-shock dollar envelope!) using Policy Mode (I5), U.S. Shock (F5), and Year (C5)."
    )
    ws_sim["B3"].font = st["sub_font"]
    ws_sim["B3"].fill = st["sub_fill"]
    ws_sim["B3"].alignment = Alignment(vertical="center", indent=1)
    ws_sim.row_dimensions[3].height = 20

    # 4 Interactive Decision Controls on Row 5: C5 (Year), F5 (US Shock), I5:J5 (Policy Mode), M5 (Global Survival Floor $/Person)
    ws_sim["B5"] = "Ano (2015-2025):" if is_pt else "Model Year:"
    ws_sim["C5"] = 2024
    ws_sim["E5"] = "Choque Ajuda EUA:" if is_pt else "U.S. Aid Shock:"
    ws_sim["F5"] = -0.20
    ws_sim["F5"].number_format = "+0%;-0%;0%"
    ws_sim["H5"] = "Política de Decisão:" if is_pt else "Allocation Strategy:"
    ws_sim.merge_cells("I5:J5")
    ws_sim["I5"] = pol_3  # Default to our flagship novel Smart Formula so they immediately see real reallocation decisions!
    ws_sim["L5"] = "Piso Global (US$/Pessoa):" if is_pt else "Global Survival Target:"
    ws_sim["M5"] = 250
    ws_sim["M5"].number_format = "$#,##0"
    ws_sim.row_dimensions[5].height = 25

    for lbl_c in ("B5", "E5", "H5", "L5"):
        ws_sim[lbl_c].font = st["bold_font"]
    for inp_c in ("C5", "F5", "I5", "J5", "M5"):
        ws_sim[inp_c].font = st["inp_font"]
        ws_sim[inp_c].fill = st["inp_fill"]
        ws_sim[inp_c].border = st["inp_bdr"]
        ws_sim[inp_c].alignment = Alignment(horizontal="center", vertical="center")

    src_sh = t_names["src"]
    dv_yr = DataValidation(type="list", formula1=f"={src_sh}!$J$5:$J$15", allow_blank=False)
    dv_sh = DataValidation(type="list", formula1=f"={src_sh}!$K$5:$K$15", allow_blank=False)
    dv_pl = DataValidation(type="list", formula1=f"={src_sh}!$L$5:$L$7", allow_blank=False)
    dv_fl = DataValidation(type="list", formula1=f"={src_sh}!$M$5:$M$10", allow_blank=False)
    for dv, ref in [(dv_yr, "C5"), (dv_sh, "F5"), (dv_pl, "I5:J5"), (dv_fl, "M5")]:
        ws_sim.add_data_validation(dv)
        dv.add(ref)

    n_sov = len(dim_c)  # 196
    r0 = 10
    r1 = r0 + n_sov - 1  # 205

    # Columns Map on Tab 2 (B..U = cols 2..21, plus hidden helper cols W, X, Y = cols 23, 24, 25 for budget-neutral Policy 2 & Policy 3 weights!):
    # B(2) : ISO3
    # C(3) : Country
    # D(4) : Region
    # E(5) : Income Group
    # F(6) : Sovereign Tier
    # G(7) : Displaced Persons (UNHCR)
    # H(8) : YoY Crisis Velocity (%)
    # I(9) : Official Real PPP GDP ($ Billions — WB/PWT)
    # J(10): NOVEL #1 — Macroeconomic Host Strain (Displaced per $1B Real GDP)
    # K(11): U.S. Bilateral Aid Disbursed ($)
    # L(12): Global All-Donors Official Aid (OECD-DAC + US, $)
    # M(13): NOVEL #2 — U.S. Single-Donor Dependency (% of Global Aid)
    # N(14): Status Quo Global Aid Post-US-Shock ($)
    # O(15): Status Quo Global Aid / Displaced Person ($)
    # P(16): NOVEL #3 — Active Policy Recommended Global Aid ($) [Budget-Neutral!]
    # Q(17): Active Policy Aid / Displaced Person ($)
    # R(18): Actionable Reallocation Delta vs. Status Quo (+Gain / -Shift $)
    # S(19): Renewable Electricity Share (%)
    # T(20): Carbon Intensity of GDP (kg CO2 / $ GDP)
    # U(21): STRATEGIC EXECUTIVE DECISION (5 Concrete Institutional Actions)
    # Hidden Helpers (Cols W=23: Non-US Aid $, X=24: Triage Gap $, Y=25: NEXUS Composite Priority Weight)

    sim_hdrs = (
        [
            "ISO3",
            "País Soberano (196)",
            "Região Geográfica",
            "Faixa de Renda",
            "Classificação Soberana",
            "Pessoas Deslocadas (ACNUR)",
            "Aceleração da Crise (% YoY)",
            "PIB Real Oficial (US$ Bilhões)",
            "Sobrecarga Real (Deslocados / US$ 1Bi PIB)",
            "Ajuda Bilateral EUA (US$)",
            "Ajuda Mundial TODOS Doadores (OCDE US$)",
            "Dependência dos EUA (% da Ajuda Mundial)",
            "Ajuda Mundial c/ Inércia Pós-Choque (US$)",
            "US$/Pessoa na Inércia",
            "Orçamento Recomendado pela Política (US$)",
            "US$/Pessoa c/ Política Ativa",
            "Decisão Financeira (+Aportar / -Realocar US$)",
            "Eletricidade Renovável (%)",
            "CO2 por PIB (kg/US$)",
            "DECISÃO ESTRATÉGICA RECOMENDADA",
        ]
        if is_pt
        else [
            "ISO3",
            "Sovereign Nation (196)",
            "Geographic Region",
            "Income Tier",
            "Sovereign Classification",
            "Forcibly Displaced (UNHCR)",
            "Crisis Velocity (% YoY)",
            "Official Real PPP GDP ($ Billions)",
            "Host Strain (Displaced / $1B Real GDP)",
            "U.S. Bilateral Aid (USD)",
            "Global All-Donor Aid (OECD-DAC USD)",
            "U.S. Donor Dependency (% of Global Aid)",
            "Status Quo Post-Shock Global Aid (USD)",
            "Status Quo USD / Person",
            "Smart Policy Recommended Aid (USD)",
            "Smart Policy USD / Person",
            "Reallocation Decision (+Scale / -Shift USD)",
            "Renewable Electricity (%)",
            "CO2 Intensity (kg/$ GDP)",
            "RECOMMENDED STRATEGIC DECISION",
        ]
    )

    ws_sim.row_dimensions[9].height = 32
    for off, h in enumerate(sim_hdrs):
        c = ws_sim.cell(9, 2 + off, h)
        c.font = st["hdr_font"]
        c.fill = st["hdr_fill"]
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = st["bdr"]

    ws_sim.cell(9, 23, "Helper_NonUS_Aid")
    ws_sim.cell(9, 24, "Helper_Triage_Gap")
    ws_sim.cell(9, 25, "Helper_NEXUS_Weight")
    ws_sim.cell(9, 26, "Helper_Dev_US_Base")

    d_sh = t_names["data"]
    c_iso = f"{d_sh}!$B$2:$B${max_d_row}"
    c_yr = f"{d_sh}!$G$2:$G${max_d_row}"
    c_dsp = f"{d_sh}!$H$2:$H${max_d_row}"
    c_usa = f"{d_sh}!$K$2:$K${max_d_row}"
    c_glo = f"{d_sh}!$L$2:$L${max_d_row}"
    c_nus = f"{d_sh}!$M$2:$M${max_d_row}"
    c_gdp = f"{d_sh}!$N$2:$N${max_d_row}"
    c_co2 = f"{d_sh}!$R$2:$R${max_d_row}"
    c_ren = f"{d_sh}!$S$2:$S${max_d_row}"

    # Row 7 Global Portfolio Summary Strip
    ws_sim["B7"] = " SOMA DOS 196 PAÍSES SOBERANOS:" if is_pt else " 196 SOVEREIGN STATES PORTFOLIO TOTAL:"
    ws_sim["B7"].font = st["sec_font"]
    ws_sim["G7"] = f"=SUM(G{r0}:G{r1})"
    ws_sim["G7"].number_format = "#,##0"
    ws_sim["I7"] = f"=SUM(I{r0}:I{r1})"
    ws_sim["I7"].number_format = "$#,##0.0"
    ws_sim["J7"] = "=IF(I7>0,G7/I7,0)"
    ws_sim["J7"].number_format = "#,##0"
    ws_sim["K7"] = f"=SUM(K{r0}:K{r1})"
    ws_sim["K7"].number_format = "$#,##0"
    ws_sim["L7"] = f"=SUM(L{r0}:L{r1})"
    ws_sim["L7"].number_format = "$#,##0"
    ws_sim["M7"] = "=IF(L7>0,K7/L7,0)"
    ws_sim["M7"].number_format = "0.0%"
    ws_sim["N7"] = f"=SUM(N{r0}:N{r1})"
    ws_sim["N7"].number_format = "$#,##0"
    ws_sim["O7"] = "=IF(G7>0,N7/G7,0)"
    ws_sim["O7"].number_format = "$#,##0.00"
    ws_sim["P7"] = f"=SUM(P{r0}:P{r1})"
    ws_sim["P7"].number_format = "$#,##0"
    ws_sim["Q7"] = "=IF(G7>0,P7/G7,0)"
    ws_sim["Q7"].number_format = "$#,##0.00"
    ws_sim["R7"] = f"=SUM(R{r0}:R{r1})"
    ws_sim["R7"].number_format = "+$#,##0;-$#,##0;$0"

    # Helper totals on Row 7 (Cols W7..Z7) for budget-neutral reallocation pool!
    ws_sim["W7"] = f"=SUM(W{r0}:W{r1})"
    ws_sim["X7"] = f"=SUM(X{r0}:X{r1})"  # Total Developing Survival Gap after Non-US Aid
    ws_sim["Y7"] = f"=SUM(Y{r0}:Y{r1})"  # Total NEXUS Priority Weight across developing crises
    ws_sim["Z7"] = f"=SUM(Z{r0}:Z{r1})*(1+$F$5)"  # Total Post-Shock Developing U.S. Aid Pool to allocate!

    for ci in range(2, 22):
        cell = ws_sim.cell(7, ci)
        cell.fill = st["card_fill"]
        cell.border = st["bdr"]
        if ci >= 7:
            cell.font = st["bold_font"]
    ws_sim.row_dimensions[7].height = 22

    for idx, crow in enumerate(dim_c.itertuples(index=False)):
        r = r0 + idx
        z_fill = st["zeb_fill"] if (idx % 2 == 1) else None
        reg_v = reg_pt.get(crow.region_name, crow.region_name) if is_pt else crow.region_name
        inc_v = inc_pt.get(crow.income_group, crow.income_group) if is_pt else crow.income_group
        tier_v = tier_dev if crow.sovereign_tier == "Developing Sovereign" else tier_oecd

        ws_sim.cell(r, 2, crow.iso3_code).alignment = Alignment(horizontal="center")
        ws_sim.cell(r, 3, crow.country_name)
        ws_sim.cell(r, 4, reg_v)
        ws_sim.cell(r, 5, inc_v)
        ws_sim.cell(r, 6, tier_v)

        # G (7): Displaced Persons
        ws_sim.cell(r, 7, f"=SUMIFS({c_dsp},{c_iso},B{r},{c_yr},$C$5)").number_format = "#,##0"

        # H (8): Crisis Velocity (% YoY)
        ws_sim.cell(
            r, 8,
            f'=IF(AND($C$5>2015,SUMIFS({c_dsp},{c_iso},B{r},{c_yr},$C$5-1)>0),(G{r}-SUMIFS({c_dsp},{c_iso},B{r},{c_yr},$C$5-1))/SUMIFS({c_dsp},{c_iso},B{r},{c_yr},$C$5-1),"")',
        ).number_format = "+0.0%;-0.0%;0.0%"

        # I (9): Official Real PPP GDP ($ Billions)
        ws_sim.cell(
            r, 9,
            f'=IF(SUMIFS({c_gdp},{c_iso},B{r},{c_yr},$C$5)>0,SUMIFS({c_gdp},{c_iso},B{r},{c_yr},$C$5)/1000000000,"")',
        ).number_format = "$#,##0.0"

        # J (10): NOVEL #1 — Macroeconomic Host Strain (Displaced per $1B Real GDP)
        ws_sim.cell(
            r, 10,
            f'=IF(AND(ISNUMBER(I{r}),I{r}>0),G{r}/I{r},"")',
        ).number_format = "#,##0"

        # K (11): U.S. Bilateral Aid ($)
        ws_sim.cell(r, 11, f"=SUMIFS({c_usa},{c_iso},B{r},{c_yr},$C$5)").number_format = "$#,##0"

        # L (12): Global All-Donors Aid (OECD-DAC, $)
        ws_sim.cell(r, 12, f"=SUMIFS({c_glo},{c_iso},B{r},{c_yr},$C$5)").number_format = "$#,##0"

        # M (13): NOVEL #2 — U.S. Donor Dependency (% of Global Aid)
        ws_sim.cell(r, 13, f'=IF(L{r}>0,K{r}/L{r},"")').number_format = "0.0%"

        # Hidden Helpers W(23), X(24), Y(25), Z(26):
        # W: Non-US Global Aid ($)
        ws_sim.cell(r, 23, f"=SUMIFS({c_nus},{c_iso},B{r},{c_yr},$C$5)")
        # Z: Developing U.S. Baseline Aid (only Developing Sovereign pool participates in reallocation)
        ws_sim.cell(r, 26, f'=IF(F{r}="{tier_dev}",K{r},0)')
        # X: Survival Gap needed after Non-US Aid to reach Global Target $M$5 per displaced person
        ws_sim.cell(r, 24, f'=IF(AND(F{r}="{tier_dev}",G{r}>0),MAX(0,(G{r}*$M$5)-W{r}),0)')
        # Y: NEXUS Composite Evidence Weight = Displaced * (1 + MIN(6, Strain/20000)) * (1 + MAX(0, YoY)) * (1 + 0.30*Renew%)
        ws_sim.cell(
            r, 25,
            f'=IF(AND(F{r}="{tier_dev}",G{r}>0),G{r}*(1+IF(ISNUMBER(J{r}),MIN(6,J{r}/20000),1))*(1+IF(ISNUMBER(H{r}),MAX(0,H{r}),0))*(1+0.3*IF(ISNUMBER(S{r}),S{r},0)),0)',
        )

        # N (14): Status Quo Post-Shock Global Aid ($) = Non-US Aid + US_Aid * (1 + Shock)
        ws_sim.cell(r, 14, f"=W{r}+(K{r}*(1+$F$5))").number_format = "$#,##0"

        # O (15): Status Quo Global USD / Displaced Person
        ws_sim.cell(r, 15, f'=IF(G{r}>0,N{r}/G{r},"")').number_format = "$#,##0.00"

        # P (16): NOVEL #3 — Budget-Neutral Smart Policy Global Aid ($):
        #   - If OECD/High-Income: W + K*(1+$F$5)
        #   - Mode 1 (Status Quo): N{r}
        #   - Mode 2 (Survival Triage): Non-US Aid + [First cover Survival Gap X{r} up to Pool $Z$7, then distribute remainder ($Z$7 - $X$7) by baseline share Z{r}/SUM(Z)]
        #   - Mode 3 (NEXUS Smart Formula): Non-US Aid + [50% Operational Continuity (Z{r}*(1+$F$5)) + 50% Evidence Formula ($Z$7 * Y{r}/$Y$7)]
        pol2_us = f"IF($X$7>0,IF($Z$7>=$X$7,X{r}+($Z$7-$X$7)*(Z{r}/MAX(1,SUM($Z${r0}:$Z${r1}))),$Z$7*(X{r}/$X$7)),Z{r}*(1+$F$5))"
        pol3_us = f"(0.5*Z{r}*(1+$F$5))+(0.5*$Z$7*(Y{r}/MAX(1,$Y$7)))"
        ws_sim.cell(
            r, 16,
            f'=IF(F{r}<>"{tier_dev}",N{r},IF(LEFT($I$5,1)="1",N{r},IF(LEFT($I$5,1)="2",W{r}+{pol2_us},W{r}+{pol3_us})))',
        ).number_format = "$#,##0"

        # Q (17): Smart Policy USD / Displaced Person
        ws_sim.cell(r, 17, f'=IF(G{r}>0,P{r}/G{r},"")').number_format = "$#,##0.00"

        # R (18): Reallocation Decision Delta vs. Status Quo (+Scale Up / -Reallocate $)
        ws_sim.cell(r, 18, f"=P{r}-N{r}").number_format = "+$#,##0;-$#,##0;$0"

        # S (19): Renewable Electricity Share (%)
        ws_sim.cell(
            r, 19,
            f'=IF(COUNTIFS({c_iso},B{r},{c_yr},$C$5,{c_ren},">=0")>0,SUMIFS({c_ren},{c_iso},B{r},{c_yr},$C$5)/100,"")',
        ).number_format = "0.0%"

        # T (20): Carbon Intensity of GDP (kg CO2 / $ PPP GDP)
        ws_sim.cell(
            r, 20,
            f'=IF(AND(ISNUMBER(I{r}),I{r}>0),(SUMIFS({c_co2},{c_iso},B{r},{c_yr},$C$5)*1000000000)/(I{r}*1000000000),"")',
        ).number_format = "0.000"

        # U (21): 5 Concrete Institutional Decisions
        c_u = ws_sim.cell(
            r, 21,
            f'=IF(OR(F{r}<>"{tier_dev}",G{r}<50000),"{act_5}",'
            f'IF(OR(Q{r}<$M$5,AND(ISNUMBER(J{r}),J{r}>=60000)),"{act_1}",'
            f'IF(AND(ISNUMBER(M{r}),M{r}>=0.4,G{r}>=250000),"{act_2}",'
            f'IF(AND(ISNUMBER(S{r}),S{r}>=0.6,G{r}>=200000),"{act_3}",'
            f'IF(AND(ISNUMBER(S{r}),S{r}<0.3,G{r}>=250000),"{act_4}","{act_5}")))))',
        )
        c_u.alignment = Alignment(horizontal="center")

        for ci in range(2, 22):
            cell = ws_sim.cell(r, ci)
            cell.font = st["cell_font"]
            cell.border = st["bdr"]
            if z_fill and ci != 21:
                cell.fill = z_fill

    # Hide helper columns W..Z
    for h_col in ("W", "X", "Y", "Z"):
        ws_sim.column_dimensions[h_col].hidden = True

    # Conditional Formatting on Strategic Decision (Col U) and Macroeconomic Strain DataBars (Col J)
    for txt, bg, fg in [
        (act_1, RED_BG, RED_TXT),
        (act_2, AMBER_BG, AMBER_TXT),
        (act_3, GREEN_BG, GREEN_TXT),
        (act_4, BLUE_BG, BLUE_TXT),
    ]:
        ws_sim.conditional_formatting.add(
            f"U{r0}:U{r1}",
            CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=PatternFill("solid", fgColor=bg), font=Font(name="Calibri", size=9, bold=True, color=fg)),
        )
    ws_sim.conditional_formatting.add(
        f"J{r0}:J{r1}",
        DataBarRule(start_type="num", start_value=0, end_type="max", color="DC2626"),
    )
    ws_sim.conditional_formatting.add(
        f"G{r0}:G{r1}",
        DataBarRule(start_type="num", start_value=0, end_type="max", color="2563EB"),
    )

    ws_sim.freeze_panes = "D10"
    ws_sim.auto_filter.ref = f"B9:U{r1}"

    for ci, w in [
        (1, 3), (2, 8), (3, 27), (4, 27), (5, 21), (6, 24),
        (7, 17), (8, 14), (9, 16), (10, 18), (11, 17), (12, 18),
        (13, 15), (14, 18), (15, 15), (16, 18), (17, 15), (18, 19),
        (19, 14), (20, 14), (21, 36),
    ]:
        ws_sim.column_dimensions[get_column_letter(ci)].width = w

    # ==========================================================================
    # TAB 3: Policy_Comparison_Matrix / Comparativo_3_Politicas
    # ==========================================================================
    ws_pol.merge_cells("B2:I2")
    ws_pol["B2"] = (
        "PROVA DE IMPACTO PARA TOMADA DE DECISÃO: INÉRCIA ATUAL vs. REALOCAÇÃO INTELIGENTE (MESMO ORÇAMENTO!)"
        if is_pt
        else "EXECUTIVE DECISION PROOF: STATUS QUO INERTIA vs. BUDGET-NEUTRAL SMART REALLOCATION"
    )
    ws_pol["B2"].font = st["title_font"]
    ws_pol["B2"].fill = st["ban_fill"]
    ws_pol["B2"].alignment = Alignment(vertical="center", indent=1)
    ws_pol.row_dimensions[2].height = 28

    sim_sh = t_names["sim"]
    p_hdrs = (
        ["Região Geográfica (196 Países Soberanos)", "Pessoas Deslocadas", "PIB Regional (US$ Bi)", "Sobrecarga (Desloc./US$1Bi)", "Ajuda na Inércia Pós-Choque", "Orçamento c/ Política Ativa", "Realocação Líquida (+ / -)", "Anfitriões Matriz Limpa (>=60%)"]
        if is_pt
        else ["Geographic Region (196 Sovereign States)", "Displaced Population", "Regional Real GDP ($B)", "Strain (Displaced/$1B GDP)", "Status Quo Post-Shock Aid", "Active Smart Policy Aid", "Net Capital Shift (+ / -)", "Clean-Grid Hosts (>=60% Renew.)"]
    )
    ws_pol.row_dimensions[5].height = 28
    for off, h in enumerate(p_hdrs):
        c = ws_pol.cell(5, 2 + off, h)
        c.font = st["hdr_font"]
        c.fill = st["hdr_fill"]
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = st["bdr"]

    regs = sorted(list({reg_pt.get(x, x) if is_pt else x for x in dim_c["region_name"].unique()}))
    r_reg = f"{sim_sh}!$D${r0}:$D${r1}"
    for i, rg in enumerate(regs):
        rr = 6 + i
        ws_pol.cell(rr, 2, rg)
        ws_pol.cell(rr, 3, f"=SUMIFS({sim_sh}!$G${r0}:$G${r1},{r_reg},B{rr})").number_format = "#,##0"
        ws_pol.cell(rr, 4, f"=SUMIFS({sim_sh}!$I${r0}:$I${r1},{r_reg},B{rr})").number_format = "$#,##0.0"
        ws_pol.cell(rr, 5, f"=IF(D{rr}>0,C{rr}/D{rr},0)").number_format = "#,##0"
        ws_pol.cell(rr, 6, f"=SUMIFS({sim_sh}!$N${r0}:$N${r1},{r_reg},B{rr})").number_format = "$#,##0"
        ws_pol.cell(rr, 7, f"=SUMIFS({sim_sh}!$P${r0}:$P${r1},{r_reg},B{rr})").number_format = "$#,##0"
        ws_pol.cell(rr, 8, f"=G{rr}-F{rr}").number_format = "+$#,##0;-$#,##0;$0"
        ws_pol.cell(rr, 9, f'=COUNTIFS({r_reg},B{rr},{sim_sh}!$S${r0}:$S${r1},">=0.6",{sim_sh}!$G${r0}:$G${r1},">=100000")').number_format = "#,##0"
        for ci in range(2, 10):
            ws_pol.cell(rr, ci).font = st["cell_font"]
            ws_pol.cell(rr, ci).border = st["bdr"]

    tr = 6 + len(regs)
    ws_pol.cell(tr, 2, "TOTAL GLOBAL (196 PAÍSES — ORÇAMENTO NEUTRO)" if is_pt else "GLOBAL SOVEREIGN TOTAL (196 STATES — BUDGET NEUTRAL)")
    for ci, fmt in [(3, "#,##0"), (4, "$#,##0.0"), (6, "$#,##0"), (7, "$#,##0"), (8, "+$#,##0;-$#,##0;$0"), (9, "#,##0")]:
        cl = get_column_letter(ci)
        ws_pol.cell(tr, ci, f"=SUM({cl}6:{cl}{tr-1})").number_format = fmt
    ws_pol.cell(tr, 5, f"=IF(D{tr}>0,C{tr}/D{tr},0)").number_format = "#,##0"
    for ci in range(2, 10):
        ws_pol.cell(tr, ci).font = st["bold_font"]
        ws_pol.cell(tr, ci).fill = st["card_fill"]
        ws_pol.cell(tr, ci).border = st["bdr"]

    for ci, w in [(1, 3), (2, 34), (3, 19), (4, 19), (5, 20), (6, 21), (7, 21), (8, 21), (9, 22)]:
        ws_pol.column_dimensions[get_column_letter(ci)].width = w

    # ==========================================================================
    # TAB 1: Executive_Dashboard / Painel_Decisao_Executiva
    # ==========================================================================
    ws_dash.merge_cells("B2:M2")
    ws_dash["B2"] = (
        "COCKPIT EXECUTIVO DE DECISÃO — SOBRECARGA DO PIB, RISCO GEOPOLÍTICO & CO-FINANCIAMENTO VERDE (196 PAÍSES)"
        if is_pt
        else "EXECUTIVE DECISION COCKPIT — GDP HOST STRAIN, DONOR DEPENDENCY & GREEN CO-FINANCING (196 SOVEREIGN STATES)"
    )
    ws_dash["B2"].font = st["title_font"]
    ws_dash["B2"].fill = st["ban_fill"]
    ws_dash["B2"].alignment = Alignment(vertical="center", indent=1)
    ws_dash.row_dimensions[2].height = 30

    ws_dash.merge_cells("B3:M3")
    ws_dash["B3"] = (
        "Fontes Auditáveis (Aba 5): ACNUR/ONU + ForeignAssistance.gov + OCDE-DAC (Todos Doadores) + Banco Mundial WDI / Penn World Table (PIB 99,5%) + OWID Energia"
        if is_pt
        else "Verified Sources (Tab 5): UNHCR + ForeignAssistance.gov + OECD-DAC (All Donors) + World Bank WDI / Penn World Table (99.5% Sovereign GDP) + OWID Energy"
    )
    ws_dash["B3"].font = st["sub_font"]
    ws_dash["B3"].fill = st["sub_fill"]
    ws_dash["B3"].alignment = Alignment(vertical="center", indent=1)
    ws_dash.row_dimensions[3].height = 20

    ws_dash["B5"] = "Ano Ativo:" if is_pt else "Active Year:"
    ws_dash["C5"] = f"={sim_sh}!C5"
    ws_dash["D5"] = "Choque EUA:" if is_pt else "U.S. Shock:"
    ws_dash["E5"] = f"={sim_sh}!F5"
    ws_dash["E5"].number_format = "+0%;-0%;0%"
    ws_dash["F5"] = "Política Ativa:" if is_pt else "Active Policy:"
    ws_dash.merge_cells("G5:I5")
    ws_dash["G5"] = f"={sim_sh}!I5"
    ws_dash["J5"] = "Piso Global:" if is_pt else "Survival Floor:"
    ws_dash["K5"] = f"={sim_sh}!M5"
    ws_dash["K5"].number_format = "$#,##0"
    ws_dash["L5"] = "Fontes Oficiais:" if is_pt else "Audit Trail:"
    ws_dash["M5"] = "Ver Aba 5" if is_pt else "See Tab 5"

    for c_l in ("B5", "D5", "F5", "J5", "L5"):
        ws_dash[c_l].font = st["klbl_font"]
    for c_v in ("C5", "E5", "G5", "H5", "I5", "K5", "M5"):
        ws_dash[c_v].font = st["bold_font"]
        ws_dash[c_v].fill = st["inp_fill"]
        ws_dash[c_v].border = st["bdr"]
        ws_dash[c_v].alignment = Alignment(horizontal="center")

    # 6 Decision-Oriented KPI Cards (Rows 7-8)
    f_tier = f'{sim_sh}!$F${r0}:$F${r1},"{tier_dev}"'
    f_disp_pos = f'{sim_sh}!$G${r0}:$G${r1},">=50000"'
    kpis = [
        (
            "B", "C",
            "DESLOCADOS (196 PAÍSES SOBERANOS)" if is_pt else "FORCIBLY DISPLACED (196 STATES)",
            f"={sim_sh}!G7", "#,##0",
        ),
        (
            "D", "E",
            "AJUDA MUNDIAL PÓS-CHOQUE (OCDE+EUA)" if is_pt else "POST-SHOCK GLOBAL AID (ALL DONORS)",
            f"={sim_sh}!P7", "$#,##0",
        ),
        (
            "F", "G",
            "CRISES EM COLAPSO NA INÉRCIA (<PISO)" if is_pt else "COLLAPSED CRISES IN STATUS QUO",
            f'=COUNTIFS({f_tier},{f_disp_pos},{sim_sh}!$O${r0}:$O${r1},"<"&{sim_sh}!$M$5)',
            '#,##0" Crises"',
        ),
        (
            "H", "I",
            "CRISES EM COLAPSO C/ POLÍTICA ATIVA" if is_pt else "COLLAPSED CRISES WITH SMART POLICY",
            f'=COUNTIFS({f_tier},{f_disp_pos},{sim_sh}!$Q${r0}:$Q${r1},"<"&{sim_sh}!$M$5)',
            '#,##0" Crises"',
        ),
        (
            "J", "K",
            "CRISES REFÉNS DOS EUA (>=40% DEP.)" if is_pt else "HIGH US-DEPENDENCY CRISES (>=40%)",
            f'=COUNTIFS({f_tier},{sim_sh}!$G${r0}:$G${r1},">=250000",{sim_sh}!$M${r0}:$M${r1},">=0.4")',
            '#,##0" Países"' if is_pt else '#,##0" States"',
        ),
        (
            "L", "M",
            "ANFITRIÕES MATRIZ LIMPA (>=60% RENOV.)" if is_pt else "CLEAN-GRID REFUGEE HOSTS (>=60%)",
            f'=COUNTIFS({sim_sh}!$G${r0}:$G${r1},">=200000",{sim_sh}!$S${r0}:$S${r1},">=0.6")',
            '#,##0" Países"' if is_pt else '#,##0" States"',
        ),
    ]
    ws_dash.row_dimensions[7].height = 18
    ws_dash.row_dimensions[8].height = 28
    for c1, c2, lbl, fml, fmt in kpis:
        ws_dash.merge_cells(f"{c1}7:{c2}7")
        ws_dash.merge_cells(f"{c1}8:{c2}8")
        ws_dash[f"{c1}7"] = lbl
        ws_dash[f"{c1}7"].font = st["klbl_font"]
        ws_dash[f"{c1}7"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash[f"{c1}8"] = fml
        ws_dash[f"{c1}8"].font = st["kval_font"]
        ws_dash[f"{c1}8"].number_format = fmt
        ws_dash[f"{c1}8"].alignment = Alignment(horizontal="center", vertical="center")
        for rk in (7, 8):
            for cl in (c1, c2):
                ws_dash[f"{cl}{rk}"].fill = st["card_fill"]
                ws_dash[f"{cl}{rk}"].border = st["bdr"]

    # Spotlight Table of Top 15 Developing Crises (Rows 11..26)
    ws_dash["B10"] = (
        "PAINEL DE DECISÃO: AS 15 MAIORES CRISES EM PAÍSES EM DESENVOLVIMENTO (VEJA TODOS OS 196 PAÍSES E FONTES NAS ABAS 2 E 5)"
        if is_pt
        else "DECISION MATRIX: TOP 15 DEVELOPING HUMANITARIAN CRISES (ALL 196 SOVEREIGN NATIONS & SOURCES ON TABS 2 & 5)"
    )
    ws_dash["B10"].font = st["sec_font"]

    sp_hdrs = (
        ["ISO3", "País Soberano", "Deslocados", "PIB Real (US$ Bi)", "Sobrecarga (Desl./1Bi PIB)", "Dep. EUA (%)", "US$/Pess. Inércia", "US$/Pess. Política", "Realocar (+ / - US$)", "Eletr. Renov.", "CO2/PIB", "DECISÃO EXECUTIVA RECOMENDADA"]
        if is_pt
        else ["ISO3", "Sovereign State", "Displaced", "Real GDP ($B)", "Strain (Disp/$1B GDP)", "US Dep. (%)", "Status Quo $/P", "Smart Policy $/P", "Capital Shift ($)", "Renew. Elec", "CO2/GDP", "RECOMMENDED EXECUTIVE ACTION"]
    )
    ws_dash.row_dimensions[11].height = 26
    for off, h in enumerate(sp_hdrs):
        c = ws_dash.cell(11, 2 + off, h)
        c.font = st["hdr_font"]
        c.fill = st["hdr_fill"]
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = st["bdr"]

    dev_rows = [
        r0 + i for i, r_inf in enumerate(dim_c.itertuples(index=False))
        if r_inf.sovereign_tier == "Developing Sovereign"
    ][:15]

    dash_links = [
        ("B", "@", "center"),
        ("C", "@", "left"),
        ("G", "#,##0", "right"),
        ("I", "$#,##0.0", "right"),
        ("J", "#,##0", "right"),
        ("M", "0.0%", "right"),
        ("O", "$#,##0.00", "right"),
        ("Q", "$#,##0.00", "right"),
        ("R", "+$#,##0;-$#,##0;$0", "right"),
        ("S", "0.0%", "right"),
        ("T", "0.000", "right"),
        ("U", "@", "center"),
    ]
    for idx, sr in enumerate(dev_rows):
        dr = 12 + idx
        zf = st["zeb_fill"] if (idx % 2 == 1) else None
        for coff, (scol, nfmt, aln) in enumerate(dash_links):
            c = ws_dash.cell(dr, 2 + coff, f"={sim_sh}!{scol}{sr}")
            if nfmt != "@":
                c.number_format = nfmt
            c.font = st["cell_font"]
            c.border = st["bdr"]
            c.alignment = Alignment(horizontal=aln)
            if zf and coff != 11:
                c.fill = zf

    for txt, bg, fg in [
        (act_1, RED_BG, RED_TXT),
        (act_2, AMBER_BG, AMBER_TXT),
        (act_3, GREEN_BG, GREEN_TXT),
        (act_4, BLUE_BG, BLUE_TXT),
    ]:
        ws_dash.conditional_formatting.add(
            "M12:M26",
            CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=PatternFill("solid", fgColor=bg), font=Font(name="Calibri", size=9, bold=True, color=fg)),
        )

    # Chart 1 (B28): Global Displaced (M) vs Global All-Donor ODA ($B) vs US Aid ($B)
    ch1 = LineChart()
    ch1.title = (
        "Deslocados (Milhões) vs. Ajuda Mundial OCDE e EUA (US$ Bi), 2015-2025"
        if is_pt
        else "Global Forced Displacement (M) vs. All-Donor ODA & U.S. Aid ($B), 2015-2025"
    )
    ch1.style = 10
    ch1.y_axis.title = "Milhões / US$ Bilhões" if is_pt else "Millions / USD Billions"
    ch1.height = 8.2
    ch1.width = 16.5
    ch1.add_data(Reference(ws_src, min_col=16, min_row=4, max_col=18, max_row=15), titles_from_data=True)
    ch1.set_categories(Reference(ws_src, min_col=15, min_row=5, max_row=15))
    ws_dash.add_chart(ch1, "B28")

    # Chart 2 (H28): Status Quo $/Person vs Smart Policy $/Person across Top 14 High-Strain Crises
    ch2 = BarChart()
    ch2.type = "bar"
    ch2.style = 11
    ch2.grouping = "clustered"
    ch2.overlap = -15
    ch2.title = (
        "Impacto da Decisão: US$/Pessoa na Inércia vs. Política Inteligente"
        if is_pt
        else "Decision Impact: Status Quo $/Person vs. Smart Policy $/Person"
    )
    ch2.height = 8.2
    ch2.width = 18.0
    ch2.add_data(Reference(ws_dash, min_col=8, min_row=11, max_col=9, max_row=25), titles_from_data=True)
    ch2.set_categories(Reference(ws_dash, min_col=3, min_row=12, max_row=25))
    ws_dash.add_chart(ch2, "H28")

    for ci, w in [
        (1, 3), (2, 7), (3, 25), (4, 15), (5, 14), (6, 17),
        (7, 12), (8, 15), (9, 15), (10, 17), (11, 12), (12, 11), (13, 34),
    ]:
        ws_dash.column_dimensions[get_column_letter(ci)].width = w

    wb.save(out_path)


def main() -> None:
    dim_c, panel, ann = load_196_sovereign_panel()
    target_en = OUT_EN
    try:
        generate_single_workbook("EN", target_en, dim_c, panel, ann)
    except PermissionError:
        target_en = OUT_DIR / "nexus_humanitarian_funding_simulator_v2.xlsx"
        generate_single_workbook("EN", target_en, dim_c, panel, ann)
    generate_single_workbook("PT", OUT_PT, dim_c, panel, ann)
    print(f"[SUCCESS] Built EN ({target_en.name}: {target_en.stat().st_size/1024:.1f} KB) & PT ({OUT_PT.name}: {OUT_PT.stat().st_size/1024:.1f} KB) across {len(dim_c)} Sovereign States!")


if __name__ == "__main__":
    main()
