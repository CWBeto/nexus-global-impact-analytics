"""
Nexus Global Impact Analytics — Official Public Data Ingestion Pipeline (v2.0 Enriched).

Acquires, validates, cleans, and standardizes official public datasets (2015-2025)
across six authoritative global & national institutions:
  1. UNHCR Refugee Data Finder SDMX v0 API (`PopStatsOfficial` forced displacement)
  2. U.S. Government ForeignAssistance.gov (`Country` & `Sector` bilateral aid summaries)
  3. World Bank Open Data WDI (`NY.GDP.MKTP.PP.KD` PPP GDP & `NY.GDP.MKTP.KD` Market GDP, 2015-2025)
     + Penn World Table 10.01 (`rgdpo`) for conflict/non-WB sovereign states (SYR, SSD, YEM, TWN)
  4. OECD Development Assistance Committee (`OECD-DAC` Net Global Official Aid from ALL donors, 2015-2025)
  5. Our World in Data / Ember / Global Carbon Project (`owid_co2` & `owid_energy` catalogs)
  6. IBGE Localidades v1 & SIDRA Aggregated API v3 (Tables `5938` Municipal GDP & `6579` Population)

Sovereign Perimeter:
  Enforces the canonical 196 Sovereign States perimeter (193 UN Member States +
  State of Palestine `PSE` + Kosovo `XKX` + Taiwan `TWN`), eliminating 41 non-sovereign
  overseas island dependencies and regional bureau pseudo-codes from country rankings.
"""

from __future__ import annotations

import io
import logging
import sys
import time
from pathlib import Path
from typing import Any

import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# ------------------------------------------------------------------------------
# Configuration & Official Endpoints
# ------------------------------------------------------------------------------
START_YEAR = 2015
END_YEAR = 2025

RAW_DIR = Path(__file__).resolve().parent

UNHCR_EXPORT_URL = "https://api-data.unhcr.org/api/v0/data/export/PopStatsOfficial"
OWID_CO2_URL = "https://catalog.ourworldindata.org/emissions/owid_co2/owid_co2.csv"
OWID_ENERGY_URL = "https://catalog.ourworldindata.org/energy/owid_energy/owid_energy.csv"

# Official World Bank WDI, Penn World Table 10.01 & OECD-DAC Mirrors (OWID Grapher API)
WB_GDP_PPP_URL = "https://ourworldindata.org/grapher/gdp-worldbank.csv?v=1&csvType=full&useColumnShortNames=true"
WB_GDP_USD_URL = "https://ourworldindata.org/grapher/gross-domestic-product.csv?v=1&csvType=full&useColumnShortNames=true"
PWT_GDP_PPP_URL = "https://ourworldindata.org/grapher/national-gdp-penn-world-table.csv?v=1&csvType=full&useColumnShortNames=true"
OECD_GLOBAL_ODA_URL = "https://ourworldindata.org/grapher/foreign-aid-received-net.csv?v=1&csvType=full&useColumnShortNames=true"

IBGE_MUNICIPIOS_URL = "https://servicodados.ibge.gov.br/api/v1/localidades/municipios"
IBGE_SIDRA_PIB_URL = "https://servicodados.ibge.gov.br/api/v3/agregados/5938/periodos/-1/variaveis/37"
IBGE_SIDRA_POP_URL = "https://servicodados.ibge.gov.br/api/v3/agregados/6579/periodos/-1/variaveis/9324"

BRAZIL_UF_IDS = [
    11, 12, 13, 14, 15, 16, 17,
    21, 22, 23, 24, 25, 26, 27, 28, 29,
    31, 32, 33, 35,
    41, 42, 43,
    50, 51, 52, 53,
]

# Exact 196 Sovereign States (193 UN Member States + PSE Palestine + XKX Kosovo + TWN Taiwan)
SOVEREIGN_196_ISO3: set[str] = {
    "AFG", "AGO", "ALB", "AND", "ARE", "ARG", "ARM", "ATG", "AUS", "AUT", "AZE",
    "BDI", "BEL", "BEN", "BFA", "BGD", "BGR", "BHR", "BHS", "BIH", "BLR", "BLZ",
    "BOL", "BRA", "BRB", "BRN", "BTN", "BWA", "CAF", "CAN", "CHE", "CHL", "CHN",
    "CIV", "CMR", "COD", "COG", "COL", "COM", "CPV", "CRI", "CUB", "CYP", "CZE",
    "DEU", "DJI", "DMA", "DNK", "DOM", "DZA", "ECU", "EGY", "ERI", "ESP", "EST",
    "ETH", "FIN", "FJI", "FRA", "FSM", "GAB", "GBR", "GEO", "GHA", "GIN", "GMB",
    "GNB", "GNQ", "GRC", "GRD", "GTM", "GUY", "HND", "HRV", "HTI", "HUN", "IDN",
    "IND", "IRL", "IRN", "IRQ", "ISL", "ISR", "ITA", "JAM", "JOR", "JPN", "KAZ",
    "KEN", "KGZ", "KHM", "KIR", "KNA", "KOR", "KWT", "LAO", "LBN", "LBR", "LBY",
    "LCA", "LIE", "LKA", "LSO", "LTU", "LUX", "LVA", "MAR", "MCO", "MDA", "MDG",
    "MDV", "MEX", "MHL", "MKD", "MLI", "MLT", "MMR", "MNE", "MNG", "MOZ", "MRT",
    "MUS", "MWI", "MYS", "NAM", "NER", "NGA", "NIC", "NLD", "NOR", "NPL", "NRU",
    "NZL", "OMN", "PAK", "PAN", "PER", "PHL", "PLW", "PNG", "POL", "PRK", "PRT",
    "PRY", "PSE", "QAT", "ROU", "RUS", "RWA", "SAU", "SDN", "SEN", "SGP", "SLB",
    "SLE", "SLV", "SMR", "SOM", "SRB", "SSD", "STP", "SUR", "SVK", "SVN", "SWE",
    "SWZ", "SYC", "SYR", "TCD", "TGO", "THA", "TJK", "TKM", "TLS", "TON", "TTO",
    "TUN", "TUR", "TUV", "TWN", "TZA", "UGA", "UKR", "URY", "USA", "UZB", "VCT",
    "VEN", "VNM", "VUT", "WSM", "XKX", "YEM", "ZAF", "ZMB", "ZWE",
}

INVALID_ISO3_TOKENS = {"NAN", "NAT", "NIL", "NUL", "UND", "UNK", "STA"}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("nexus_ingestion")


def build_http_session() -> requests.Session:
    """Create a resilient HTTP session with exponential backoff retries."""
    session = requests.Session()
    retry_policy = Retry(
        total=4,
        backoff_factor=1.5,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "HEAD"],
    )
    adapter = HTTPAdapter(max_retries=retry_policy)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    session.headers.update(
        {
            "User-Agent": (
                "NexusGlobalImpactAnalytics/2.0 "
                "(Enterprise Data Architecture Portfolio; Python/Requests)"
            )
        }
    )
    return session


def normalize_iso3(code: Any) -> str:
    """Harmonize upstream territory codes (including Kosovo variants) to uppercase ISO3."""
    if code is None or pd.isna(code):
        return ""
    cleaned = str(code).strip().upper()
    if cleaned in ("CS-KM", "OWID_KOS", "KOS"):
        return "XKX"
    return cleaned


def is_sovereign_196(code: Any) -> bool:
    """Return True strictly for the 196 sovereign states."""
    norm = normalize_iso3(code)
    return norm in SOVEREIGN_196_ISO3 and norm not in INVALID_ISO3_TOKENS


# ------------------------------------------------------------------------------
# 1. UNHCR Refugee Data Finder (PopStatsOfficial SDMX API)
# ------------------------------------------------------------------------------
def fetch_unhcr_displacement(session: requests.Session) -> dict[str, Path]:
    """Download and aggregate UNHCR official forced displacement statistics (2015-2025)."""
    logger.info("[1/5] Fetching UNHCR PopStatsOfficial API (%d-%d)...", START_YEAR, END_YEAR)
    t0 = time.time()

    params = {
        "time_period": f"ge:{START_YEAR}",
        "dimensions": "pop_type,ref_area_adm0,area_ori_adm0",
        "footnotes": "false",
    }
    resp = session.get(UNHCR_EXPORT_URL, params=params, timeout=90)
    resp.raise_for_status()

    df = pd.read_csv(io.BytesIO(resp.content), low_memory=False)
    df["time_period"] = df["time_period"].astype(str).str.strip()
    df = df[df["time_period"].str.endswith("-12")].copy()
    df["year"] = df["time_period"].str.slice(0, 4).astype(int)
    df = df[(df["year"] >= START_YEAR) & (df["year"] <= END_YEAR)].copy()
    df["obs_value"] = pd.to_numeric(df["obs_value"], errors="coerce").fillna(0).astype("int64")

    df["asylum_iso3"] = df["ref_area_adm0"].map(normalize_iso3)
    df["origin_iso3"] = df["area_ori_adm0"].map(normalize_iso3)

    df_host_valid = df[df["asylum_iso3"].map(is_sovereign_196)].copy()
    host_names = df_host_valid.groupby("asylum_iso3")["ref_area_adm0_label"].first().to_dict()

    host_pivot = (
        df_host_valid.pivot_table(
            index=["asylum_iso3", "year"],
            columns="pop_type",
            values="obs_value",
            aggfunc="sum",
            fill_value=0,
        )
        .reset_index()
        .rename(columns={"asylum_iso3": "iso3_code"})
    )

    host_col_map = {
        "REF_UNHCR": "hosted_refugees_unhcr",
        "REF_UNRWA": "hosted_refugees_unrwa",
        "ASY": "hosted_asylum_seekers",
        "OIP": "hosted_other_in_need_oip",
        "IDP_IDMC": "internal_displaced_idmc",
        "IDP_UNHCR": "internal_displaced_unhcr",
        "STA_ND": "stateless_non_displaced",
        "STA_D": "stateless_displaced",
        "RET": "returned_refugees",
        "RDP": "returned_idps",
        "HST": "host_community_assisted",
    }
    for raw_col, clean_col in host_col_map.items():
        host_pivot[clean_col] = (
            host_pivot[raw_col].astype("int64") if raw_col in host_pivot.columns else 0
        )

    host_df = host_pivot[["iso3_code", "year"] + list(host_col_map.values())].copy()
    host_df["total_forcibly_displaced_in_country"] = (
        host_df["hosted_refugees_unhcr"]
        + host_df["hosted_refugees_unrwa"]
        + host_df["hosted_asylum_seekers"]
        + host_df["hosted_other_in_need_oip"]
        + host_df["internal_displaced_idmc"]
    )

    cross_border_types = ["REF_UNHCR", "REF_UNRWA", "ASY", "OIP"]
    df_orig_valid = df[
        df["origin_iso3"].map(is_sovereign_196) & df["pop_type"].isin(cross_border_types)
    ].copy()
    orig_names = df_orig_valid.groupby("origin_iso3")["area_ori_adm0_label"].first().to_dict()

    orig_pivot = (
        df_orig_valid.pivot_table(
            index=["origin_iso3", "year"],
            columns="pop_type",
            values="obs_value",
            aggfunc="sum",
            fill_value=0,
        )
        .reset_index()
        .rename(columns={"origin_iso3": "iso3_code"})
    )

    orig_col_map = {
        "REF_UNHCR": "outbound_refugees_unhcr",
        "REF_UNRWA": "outbound_refugees_unrwa",
        "ASY": "outbound_asylum_seekers",
        "OIP": "outbound_other_in_need_oip",
    }
    for raw_col, clean_col in orig_col_map.items():
        orig_pivot[clean_col] = (
            orig_pivot[raw_col].astype("int64") if raw_col in orig_pivot.columns else 0
        )

    orig_df = orig_pivot[["iso3_code", "year"] + list(orig_col_map.values())].copy()
    orig_df["total_outbound_displaced_abroad"] = (
        orig_df["outbound_refugees_unhcr"]
        + orig_df["outbound_refugees_unrwa"]
        + orig_df["outbound_asylum_seekers"]
        + orig_df["outbound_other_in_need_oip"]
    )

    merged = pd.merge(host_df, orig_df, on=["iso3_code", "year"], how="outer")
    name_lookup = {**orig_names, **host_names}
    merged["country_name"] = merged["iso3_code"].map(name_lookup).fillna(merged["iso3_code"])

    num_cols = [c for c in merged.columns if c not in ("iso3_code", "year", "country_name")]
    for col in num_cols:
        merged[col] = merged[col].fillna(0).astype("int64")

    merged = (
        merged[["iso3_code", "country_name", "year"] + num_cols]
        .sort_values(["iso3_code", "year"])
        .reset_index(drop=True)
    )

    country_out = RAW_DIR / "clean_unhcr_displacement_2015_2025.csv"
    merged.to_csv(country_out, index=False, encoding="utf-8")

    # Bilateral corridors across the 196 sovereign states
    df_corr = df[
        df["origin_iso3"].map(is_sovereign_196)
        & df["asylum_iso3"].map(is_sovereign_196)
        & df["pop_type"].isin(cross_border_types)
    ].copy()

    corr_pivot = (
        df_corr.pivot_table(
            index=["year", "origin_iso3", "area_ori_adm0_label", "asylum_iso3", "ref_area_adm0_label"],
            columns="pop_type",
            values="obs_value",
            aggfunc="sum",
            fill_value=0,
        )
        .reset_index()
        .rename(
            columns={
                "area_ori_adm0_label": "origin_country_name",
                "ref_area_adm0_label": "asylum_country_name",
            }
        )
    )
    for raw_col, clean_col in [
        ("REF_UNHCR", "refugees_unhcr"),
        ("REF_UNRWA", "refugees_unrwa"),
        ("ASY", "asylum_seekers"),
        ("OIP", "other_in_need_oip"),
    ]:
        corr_pivot[clean_col] = (
            corr_pivot[raw_col].astype("int64") if raw_col in corr_pivot.columns else 0
        )

    corr_pivot["total_corridor_displaced"] = (
        corr_pivot["refugees_unhcr"]
        + corr_pivot["refugees_unrwa"]
        + corr_pivot["asylum_seekers"]
        + corr_pivot["other_in_need_oip"]
    )
    corr_clean = corr_pivot[corr_pivot["total_corridor_displaced"] > 0][
        [
            "year", "origin_iso3", "origin_country_name", "asylum_iso3", "asylum_country_name",
            "refugees_unhcr", "refugees_unrwa", "asylum_seekers", "other_in_need_oip",
            "total_corridor_displaced",
        ]
    ].sort_values(["year", "total_corridor_displaced"], ascending=[True, False])

    corridor_out = RAW_DIR / "clean_unhcr_corridors_2015_2025.csv"
    corr_clean.to_csv(corridor_out, index=False, encoding="utf-8")

    logger.info(
        "      Saved %s (%s rows) & %s (%s rows) in %.1fs.",
        country_out.name, f"{len(merged):,}", corridor_out.name, f"{len(corr_clean):,}", time.time() - t0
    )
    return {"unhcr_country": country_out, "unhcr_corridors": corridor_out}


# ------------------------------------------------------------------------------
# 2. ForeignAssistance.gov (Sovereign 196 Bilateral Aid)
# ------------------------------------------------------------------------------
def process_foreign_assistance() -> dict[str, Path]:
    """Verify and standardize ForeignAssistance.gov across the 196 sovereign countries."""
    logger.info("[2/5] Processing ForeignAssistance.gov local files (196 Sovereign Perimeter)...")
    raw_country = RAW_DIR / "us_aid_country_summary.csv"
    raw_sector = RAW_DIR / "us_aid_sector_summary.csv"
    outputs: dict[str, Path] = {}

    if not raw_country.exists() or not raw_sector.exists():
        logger.warning("      Missing manual ForeignAssistance.gov CSVs in 00_raw_data/. Continuing...")
        return outputs

    df_c = pd.read_csv(raw_country, low_memory=False)
    df_c["year"] = pd.to_numeric(df_c["Fiscal Year"], errors="coerce")
    df_c = df_c.dropna(subset=["year"]).copy()
    df_c["year"] = df_c["year"].astype(int)
    df_c = df_c[(df_c["year"] >= START_YEAR) & (df_c["year"] <= END_YEAR)].copy()

    df_c["iso3_code"] = df_c["Country Code"].map(normalize_iso3)
    df_c = df_c[df_c["iso3_code"].map(is_sovereign_196)].copy()

    df_c["country_name"] = df_c["Country Name"].astype(str).str.strip()
    df_c["region_name"] = df_c["Region Name"].fillna("Unspecified").astype(str).str.strip()
    df_c["income_group_name"] = df_c["Income Group Name"].fillna("Unclassified").astype(str).str.strip()
    df_c["is_regional_aggregate"] = False

    df_c["current_amount"] = pd.to_numeric(df_c["current_amount"], errors="coerce").fillna(0.0)
    df_c["constant_amount"] = pd.to_numeric(df_c["constant_amount"], errors="coerce").fillna(0.0)

    tx_map = {
        "Obligations": "obligations",
        "Disbursements": "disbursements",
        "Appropriated and Planned": "appropriated_planned",
        "President's Budget Requests": "president_budget_request",
    }
    df_c["tx_slug"] = df_c["Transaction Type Name"].map(tx_map).fillna("other_tx")

    meta_c = df_c.groupby(["iso3_code", "year"], as_index=False).agg(
        country_name=("country_name", "first"),
        usaid_region_name=("region_name", "first"),
        income_group_name=("income_group_name", "first"),
        is_regional_aggregate=("is_regional_aggregate", "first"),
    )

    piv_curr = (
        df_c.pivot_table(index=["iso3_code", "year"], columns="tx_slug", values="current_amount", aggfunc="sum", fill_value=0.0)
        .add_suffix("_usd_current")
        .reset_index()
    )
    piv_const = (
        df_c.pivot_table(index=["iso3_code", "year"], columns="tx_slug", values="constant_amount", aggfunc="sum", fill_value=0.0)
        .add_suffix("_usd_constant")
        .reset_index()
    )

    aid_country = meta_c.merge(piv_curr, on=["iso3_code", "year"], how="left").merge(
        piv_const, on=["iso3_code", "year"], how="left"
    )

    expected_tx_cols = [
        "obligations_usd_current", "disbursements_usd_current",
        "appropriated_planned_usd_current", "president_budget_request_usd_current",
        "obligations_usd_constant", "disbursements_usd_constant",
    ]
    for col in expected_tx_cols:
        if col not in aid_country.columns:
            aid_country[col] = 0.0
        aid_country[col] = aid_country[col].fillna(0.0).round(2)

    aid_country["execution_rate_pct"] = (
        (aid_country["disbursements_usd_current"] / aid_country["obligations_usd_current"])
        .where(aid_country["obligations_usd_current"] > 0, 0.0)
        .mul(100.0)
        .round(2)
    )

    keep_c = [
        "iso3_code", "country_name", "year", "usaid_region_name",
        "income_group_name", "is_regional_aggregate", *expected_tx_cols, "execution_rate_pct",
    ]
    aid_country = aid_country[keep_c].sort_values(["iso3_code", "year"]).reset_index(drop=True)

    country_out = RAW_DIR / "clean_us_aid_country_2015_2025.csv"
    aid_country.to_csv(country_out, index=False, encoding="utf-8")
    outputs["us_aid_country"] = country_out

    # Sector summary
    df_s = pd.read_csv(raw_sector, low_memory=False)
    df_s["year"] = pd.to_numeric(df_s["Fiscal Year"], errors="coerce")
    df_s = df_s.dropna(subset=["year"]).copy()
    df_s["year"] = df_s["year"].astype(int)
    df_s = df_s[(df_s["year"] >= START_YEAR) & (df_s["year"] <= END_YEAR)].copy()
    df_s["sector_code"] = df_s["International Sector Code"].astype(str).str.strip()
    df_s["sector_name"] = df_s["International Sector Name"].astype(str).str.strip()
    df_s["category_name"] = df_s["International Category Name"].astype(str).str.strip()
    df_s["tx_slug"] = df_s["Transaction Type Name"].map(tx_map).fillna("other_tx")
    df_s["current_amount"] = pd.to_numeric(df_s["current_amount"], errors="coerce").fillna(0.0)
    df_s["constant_amount"] = pd.to_numeric(df_s["constant_amount"], errors="coerce").fillna(0.0)

    meta_s = df_s.groupby(["year", "sector_code"], as_index=False).agg(
        category_name=("category_name", "first"),
        sector_name=("sector_name", "first"),
    )
    piv_s_curr = df_s.pivot_table(index=["year", "sector_code"], columns="tx_slug", values="current_amount", aggfunc="sum", fill_value=0.0).add_suffix("_usd_current").reset_index()
    piv_s_const = df_s.pivot_table(index=["year", "sector_code"], columns="tx_slug", values="constant_amount", aggfunc="sum", fill_value=0.0).add_suffix("_usd_constant").reset_index()
    aid_sector = meta_s.merge(piv_s_curr, on=["year", "sector_code"], how="left").merge(piv_s_const, on=["year", "sector_code"], how="left")
    for col in ["obligations_usd_current", "disbursements_usd_current", "obligations_usd_constant", "disbursements_usd_constant"]:
        aid_sector[col] = aid_sector.get(col, 0.0).fillna(0.0).round(2)

    aid_sector = aid_sector[
        ["year", "sector_code", "category_name", "sector_name", "obligations_usd_current", "disbursements_usd_current", "obligations_usd_constant", "disbursements_usd_constant"]
    ].sort_values(["year", "disbursements_usd_current"], ascending=[True, False])

    sector_out = RAW_DIR / "clean_us_aid_sector_2015_2025.csv"
    aid_sector.to_csv(sector_out, index=False, encoding="utf-8")
    outputs["us_aid_sector"] = sector_out

    logger.info("      Saved %s (%s rows) & %s (%s rows).", country_out.name, f"{len(aid_country):,}", sector_out.name, f"{len(aid_sector):,}")
    return outputs


# ------------------------------------------------------------------------------
# 3. Authoritative Macroeconomic GDP & Global OECD-DAC ODA (World Bank + PWT + OECD)
# ------------------------------------------------------------------------------
def fetch_worldbank_macro_and_oecd_oda(session: requests.Session) -> tuple[pd.DataFrame, Path]:
    """
    Fetch official 2015-2025 Real PPP GDP, Constant Market USD GDP, and Global All-Donor
    OECD-DAC Net Official Development Assistance across the 196 sovereign countries.
    """
    logger.info("[3/5] Fetching World Bank WDI GDP (2015-2025), Penn World Table & OECD-DAC Global Aid...")
    t0 = time.time()

    def load_series(url: str, target_col: str, ffill_within_country: bool = False) -> pd.DataFrame:
        r = session.get(url, timeout=45)
        r.raise_for_status()
        df = pd.read_csv(io.BytesIO(r.content), low_memory=False)
        val_col = [c for c in df.columns if c not in ("entity", "code", "year")][0]
        df["iso3_code"] = df["code"].map(normalize_iso3)
        df = df[df["iso3_code"].map(is_sovereign_196)].copy()
        df["year"] = pd.to_numeric(df["year"], errors="coerce")
        df = df.dropna(subset=["year"]).copy()
        df["year"] = df["year"].astype(int)
        df[target_col] = pd.to_numeric(df[val_col], errors="coerce")
        df = df.sort_values(["iso3_code", "year"]).drop_duplicates(subset=["iso3_code", "year"])
        if ffill_within_country:
            df[target_col] = df.groupby("iso3_code")[target_col].ffill()
        df = df[(df["year"] >= START_YEAR) & (df["year"] <= END_YEAR)].copy()
        return df[["iso3_code", "year", target_col]]

    wb_ppp = load_series(WB_GDP_PPP_URL, "wb_gdp_ppp_intl_usd", ffill_within_country=True)
    wb_usd = load_series(WB_GDP_USD_URL, "wb_gdp_market_const_usd", ffill_within_country=True)
    pwt_ppp = load_series(PWT_GDP_PPP_URL, "pwt_gdp_ppp_intl_usd", ffill_within_country=True)
    oecd_oda = load_series(OECD_GLOBAL_ODA_URL, "oecd_global_oda_net_usd", ffill_within_country=False)

    # Also pull Maddison PPP GDP from OWID CO2 specifically for PRK (North Korea, not in WB/PWT)
    co2_madd = pd.read_csv(
        io.BytesIO(session.get(OWID_CO2_URL, timeout=90).content),
        usecols=["iso_code", "year", "gdp"],
        low_memory=False,
    )
    co2_madd["iso3_code"] = co2_madd["iso_code"].map(normalize_iso3)
    co2_madd = co2_madd[co2_madd["iso3_code"].map(is_sovereign_196)].sort_values(["iso3_code", "year"])
    co2_madd["maddison_gdp_ppp"] = pd.to_numeric(co2_madd["gdp"], errors="coerce")
    co2_madd["maddison_gdp_ppp"] = co2_madd.groupby("iso3_code")["maddison_gdp_ppp"].ffill()
    co2_madd = co2_madd[(co2_madd["year"] >= START_YEAR) & (co2_madd["year"] <= END_YEAR)][
        ["iso3_code", "year", "maddison_gdp_ppp"]
    ].drop_duplicates(subset=["iso3_code", "year"])

    grid = pd.MultiIndex.from_product(
        [sorted(list(SOVEREIGN_196_ISO3)), list(range(START_YEAR, END_YEAR + 1))],
        names=["iso3_code", "year"],
    ).to_frame().reset_index(drop=True)

    macro = (
        grid.merge(wb_ppp, on=["iso3_code", "year"], how="left")
        .merge(wb_usd, on=["iso3_code", "year"], how="left")
        .merge(pwt_ppp, on=["iso3_code", "year"], how="left")
        .merge(co2_madd, on=["iso3_code", "year"], how="left")
        .merge(oecd_oda, on=["iso3_code", "year"], how="left")
    )

    def pick_source(row: pd.Series) -> str:
        if pd.notna(row["wb_gdp_ppp_intl_usd"]):
            return "World Bank WDI (NY.GDP.MKTP.PP.KD)"
        if pd.notna(row["pwt_gdp_ppp_intl_usd"]):
            return "Penn World Table 10.01 (rgdpo)"
        if pd.notna(row["maddison_gdp_ppp"]):
            return "Maddison Project Database (PPP)"
        if pd.notna(row["wb_gdp_market_const_usd"]):
            return "World Bank WDI Constant USD (NY.GDP.MKTP.KD)"
        return "Official Unavailable"

    macro["gdp_authoritative_source"] = macro.apply(pick_source, axis=1)
    macro["gdp_ppp_official_usd"] = (
        macro["wb_gdp_ppp_intl_usd"]
        .combine_first(macro["pwt_gdp_ppp_intl_usd"])
        .combine_first(macro["maddison_gdp_ppp"])
        .combine_first(macro["wb_gdp_market_const_usd"])
    )

    # Strictly country-isolated transform (never crosses country boundaries!)
    macro = macro.sort_values(["iso3_code", "year"]).reset_index(drop=True)
    macro["gdp_ppp_official_usd"] = macro.groupby("iso3_code")["gdp_ppp_official_usd"].transform(
        lambda s: s.ffill().bfill()
    )
    macro["wb_gdp_market_const_usd"] = macro.groupby("iso3_code")["wb_gdp_market_const_usd"].transform(
        lambda s: s.ffill().bfill()
    )

    out_path = RAW_DIR / "clean_macro_oda_196_sovereign_2015_2025.csv"
    macro.to_csv(out_path, index=False, encoding="utf-8")
    cov_24 = macro[macro["year"] == 2024]["gdp_ppp_official_usd"].notna().sum()
    logger.info(
        "      Saved %s (%s rows | 2024 GDP coverage: %d/196 sovereign states = %.1f%%) in %.1fs.",
        out_path.name, f"{len(macro):,}", cov_24, cov_24 / 196 * 100, time.time() - t0
    )
    return macro, out_path


# ------------------------------------------------------------------------------
# 4. Our World in Data — CO2 & Energy Catalogs (Enriched with Official WB GDP)
# ------------------------------------------------------------------------------
def fetch_owid_energy_and_co2(session: requests.Session, macro_df: pd.DataFrame) -> Path:
    """Download and merge OWID CO2 & Energy catalogs across the 196 sovereign states."""
    logger.info("[4/5] Fetching OWID CO2 & Energy catalogs & enriching with World Bank GDP...")
    t0 = time.time()

    df_co2 = pd.read_csv(io.BytesIO(session.get(OWID_CO2_URL, timeout=90).content), low_memory=False)
    df_eng = pd.read_csv(io.BytesIO(session.get(OWID_ENERGY_URL, timeout=90).content), low_memory=False)

    def clean_owid(df: pd.DataFrame) -> pd.DataFrame:
        out = df.dropna(subset=["iso_code"]).copy()
        out["iso3_code"] = out["iso_code"].map(normalize_iso3)
        out = out[out["iso3_code"].map(is_sovereign_196)].copy()
        out["year"] = pd.to_numeric(out["year"], errors="coerce")
        out = out.dropna(subset=["year"]).copy()
        out["year"] = out["year"].astype(int)
        out = out[(out["year"] >= START_YEAR) & (out["year"] <= END_YEAR)].copy()
        out = out.drop_duplicates(subset=["iso3_code", "year"], keep="first")
        return out.rename(columns={"country": "country_name"})

    co2_clean = clean_owid(df_co2)
    eng_clean = clean_owid(df_eng)

    co2_select = [
        "iso3_code", "country_name", "year", "population", "gdp",
        "co2", "co2_per_capita", "co2_per_gdp", "co2_per_unit_energy",
        "total_ghg", "methane", "nitrous_oxide", "share_global_co2",
    ]
    co2_select = [c for c in co2_select if c in co2_clean.columns]
    co2_sub = co2_clean[co2_select].rename(
        columns={
            "gdp": "maddison_legacy_gdp",
            "co2": "co2_emissions_mt",
            "co2_per_capita": "co2_per_capita_tons",
            "co2_per_gdp": "maddison_co2_per_gdp",
            "co2_per_unit_energy": "co2_per_unit_energy_kg_per_kwh",
            "total_ghg": "total_ghg_mt_co2eq",
            "methane": "methane_mt_co2eq",
            "nitrous_oxide": "nitrous_oxide_mt_co2eq",
            "share_global_co2": "share_global_co2_pct",
        }
    )

    eng_select_map = {
        "fossil_fuels_energy_share_pct": "fossil_energy_share_pct",
        "renewables_energy_share_pct": "renewables_energy_share_pct",
        "low_carbon_energy_share_pct": "low_carbon_energy_share_pct",
        "fossil_fuels_energy_twh": "fossil_energy_twh",
        "renewables_energy_twh": "renewables_energy_twh",
        "low_carbon_energy_twh": "low_carbon_energy_twh",
        "hydro_energy_share_pct": "hydro_energy_share_pct",
        "solar_energy_share_pct": "solar_energy_share_pct",
        "wind_energy_share_pct": "wind_energy_share_pct",
        "renewables_electricity_share_pct": "renewables_electricity_share_pct",
        "fossil_fuels_electricity_share_pct": "fossil_electricity_share_pct",
        "hydro_electricity_twh": "hydro_electricity_twh",
        "solar_electricity_twh": "solar_electricity_twh",
        "wind_electricity_twh": "wind_electricity_twh",
        "electricity_carbon_intensity_gco2eq_per_kwh": "electricity_carbon_intensity_gco2_kwh",
    }
    avail_eng = {k: v for k, v in eng_select_map.items() if k in eng_clean.columns}
    eng_sub = eng_clean[["iso3_code", "country_name", "year", "population", *avail_eng.keys()]].rename(
        columns={"country_name": "country_name_eng", "population": "population_eng", **avail_eng}
    )

    merged = pd.merge(co2_sub, eng_sub, on=["iso3_code", "year"], how="outer")
    merged["country_name"] = merged["country_name"].fillna(merged["country_name_eng"])
    merged["population"] = merged["population"].fillna(merged["population_eng"])
    merged = merged.drop(columns=["country_name_eng", "population_eng"])

    # Enrich with World Bank WDI / PWT Official 2015-2025 GDP!
    merged = merged.merge(
        macro_df[["iso3_code", "year", "gdp_ppp_official_usd", "wb_gdp_market_const_usd", "gdp_authoritative_source"]],
        on=["iso3_code", "year"],
        how="left",
    )
    merged["gdp"] = merged["gdp_ppp_official_usd"].combine_first(merged["maddison_legacy_gdp"])
    merged["co2_per_gdp_kg_per_intl_dollar"] = (
        (merged["co2_emissions_mt"] * 1e9) / merged["gdp"]
    ).where(merged["gdp"] > 0).round(4)

    if {"fossil_energy_twh", "low_carbon_energy_twh"}.issubset(merged.columns):
        merged["primary_energy_consumption_twh"] = (
            merged["fossil_energy_twh"].fillna(0) + merged["low_carbon_energy_twh"].fillna(0)
        ).where(merged["fossil_energy_twh"].notna() | merged["low_carbon_energy_twh"].notna()).round(3)

    merged = merged.drop(columns=[c for c in ("maddison_legacy_gdp", "maddison_co2_per_gdp", "gdp_ppp_official_usd") if c in merged.columns])

    front_cols = ["iso3_code", "country_name", "year", "population", "gdp", "wb_gdp_market_const_usd", "gdp_authoritative_source"]
    front_cols = [c for c in front_cols if c in merged.columns]
    other_cols = [c for c in merged.columns if c not in front_cols]
    merged = merged[front_cols + other_cols].sort_values(["iso3_code", "year"]).reset_index(drop=True)

    out_path = RAW_DIR / "clean_owid_energy_co2_2015_2025.csv"
    merged.to_csv(out_path, index=False, encoding="utf-8")
    logger.info("      Saved %s (%s rows) in %.1fs.", out_path.name, f"{len(merged):,}", time.time() - t0)
    return out_path


# ------------------------------------------------------------------------------
# 5. IBGE Localidades v1 & SIDRA Aggregated API v3 (Tables 5938 & 6579)
# ------------------------------------------------------------------------------
def _fetch_sidra_municipal_series(
    session: requests.Session, base_url: str, label: str
) -> tuple[dict[str, float | None], int]:
    values_by_ibge: dict[str, float | None] = {}
    ref_year = 0

    def parse_payload(payload: list[dict[str, Any]]) -> None:
        nonlocal ref_year
        if not payload:
            return
        for item in payload[0].get("resultados", [{}])[0].get("series", []):
            mun_id = str(item.get("localidade", {}).get("id", "")).strip()
            for yr_str, raw_val in item.get("serie", {}).items():
                if yr_str.isdigit():
                    ref_year = max(ref_year, int(yr_str))
                num_val = pd.to_numeric(raw_val, errors="coerce")
                values_by_ibge[mun_id] = None if pd.isna(num_val) else float(num_val)

    try:
        resp = session.get(f"{base_url}?localidades=N6[all]", timeout=60)
        resp.raise_for_status()
        parse_payload(resp.json())
        if len(values_by_ibge) >= 5500:
            return values_by_ibge, ref_year
    except Exception as exc:  # noqa: BLE001
        logger.warning("      Bulk N6[all] fallback for %s (%s)...", label, exc)

    for uf_id in BRAZIL_UF_IDS:
        resp = session.get(f"{base_url}?localidades=N6[N3[{uf_id}]]", timeout=45)
        resp.raise_for_status()
        parse_payload(resp.json())
    return values_by_ibge, ref_year


def fetch_ibge_municipal_indicators(session: requests.Session) -> Path:
    """Download Brazilian municipal hierarchy and join with SIDRA GDP & Population."""
    logger.info("[5/5] Fetching IBGE Localidades & SIDRA Municipal APIs (Tables 5938 & 6579)...")
    t0 = time.time()
    mun_json = session.get(IBGE_MUNICIPIOS_URL, timeout=60).json()

    rows: list[dict[str, Any]] = []
    for m in mun_json:
        reg_imediata = m.get("regiao-imediata") or {}
        reg_interm = reg_imediata.get("regiao-intermediaria") or {}
        uf_obj = reg_interm.get("UF") or ((m.get("microrregiao") or {}).get("mesorregiao") or {}).get("UF") or {}
        reg_macro = uf_obj.get("regiao") or {}
        rows.append(
            {
                "ibge_code": str(m.get("id", "")).strip(),
                "iso3_code": "BRA",
                "municipality_name": str(m.get("nome", "")).strip(),
                "immediate_region_name": str(reg_imediata.get("nome", "")).strip(),
                "intermediate_region_name": str(reg_interm.get("nome", "")).strip(),
                "state_id": int(uf_obj.get("id", 0) or 0),
                "state_code": str(uf_obj.get("sigla", "")).strip(),
                "state_name": str(uf_obj.get("nome", "")).strip(),
                "macroregion_code": str(reg_macro.get("sigla", "")).strip(),
                "macroregion_name": str(reg_macro.get("nome", "")).strip(),
            }
        )

    df_ibge = pd.DataFrame(rows)
    gdp_map, gdp_year = _fetch_sidra_municipal_series(session, IBGE_SIDRA_PIB_URL, "SIDRA 5938")
    pop_map, pop_year = _fetch_sidra_municipal_series(session, IBGE_SIDRA_POP_URL, "SIDRA 6579")

    df_ibge["year"] = min(max(gdp_year, START_YEAR), END_YEAR)
    df_ibge["gdp_reference_year"] = gdp_year
    df_ibge["population_reference_year"] = pop_year
    df_ibge["gdp_thousand_brl"] = df_ibge["ibge_code"].map(gdp_map)
    df_ibge["gdp_current_brl"] = (df_ibge["gdp_thousand_brl"] * 1000.0).round(2)
    df_ibge["resident_population"] = pd.to_numeric(df_ibge["ibge_code"].map(pop_map), errors="coerce").astype("Int64")
    df_ibge["gdp_per_capita_brl"] = (
        df_ibge["gdp_current_brl"] / df_ibge["resident_population"].astype("float64")
    ).where(df_ibge["resident_population"] > 0).round(2)
    df_ibge = df_ibge.sort_values("ibge_code").reset_index(drop=True)

    out_path = RAW_DIR / "clean_ibge_municipal_indicators.csv"
    df_ibge.to_csv(out_path, index=False, encoding="utf-8")
    logger.info("      Saved %s (%s municipalities) in %.1fs.", out_path.name, f"{len(df_ibge):,}", time.time() - t0)
    return out_path


def main() -> int:
    logger.info("=== NEXUS GLOBAL IMPACT ANALYTICS — ENRICHED 196-SOVEREIGN INGESTION ===")
    t_start = time.time()
    session = build_http_session()
    generated_files: list[Path] = []
    try:
        generated_files.extend(fetch_unhcr_displacement(session).values())
        generated_files.extend(process_foreign_assistance().values())
        macro_df, macro_path = fetch_worldbank_macro_and_oecd_oda(session)
        generated_files.append(macro_path)
        generated_files.append(fetch_owid_energy_and_co2(session, macro_df))
        generated_files.append(fetch_ibge_municipal_indicators(session))
    finally:
        session.close()

    pk_contracts = {
        "clean_unhcr_displacement_2015_2025.csv": ["iso3_code", "year"],
        "clean_unhcr_corridors_2015_2025.csv": ["year", "origin_iso3", "asylum_iso3"],
        "clean_us_aid_country_2015_2025.csv": ["iso3_code", "year"],
        "clean_us_aid_sector_2015_2025.csv": ["year", "sector_code"],
        "clean_macro_oda_196_sovereign_2015_2025.csv": ["iso3_code", "year"],
        "clean_owid_energy_co2_2015_2025.csv": ["iso3_code", "year"],
        "clean_ibge_municipal_indicators.csv": ["ibge_code"],
    }

    logger.info("=== INGESTION COMPLETED IN %.1fs — AUDIT SUMMARY ===", time.time() - t_start)
    for path in generated_files:
        size_mb = path.stat().st_size / (1024 * 1024)
        df_check = pd.read_csv(path, low_memory=False, keep_default_na=False)
        pk_cols = pk_contracts.get(path.name, [])
        if pk_cols and df_check.duplicated(subset=pk_cols).any():
            raise ValueError(f"PK duplicate violation in {path.name}")
        logger.info("  %-45s | %7s rows | %2d cols | %5.2f MB | PK OK", path.name, f"{len(df_check):,}", len(df_check.columns), size_mb)
    return 0


if __name__ == "__main__":
    sys.exit(main())
