"""
Nexus Global Impact Analytics — Official Public Data Ingestion Pipeline (Delivery 0).

Acquires, validates, cleans, and standardizes official public datasets (2015-2025)
across four core analytical domains:
  1. Humanitarian Forced Displacement (UNHCR PopStatsOfficial SDMX v0 API)
  2. International Development & Humanitarian Aid (ForeignAssistance.gov CSVs)
  3. Global Energy Transition & Carbon Intensity (Our World in Data CO2 & Energy Catalogs)
  4. Brazilian Municipal Territorial & Socioeconomic Indicators (IBGE Localidades v1 & SIDRA v3)

Conformed Ecosystem Primary Keys:
  - Global Country-Year Tables : (iso3_code, year)
  - Brazilian Municipal Table  : (ibge_code) bridged via iso3_code = 'BRA'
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
IBGE_MUNICIPIOS_URL = "https://servicodados.ibge.gov.br/api/v1/localidades/municipios"
IBGE_SIDRA_PIB_URL = (
    "https://servicodados.ibge.gov.br/api/v3/agregados/5938/periodos/-1/variaveis/37"
)
IBGE_SIDRA_POP_URL = (
    "https://servicodados.ibge.gov.br/api/v3/agregados/6579/periodos/-1/variaveis/9324"
)

BRAZIL_UF_IDS = [
    11, 12, 13, 14, 15, 16, 17,
    21, 22, 23, 24, 25, 26, 27, 28, 29,
    31, 32, 33, 35,
    41, 42, 43,
    50, 51, 52, 53,
]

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
                "NexusGlobalImpactAnalytics/1.0 "
                "(Enterprise Data Architecture Portfolio; Python/Requests)"
            )
        }
    )
    return session


INVALID_ISO3_TOKENS = {"NAN", "NAT", "NIL", "NUL", "UND", "UNK"}


def is_valid_iso3(code: Any) -> bool:
    """Return True if value is a genuine 3-letter ISO-style alphabetic code."""
    if code is None or pd.isna(code):
        return False
    if not isinstance(code, str):
        return False
    cleaned = code.strip().upper()
    return (
        len(cleaned) == 3
        and cleaned.isalpha()
        and cleaned not in INVALID_ISO3_TOKENS
    )


# ------------------------------------------------------------------------------
# 1. UNHCR Refugee Data Finder (PopStatsOfficial SDMX API)
# ------------------------------------------------------------------------------
def fetch_unhcr_displacement(session: requests.Session) -> dict[str, Path]:
    """
    Download and aggregate UNHCR official forced displacement statistics (2015-2025).

    Uses SDMX dimension projection (pop_type, ref_area_adm0, area_ori_adm0) to
    prevent sub-national, sex, and age disaggregation double counting.
    Filters strictly to year-end consolidated stocks (YYYY-12) within 2015-2025.
    """
    logger.info("[1/4] Fetching UNHCR PopStatsOfficial API (%d-%d)...", START_YEAR, END_YEAR)
    t0 = time.time()

    params = {
        "time_period": f"ge:{START_YEAR}",
        "dimensions": "pop_type,ref_area_adm0,area_ori_adm0",
        "footnotes": "false",
    }
    resp = session.get(UNHCR_EXPORT_URL, params=params, timeout=90)
    resp.raise_for_status()

    df = pd.read_csv(io.BytesIO(resp.content), low_memory=False)
    logger.info(
        "      Downloaded %s raw SDMX bilateral records in %.1fs.",
        f"{len(df):,}",
        time.time() - t0,
    )

    # Keep year-end consolidated stocks (YYYY-12) to avoid mixing mid-year snapshots with annual series
    df["time_period"] = df["time_period"].astype(str).str.strip()
    df = df[df["time_period"].str.endswith("-12")].copy()
    df["year"] = df["time_period"].str.slice(0, 4).astype(int)
    df = df[(df["year"] >= START_YEAR) & (df["year"] <= END_YEAR)].copy()
    df["obs_value"] = pd.to_numeric(df["obs_value"], errors="coerce").fillna(0).astype("int64")

    df["asylum_iso3"] = df["ref_area_adm0"].astype(str).str.strip().str.upper()
    df["origin_iso3"] = df["area_ori_adm0"].astype(str).str.strip().str.upper()

    # A) Host / Asylum Country-Year metrics
    df_host_valid = df[df["asylum_iso3"].map(is_valid_iso3)].copy()
    host_names = (
        df_host_valid.groupby("asylum_iso3")["ref_area_adm0_label"]
        .first()
        .to_dict()
    )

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
        if raw_col in host_pivot.columns:
            host_pivot[clean_col] = host_pivot[raw_col].astype("int64")
        else:
            host_pivot[clean_col] = 0

    host_keep = ["iso3_code", "year"] + list(host_col_map.values())
    host_df = host_pivot[host_keep].copy()

    # Official UNHCR Forced Displacement Footprint hosted within territory
    # Note: IDP_UNHCR is a subset of IDP_IDMC; never sum both together!
    host_df["total_forcibly_displaced_in_country"] = (
        host_df["hosted_refugees_unhcr"]
        + host_df["hosted_refugees_unrwa"]
        + host_df["hosted_asylum_seekers"]
        + host_df["hosted_other_in_need_oip"]
        + host_df["internal_displaced_idmc"]
    )

    # B) Origin Country-Year outbound cross-border displacement metrics
    cross_border_types = ["REF_UNHCR", "REF_UNRWA", "ASY", "OIP"]
    df_orig_valid = df[
        df["origin_iso3"].map(is_valid_iso3) & df["pop_type"].isin(cross_border_types)
    ].copy()
    orig_names = (
        df_orig_valid.groupby("origin_iso3")["area_ori_adm0_label"]
        .first()
        .to_dict()
    )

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
        if raw_col in orig_pivot.columns:
            orig_pivot[clean_col] = orig_pivot[raw_col].astype("int64")
        else:
            orig_pivot[clean_col] = 0

    orig_df = orig_pivot[["iso3_code", "year"] + list(orig_col_map.values())].copy()
    orig_df["total_outbound_displaced_abroad"] = (
        orig_df["outbound_refugees_unhcr"]
        + orig_df["outbound_refugees_unrwa"]
        + orig_df["outbound_asylum_seekers"]
        + orig_df["outbound_other_in_need_oip"]
    )

    # Merge Host + Origin onto conformed primary key (iso3_code, year)
    merged = pd.merge(host_df, orig_df, on=["iso3_code", "year"], how="outer")
    name_lookup = {**orig_names, **host_names}
    merged["country_name"] = merged["iso3_code"].map(name_lookup).fillna(merged["iso3_code"])

    num_cols = [c for c in merged.columns if c not in ("iso3_code", "year", "country_name")]
    for col in num_cols:
        merged[col] = merged[col].fillna(0).astype("int64")

    ordered_cols = ["iso3_code", "country_name", "year"] + num_cols
    merged = merged[ordered_cols].sort_values(["iso3_code", "year"]).reset_index(drop=True)

    country_out = RAW_DIR / "clean_unhcr_displacement_2015_2025.csv"
    merged.to_csv(country_out, index=False, encoding="utf-8")

    # C) Bilateral Origin -> Asylum Corridors for Tableau Flow Storytelling
    df_corr = df[
        df["origin_iso3"].map(is_valid_iso3)
        & df["asylum_iso3"].map(is_valid_iso3)
        & df["pop_type"].isin(cross_border_types)
    ].copy()

    corr_pivot = (
        df_corr.pivot_table(
            index=[
                "year",
                "origin_iso3",
                "area_ori_adm0_label",
                "asylum_iso3",
                "ref_area_adm0_label",
            ],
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
            "year",
            "origin_iso3",
            "origin_country_name",
            "asylum_iso3",
            "asylum_country_name",
            "refugees_unhcr",
            "refugees_unrwa",
            "asylum_seekers",
            "other_in_need_oip",
            "total_corridor_displaced",
        ]
    ].sort_values(["year", "total_corridor_displaced"], ascending=[True, False])

    corridor_out = RAW_DIR / "clean_unhcr_corridors_2015_2025.csv"
    corr_clean.to_csv(corridor_out, index=False, encoding="utf-8")

    logger.info(
        "      Saved %s (%s rows) & %s (%s rows).",
        country_out.name,
        f"{len(merged):,}",
        corridor_out.name,
        f"{len(corr_clean):,}",
    )
    return {"unhcr_country": country_out, "unhcr_corridors": corridor_out}


# ------------------------------------------------------------------------------
# 2. ForeignAssistance.gov (Local Verification & Budget De-duplication)
# ------------------------------------------------------------------------------
def process_foreign_assistance() -> dict[str, Path]:
    """
    Verify and standardize manual downloads from ForeignAssistance.gov (2015-2025).

    Separates Obligations, Disbursements, Appropriations, and Budget Requests
    into distinct columns to prevent 4x budget inflation, and flags regional rollups.
    """
    logger.info("[2/4] Verifying ForeignAssistance.gov local files...")
    raw_country = RAW_DIR / "us_aid_country_summary.csv"
    raw_sector = RAW_DIR / "us_aid_sector_summary.csv"
    outputs: dict[str, Path] = {}

    if not raw_country.exists() or not raw_sector.exists():
        missing = [p.name for p in (raw_country, raw_sector) if not p.exists()]
        logger.warning(
            "      Missing manual ForeignAssistance.gov file(s): %s. "
            "Download from https://foreignassistance.gov/data into 00_raw_data/. "
            "Continuing with remaining official data sources...",
            ", ".join(missing),
        )
        return outputs

    # A) Country Summary Standardization
    df_c = pd.read_csv(raw_country, low_memory=False)
    df_c["year"] = pd.to_numeric(df_c["Fiscal Year"], errors="coerce")
    df_c = df_c.dropna(subset=["year"]).copy()
    df_c["year"] = df_c["year"].astype(int)
    df_c = df_c[(df_c["year"] >= START_YEAR) & (df_c["year"] <= END_YEAR)].copy()

    # Map U.S. State Dept Kosovo code ('CS-KM') to standard ISO3 ('XKX')
    df_c["iso3_code"] = (
        df_c["Country Code"]
        .astype(str)
        .str.strip()
        .str.upper()
        .replace({"CS-KM": "XKX"})
    )
    df_c = df_c[df_c["iso3_code"].map(is_valid_iso3)].copy()

    df_c["country_name"] = df_c["Country Name"].astype(str).str.strip()
    df_c["region_name"] = df_c["Region Name"].fillna("Unspecified").astype(str).str.strip()
    df_c["income_group_name"] = (
        df_c["Income Group Name"].fillna("Unclassified").astype(str).str.strip()
    )
    df_c["is_regional_aggregate"] = (
        df_c["country_name"].str.contains("Region|World", case=False, regex=True)
        | df_c["iso3_code"].isin(["WLD", "AFR", "ANS", "ASN", "EUR", "LAC", "MEN"])
    )

    df_c["current_amount"] = pd.to_numeric(df_c["current_amount"], errors="coerce").fillna(0.0)
    df_c["constant_amount"] = pd.to_numeric(df_c["constant_amount"], errors="coerce").fillna(0.0)

    tx_map = {
        "Obligations": "obligations",
        "Disbursements": "disbursements",
        "Appropriated and Planned": "appropriated_planned",
        "President's Budget Requests": "president_budget_request",
    }
    df_c["tx_slug"] = df_c["Transaction Type Name"].map(tx_map).fillna("other_tx")

    meta_c = (
        df_c.groupby(["iso3_code", "year"], as_index=False)
        .agg(
            country_name=("country_name", "first"),
            usaid_region_name=("region_name", "first"),
            income_group_name=("income_group_name", "first"),
            is_regional_aggregate=("is_regional_aggregate", "first"),
        )
    )

    piv_curr = (
        df_c.pivot_table(
            index=["iso3_code", "year"],
            columns="tx_slug",
            values="current_amount",
            aggfunc="sum",
            fill_value=0.0,
        )
        .add_suffix("_usd_current")
        .reset_index()
    )
    piv_const = (
        df_c.pivot_table(
            index=["iso3_code", "year"],
            columns="tx_slug",
            values="constant_amount",
            aggfunc="sum",
            fill_value=0.0,
        )
        .add_suffix("_usd_constant")
        .reset_index()
    )

    aid_country = meta_c.merge(piv_curr, on=["iso3_code", "year"], how="left").merge(
        piv_const, on=["iso3_code", "year"], how="left"
    )

    expected_tx_cols = [
        "obligations_usd_current",
        "disbursements_usd_current",
        "appropriated_planned_usd_current",
        "president_budget_request_usd_current",
        "obligations_usd_constant",
        "disbursements_usd_constant",
    ]
    for col in expected_tx_cols:
        if col not in aid_country.columns:
            aid_country[col] = 0.0
        aid_country[col] = aid_country[col].fillna(0.0).round(2)

    # Disbursement Execution Rate = Disbursements / Obligations (where Obligations > 0)
    aid_country["execution_rate_pct"] = (
        (aid_country["disbursements_usd_current"] / aid_country["obligations_usd_current"])
        .where(aid_country["obligations_usd_current"] > 0, 0.0)
        .mul(100.0)
        .round(2)
    )

    keep_c = [
        "iso3_code",
        "country_name",
        "year",
        "usaid_region_name",
        "income_group_name",
        "is_regional_aggregate",
        *expected_tx_cols,
        "execution_rate_pct",
    ]
    aid_country = aid_country[keep_c].sort_values(["iso3_code", "year"]).reset_index(drop=True)

    country_out = RAW_DIR / "clean_us_aid_country_2015_2025.csv"
    aid_country.to_csv(country_out, index=False, encoding="utf-8")
    outputs["us_aid_country"] = country_out

    # B) Sector Summary Standardization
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
    piv_s_curr = (
        df_s.pivot_table(
            index=["year", "sector_code"],
            columns="tx_slug",
            values="current_amount",
            aggfunc="sum",
            fill_value=0.0,
        )
        .add_suffix("_usd_current")
        .reset_index()
    )
    piv_s_const = (
        df_s.pivot_table(
            index=["year", "sector_code"],
            columns="tx_slug",
            values="constant_amount",
            aggfunc="sum",
            fill_value=0.0,
        )
        .add_suffix("_usd_constant")
        .reset_index()
    )

    aid_sector = meta_s.merge(piv_s_curr, on=["year", "sector_code"], how="left").merge(
        piv_s_const, on=["year", "sector_code"], how="left"
    )
    for col in [
        "obligations_usd_current",
        "disbursements_usd_current",
        "obligations_usd_constant",
        "disbursements_usd_constant",
    ]:
        if col not in aid_sector.columns:
            aid_sector[col] = 0.0
        aid_sector[col] = aid_sector[col].fillna(0.0).round(2)

    aid_sector = aid_sector[
        [
            "year",
            "sector_code",
            "category_name",
            "sector_name",
            "obligations_usd_current",
            "disbursements_usd_current",
            "obligations_usd_constant",
            "disbursements_usd_constant",
        ]
    ].sort_values(["year", "disbursements_usd_current"], ascending=[True, False])

    sector_out = RAW_DIR / "clean_us_aid_sector_2015_2025.csv"
    aid_sector.to_csv(sector_out, index=False, encoding="utf-8")
    outputs["us_aid_sector"] = sector_out

    logger.info(
        "      Saved %s (%s rows) & %s (%s rows).",
        country_out.name,
        f"{len(aid_country):,}",
        sector_out.name,
        f"{len(aid_sector):,}",
    )
    return outputs


# ------------------------------------------------------------------------------
# 3. Our World in Data — CO2 & Energy Catalogs
# ------------------------------------------------------------------------------
def fetch_owid_energy_and_co2(session: requests.Session) -> Path:
    """
    Download and merge official OWID CO2 and Energy catalogs (2015-2025).

    Filters out non-sovereign OWID_* aggregate pseudo-codes to eliminate
    double counting in global aggregations.
    """
    logger.info("[3/4] Fetching OWID CO2 & Energy official catalogs (%d-%d)...", START_YEAR, END_YEAR)
    t0 = time.time()

    r_co2 = session.get(OWID_CO2_URL, timeout=90)
    r_co2.raise_for_status()
    df_co2 = pd.read_csv(io.BytesIO(r_co2.content), low_memory=False)

    r_eng = session.get(OWID_ENERGY_URL, timeout=90)
    r_eng.raise_for_status()
    df_eng = pd.read_csv(io.BytesIO(r_eng.content), low_memory=False)

    logger.info(
        "      Downloaded OWID CO2 (%s rows) & OWID Energy (%s rows) in %.1fs.",
        f"{len(df_co2):,}",
        f"{len(df_eng):,}",
        time.time() - t0,
    )

    def clean_owid(df: pd.DataFrame) -> pd.DataFrame:
        out = df.dropna(subset=["iso_code"]).copy()
        out["iso_code"] = out["iso_code"].astype(str).str.strip().str.upper()
        # Exclude OWID_* regional/income pseudo-codes and missing codes
        out = out[out["iso_code"].map(is_valid_iso3)].copy()
        out["year"] = pd.to_numeric(out["year"], errors="coerce")
        out = out.dropna(subset=["year"]).copy()
        out["year"] = out["year"].astype(int)
        out = out[(out["year"] >= START_YEAR) & (out["year"] <= END_YEAR)].copy()
        out = out.drop_duplicates(subset=["iso_code", "year"], keep="first")
        return out.rename(columns={"iso_code": "iso3_code", "country": "country_name"})

    co2_clean = clean_owid(df_co2)
    eng_clean = clean_owid(df_eng)

    co2_select = [
        "iso3_code",
        "country_name",
        "year",
        "population",
        "gdp",
        "co2",
        "co2_per_capita",
        "co2_per_gdp",
        "co2_per_unit_energy",
        "total_ghg",
        "methane",
        "nitrous_oxide",
        "share_global_co2",
    ]
    co2_select = [c for c in co2_select if c in co2_clean.columns]
    co2_sub = co2_clean[co2_select].rename(
        columns={
            "co2": "co2_emissions_mt",
            "co2_per_capita": "co2_per_capita_tons",
            "co2_per_gdp": "co2_per_gdp_kg_per_intl_dollar",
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
    eng_sub = eng_clean[
        ["iso3_code", "country_name", "year", "population", *avail_eng.keys()]
    ].rename(
        columns={
            "country_name": "country_name_eng",
            "population": "population_eng",
            **avail_eng,
        }
    )

    merged = pd.merge(co2_sub, eng_sub, on=["iso3_code", "year"], how="outer")
    merged["country_name"] = merged["country_name"].fillna(merged["country_name_eng"])
    if "population" in merged.columns and "population_eng" in merged.columns:
        merged["population"] = merged["population"].fillna(merged["population_eng"])
    merged = merged.drop(
        columns=[c for c in ("country_name_eng", "population_eng") if c in merged.columns]
    )

    # Compute total primary energy (TWh) where fossil + low_carbon components exist
    if {"fossil_energy_twh", "low_carbon_energy_twh"}.issubset(merged.columns):
        merged["primary_energy_consumption_twh"] = (
            merged["fossil_energy_twh"].fillna(0) + merged["low_carbon_energy_twh"].fillna(0)
        ).where(
            merged["fossil_energy_twh"].notna() | merged["low_carbon_energy_twh"].notna()
        ).round(3)

    front_cols = ["iso3_code", "country_name", "year", "population", "gdp"]
    front_cols = [c for c in front_cols if c in merged.columns]
    other_cols = [c for c in merged.columns if c not in front_cols]
    merged = (
        merged[front_cols + other_cols]
        .sort_values(["iso3_code", "year"])
        .reset_index(drop=True)
    )

    out_path = RAW_DIR / "clean_owid_energy_co2_2015_2025.csv"
    merged.to_csv(out_path, index=False, encoding="utf-8")
    logger.info("      Saved %s (%s rows).", out_path.name, f"{len(merged):,}")
    return out_path


# ------------------------------------------------------------------------------
# 4. IBGE Localidades v1 & SIDRA Aggregated API v3 (Tables 5938 & 6579)
# ------------------------------------------------------------------------------
def _fetch_sidra_municipal_series(
    session: requests.Session, base_url: str, label: str
) -> tuple[dict[str, float | None], int]:
    """
    Fetch municipal (N6) series from IBGE Agregados API v3.
    Attempts bulk N6[all] first; falls back to state-by-state N6[N3[uf]] pagination if needed.
    """
    values_by_ibge: dict[str, float | None] = {}
    ref_year = 0

    def parse_payload(payload: list[dict[str, Any]]) -> None:
        nonlocal ref_year
        if not payload:
            return
        series_list = payload[0].get("resultados", [{}])[0].get("series", [])
        for item in series_list:
            mun_id = str(item.get("localidade", {}).get("id", "")).strip()
            serie = item.get("serie", {})
            for yr_str, raw_val in serie.items():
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
        logger.warning(
            "      Bulk N6[all] slow/failed for %s (%s); switching to state pagination...",
            label,
            exc,
        )

    for uf_id in BRAZIL_UF_IDS:
        resp = session.get(f"{base_url}?localidades=N6[N3[{uf_id}]]", timeout=45)
        resp.raise_for_status()
        parse_payload(resp.json())

    return values_by_ibge, ref_year


def fetch_ibge_municipal_indicators(session: requests.Session) -> Path:
    """
    Download Brazilian municipal hierarchy (Localidades v1) and join with
    IBGE SIDRA Table 5938 (Municipal GDP) and Table 6579 (Resident Population).

    Handles newly emancipated municipalities where legacy `microrregiao` is null
    (e.g., 5101837 - Boa Esperanca do Norte, MT) via `regiao-imediata` hierarchy.
    """
    logger.info("[4/4] Fetching IBGE Localidades & SIDRA Municipal APIs (Tables 5938 & 6579)...")
    t0 = time.time()

    r_mun = session.get(IBGE_MUNICIPIOS_URL, timeout=60)
    r_mun.raise_for_status()
    mun_json = r_mun.json()

    rows: list[dict[str, Any]] = []
    for m in mun_json:
        ibge_code = str(m.get("id", "")).strip()
        mun_name = str(m.get("nome", "")).strip()

        # Primary modern hierarchy: regiao-imediata -> regiao-intermediaria -> UF -> regiao
        reg_imediata = m.get("regiao-imediata") or {}
        reg_interm = reg_imediata.get("regiao-intermediaria") or {}
        uf_obj = reg_interm.get("UF") or {}

        # Fallback to legacy hierarchy if needed
        if not uf_obj:
            micro = m.get("microrregiao") or {}
            meso = micro.get("mesorregiao") or {}
            uf_obj = meso.get("UF") or {}

        reg_macro = uf_obj.get("regiao") or {}

        rows.append(
            {
                "ibge_code": ibge_code,
                "iso3_code": "BRA",
                "municipality_name": mun_name,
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

    gdp_map, gdp_year = _fetch_sidra_municipal_series(
        session, IBGE_SIDRA_PIB_URL, "SIDRA Table 5938 (GDP)"
    )
    pop_map, pop_year = _fetch_sidra_municipal_series(
        session, IBGE_SIDRA_POP_URL, "SIDRA Table 6579 (Population)"
    )

    # Align `year` within the 2015-2025 ecosystem window using the latest GDP reference year
    df_ibge["year"] = min(max(gdp_year, START_YEAR), END_YEAR)
    df_ibge["gdp_reference_year"] = gdp_year
    df_ibge["population_reference_year"] = pop_year

    df_ibge["gdp_thousand_brl"] = df_ibge["ibge_code"].map(gdp_map)
    df_ibge["gdp_current_brl"] = (df_ibge["gdp_thousand_brl"] * 1000.0).round(2)
    df_ibge["resident_population"] = (
        pd.to_numeric(df_ibge["ibge_code"].map(pop_map), errors="coerce").astype("Int64")
    )

    df_ibge["gdp_per_capita_brl"] = (
        df_ibge["gdp_current_brl"] / df_ibge["resident_population"].astype("float64")
    ).where(df_ibge["resident_population"] > 0).round(2)

    df_ibge = df_ibge.sort_values("ibge_code").reset_index(drop=True)

    out_path = RAW_DIR / "clean_ibge_municipal_indicators.csv"
    df_ibge.to_csv(out_path, index=False, encoding="utf-8")
    logger.info(
        "      Saved %s (%s municipalities | GDP year=%d | Pop year=%d) in %.1fs.",
        out_path.name,
        f"{len(df_ibge):,}",
        gdp_year,
        pop_year,
        time.time() - t0,
    )
    return out_path


# ------------------------------------------------------------------------------
# Pipeline Orchestrator & Executive Audit Summary
# ------------------------------------------------------------------------------
def main() -> int:
    """Execute full Delivery 0 data ingestion and print quality diagnostics."""
    logger.info("=== NEXUS GLOBAL IMPACT ANALYTICS — PUBLIC DATA INGESTION ===")
    t_start = time.time()
    session = build_http_session()

    generated_files: list[Path] = []
    try:
        unhcr_paths = fetch_unhcr_displacement(session)
        generated_files.extend(unhcr_paths.values())

        aid_paths = process_foreign_assistance()
        generated_files.extend(aid_paths.values())

        owid_path = fetch_owid_energy_and_co2(session)
        generated_files.append(owid_path)

        ibge_path = fetch_ibge_municipal_indicators(session)
        generated_files.append(ibge_path)
    except Exception as exc:  # noqa: BLE001
        logger.error("Pipeline aborted due to unexpected error: %s", exc)
        return 1
    finally:
        session.close()

    pk_contracts: dict[str, list[str]] = {
        "clean_unhcr_displacement_2015_2025.csv": ["iso3_code", "year"],
        "clean_unhcr_corridors_2015_2025.csv": ["year", "origin_iso3", "asylum_iso3"],
        "clean_us_aid_country_2015_2025.csv": ["iso3_code", "year"],
        "clean_us_aid_sector_2015_2025.csv": ["year", "sector_code"],
        "clean_owid_energy_co2_2015_2025.csv": ["iso3_code", "year"],
        "clean_ibge_municipal_indicators.csv": ["ibge_code"],
    }

    logger.info("=== INGESTION COMPLETED IN %.1fs — AUDIT SUMMARY ===", time.time() - t_start)
    for path in generated_files:
        size_mb = path.stat().st_size / (1024 * 1024)
        df_check = pd.read_csv(path, low_memory=False, keep_default_na=False)
        pk_cols = pk_contracts.get(path.name, [])
        dup_count = int(df_check.duplicated(subset=pk_cols).sum()) if pk_cols else 0
        if dup_count > 0:
            raise ValueError(f"Primary key violation in {path.name}: {dup_count} duplicates on {pk_cols}")
        logger.info(
            "  %-42s | %7s rows | %2d cols | %5.2f MB | PK %s OK",
            path.name,
            f"{len(df_check):,}",
            len(df_check.columns),
            size_mb,
            pk_cols,
        )

    return 0


if __name__ == "__main__":
    sys.exit(main())
