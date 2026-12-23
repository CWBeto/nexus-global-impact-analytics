# Enterprise Data Dictionary — Nexus Global Impact Analytics

**Document Version:** `1.0.0`  
**Temporal Scope:** `2015`–`2025` (with latest IBGE sub-national demographic & GDP releases)  
**Maintained By:** Data Architecture & Governance Engineering  

---

## 1. Conformed Primary Keys & Dimensional Grain Contract

To enable seamless interoperability across **Microsoft Excel (Power Pivot)**, **Neon Serverless PostgreSQL**, **Google Sheets**, **Tableau Public**, **Microsoft Power BI**, and **Python/Streamlit + Gemini AI**, all analytical datasets strictly enforce three conformed keys:

| Key Identifier | SQL Data Type | Format & Standard | Architectural Role |
| :--- | :--- | :--- | :--- |
| `iso3_code` | `CHAR(3)` | ISO 3166-1 alpha-3 uppercase (`BRA`, `USA`, `UKR`, `XKX`) | Universal sovereign/territory join key across humanitarian, financial, and energy/ESG tables |
| `year` | `INTEGER` | 4-digit calendar/fiscal reference year (`2015`–`2025`) | Standardized annual temporal grain for longitudinal and YoY trend analysis |
| `ibge_code` | `CHAR(7)` | Official 7-digit IBGE municipal code (`1100015`–`5300108`) | Sub-national primary key across all 5,571 Brazilian municipalities (bridged to global tables via `iso3_code = 'BRA'`) |

---

## 2. Dataset Catalog Summary (Canonical 196 Sovereign States Perimeter)

All global country-level datasets enforce the **196 Sovereign States Perimeter** (`193` UN Member States + State of Palestine `PSE` + Kosovo `XKX` + Taiwan `TWN`), eliminating `41` non-sovereign overseas island dependencies and `32` regional bureau pseudo-codes.

| File Name (`00_raw_data/`) | Rows | Columns | Primary Key (PK) | Official Upstream Source |
| :--- | ---: | ---: | :--- | :--- |
| `clean_unhcr_displacement_2015_2025.csv` | 2,092 | 20 | `(iso3_code, year)` | UNHCR Refugee Data Finder SDMX v0 API (`PopStatsOfficial`) |
| `clean_unhcr_corridors_2015_2025.csv` | 57,922 | 10 | `(year, origin_iso3, asylum_iso3)` | UNHCR Refugee Data Finder SDMX v0 API (`PopStatsOfficial`) |
| `clean_us_aid_country_2015_2025.csv` | 1,996 | 13 | `(iso3_code, year)` | U.S. Government ForeignAssistance.gov (`Country Summary`) |
| `clean_us_aid_sector_2015_2025.csv` | 368 | 8 | `(year, sector_code)` | U.S. Government ForeignAssistance.gov (`Sector Summary`) |
| `clean_macro_oda_196_sovereign_2015_2025.csv` | 2,156 | 8 | `(iso3_code, year)` | World Bank WDI (`NY.GDP.MKTP.PP.KD`, `NY.GDP.MKTP.KD`), Penn World Table `10.01` & OECD-DAC Global Net ODA |
| `clean_owid_energy_co2_2015_2025.csv` | 2,155 | 31 | `(iso3_code, year)` | Our World in Data (`owid_co2` & `owid_energy`) enriched with World Bank WDI GDP |
| `clean_ibge_municipal_indicators.csv` | 5,571 | 17 | `(ibge_code)` | IBGE Localidades API v1 & SIDRA Aggregated API v3 (Tables `5938` & `6579`) |

---

## 3. Detailed Table Schemas

### 3.1 `clean_unhcr_displacement_2015_2025.csv`
- **Grain:** One record per sovereign country/territory per calendar year-end stock (`YYYY-12`).
- **Primary Key:** `(iso3_code, year)`
- **Downstream Consumers:** Excel Funding Gap Model (`01`), `fact_displacement` (`02`), GSheets Ops Hub (`03`), Tableau Story (`04`), AI Copilot (`06`).

| Column Name | Data Type | Unit | Business Definition |
| :--- | :--- | :--- | :--- |
| `iso3_code` | `CHAR(3)` | Code | **PK** — ISO 3166-1 alpha-3 country identifier |
| `country_name` | `VARCHAR(120)` | Text | Standardized UNHCR English territory name |
| `year` | `INTEGER` | Year | **PK** — Reference year (`2015`–`2025`, year-end stock `YYYY-12`) |
| `hosted_refugees_unhcr` | `BIGINT` | Persons | Refugees residing in this country under UNHCR's mandate (`REF_UNHCR`) |
| `hosted_refugees_unrwa` | `BIGINT` | Persons | Palestine refugees residing in this territory under UNRWA's mandate (`REF_UNRWA`) |
| `hosted_asylum_seekers` | `BIGINT` | Persons | Individuals with pending asylum applications hosted in this country (`ASY`) |
| `hosted_other_in_need_oip` | `BIGINT` | Persons | Other people in need of international protection hosted in this country (`OIP`) |
| `internal_displaced_idmc` | `BIGINT` | Persons | Total conflict-induced Internally Displaced Persons compiled by IDMC (`IDP_IDMC`) |
| `internal_displaced_unhcr` | `BIGINT` | Persons | Subset of IDPs directly protected/assisted by UNHCR (`IDP_UNHCR` — **do not sum with `internal_displaced_idmc`**) |
| `stateless_non_displaced` | `BIGINT` | Persons | Non-displaced stateless population residing in the country (`STA_ND`) |
| `stateless_displaced` | `BIGINT` | Persons | Displaced stateless population (`STA_D`) |
| `returned_refugees` | `BIGINT` | Persons | Former refugees returning to their country of origin during the year (`RET`) |
| `returned_idps` | `BIGINT` | Persons | Internally displaced persons returning to habitual residence (`RDP`) |
| `host_community_assisted` | `BIGINT` | Persons | Local host-community members targeted by UNHCR assistance (`HST`) |
| `total_forcibly_displaced_in_country` | `BIGINT` | Persons | Official non-overlapping total hosted footprint: `REF_UNHCR + REF_UNRWA + ASY + OIP + IDP_IDMC` |
| `outbound_refugees_unhcr` | `BIGINT` | Persons | Refugees abroad originating from this country (`REF_UNHCR`) |
| `outbound_refugees_unrwa` | `BIGINT` | Persons | UNRWA-mandate refugees originating from this territory (`REF_UNRWA`) |
| `outbound_asylum_seekers` | `BIGINT` | Persons | Pending asylum-seekers abroad originating from this country (`ASY`) |
| `outbound_other_in_need_oip` | `BIGINT` | Persons | Other people in need of international protection abroad originating from this country (`OIP`) |
| `total_outbound_displaced_abroad` | `BIGINT` | Persons | Total cross-border displaced population originating from this country |

---

### 3.2 `clean_unhcr_corridors_2015_2025.csv`
- **Grain:** One record per active bilateral migration corridor (`origin_iso3` → `asylum_iso3`) per year.
- **Primary Key:** `(year, origin_iso3, asylum_iso3)`
- **Downstream Consumers:** Tableau Bilateral Flow Maps (`04`), SQL Analytical Queries (`02`).

| Column Name | Data Type | Unit | Business Definition |
| :--- | :--- | :--- | :--- |
| `year` | `INTEGER` | Year | **PK** — Reference year (`2015`–`2025`) |
| `origin_iso3` | `CHAR(3)` | Code | **PK / FK** — Country of origin ISO3 code |
| `origin_country_name` | `VARCHAR(120)` | Text | Country of origin English name |
| `asylum_iso3` | `CHAR(3)` | Code | **PK / FK** — Country of asylum (host) ISO3 code |
| `asylum_country_name` | `VARCHAR(120)` | Text | Country of asylum English name |
| `refugees_unhcr` | `BIGINT` | Persons | Bilateral refugees under UNHCR mandate |
| `refugees_unrwa` | `BIGINT` | Persons | Bilateral refugees under UNRWA mandate |
| `asylum_seekers` | `BIGINT` | Persons | Bilateral pending asylum-seekers |
| `other_in_need_oip` | `BIGINT` | Persons | Bilateral OIP displaced population |
| `total_corridor_displaced` | `BIGINT` | Persons | Sum of active cross-border displaced persons on this corridor (`> 0`) |

---

### 3.3 `clean_us_aid_country_2015_2025.csv`
- **Grain:** One record per partner country/regional bureau per U.S. fiscal year (`2015`–`2025`).
- **Primary Key:** `(iso3_code, year)`
- **Downstream Consumers:** Excel What-If Budget Simulator (`01`), `fact_foreign_aid` (`02`), Tableau Quadrant (`04`), Statistical Testing (`06`).

| Column Name | Data Type | Unit | Business Definition |
| :--- | :--- | :--- | :--- |
| `iso3_code` | `CHAR(3)` | Code | **PK** — Partner ISO3 code (harmonizes U.S. State Dept `CS-KM` to `XKX` for Kosovo) |
| `country_name` | `VARCHAR(120)` | Text | Partner country or regional bureau name |
| `year` | `INTEGER` | Year | **PK** — U.S. Fiscal Year (`2015`–`2025`) |
| `usaid_region_name` | `VARCHAR(80)` | Text | Geographic bureau classification in ForeignAssistance.gov |
| `income_group_name` | `VARCHAR(60)` | Text | World Bank / USAID income tier (`Low Income`, `Lower Middle Income`, etc.) |
| `is_regional_aggregate` | `BOOLEAN` | Flag | `True` for regional/global unallocated bureaus (`WLD`, `AFR`, `*Region`); filter `False` for sovereign country rollups |
| `obligations_usd_current` | `NUMERIC(18,2)` | Current USD | Legally binding financial commitments entered during the year |
| `disbursements_usd_current` | `NUMERIC(18,2)` | Current USD | Actual cash/funds paid out during the year |
| `appropriated_planned_usd_current` | `NUMERIC(18,2)` | Current USD | Enacted congressional appropriations and planned allocations |
| `president_budget_request_usd_current` | `NUMERIC(18,2)` | Current USD | Executive branch budget request (planning stage) |
| `obligations_usd_constant` | `NUMERIC(18,2)` | Constant USD | Inflation-adjusted obligations |
| `disbursements_usd_constant` | `NUMERIC(18,2)` | Constant USD | Inflation-adjusted disbursements |
| `execution_rate_pct` | `NUMERIC(8,2)` | Percentage (`%`) | Financial execution ratio: `(disbursements_usd_current / obligations_usd_current) * 100` |

---

### 3.4 `clean_us_aid_sector_2015_2025.csv`
- **Grain:** One record per international aid sector per fiscal year (`2015`–`2025`).
- **Primary Key:** `(year, sector_code)`

| Column Name | Data Type | Unit | Business Definition |
| :--- | :--- | :--- | :--- |
| `year` | `INTEGER` | Year | **PK** — Fiscal year (`2015`–`2025`) |
| `sector_code` | `VARCHAR(20)` | Code | **PK** — Official OECD DAC / ForeignAssistance sector code |
| `category_name` | `VARCHAR(100)` | Text | High-level thematic category (`Humanitarian Assistance`, `Economic Development`, `Health`, etc.) |
| `sector_name` | `VARCHAR(140)` | Text | Granular sector label |
| `obligations_usd_current` | `NUMERIC(18,2)` | Current USD | Sector-wide obligations in nominal USD |
| `disbursements_usd_current` | `NUMERIC(18,2)` | Current USD | Sector-wide disbursements in nominal USD |
| `obligations_usd_constant` | `NUMERIC(18,2)` | Constant USD | Inflation-adjusted sector obligations |
| `disbursements_usd_constant` | `NUMERIC(18,2)` | Constant USD | Inflation-adjusted sector disbursements |

---

### 3.5 `clean_owid_energy_co2_2015_2025.csv`
- **Grain:** One record per sovereign country/territory per calendar year (`2015`–`2025`), excluding `OWID_*` continental/income pseudo-codes.
- **Primary Key:** `(iso3_code, year)`
- **Downstream Consumers:** Excel Carbon Intensity (`01`), `fact_energy_co2_esg` (`02`), Tableau Climate Nexus (`04`), Power BI ESG Cockpit (`05`), Statistical Hypothesis Testing (`06`).

| Column Name | Data Type | Unit | Business Definition |
| :--- | :--- | :--- | :--- |
| `iso3_code` | `CHAR(3)` | Code | **PK** — ISO 3166-1 alpha-3 sovereign country code |
| `country_name` | `VARCHAR(120)` | Text | Standardized country name |
| `year` | `INTEGER` | Year | **PK** — Calendar year (`2015`–`2025`) |
| `population` | `BIGINT` | Persons | Total national resident population |
| `gdp` | `NUMERIC(20,2)` | Intl. USD | Real Gross Domestic Product (PPP-adjusted international dollars) |
| `co2_emissions_mt` | `NUMERIC(14,4)` | Million Tonnes (`Mt`) | Annual territorial fossil & cement CO2 emissions (excluding land-use change) |
| `co2_per_capita_tons` | `NUMERIC(12,4)` | `tCO2 / person` | Annual CO2 emissions per inhabitant |
| `co2_per_gdp_kg_per_intl_dollar` | `NUMERIC(12,4)` | `kgCO2 / $GDP` | Macroeconomic carbon intensity of GDP |
| `co2_per_unit_energy_kg_per_kwh` | `NUMERIC(12,4)` | `kgCO2 / kWh` | Primary energy carbon intensity |
| `total_ghg_mt_co2eq` | `NUMERIC(14,4)` | `MtCO2eq` | Total greenhouse gas emissions in CO2-equivalent |
| `methane_mt_co2eq` | `NUMERIC(14,4)` | `MtCO2eq` | Methane emissions in CO2-equivalent |
| `nitrous_oxide_mt_co2eq` | `NUMERIC(14,4)` | `MtCO2eq` | Nitrous oxide emissions in CO2-equivalent |
| `share_global_co2_pct` | `NUMERIC(8,4)` | Percentage (`%`) | Country's share of total global annual CO2 emissions |
| `fossil_energy_share_pct` | `NUMERIC(8,4)` | Percentage (`%`) | Share of primary energy consumption derived from coal, oil, and gas |
| `renewables_energy_share_pct` | `NUMERIC(8,4)` | Percentage (`%`) | Share of primary energy consumption derived from renewables |
| `low_carbon_energy_share_pct` | `NUMERIC(8,4)` | Percentage (`%`) | Share of primary energy consumption derived from renewables + nuclear |
| `fossil_energy_twh` | `NUMERIC(14,3)` | Terawatt-hours (`TWh`) | Primary fossil energy consumption (substitution method) |
| `renewables_energy_twh` | `NUMERIC(14,3)` | Terawatt-hours (`TWh`) | Primary renewable energy consumption |
| `low_carbon_energy_twh` | `NUMERIC(14,3)` | Terawatt-hours (`TWh`) | Primary low-carbon energy consumption |
| `hydro_energy_share_pct` | `NUMERIC(8,4)` | Percentage (`%`) | Share of primary energy from hydropower |
| `solar_energy_share_pct` | `NUMERIC(8,4)` | Percentage (`%`) | Share of primary energy from solar power |
| `wind_energy_share_pct` | `NUMERIC(8,4)` | Percentage (`%`) | Share of primary energy from wind power |
| `renewables_electricity_share_pct` | `NUMERIC(8,4)` | Percentage (`%`) | Share of electricity generation produced by renewable sources |
| `fossil_electricity_share_pct` | `NUMERIC(8,4)` | Percentage (`%`) | Share of electricity generation produced by fossil fuels |
| `hydro_electricity_twh` | `NUMERIC(14,3)` | Terawatt-hours (`TWh`) | Electricity generated from hydropower |
| `solar_electricity_twh` | `NUMERIC(14,3)` | Terawatt-hours (`TWh`) | Electricity generated from solar photovoltaics/thermal |
| `wind_electricity_twh` | `NUMERIC(14,3)` | Terawatt-hours (`TWh`) | Electricity generated from wind turbines |
| `electricity_carbon_intensity_gco2_kwh` | `NUMERIC(12,2)` | `gCO2eq / kWh` | Lifecycle carbon intensity of national electricity generation |
| `primary_energy_consumption_twh` | `NUMERIC(14,3)` | Terawatt-hours (`TWh`) | Total primary energy consumption (`fossil_energy_twh + low_carbon_energy_twh`) |

---

### 3.6 `clean_ibge_municipal_indicators.csv`
- **Grain:** One record per official Brazilian municipality (`5,571` municipalities).
- **Primary Key:** `(ibge_code)`
- **Foreign Key Bridge:** `iso3_code = 'BRA'` links sub-national Brazil to global tables.
- **Downstream Consumers:** `dim_brazil_municipality` & `fact_brazil_indicators` (`02`), GSheets Territorial Hub (`03`), Power BI Page 3 (`05`), AI Copilot (`06`).

| Column Name | Data Type | Unit | Business Definition |
| :--- | :--- | :--- | :--- |
| `ibge_code` | `CHAR(7)` | Code | **PK** — Official 7-digit IBGE municipality identifier (e.g., `4108304` = Foz do Iguaçu, PR) |
| `iso3_code` | `CHAR(3)` | Code | **FK** — Constant `'BRA'` bridging Brazilian municipalities to global dimensions |
| `municipality_name` | `VARCHAR(120)` | Text | Official municipality name in Portuguese (UTF-8) |
| `immediate_region_name` | `VARCHAR(120)` | Text | IBGE 2017+ Immediate Geographic Region (`regiao-imediata`) |
| `intermediate_region_name` | `VARCHAR(120)` | Text | IBGE 2017+ Intermediate Geographic Region (`regiao-intermediaria`) |
| `state_id` | `INTEGER` | Code | Official 2-digit IBGE Federation Unit numeric prefix (`11`–`53`) |
| `state_code` | `CHAR(2)` | Code | 2-letter Brazilian state abbreviation (`PR`, `SP`, `MT`, `DF`, etc.) |
| `state_name` | `VARCHAR(60)` | Text | Full Federation Unit name |
| `macroregion_code` | `VARCHAR(2)` | Code | Macroregion abbreviation (`N`, `NE`, `SE`, `S`, `CO`) |
| `macroregion_name` | `VARCHAR(30)` | Text | Official Brazilian macroregion (`Norte`, `Nordeste`, `Sudeste`, `Sul`, `Centro-Oeste`) |
| `year` | `INTEGER` | Year | Aligned ecosystem join year (`2023`) within the `2015`–`2025` window |
| `gdp_reference_year` | `INTEGER` | Year | Official IBGE SIDRA Table `5938` latest release year (`2023`) |
| `population_reference_year` | `INTEGER` | Year | Official IBGE SIDRA Table `6579` latest population estimate year (`2026`) |
| `gdp_thousand_brl` | `NUMERIC(18,2)` | `1,000 BRL` | Raw SIDRA Table `5938` Variable `37` value (Municipal GDP in thousand BRL) |
| `gdp_current_brl` | `NUMERIC(20,2)` | `BRL (R$)` | Municipal GDP at current market prices converted to full BRL (`gdp_thousand_brl * 1000`) |
| `resident_population` | `BIGINT` | Persons | Estimated municipal resident population (SIDRA Table `6579`, Variable `9324`) |
| `gdp_per_capita_brl` | `NUMERIC(14,2)` | `BRL / person` | Derived municipal economic productivity (`gdp_current_brl / resident_population`) |

---

## 4. Documented Data Governance & Quality Guardrails

1. **Elimination of Pandas `"NAN"` String Coercion Hazard:** Empty `iso_code` values in upstream CSVs are stripped prior to string upper-casing so `NaN` never coerces into a 3-character `"NAN"` pseudo-key.
2. **Non-Overlapping Forced Displacement Accounting:** `internal_displaced_unhcr` (`IDP_UNHCR`) is retained for operational visibility but excluded from `total_forcibly_displaced_in_country`, as it is already subsumed within `internal_displaced_idmc` (`IDP_IDMC`).
3. **U.S. Foreign Aid De-duplication & Regional Separation:** The four fiscal stages in ForeignAssistance.gov (*President's Budget Requests*, *Appropriated and Planned*, *Obligations*, and *Disbursements*) are pivoted into distinct columns, and multi-country regional bureaus are isolated via `is_regional_aggregate = True`.
4. **Kosovo ISO3 Harmonization:** U.S. State Department code `CS-KM` is mapped to `XKX` to match UNHCR and Our World in Data conventions.
5. **Newly Installed Brazilian Municipality Edge Case (`5101837`):** *Boa Esperança do Norte (MT)*—emancipated by Brazil's Supreme Court and installed in January 2025—has `resident_population = 5,983` (2026) and `NULL` in `gdp_current_brl` (2023), and lacks legacy `microrregiao` metadata in IBGE Localidades v1. All hierarchy attributes are resolved cleanly via `regiao-imediata`.
