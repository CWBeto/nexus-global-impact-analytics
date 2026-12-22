# Nexus Global Impact Analytics

An end-to-end, enterprise-grade data architecture integrating **Humanitarian Displacement**, **International Development Finance**, **Energy Transition & Carbon Intensity (ESG)**, and **Brazilian Municipal Socioeconomic Indicators** (2015–2025).

---

## Executive Overview

Organizations operating at global and national scales—ranging from multilateral agencies (**UNHCR / UN**) and government foreign-aid bodies (**U.S. & Brazilian Federal Governments**) to major energy operators and innovation hubs (**Itaipu Binacional, Itaipu Parquetec, ExxonMobil**)—frequently struggle with fragmented spreadsheets, inconsistent geographic identifiers, and disconnected BI silos.

This monorepo implements a unified analytical ecosystem where every layer shares **strictly conformed primary keys**:
- `iso3_code`: ISO 3166-1 alpha-3 sovereign territory identifier (global cross-dataset joins).
- `year`: Standardized calendar reference period (`2015`–`2025`).
- `ibge_code`: Official 7-digit Brazilian municipal identifier (sub-national granularity across 5,570 municipalities).

---

## Monorepo Architecture

| Directory | Analytical Layer & Core Stack | Business Purpose |
| :--- | :--- | :--- |
| `00_raw_data/` | Python Ingestion (`requests`, `pandas`) | Automated acquisition, validation, and standardization of official public APIs & catalogs |
| `01_excel_funding_model/` | Microsoft Excel (Financial & Allocation Modeling) | Executive scenario planning, funding gap analysis, and tabular auditability |
| `02_sql_impact_warehouse/` | PostgreSQL Serverless (Neon Cloud) | Cloud analytical data warehouse, dimensional modeling, and KPI views |
| `03_gsheets_ops_hub/` | Google Sheets | Collaborative field operations tracking and lightweight operational reporting |
| `04_tableau_humanitarian_story/` | Tableau Public | Global forced displacement flows, asylum pressure, and humanitarian aid storytelling |
| `05_powerbi_esg_cockpit/` | Microsoft Power BI | Renewable vs. fossil matrix transition, carbon intensity, and regional GDP/capita metrics |
| `06_python_pipeline_ai_copilot/` | Python, Streamlit, Gemini API, Render | Live cloud data app and natural-language AI executive copilot connected to Neon |
| `docs/` | Markdown Technical Governance | Enterprise data dictionary, schema contracts, and architectural documentation |

---

## Official Data Sources

1. **UNHCR Refugee Data Finder (`PopStatsOfficial` API):** Forced displacement, refugees, and asylum seekers by country of origin and asylum.
2. **ForeignAssistance.gov (U.S. Government):** International aid obligations and disbursements by partner country and sector.
3. **Our World in Data — CO2 & Energy Catalogs:** Primary energy mix, fossil vs. low-carbon share, and greenhouse gas intensity.
4. **IBGE (Localidades v1 & SIDRA Aggregated API v3):** Official Brazilian municipal hierarchy, Municipal GDP (Table 5938), and Resident Population (Table 6579).

---

## Security & Reproducibility

- **Zero Hardcoded Secrets:** Database URIs (`DATABASE_URL`) and AI credentials (`GEMINI_API_KEY`) are loaded strictly from local environment variables (`.env`), excluded via `.gitignore`.
- **Reproducible Environment:** Managed via isolated Python virtual environment (`.venv`) and pinned dependencies (`requirements.txt`).
