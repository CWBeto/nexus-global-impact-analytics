# Delivery 1 — Global Humanitarian Funding Gap & What-If Budget Simulator (Microsoft Excel)

An enterprise-grade financial allocation and stress-testing workbook covering **all 237 sovereign countries and territories (2015–2025)**, engineered to evaluate international aid adequacy against forced displacement surges and macroeconomic carbon intensity.

---

## 1. Business Problem

Multilateral humanitarian agencies (**UNHCR / UN**), government foreign-assistance bodies (**U.S. & Partner Governments**), and corporate ESG / capital-allocation boards (**Itaipu Binacional, ExxonMobil**) confront two recurring analytical failures in spreadsheet models:
1. **Fragile `VLOOKUP` Silos & Unfiltered Stock Summations:** Disparate country naming conventions (`37` of `196` sovereign countries differ across UNHCR, USAID, and OWID), regional unallocated bureau codes (`$192.86B` across `32` non-country codes), negative accounting de-obligations, and accidental multi-year summation of population stocks corrupt executive metrics.
2. **Blind Linear Budget Cuts/Increases:** Decision-makers need an interactive, all-country parametric simulator (`-20%` to `+30%`) to measure marginal human impact across **every sovereign territory**—not merely a static Top-10 snapshot.

---

## 2. Technical Architecture

| Asset | Engineering Role |
| :--- | :--- |
| `nexus_humanitarian_funding_simulator.xlsx` | **5-Tab Enterprise Workbook:**<br>1. `Executive_Dashboard`: 1-page boardroom cockpit with 6 live KPI cards, Top-15 developing crisis spotlight, and 2 native charts.<br>2. `What_If_All_Countries`: Full **237-country** dynamic simulator reactive to Year (`2015`–`2025`), Budget Shock (`-20%` to `+30%`), and Survival Floor (`$/Person`) dropdowns.<br>3. `Scenario_Matrix_Stress_Test`: Multi-scenario sensitivity matrix (`-20%` to `+30%`) across all global geographic regions.<br>4. `Model_Country_Year_Data`: Balanced `2,607`-row conformed Country-Year panel (`iso3_code`, `year`).<br>5. `Data_Governance_Audit`: Documented DQ rules and locale-safe validation tables. |
| `power_query_etl.m` | Performance-audited **Power Query (M)** pipeline implementing explicit `"en-US"` culture parsing, country-isolated `Table.Group + Table.FillDown` (LOCF GDP imputation for `2023`–`2025`), and `Table.Buffer` hash-join optimization. |
| `dax_measures.dax` | **Power Pivot (VertiPaq) DAX Catalog** enforcing semi-additive stock logic for `Total Displaced Persons`, `YoY Displacement Growth (%)`, `Funding per Displaced Person (USD)`, and GDP-weighted `CO2 Intensity per GDP`. |
| `build_excel_simulator.py` | Reproducible Python (`openpyxl`) build script generating and validating the complete workbook from `00_raw_data/`. |
| `executive_policy_memo.md` | 1-page C-suite policy memorandum synthesizing empirical findings and fiscal recommendations. |

---

## 3. Three Key Quantitative Findings (2024 Benchmark Across All 237 Territories)

1. **Severe Per-Capita Asymmetry Across Mega-Crises:** While **10 developing nations** concentrate **`61.57 million` forcibly displaced people (`49.4%` of global stock)**, **Ukraine (`$2,770.56` / person)** receives **49x more funding per displaced person** than **Sudan (`$56.15` / person across `12.40 million` displaced, `+23.8% YoY`)**, **41x more than Myanmar (`$66.67` / person, `+34.1% YoY`)**, and **38x more than Colombia (`$71.67` / person across `10.07 million` displaced, `+26.7% YoY`)**.
2. **The `-20%` vs. `+30%` Linear Allocation Paradox (All `117` Developing Countries with Displacement):**
   - At baseline (`0%`), **`17` developing nations** fall below the `$100/person` survival floor, representing a **`$2.03 billion`** planetary survival deficit.
   - A **`-20%` budget cut** drags **4 more countries into critical deficit (`21` countries total)** and widens the survival gap to **`$2.64 billion`** (`+29.8%`).
   - Conversely, an untargeted **`+30%` linear expansion (`+$10.97 billion` extra cost)** still leaves **`15` of the `17` critical countries below `$100/person`** (`$1.22 billion` unresolved gap). **Targeted floor-based allocation (`$2.03 billion`) closes 100% of critical deficits at 5.4x lower fiscal cost.**
3. **Low-Carbon Latin American Hosts Under Strain:** **Brazil (`87.3%` renewable electricity, `0.154 kgCO2/$GDP`, `+19.2% YoY` displacement growth)** and **Colombia (`0.143 kgCO2/$GDP`)** sustain major regional displacement pressures with carbon intensities **3x–4x cleaner** than global conflict averages, yet receive `< $81` per displaced person.

---

## 4. Strategic Recommendations

- **Establish a `$2.03B` Minimum Survival Floor Pool:** Prioritize automatic top-up disbursements to countries below `$100` per displaced person before applying proportional increases elsewhere.
- **Ring-Fence Rapidly Escalating Crises (`YoY > +15%`):** Shield Sudan, Myanmar, Colombia, and Latin American host corridors from across-the-board fiscal rescissions.
- **Deploy Climate-Humanitarian Co-Financing:** Pair humanitarian grants with green municipal infrastructure financing in clean-grid host nations.
