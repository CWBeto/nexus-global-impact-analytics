// ==============================================================================
// NEXUS GLOBAL IMPACT ANALYTICS — DELIVERY 1: EXCEL POWER QUERY (M) PIPELINE
// Target Workbook : 01_excel_funding_model/nexus_humanitarian_funding_simulator.xlsx
// Architecture    : Star Schema for Excel Power Pivot (VertiPaq In-Memory Engine)
// Conformed Keys  : iso3_code (Dim_Country), year (Dim_Year)
// Locale Safety   : Explicit "en-US" culture parsing prevents decimal corruption
//                   across pt-BR, es-419, and en-US Windows environments.
//
// INSTRUCTIONS:
// In Excel Power Query Editor, create 5 Blank Queries named EXACTLY as below
// and paste each corresponding `let ... in` block into the Advanced Editor:
//   1. Fact_Displacement
//   2. Fact_ForeignAid
//   3. Fact_ClimateEnergy
//   4. Dim_Country
//   5. Dim_Year
// Load all 5 queries as: "Only Create Connection" + CHECK "Add this data to the Data Model".
// ==============================================================================


// ==============================================================================
// QUERY 1: Fact_Displacement
// Grain: One record per sovereign country per year (2015-2025)
// Cleaning: Strips non-geographic 'STA' (Stateless) pseudo-code & computes cross-border total
// ==============================================================================
let
    FilePath = "c:\Users\Alberto\Desktop\nexus-global-impact-analytics\00_raw_data\clean_unhcr_displacement_2015_2025.csv",
    Source = Csv.Document(File.Contents(FilePath), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    TrimmedKeys = Table.TransformColumns(
        PromotedHeaders,
        {
            {"iso3_code", each Text.Upper(Text.Trim(_)), type text},
            {"country_name", Text.Trim, type text}
        }
    ),
    FilteredSovereign = Table.SelectRows(
        TrimmedKeys,
        each [iso3_code] <> "" and [iso3_code] <> "STA"
    ),
    SelectedColumns = Table.SelectColumns(
        FilteredSovereign,
        {
            "iso3_code",
            "country_name",
            "year",
            "hosted_refugees_unhcr",
            "hosted_refugees_unrwa",
            "hosted_asylum_seekers",
            "hosted_other_in_need_oip",
            "internal_displaced_idmc",
            "stateless_non_displaced",
            "total_forcibly_displaced_in_country",
            "total_outbound_displaced_abroad"
        }
    ),
    TypedColumns = Table.TransformColumnTypes(
        SelectedColumns,
        {
            {"iso3_code", type text},
            {"country_name", type text},
            {"year", Int64.Type},
            {"hosted_refugees_unhcr", Int64.Type},
            {"hosted_refugees_unrwa", Int64.Type},
            {"hosted_asylum_seekers", Int64.Type},
            {"hosted_other_in_need_oip", Int64.Type},
            {"internal_displaced_idmc", Int64.Type},
            {"stateless_non_displaced", Int64.Type},
            {"total_forcibly_displaced_in_country", Int64.Type},
            {"total_outbound_displaced_abroad", Int64.Type}
        },
        "en-US"
    ),
    AddedCrossBorderTotal = Table.AddColumn(
        TypedColumns,
        "cross_border_hosted_total",
        each [hosted_refugees_unhcr] + [hosted_refugees_unrwa] + [hosted_asylum_seekers] + [hosted_other_in_need_oip],
        Int64.Type
    )
in
    AddedCrossBorderTotal


// ==============================================================================
// QUERY 2: Fact_ForeignAid
// Grain: One record per sovereign partner country per U.S. fiscal year (2015-2025)
// Cleaning:
//   - Filters out 32 regional bureau rollups ($192.86B in WLD, SSN, MNA, etc.)
//   - Excludes defunct historical codes ('SCG', 'SDF')
//   - Floors negative accounting de-obligations at 0 in `effective_disbursements_usd`
// ==============================================================================
let
    FilePath = "c:\Users\Alberto\Desktop\nexus-global-impact-analytics\00_raw_data\clean_us_aid_country_2015_2025.csv",
    Source = Csv.Document(File.Contents(FilePath), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    TrimmedKeys = Table.TransformColumns(
        PromotedHeaders,
        {
            {"iso3_code", each Text.Upper(Text.Trim(_)), type text},
            {"country_name", Text.Trim, type text},
            {"usaid_region_name", Text.Trim, type text},
            {"income_group_name", Text.Trim, type text},
            {"is_regional_aggregate", each Text.Lower(Text.Trim(_)), type text}
        }
    ),
    FilteredSovereignOnly = Table.SelectRows(
        TrimmedKeys,
        each [is_regional_aggregate] = "false"
            and [iso3_code] <> ""
            and [iso3_code] <> "SCG"
            and [iso3_code] <> "SDF"
    ),
    TypedColumns = Table.TransformColumnTypes(
        FilteredSovereignOnly,
        {
            {"iso3_code", type text},
            {"country_name", type text},
            {"year", Int64.Type},
            {"usaid_region_name", type text},
            {"income_group_name", type text},
            {"obligations_usd_current", type number},
            {"disbursements_usd_current", type number},
            {"appropriated_planned_usd_current", type number},
            {"president_budget_request_usd_current", type number},
            {"obligations_usd_constant", type number},
            {"disbursements_usd_constant", type number},
            {"execution_rate_pct", type number}
        },
        "en-US"
    ),
    AddedEffectiveDisbursements = Table.AddColumn(
        TypedColumns,
        "effective_disbursements_usd",
        each if [disbursements_usd_current] = null or [disbursements_usd_current] < 0 then 0 else [disbursements_usd_current],
        type number
    ),
    AddedEffectiveObligations = Table.AddColumn(
        AddedEffectiveDisbursements,
        "effective_obligations_usd",
        each if [obligations_usd_current] = null or [obligations_usd_current] < 0 then 0 else [obligations_usd_current],
        type number
    ),
    RemovedHelperFlag = Table.RemoveColumns(AddedEffectiveObligations, {"is_regional_aggregate"})
in
    RemovedHelperFlag


// ==============================================================================
// QUERY 3: Fact_ClimateEnergy
// Grain: One record per sovereign country per calendar year (2015-2025)
// Cleaning:
//   - Country-isolated LOCF (Last Observation Carried Forward) via Table.Group + Table.FillDown
//     to resolve the 2023-2025 Maddison PPP GDP publication lag without cross-country leakage
//   - Adds audit flag `is_gdp_carryforward`
// ==============================================================================
let
    FilePath = "c:\Users\Alberto\Desktop\nexus-global-impact-analytics\00_raw_data\clean_owid_energy_co2_2015_2025.csv",
    Source = Csv.Document(File.Contents(FilePath), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    SelectedColumns = Table.SelectColumns(
        PromotedHeaders,
        {
            "iso3_code",
            "country_name",
            "year",
            "population",
            "gdp",
            "co2_emissions_mt",
            "co2_per_capita_tons",
            "co2_per_gdp_kg_per_intl_dollar",
            "total_ghg_mt_co2eq",
            "share_global_co2_pct",
            "fossil_energy_share_pct",
            "renewables_energy_share_pct",
            "low_carbon_energy_share_pct",
            "renewables_electricity_share_pct",
            "fossil_electricity_share_pct",
            "electricity_carbon_intensity_gco2_kwh",
            "primary_energy_consumption_twh"
        }
    ),
    TrimmedKeys = Table.TransformColumns(
        SelectedColumns,
        {
            {"iso3_code", each Text.Upper(Text.Trim(_)), type text},
            {"country_name", Text.Trim, type text}
        }
    ),
    SchemaTypes = {
        {"iso3_code", type text},
        {"country_name", type text},
        {"year", Int64.Type},
        {"population", type number},
        {"gdp", type number},
        {"co2_emissions_mt", type number},
        {"co2_per_capita_tons", type number},
        {"co2_per_gdp_kg_per_intl_dollar", type number},
        {"total_ghg_mt_co2eq", type number},
        {"share_global_co2_pct", type number},
        {"fossil_energy_share_pct", type number},
        {"renewables_energy_share_pct", type number},
        {"low_carbon_energy_share_pct", type number},
        {"renewables_electricity_share_pct", type number},
        {"fossil_electricity_share_pct", type number},
        {"electricity_carbon_intensity_gco2_kwh", type number},
        {"primary_energy_consumption_twh", type number}
    },
    TypedColumns = Table.TransformColumnTypes(TrimmedKeys, SchemaTypes, "en-US"),
    FlaggedMissingGdp = Table.AddColumn(
        TypedColumns,
        "is_gdp_carryforward",
        each ([gdp] = null and [year] >= 2023),
        type logical
    ),
    GroupedImputation = Table.Group(
        FlaggedMissingGdp,
        {"iso3_code"},
        {
            {
                "CountrySeries",
                (t as table) as table =>
                    Table.FillDown(
                        Table.Sort(t, {{"year", Order.Ascending}}),
                        {"gdp", "co2_per_gdp_kg_per_intl_dollar"}
                    ),
                type table
            }
        }
    ),
    CombinedSeries = Table.Combine(GroupedImputation[CountrySeries]),
    EnforcedOutputTypes = Table.TransformColumnTypes(
        CombinedSeries,
        List.Combine({SchemaTypes, {{"is_gdp_carryforward", type logical}}}),
        "en-US"
    )
in
    EnforcedOutputTypes


// ==============================================================================
// QUERY 4: Dim_Country (PERFORMANCE-AUDITED & BUFFERED)
// Grain: One unique record per sovereign territory (`iso3_code` Primary Key, 237 rows)
// Optimization Audit Applied:
//   - Wraps `AidMetadata` in `Table.Buffer(...)` prior to `Table.NestedJoin` so the
//     Mashup engine evaluates `Fact_ForeignAid` once in RAM instead of re-streaming
//     the underlying CSV during hash-join probing.
//   - Enforces deterministic sort order (`Table.Sort`) only as the final step.
// ==============================================================================
let
    OwidCountries = Table.SelectColumns(Fact_ClimateEnergy, {"iso3_code", "country_name"}),
    UnhcrCountries = Table.SelectColumns(Fact_Displacement, {"iso3_code", "country_name"}),
    UsAidCountries = Table.SelectColumns(Fact_ForeignAid, {"iso3_code", "country_name"}),
    CombinedCatalog = Table.Combine({OwidCountries, UnhcrCountries, UsAidCountries}),
    UniqueCountries = Table.Distinct(
        Table.SelectRows(CombinedCatalog, each [iso3_code] <> null and [iso3_code] <> ""),
        {"iso3_code"}
    ),
    AidMetadata = Table.Buffer(
        Table.Distinct(
            Table.SelectColumns(Fact_ForeignAid, {"iso3_code", "usaid_region_name", "income_group_name"}),
            {"iso3_code"}
        )
    ),
    JoinedMetadata = Table.NestedJoin(
        UniqueCountries,
        {"iso3_code"},
        AidMetadata,
        {"iso3_code"},
        "AidMeta",
        JoinKind.LeftOuter
    ),
    ExpandedMetadata = Table.ExpandTableColumn(
        JoinedMetadata,
        "AidMeta",
        {"usaid_region_name", "income_group_name"},
        {"region_name", "income_group_name"}
    ),
    FilledNullAttributes = Table.ReplaceValue(
        Table.ReplaceValue(ExpandedMetadata, null, "Unclassified", Replacer.ReplaceValue, {"region_name"}),
        null,
        "High Income / Non-Aid",
        Replacer.ReplaceValue,
        {"income_group_name"}
    ),
    AddedRecipientFlag = Table.AddColumn(
        FilledNullAttributes,
        "is_developing_recipient",
        each not Text.StartsWith([income_group_name], "High Income"),
        type logical
    ),
    TypedDimension = Table.TransformColumnTypes(
        AddedRecipientFlag,
        {
            {"iso3_code", type text},
            {"country_name", type text},
            {"region_name", type text},
            {"income_group_name", type text},
            {"is_developing_recipient", type logical}
        }
    ),
    SortedCountries = Table.Sort(TypedDimension, {{"country_name", Order.Ascending}})
in
    SortedCountries


// ==============================================================================
// QUERY 5: Dim_Year
// Grain: Continuous annual calendar dimension (2015-2025, `year` Primary Key)
// Purpose: Prevents YoY DAX breakage when countries have missing aid/displacement years.
// ==============================================================================
let
    YearList = List.Numbers(2015, 11),
    ConvertedToTable = Table.FromList(YearList, Splitter.SplitByNothing(), {"year"}, null, ExtraValues.Error),
    TypedYear = Table.TransformColumnTypes(ConvertedToTable, {{"year", Int64.Type}}),
    AddedMacroEra = Table.AddColumn(
        TypedYear,
        "macro_period",
        each if [year] < 2020 then "2015-2019 (Pre-Pandemic)" else "2020-2025 (Polycrisis Era)",
        type text
    )
in
    AddedMacroEra
