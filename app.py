import pandas as pd
import plotly.express as px
import streamlit as st


# ============================================================
# PAGE CONFIG
# ============================================================

st.set_page_config(
    page_title="Global CO2 Emissions Explorer",
    layout="wide",
)


# ============================================================
# FILE + SHEET CONFIG
# ============================================================

EXCEL_FILE = "EDGARv7.0_FT2021_fossil_CO2_booklet_2022.xlsx"

SHEET_TOTALS = "fossil_CO2_totals_by_country"
SHEET_SECTORS = "fossil_CO2_by_sector_and_countr"
SHEET_GDP = "fossil_CO2_per_GDP_by_country"
SHEET_CAPITA = "fossil_CO2_per_capita_by_countr"
SHEET_LULUCF = "LULUCF by macro regions"


# ============================================================
# HELPER FUNCTIONS
# ============================================================

def clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Strip extra whitespace from column names."""
    df = df.copy()
    df.columns = [str(col).strip() for col in df.columns]
    return df


def find_year_columns(df: pd.DataFrame) -> list[str]:
    """Return columns that look like year columns."""
    return [str(col).strip() for col in df.columns if str(col).strip().isdigit()]


def find_country_column(df: pd.DataFrame) -> str:
    """Find the display country column in a sheet."""
    for col in df.columns:
        col_lower = str(col).strip().lower()
        if "country" in col_lower and "code" not in col_lower:
            return col
    return "Country"


def find_country_code_column(df: pd.DataFrame) -> str:
    """Find the country code column in a sheet."""
    for col in df.columns:
        if "country code" in str(col).strip().lower():
            return col
    return "EDGAR Country Code"


def find_sector_column(df: pd.DataFrame) -> str:
    """Find the sector column in the sector sheet."""
    for col in df.columns:
        if "sector" in str(col).strip().lower():
            return col
    return "Sector"


def add_region_group_from_code(country_code: str) -> str:
    """Map EDGAR country codes into broad world regions."""
    code = str(country_code).strip().upper()

    europe = {
        "ALB", "AUT", "BEL", "BIH", "BLR", "BGR", "CHE", "CYP", "CZE",
        "DEU", "DNK", "ESP", "EST", "FIN", "FRA", "GBR", "GRC", "HRV",
        "HUN", "IRL", "ISL", "ITA", "LTU", "LUX", "LVA", "MDA", "MKD",
        "MLT", "NLD", "NOR", "POL", "PRT", "ROU", "RUS", "SCG", "SVK",
        "SVN", "SWE", "TUR", "UKR", "FRO", "GIB", "SPM", "EU27",
        "AND", "MCO", "SMR", "VAT", "LIE",
    }

    asia = {
        "AFG", "ARE", "ARM", "AZE", "BGD", "BHR", "BRN", "BTN", "CHN",
        "GEO", "HKG", "IDN", "IND", "IRN", "IRQ", "ISR", "JOR", "JPN",
        "KAZ", "KGZ", "KHM", "KOR", "PRK", "KWT", "LAO", "LBN", "LKA",
        "MAC", "MDV", "MMR", "MNG", "MYS", "NPL", "OMN", "PAK", "PHL",
        "QAT", "SAU", "SGP", "SYR", "THA", "TJK", "TKM", "TLS", "TWN",
        "UZB", "VNM", "YEM", "PSE",
    }

    north_america = {
        "ABW", "AIA", "ATG", "BHS", "BLZ", "BMU", "BRB", "CAN", "CUW",
        "CRI", "CUB", "CYM", "DMA", "DOM", "GLP", "GTM", "HTI", "JAM",
        "KNA", "LCA", "MTQ", "MEX", "NIC", "PAN", "PRI", "SLV", "TCA",
        "TTO", "USA", "VCT", "VGB", "HND", "GRL",
    }

    south_america = {
        "ARG", "BOL", "BRA", "CHL", "COL", "ECU", "GUF", "GUY", "PER",
        "PRY", "SUR", "URY", "VEN", "FLK",
    }

    africa = {
        "AGO", "BEN", "BFA", "BWA", "BDI", "CAF", "CIV", "CMR", "COD",
        "COG", "COM", "CPV", "DJI", "DZA", "EGY", "ERI", "ESH", "ETH",
        "GAB", "GHA", "GIN", "GMB", "GNB", "GNQ", "KEN", "LBR", "LBY",
        "MAR", "MDG", "MLI", "MOZ", "MRT", "MUS", "MWI", "NAM", "NER",
        "NGA", "REU", "RWA", "SDN", "SSD", "SEN", "SHN", "SLE", "SOM",
        "STP", "SWZ", "TCD", "TGO", "TUN", "TZA", "UGA", "ZAF", "ZMB",
        "ZWE", "LSO", "SYC",
    }

    oceania = {
        "AUS", "COK", "FJI", "KIR", "NCL", "NZL", "PLW", "PNG", "PYF",
        "SLB", "TON", "VUT", "WSM",
    }

    special_other = {"AIR", "SEA", "GLOBAL", "NAN", ""}

    if code in europe:
        return "Europe"
    if code in asia:
        return "Asia"
    if code in north_america:
        return "North America"
    if code in south_america:
        return "South America"
    if code in africa:
        return "Africa"
    if code in oceania:
        return "Oceania"
    if code in special_other:
        return "Other"
    return "Other"


def safe_merge_country_name(left: pd.DataFrame, right: pd.DataFrame) -> pd.DataFrame:
    """Merge frames without losing the display country name."""
    merged = left.merge(
        right,
        on=["Country Code", "Year"],
        how="outer",
        suffixes=("", "_right"),
    )

    if "Country_right" in merged.columns:
        merged["Country"] = merged["Country"].fillna(merged["Country_right"])
        merged = merged.drop(columns=["Country_right"])

    return merged


# ============================================================
# LOAD + RESHAPE DATA
# ============================================================

@st.cache_data
def load_data() -> tuple[
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
]:
    """Load and reshape all required Excel sheets."""
    totals_raw = clean_columns(pd.read_excel(EXCEL_FILE, sheet_name=SHEET_TOTALS))
    sectors_raw = clean_columns(pd.read_excel(EXCEL_FILE, sheet_name=SHEET_SECTORS))
    gdp_raw = clean_columns(pd.read_excel(EXCEL_FILE, sheet_name=SHEET_GDP))
    capita_raw = clean_columns(pd.read_excel(EXCEL_FILE, sheet_name=SHEET_CAPITA))
    lulucf_raw = clean_columns(pd.read_excel(EXCEL_FILE, sheet_name=SHEET_LULUCF))

    # Totals
    totals_country_col = find_country_column(totals_raw)
    totals_code_col = find_country_code_column(totals_raw)
    totals_year_cols = find_year_columns(totals_raw)

    totals_df = totals_raw[[totals_code_col, totals_country_col] + totals_year_cols].copy()
    totals_df = totals_df.melt(
        id_vars=[totals_code_col, totals_country_col],
        value_vars=totals_year_cols,
        var_name="Year",
        value_name="Total CO2",
    )
    totals_df = totals_df.rename(
        columns={
            totals_code_col: "Country Code",
            totals_country_col: "Country",
        }
    )
    totals_df["Year"] = pd.to_numeric(totals_df["Year"], errors="coerce")
    totals_df["Total CO2"] = pd.to_numeric(totals_df["Total CO2"], errors="coerce")

    # Per capita
    capita_country_col = find_country_column(capita_raw)
    capita_code_col = find_country_code_column(capita_raw)
    capita_year_cols = find_year_columns(capita_raw)

    capita_df = capita_raw[[capita_code_col, capita_country_col] + capita_year_cols].copy()
    capita_df = capita_df.melt(
        id_vars=[capita_code_col, capita_country_col],
        value_vars=capita_year_cols,
        var_name="Year",
        value_name="CO2 per Capita",
    )
    capita_df = capita_df.rename(
        columns={
            capita_code_col: "Country Code",
            capita_country_col: "Country",
        }
    )
    capita_df["Year"] = pd.to_numeric(capita_df["Year"], errors="coerce")
    capita_df["CO2 per Capita"] = pd.to_numeric(
        capita_df["CO2 per Capita"],
        errors="coerce",
    )

    # Per GDP
    gdp_country_col = find_country_column(gdp_raw)
    gdp_code_col = find_country_code_column(gdp_raw)
    gdp_year_cols = find_year_columns(gdp_raw)

    gdp_df = gdp_raw[[gdp_code_col, gdp_country_col] + gdp_year_cols].copy()
    gdp_df = gdp_df.melt(
        id_vars=[gdp_code_col, gdp_country_col],
        value_vars=gdp_year_cols,
        var_name="Year",
        value_name="CO2 per GDP",
    )
    gdp_df = gdp_df.rename(
        columns={
            gdp_code_col: "Country Code",
            gdp_country_col: "Country",
        }
    )
    gdp_df["Year"] = pd.to_numeric(gdp_df["Year"], errors="coerce")
    gdp_df["CO2 per GDP"] = pd.to_numeric(gdp_df["CO2 per GDP"], errors="coerce")

    # By sector
    sector_country_col = find_country_column(sectors_raw)
    sector_code_col = find_country_code_column(sectors_raw)
    sector_col = find_sector_column(sectors_raw)
    sector_year_cols = find_year_columns(sectors_raw)

    sectors_df = sectors_raw[
        [sector_code_col, sector_country_col, sector_col] + sector_year_cols
    ].copy()
    sectors_df = sectors_df.melt(
        id_vars=[sector_code_col, sector_country_col, sector_col],
        value_vars=sector_year_cols,
        var_name="Year",
        value_name="Sector CO2",
    )
    sectors_df = sectors_df.rename(
        columns={
            sector_code_col: "Country Code",
            sector_country_col: "Country",
            sector_col: "Sector",
        }
    )
    sectors_df["Year"] = pd.to_numeric(sectors_df["Year"], errors="coerce")
    sectors_df["Sector CO2"] = pd.to_numeric(sectors_df["Sector CO2"], errors="coerce")

    # LULUCF
    lulucf_year_cols = find_year_columns(lulucf_raw)
    lulucf_df = lulucf_raw[["Sector", "region", "substance"] + lulucf_year_cols].copy()
    lulucf_df = lulucf_df.dropna(subset=["Sector", "region"])
    lulucf_df = lulucf_df.melt(
        id_vars=["Sector", "region", "substance"],
        value_vars=lulucf_year_cols,
        var_name="Year",
        value_name="LULUCF CO2",
    )
    lulucf_df = lulucf_df.rename(columns={"region": "Macro Region"})
    lulucf_df["Year"] = pd.to_numeric(lulucf_df["Year"], errors="coerce")
    lulucf_df["LULUCF CO2"] = pd.to_numeric(lulucf_df["LULUCF CO2"], errors="coerce")

    # Merge
    combined_df = safe_merge_country_name(totals_df, capita_df)
    combined_df = safe_merge_country_name(combined_df, gdp_df)

    combined_df["Region Group"] = combined_df["Country Code"].apply(add_region_group_from_code)
    totals_df["Region Group"] = totals_df["Country Code"].apply(add_region_group_from_code)
    capita_df["Region Group"] = capita_df["Country Code"].apply(add_region_group_from_code)
    gdp_df["Region Group"] = gdp_df["Country Code"].apply(add_region_group_from_code)
    sectors_df["Region Group"] = sectors_df["Country Code"].apply(add_region_group_from_code)

    return combined_df, totals_df, capita_df, sectors_df, lulucf_df


# ============================================================
# FILTER FUNCTIONS
# ============================================================

def filter_main_df(
    combined_df: pd.DataFrame,
    year: int,
    region_group: str,
    selected_country_code: str,
) -> pd.DataFrame:
    """Filter the main combined dataset."""
    df = combined_df[combined_df["Year"] == year].copy()

    if region_group != "All":
        df = df[df["Region Group"] == region_group]

    if selected_country_code != "All":
        df = df[df["Country Code"] == selected_country_code]

    return df


# ============================================================
# CHART FUNCTIONS
# ============================================================

def bar_total_emitters(df: pd.DataFrame, top_n: int, year: int):
    """Top countries by total emissions."""
    chart_df = df.dropna(subset=["Total CO2"]).nlargest(top_n, "Total CO2")

    fig = px.bar(
        chart_df.sort_values("Total CO2", ascending=True),
        x="Total CO2",
        y="Country",
        orientation="h",
        title=f"Top Countries by Total CO₂ Emissions ({year})",
        labels={"Total CO2": "Mt CO₂/yr", "Country": "Country"},
        hover_data={
            "Country": True,
            "Region Group": True,
            "Year": True,
            "Total CO2": ":,.2f",
        },
    )
    fig.update_layout(height=500)
    return fig


def bar_per_capita(df: pd.DataFrame, top_n: int, year: int):
    """Top countries by per-capita emissions."""
    chart_df = df.dropna(subset=["CO2 per Capita"]).nlargest(top_n, "CO2 per Capita")

    fig = px.bar(
        chart_df.sort_values("CO2 per Capita", ascending=True),
        x="CO2 per Capita",
        y="Country",
        orientation="h",
        title=f"Countries with Highest CO₂ per Capita ({year})",
        labels={"CO2 per Capita": "t CO₂/cap/yr", "Country": "Country"},
        hover_data={
            "Country": True,
            "Region Group": True,
            "Year": True,
            "CO2 per Capita": ":,.2f",
        },
    )
    fig.update_layout(height=500)
    return fig


def scatter_intensity(df: pd.DataFrame, selected_country_code: str, year: int):
    """Scatter plot for carbon intensity vs per-capita emissions."""
    chart_df = df.dropna(
        subset=["CO2 per GDP", "CO2 per Capita", "Total CO2"]
    ).copy()

    chart_df["Highlight"] = "Other Countries"
    if selected_country_code != "All":
        chart_df.loc[
            chart_df["Country Code"] == selected_country_code,
            "Highlight",
        ] = "Selected Country"

    fig = px.scatter(
        chart_df,
        x="CO2 per GDP",
        y="CO2 per Capita",
        size="Total CO2",
        color="Highlight",
        hover_name="Country",
        title=f"Carbon Intensity vs CO₂ per Capita ({year})",
        labels={
            "CO2 per GDP": "t CO₂ / kUSD / yr",
            "CO2 per Capita": "t CO₂ / cap / yr",
        },
        hover_data={
            "Region Group": True,
            "Total CO2": ":,.2f",
            "CO2 per GDP": ":,.2f",
            "CO2 per Capita": ":,.2f",
            "Country Code": False,
        },
    )
    fig.update_layout(height=500, legend_title_text="")
    return fig


def sector_breakdown(
    sectors_df: pd.DataFrame,
    selected_country_code: str,
    selected_year: int,
    region_group: str,
):
    """Sector breakdown for selected country or top country in region."""
    chart_df = sectors_df[sectors_df["Year"] == selected_year].copy()

    if region_group != "All":
        chart_df = chart_df[chart_df["Region Group"] == region_group]

    used_fallback = False

    if selected_country_code != "All":
        chart_df = chart_df[chart_df["Country Code"] == selected_country_code]
        title_country = (
            chart_df["Country"].iloc[0] if not chart_df.empty else "Selected Country"
        )
        title = f"Sector Contributions: {title_country} ({selected_year})"
    else:
        top_country_rows = (
            chart_df.groupby(["Country Code", "Country"], as_index=False)["Sector CO2"]
            .sum()
            .sort_values("Sector CO2", ascending=False)
        )

        if top_country_rows.empty:
            return px.bar(title="Sector Contributions"), used_fallback, None

        top_code = top_country_rows.iloc[0]["Country Code"]
        top_country = top_country_rows.iloc[0]["Country"]
        chart_df = chart_df[chart_df["Country Code"] == top_code]
        title = (
            f"Sector Contributions: {top_country} "
            f"(Top Emitter in Selection, {selected_year})"
        )
        used_fallback = True

    chart_df = chart_df.dropna(subset=["Sector CO2"])

    fig = px.bar(
        chart_df.sort_values("Sector CO2", ascending=False),
        x="Sector CO2",
        y="Sector",
        orientation="h",
        title=title,
        labels={"Sector CO2": "Mt CO₂/yr", "Sector": "Sector"},
        hover_data={
            "Country": True,
            "Year": True,
            "Sector CO2": ":,.2f",
            "Region Group": True,
            "Country Code": False,
        },
    )
    fig.update_layout(height=500)

    fallback_country = chart_df["Country"].iloc[0] if not chart_df.empty else None
    return fig, used_fallback, fallback_country


def lulucf_trend(lulucf_df: pd.DataFrame):
    """LULUCF line chart using Net CO2 by macro region."""
    chart_df = lulucf_df.copy()
    chart_df = chart_df[
        (chart_df["Sector"] == "Net")
        & (chart_df["substance"] == "CO2")
    ].dropna(subset=["LULUCF CO2", "Macro Region"])

    fig = px.line(
        chart_df,
        x="Year",
        y="LULUCF CO2",
        color="Macro Region",
        title="LULUCF Net CO₂ Trends by Macro Region",
        labels={
            "LULUCF CO2": "Mt CO₂/yr",
            "Macro Region": "Macro Region",
        },
        hover_data={
            "Sector": True,
            "Macro Region": True,
            "Year": True,
            "LULUCF CO2": ":,.2f",
            "substance": False,
        },
    )
    fig.update_layout(height=500)
    return fig


# ============================================================
# LOAD DATA
# ============================================================

combined_df, totals_df, capita_df, sectors_df, lulucf_df = load_data()


# ============================================================
# HEADER
# ============================================================

st.title("Global CO₂ Emissions Explorer")
st.markdown(
    """
    This dashboard compares countries across **total CO₂ emissions**, **emissions per capita**,
    **carbon intensity relative to GDP**, and **sector composition**. Use the filters to compare
    countries, narrow the view by region, and look for **clusters, outliers, and structural differences**
    in emissions.
    """
)

st.caption(
    "Regions are grouped into broad categories for exploratory comparison. "
    "Country names shown in the interface come directly from the workbook."
)


# ============================================================
# SIDEBAR FILTERS
# ============================================================

available_years = sorted(combined_df["Year"].dropna().astype(int).unique().tolist())

preferred_region_order = [
    "Europe",
    "Asia",
    "North America",
    "South America",
    "Africa",
    "Oceania",
    "Other",
]

present_regions = [
    region
    for region in preferred_region_order
    if region in combined_df["Region Group"].dropna().unique().tolist()
]

available_regions = ["All"] + present_regions

st.sidebar.header("Filters")

selected_year = st.sidebar.selectbox(
    "Select year",
    available_years,
    index=len(available_years) - 1,
)

selected_region = st.sidebar.selectbox(
    "Select region",
    available_regions,
    index=0,
)

if selected_region == "All":
    country_lookup = (
        combined_df[["Country Code", "Country"]]
        .dropna()
        .drop_duplicates()
        .sort_values("Country")
    )
else:
    country_lookup = (
        combined_df.loc[
            combined_df["Region Group"] == selected_region,
            ["Country Code", "Country"],
        ]
        .dropna()
        .drop_duplicates()
        .sort_values("Country")
    )

country_options = {"All": "All"}
country_options.update(
    {row["Country"]: row["Country Code"] for _, row in country_lookup.iterrows()}
)

selected_country_label = st.sidebar.selectbox(
    "Select country",
    list(country_options.keys()),
    index=0,
)

selected_country_code = country_options[selected_country_label]

top_n = st.sidebar.slider(
    "Number of countries to show",
    min_value=5,
    max_value=25,
    value=10,
    step=1,
)

include_lulucf = st.sidebar.checkbox(
    "Show LULUCF trend chart",
    value=False,
)


# ============================================================
# FILTER DATA
# ============================================================

year_rows = filter_main_df(
    combined_df=combined_df,
    year=selected_year,
    region_group=selected_region,
    selected_country_code=selected_country_code,
)


# ============================================================
# KPI CARDS
# ============================================================

kpi_1, kpi_2, kpi_3 = st.columns(3)

with kpi_1:
    total_sum = year_rows["Total CO2"].sum(skipna=True)
    st.metric("Total CO₂ in selection", f"{total_sum:,.0f} Mt")

with kpi_2:
    mean_capita = year_rows["CO2 per Capita"].mean(skipna=True)
    st.metric(
        "Average CO₂ per capita",
        f"{mean_capita:.2f}" if pd.notna(mean_capita) else "N/A",
    )

with kpi_3:
    mean_gdp = year_rows["CO2 per GDP"].mean(skipna=True)
    st.metric(
        "Average CO₂ per GDP",
        f"{mean_gdp:.2f}" if pd.notna(mean_gdp) else "N/A",
    )


# ============================================================
# MAIN CHARTS
# ============================================================

left_col, right_col = st.columns(2)

with left_col:
    st.plotly_chart(
        bar_total_emitters(year_rows, top_n, selected_year),
        use_container_width=True,
        config={"responsive": True},
    )

with right_col:
    st.plotly_chart(
        bar_per_capita(year_rows, top_n, selected_year),
        use_container_width=True,
        config={"responsive": True},
    )

bottom_left, bottom_right = st.columns(2)

with bottom_left:
    st.plotly_chart(
        scatter_intensity(year_rows, selected_country_code, selected_year),
        use_container_width=True,
        config={"responsive": True},
    )
    st.caption(
        "Bubble size represents total CO₂ emissions. Distant points may indicate "
        "unusual combinations of carbon intensity and per-capita emissions."
    )

with bottom_right:
    sector_fig, used_fallback, fallback_country = sector_breakdown(
        sectors_df=sectors_df,
        selected_country_code=selected_country_code,
        selected_year=selected_year,
        region_group=selected_region,
    )

    st.plotly_chart(
        sector_fig,
        use_container_width=True,
        config={"responsive": True},
    )

    if used_fallback and fallback_country:
        st.caption(
            f"No country was selected, so the sector chart shows {fallback_country}, "
            "the top emitter in the current filtered view."
        )


# ============================================================
# OPTIONAL LULUCF
# ============================================================

if include_lulucf:
    st.plotly_chart(
        lulucf_trend(lulucf_df),
        use_container_width=True,
        config={"responsive": True},
    )
    st.caption(
        "This chart shows net LULUCF CO₂ values by macro region over time."
    )


# ============================================================
# FOOTER HELP TEXT
# ============================================================

st.markdown(
    """
    **How to read this dashboard**
    - The first chart ranks countries by total CO₂ emissions.
    - The second compares countries by emissions per capita.
    - The scatter plot compares carbon intensity with per-capita emissions and helps reveal clusters and outliers.
    - The sector chart shows which sectors drive emissions for the selected country.
    - The optional LULUCF chart shows net land-use related CO₂ trends across macro regions.
    """
)