"""
UK SME Lending and Business Demography Dashboard - ETL Pipeline
===============================================================

This pipeline converts the supplied ONS Business Demography workbook and
UK Finance postcode-sector lending workbook into chart-ready CSV files.

Important source limitations
----------------------------
1. ONS business-demography data are annual (2019-2024), not quarterly.
2. The UK Finance workbook contains lending VALUE outstanding, not a loan count.
3. The UK Finance field named ``Sector`` is a POSTCODE sector, not an industry
   sector such as Manufacturing or Agriculture.
4. UK Finance postcode-sector lending covers Great Britain, so its total is
   labelled ``Total Great Britain`` rather than ``Total UK``.

Run:
    pip install -r requirements.txt
    python pipeline.py
"""

from __future__ import annotations

from pathlib import Path
import re
from typing import Iterable

import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"

LOANS_SHEET = "All postcode data"


def latest_matching_file(pattern: str) -> Path:
    """Return the newest matching workbook in the data folder."""
    matches = sorted(DATA_DIR.glob(pattern), key=lambda path: path.stat().st_mtime)
    if not matches:
        raise FileNotFoundError(f"No workbook matching {pattern!r} was found in {DATA_DIR}.")
    return matches[-1]


LOANS_FILE = latest_matching_file("PostcodeLending*.xlsx")
ONS_FILE = latest_matching_file("businessdemographyexceltables*.xlsx")


REGION_ORDER = [
    "North East",
    "North West",
    "Yorkshire and The Humber",
    "East Midlands",
    "West Midlands",
    "East",
    "London",
    "South East",
    "South West",
    "Wales",
    "Scotland",
    "Northern Ireland",
]

REGION_ALIASES = {
    "north east": "North East",
    "north west": "North West",
    "yorkshire & the humber": "Yorkshire and The Humber",
    "yorkshire and the humber": "Yorkshire and The Humber",
    "east midlands": "East Midlands",
    "west midlands": "West Midlands",
    "east of england": "East",
    "east": "East",
    "london": "London",
    "south east": "South East",
    "south west": "South West",
    "wales": "Wales",
    "scotland": "Scotland",
    "northern ireland": "Northern Ireland",
    "united kingdom": "Total UK",
    "great britain": "Total Great Britain",
}


REGIONAL_DEMOGRAPHY_TABLES = {
    "Business Volumes": ["Table 3.1a", "Table 3.1b", "Table 3.1c", "Table 3.1d"],
    "Deaths": ["Table 2.1a", "Table 2.1b", "Table 2.1c", "Table 2.1d"],
    "Births": ["Table 1.1a", "Table 1.1b", "Table 1.1c", "Table 1.1d"],
}

SECTOR_DEMOGRAPHY_TABLES = {
    "Business Volumes": "Table 3.2",
    "Deaths": "Table 2.2",
    "Births": "Table 1.2",
}


SIC_SECTIONS = [
    ("Agriculture, forestry & fishing", 1, 3),
    ("Mining & quarrying", 5, 9),
    ("Manufacturing", 10, 33),
    ("Electricity, gas, steam & air conditioning", 35, 35),
    ("Water supply, sewerage, waste & remediation", 36, 39),
    ("Construction", 41, 43),
    ("Wholesale & retail; repair of motor vehicles", 45, 47),
    ("Transport & storage", 49, 53),
    ("Accommodation & food services", 55, 56),
    ("Information & communication", 58, 63),
    ("Finance & insurance", 64, 66),
    ("Property", 68, 68),
    ("Professional, scientific & technical", 69, 75),
    ("Business administration & support", 77, 82),
    ("Public administration & defence", 84, 84),
    ("Education", 85, 85),
    ("Health", 86, 88),
    ("Arts, entertainment & recreation", 90, 93),
    ("Other services", 94, 96),
    ("Households as employers", 97, 98),
    ("Extraterritorial organisations", 99, 99),
]

PERIOD_RE = re.compile(r"^(?:Q[1-4]\s+\d{4}|H[12]\s+\d{4})$")
DIVISION_RE = re.compile(r"^\s*(\d{2})\s*:")


def lending_period_sort_key(period: str) -> tuple[int, int]:
    """Sort quarterly and half-year labels chronologically."""
    match = re.match(r"^([QH])(\d)\s+(\d{4})$", clean_text(period))
    if not match:
        raise ValueError(f"Unrecognised lending period: {period!r}")
    frequency, number, year = match.groups()
    number = int(number)
    year = int(year)
    period_end = number if frequency == "Q" else number * 2
    return year, period_end


def clean_text(value) -> str:
    if pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value).strip())


def normalise_geography(value):
    """Return a consistent geography label for report visuals."""
    return REGION_ALIASES.get(clean_text(value).lower())


def to_numeric(series: pd.Series) -> pd.Series:
    """Convert numeric columns while treating suppressed/missing markers as blanks."""
    return pd.to_numeric(
        series.replace({"NIL": None, "Nil": None, "nil": None, ":": None, "..": None, "-": None}),
        errors="coerce",
    )


def sic_section_for_division(division: int) -> str | None:
    for section, start, end in SIC_SECTIONS:
        if start <= division <= end:
            return section
    return None


def year_to_date(year: int) -> str:
    """Use a sortable date field for annual Power BI line charts."""
    return f"{year}-12-31"


def add_total_axis_fields(df: pd.DataFrame, total_label: str) -> pd.DataFrame:
    result = df.copy()
    result["Axis"] = result["Series"].apply(lambda x: "Secondary" if x == total_label else "Primary")
    result["Is Total"] = result["Series"].eq(total_label)
    return result


def extract_ons_regional_metric(metric: str, sheet_names: Iterable[str]) -> pd.DataFrame:
    """Extract a 2019-2024 annual regional trend and include the official Total UK."""
    frames = []
    allowed = set(REGION_ORDER + ["Total UK"])

    for sheet_name in sheet_names:
        raw = pd.read_excel(ONS_FILE, sheet_name=sheet_name, header=None)
        year_row = raw.iloc[3]
        year_columns = {
            column_index: int(value)
            for column_index, value in year_row.items()
            if pd.notna(value) and str(value).strip().replace(".0", "").isdigit()
        }

        rows = raw.iloc[4:].copy()
        rows["Series"] = rows.iloc[:, 1].map(normalise_geography)
        rows = rows[rows["Series"].isin(allowed)].copy()
        rows = rows.drop_duplicates(subset=["Series"], keep="first")

        for column_index, year in year_columns.items():
            frame = rows[["Series"]].copy()
            frame["Reporting Period"] = str(year)
            frame["Reporting Date"] = year_to_date(year)
            frame["Period Sort"] = year
            frame["Value"] = to_numeric(rows.iloc[:, column_index])
            frames.append(frame)

    trend = pd.concat(frames, ignore_index=True)
    trend = trend.dropna(subset=["Value"]).drop_duplicates(subset=["Series", "Reporting Period"])
    trend["Metric"] = metric
    trend["Frequency"] = "Annual"
    trend["Coverage"] = "United Kingdom"
    trend = add_total_axis_fields(trend, "Total UK")
    return trend.sort_values(["Period Sort", "Is Total", "Series"]).reset_index(drop=True)


def extract_ons_sector_metric(metric: str, sheet_name: str, uk_total: pd.DataFrame) -> pd.DataFrame:
    """Aggregate ONS two-digit SIC division rows into broad industry sectors."""
    raw = pd.read_excel(ONS_FILE, sheet_name=sheet_name, header=None)
    years = {
        column_index: int(value)
        for column_index, value in raw.iloc[3].items()
        if pd.notna(value) and str(value).strip().replace(".0", "").isdigit()
    }

    rows = raw.iloc[4:].copy()
    rows["Division"] = rows.iloc[:, 0].map(
        lambda value: int(match.group(1)) if (match := DIVISION_RE.match(clean_text(value))) else None
    )
    rows = rows[rows["Division"].notna()].copy()
    rows["Series"] = rows["Division"].astype(int).map(sic_section_for_division)
    rows = rows[rows["Series"].notna()].copy()

    frames = []
    for column_index, year in years.items():
        frame = rows[["Series"]].copy()
        frame["Value"] = to_numeric(rows.iloc[:, column_index]).fillna(0)
        frame = frame.groupby("Series", as_index=False)["Value"].sum()
        frame["Reporting Period"] = str(year)
        frame["Reporting Date"] = year_to_date(year)
        frame["Period Sort"] = year
        frames.append(frame)

    trend = pd.concat(frames, ignore_index=True)

    total = uk_total[["Reporting Period", "Reporting Date", "Period Sort", "Value"]].copy()
    total["Series"] = "Total UK"
    trend = pd.concat([trend, total], ignore_index=True)

    trend["Metric"] = metric
    trend["Frequency"] = "Annual"
    trend["Coverage"] = "United Kingdom"
    trend = add_total_axis_fields(trend, "Total UK")
    return trend.sort_values(["Period Sort", "Is Total", "Series"]).reset_index(drop=True)


def load_postcode_lending() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Build the UK Finance lending-value trend by region and latest summary."""
    print("Loading UK Finance postcode-sector lending values...")
    df = pd.read_excel(LOANS_FILE, sheet_name=LOANS_SHEET, header=7)

    required = {"Region", "Area", "Area name", "Sector"}
    missing = required.difference(df.columns)
    if missing:
        raise ValueError(f"Missing expected lending columns: {sorted(missing)}")

    df = df.copy()
    df["Region"] = df["Region"].map(normalise_geography)

    df = df[df["Region"].isin([region for region in REGION_ORDER if region != "Northern Ireland"])].copy()

    period_columns = sorted(
        [column for column in df.columns if PERIOD_RE.match(clean_text(column))],
        key=lending_period_sort_key,
    )
    if not period_columns:
        raise ValueError("No quarterly or half-yearly lending columns were found in the lending workbook.")
    latest_lending_period = period_columns[-1]
    print(f"Detected latest UK Finance lending period: {latest_lending_period}")

    for column in period_columns:
        df[column] = to_numeric(df[column]).fillna(0)

    region_wide = df.groupby("Region", as_index=False)[period_columns].sum()
    region_trend = region_wide.melt(id_vars="Region", var_name="Reporting Period", value_name="Value")
    region_trend = region_trend.rename(columns={"Region": "Series"})

    total = region_trend.groupby("Reporting Period", as_index=False)["Value"].sum()
    total["Series"] = "Total Great Britain"
    region_trend = pd.concat([region_trend, total], ignore_index=True)

    period_order = {period: index for index, period in enumerate(period_columns, start=1)}
    region_trend["Period Sort"] = region_trend["Reporting Period"].map(period_order)
    region_trend["Metric"] = "Lending Value Outstanding"
    region_trend["Units"] = "GBP"
    region_trend["Value (£bn)"] = region_trend["Value"] / 1_000_000_000
    region_trend["Frequency"] = "Quarterly until Q4 2021; half-yearly from H1 2022"
    region_trend["Coverage"] = "Great Britain"
    region_trend = add_total_axis_fields(region_trend, "Total Great Britain")
    region_trend = region_trend.sort_values(["Period Sort", "Is Total", "Series"]).reset_index(drop=True)

    latest_summary = region_trend[
        (region_trend["Reporting Period"] == latest_lending_period) & (~region_trend["Is Total"])
    ][["Series", "Reporting Period", "Value", "Value (£bn)"]].rename(
        columns={"Series": "Region", "Value": "Business Loans", "Value (£bn)": "Business Loans (£bn)"}
    )

    postcode_sector_latest = df[["Region", "Area", "Area name", "Sector", latest_lending_period]].copy()
    postcode_sector_latest = postcode_sector_latest.rename(columns={latest_lending_period: "Lending Value Outstanding"})
    postcode_sector_latest["Reporting Period"] = latest_lending_period

    return latest_summary, region_trend, postcode_sector_latest


def load_survival_rates() -> pd.DataFrame:
    """Keep the original regional survival-rate output as an optional dashboard table."""
    cohort_year = "2021"
    raw = pd.read_excel(ONS_FILE, sheet_name="Table 4.1", header=3)
    raw = raw.rename(columns={raw.columns[0]: "Region"})
    marker_rows = raw.index[raw["Region"].astype(str).str.strip() == cohort_year]
    if marker_rows.empty:
        return pd.DataFrame()

    start = marker_rows[0] + 1
    following = raw.loc[start:]
    total_rows = following.index[following["Region"].astype(str).str.strip().str.lower() == "total"]
    if total_rows.empty:
        return pd.DataFrame()

    cohort = raw.loc[start:total_rows[0] - 1].copy()
    cohort["Region"] = cohort["Region"].map(normalise_geography)
    cohort = cohort[cohort["Region"].isin(REGION_ORDER)].copy()
    survival = cohort[["Region", "1-year      per cent", "2-year      per cent", "3-year      per cent"]].rename(
        columns={
            "1-year      per cent": "1 Year Survival Rate",
            "2-year      per cent": "2 Year Survival Rate",
            "3-year      per cent": "3 Year Survival Rate",
        }
    )
    for column in ["1 Year Survival Rate", "2 Year Survival Rate", "3 Year Survival Rate"]:
        survival[column] = to_numeric(survival[column])
    survival["Survival Cohort"] = int(cohort_year)
    return survival


def write_metric_files(prefix: str, tables: dict[str, pd.DataFrame]) -> None:
    filenames = {
        "Business Volumes": f"{prefix}_business_volumes_trend.csv",
        "Deaths": f"{prefix}_business_deaths_trend.csv",
        "Births": f"{prefix}_business_births_trend.csv",
    }
    for metric, frame in tables.items():
        frame.to_csv(OUTPUT_DIR / filenames[metric], index=False)


def build_manifest() -> pd.DataFrame:
    return pd.DataFrame(
        [
            ["Regional Analysis", "Business Volumes by Region", "Available", "regional_business_volumes_trend.csv", "ONS data are annual, so use Reporting Period (year) rather than quarter."],
            ["Regional Analysis", "Deaths by Region", "Available", "regional_business_deaths_trend.csv", "ONS data are annual, so use Reporting Period (year) rather than quarter."],
            ["Regional Analysis", "Births by Region", "Available", "regional_business_births_trend.csv", "ONS data are annual, so use Reporting Period (year) rather than quarter."],
            ["Sector Analysis", "Business Volumes by Sector", "Available", "sector_business_volumes_trend.csv", "Broad sectors are aggregated from two-digit SIC2007 division rows."],
            ["Sector Analysis", "Deaths by Sector", "Available", "sector_business_deaths_trend.csv", "Broad sectors are aggregated from two-digit SIC2007 division rows."],
            ["Sector Analysis", "Births by Sector", "Available", "sector_business_births_trend.csv", "Broad sectors are aggregated from two-digit SIC2007 division rows."],
            ["UK Finance Lending Analysis", "Lending Volume by Region", "Not available", "", "The supplied UK Finance workbook contains value of lending outstanding, not number of loans."],
            ["UK Finance Lending Analysis", "Lending Value by Region", "Available", "uk_finance_lending_value_by_region_trend.csv", "Use Total Great Britain on the secondary axis because the postcode-sector lending workbook excludes Northern Ireland."],
            ["UK Finance Lending Analysis", "Lending Volume by Industry Sector", "Not available", "", "The supplied UK Finance workbook does not contain lending volume or an industry-sector field."],
            ["UK Finance Lending Analysis", "Lending Value by Industry Sector", "Not available", "", "The field named Sector in the supplied UK Finance workbook is a postcode sector, not an industry sector such as Manufacturing."],
            ["Optional Drill-down", "Latest Lending Value by Postcode Sector", "Available", "uk_finance_latest_lending_by_postcode_sector.csv", "Useful for granular postcode drill-down or mapping, but not for an industry-sector chart."],
        ],
        columns=["Analysis Area", "Requested Chart", "Status", "Output File", "Notes"],
    )


def main() -> None:
    OUTPUT_DIR.mkdir(exist_ok=True)
    print("=" * 72)
    print("UK dashboard chart-data pipeline")
    print("=" * 72)

    regional_tables = {
        metric: extract_ons_regional_metric(metric, sheet_names)
        for metric, sheet_names in REGIONAL_DEMOGRAPHY_TABLES.items()
    }
    write_metric_files("regional", regional_tables)

    sector_tables = {}
    for metric, sheet_name in SECTOR_DEMOGRAPHY_TABLES.items():
        official_uk_total = regional_tables[metric][regional_tables[metric]["Series"] == "Total UK"]
        sector_tables[metric] = extract_ons_sector_metric(metric, sheet_name, official_uk_total)
    write_metric_files("sector", sector_tables)

    lending_latest, lending_region_trend, postcode_sector_latest = load_postcode_lending()
    lending_region_trend.to_csv(OUTPUT_DIR / "uk_finance_lending_value_by_region_trend.csv", index=False)
    postcode_sector_latest.to_csv(OUTPUT_DIR / "uk_finance_latest_lending_by_postcode_sector.csv", index=False)

    pd.concat(regional_tables.values(), ignore_index=True).to_csv(
        OUTPUT_DIR / "regional_business_demography_all_metrics_long.csv", index=False
    )
    pd.concat(sector_tables.values(), ignore_index=True).to_csv(
        OUTPUT_DIR / "sector_business_demography_all_metrics_long.csv", index=False
    )

    latest_activity = pd.DataFrame({"Region": REGION_ORDER})
    for metric, column_name in [
        ("Business Volumes", "Active Businesses"),
        ("Births", "Open Businesses"),
        ("Deaths", "Closed Businesses"),
    ]:
        latest = regional_tables[metric]
        latest_reporting_period = latest.loc[~latest["Is Total"], "Period Sort"].max()
        latest = latest[(latest["Period Sort"] == latest_reporting_period) & (~latest["Is Total"])][["Series", "Value"]]
        latest = latest.rename(columns={"Series": "Region", "Value": column_name})
        latest_activity = latest_activity.merge(latest, on="Region", how="left")

    summary = lending_latest.merge(latest_activity, on="Region", how="left")
    summary["Net Business Change"] = summary["Open Businesses"] - summary["Closed Businesses"]
    summary["Loan per Active Business"] = summary["Business Loans"] / summary["Active Businesses"]
    summary.to_csv(OUTPUT_DIR / "regional_business_lending_summary.csv", index=False)
    latest_activity.to_csv(OUTPUT_DIR / "regional_business_activity.csv", index=False)

    compatibility_trend = lending_region_trend[~lending_region_trend["Is Total"]].rename(
        columns={"Series": "Region", "Value": "Business Loans", "Value (£bn)": "Business Loans (£bn)", "Reporting Period": "Lending Period"}
    )
    compatibility_trend[["Region", "Lending Period", "Business Loans", "Period Sort", "Business Loans (£bn)"]].to_csv(
        OUTPUT_DIR / "regional_lending_trend_long.csv", index=False
    )

    survival = load_survival_rates()
    if not survival.empty:
        survival.to_csv(OUTPUT_DIR / "regional_survival_rates.csv", index=False)

    manifest = build_manifest()
    manifest.to_csv(OUTPUT_DIR / "chart_data_manifest.csv", index=False)

    print("\nCreated chart-ready CSV files:")
    for path in sorted(OUTPUT_DIR.glob("*.csv")):
        print(f"  output/{path.name}")

    print("\nData availability summary:")
    print(manifest[["Requested Chart", "Status"]].to_string(index=False))


if __name__ == "__main__":
    main()
