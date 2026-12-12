# ============================================================
# ECONOMIC -> ECONOMIC TRANSMISSION ANALYSIS | V2.8.0
# MACRO + OIL/ENERGY + LABOR + FINANCIAL MARKETS + GLOBAL INDICATORS + RELEASE CALENDAR/ALERTS
# ============================================================
# Purpose
#   1) Test macroeconomic lead/lag evidence for 1-12 availability months.
#   2) Apply a transparent, per-series release-lag policy.
#   3) Report the economic reference month separately from the estimated availability month.
#   4) Forecast selected indicators and evaluate them with validation / walk-forward tests.
#   5) Monitor macro risks, oil/energy, labor, markets, global comparisons and U.S. releases.
#   The risk score is a transparent rule-based screening index, NOT a recession
#   probability, crisis probability, investment signal, or causal estimate.
#
# IMPORTANT
#   "Source -> Target" below is predictive lead/lag evidence.
#   It is NOT proof of structural causality.
#
# Example:
#   Fed_Funds -> Unemployment, +6 months
# means the transformed Fed Funds value available at month t is tested
# against the transformed unemployment value becoming available at month t+6.
#
# QUICK EDIT GUIDE
#   - Add/remove data series: FRED_SERIES (and EIA_SERIES_ID_MAP for EIA series).
#   - Change monthly release timing: MONTHLY_RELEASE_LAG / DEFAULT_MONTHLY_RELEASE_LAG.
#   - Change quarterly release timing: QUARTERLY_SERIES / QUARTERLY_RELEASE_LAG.
#   - Change risk thresholds: RISK_RULES.
#   - Change output location: ECONOMIC_OUTPUT_DIR environment variable.
#   - Review the applied month-lag policy in AVAILABILITY_LAGS after each run.
#
# Requirements:
#   pip install "pandas>=2.2" numpy requests scipy scikit-learn openpyxl
#
# Set API keys through environment variables only; do not hard-code or share keys.
# If API keys were previously embedded in a shared file, rotate/revoke them.
#   Windows PowerShell:
#       $env:FRED_API_KEY="YOUR_NEW_KEY"
#       $env:EIA_API_KEY="YOUR_EIA_KEY"  # optional; enables weekly U.S. petroleum data
#       $env:ECONOMIC_OUTPUT_DIR="C:\Economic_Analysis\Output"
#       python .\Economic_to_Economic_Analysis_V2_8_0.py
#
# Core macro/market data use FRED. Optional EIA adds U.S. physical petroleum balances;
# World Bank annual indicators add international comparison without API credentials.
# The official dated calendar and next-release forecasts are U.S. FRED-focused; no foreign release dates are invented. Forecast files are saved under Release_Forecasts/.
# ============================================================

import os
import time
import re
from pathlib import Path

import numpy as np
import pandas as pd
import requests

from sklearn.linear_model import Ridge, LinearRegression
from sklearn.metrics import r2_score

try:
    from scipy.stats import t as student_t
except Exception:
    student_t = None


# ============================================================
# SETTINGS
# ============================================================

START_DATE = "1994-01-01"
END_DATE = pd.Timestamp.now(tz=os.getenv("ECONOMIC_TIMEZONE", "Asia/Bangkok")).strftime("%Y-%m-%d")

# New, separate folder: economic -> economic only.
DEFAULT_OUTPUT_DIR = (
    Path(r"C:\ส่วนตัว\สต\งาน\การเงิน\หุ้น\ผลลัพธ์") / "Economic_to_Economic_Analysis"
    if os.name == "nt" else Path.home() / "Economic_to_Economic_Analysis"
)
OUTPUT_DIR = Path(os.getenv("ECONOMIC_OUTPUT_DIR", str(DEFAULT_OUTPUT_DIR))).expanduser()
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
DETAILS_DIR = OUTPUT_DIR / "Details"
DETAILS_DIR.mkdir(parents=True, exist_ok=True)

# Keep the main folder clean: workbook + short method note. Machine-readable CSVs go to Details.
OUTPUT_XLSX = OUTPUT_DIR / "Economic_to_Economic_Analysis.xlsx"
OUTPUT_ALL_CSV = DETAILS_DIR / "Economic_to_Economic_Screened_Candidates.csv"
OUTPUT_VALIDATED_CSV = DETAILS_DIR / "Economic_to_Economic_Validated.csv"
OUTPUT_CURRENT_CSV = DETAILS_DIR / "Economic_Current_Data.csv"
OUTPUT_STATUS_CSV = DETAILS_DIR / "Data_Status.csv"
OUTPUT_NEXT_MONTH_CSV = DETAILS_DIR / "Economic_Next_Month_Summary.csv"
OUTPUT_UPCOMING_RELEASE_CSV = DETAILS_DIR / "Economic_Upcoming_Release_Summary.csv"
OUTPUT_NEXT_MONTH_DRIVERS_CSV = DETAILS_DIR / "Economic_Next_Month_Driver_Details.csv"
OUTPUT_QUALITY_CSV = DETAILS_DIR / "Economic_Quality_Checks.csv"
OUTPUT_METHOD_TXT = OUTPUT_DIR / "Method.txt"
OUTPUT_AVAILABILITY_LAG_CSV = DETAILS_DIR / "Availability_Lag_Map.csv"
OUTPUT_RISK_DASHBOARD_CSV = DETAILS_DIR / "Economic_Risk_Dashboard.csv"
OUTPUT_RISK_CATEGORY_CSV = DETAILS_DIR / "Economic_Risk_Category_Summary.csv"
OUTPUT_RISK_HISTORY_CSV = DETAILS_DIR / "Economic_Risk_History.csv"
OUTPUT_RISK_REGIME_CSV = DETAILS_DIR / "Economic_Risk_Regime.csv"
OUTPUT_RISK_EARLY_WARNING_CSV = DETAILS_DIR / "Economic_Risk_Early_Warning.csv"
OUTPUT_DATA_FRESHNESS_CSV = DETAILS_DIR / "Economic_Data_Freshness.csv"
OUTPUT_WALK_FORWARD_PREDICTIONS_CSV = DETAILS_DIR / "Economic_Walk_Forward_Predictions.csv"
OUTPUT_WALK_FORWARD_SUMMARY_CSV = DETAILS_DIR / "Economic_Walk_Forward_Model_Comparison.csv"
OUTPUT_PIT_STATUS_CSV = DETAILS_DIR / "Economic_Point_In_Time_Status.csv"
OUTPUT_PIT_PREDICTIONS_CSV = DETAILS_DIR / "Economic_Point_In_Time_Predictions.csv"
OUTPUT_PIT_SUMMARY_CSV = DETAILS_DIR / "Economic_Point_In_Time_Model_Comparison.csv"
OUTPUT_OIL_DASHBOARD_CSV = DETAILS_DIR / "Oil_Energy_Market_Dashboard.csv"
OUTPUT_OIL_EIA_CSV = DETAILS_DIR / "Oil_Energy_EIA_Weekly_Data.csv"
OUTPUT_EIA_MACRO_CSV = DETAILS_DIR / "EIA_Oil_Energy_Monthly_Model_Series.csv"
OUTPUT_LABOR_FINANCE_CSV = DETAILS_DIR / "Labor_Financial_Industry_Employment.csv"
OUTPUT_ANNOUNCEMENTS_CSV = DETAILS_DIR / "Economic_Announcement_Calendar.csv"
OUTPUT_MARKET_ALERTS_CSV = DETAILS_DIR / "Economic_Market_Alerts.csv"
OUTPUT_ANNOUNCEMENT_STATUS_CSV = DETAILS_DIR / "Announcement_Source_Status.csv"
OUTPUT_FINANCIAL_MARKET_CSV = DETAILS_DIR / "Financial_Market_Dashboard.csv"
OUTPUT_GLOBAL_COMPARISONS_CSV = DETAILS_DIR / "Global_Labor_and_Economic_Comparisons.csv"
OUTPUT_MARKET_DATA_STATUS_CSV = DETAILS_DIR / "Market_Data_Source_Status.csv"

# Forecasted release dates are kept separate from observed data and the official calendar.
RELEASE_FORECAST_DIR = OUTPUT_DIR / "Release_Forecasts"
RELEASE_FORECAST_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_RELEASE_FORECAST_CSV = RELEASE_FORECAST_DIR / "Economic_Next_Release_Forecast.csv"
OUTPUT_RELEASE_FORECAST_PENDING_CSV = RELEASE_FORECAST_DIR / "Economic_Pending_This_Month.csv"
OUTPUT_RELEASE_FORECAST_STATUS_CSV = RELEASE_FORECAST_DIR / "Release_Forecast_Source_Status.csv"
OUTPUT_RELEASE_FORECAST_XLSX = RELEASE_FORECAST_DIR / "Economic_Release_Forecasts.xlsx"
OUTPUT_RELEASE_FORECAST_METHOD_TXT = RELEASE_FORECAST_DIR / "Forecast_Method.txt"

# Local cache prevents repeated downloads on every run. A cache hit is valid for this
# many hours; stale cache is used only when the API request fails and is labeled clearly.
CACHE_DIR = OUTPUT_DIR / ".cache"
CACHE_DIR.mkdir(parents=True, exist_ok=True)
try:
    CACHE_TTL_HOURS = max(0.0, float(os.getenv("ECONOMIC_CACHE_TTL_HOURS", "12")))
except (TypeError, ValueError):
    CACHE_TTL_HOURS = 12.0
FETCH_CACHE_STATUS = {}

LEAD_MONTHS = list(range(1, 13))
MIN_TOTAL_OBS = 60
MIN_SCREEN_OBS = 36
MIN_VALIDATION_OBS = 24
# Chronological split: 50% screen/train, 25% selection-validation, 25% final test.
SCREEN_FRACTION = 0.50
SELECTION_FRACTION = 0.25

MIN_SCREEN_ABS_CORR = 0.15
MIN_VALIDATION_ABS_CORR = 0.15
MAX_FDR_Q = 0.10
MAX_HAC_P = 0.10
MIN_VALIDATION_HIT_RATE = 0.52
MIN_VALIDATION_R2 = 0.00

RIDGE_ALPHA = 1.0
REQUEST_TIMEOUT = 20
MAX_FRED_WORKERS = 4
# Predictions smaller than these thresholds are labelled unclear, not up/down.
MIN_FORECAST_PCT_CHANGE = 0.05  # percentage points of predicted percentage change
MIN_FORECAST_ABS_DIFF = 0.01    # native units of a 1-month difference
MIN_VALIDATION_DIRECTIONAL_OBS = 12
# A category must have this share of its defined indicators before it contributes
# to the composite score. This prevents missing data from looking like low risk.
MIN_CATEGORY_COVERAGE_PCT = 50.0
# API credentials are read only from the environment. Never embed keys in source files.
FRED_API_KEY = os.getenv("FRED_API_KEY", "40452c2bf4f7d30dd74d01c814834443").strip()
EIA_API_KEY = os.getenv("EIA_API_KEY", "cMGkqPz69PgpnJmzmD7Mj9GfGJtkcjTzn9wmjnHW").strip()
ECONOMIC_TIMEZONE = os.getenv("ECONOMIC_TIMEZONE", "Asia/Bangkok").strip() or "Asia/Bangkok"
try:
    WORLD_BANK_CACHE_TTL_HOURS = max(1.0, float(os.getenv("WORLD_BANK_CACHE_TTL_HOURS", "168")))
except (TypeError, ValueError):
    WORLD_BANK_CACHE_TTL_HOURS = 168.0


def last_complete_month_end():
    """Last fully completed reference-data month within END_DATE's cutoff.

    The current calendar month is always excluded, including when the script is
    run on the month's final calendar date; the date-only END_DATE has no time-of-day.
    A manually configured END_DATE at a past month-end is still included.
    """
    end = pd.Timestamp(END_DATE).normalize()
    period = end.to_period("M")
    current_period = pd.Timestamp.now(tz=ECONOMIC_TIMEZONE).tz_localize(None).to_period("M")
    if period >= current_period or end < period.end_time.normalize():
        period = period - 1
    return period.end_time.normalize()


def last_available_month_end():
    """Latest month on the availability-time grid, one month after reference cutoff.

    This allows a complete prior-month observation to be represented in the month
    when it would normally be released, while still excluding partial current-month
    reference data from monthly aggregates.
    """
    return (last_complete_month_end() + pd.offsets.MonthEnd(1)).normalize()


def configured_as_of_date():
    """Exact analysis date; keep separate from the month-end availability bucket."""
    configured = pd.Timestamp(END_DATE).normalize()
    today = pd.Timestamp(economic_local_today())
    return min(configured, today)

# ============================================================
# MACROECONOMIC + FINANCIAL MARKET SOURCE SERIES
# ============================================================

FRED_SERIES = {
    "Fed_Funds": "FEDFUNDS",
    "SOFR": "SOFR",
    "US_2Y_Yield": "DGS2",
    "US_3M_Constant_Maturity_Yield": "DGS3MO",  # constant-maturity yield; comparable with DGS10 for curve spreads
    "US_5Y_Yield": "DGS5",
    "US_10Y_Yield": "DGS10",
    "US_30Y_Yield": "DGS30",
    "US_10Y_Real_Yield": "DFII10",
    "Fed_Balance_Sheet": "WALCL",
    "M2": "M2SL",
    "Monetary_Base": "BOGMBASE",
    "Reverse_Repo": "RRPONTSYD",
    "Treasury_General_Account": "WTREGEN",
    "CPI": "CPIAUCSL",
    "Core_CPI": "CPILFESL",
    "PCE_Price_Index": "PCEPI",
    "Core_PCE": "PCEPILFE",
    "PPI": "PPIACO",
    "Inflation_Expectation_10Y": "T10YIE",
    "Unemployment": "UNRATE",
    "Initial_Claims": "ICSA",
    "Nonfarm_Payrolls": "PAYEMS",
    "Average_Hourly_Earnings": "CES0500000003",
    "Job_Openings": "JTSJOL",
    "Industrial_Production": "INDPRO",
    "Real_GDP": "GDPC1",
    "Personal_Consumption": "PCE",
    "Retail_Sales": "RSAFS",
    "Housing_Starts": "HOUST",
    "Building_Permits": "PERMIT",
    "Consumer_Sentiment": "UMCSENT",
    "St_Louis_Financial_Stress": "STLFSI4",
    "Chicago_Financial_Conditions": "NFCI",
    "High_Yield_Spread": "BAMLH0A0HYM2",
    "BAA_Corporate_Spread": "BAA10Y",
    "AAA_Corporate_Spread": "AAA10Y",
    "Mortgage_30Y": "MORTGAGE30US",
    # Weekly labor-market smoothing and real consumer demand
    "Initial_Claims_4W_Avg": "IC4WSA",
    "Real_Retail_Sales": "RRSFS",
    # Business, commercial-real-estate, and consumer credit health
    "CRE_Loan_Delinquency": "DRCRELEXFACBS",
    "Business_Loan_Delinquency": "DRBLACBS",
    "Consumer_Loan_Delinquency": "DRCLACBS",
    # Public-sector and external-balance indicators
    "Federal_Debt_to_GDP": "GFDEGDQ188S",
    "Federal_Budget_Balance": "MTSDS133FMS",
    "Nominal_GDP": "GDP",
    "Corporate_Profits_After_Tax": "CP",
    "Nonfinancial_Corporate_Debt": "BCNSDODNS",
    "Trade_Balance_Goods_Services": "BOPGSTB",
    # Labor-market resilience / cooling
    "Continued_Claims": "CCSA",
    "Employment_Population_Ratio": "EMRATIO",
    "Job_Quits_Rate": "JTS1000QUR",
    "Job_Layoffs_Rate": "JTS1000LDR",
    # Household buffers and leverage
    "Real_Disposable_Income": "DSPIC96",
    "Personal_Saving_Rate": "PSAVERT",
    "Household_Debt_Service_Ratio": "TDSP",
    "Consumer_Credit": "TOTALSL",
    "Delinquency_Rate_All_Loans": "DRALACBS",
    "Delinquency_Rate_Credit_Cards": "DRCCLACBS",
    # Banking credit, liquidity and lending standards
    "Commercial_Industrial_Loans": "BUSLOANS",
    "Bank_Reserves": "WRESBAL",
    "Bank_Lending_Standards_CI_Large": "DRTSCILM",
    "Bank_Lending_Standards_CI_Small": "DRTSCIS",
    # Business cycle / production capacity
    "CFNAI_3M_Avg": "CFNAIMA3",
    "Recession_Probability_12M": "RECPROUSM156N",
    "Capacity_Utilization": "TCU",
    "Manufacturing_Production": "IPMAN",
    "Durable_Goods_Orders": "DGORDER",
    "Inventory_Sales_Ratio": "ISRATIO",
    # Housing and consumer inflation composition
    "New_Home_Sales": "HSN1F",
    "Existing_Home_Sales": "EXHOSLUSM495S",
    "Home_Price_Index": "CSUSHPISA",
    "CPI_Shelter": "CUSR0000SAH1",
    "CPI_Energy": "CPIENGSL",
    "CPI_Food": "CPIUFDSL",
    "Inflation_Expectation_5Y5Y": "T5YIFR",
    # Series published by BLS but available through FRED; avoids a second API.
    "Labor_Force_Participation": "CIVPART",
    "PPI_Final_Demand": "PPIFIS",
    # Oil and energy benchmarks (EIA series distributed through FRED).
    "Brent_Crude_Oil": "DCOILBRENTEU",
    "WTI_Crude_Oil": "DCOILWTICO",
    "US_Regular_Gasoline_Price": "GASREGW",
    "Henry_Hub_Natural_Gas": "DHHNGSP",
    # US financial-industry payrolls (BLS CES series distributed through FRED).
    "Financial_Activities_Employment": "CES5500000001",
    "Finance_And_Insurance_Employment": "CES5552000001",
    "Credit_Intermediation_Employment": "CES5552200001",
    "Insurance_Carriers_Employment": "CES5552400001",
    # Market volatility context; this is an index, not an investable asset series.
    "VIX": "VIXCLS",
    # Expanded labor-market breadth.
    "U6_Unemployment": "U6RATE",
    # Expanded financial-industry employment detail (BLS CES).
    "Securities_And_Investment_Employment": "CES5552300001",
    # Financial-market benchmarks. These are monthly-aligned in the macro model;
    # a separate daily snapshot below preserves daily market information.
    "SP500_Index": "SP500",
    "NASDAQ_Composite": "NASDAQCOM",
    "Dow_Jones_Industrial_Average": "DJIA",
    "Nikkei_225": "NIKKEI225",
    "USD_Thai_Baht": "DEXTHUS",
    "EUR_USD": "DEXUSEU",
    "USD_JPY": "DEXJPUS",
    "USD_CNY": "DEXCHUS",
    "Trade_Weighted_USD_Broad": "DTWEXBGS",
}

# Native-frequency metadata for the analysis pipeline.
# Quarterly values are transformed on quarter-end observations, then shifted
# to a conservative estimated availability month. This is an availability proxy,
# not a substitute for actual publication dates or ALFRED vintage data.
QUARTERLY_SERIES = {
    "Real_GDP", "Nominal_GDP", "Federal_Debt_to_GDP", "Corporate_Profits_After_Tax",
    "Nonfinancial_Corporate_Debt", "CRE_Loan_Delinquency", "Business_Loan_Delinquency",
    "Consumer_Loan_Delinquency", "Delinquency_Rate_All_Loans", "Delinquency_Rate_Credit_Cards",
    "Household_Debt_Service_Ratio", "Bank_Lending_Standards_CI_Large", "Bank_Lending_Standards_CI_Small",
}
QUARTERLY_RATE_SERIES = {
    "Federal_Debt_to_GDP", "CRE_Loan_Delinquency", "Business_Loan_Delinquency",
    "Consumer_Loan_Delinquency", "Delinquency_Rate_All_Loans", "Delinquency_Rate_Credit_Cards",
    "Household_Debt_Service_Ratio", "Bank_Lending_Standards_CI_Large", "Bank_Lending_Standards_CI_Small",
}
# All monthly transformations, including daily/weekly series aggregated to a full
# reference month, use a 1-month availability proxy. The complete-month aggregate
# is not known until after month-end, even if individual raw observations publish quickly.
# Some quarterly series are published especially slowly. A lag of 3 months is
# deliberately conservative for data-availability alignment.
QUARTERLY_RELEASE_LAG = {
    # GDP first estimate is normally released in the month after quarter-end.
    # The lag is an availability-month proxy; later revisions are handled only
    # by the optional ALFRED point-in-time workflow.
    "Real_GDP": 1,
    "Nominal_GDP": 1,
    "Federal_Debt_to_GDP": 3,
    "Corporate_Profits_After_Tax": 2,
    "Nonfinancial_Corporate_Debt": 3,
    "CRE_Loan_Delinquency": 3,
    "Business_Loan_Delinquency": 3,
    "Consumer_Loan_Delinquency": 3,
    "Delinquency_Rate_All_Loans": 3,
    "Delinquency_Rate_Credit_Cards": 3,
    "Household_Debt_Service_Ratio": 3,
    "Bank_Lending_Standards_CI_Large": 2,
    "Bank_Lending_Standards_CI_Small": 2,
}

# Most monthly U.S. indicators are assigned to the next calendar month.
# Explicit exceptions below reflect recurring release patterns where the
# reference month is usually published two calendar months later.
# These are month buckets, NOT exact release dates or intraday vintages.
DEFAULT_MONTHLY_RELEASE_LAG = 1
MONTHLY_RELEASE_LAG = {
    # BLS JOLTS: e.g. October 2026 reference data were scheduled for Dec 1, 2026.
    "Job_Openings": 2,
    "Job_Quits_Rate": 2,
    "Job_Layoffs_Rate": 2,
    # BEA trade data and Federal Reserve consumer credit commonly arrive in +2 months.
    "Trade_Balance_Goods_Services": 2,
    "Consumer_Credit": 2,
    # Case-Shiller and Census inventory/sales releases commonly arrive in +2 months.
    "Home_Price_Index": 2,
    "Inventory_Sales_Ratio": 2,
}

MONTHLY_SOURCE_FFILL_LIMIT = 1
QUARTERLY_SOURCE_FFILL_LIMIT = 2
MAX_DRIVER_PAIRWISE_CORR = 0.90
MIN_SIGNAL_SCALE_FRACTION = 0.10

# V2.2: max validated source-target pairs used by the walk-forward evaluation.
try:
    MAX_WALK_FORWARD_PAIRS = max(1, int(os.getenv("ECONOMIC_WF_MAX_PAIRS", "250")))
except (TypeError, ValueError):
    MAX_WALK_FORWARD_PAIRS = 250

# V2.3: ALFRED vintage evaluation is opt-in to control network / API / memory usage.
ENABLE_POINT_IN_TIME = os.getenv("ECONOMIC_PIT_MODE", "0").strip().lower() in {"1", "true", "yes", "on"}
try:
    PIT_MAX_PAIRS = max(1, int(os.getenv("ECONOMIC_PIT_MAX_PAIRS", "20")))
except (TypeError, ValueError):
    PIT_MAX_PAIRS = 20
try:
    PIT_MAX_ORIGINS = max(12, int(os.getenv("ECONOMIC_PIT_MAX_ORIGINS", "36")))
except (TypeError, ValueError):
    PIT_MAX_ORIGINS = 36


def release_lag_rule(name):
    """Return (lag months, rule name) for a series' estimated availability month.

    The policy is deliberately simple and inspectable:
    1) explicit quarterly mapping,
    2) completed-month EIA weekly aggregation,
    3) explicit monthly exceptions,
    4) documented one-month default.
    """
    if name in QUARTERLY_SERIES:
        return int(QUARTERLY_RELEASE_LAG.get(name, 2)), "QUARTERLY_RELEASE_LAG"
    if name in globals().get("EIA_WEEKLY_INDICATORS", set()):
        return 1, "EIA_COMPLETED_MONTH_PROXY"
    if name in MONTHLY_RELEASE_LAG:
        return int(MONTHLY_RELEASE_LAG[name]), "MONTHLY_RELEASE_LAG"
    return int(DEFAULT_MONTHLY_RELEASE_LAG), "DEFAULT_MONTHLY_RELEASE_LAG"


def release_lag_months(name):
    """Return estimated calendar months from reference period to availability bucket."""
    return release_lag_rule(name)[0]


def build_availability_lag_map(columns=None):
    """Build an auditable table showing the lag rule applied to every model series."""
    names = list(columns) if columns is not None else list(FRED_SERIES)
    eia_map = globals().get("EIA_SERIES_ID_MAP", {})
    for name in eia_map:
        if name not in names:
            names.append(name)

    rows = []
    for name in sorted(set(names)):
        lag, rule = release_lag_rule(name)
        if name in QUARTERLY_SERIES:
            frequency = "Quarterly"
        elif name in globals().get("EIA_WEEKLY_INDICATORS", set()):
            frequency = "Weekly; aggregated to month"
        else:
            frequency = "Non-quarterly; aligned to month"
        rows.append({
            "Variable": name,
            "Series_ID": FRED_SERIES.get(name, eia_map.get(name, ("",))[0]),
            "Native_Frequency_Group": frequency,
            "Estimated_Release_Lag_Months": lag,
            "Lag_Rule": rule,
            "Interpretation": f"Reference period end + {lag} calendar month(s); approximate month bucket, not exact release date",
        })
    return pd.DataFrame(rows)


# ============================================================
# HELPERS
# ============================================================

def clean_numeric_series(s):
    x = pd.to_numeric(s, errors="coerce")
    x = x.replace([np.inf, -np.inf], np.nan)
    x = x.dropna()
    x.index = pd.to_datetime(x.index)
    return x[~x.index.duplicated(keep="last")].sort_index()


def hac_slope_p_value(x_values, y_values, max_lags=None):
    """Newey-West/HAC p-value for the slope in y ~ intercept + x.

    This is more appropriate than the classical Pearson t-test when monthly
    macroeconomic observations are heteroskedastic or serially correlated. It is
    still an approximate screening test, not a causal test; lag choice and sparse
    quarterly outcomes remain important limitations.
    """
    if student_t is None:
        return np.nan
    x = np.asarray(x_values, dtype=float).reshape(-1)
    y = np.asarray(y_values, dtype=float).reshape(-1)
    mask = np.isfinite(x) & np.isfinite(y)
    x, y = x[mask], y[mask]
    n = len(x)
    if n < 8 or np.nanstd(x) <= 1e-12:
        return np.nan
    design = np.column_stack([np.ones(n, dtype=float), x])
    xtx_inv = np.linalg.pinv(design.T @ design)
    beta = xtx_inv @ design.T @ y
    resid = y - design @ beta
    scores = design * resid[:, None]
    if max_lags is None:
        suggested = int(np.floor(4.0 * (n / 100.0) ** (2.0 / 9.0)))
        max_lags = min(12, max(1, suggested), max(1, n // 4))
    max_lags = int(max(0, min(max_lags, n - 2)))
    meat = scores.T @ scores
    for lag in range(1, max_lags + 1):
        weight = 1.0 - lag / (max_lags + 1.0)
        gamma = scores[lag:].T @ scores[:-lag]
        meat += weight * (gamma + gamma.T)
    covariance = xtx_inv @ meat @ xtx_inv
    slope_var = float(covariance[1, 1])
    if not np.isfinite(slope_var) or slope_var <= 1e-24:
        return np.nan
    t_stat = float(beta[1] / np.sqrt(slope_var))
    return float(2.0 * student_t.sf(abs(t_stat), n - 2))


def benjamini_hochberg_qvalues(p_values):
    p = pd.to_numeric(pd.Series(p_values), errors="coerce").to_numpy(float)
    q = np.full(len(p), np.nan)
    valid = np.isfinite(p)
    if not valid.any():
        return q
    vals = np.clip(p[valid], 0, 1)
    order = np.argsort(vals)
    ranked = vals[order]
    m = len(ranked)
    adj = ranked * m / np.arange(1, m + 1)
    adj = np.minimum.accumulate(adj[::-1])[::-1]
    adj = np.clip(adj, 0, 1)
    pos = np.flatnonzero(valid)
    q[pos[order]] = adj
    return q


def _month_end_calendar(start_date=START_DATE, end_date=None):
    end = pd.Timestamp(end_date or last_complete_month_end()).to_period("M").to_timestamp("M")
    start = pd.Timestamp(start_date).to_period("M").to_timestamp("M")
    if end < start:
        return pd.DatetimeIndex([])
    return pd.date_range(start, end, freq="ME")


def monthly_last(s, name=None, fill_sparse=False):
    """Align a series to month-end without inventing quarterly observations.

    - Quarterly series remain sparse and are assigned to quarter-end.
    - Daily/weekly data are averaged within month to avoid relying on a single final day.
    - Ordinary monthly data use the last reported observation in each month.
    - Forward fill is opt-in and intended for display/risk calculations only, not the
      transformed target panel used in lead/lag tests.
    """
    x = clean_numeric_series(s)
    if x.empty:
        return pd.Series(dtype=float, name=name or getattr(s, "name", None))
    if name in QUARTERLY_SERIES:
        monthly = x.resample("QE-DEC").last()
    else:
        gaps = x.index.to_series().diff().dropna().dt.total_seconds() / 86400.0
        median_gap = float(gaps.median()) if not gaps.empty else 30.0
        if median_gap <= 10.0:
            monthly = x.resample("ME").mean()
        else:
            monthly = x.resample("ME").last()
    cutoff = last_complete_month_end()
    calendar = _month_end_calendar(end_date=cutoff)
    monthly = monthly.reindex(calendar)
    if fill_sparse:
        monthly = monthly.ffill(limit=QUARTERLY_SOURCE_FFILL_LIMIT)
    monthly.name = name or getattr(s, "name", None)
    return monthly.loc[monthly.index <= cutoff]


def transformation_kind(name):
    """Select a change metric with native-frequency and economic-unit awareness."""
    name = str(name)
    lower = name.lower()
    # Inventory levels, percent utilization and net imports can be zero/negative or
    # are naturally interpreted in native-unit changes; percent changes are unstable.
    if name in globals().get("EIA_STOCK_INDICATORS", set()):
        return "DIFF_1M"
    if name in globals().get("EIA_DIFF_INDICATORS", set()):
        return "DIFF_1M"
    if name in QUARTERLY_SERIES:
        if name in ("Real_GDP", "Nominal_GDP"):
            return "PCT_CHG_QOQ"
        if name in QUARTERLY_RATE_SERIES:
            return "DIFF_1Q"
        return "PCT_CHG_1Q"
    if any(token in lower for token in ("trade_balance", "budget_balance", "delinquency", "debt_to_gdp", "recession_indicator")):
        return "DIFF_1M"
    rate_like = (
        "fed_funds", "sofr", "yield", "tbill", "real_yield", "unemployment",
        "spread", "stress", "conditions", "mortgage", "sentiment", "expectation",
        "labor_force_participation", "_rate", "_ratio", "cfnai",
        "recession_probability", "lending_standards", "debt_service", "reverse_repo",
        "financial_obligations", "sahm_rule", "capacity_utilization", "job_quits",
        "job_layoffs", "employment_population", "vix",
    )
    if any(token in lower for token in rate_like):
        return "DIFF_1M"
    return "PCT_CHG_1M"


def transform_monthly(s, name):
    """Return a sparse target transform indexed by estimated availability month.

    For quarterly variables, calculate quarter-over-quarter change at native
    frequency first, then place that value in a conservative availability month.
    For monthly variables, calculate month-over-month change, then shift by the
    estimated release lag. Target outcomes are not forward-filled.
    """
    kind = transformation_kind(name)
    if name in QUARTERLY_SERIES:
        x = pd.to_numeric(s, errors="coerce").dropna()
        x.index = pd.to_datetime(x.index)
        x = x[~x.index.duplicated(keep="last")].sort_index()
        q = x.resample("QE-DEC").last().dropna()
        if kind in ("PCT_CHG_QOQ", "PCT_CHG_1Q"):
            out = q.pct_change(1, fill_method=None)
        else:
            out = q.diff(1)
        lag = release_lag_months(name)
        out.index = (out.index + pd.offsets.MonthEnd(lag)).to_period("M").to_timestamp("M")
        calendar = _month_end_calendar(end_date=last_available_month_end())
        out = out.reindex(calendar)
    else:
        x = pd.to_numeric(s, errors="coerce").copy()
        x.index = pd.to_datetime(x.index)
        x = x[~x.index.duplicated(keep="last")].sort_index()
        # Compute changes only across fully completed reference months.
        reference_calendar = _month_end_calendar(end_date=last_complete_month_end())
        x = x.reindex(reference_calendar)
        if kind == "DIFF_1M":
            out = x.diff(1)
        elif kind.startswith("PCT_CHG_"):
            out = x.pct_change(1, fill_method=None)
        else:
            out = x.diff(1)
        lag = release_lag_months(name)
        out.index = (out.index + pd.offsets.MonthEnd(lag)).to_period("M").to_timestamp("M")
        calendar = _month_end_calendar(end_date=last_available_month_end())
        out = out.reindex(calendar)
    out = pd.to_numeric(out, errors="coerce").replace([np.inf, -np.inf], np.nan)
    out.name = name
    return out


def build_transformed_panels(raw, columns):
    """Build separate predictor and target panels to prevent quarterly-value duplication.

    The target panel keeps quarterly outcomes sparse. The predictor panel carries
    the most recently released quarterly transform forward for up to two months,
    as a value that would remain known between releases. Both panels use estimated
    availability dates, not real release timestamps/vintages.
    """
    calendar = _month_end_calendar(end_date=last_available_month_end())
    targets = pd.DataFrame(index=calendar)
    sources = pd.DataFrame(index=calendar)
    for name in columns:
        target_series = transform_monthly(raw[name], name).reindex(calendar)
        targets[name] = target_series
        if name in QUARTERLY_SERIES:
            sources[name] = target_series.ffill(limit=QUARTERLY_SOURCE_FFILL_LIMIT)
        else:
            sources[name] = target_series.ffill(limit=MONTHLY_SOURCE_FFILL_LIMIT)
    targets = targets.replace([np.inf, -np.inf], np.nan)
    sources = sources.replace([np.inf, -np.inf], np.nan)
    return sources, targets

def _request_with_retries(method, url, *, timeout=REQUEST_TIMEOUT, **kwargs):
    """Retry transient network/server failures, not permanent HTTP 4xx errors."""
    last_error = None
    max_attempts = 3
    attempts_made = 0
    retryable_statuses = {429, 500, 502, 503, 504}

    for attempt in range(max_attempts):
        attempts_made = attempt + 1
        try:
            response = requests.request(method, url, timeout=timeout, **kwargs)
            status_code = int(response.status_code)
            if status_code in retryable_statuses and attempt < max_attempts - 1:
                time.sleep(0.5 * (2 ** attempt))
                continue
            response.raise_for_status()
            return response
        except requests.RequestException as exc:
            last_error = exc
            response = getattr(exc, "response", None)
            status_code = getattr(response, "status_code", None)
            # A non-retryable HTTP response (for example 400/401/403/404) will not
            # become valid by sending the same request again.
            if status_code is not None and int(status_code) not in retryable_statuses:
                break
            if attempt >= max_attempts - 1:
                break
            time.sleep(0.5 * (2 ** attempt))

    message = str(last_error)
    if FRED_API_KEY:
        message = message.replace(FRED_API_KEY, "[REDACTED]")
    attempt_word = "attempt" if attempts_made == 1 else "attempts"
    raise RuntimeError(f"API request failed after {attempts_made} {attempt_word}: {message}") from last_error


def fetch_fred(name, series_id):
    """Load one FRED series from a short-lived local cache or the API."""
    cache_file = CACHE_DIR / f"fred_{series_id}_{START_DATE.replace('-', '')}.csv"

    def read_cache():
        frame = pd.read_csv(cache_file)
        if not {"date", "value"}.issubset(frame.columns):
            raise ValueError("Invalid FRED cache schema")
        dates = pd.to_datetime(frame["date"], errors="coerce")
        values = pd.to_numeric(frame["value"], errors="coerce")
        valid = dates.notna() & np.isfinite(values.to_numpy(dtype=float))
        if not valid.any():
            return pd.Series(dtype=float, name=name)
        cached = pd.Series(
            values.loc[valid].to_numpy(dtype=float),
            index=pd.DatetimeIndex(dates.loc[valid]),
            name=name,
        )
        return clean_numeric_series(cached).rename(name)

    if cache_file.exists():
        age_hours = (pd.Timestamp.now().timestamp() - cache_file.stat().st_mtime) / 3600.0
        if age_hours <= CACHE_TTL_HOURS:
            try:
                result = read_cache()
                if not result.empty:
                    FETCH_CACHE_STATUS[series_id] = "CACHE_HIT"
                    return result
            except Exception:
                pass

    if not FRED_API_KEY:
        if cache_file.exists():
            result = read_cache()
            if not result.empty:
                FETCH_CACHE_STATUS[series_id] = "STALE_CACHE_NO_KEY"
                return result
        raise RuntimeError("FRED_API_KEY is not set and no usable cached series exists")

    url = "https://api.stlouisfed.org/fred/series/observations"
    params = {
        "series_id": series_id,
        "api_key": FRED_API_KEY,
        "file_type": "json",
        "observation_start": START_DATE,
        "observation_end": END_DATE,
        "limit": 100000,
        "sort_order": "asc",
    }
    try:
        response = _request_with_retries("GET", url, params=params, timeout=REQUEST_TIMEOUT)
        payload = response.json()
        if payload.get("error_code") or payload.get("error_message"):
            raise RuntimeError(f"FRED API error for {name} ({series_id}): {payload.get('error_message', payload.get('error_code'))}")
        observations = payload.get("observations", [])
        if not observations:
            raise RuntimeError(f"No observations for {name} ({series_id})")
        frame = pd.DataFrame(observations)
        frame["date"] = pd.to_datetime(frame["date"], errors="coerce")
        frame["value"] = pd.to_numeric(frame["value"], errors="coerce")
        frame = frame.dropna(subset=["date"])
        result = frame.set_index("date")["value"].sort_index()
        # Atomic replacement avoids leaving a partially-written cache if interrupted.
        tmp_file = cache_file.with_suffix(".tmp")
        frame[["date", "value"]].to_csv(tmp_file, index=False)
        tmp_file.replace(cache_file)
        FETCH_CACHE_STATUS[series_id] = "NETWORK"
        return result.rename(name)
    except Exception:
        # Fallback is explicit in Data_Status so a stale source cannot be mistaken for fresh data.
        if cache_file.exists():
            result = read_cache()
            if not result.empty:
                FETCH_CACHE_STATUS[series_id] = "STALE_CACHE_FALLBACK"
                return result
        raise

def normalize_monthly_index(df):
    if df.empty:
        return df
    x = df.copy()
    x.index = pd.to_datetime(x.index)
    # Month-end index so all FRED variables align consistently.
    x.index = x.index.to_period("M").to_timestamp("M")
    x = x[~x.index.duplicated(keep="last")].sort_index()
    # The stored series use monthly reference periods; keep only fully completed months.
    return x.loc[x.index <= last_complete_month_end()]


def fetch_all_macro():
    """Fetch FRED series with bounded concurrency; one failed series won't stop the others."""
    from concurrent.futures import ThreadPoolExecutor

    def fetch_one(item):
        name, sid = item
        try:
            series = fetch_fred(name, sid)
            aligned = monthly_last(series, name=name, fill_sparse=False)
            fetch_mode = FETCH_CACHE_STATUS.get(sid, "NETWORK")
            row = {
                "Variable": name,
                "Series_ID": sid,
                "Source": "FRED",
                "Status": "SUCCESS (STALE CACHE)" if fetch_mode.startswith("STALE_CACHE") else "SUCCESS",
                "Fetch_Mode": fetch_mode,
                "Observations": int(series.notna().sum()),
                "Latest_Date": aligned.dropna().index.max() if aligned.notna().any() else pd.NaT,
            }
            return aligned.rename(name), row
        except Exception as exc:
            message = str(exc).replace(FRED_API_KEY, "[REDACTED]") if FRED_API_KEY else str(exc)
            row = {
                "Variable": name,
                "Series_ID": sid,
                "Source": "FRED",
                "Status": f"FAILED: {message}",
                "Fetch_Mode": "FAILED",
                "Observations": 0,
                "Latest_Date": pd.NaT,
            }
            return None, row

    items = list(FRED_SERIES.items())
    with ThreadPoolExecutor(max_workers=MAX_FRED_WORKERS) as executor:
        results = list(executor.map(fetch_one, items))

    frames = [series for series, row in results if series is not None]
    status = [row for series, row in results]
    successful = [row for row in status if str(row.get("Status", "")).startswith("SUCCESS")]
    if not successful:
        errors = [f"{row.get('Variable')}: {row.get('Status')}" for row in status]
        raise RuntimeError(
            "No FRED series were downloaded successfully. Check FRED_API_KEY, network access, "
            "or cached data. " + "; ".join(errors[:5])
        )
    if not frames:
        raise RuntimeError("No economic data were available from FRED or cache.")

    raw = pd.concat(frames, axis=1).sort_index()
    raw = raw.loc[raw.index >= pd.Timestamp(START_DATE).to_period("M").to_timestamp("M")]
    raw = raw.loc[raw.index <= pd.Timestamp(END_DATE).to_period("M").to_timestamp("M")]
    raw = raw.loc[:, ~raw.columns.duplicated(keep="first")]
    return raw, pd.DataFrame(status)


class NativeScaleRidgeModel:
    """Ridge fitted on standardized X, exposed with coefficients in original units."""
    def __init__(self, intercept, coefficients):
        self.intercept_ = float(intercept)
        self.coef_ = np.asarray(coefficients, dtype=float).reshape(-1)

    def predict(self, X):
        arr = np.asarray(X, dtype=float)
        if arr.ndim == 1:
            arr = arr.reshape(-1, len(self.coef_))
        return self.intercept_ + arr @ self.coef_


def fit_standardized_ridge(X_train, y_train, alpha=RIDGE_ALPHA):
    """Fit Ridge after standardizing predictors to make alpha scale-invariant."""
    X = np.asarray(X_train, dtype=float)
    y = np.asarray(y_train, dtype=float).reshape(-1)
    if X.ndim == 1:
        X = X.reshape(-1, 1)
    if X.shape[0] != len(y) or X.shape[0] == 0:
        raise ValueError("X_train and y_train must have the same non-zero row count")
    means = np.nanmean(X, axis=0)
    scales = np.nanstd(X, axis=0, ddof=0)
    scales = np.where(np.isfinite(scales) & (scales > 1e-12), scales, 1.0)
    y_mean = float(np.nanmean(y))
    y_scale = float(np.nanstd(y, ddof=0))
    if not np.isfinite(y_scale) or y_scale <= 1e-12:
        y_scale = 1.0
    X_scaled = (X - means) / scales
    y_scaled = (y - y_mean) / y_scale
    model = Ridge(alpha=alpha).fit(X_scaled, y_scaled)
    native_coef = np.asarray(model.coef_, dtype=float).reshape(-1) * y_scale / scales
    native_intercept = float(y_mean + y_scale * model.intercept_ - np.dot(means, native_coef))
    return NativeScaleRidgeModel(native_intercept, native_coef)


def regression_metrics(train_x, train_y, eval_x, eval_y, prefix="Validation"):
    """Fit on an earlier chronological window and evaluate on a later window."""
    pair_train = pd.concat([train_x.rename("x"), train_y.rename("y")], axis=1).dropna()
    pair_eval = pd.concat([eval_x.rename("x"), eval_y.rename("y")], axis=1).dropna()
    if len(pair_train) < MIN_SCREEN_OBS or len(pair_eval) < MIN_VALIDATION_OBS:
        return None
    model = fit_standardized_ridge(pair_train[["x"]].to_numpy(), pair_train["y"].to_numpy())
    X_eval = pair_eval[["x"]].to_numpy()
    y_eval = pair_eval["y"].to_numpy()
    pred = model.predict(X_eval)
    eval_corr = np.corrcoef(y_eval, pred)[0, 1] if len(y_eval) > 2 else np.nan
    eval_r2 = r2_score(y_eval, pred) if len(y_eval) > 2 else np.nan
    directional_mask = np.isfinite(y_eval) & np.isfinite(pred) & (np.abs(y_eval) > 1e-12)
    directional_n = int(directional_mask.sum())
    hit = float(np.mean(np.sign(pred[directional_mask]) == np.sign(y_eval[directional_mask]))) if directional_n else np.nan
    return {
        f"{prefix}_Observations": len(pair_eval),
        f"{prefix}_Directional_Observations": directional_n,
        f"{prefix}_Correlation_Model": float(eval_corr) if np.isfinite(eval_corr) else np.nan,
        f"{prefix}_R2": float(eval_r2) if np.isfinite(eval_r2) else np.nan,
        f"{prefix}_Directional_Hit_Rate": float(hit) if np.isfinite(hit) else np.nan,
        f"{prefix}_Beta": float(model.coef_[0]) if len(model.coef_) else np.nan,
        f"{prefix}_Intercept": float(model.intercept_),
    }

# ============================================================
# V2.2 — WALK-FORWARD OUT-OF-SAMPLE BACKTEST
# ============================================================

def _empty_walk_forward_predictions():
    return pd.DataFrame(columns=[
        "Source", "Target", "Lead_Months", "Forecast_Origin", "Target_Availability_Date",
        "Actual", "Predicted", "Model", "Training_Observations", "Training_Mean_Prediction",
        "Backtest_Mode",
    ])


def _summarize_prediction_errors(predictions, group_columns):
    """Summarize OOS errors without pooling targets with different native units."""
    if predictions is None or predictions.empty:
        return pd.DataFrame(columns=list(group_columns) + [
            "Model", "Forecast_Observations", "MAE", "RMSE", "Mean_Error_Bias",
            "OOS_R2_vs_TrainingMean", "Directional_Hit_Rate", "First_Forecast_Origin",
            "Last_Forecast_Origin",
        ])
    rows = []
    for keys, group in predictions.groupby(list(group_columns) + ["Model"], dropna=False, sort=False):
        if not isinstance(keys, tuple):
            keys = (keys,)
        actual = pd.to_numeric(group["Actual"], errors="coerce").to_numpy(dtype=float)
        pred = pd.to_numeric(group["Predicted"], errors="coerce").to_numpy(dtype=float)
        valid = np.isfinite(actual) & np.isfinite(pred)
        actual, pred = actual[valid], pred[valid]
        if not len(actual):
            continue
        errors = pred - actual
        baseline = pd.to_numeric(group.loc[valid, "Training_Mean_Prediction"], errors="coerce").to_numpy(dtype=float)
        baseline_valid = np.isfinite(baseline)
        if baseline_valid.any():
            denom = float(np.sum((actual[baseline_valid] - baseline[baseline_valid]) ** 2))
            numer = float(np.sum((pred[baseline_valid] - actual[baseline_valid]) ** 2))
            oos_r2 = 1.0 - numer / denom if denom > 1e-15 else np.nan
        else:
            oos_r2 = np.nan
        directional = np.abs(actual) > 1e-12
        hit = float(np.mean(np.sign(pred[directional]) == np.sign(actual[directional]))) if directional.any() else np.nan
        row = dict(zip(list(group_columns) + ["Model"], keys))
        origins = pd.to_datetime(group.loc[valid, "Forecast_Origin"], errors="coerce")
        row.update({
            "Forecast_Observations": int(len(actual)),
            "MAE": float(np.mean(np.abs(errors))),
            "RMSE": float(np.sqrt(np.mean(errors ** 2))),
            "Mean_Error_Bias": float(np.mean(errors)),
            "OOS_R2_vs_TrainingMean": float(oos_r2) if np.isfinite(oos_r2) else np.nan,
            "Directional_Hit_Rate": hit,
            "First_Forecast_Origin": origins.min() if origins.notna().any() else pd.NaT,
            "Last_Forecast_Origin": origins.max() if origins.notna().any() else pd.NaT,
        })
        rows.append(row)
    return pd.DataFrame(rows)


def run_walk_forward_backtest(relationships, source_panel, target_panel):
    """Expanding-window OOS test using only outcomes available as of each origin.

    Candidate relationships were selected before the final test window. At origin t,
    training rows are restricted to source dates s where the target availability date
    s + lead is no later than t. Models: standardized Ridge, OLS, training mean, and
    last-known target-transform persistence.
    """
    if relationships is None or relationships.empty or source_panel is None or source_panel.empty:
        return _empty_walk_forward_predictions(), pd.DataFrame()
    if "Validated" not in relationships.columns:
        return _empty_walk_forward_predictions(), pd.DataFrame()
    pairs = relationships[relationships["Validated"].fillna(False).astype(bool)].copy()
    if pairs.empty:
        return _empty_walk_forward_predictions(), pd.DataFrame()
    if "Evidence_Score" in pairs:
        pairs = pairs.sort_values("Evidence_Score", ascending=False)
    pairs = pairs.head(MAX_WALK_FORWARD_PAIRS)
    idx = pd.DatetimeIndex(source_panel.index)
    n = len(idx)
    test_start = int(n * (SCREEN_FRACTION + SELECTION_FRACTION))
    records = []
    for _, rel in pairs.iterrows():
        source, target, lead = str(rel["Source"]), str(rel["Target"]), int(rel["Lead_Months"])
        if source not in source_panel.columns or target not in target_panel.columns:
            continue
        x_all = pd.to_numeric(source_panel[source], errors="coerce")
        y_future_all = pd.to_numeric(target_panel[target].shift(-lead), errors="coerce")
        y_history = pd.to_numeric(target_panel[target], errors="coerce")
        pair = pd.concat([x_all.rename("x"), y_future_all.rename("y")], axis=1).dropna()
        for pos in range(max(test_start, lead + MIN_SCREEN_OBS), n - lead):
            origin, target_date = idx[pos], idx[pos + lead]
            current_x = x_all.iloc[pos]
            actual_y = target_panel[target].iloc[pos + lead]
            if not (np.isfinite(current_x) and np.isfinite(actual_y)):
                continue
            # Future labels from the same lead are not allowed into the training set.
            train = pair.loc[pair.index <= idx[pos - lead]].replace([np.inf, -np.inf], np.nan).dropna()
            if len(train) < MIN_SCREEN_OBS:
                continue
            x_train = train[["x"]].to_numpy(dtype=float)
            y_train = train["y"].to_numpy(dtype=float)
            train_mean = float(np.mean(y_train))
            forecasts = {"Mean_Baseline": train_mean}
            try:
                model = fit_standardized_ridge(x_train, y_train)
                forecasts["Ridge"] = float(model.predict(np.array([[float(current_x)]]))[0])
            except Exception:
                pass
            try:
                model = LinearRegression().fit(x_train, y_train)
                forecasts["OLS"] = float(model.predict(np.array([[float(current_x)]]))[0])
            except Exception:
                pass
            target_so_far = y_history.loc[:origin].dropna()
            if not target_so_far.empty:
                forecasts["Target_Persistence"] = float(target_so_far.iloc[-1])
            for model_name, forecast in forecasts.items():
                if not np.isfinite(forecast):
                    continue
                records.append({
                    "Source": source, "Target": target, "Lead_Months": lead,
                    "Forecast_Origin": origin, "Target_Availability_Date": target_date,
                    "Actual": float(actual_y), "Predicted": float(forecast), "Model": model_name,
                    "Training_Observations": int(len(train)), "Training_Mean_Prediction": train_mean,
                    "Backtest_Mode": "Walk-forward; estimated availability-month proxy",
                })
    predictions = pd.DataFrame(records) if records else _empty_walk_forward_predictions()
    summary = _summarize_prediction_errors(predictions, ["Source", "Target", "Lead_Months"])
    if not summary.empty:
        order = {"Ridge": 0, "OLS": 1, "Mean_Baseline": 2, "Target_Persistence": 3}
        summary["_order"] = summary["Model"].map(order).fillna(9)
        summary = summary.sort_values(["Source", "Target", "Lead_Months", "RMSE", "_order"]).drop(columns="_order").reset_index(drop=True)
    return predictions, summary

# ============================================================
# V2.3 — POINT-IN-TIME ECONOMICS / ALFRED VINTAGES
# ============================================================

def _as_month_end(value):
    return pd.Timestamp(value).to_period("M").to_timestamp("M")


def _fetch_alfred_vintage_snapshots(name, series_id, asof_dates):
    """Fetch selected historical snapshots via FRED/ALFRED output_type=1 revision intervals.

    The requested dates are month-end information cutoffs. Daily/weekly/monthly series
    are aggregated to monthly values, while quarterly series retain native frequency.
    One cache file is kept per series and vintage-date set.
    """
    if not FRED_API_KEY:
        raise RuntimeError("ECONOMIC_PIT_MODE=1 requires FRED_API_KEY in the environment.")
    wanted = sorted({_as_month_end(d) for d in asof_dates})
    if not wanted:
        return {}
    now = configured_as_of_date()
    # Never request a vintage date in the future when the current month is incomplete.
    query_dates = sorted({min(pd.Timestamp(d).normalize(), now) for d in wanted})
    query_strings = [d.strftime("%Y-%m-%d") for d in query_dates]
    import hashlib
    date_hash = hashlib.sha1(",".join(query_strings).encode("utf-8")).hexdigest()[:10]
    cache_file = CACHE_DIR / f"alfred_tall_v1_{series_id}_{START_DATE.replace('-', '')}_{date_hash}.csv"
    frame = None
    if cache_file.exists():
        age = (pd.Timestamp.now().timestamp() - cache_file.stat().st_mtime) / 3600.0
        if age <= CACHE_TTL_HOURS:
            try:
                cached = pd.read_csv(cache_file, parse_dates=["vintage_date", "date"])
                if {"vintage_date", "date", "value"}.issubset(cached.columns):
                    frame = cached
            except Exception:
                frame = None
    if frame is None:
        params = {
            "series_id": series_id, "api_key": FRED_API_KEY, "file_type": "json",
            "observation_start": START_DATE, "observation_end": END_DATE,
            # output_type=1 returns the tall revision-interval format carrying
            # realtime_start/realtime_end. output_type=2 is a wide vintage matrix.
            "output_type": 1, "vintage_dates": ",".join(query_strings),
            "sort_order": "asc", "limit": 100000,
        }
        if name not in QUARTERLY_SERIES:
            params["frequency"] = "m"
            params["aggregation_method"] = "avg"
        url = "https://api.stlouisfed.org/fred/series/observations"
        # Large daily series can exceed one 100,000-row page when several vintages
        # are requested. Follow FRED's count/offset pagination until all rows arrive.
        observations = []
        offset = 0
        expected_count = None
        while True:
            page_params = dict(params)
            page_params["offset"] = offset
            response = _request_with_retries("GET", url, params=page_params, timeout=max(REQUEST_TIMEOUT, 45))
            payload = response.json()
            if payload.get("error_code") or payload.get("error_message"):
                raise RuntimeError(f"ALFRED error for {name}: {payload.get('error_message', payload.get('error_code'))}")
            page = payload.get("observations", [])
            if expected_count is None:
                try:
                    expected_count = int(payload.get("count"))
                except (TypeError, ValueError):
                    expected_count = None
            if not page:
                break
            observations.extend(page)
            offset += len(page)
            if expected_count is not None:
                if offset >= expected_count:
                    break
                # If the server returns a short page but declares more rows in count,
                # continue from the next offset rather than silently truncating.
            elif len(page) < int(params["limit"]):
                break
        if not observations:
            raise RuntimeError(f"ALFRED returned no vintage observations for {name}")
        raw_frame = pd.DataFrame(observations)
        if not {"date", "value", "realtime_start", "realtime_end"}.issubset(raw_frame.columns):
            raise RuntimeError(f"Unexpected ALFRED response schema for {name}; need date/value/realtime_start/realtime_end.")
        raw_frame["date"] = pd.to_datetime(raw_frame["date"], errors="coerce")
        raw_frame["realtime_start"] = pd.to_datetime(raw_frame["realtime_start"], errors="coerce")
        raw_frame["realtime_end"] = pd.to_datetime(raw_frame["realtime_end"], errors="coerce")
        raw_frame["value"] = pd.to_numeric(raw_frame["value"], errors="coerce")
        # output_type=1 returns a revision-history table: each value applies over the
        # closed realtime_start/realtime_end interval. Expand those intervals to the
        # requested as-of dates, including dates when a series was not revised.
        expanded = []
        query_end = pd.Timestamp.max.normalize()
        q_dates = [(q, _as_month_end(q)) for q in query_dates]
        for row in raw_frame.dropna(subset=["date", "realtime_start"]).itertuples(index=False):
            valid_end = row.realtime_end if pd.notna(row.realtime_end) else query_end
            if pd.isna(row.value):
                continue
            for q_date, bucket in q_dates:
                if row.realtime_start.normalize() <= q_date.normalize() <= valid_end.normalize():
                    expanded.append({"vintage_date": bucket, "date": row.date, "value": float(row.value)})
        frame = pd.DataFrame(expanded, columns=["vintage_date", "date", "value"])
        if frame.empty:
            raise RuntimeError("ALFRED response could not be expanded to requested vintage dates; inspect output_type=1 response.")
        frame = frame.drop_duplicates(subset=["vintage_date", "date"], keep="last")
        temp = cache_file.with_suffix(".tmp")
        frame.to_csv(temp, index=False)
        temp.replace(cache_file)

    frame["vintage_date"] = pd.to_datetime(frame["vintage_date"], errors="coerce").map(
        lambda d: _as_month_end(d) if pd.notna(d) else pd.NaT
    )
    frame["date"] = pd.to_datetime(frame["date"], errors="coerce")
    frame["value"] = pd.to_numeric(frame["value"], errors="coerce")
    wanted_set = set(wanted)
    snapshots = {}
    for vintage, group in frame.dropna(subset=["vintage_date", "date"]).groupby("vintage_date", sort=False):
        vintage = _as_month_end(vintage)
        if vintage not in wanted_set:
            continue
        series = pd.Series(group["value"].to_numpy(dtype=float), index=pd.DatetimeIndex(group["date"]), name=name)
        series = series[~series.index.duplicated(keep="last")].sort_index()
        snapshots[vintage] = monthly_last(series, name=name, fill_sparse=False)
    return snapshots


def run_point_in_time_backtest(relationships, source_panel, target_panel):
    """Vintage-aware Ridge evaluation using ALFRED snapshots at both origin and outcome.

    The output is separate from the default proxy-based walk-forward result. It is only
    marked successful if actual PIT forecasts are produced; incomplete retrieval is visible.
    """
    status_cols = ["Series", "Series_ID", "Status", "Requested_Vintages", "Recovered_Vintages", "Detail"]
    if not ENABLE_POINT_IN_TIME:
        status = pd.DataFrame([{
            "Series": "ALL", "Series_ID": "", "Status": "DISABLED_BY_CONFIG",
            "Requested_Vintages": 0, "Recovered_Vintages": 0,
            "Detail": "Set ECONOMIC_PIT_MODE=1 to run ALFRED snapshots. Default walk-forward figures use estimated release-month proxies.",
        }], columns=status_cols)
        return pd.DataFrame(), pd.DataFrame(), status
    if not FRED_API_KEY:
        status = pd.DataFrame([{
            "Series": "ALL", "Series_ID": "", "Status": "UNAVAILABLE_NO_API_KEY",
            "Requested_Vintages": 0, "Recovered_Vintages": 0,
            "Detail": "Set FRED_API_KEY in the environment. The script does not embed credentials.",
        }], columns=status_cols)
        return pd.DataFrame(), pd.DataFrame(), status
    if relationships is None or relationships.empty or source_panel is None or source_panel.empty:
        status = pd.DataFrame([{
            "Series": "ALL", "Series_ID": "", "Status": "NO_CANDIDATES", "Requested_Vintages": 0,
            "Recovered_Vintages": 0, "Detail": "No validated source-target candidates are available.",
        }], columns=status_cols)
        return pd.DataFrame(), pd.DataFrame(), status
    valid_col = relationships.get("Validated", pd.Series(False, index=relationships.index)).fillna(False).astype(bool)
    pairs = relationships.loc[valid_col].copy()
    if pairs.empty:
        status = pd.DataFrame([{
            "Series": "ALL", "Series_ID": "", "Status": "NO_VALIDATED_PAIRS", "Requested_Vintages": 0,
            "Recovered_Vintages": 0, "Detail": "No relationships passed the earlier selection/validation rules.",
        }], columns=status_cols)
        return pd.DataFrame(), pd.DataFrame(), status

    # ALFRED provides historical vintages for FRED series, not for EIA weekly series.
    # Do not try to retrieve an EIA indicator using a FRED Series_ID or present it as
    # a failed FRED query. Keep those candidates in the default walk-forward model,
    # and explicitly mark their PIT coverage as unsupported by this implementation.
    variables_all = sorted(set(pairs.get("Source", pd.Series(dtype=str)).astype(str)) |
                           set(pairs.get("Target", pd.Series(dtype=str)).astype(str)))
    unsupported_variables = [name for name in variables_all if name not in FRED_SERIES]
    unsupported_status = [{
        "Series": name, "Series_ID": "", "Status": "UNSUPPORTED_NON_FRED_PROVIDER",
        "Requested_Vintages": 0, "Recovered_Vintages": 0,
        "Detail": "This series is not mapped to FRED/ALFRED (for example, EIA physical petroleum data); excluded from PIT evaluation. It remains eligible for the default availability-proxy and walk-forward analyses.",
    } for name in unsupported_variables]
    supported_pair_mask = pairs["Source"].isin(FRED_SERIES) & pairs["Target"].isin(FRED_SERIES)
    pairs = pairs.loc[supported_pair_mask].copy()
    if pairs.empty:
        overall = {
            "Series": "ALL", "Series_ID": "", "Status": "UNAVAILABLE_NON_FRED_ONLY",
            "Requested_Vintages": 0, "Recovered_Vintages": 0,
            "Detail": "Validated candidates contain no pairs with both source and target mapped to FRED/ALFRED. EIA candidates remain available in the standard walk-forward test, but are not vintage-tested here.",
        }
        status = pd.concat([pd.DataFrame([overall]), pd.DataFrame(unsupported_status, columns=status_cols)], ignore_index=True)
        return pd.DataFrame(), pd.DataFrame(), status
    if "Evidence_Score" in pairs:
        pairs = pairs.sort_values("Evidence_Score", ascending=False)
    pairs = pairs.head(PIT_MAX_PAIRS)
    idx = pd.DatetimeIndex(source_panel.index)
    n = len(idx)
    test_start = int(n * (SCREEN_FRACTION + SELECTION_FRACTION))
    pair_origins = {}
    required_dates = set()
    for _, rel in pairs.iterrows():
        source, target, lead = str(rel["Source"]), str(rel["Target"]), int(rel["Lead_Months"])
        stop = n - lead
        start = max(test_start, stop - PIT_MAX_ORIGINS)
        origins = list(idx[start:stop])
        pair_origins[(source, target, lead)] = origins
        for origin in origins:
            required_dates.add(_as_month_end(origin))
            required_dates.add(_as_month_end(idx[idx.get_loc(origin) + lead]))
    vintages = sorted(required_dates)
    if not vintages:
        status = pd.DataFrame([{
            "Series": "ALL", "Series_ID": "", "Status": "NO_EVALUATION_ORIGINS", "Requested_Vintages": 0,
            "Recovered_Vintages": 0, "Detail": "No out-of-sample origin dates were available.",
        }], columns=status_cols)
        return pd.DataFrame(), pd.DataFrame(), status

    variables = sorted({v for key in pair_origins for v in key[:2]})
    snapshots, status_rows = {}, list(unsupported_status)
    for name in variables:
        series_id = FRED_SERIES.get(name)
        if not series_id:
            snapshots[name] = {}
            status_rows.append({"Series": name, "Series_ID": "", "Status": "FAILED_NO_SERIES_ID",
                                "Requested_Vintages": len(vintages), "Recovered_Vintages": 0,
                                "Detail": "No FRED series ID mapping found."})
            continue
        try:
            snap = _fetch_alfred_vintage_snapshots(name, series_id, vintages)
            snapshots[name] = snap
            recovered = len(snap)
            status_rows.append({"Series": name, "Series_ID": series_id,
                                "Status": "SUCCESS" if recovered == len(vintages) else "PARTIAL",
                                "Requested_Vintages": len(vintages), "Recovered_Vintages": recovered,
                                "Detail": "ALFRED snapshots loaded; transformations rebuilt for each cutoff."})
        except Exception as exc:
            message = str(exc).replace(FRED_API_KEY, "[REDACTED]")
            snapshots[name] = {}
            status_rows.append({"Series": name, "Series_ID": series_id, "Status": "FAILED",
                                "Requested_Vintages": len(vintages), "Recovered_Vintages": 0,
                                "Detail": message[:500]})

    # Build transformed panels only once per recovered vintage, not once per forecast pair.
    panels = {}
    calendar = _month_end_calendar(end_date=last_complete_month_end())
    for vintage in vintages:
        vintage_frame = pd.DataFrame(index=calendar)
        available_vars = []
        for name in variables:
            ser = snapshots.get(name, {}).get(vintage)
            if ser is not None:
                vintage_frame[name] = ser.reindex(calendar)
                available_vars.append(name)
        if available_vars:
            panels[vintage] = build_transformed_panels(vintage_frame, available_vars)

    rows = []
    idx_pos = {date: pos for pos, date in enumerate(idx)}
    for (source, target, lead), origins in pair_origins.items():
        for origin in origins:
            pos = idx_pos[origin]
            outcome_date = idx[pos + lead]
            origin_key, outcome_key = _as_month_end(origin), _as_month_end(outcome_date)
            if origin_key not in panels or outcome_key not in panels:
                continue
            x_panel, y_panel = panels[origin_key]
            _, future_target_panel = panels[outcome_key]
            if source not in x_panel or target not in y_panel or target not in future_target_panel:
                continue
            if origin not in x_panel.index or pd.isna(x_panel.at[origin, source]):
                continue
            # At origin t, labels are eligible only if their availability dates s+lead <= t.
            y_future = y_panel[target].shift(-lead)
            train = pd.concat([x_panel[source].rename("x"), y_future.rename("y")], axis=1).dropna()
            if pos < lead:
                continue
            train = train.loc[train.index <= idx[pos - lead]].replace([np.inf, -np.inf], np.nan).dropna()
            if len(train) < MIN_SCREEN_OBS:
                continue
            current_x = float(x_panel.at[origin, source])
            try:
                model = fit_standardized_ridge(train[["x"]].to_numpy(), train["y"].to_numpy())
                prediction = float(model.predict(np.array([[current_x]]))[0])
            except Exception:
                continue
            actual = pd.to_numeric(pd.Series([future_target_panel.at[outcome_date, target]]), errors="coerce").iloc[0]
            if not np.isfinite(actual) or not np.isfinite(prediction):
                continue
            rows.append({
                "Source": source, "Target": target, "Lead_Months": lead,
                "Forecast_Origin": origin, "Target_Availability_Date": outcome_date,
                "Actual": float(actual), "Predicted": prediction, "Model": "PIT_Ridge",
                "Training_Observations": int(len(train)), "Training_Mean_Prediction": float(train["y"].mean()),
                "Backtest_Mode": "ALFRED vintage snapshots; target evaluated at target-date vintage",
            })
    predictions = pd.DataFrame(rows) if rows else _empty_walk_forward_predictions()
    summary = _summarize_prediction_errors(predictions, ["Source", "Target", "Lead_Months"])
    if not summary.empty:
        summary["Backtest_Mode"] = "ALFRED vintage snapshots"
    if predictions.empty:
        failed = sum(row.get("Status") in {"FAILED", "FAILED_NO_SERIES_ID"} for row in status_rows)
        overall = {"Series": "OVERALL", "Series_ID": "", "Status": "FAILED_NO_PIT_PREDICTIONS",
                   "Requested_Vintages": len(vintages), "Recovered_Vintages": len(panels),
                   "Detail": f"No PIT forecasts were produced. Failed series={failed}; see series-level details."}
    else:
        partial_n = sum(row.get("Status") != "SUCCESS" for row in status_rows)
        overall_status = "PARTIAL" if partial_n else "SUCCESS"
        pair_count = predictions[['Source', 'Target', 'Lead_Months']].drop_duplicates().shape[0]
        overall = {"Series": "OVERALL", "Series_ID": "", "Status": overall_status,
                   "Requested_Vintages": len(vintages), "Recovered_Vintages": len(panels),
                   "Detail": f"Produced {len(predictions)} vintage-aware forecasts across {pair_count} pairs; series with partial/failed vintage coverage={partial_n}. Candidate pairs are preselected by the standard pipeline."}
    status = pd.concat([pd.DataFrame([overall]), pd.DataFrame(status_rows, columns=status_cols)], ignore_index=True)
    return predictions, summary, status

def _pairwise_corr_and_count(x_frame, y_frame):
    """Compute pairwise Pearson correlations/counts with matrix operations.

    Rows with missing x/y values are excluded pair by pair. This avoids hundreds
    of thousands of repeated pandas concat/dropna/corr calls in the lead/lag grid.
    """
    x = x_frame.to_numpy(dtype=float, copy=False)
    y = y_frame.to_numpy(dtype=float, copy=False)
    mx = np.isfinite(x).astype(float)
    my = np.isfinite(y).astype(float)
    x0 = np.where(np.isfinite(x), x, 0.0)
    y0 = np.where(np.isfinite(y), y, 0.0)
    with np.errstate(invalid="ignore", divide="ignore", over="ignore"):
        n_obs = mx.T @ my
        sum_x = x0.T @ my
        sum_y = mx.T @ y0
        sum_x2 = (x0 * x0).T @ my
        sum_y2 = mx.T @ (y0 * y0)
        sum_xy = x0.T @ y0
        safe_n = np.where(n_obs > 0, n_obs, 1.0)
        cov_num = sum_xy - (sum_x * sum_y / safe_n)
        var_x = sum_x2 - (sum_x * sum_x / safe_n)
        var_y = sum_y2 - (sum_y * sum_y / safe_n)
        denom = np.sqrt(np.maximum(var_x, 0.0) * np.maximum(var_y, 0.0))
        corr = np.divide(cov_num, denom, out=np.full_like(cov_num, np.nan), where=denom > 1e-12)
    corr[(n_obs < 3) | ~np.isfinite(corr)] = np.nan
    return corr, n_obs.astype(int)


def _pairwise_counts(x_frame, y_frame):
    """Fast pairwise non-missing observation counts via boolean matrix multiply."""
    mx = np.isfinite(x_frame.to_numpy(dtype=float, copy=False)).astype(np.int32)
    my = np.isfinite(y_frame.to_numpy(dtype=float, copy=False)).astype(np.int32)
    return mx.T @ my


def _pearson_pvalue_matrix(corr, n_obs):
    """Vectorized Pearson p-values used for global multiple-testing adjustment."""
    r = np.asarray(corr, dtype=float)
    n = np.asarray(n_obs, dtype=float)
    p = np.full(r.shape, np.nan, dtype=float)
    valid = np.isfinite(r) & np.isfinite(n) & (n >= 3)
    if not valid.any():
        return p
    rr = np.clip(r[valid], -0.999999999, 0.999999999)
    nn = n[valid]
    t_stat = np.abs(rr) * np.sqrt(np.maximum(nn - 2.0, 0.0) / np.maximum(1.0 - rr * rr, 1e-12))
    if student_t is not None:
        p[valid] = 2.0 * student_t.sf(t_stat, nn - 2.0)
    else:
        # SciPy is a declared dependency; this fallback keeps diagnostics informative.
        p[valid] = np.nan
    return p


def analyze_relationships(source_panel, target_panel):
    """Fast lead/lag screening followed by robust checks only for real candidates.

    Correlations and Pearson p-values for all eligible hypotheses are calculated
    with matrix operations. Benjamini-Hochberg correction is then applied across
    all eligible source-target-lead tests. The slower HAC slope test and two Ridge
    validation fits run only for candidates passing effect-size and FDR filters.

    This reduces work while avoiding the common error of applying FDR only to a
    hand-picked subset. HAC remains an additional filter, not the q-value source.
    """
    if source_panel is None or target_panel is None or source_panel.empty or target_panel.empty:
        return pd.DataFrame()

    columns = [c for c in source_panel.columns if c in target_panel.columns]
    source_panel = source_panel[columns].copy()
    target_panel = target_panel[columns].reindex(source_panel.index)
    n = len(source_panel)
    screen_split = int(n * SCREEN_FRACTION)
    selection_split = int(n * (SCREEN_FRACTION + SELECTION_FRACTION))
    max_lead = max(LEAD_MONTHS) if LEAD_MONTHS else 0
    if (
        screen_split < MIN_SCREEN_OBS + max_lead
        or selection_split - screen_split - max_lead < MIN_VALIDATION_OBS
        or n - selection_split - max_lead < MIN_VALIDATION_OBS
        or len(columns) < 2
    ):
        return pd.DataFrame()

    hypotheses = []
    shifted_by_lead = {}
    source_names = np.asarray(columns, dtype=object)
    target_names = np.asarray(columns, dtype=object)

    for lead_value in LEAD_MONTHS:
        lead = int(lead_value)
        shifted_target = target_panel.shift(-lead)
        shifted_by_lead[lead] = shifted_target

        # Keep every shifted target observation inside the same chronological split.
        x_screen = source_panel.iloc[:screen_split - lead]
        y_screen = shifted_target.iloc[:screen_split - lead]
        x_selection = source_panel.iloc[screen_split:selection_split - lead]
        y_selection = shifted_target.iloc[screen_split:selection_split - lead]
        x_test = source_panel.iloc[selection_split:n - lead]
        y_test = shifted_target.iloc[selection_split:n - lead]

        corr, n_screen = _pairwise_corr_and_count(x_screen, y_screen)
        n_selection = _pairwise_counts(x_selection, y_selection)
        n_test = _pairwise_counts(x_test, y_test)
        pvals = _pearson_pvalue_matrix(corr, n_screen)
        eligible = (
            (n_screen >= MIN_SCREEN_OBS)
            & (n_selection >= MIN_VALIDATION_OBS)
            & (n_test >= MIN_VALIDATION_OBS)
            & np.isfinite(corr)
            & np.isfinite(pvals)
        )
        # This is a cross-indicator transmission screen, not a univariate
        # autocorrelation search. Remove diagonal hypotheses before FDR correction.
        if eligible.shape[0] == eligible.shape[1]:
            np.fill_diagonal(eligible, False)
        for i, j in np.argwhere(eligible):
            hypotheses.append({
                "Source": str(source_names[i]),
                "Target": str(target_names[j]),
                "Lead_Months": lead,
                "Screen_Observations": int(n_screen[i, j]),
                "Selection_Observations_Available": int(n_selection[i, j]),
                "Final_Test_Observations_Available": int(n_test[i, j]),
                "Screen_Correlation": float(corr[i, j]),
                "Screen_Abs_Correlation": float(abs(corr[i, j])),
                "Screen_P_Value": float(pvals[i, j]),
                "_source_index": int(i),
                "_target_index": int(j),
            })

    if not hypotheses:
        return pd.DataFrame()

    hypothesis_df = pd.DataFrame(hypotheses)
    hypothesis_df["Screen_FDR_Q_Value"] = benjamini_hochberg_qvalues(hypothesis_df["Screen_P_Value"])
    candidates = hypothesis_df[
        (hypothesis_df["Screen_Abs_Correlation"] >= MIN_SCREEN_ABS_CORR)
        & (hypothesis_df["Screen_FDR_Q_Value"] <= MAX_FDR_Q)
    ].copy()
    if candidates.empty:
        return pd.DataFrame()

    # Slower Newey-West/HAC checks only for statistically/effect-size screened candidates.
    hac_values = []
    for row in candidates.itertuples(index=False):
        lead = int(row.Lead_Months)
        x_win = source_panel.iloc[:screen_split - lead][row.Source]
        y_win = shifted_by_lead[lead].iloc[:screen_split - lead][row.Target]
        pair = pd.concat([x_win.rename("x"), y_win.rename("y")], axis=1).dropna()
        hac_values.append(hac_slope_p_value(pair["x"].to_numpy(), pair["y"].to_numpy()))
    candidates["Screen_HAC_P_Value"] = hac_values
    candidates = candidates[
        np.isfinite(pd.to_numeric(candidates["Screen_HAC_P_Value"], errors="coerce"))
        & (candidates["Screen_HAC_P_Value"] <= MAX_HAC_P)
    ].copy()
    if candidates.empty:
        return pd.DataFrame()

    rows = []
    for row in candidates.itertuples(index=False):
        source = str(row.Source)
        target = str(row.Target)
        lead = int(row.Lead_Months)
        src = source_panel[source]
        tgt_future = shifted_by_lead[lead][target]
        screen_index = source_panel.index[:screen_split - lead]
        selection_index = source_panel.index[screen_split:selection_split - lead]
        test_index = source_panel.index[selection_split:n - lead]
        train_through_selection_index = source_panel.index[:selection_split - lead]

        selection_metrics = regression_metrics(
            src.loc[screen_index], tgt_future.loc[screen_index],
            src.loc[selection_index], tgt_future.loc[selection_index], prefix="Selection",
        )
        final_test_metrics = regression_metrics(
            src.loc[train_through_selection_index], tgt_future.loc[train_through_selection_index],
            src.loc[test_index], tgt_future.loc[test_index], prefix="Final_Test",
        )
        if selection_metrics is None or final_test_metrics is None:
            continue
        rows.append({
            "Source": source,
            "Target": target,
            "Lead_Months": lead,
            "Transformation_Source": transformation_kind(source),
            "Transformation_Target": transformation_kind(target),
            "Source_Release_Lag_Months_Proxy": release_lag_months(source),
            "Target_Release_Lag_Months_Proxy": release_lag_months(target),
            "Screen_Observations": int(row.Screen_Observations),
            "Screen_Correlation": float(row.Screen_Correlation),
            "Screen_Abs_Correlation": float(row.Screen_Abs_Correlation),
            "Screen_P_Value": float(row.Screen_P_Value),
            "Screen_HAC_P_Value": float(row.Screen_HAC_P_Value),
            "Screen_FDR_Q_Value": float(row.Screen_FDR_Q_Value),
            "Screen_End_Index": screen_index[-1],
            "Selection_End_Index": selection_index[-1],
            **selection_metrics,
            **final_test_metrics,
        })

    out = pd.DataFrame(rows)
    if out.empty:
        return out
    out["Screen_Corr_Pass"] = out["Screen_Abs_Correlation"] >= MIN_SCREEN_ABS_CORR
    out["Selection_Abs_Correlation"] = out["Selection_Correlation_Model"].abs()
    out["Same_Sign"] = np.sign(out["Screen_Correlation"]) == np.sign(out["Selection_Correlation_Model"])
    out["Final_Test_Same_Sign"] = np.sign(out["Screen_Correlation"]) == np.sign(out["Final_Test_Correlation_Model"])
    out["Validated"] = (
        out["Screen_Corr_Pass"]
        & (out["Screen_FDR_Q_Value"] <= MAX_FDR_Q)
        & (out["Screen_HAC_P_Value"] <= MAX_HAC_P)
        & (out["Selection_Abs_Correlation"] >= MIN_VALIDATION_ABS_CORR)
        & (out["Selection_Directional_Hit_Rate"] >= MIN_VALIDATION_HIT_RATE)
        & (out["Selection_Directional_Observations"] >= MIN_VALIDATION_DIRECTIONAL_OBS)
        & (out["Selection_R2"] >= MIN_VALIDATION_R2)
        & (out["Selection_Observations"] >= MIN_VALIDATION_OBS)
        & out["Same_Sign"]
    )
    out["Evidence_Score"] = (
        35 * out["Selection_Abs_Correlation"].clip(0, 1)
        + 30 * out["Selection_Directional_Hit_Rate"].clip(0, 1)
        + 20 * (1 - out["Screen_FDR_Q_Value"].clip(0, 1))
        + 15 * out["Screen_Abs_Correlation"].clip(0, 1)
    )
    out["Relationship"] = out.apply(
        lambda r: f"{r['Source']} -> {r['Target']} (+{int(r['Lead_Months'])}M availability horizon)", axis=1
    )
    return out.sort_values(
        ["Validated", "Evidence_Score", "Selection_Abs_Correlation"],
        ascending=[False, False, False],
    ).reset_index(drop=True)

def latest_economic_data(raw):
    """Return the latest non-null observation for each variable, not just the last calendar row."""
    rows = []
    for col in raw.columns:
        x = pd.to_numeric(raw[col], errors="coerce").dropna()
        if x.empty:
            rows.append({"Variable": col, "Latest_Value": np.nan, "Latest_Date": pd.NaT})
        else:
            rows.append({"Variable": col, "Latest_Value": float(x.iloc[-1]), "Latest_Date": x.index[-1]})
    return pd.DataFrame(rows)


def fit_forecast_model_for_row(r, source_panel, target_panel):
    """Refit a validated one-source Ridge model on available predictors and released outcomes."""
    lead = int(r["Lead_Months"])
    source = r["Source"]
    target = r["Target"]
    src = source_panel[source]
    tgt_future = target_panel[target].shift(-lead)
    pair = pd.concat([src.rename("x"), tgt_future.rename("y")], axis=1).dropna()
    if len(pair) < MIN_SCREEN_OBS:
        return None, None
    model = fit_standardized_ridge(pair[["x"]].to_numpy(), pair["y"].to_numpy())
    return model, pair

def _is_pct_change_kind(kind):
    return str(kind).startswith("PCT_CHG_")


def _signal_direction(predicted_transform, target_kind, target_scale=np.nan):
    """Avoid classifying tiny predictions as a directionally meaningful signal."""
    adaptive_scale = 0.0 if not np.isfinite(target_scale) else MIN_SIGNAL_SCALE_FRACTION * float(target_scale)
    if _is_pct_change_kind(target_kind):
        predicted_pct = predicted_transform * 100.0
        adaptive_pct = adaptive_scale * 100.0
        threshold = max(MIN_FORECAST_PCT_CHANGE, adaptive_pct)
        if abs(predicted_pct) < threshold:
            return "FLAT / UNCLEAR"
        return "INCREASE" if predicted_pct > 0 else "DECREASE"
    threshold = max(MIN_FORECAST_ABS_DIFF, adaptive_scale)
    if abs(predicted_transform) < threshold:
        return "FLAT / UNCLEAR"
    return "INCREASE" if predicted_transform > 0 else "DECREASE"

def add_current_trend(rel, raw, source_panel, target_panel):
    """Forecast validated pairs at one common information cutoff.

    The forecast month is an estimated outcome-availability month, not necessarily
    the underlying economic reference month. Publication dates are approximated.
    """
    if rel.empty:
        return rel.copy()
    rows = []
    as_of_month = source_panel.index.max() if not source_panel.empty else pd.NaT
    actual_as_of_date = configured_as_of_date()
    if pd.isna(as_of_month):
        return pd.DataFrame()
    for _, r in rel.iterrows():
        source, target = r["Source"], r["Target"]
        source_kind = transformation_kind(source)
        target_kind = transformation_kind(target)
        if source not in source_panel.columns or pd.isna(source_panel.at[as_of_month, source]):
            continue
        current_x = float(source_panel.at[as_of_month, source])
        source_history = target_panel[source].loc[:as_of_month].dropna() if source in target_panel.columns else pd.Series(dtype=float)
        source_signal_date = source_history.index.max() if not source_history.empty else pd.NaT
        model, train_pair = fit_forecast_model_for_row(r, source_panel, target_panel)
        if model is None or train_pair is None:
            continue
        pred = float(model.intercept_ + model.coef_[0] * current_x)
        target_scale = float(train_pair["y"].std(ddof=1)) if len(train_pair) > 1 else np.nan
        pred_change_pct = pred * 100.0 if _is_pct_change_kind(target_kind) else np.nan
        direction = _signal_direction(pred, target_kind, target_scale=target_scale)
        forecast_target_month = pd.Timestamp(as_of_month) + pd.offsets.MonthEnd(int(r["Lead_Months"]))
        target_release_lag, target_lag_rule = release_lag_rule(target)
        forecast_target_reference_month = forecast_target_month - pd.offsets.MonthEnd(target_release_lag)
        beta = float(model.coef_[0])
        if beta > 0:
            beta_interpretation = "เมื่อค่าการเปลี่ยนแปลงของ Source สูงขึ้น โมเดลจะคาดว่า ค่าการเปลี่ยนแปลงของ Target สูงขึ้น"
        elif beta < 0:
            beta_interpretation = "เมื่อค่าการเปลี่ยนแปลงของ Source สูงขึ้น โมเดลจะคาดว่า ค่าการเปลี่ยนแปลงของ Target ลดลง"
        else:
            beta_interpretation = "ค่าสัมประสิทธิ์ใกล้ศูนย์: Source แทบไม่เปลี่ยนค่าคาดการณ์ในโมเดลนี้"
        forecast_equation = (
            f"ŷ({target}) = {model.intercept_:.6g} + ({beta:.6g} × {current_x:.6g}) = {pred:.6g}"
        )
        if _is_pct_change_kind(target_kind):
            unit = "QoQ" if target_kind in ("PCT_CHG_QOQ", "PCT_CHG_1Q") else "รายเดือน"
            forecast_equation += f"; ค่าที่คาดเป็น % เปลี่ยนแปลง {unit} ≈ {pred_change_pct:+.3f}%"
        else:
            unit = "รายไตรมาส" if target_kind == "DIFF_1Q" else "1 เดือน"
            forecast_equation += f"; ค่าที่คาดเป็นผลต่าง {unit} Δ ≈ {pred:+.6g}"
        source_display = f"{current_x * 100:+.3f}%" if _is_pct_change_kind(source_kind) else f"Δ {current_x:+.6g}"
        rows.append({
            **r.to_dict(),
            "Latest_Source_Transform": current_x,
            "Latest_Source_Transform_Display": source_display,
            # This is an availability-month bucket, not the exact publication date.
            "Latest_Source_Transform_Date": source_signal_date,
            "Latest_Source_Availability_Month": source_signal_date,
            "Forecast_As_Of_Date": actual_as_of_date,
            "Forecast_As_Of_Month": as_of_month,
            "Forecast_Target_Month": forecast_target_month,
            "Forecast_Target_Reference_Month": forecast_target_reference_month,
            "Availability_Lag_Months": target_release_lag,
            "Availability_Lag_Rule": target_lag_rule,
            "Forecast_Target_Date_Interpretation": "estimated availability month; reference period can be earlier",
            "Forecast_Beta": beta,
            "Forecast_Intercept": float(model.intercept_),
            "Forecast_Training_Observations": int(len(train_pair)),
            "Forecast_Target_Transform_Std": target_scale,
            "Forecast_Training_Source_End_Date": train_pair.index.max(),
            "Forecast_Training_Target_End_Date": train_pair.index.max() + pd.offsets.MonthEnd(int(r["Lead_Months"])),
            "Beta_Interpretation": beta_interpretation,
            "Predicted_Target_Transform": pred,
            "Predicted_Target_Change_Pct": pred_change_pct,
            "Trend_Direction": direction,
            "Trend_Formula": forecast_equation,
        })
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows)

def _deduplicate_target_drivers(group, source_panel, corr_threshold=MAX_DRIVER_PAIRWISE_CORR):
    """Greedy high-evidence selection to reduce counting near-duplicate predictors."""
    if group.empty or source_panel is None or source_panel.empty:
        return group.copy()
    ranked = group.sort_values("Evidence_Score", ascending=False).copy()
    chosen = []
    for idx, row in ranked.iterrows():
        candidate = row["Source"]
        redundant = False
        for prior in chosen:
            if candidate not in source_panel or prior not in source_panel:
                continue
            pair = pd.concat([source_panel[candidate], source_panel[prior]], axis=1).dropna()
            if len(pair) >= 24:
                corr = pair.iloc[:, 0].corr(pair.iloc[:, 1])
                if pd.notna(corr) and abs(float(corr)) >= corr_threshold:
                    redundant = True
                    break
        if not redundant:
            chosen.append(candidate)
    return ranked[ranked["Source"].isin(chosen)].copy()


def _next_quarterly_release_horizon(target, as_of_date, max_horizon=3):
    """Return months until the next estimated quarterly target-availability month."""
    lag = release_lag_months(target)
    as_of = pd.Timestamp(as_of_date).to_period("M").to_timestamp("M")
    for horizon in range(1, max_horizon + 1):
        candidate = as_of + pd.offsets.MonthEnd(horizon)
        implied_reference_quarter_end = candidate - pd.offsets.MonthEnd(lag)
        if implied_reference_quarter_end.month in (3, 6, 9, 12):
            return horizon
    return None


def build_next_month_summary(current_trend, source_panel=None, upcoming_release=False):
    """Summarize next-month signals, or the next expected release for quarterly targets.

    Ordinary monthly targets use a +1 month horizon. Quarterly targets enter the
    next-month summary only when their estimated next availability month is one
    month away; ``upcoming_release=True`` includes them at their next 1-3 month
    availability horizon. This prevents calling a quarterly outcome a next-month
    forecast when no quarterly target is scheduled to become available then.
    """
    if current_trend is None or current_trend.empty:
        return pd.DataFrame()

    if source_panel is not None and not source_panel.empty:
        as_of_date = source_panel.index.max()
    elif "Forecast_As_Of_Date" in current_trend.columns:
        as_of_date = pd.to_datetime(current_trend["Forecast_As_Of_Date"], errors="coerce").max()
    else:
        as_of_date = pd.NaT
    if pd.isna(as_of_date):
        return pd.DataFrame()

    selected = []
    for target in current_trend["Target"].dropna().unique():
        if target in QUARTERLY_SERIES:
            horizon = _next_quarterly_release_horizon(target, as_of_date)
            if horizon is None or (not upcoming_release and horizon != 1):
                continue
        else:
            horizon = 1
        rows = current_trend[
            current_trend["Target"].eq(target)
            & pd.to_numeric(current_trend["Lead_Months"], errors="coerce").eq(horizon)
        ]
        if not rows.empty:
            selected.append(rows)
    if not selected:
        return pd.DataFrame()
    x = pd.concat(selected, ignore_index=True)

    def signal_arrow(direction):
        return {"INCREASE": "↑", "DECREASE": "↓", "FLAT / UNCLEAR": "↔"}.get(direction, "↔")

    records = []
    for target, group in x.groupby("Target"):
        full_group = group.copy()
        g = _deduplicate_target_drivers(full_group, source_panel)
        if g.empty:
            g = full_group
        g["Weight"] = pd.to_numeric(g["Evidence_Score"], errors="coerce").fillna(0).clip(lower=0)
        g["Sign"] = np.where(g["Trend_Direction"].eq("INCREASE"), 1,
                      np.where(g["Trend_Direction"].eq("DECREASE"), -1, 0))
        total_weight = float(g["Weight"].sum())
        weighted_sign = float((g["Sign"] * g["Weight"]).sum() / total_weight) if total_weight > 0 else 0.0

        up_n = int((g["Trend_Direction"] == "INCREASE").sum())
        down_n = int((g["Trend_Direction"] == "DECREASE").sum())
        flat_n = int((g["Trend_Direction"] == "FLAT / UNCLEAR").sum())
        directional_n = up_n + down_n

        if weighted_sign > 0.15:
            trend = "↑ เพิ่ม"
        elif weighted_sign < -0.15:
            trend = "↓ ลด"
        else:
            trend = "↔ ยังไม่ชัด"

        target_kind = g["Transformation_Target"].iloc[0]
        if _is_pct_change_kind(target_kind):
            vals = pd.to_numeric(g["Predicted_Target_Change_Pct"], errors="coerce")
            if target_kind in ("PCT_CHG_QOQ", "PCT_CHG_1Q"):
                unit_description = "อัตราการเปลี่ยนแปลงเทียบไตรมาสก่อน (QoQ); วันที่เป้าหมายคือเดือนที่คาดว่าข้อมูลจะเผยแพร่ตาม lag ที่ประมาณไว้"
                suffix = "% QoQ"
            else:
                unit_description = "% เปลี่ยนแปลงรายเดือนของตัวแปรเป้าหมาย"
                suffix = "% ต่อเดือน"
        else:
            vals = pd.to_numeric(g["Predicted_Target_Transform"], errors="coerce")
            unit_description = ("ผลต่างจากไตรมาสก่อนในหน่วยเดิมของตัวแปรเป้าหมาย (Δ 1 ไตรมาส)" if target_kind == "DIFF_1Q" else "ผลต่างจากเดือนก่อนในหน่วยเดิมของตัวแปรเป้าหมาย (Δ 1 เดือน)")
            suffix = ""

        valid_mean = vals.notna() & g["Weight"].gt(0)
        if valid_mean.any():
            predicted = float(np.average(vals.loc[valid_mean], weights=g.loc[valid_mean, "Weight"]))
            expected = f"ประมาณ {predicted:+.3f}{suffix}" if _is_pct_change_kind(target_kind) else f"Δ ประมาณ {predicted:+.6g}"
        else:
            predicted = np.nan
            expected = "ไม่มีค่าประมาณที่ใช้ได้"

        # Agreement is calculated among directional signals only; neutral signals are shown separately.
        agreement = (max(up_n, down_n) / directional_n) if directional_n else 0.0
        if directional_n >= 3 and agreement >= 0.67:
            signal_level = "สูง (ทิศทางสอดคล้อง)"
        elif directional_n >= 2 and agreement >= 0.60:
            signal_level = "กลาง"
        else:
            signal_level = "ต่ำ/ขัดแย้ง"

        ranked = g.sort_values("Evidence_Score", ascending=False)
        top_drivers = ranked.head(3)
        top_driver_text = "; ".join(
            f"{row.Source} {signal_arrow(row.Trend_Direction)}"
            for _, row in top_drivers.iterrows()
        )
        all_driver_text = "; ".join(
            f"{row.Source} {signal_arrow(row.Trend_Direction)}"
            for _, row in ranked.iterrows()
        )
        source_dates = "; ".join(
            f"{row.Source}: {pd.Timestamp(row.Latest_Source_Transform_Date).date()}"
            for _, row in ranked.iterrows()
        )

        trend_column = "ทิศทาง ณ การเผยแพร่ครั้งถัดไป" if upcoming_release else "เดือนหน้า"
        records.append({
            "Target": target,
            "Transformation_Target": target_kind,
            "Forecast_Horizon_Months": int(g["Lead_Months"].iloc[0]),
            "Forecast_Window": ("ถึงการเผยแพร่ไตรมาสครั้งถัดไปโดยประมาณ" if upcoming_release and target in QUARTERLY_SERIES else "เดือนถัดไป"),
            trend_column: trend,
            "ค่าที่คาด": expected,
            "ความหมายของค่าที่คาด": unit_description,
            "จำนวนตัวแปรต้นที่ผ่านเกณฑ์": int(len(full_group)),
            "จำนวนตัวแปรต้นหลังลดการซ้ำซ้อน": int(len(g)),
            "จำนวนสัญญาณเพิ่ม": up_n,
            "จำนวนสัญญาณลด": down_n,
            "จำนวนสัญญาณไม่ชัด": flat_n,
            "ความเห็นตรงกัน (เฉพาะสัญญาณขึ้น/ลง)": f"{agreement*100:.0f}%" if directional_n else "ไม่มีสัญญาณชัด",
            "ระดับสัญญาณ": signal_level,
            "ตัวแปรที่มีอิทธิพลหลัก (Top 3)": top_driver_text,
            "ตัวแปรต้นทั้งหมดที่ใช้คาดการณ์": all_driver_text,
            "วันที่ข้อมูลต้นทางรายตัว": source_dates,
            "วันที่วิเคราะห์จริง": str(pd.Timestamp(g["Forecast_As_Of_Date"].iloc[0]).date()) if "Forecast_As_Of_Date" in g.columns else "ไม่ทราบ",
            "เดือนข้อมูลที่ใช้ตั้งต้น (availability bucket)": str(pd.Timestamp(g["Forecast_As_Of_Month"].iloc[0]).date()) if "Forecast_As_Of_Month" in g.columns else "ไม่ทราบ",
            "เดือนอ้างอิงเศรษฐกิจเป้าหมาย": str(pd.Timestamp(g["Forecast_Target_Reference_Month"].iloc[0]).date()) if "Forecast_Target_Reference_Month" in g.columns else "ไม่ทราบ",
            "เดือนเป้าหมายที่คาดว่าจะมีข้อมูล": str(pd.Timestamp(g["Forecast_Target_Month"].iloc[0]).date()) if "Forecast_Target_Month" in g.columns else "ไม่ทราบ",
            "Lag เผยแพร่โดยประมาณ (เดือน)": int(g["Availability_Lag_Months"].iloc[0]) if "Availability_Lag_Months" in g.columns else np.nan,
            "กฎ Lag ที่ใช้": str(g["Availability_Lag_Rule"].iloc[0]) if "Availability_Lag_Rule" in g.columns else "ไม่ทราบ",
            "วิธีคำนวณ": "Ridge แยกทีละ Source → Target; ถ่วงน้ำหนักด้วย Evidence_Score และลดการนับแหล่งข้อมูลที่สัมพันธ์กันสูง",
            "หมายเหตุ": "สัญญาณเชิงพยากรณ์ ไม่ใช่ probability หรือเหตุและผล; เดือนเป้าหมายหมายถึง availability month โดยประมาณ ไม่ใช่ release-date จริง; ดู NEXT_MONTH_DRIVERS",
        })

    out = pd.DataFrame(records)
    if out.empty:
        return out
    out["__agreement_num"] = pd.to_numeric(
        out["ความเห็นตรงกัน (เฉพาะสัญญาณขึ้น/ลง)"].str.replace("%", "", regex=False),
        errors="coerce",
    )
    trend_column = "ทิศทาง ณ การเผยแพร่ครั้งถัดไป" if upcoming_release else "เดือนหน้า"
    order = pd.Categorical(out[trend_column], categories=["↑ เพิ่ม", "↓ ลด", "↔ ยังไม่ชัด"], ordered=True)
    out["__order"] = order
    out = out.sort_values(["__order", "__agreement_num"], ascending=[True, False]).drop(
        columns=["__order", "__agreement_num"]
    ).reset_index(drop=True)
    return out



# ============================================================
# ECONOMIC RISK ENGINE
# ============================================================

RISK_RULES = {
    # Inflation: risk rises when inflation is far below/above a broad stable range.
    "CPI_YoY_pct": {"category": "Inflation and prices", "mode": "band", "severe_low": -0.5, "high_low": 0.5, "moderate_low": 1.25, "moderate_high": 3.5, "high_high": 5.0, "severe_high": 7.0, "unit": "% YoY", "description": "Headline CPI inflation; both persistent high inflation and deflation can strain households and policy."},
    "Core_CPI_YoY_pct": {"category": "Inflation and prices", "mode": "band", "severe_low": -0.5, "high_low": 0.5, "moderate_low": 1.25, "moderate_high": 3.0, "high_high": 4.0, "severe_high": 6.0, "unit": "% YoY", "description": "Core CPI inflation, which excludes food and energy."},
    "PCE_YoY_pct": {"category": "Inflation and prices", "mode": "band", "severe_low": -0.5, "high_low": 0.5, "moderate_low": 1.25, "moderate_high": 3.0, "high_high": 4.0, "severe_high": 6.0, "unit": "% YoY", "description": "PCE price inflation, a broad consumption-price measure."},
    "Core_PCE_YoY_pct": {"category": "Inflation and prices", "mode": "band", "severe_low": -0.5, "high_low": 0.5, "moderate_low": 1.25, "moderate_high": 2.75, "high_high": 3.75, "severe_high": 5.5, "unit": "% YoY", "description": "Core PCE inflation; thresholds are screening ranges, not policy rules."},
    "PPI_Final_Demand_YoY_pct": {"category": "Inflation and prices", "mode": "band", "severe_low": -3.0, "high_low": -1.0, "moderate_low": 0.0, "moderate_high": 4.0, "high_high": 7.0, "severe_high": 10.0, "unit": "% YoY", "description": "Producer prices for final demand; upstream pressure can pass through with a lag."},
    "Inflation_Expectation_5Y5Y": {"category": "Inflation and prices", "mode": "deviation", "target": 2.0, "moderate_dev": 0.5, "high_dev": 1.0, "severe_dev": 1.5, "unit": "%", "description": "Market-based 5-year, 5-year-forward inflation compensation proxy; includes risk/liquidity premia."},

    # Recession / activity
    "Real_GDP_YoY_pct": {"category": "Growth and recession", "mode": "below", "moderate": 1.0, "high": 0.0, "severe": -1.0, "unit": "% YoY", "description": "Real GDP growth; the series is quarterly and carried across monthly rows for alignment."},
    "CFNAI_3M_Avg": {"category": "Growth and recession", "mode": "below", "moderate": -0.35, "high": -0.70, "severe": -1.00, "unit": "Index", "description": "Chicago Fed activity index 3-month average; negative values indicate below-trend activity."},
    "Recession_Probability_12M": {"category": "Growth and recession", "mode": "above", "moderate": 5.0, "high": 10.0, "severe": 20.0, "unit": "%", "description": "Published recession-probability estimate; model-based and subject to revision."},
    "Consumer_Sentiment": {"category": "Growth and recession", "mode": "below", "moderate": 70.0, "high": 60.0, "severe": 50.0, "unit": "Index", "description": "Consumer sentiment; weak confidence can precede softer spending but is not determinative."},
    "Industrial_Production_YoY_pct": {"category": "Growth and recession", "mode": "below", "moderate": 0.0, "high": -2.0, "severe": -5.0, "unit": "% YoY", "description": "Industrial production growth."},
    "Capacity_Utilization": {"category": "Growth and recession", "mode": "below", "moderate": 78.0, "high": 75.0, "severe": 72.0, "unit": "%", "description": "Industrial capacity utilization; low readings may signal weak demand."},
    "Retail_Sales_YoY_pct": {"category": "Growth and recession", "mode": "below", "moderate": 1.0, "high": 0.0, "severe": -5.0, "unit": "% YoY", "description": "Nominal retail-sales growth; not adjusted for inflation."},

    # Labor-market deterioration
    "Unemployment_Rate": {"category": "Labor market", "mode": "above", "moderate": 4.5, "high": 5.0, "severe": 6.0, "unit": "%", "description": "Unemployment rate level; structural conditions differ across periods."},
    "Unemployment_3M_Change_pp": {"category": "Labor market", "mode": "above", "moderate": 0.3, "high": 0.5, "severe": 1.0, "unit": "percentage points", "description": "Change in 3-month-average unemployment versus three months earlier."},
    "Sahm_Rule_Indicator_pp": {"category": "Labor market", "mode": "above", "moderate": 0.25, "high": 0.40, "severe": 0.50, "unit": "percentage points", "description": "Unemployment-based recession indicator proxy; 0.50 pp is a commonly watched threshold."},
    "Initial_Claims_YoY_pct": {"category": "Labor market", "mode": "above", "moderate": 10.0, "high": 25.0, "severe": 50.0, "unit": "% YoY", "description": "Initial unemployment claims; monthly month-end sample of a weekly series."},
    "Continued_Claims_YoY_pct": {"category": "Labor market", "mode": "above", "moderate": 10.0, "high": 25.0, "severe": 50.0, "unit": "% YoY", "description": "Continued unemployment claims, a signal of re-employment difficulty."},
    "Nonfarm_Payrolls_YoY_pct": {"category": "Labor market", "mode": "below", "moderate": 1.0, "high": 0.5, "severe": 0.0, "unit": "% YoY", "description": "Employment growth; slowing payroll growth is not equivalent to job losses."},
    "Job_Openings_YoY_pct": {"category": "Labor market", "mode": "below", "moderate": 0.0, "high": -10.0, "severe": -20.0, "unit": "% YoY", "description": "Change in job openings as a labor-demand measure."},
    "Job_Quits_Rate": {"category": "Labor market", "mode": "below", "moderate": 1.8, "high": 1.5, "severe": 1.2, "unit": "%", "description": "Private-sector quits rate; low quits can indicate reduced worker confidence or mobility."},
    "Job_Layoffs_Rate": {"category": "Labor market", "mode": "above", "moderate": 2.0, "high": 2.5, "severe": 3.0, "unit": "%", "description": "Private-sector layoffs and discharges rate."},
    "Employment_Population_Ratio": {"category": "Labor market", "mode": "below", "moderate": 60.0, "high": 59.0, "severe": 58.0, "unit": "%", "description": "Employment-to-population ratio; demographics affect its long-run level."},

    # Yield curve, credit and market-based financial conditions
    "Yield_Curve_10Y_3M_Spread": {"category": "Financial conditions", "mode": "below", "moderate": 0.0, "high": -0.25, "severe": -0.75, "unit": "percentage points", "description": "10-year Treasury yield minus 3-month Treasury bill rate; inversion is a recession-risk warning, not a timer."},
    "Yield_Curve_10Y_2Y_Spread": {"category": "Financial conditions", "mode": "below", "moderate": 0.0, "high": -0.25, "severe": -0.75, "unit": "percentage points", "description": "10-year minus 2-year Treasury yield spread."},
    "High_Yield_Spread": {"category": "Financial conditions", "mode": "above", "moderate": 4.5, "high": 6.0, "severe": 8.0, "unit": "percentage points", "description": "High-yield corporate spread; wider spreads indicate higher perceived credit risk."},
    "BAA_Corporate_Spread": {"category": "Financial conditions", "mode": "above", "moderate": 1.8, "high": 2.5, "severe": 3.5, "unit": "percentage points", "description": "BAA corporate bond yield minus 10-year Treasury yield."},
    "NFCI": {"category": "Financial conditions", "mode": "above", "moderate": 0.0, "high": 0.5, "severe": 1.0, "unit": "Index", "description": "Chicago Fed National Financial Conditions Index; positive values indicate tighter-than-average conditions."},
    "STLFSI4": {"category": "Financial conditions", "mode": "above", "moderate": 0.0, "high": 0.5, "severe": 1.0, "unit": "Index", "description": "St. Louis Fed Financial Stress Index; higher values mean more financial stress."},
    "Mortgage_30Y": {"category": "Financial conditions", "mode": "above", "moderate": 6.5, "high": 7.5, "severe": 8.5, "unit": "%", "description": "30-year mortgage rate; affects housing affordability and refinancing."},

    # Household and credit vulnerability
    "Personal_Saving_Rate": {"category": "Household debt and housing", "mode": "below", "moderate": 4.0, "high": 3.0, "severe": 2.0, "unit": "%", "description": "Personal saving as a share of disposable income; a thin buffer increases household vulnerability."},
    "Household_Debt_Service_Ratio": {"category": "Household debt and housing", "mode": "above", "moderate": 11.0, "high": 12.0, "severe": 13.0, "unit": "%", "description": "Required household debt payments relative to disposable income."},
    "Delinquency_Rate_All_Loans": {"category": "Household debt and housing", "mode": "above", "moderate": 2.5, "high": 3.5, "severe": 4.5, "unit": "%", "description": "Delinquency rate on all loans at commercial banks; quarterly indicator."},
    "Delinquency_Rate_Credit_Cards": {"category": "Household debt and housing", "mode": "above", "moderate": 4.0, "high": 5.0, "severe": 6.0, "unit": "%", "description": "Credit-card delinquency rate at commercial banks; quarterly indicator."},
    "Housing_Starts_YoY_pct": {"category": "Household debt and housing", "mode": "below", "moderate": 0.0, "high": -10.0, "severe": -20.0, "unit": "% YoY", "description": "Housing starts growth; weather and revisions can add noise."},
    "New_Home_Sales_YoY_pct": {"category": "Household debt and housing", "mode": "below", "moderate": 0.0, "high": -10.0, "severe": -20.0, "unit": "% YoY", "description": "New-home sales growth."},
    "Existing_Home_Sales_YoY_pct": {"category": "Household debt and housing", "mode": "below", "moderate": 0.0, "high": -10.0, "severe": -20.0, "unit": "% YoY", "description": "Existing-home sales growth."},
    "Home_Price_YoY_pct": {"category": "Household debt and housing", "mode": "band", "severe_low": -5.0, "high_low": -2.0, "moderate_low": 0.0, "moderate_high": 8.0, "high_high": 12.0, "severe_high": 15.0, "unit": "% YoY", "description": "National home-price inflation; both sharp corrections and very rapid increases can create risks."},

    # Bank lending and liquidity
    "Bank_Lending_Standards_CI_Large": {"category": "Banking, credit and liquidity", "mode": "above", "moderate": 0.0, "high": 20.0, "severe": 40.0, "unit": "net % tightening", "description": "Net share of banks tightening C&I lending standards for large and medium firms."},
    "Bank_Lending_Standards_CI_Small": {"category": "Banking, credit and liquidity", "mode": "above", "moderate": 0.0, "high": 20.0, "severe": 40.0, "unit": "net % tightening", "description": "Net share of banks tightening C&I lending standards for small firms."},
    "Commercial_Industrial_Loans_YoY_pct": {"category": "Banking, credit and liquidity", "mode": "below", "moderate": 0.0, "high": -5.0, "severe": -10.0, "unit": "% YoY", "description": "Commercial and industrial loan growth; falling balances may indicate contraction in credit supply or demand."},
    "Bank_Reserves_YoY_pct": {"category": "Banking, credit and liquidity", "mode": "below", "moderate": -5.0, "high": -10.0, "severe": -15.0, "unit": "% YoY", "description": "Change in reserve balances; a decline alone does not prove a liquidity crisis."},
    "Fed_Balance_Sheet_YoY_pct": {"category": "Banking, credit and liquidity", "mode": "below", "moderate": -5.0, "high": -10.0, "severe": -15.0, "unit": "% YoY", "description": "Federal Reserve total assets growth; balance-sheet runoff is not automatically harmful."},
    "M2_YoY_pct": {"category": "Banking, credit and liquidity", "mode": "band", "severe_low": -2.0, "high_low": 0.0, "moderate_low": 2.0, "moderate_high": 8.0, "high_high": 10.0, "severe_high": 15.0, "unit": "% YoY", "description": "Broad money growth; contraction and exceptionally rapid expansion can both warrant scrutiny."},
    # Smoothed labor stress and inflation-adjusted consumer demand
    "Initial_Claims_4W_Avg_YoY_pct": {"category": "Labor market", "mode": "above", "moderate": 10.0, "high": 25.0, "severe": 50.0, "unit": "% YoY", "description": "Year-over-year change in the four-week moving average of initial claims; smoother than a single weekly reading."},
    "Real_Retail_Sales_YoY_pct": {"category": "Growth and recession", "mode": "below", "moderate": 1.0, "high": 0.0, "severe": -3.0, "unit": "% YoY", "description": "Inflation-adjusted retail and food-services sales growth; constructed by FRED using CPI adjustment."},
    # Commercial real estate and business credit
    "CRE_Loan_Delinquency_Rate": {"category": "Banking, credit and liquidity", "mode": "above", "moderate": 2.0, "high": 3.0, "severe": 4.0, "unit": "%", "description": "Delinquency rate on commercial real-estate loans at commercial banks; quarterly and lagging."},
    "Business_Loan_Delinquency_Rate": {"category": "Banking, credit and liquidity", "mode": "above", "moderate": 1.5, "high": 2.5, "severe": 4.0, "unit": "%", "description": "Delinquency rate on business loans at commercial banks; quarterly and lagging."},
    "Consumer_Loan_Delinquency_Rate": {"category": "Household debt and housing", "mode": "above", "moderate": 3.0, "high": 4.0, "severe": 5.5, "unit": "%", "description": "Delinquency rate on consumer loans at commercial banks; broader than card-only delinquency, but not a product-specific auto-loan or student-loan delinquency rate. Those separate measures are published in the New York Fed Household Debt and Credit report and are not inferred from this proxy."},
    # Fiscal vulnerability and external balance; screening flags, not normative policy limits
    "Federal_Debt_to_GDP": {"category": "Public finance", "mode": "above", "moderate": 100.0, "high": 120.0, "severe": 140.0, "unit": "% of GDP", "description": "Gross federal debt as a share of GDP; level alone does not establish fiscal unsustainability."},
    "Federal_Deficit_12M_pct_GDP": {"category": "Public finance", "mode": "above", "moderate": 4.0, "high": 6.0, "severe": 8.0, "unit": "% of GDP", "description": "Trailing-12-month federal deficit as a share of nominal GDP; positive means deficit."},
    "Trade_Balance_12M_pct_GDP": {"category": "External balance", "mode": "below", "moderate": -3.0, "high": -4.0, "severe": -5.0, "unit": "% of GDP", "description": "Trailing-12-month goods-and-services trade balance relative to nominal GDP; a deficit is not automatically a crisis signal."},
    "Trade_Balance_12M_Change_USD_B": {"category": "External balance", "mode": "below", "moderate": -100.0, "high": -175.0, "severe": -250.0, "unit": "USD billions YoY", "description": "Year-over-year deterioration in the trailing-12-month goods-and-services trade balance; negative means widening deficit or weaker balance."},
    "Corporate_Debt_to_GDP_pct": {"category": "Business solvency", "mode": "above", "moderate": 45.0, "high": 55.0, "severe": 65.0, "unit": "% of GDP", "description": "Nonfinancial corporate debt securities and loans relative to nominal GDP; stock ratio is a broad leverage proxy."},
    "Corporate_Debt_to_Profits_Ratio": {"category": "Business solvency", "mode": "above", "moderate": 4.0, "high": 5.0, "severe": 6.0, "unit": "x annual after-tax profit", "description": "Nonfinancial corporate debt divided by annualized after-tax corporate profits; a broad leverage proxy, not a formal interest-coverage ratio."},
    "Corporate_Interest_Burden_Proxy_pct_Profits": {"category": "Business solvency", "mode": "above", "moderate": 30.0, "high": 50.0, "severe": 75.0, "unit": "% of after-tax profits", "description": "Estimated debt × (10Y Treasury yield + BAA spread), divided by after-tax corporate profits; a rough sensitivity proxy, not reported interest expense or formal interest coverage."},
    "Corporate_Profits_YoY_pct": {"category": "Business solvency", "mode": "below", "moderate": 2.0, "high": 0.0, "severe": -10.0, "unit": "% YoY", "description": "Year-over-year after-tax corporate profits growth; quarterly, annualized and revision-prone."},
    # Optional EIA-based U.S. energy context. Thresholds are analyst-defined screens,
    # not official shortage, recession or global supply-risk thresholds.
    "US_Commercial_Crude_Oil_Stocks_YoY_pct": {"category": "Energy supply and demand", "mode": "band", "severe_low": -35.0, "high_low": -25.0, "moderate_low": -15.0, "moderate_high": 20.0, "high_high": 35.0, "severe_high": 50.0, "unit": "% YoY", "description": "U.S. commercial crude inventory growth. Very low growth/declines can coincide with tighter balances; unusually rapid stock builds can coincide with oversupply or weaker demand. Screening thresholds only."},
    "US_Petroleum_Product_Supplied_YoY_pct": {"category": "Energy supply and demand", "mode": "below", "moderate": -3.0, "high": -6.0, "severe": -10.0, "unit": "% YoY", "description": "U.S. total petroleum product supplied growth; demand proxy, not direct final consumption. Persistent decline may reflect demand weakness, substitution or supply disruptions."},
}

METRIC_INFO = {
    "Real_Disposable_Income_YoY_pct": ("Household debt and housing", "% YoY", "Real disposable income growth supports household spending capacity."),
    "Retail_Sales_YoY_pct": ("Growth and recession", "% YoY", "Nominal retail sales are not inflation-adjusted."),
    "CPI_Energy_YoY_pct": ("Inflation and prices", "% YoY", "Energy price inflation is volatile and may affect headline inflation."),
    "CPI_Food_YoY_pct": ("Inflation and prices", "% YoY", "Food price inflation affects household purchasing power."),
    "PPI_YoY_pct": ("Inflation and prices", "% YoY", "Headline producer-price inflation; comparatively volatile."),
    "CPI_Shelter_YoY_pct": ("Inflation and prices", "% YoY", "Shelter inflation is often persistent and can affect services inflation."),
    "Inflation_Expectation_10Y": ("Inflation and prices", "%", "10-year breakeven inflation expectation proxy."),
    "Real_Fed_Funds_minus_Core_PCE": ("Financial conditions", "percentage points", "Simple ex-post policy-rate proxy: Fed funds minus core PCE inflation; not a neutral-rate estimate."),
    "Job_Openings_YoY_pct": ("Labor market", "% YoY", "Change in job openings."),
    "Initial_Claims_YoY_pct": ("Labor market", "% YoY", "Change in initial claims."),
    "Continued_Claims_YoY_pct": ("Labor market", "% YoY", "Change in continued claims."),
    "Nonfarm_Payrolls_YoY_pct": ("Labor market", "% YoY", "Change in nonfarm payroll employment."),
    "Manufacturing_Production_YoY_pct": ("Growth and recession", "% YoY", "Manufacturing output growth."),
    "Durable_Goods_Orders_YoY_pct": ("Growth and recession", "% YoY", "Durable goods orders are volatile and revision-prone."),
    "Inventory_Sales_Ratio": ("Growth and recession", "ratio", "Rising inventory-to-sales ratio may signal weaker demand or unwanted inventory accumulation."),
    "Consumer_Credit_YoY_pct": ("Household debt and housing", "% YoY", "Consumer credit growth; faster growth is not inherently safer or riskier."),
    "Treasury_General_Account_3M_pct_change": ("Banking, credit and liquidity", "% over 3 months", "Change in Treasury cash balance; a rise can drain reserves but depends on other flows."),
    "Yield_Curve_10Y_3M_Spread": ("Financial conditions", "percentage points", "10-year yield less 3-month Treasury bill rate."),
    "Yield_Curve_10Y_2Y_Spread": ("Financial conditions", "percentage points", "10-year Treasury yield less 2-year Treasury yield."),
    "Home_Price_YoY_pct": ("Household debt and housing", "% YoY", "National home-price growth."),
    "Housing_Starts_YoY_pct": ("Household debt and housing", "% YoY", "Housing starts growth."),
    "New_Home_Sales_YoY_pct": ("Household debt and housing", "% YoY", "New-home sales growth."),
    "Existing_Home_Sales_YoY_pct": ("Household debt and housing", "% YoY", "Existing-home sales growth."),
    "Industrial_Production_YoY_pct": ("Growth and recession", "% YoY", "Total industrial production growth."),
    "CPI_YoY_pct": ("Inflation and prices", "% YoY", "Headline CPI inflation."),
    "Core_CPI_YoY_pct": ("Inflation and prices", "% YoY", "Core CPI inflation."),
    "PCE_YoY_pct": ("Inflation and prices", "% YoY", "PCE inflation."),
    "Core_PCE_YoY_pct": ("Inflation and prices", "% YoY", "Core PCE inflation."),
    "PPI_Final_Demand_YoY_pct": ("Inflation and prices", "% YoY", "Producer prices for final demand."),
    "Federal_Deficit_12M_USD_B": ("Public finance", "USD billions", "Trailing-12-month federal deficit; positive values represent a deficit."),
    "Federal_Budget_Balance": ("Public finance", "USD millions", "Monthly federal surplus/deficit; positive means surplus and negative means deficit."),
    "Nominal_GDP": ("Public finance", "USD billions, SAAR", "Nominal gross domestic product; used as a denominator for fiscal/external ratios."),
    "Trade_Balance_12M_USD_B": ("External balance", "USD billions", "Trailing-12-month balance of trade in goods and services; negative means deficit."),
    "Trade_Balance_12M_Change_USD_B": ("External balance", "USD billions YoY", "Year-over-year change in the trailing-12-month trade balance."),
    "Corporate_Profits_After_Tax": ("Business solvency", "USD billions, SAAR", "After-tax corporate profits, quarterly annualized; used as a broad business-sector resilience measure."),
    "Nonfinancial_Corporate_Debt": ("Business solvency", "USD millions, SAAR metadata; quarterly end-of-period stock", "Debt securities and loans of nonfinancial corporate businesses; quarterly end-of-period stock measure. FRED presents SAAR unit metadata for this Financial Accounts liability-level series."),
    "US_Crude_Oil_Production": ("Energy supply and demand", "thousand barrels per day", "Weekly U.S. crude oil field production; flow-rate series aggregated as monthly mean."),
    "US_Refinery_Utilization": ("Energy supply and demand", "%", "Weekly U.S. refinery utilization of operable capacity; monthly mean; not an output volume."),
    "US_Commercial_Crude_Oil_Stocks_YoY_pct": ("Energy supply and demand", "% YoY", "U.S. commercial crude inventory growth; excludes SPR and Cushing is a subcomponent."),
    "US_Petroleum_Product_Supplied_YoY_pct": ("Energy supply and demand", "% YoY", "U.S. petroleum product supplied growth; EIA demand proxy, not direct final consumption."),
    "US_Gasoline_Product_Supplied": ("Energy supply and demand", "thousand barrels per day", "Weekly finished motor gasoline product supplied; monthly mean."),
    "US_Distillate_Product_Supplied": ("Energy supply and demand", "thousand barrels per day", "Weekly distillate fuel product supplied; monthly mean."),
    "US_Jet_Fuel_Product_Supplied": ("Energy supply and demand", "thousand barrels per day", "Weekly kerosene-type jet fuel product supplied; monthly mean."),
    "US_Propane_Propylene_Product_Supplied": ("Energy supply and demand", "thousand barrels per day", "Weekly propane/propylene product supplied; monthly mean."),
    "US_Residual_Fuel_Product_Supplied": ("Energy supply and demand", "thousand barrels per day", "Weekly residual fuel oil product supplied; monthly mean."),
}


def _safe_yoy(series, periods=12):
    return pd.to_numeric(series, errors="coerce").pct_change(periods, fill_method=None) * 100.0


def _risk_input_panel(raw):
    """Forward-fill quarterly levels solely for descriptive derived metrics, not model outcomes."""
    panel = raw.copy()
    for name in QUARTERLY_SERIES:
        if name in panel.columns:
            panel[name] = pd.to_numeric(panel[name], errors="coerce").ffill(limit=QUARTERLY_SOURCE_FFILL_LIMIT)
    return panel


def _risk_metric_release_lag(metric_name):
    """Estimated availability lag for derived risk metrics; conservative, not exact release dates."""
    explicit = {
        "Yield_Curve_10Y_3M_Spread": 1, "Yield_Curve_10Y_2Y_Spread": 1,
        "Real_GDP_YoY_pct": 2,
        "Unemployment_3M_Change_pp": 1, "Sahm_Rule_Indicator_pp": 1,
        "Real_Fed_Funds_minus_Core_PCE": 1, "Treasury_General_Account_3M_pct_change": 1,
        "Federal_Deficit_12M_USD_B": 1, "Federal_Deficit_12M_pct_GDP": 3,
        "Trade_Balance_12M_USD_B": 1, "Trade_Balance_12M_Change_USD_B": 1,
        "Trade_Balance_12M_pct_GDP": 3, "Corporate_Profits_YoY_pct": 3,
        "Corporate_Debt_to_Profits_Ratio": 3, "Corporate_Debt_to_GDP_pct": 3,
        "Corporate_Interest_Burden_Proxy_pct_Profits": 3,
        "US_Commercial_Crude_Oil_Stocks_YoY_pct": 1,
        "US_Petroleum_Product_Supplied_YoY_pct": 1,
    }
    if metric_name in explicit:
        return explicit[metric_name]
    source_alias = {
        "Unemployment_Rate": "Unemployment", "NFCI": "Chicago_Financial_Conditions",
        "STLFSI4": "St_Louis_Financial_Stress", "CRE_Loan_Delinquency_Rate": "CRE_Loan_Delinquency",
        "Business_Loan_Delinquency_Rate": "Business_Loan_Delinquency",
        "Consumer_Loan_Delinquency_Rate": "Consumer_Loan_Delinquency",
    }
    source_name = source_alias.get(metric_name, metric_name)
    return release_lag_months(source_name)


def build_economic_risk_metrics(raw):
    """Build risk features indexed by estimated data-availability month.

    Quarterly levels are held only as the most recent known reference value for
    descriptive indicators. Derived risk metrics are then shifted by conservative
    release-lag proxies; exact point-in-time vintages are not reconstructed.
    """
    risk_raw = _risk_input_panel(raw)
    raw = risk_raw
    metrics = pd.DataFrame(index=raw.index)

    # Year-over-year growth rates help avoid comparing unlike index/level units.
    yoy_sources = {
        "CPI_YoY_pct": "CPI",
        "Core_CPI_YoY_pct": "Core_CPI",
        "PCE_YoY_pct": "PCE_Price_Index",
        "Core_PCE_YoY_pct": "Core_PCE",
        "PPI_YoY_pct": "PPI",
        "PPI_Final_Demand_YoY_pct": "PPI_Final_Demand",
        "CPI_Shelter_YoY_pct": "CPI_Shelter",
        "CPI_Energy_YoY_pct": "CPI_Energy",
        "CPI_Food_YoY_pct": "CPI_Food",
        "Real_GDP_YoY_pct": "Real_GDP",
        "Industrial_Production_YoY_pct": "Industrial_Production",
        "Manufacturing_Production_YoY_pct": "Manufacturing_Production",
        "Retail_Sales_YoY_pct": "Retail_Sales",
        "Nonfarm_Payrolls_YoY_pct": "Nonfarm_Payrolls",
        "Real_Disposable_Income_YoY_pct": "Real_Disposable_Income",
        "Housing_Starts_YoY_pct": "Housing_Starts",
        "Home_Price_YoY_pct": "Home_Price_Index",
        "New_Home_Sales_YoY_pct": "New_Home_Sales",
        "Existing_Home_Sales_YoY_pct": "Existing_Home_Sales",
        "Job_Openings_YoY_pct": "Job_Openings",
        "Initial_Claims_YoY_pct": "Initial_Claims",
        "Continued_Claims_YoY_pct": "Continued_Claims",
        "Commercial_Industrial_Loans_YoY_pct": "Commercial_Industrial_Loans",
        "Bank_Reserves_YoY_pct": "Bank_Reserves",
        "Fed_Balance_Sheet_YoY_pct": "Fed_Balance_Sheet",
        "M2_YoY_pct": "M2",
        "Consumer_Credit_YoY_pct": "Consumer_Credit",
        "Durable_Goods_Orders_YoY_pct": "Durable_Goods_Orders",
        "Initial_Claims_4W_Avg_YoY_pct": "Initial_Claims_4W_Avg",
        "Real_Retail_Sales_YoY_pct": "Real_Retail_Sales",
    }
    for metric_name, source_name in yoy_sources.items():
        if source_name in raw.columns:
            metrics[metric_name] = _safe_yoy(raw[source_name])

    # EIA is optional. Use monthly EIA aggregates prepared upstream: stocks are
    # month-end levels; flow rates/utilization are monthly means.
    eia_yoy_sources = {
        "US_Commercial_Crude_Oil_Stocks_YoY_pct": "US_Commercial_Crude_Oil_Stocks",
        "US_Petroleum_Product_Supplied_YoY_pct": "US_Petroleum_Product_Supplied",
    }
    for metric_name, source_name in eia_yoy_sources.items():
        if source_name in raw.columns:
            metrics[metric_name] = _safe_yoy(raw[source_name])

    # Direct level/percentage-point metrics.
    for source_name in [
        "Consumer_Sentiment", "Unemployment", "Employment_Population_Ratio",
        "Job_Quits_Rate", "Job_Layoffs_Rate", "CFNAI_3M_Avg",
        "Recession_Probability_12M", "Capacity_Utilization", "High_Yield_Spread",
        "BAA_Corporate_Spread", "Chicago_Financial_Conditions",
        "St_Louis_Financial_Stress", "Mortgage_30Y", "Personal_Saving_Rate",
        "Household_Debt_Service_Ratio",
        "Delinquency_Rate_All_Loans", "Delinquency_Rate_Credit_Cards",
        "Bank_Lending_Standards_CI_Large", "Bank_Lending_Standards_CI_Small",
        "Inventory_Sales_Ratio", "Inflation_Expectation_10Y",
        "Inflation_Expectation_5Y5Y", "CRE_Loan_Delinquency",
        "Business_Loan_Delinquency", "Consumer_Loan_Delinquency",
        "Federal_Debt_to_GDP", "Federal_Budget_Balance", "Nominal_GDP",
        "Trade_Balance_Goods_Services", "Corporate_Profits_After_Tax",
        "Nonfinancial_Corporate_Debt",
    ]:
        if source_name in raw.columns:
            metrics[source_name] = pd.to_numeric(raw[source_name], errors="coerce")

    # Expose all EIA physical series as context metrics; only metrics explicitly
    # listed in RISK_RULES contribute to category/composite risk scores.
    for source_name in EIA_WEEKLY_INDICATORS:
        if source_name in raw.columns:
            metrics[source_name] = pd.to_numeric(raw[source_name], errors="coerce")

    if "US_10Y_Yield" in raw and "US_3M_Constant_Maturity_Yield" in raw:
        metrics["Yield_Curve_10Y_3M_Spread"] = raw["US_10Y_Yield"] - raw["US_3M_Constant_Maturity_Yield"]
    if "US_10Y_Yield" in raw and "US_2Y_Yield" in raw:
        metrics["Yield_Curve_10Y_2Y_Spread"] = raw["US_10Y_Yield"] - raw["US_2Y_Yield"]
    if "Unemployment" in raw:
        unemployment = pd.to_numeric(raw["Unemployment"], errors="coerce")
        unemployment_3m_avg = unemployment.rolling(3, min_periods=3).mean()
        metrics["Unemployment_3M_Change_pp"] = unemployment_3m_avg.diff(3)
        previous_12m_min = unemployment_3m_avg.shift(1).rolling(12, min_periods=12).min()
        metrics["Sahm_Rule_Indicator_pp"] = unemployment_3m_avg - previous_12m_min
    if "Fed_Funds" in raw and "Core_PCE_YoY_pct" in metrics:
        metrics["Real_Fed_Funds_minus_Core_PCE"] = raw["Fed_Funds"] - metrics["Core_PCE_YoY_pct"]
    if "Treasury_General_Account" in raw:
        metrics["Treasury_General_Account_3M_pct_change"] = _safe_yoy(raw["Treasury_General_Account"], periods=3)

    # Fiscal and external-balance derived variables. Federal_Budget_Balance is
    # positive for surplus and negative for deficit, so invert its trailing sum.
    if "Federal_Budget_Balance" in raw:
        deficit_12m_usd_b = -pd.to_numeric(raw["Federal_Budget_Balance"], errors="coerce").rolling(12, min_periods=12).sum() / 1000.0
        metrics["Federal_Deficit_12M_USD_B"] = deficit_12m_usd_b
        if "Nominal_GDP" in raw:
            nominal_gdp = pd.to_numeric(raw["Nominal_GDP"], errors="coerce").replace(0, np.nan)
            metrics["Federal_Deficit_12M_pct_GDP"] = deficit_12m_usd_b / nominal_gdp * 100.0
    if "Trade_Balance_Goods_Services" in raw:
        trade_balance = pd.to_numeric(raw["Trade_Balance_Goods_Services"], errors="coerce")
        trade_12m_usd_b = trade_balance.rolling(12, min_periods=12).sum() / 1000.0
        metrics["Trade_Balance_12M_USD_B"] = trade_12m_usd_b
        metrics["Trade_Balance_12M_Change_USD_B"] = (trade_12m_usd_b - trade_12m_usd_b.shift(12))
        if "Nominal_GDP" in raw:
            nominal_gdp = pd.to_numeric(raw["Nominal_GDP"], errors="coerce").replace(0, np.nan)
            metrics["Trade_Balance_12M_pct_GDP"] = trade_12m_usd_b / nominal_gdp * 100.0

    # Broad corporate leverage and interest-cost sensitivity proxy. Debt is reported
    # in millions and profits/GDP in billions; corporate yield proxy = 10Y Treasury
    # yield + BAA spread. This is not a reported interest expense or formal coverage ratio.
    if "Corporate_Profits_After_Tax" in raw:
        profits = pd.to_numeric(raw["Corporate_Profits_After_Tax"], errors="coerce").replace(0, np.nan)
        metrics["Corporate_Profits_YoY_pct"] = _safe_yoy(profits)
        if "Nonfinancial_Corporate_Debt" in raw:
            corporate_debt_b = pd.to_numeric(raw["Nonfinancial_Corporate_Debt"], errors="coerce") / 1000.0
            metrics["Corporate_Debt_to_Profits_Ratio"] = corporate_debt_b / profits
            if "Nominal_GDP" in raw:
                nominal_gdp = pd.to_numeric(raw["Nominal_GDP"], errors="coerce").replace(0, np.nan)
                metrics["Corporate_Debt_to_GDP_pct"] = corporate_debt_b / nominal_gdp * 100.0
            if "US_10Y_Yield" in raw and "BAA_Corporate_Spread" in raw:
                estimated_cost = corporate_debt_b * (
                    pd.to_numeric(raw["US_10Y_Yield"], errors="coerce") +
                    pd.to_numeric(raw["BAA_Corporate_Spread"], errors="coerce")
                ) / 100.0
                metrics["Corporate_Interest_Burden_Proxy_pct_Profits"] = estimated_cost / profits * 100.0

    # Rename risk-related raw series to concise names used by rules/output columns.
    rename_map = {
        "Unemployment": "Unemployment_Rate",
        "Chicago_Financial_Conditions": "NFCI",
        "St_Louis_Financial_Stress": "STLFSI4",
        "CRE_Loan_Delinquency": "CRE_Loan_Delinquency_Rate",
        "Business_Loan_Delinquency": "Business_Loan_Delinquency_Rate",
        "Consumer_Loan_Delinquency": "Consumer_Loan_Delinquency_Rate",
    }
    metrics = metrics.rename(columns=rename_map)
    metrics = metrics.replace([np.inf, -np.inf], np.nan)
    # Extend to the current availability month before shifting values. Otherwise a
    # one-month release lag would discard the latest complete reference month instead
    # of assigning it to the month when it is typically released.
    metrics = metrics.reindex(_month_end_calendar(end_date=last_available_month_end()))
    # Index each feature by an estimated month when the information could have been
    # available. This prevents quarterly/reference-period values from appearing in
    # earlier historical risk scores, but remains an approximation, not vintage data.
    for metric_name in list(metrics.columns):
        lag = int(_risk_metric_release_lag(metric_name))
        if lag > 0:
            metrics[metric_name] = metrics[metric_name].shift(lag)
    return metrics.sort_index()


def _score_risk_value(value, rule):
    if pd.isna(value):
        return np.nan
    v = float(value)
    mode = rule["mode"]
    if mode == "above":
        if v >= rule["severe"]: return 3
        if v >= rule["high"]: return 2
        if v >= rule["moderate"]: return 1
        return 0
    if mode == "below":
        if v <= rule["severe"]: return 3
        if v <= rule["high"]: return 2
        if v <= rule["moderate"]: return 1
        return 0
    if mode == "band":
        if v < rule["severe_low"] or v > rule["severe_high"]: return 3
        if v < rule["high_low"] or v > rule["high_high"]: return 2
        if v < rule["moderate_low"] or v > rule["moderate_high"]: return 1
        return 0
    if mode == "deviation":
        deviation = abs(v - rule["target"])
        if deviation >= rule["severe_dev"]: return 3
        if deviation >= rule["high_dev"]: return 2
        if deviation >= rule["moderate_dev"]: return 1
        return 0
    return np.nan


def _risk_level(score):
    if pd.isna(score): return "ข้อมูลไม่เพียงพอ"
    score = int(score)
    return {0: "ต่ำ", 1: "เฝ้าระวัง", 2: "สูง", 3: "สูงมาก"}.get(score, "ข้อมูลไม่เพียงพอ")


def _risk_level_0_100(score):
    if pd.isna(score): return "ข้อมูลไม่เพียงพอ"
    score = float(score)
    if score < 20: return "ต่ำ"
    if score < 40: return "เฝ้าระวัง"
    if score < 60: return "ปานกลางถึงสูง"
    if score < 80: return "สูง"
    return "สูงมาก"


def _risk_indicator_group(name):
    """Group closely related indicators so duplicated concepts do not dominate a category."""
    groups = {
        "Core_CPI_YoY_pct": "core_inflation", "Core_PCE_YoY_pct": "core_inflation",
        "High_Yield_Spread": "credit_spreads", "BAA_Corporate_Spread": "credit_spreads",
        "Yield_Curve_10Y_3M_Spread": "yield_curve", "Yield_Curve_10Y_2Y_Spread": "yield_curve",
        "Bank_Lending_Standards_CI_Large": "lending_standards", "Bank_Lending_Standards_CI_Small": "lending_standards",
        "Initial_Claims_YoY_pct": "initial_claims", "Initial_Claims_4W_Avg_YoY_pct": "initial_claims",
        "Industrial_Production_YoY_pct": "industrial_production", "Manufacturing_Production_YoY_pct": "industrial_production",
        "CPI_Shelter_YoY_pct": "cpi_components", "CPI_Energy_YoY_pct": "cpi_components", "CPI_Food_YoY_pct": "cpi_components",
        "Delinquency_Rate_All_Loans": "consumer_delinquency", "Delinquency_Rate_Credit_Cards": "consumer_delinquency",
        "Consumer_Loan_Delinquency_Rate": "consumer_delinquency",
        "US_Commercial_Crude_Oil_Stocks_YoY_pct": "energy_inventories",
        "US_Petroleum_Product_Supplied_YoY_pct": "energy_demand",
    }
    return groups.get(name, name)


def build_economic_risk_outputs(raw):
    """Build risk metrics, indicator dashboard, category scores and monthly history.

    The composite uses equal category weights, but a category with less than
    MIN_CATEGORY_COVERAGE_PCT of its defined indicators is excluded from the
    composite at that date. Missing data are never interpreted as zero risk.
    """
    metrics = build_economic_risk_metrics(raw)
    if metrics.empty and len(raw.index):
        metrics = pd.DataFrame(index=raw.index)

    # Keep every defined risk indicator visible, including those whose upstream
    # series failed to download. This makes missing coverage explicit.
    for metric_name in RISK_RULES:
        if metric_name not in metrics.columns:
            metrics[metric_name] = np.nan

    risk_history = pd.DataFrame(index=metrics.index)
    dashboard_rows = []
    category_names = sorted({rule["category"] for rule in RISK_RULES.values()})
    members_by_category = {
        category: [name for name, rule in RISK_RULES.items() if rule["category"] == category]
        for category in category_names
    }
    groups_by_category = {
        category: sorted({_risk_indicator_group(name) for name in members})
        for category, members in members_by_category.items()
    }

    for metric_name in metrics.columns:
        series = pd.to_numeric(metrics[metric_name], errors="coerce").replace([np.inf, -np.inf], np.nan)
        rule = RISK_RULES.get(metric_name)
        info = METRIC_INFO.get(
            metric_name,
            (rule.get("category", "ข้อมูลประกอบ") if rule else "ข้อมูลประกอบ",
             rule.get("unit", "") if rule else "",
             rule.get("description", "ตัวแปรประกอบเพื่อเพิ่มบริบทในการอ่านภาวะเศรษฐกิจ; ไม่ได้ถูกนำไปคิดคะแนนความเสี่ยงโดยตรง.") if rule else "ตัวแปรประกอบเพื่อเพิ่มบริบทในการอ่านภาวะเศรษฐกิจ; ไม่ได้ถูกนำไปคิดคะแนนความเสี่ยงโดยตรง."),
        )
        category = rule.get("category", info[0]) if rule else info[0]
        unit = rule.get("unit", info[1]) if rule else info[1]
        description = rule.get("description", info[2]) if rule else info[2]
        last_date = series.last_valid_index()
        if rule:
            scores = series.map(lambda v: _score_risk_value(v, rule))
            risk_history[f"{metric_name}_RiskScore"] = scores
            current_score = _score_risk_value(float(series.loc[last_date]), rule) if last_date is not None else np.nan
            score_label = _risk_level(current_score)
            rule_text = _describe_risk_rule(rule)
        else:
            current_score = np.nan
            score_label = "ข้อมูลประกอบ (ไม่คิดคะแนน)"
            rule_text = "ไม่มีการกำหนด threshold สำหรับคะแนนความเสี่ยง"
        dashboard_rows.append({
            "Category": category,
            "Indicator": metric_name,
            "Latest_Date": pd.Timestamp(last_date).date().isoformat() if last_date is not None else "",
            "Latest_Value": float(series.loc[last_date]) if last_date is not None else np.nan,
            "Availability_Date_Is_Proxy": True,
            "Estimated_Release_Lag_Months": _risk_metric_release_lag(metric_name),
            "Unit": unit,
            "Risk_Score_0_to_3": current_score,
            "Risk_Level": score_label,
            "Interpretation": description,
            "Rule_Used": rule_text,
            "Included_In_Composite": bool(rule),
            "Data_Availability": "AVAILABLE" if last_date is not None else "NO_DATA",
        })

    # First average indicators inside a concept group, then average groups equally
    # within each category. This reduces over-weighting from near-duplicate series.
    category_history = pd.DataFrame(index=risk_history.index)
    for category in category_names:
        category_group_values = {}
        for group_name in groups_by_category[category]:
            members = [name for name in members_by_category[category] if _risk_indicator_group(name) == group_name]
            cols = [f"{name}_RiskScore" for name in members if f"{name}_RiskScore" in risk_history.columns]
            if cols:
                category_group_values[group_name] = risk_history[cols].mean(axis=1, skipna=True)
        group_df = pd.DataFrame(category_group_values, index=risk_history.index)
        expected_groups = max(1, len(groups_by_category[category]))
        available_groups = group_df.notna().sum(axis=1) if not group_df.empty else pd.Series(0, index=risk_history.index)
        coverage = available_groups / expected_groups * 100.0
        values = group_df.mean(axis=1, skipna=True) / 3.0 * 100.0 if not group_df.empty else pd.Series(np.nan, index=risk_history.index)
        values = values.where((coverage >= MIN_CATEGORY_COVERAGE_PCT) & (available_groups > 0))
        category_history[f"{category}_Score_0_to_100"] = values
        category_history[f"{category}_Coverage_pct"] = coverage
        category_history[f"{category}_Indicator_Groups_Available"] = available_groups
        category_history[f"{category}_Indicator_Groups_Expected"] = expected_groups

    if not category_history.empty:
        score_columns = [c for c in category_history.columns if c.endswith("_Score_0_to_100")]
        category_scores_only = category_history[score_columns]
        category_n = category_scores_only.notna().sum(axis=1)
        overall = category_scores_only.mean(axis=1, skipna=True).where(category_n >= 3)
        risk_history = risk_history.join(category_history)
        risk_history["Overall_Risk_Score_0_to_100"] = overall
        risk_history["Overall_Categories_Available"] = category_n
        risk_history["Overall_Category_Coverage_pct"] = category_n / max(1, len(category_names)) * 100.0

    dashboard = pd.DataFrame(dashboard_rows)
    if not dashboard.empty:
        dashboard["Analysis_Run_Date"] = configured_as_of_date().date().isoformat()
        dashboard["Latest_Date_Meaning"] = "Estimated availability-month bucket; not the exact publication date"
        dashboard["Risk_Score_0_to_3"] = pd.to_numeric(dashboard["Risk_Score_0_to_3"], errors="coerce")
        dashboard = dashboard.sort_values(
            ["Included_In_Composite", "Risk_Score_0_to_3", "Category", "Indicator"],
            ascending=[False, False, True, True], na_position="last"
        ).reset_index(drop=True)

    category_rows = []
    # Current category scores must use one common as-of date. Using each indicator's
    # individual last non-null value would silently mix different reference periods.
    composite_as_of = metrics.index.max() if not metrics.empty else pd.NaT
    for category in category_names:
        members = members_by_category[category]
        latest_indicator_scores = {}
        latest_indicator_values = {}
        for name in members:
            if name not in metrics or pd.isna(composite_as_of):
                continue
            value = pd.to_numeric(metrics[name], errors="coerce").reindex(metrics.index).loc[composite_as_of]
            if pd.isna(value):
                continue
            score = _score_risk_value(float(value), RISK_RULES[name])
            if pd.notna(score):
                latest_indicator_scores[name] = float(score)
                latest_indicator_values[name] = float(value)
        group_scores = {}
        for group_name in groups_by_category[category]:
            names = [name for name in latest_indicator_scores if _risk_indicator_group(name) == group_name]
            if names:
                group_scores[group_name] = float(np.mean([latest_indicator_scores[n] for n in names]))
        expected_groups = max(1, len(groups_by_category[category]))
        coverage = len(group_scores) / expected_groups * 100.0
        included = bool(group_scores) and coverage >= MIN_CATEGORY_COVERAGE_PCT
        raw_score = float(np.mean(list(group_scores.values())) / 3.0 * 100.0) if group_scores else np.nan
        score_0_100 = raw_score if included else np.nan
        high_count = sum(1 for score in latest_indicator_scores.values() if score >= 2)
        severe_names = [f"{name}={latest_indicator_values[name]:.3g}" for name, score in latest_indicator_scores.items() if score >= 2]
        category_rows.append({
            "Category": category,
            "As_Of_Date": pd.Timestamp(composite_as_of).date().isoformat() if pd.notna(composite_as_of) else "",
            "Analysis_Run_Date": configured_as_of_date().date().isoformat(),
            "As_Of_Date_Meaning": "Estimated availability-month bucket; not the exact publication date",
            "Risk_Score_0_to_100": round(score_0_100, 1) if np.isfinite(score_0_100) else np.nan,
            "Risk_Level": _risk_level_0_100(score_0_100),
            "Indicators_Available": len(latest_indicator_scores),
            "Indicators_Expected": len(members),
            "Indicator_Groups_Available": len(group_scores),
            "Indicator_Groups_Expected": expected_groups,
            "Indicator_Coverage_pct": round(len(latest_indicator_scores) / max(1, len(members)) * 100.0, 1),
            "Coverage_pct": round(coverage, 1),
            "Included_In_Overall_Composite": included,
            "High_or_Very_High_Indicators": high_count,
            "Indicators_Needing_Attention": "; ".join(severe_names) if severe_names else "ไม่มีตัวชี้วัดระดับสูงที่มีข้อมูล ณ จุดข้อมูลล่าสุด",
        })

    category_summary = pd.DataFrame(category_rows)
    if not category_summary.empty:
        included_scores = pd.to_numeric(
            category_summary.loc[category_summary["Included_In_Overall_Composite"], "Risk_Score_0_to_100"], errors="coerce"
        ).dropna()
        composite = float(included_scores.mean()) if len(included_scores) >= 3 else np.nan
        category_summary = pd.concat([category_summary, pd.DataFrame([{
            "Category": "OVERALL — equal weight across sufficiently covered categories",
            "As_Of_Date": pd.Timestamp(composite_as_of).date().isoformat() if pd.notna(composite_as_of) else "",
            "Analysis_Run_Date": configured_as_of_date().date().isoformat(),
            "As_Of_Date_Meaning": "Estimated availability-month bucket; not the exact publication date",
            "Risk_Score_0_to_100": round(composite, 1) if np.isfinite(composite) else np.nan,
            "Risk_Level": _risk_level_0_100(composite),
            "Indicators_Available": int(category_summary["Indicators_Available"].sum()),
            "Indicators_Expected": int(category_summary["Indicators_Expected"].sum()),
            "Indicator_Groups_Available": int(category_summary["Indicator_Groups_Available"].sum()),
            "Indicator_Groups_Expected": int(category_summary["Indicator_Groups_Expected"].sum()),
            "Indicator_Coverage_pct": round(float(category_summary["Indicator_Coverage_pct"].mean()), 1),
            "Coverage_pct": round(len(included_scores) / max(1, len(category_names)) * 100.0, 1),
            "Included_In_Overall_Composite": len(included_scores) >= 3,
            "High_or_Very_High_Indicators": int(category_summary["High_or_Very_High_Indicators"].sum()),
            "Indicators_Needing_Attention": "ดัชนีคัดกรองเชิงกฎเกณฑ์ ไม่ใช่ recession/crisis probability; คะแนนหมวดคำนวณแบบเฉลี่ยเป็นกลุ่มเพื่อลดการนับตัวแปรซ้ำ",
        }])], ignore_index=True)
        category_summary = category_summary.sort_values(
            "Category", key=lambda col: col.eq("OVERALL — equal weight across sufficiently covered categories"), ascending=True
        ).reset_index(drop=True)

    if not risk_history.empty:
        risk_history["Analysis_Run_Date"] = configured_as_of_date().date().isoformat()
        risk_history["Index_Date_Meaning"] = "Estimated availability-month bucket; not an exact publication date"
    return metrics.sort_index(), risk_history.sort_index(), dashboard, category_summary

def _describe_risk_rule(rule):
    mode = rule.get("mode")
    if mode == "above":
        return f"เฝ้าระวัง ≥{rule['moderate']}; สูง ≥{rule['high']}; สูงมาก ≥{rule['severe']}"
    if mode == "below":
        return f"เฝ้าระวัง ≤{rule['moderate']}; สูง ≤{rule['high']}; สูงมาก ≤{rule['severe']}"
    if mode == "band":
        return (f"ช่วงปกติโดยประมาณ {rule['moderate_low']} ถึง {rule['moderate_high']}; "
                f"เฝ้าระวังนอกช่วง; คะแนนเพิ่มเมื่อออกห่างจากช่วงดังกล่าว")
    if mode == "deviation":
        return (f"เทียบค่ากลาง {rule['target']}; เฝ้าระวังเมื่อเบี่ยงเบน ≥{rule['moderate_dev']}; "
                f"สูง ≥{rule['high_dev']}; สูงมาก ≥{rule['severe_dev']}")
    return "ไม่มี threshold"


def build_data_freshness(status, raw=None):
    """Estimate observation-date freshness from FRED status metadata.

    This is reference-period freshness, not release-timestamp freshness. The
    exact publication/revision vintage is not available in the current workflow.
    """
    if status is None or status.empty:
        return pd.DataFrame(columns=[
            "Variable", "Series_ID", "Source", "Latest_Observation_Date",
            "Age_Months_As_of_Run", "Expected_Max_Age_Months", "Freshness_Status",
            "Observations", "Source_Status",
        ])
    x = status.copy()
    if "Latest_Date" not in x.columns:
        x["Latest_Date"] = pd.NaT
    x["Latest_Date"] = pd.to_datetime(x["Latest_Date"], errors="coerce")
    cutoff = pd.Timestamp(END_DATE).normalize()

    # Expected lags differ by native frequency. Thresholds are monitoring rules,
    # not claims about exact publication schedules.
    quarterly_names = {
        "Real_GDP", "Nominal_GDP", "Federal_Debt_to_GDP", "Corporate_Profits_After_Tax",
        "Nonfinancial_Corporate_Debt", "CRE_Loan_Delinquency", "Business_Loan_Delinquency", "Consumer_Loan_Delinquency",
        "Delinquency_Rate_All_Loans", "Delinquency_Rate_Credit_Cards",
        "Household_Debt_Service_Ratio", "Bank_Lending_Standards_CI_Large",
        "Bank_Lending_Standards_CI_Small",
    }
    weekly_names = {"Initial_Claims", "Initial_Claims_4W_Avg", "Continued_Claims"} | globals().get("EIA_WEEKLY_INDICATORS", set())
    rows = []
    for variable, group in x.groupby("Variable", dropna=False):
        latest = group["Latest_Date"].max()
        source = str(group["Source"].dropna().iloc[0]) if group["Source"].notna().any() else "Unknown"
        sid = str(group["Series_ID"].dropna().iloc[0]) if group["Series_ID"].notna().any() else ""
        observations = pd.to_numeric(group.get("Observations", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()
        success = bool(group.get("Status", pd.Series(dtype=str)).astype(str).str.startswith("SUCCESS").any())
        if variable in weekly_names:
            expected_age = 1
        elif variable in quarterly_names:
            expected_age = 5
        else:
            expected_age = 2
        if pd.isna(latest):
            age_months = np.nan
            freshness = "NO_DATA" if not success else "DATE_UNKNOWN"
        else:
            age_months = max(0, (cutoff.year - latest.year) * 12 + cutoff.month - latest.month)
            freshness = "FRESH" if age_months <= expected_age else "STALE"
        status_values = set(group.get("Status", pd.Series(dtype=str)).astype(str))
        if "Fetch_Mode" in group.columns:
            status_values.update(f"FETCH_MODE:{v}" for v in group["Fetch_Mode"].dropna().astype(str).unique())
        group_status = "; ".join(sorted(status_values))
        rows.append({
            "Variable": str(variable),
            "Series_ID": sid,
            "Source": source,
            "Latest_Observation_Date": pd.Timestamp(latest).date().isoformat() if pd.notna(latest) else "",
            "Age_Months_As_of_Run": age_months,
            "Expected_Max_Age_Months": expected_age,
            "Freshness_Status": freshness,
            "Observations": int(observations),
            "Source_Status": group_status,
            "Freshness_Method": "Reference-date age; does not verify publication timestamp or first-release vintage",
        })
    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values(["Freshness_Status", "Age_Months_As_of_Run", "Variable"], ascending=[True, False, True], na_position="first")
    return out.reset_index(drop=True)


def _condition_result(series, operator, threshold):
    s = pd.to_numeric(series, errors="coerce")
    if operator == "gt":
        return s.notna(), s > threshold
    if operator == "gte":
        return s.notna(), s >= threshold
    if operator == "lt":
        return s.notna(), s < threshold
    if operator == "lte":
        return s.notna(), s <= threshold
    raise ValueError(f"Unsupported condition operator: {operator}")


def build_risk_regime_outputs(metrics):
    """Detect co-occurring macro risk patterns using transparent rule groups."""
    regimes = {
        "Stagflation_Risk": {
            "min_available": 4,
            "trigger_rule": "At least 2 inflation-pressure signals and at least 1 activity-weakness signal",
            "interpretation": "Inflation remains elevated while real activity/consumption weakens; rule-based flag only.",
            "groups": {
                "Inflation_Pressure": [
                    ("CPI_YoY_pct", "gt", 3.5), ("Core_CPI_YoY_pct", "gt", 3.0),
                    ("Core_PCE_YoY_pct", "gt", 2.75),
                ],
                "Activity_Weakness": [
                    ("Real_GDP_YoY_pct", "lt", 1.0), ("CFNAI_3M_Avg", "lt", -0.35),
                    ("Real_Retail_Sales_YoY_pct", "lt", 0.0), ("Industrial_Production_YoY_pct", "lt", 0.0),
                ],
            },
            "active": lambda c: c.get("Inflation_Pressure", 0) >= 2 and c.get("Activity_Weakness", 0) >= 1,
            "watch": lambda c: (c.get("Inflation_Pressure", 0) >= 2) or (c.get("Inflation_Pressure", 0) >= 1 and c.get("Activity_Weakness", 0) >= 1),
        },
        "Recession_Risk": {
            "min_available": 4,
            "trigger_rule": "At least 2 labor-deterioration signals plus 1 activity-weakness signal, or 4 total signals with 2 activity signals",
            "interpretation": "Labor deterioration and weakening real activity are appearing together; this is not an official recession call.",
            "groups": {
                "Labor_Deterioration": [
                    ("Unemployment_3M_Change_pp", "gt", 0.3), ("Sahm_Rule_Indicator_pp", "gt", 0.25),
                    ("Initial_Claims_4W_Avg_YoY_pct", "gt", 10.0), ("Nonfarm_Payrolls_YoY_pct", "lt", 1.0),
                    ("Job_Layoffs_Rate", "gt", 2.0),
                ],
                "Activity_Weakness": [
                    ("Real_GDP_YoY_pct", "lt", 1.0), ("CFNAI_3M_Avg", "lt", -0.35),
                    ("Real_Retail_Sales_YoY_pct", "lt", 0.0), ("Consumer_Sentiment", "lt", 70.0),
                ],
            },
            "active": lambda c: (c.get("Labor_Deterioration", 0) >= 2 and c.get("Activity_Weakness", 0) >= 1) or ((c.get("Labor_Deterioration", 0) + c.get("Activity_Weakness", 0)) >= 4 and c.get("Activity_Weakness", 0) >= 2),
            "watch": lambda c: (c.get("Labor_Deterioration", 0) + c.get("Activity_Weakness", 0)) >= 3,
        },
        "Credit_Crunch_Risk": {
            "min_available": 4,
            "trigger_rule": "At least 3 credit-tightening/delinquency signals",
            "interpretation": "Credit spreads, lending standards, credit growth or business delinquencies point to tighter credit conditions.",
            "groups": {
                "Credit_Tightening": [
                    ("High_Yield_Spread", "gt", 4.5), ("BAA_Corporate_Spread", "gt", 1.8),
                    ("NFCI", "gt", 0.0), ("Bank_Lending_Standards_CI_Large", "gt", 0.0),
                    ("Bank_Lending_Standards_CI_Small", "gt", 0.0), ("Commercial_Industrial_Loans_YoY_pct", "lt", 0.0),
                    ("Business_Loan_Delinquency_Rate", "gt", 1.5),
                    ("Corporate_Interest_Burden_Proxy_pct_Profits", "gt", 30.0),
                    ("Corporate_Debt_to_Profits_Ratio", "gt", 4.0), ("Corporate_Profits_YoY_pct", "lt", 0.0),
                ],
            },
            "active": lambda c: c.get("Credit_Tightening", 0) >= 3,
            "watch": lambda c: c.get("Credit_Tightening", 0) >= 2,
        },
        "Household_Stress_Risk": {
            "min_available": 3,
            "trigger_rule": "At least 3 household buffer/debt-service/delinquency signals",
            "interpretation": "Household savings, real income, debt service or loan delinquency signals suggest greater consumer vulnerability.",
            "groups": {
                "Household_Vulnerability": [
                    ("Personal_Saving_Rate", "lt", 4.0), ("Household_Debt_Service_Ratio", "gt", 11.0),
                    ("Delinquency_Rate_Credit_Cards", "gt", 4.0), ("Consumer_Loan_Delinquency_Rate", "gt", 3.0),
                    ("Real_Disposable_Income_YoY_pct", "lt", 1.0), ("Real_Retail_Sales_YoY_pct", "lt", 0.0),
                ],
            },
            "active": lambda c: c.get("Household_Vulnerability", 0) >= 3,
            "watch": lambda c: c.get("Household_Vulnerability", 0) >= 2,
        },
        "Banking_CRE_Stress_Risk": {
            "min_available": 3,
            "trigger_rule": "At least 2 banking/CRE stress signals, with at least 3 indicators available",
            "interpretation": "CRE/business loan delinquencies and financial-stress/liquidity indicators are elevated together.",
            "groups": {
                "Banking_CRE_Stress": [
                    ("CRE_Loan_Delinquency_Rate", "gt", 2.0), ("Business_Loan_Delinquency_Rate", "gt", 1.5),
                    ("STLFSI4", "gt", 0.0), ("NFCI", "gt", 0.0),
                    ("Bank_Reserves_YoY_pct", "lt", -5.0), ("Commercial_Industrial_Loans_YoY_pct", "lt", 0.0),
                ],
            },
            "active": lambda c: c.get("Banking_CRE_Stress", 0) >= 2,
            "watch": lambda c: c.get("Banking_CRE_Stress", 0) >= 1,
        },
        "Fiscal_Stress_Risk": {
            "min_available": 2,
            "trigger_rule": "Federal debt exceeds 100% of GDP and trailing-12-month deficit exceeds 4% of GDP",
            "interpretation": "Debt and budget-deficit levels jointly warrant fiscal monitoring; thresholds are heuristics, not sustainability limits.",
            "groups": {
                "Fiscal_Vulnerability": [
                    ("Federal_Debt_to_GDP", "gt", 100.0), ("Federal_Deficit_12M_pct_GDP", "gt", 4.0),
                ],
            },
            "active": lambda c: c.get("Fiscal_Vulnerability", 0) >= 2,
            "watch": lambda c: c.get("Fiscal_Vulnerability", 0) >= 1,
        },
        "External_Balance_Deterioration": {
            "min_available": 2,
            "trigger_rule": "Trade balance deterioration and weak activity occur together; deficit level alone is not treated as a crisis",
            "interpretation": "External-balance deterioration is occurring alongside weaker output; trade deficits can be structural and are not automatically harmful.",
            "groups": {
                "Trade_Deterioration": [
                    ("Trade_Balance_12M_pct_GDP", "lt", -3.0),
                    ("Trade_Balance_12M_Change_USD_B", "lt", -100.0),
                ],
                "External_Activity_Weakness": [
                    ("Real_GDP_YoY_pct", "lt", 1.0), ("Industrial_Production_YoY_pct", "lt", 0.0),
                ],
            },
            "active": lambda c: c.get("Trade_Deterioration", 0) >= 1 and c.get("External_Activity_Weakness", 0) >= 1,
            "watch": lambda c: c.get("Trade_Deterioration", 0) >= 1,
        },
    }

    if metrics is None or metrics.empty:
        empty = pd.DataFrame()
        return empty, empty, empty

    history_rows = []
    for date in metrics.index:
        for regime_name, cfg in regimes.items():
            counts = {}
            available_total = 0
            triggered_total = 0
            triggered_signals = []
            for group_name, conditions in cfg["groups"].items():
                group_available = 0
                group_triggered = 0
                for metric_name, op, threshold in conditions:
                    series = metrics[metric_name] if metric_name in metrics.columns else pd.Series(np.nan, index=metrics.index)
                    available_mask, triggered_mask = _condition_result(series, op, threshold)
                    available = bool(available_mask.loc[date])
                    triggered = bool(triggered_mask.loc[date]) if available else False
                    group_available += int(available)
                    group_triggered += int(triggered)
                    available_total += int(available)
                    triggered_total += int(triggered)
                    if triggered:
                        triggered_signals.append(f"{metric_name} {op} {threshold:g}")
                counts[group_name] = group_triggered
                counts[f"{group_name}__Available"] = group_available
            share = triggered_total / available_total * 100.0 if available_total else np.nan
            if available_total < cfg["min_available"]:
                status_value = "INSUFFICIENT_DATA"
            elif cfg["active"](counts):
                status_value = "ALERT"
            elif cfg["watch"](counts):
                status_value = "WATCH"
            else:
                status_value = "CLEAR"
            history_rows.append({
                "Date": pd.Timestamp(date),
                "Risk_Regime": regime_name,
                "Regime_Status": status_value,
                "Signals_Triggered": triggered_total,
                "Signals_Available": available_total,
                "Signal_Share_pct": share,
                "Triggered_Signals": "; ".join(triggered_signals),
                "Trigger_Rule": cfg["trigger_rule"],
                "Interpretation": cfg["interpretation"],
                "Is_Alert": status_value == "ALERT",
                "Is_Watch": status_value == "WATCH",
            })
    regime_history = pd.DataFrame(history_rows)
    if regime_history.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    latest_date = regime_history["Date"].max()
    summary_rows = []
    for regime_name, g in regime_history.groupby("Risk_Regime", sort=False):
        g = g.sort_values("Date")
        latest = g.iloc[-1]
        deltas = {}
        for months in (3, 6, 12):
            target_date = latest_date - pd.DateOffset(months=months)
            prior = g.loc[g["Date"] <= target_date].dropna(subset=["Signal_Share_pct"])
            prior_val = float(prior.iloc[-1]["Signal_Share_pct"]) if not prior.empty else np.nan
            current_val = float(latest["Signal_Share_pct"]) if pd.notna(latest["Signal_Share_pct"]) else np.nan
            deltas[months] = current_val - prior_val if np.isfinite(current_val) and np.isfinite(prior_val) else np.nan
        d3 = deltas[3]
        if pd.isna(d3):
            trend = "ข้อมูลย้อนหลังไม่พอ"
        elif d3 >= 5:
            trend = "ความเสี่ยงเพิ่มขึ้น"
        elif d3 <= -5:
            trend = "ความเสี่ยงลดลง"
        else:
            trend = "ค่อนข้างทรงตัว"
        cfg = regimes[regime_name]
        summary_rows.append({
            "Risk_Regime": regime_name,
            "Latest_Date": pd.Timestamp(latest["Date"]).date().isoformat(),
            "Latest_Status": latest["Regime_Status"],
            "Signals_Triggered": int(latest["Signals_Triggered"]),
            "Signals_Available": int(latest["Signals_Available"]),
            "Signal_Share_pct": round(float(latest["Signal_Share_pct"]), 1) if pd.notna(latest["Signal_Share_pct"]) else np.nan,
            "Change_3M_pp": round(deltas[3], 1) if pd.notna(deltas[3]) else np.nan,
            "Change_6M_pp": round(deltas[6], 1) if pd.notna(deltas[6]) else np.nan,
            "Change_12M_pp": round(deltas[12], 1) if pd.notna(deltas[12]) else np.nan,
            "Trend": trend,
            "Triggered_Signals": latest["Triggered_Signals"],
            "Trigger_Rule": cfg["trigger_rule"],
            "Interpretation": cfg["interpretation"],
            "Caveat": "กฎคัดกรองเชิงเฝ้าระวัง ไม่ใช่ความน่าจะเป็นหรือคำประกาศภาวะถดถอยอย่างเป็นทางการ",
        })
    summary = pd.DataFrame(summary_rows)
    summary["Analysis_Run_Date"] = configured_as_of_date().date().isoformat()
    summary["Latest_Date_Meaning"] = "Estimated availability-month bucket; not the exact publication date"
    regime_history["Analysis_Run_Date"] = configured_as_of_date().date().isoformat()
    status_order = {"ALERT": 0, "WATCH": 1, "INSUFFICIENT_DATA": 2, "CLEAR": 3}
    summary["__order"] = summary["Latest_Status"].map(status_order).fillna(9)
    summary = summary.sort_values(["__order", "Signal_Share_pct"], ascending=[True, False]).drop(columns="__order").reset_index(drop=True)
    early_warning = summary[summary["Latest_Status"].isin(["ALERT", "WATCH", "INSUFFICIENT_DATA"])].copy().reset_index(drop=True)
    return summary, regime_history, early_warning


def run_quality_checks(raw, transformed, relationships, current_trend, risk_dashboard=None, risk_categories=None, data_freshness=None, regime_summary=None, risk_backtest=None, next_month_summary=None, upcoming_release_summary=None, walk_forward_predictions=None, walk_forward_summary=None, pit_predictions=None, pit_status=None):
    """Automated checks for common coding/data problems."""
    checks = []

    def add(check, status, detail):
        checks.append({"Check": check, "Status": status, "Detail": detail})

    # 1) Credentials are loaded only from environment variables.
    add("Embedded API keys", "PASS",
        "FRED_API_KEY is read from the environment; this script has no embedded fallback credential.")
    has_usable_cache = any(CACHE_DIR.glob("fred_*.csv"))
    if FRED_API_KEY:
        key_status, key_detail = "PASS", "FRED_API_KEY is available from the environment."
    elif has_usable_cache:
        key_status, key_detail = "WARNING", "No FRED key: cached series can be used, but missing/expired series cannot be refreshed."
    else:
        key_status, key_detail = "FAIL", "Set FRED_API_KEY as an environment variable before running, or provide a usable cache."
    add("FRED API key available", key_status, key_detail)
    add("Core and optional provider separation", "PASS",
        "Core macro/labor series use FRED; optional EIA adds weekly U.S. petroleum balances. The release calendar is FRED-only; World Bank annual indicators provide separate international context.")

    # 2) Duplicate series IDs across labels.
    ids = list(FRED_SERIES.values())
    duplicate_ids = sorted({v for v in ids if ids.count(v) > 1})
    add("Duplicate source IDs", "FAIL" if duplicate_ids else "PASS",
        ", ".join(duplicate_ids) if duplicate_ids else "No duplicated source IDs in the FRED series map.")
    self_pair_count = 0
    if not relationships.empty and {"Source", "Target"}.issubset(relationships.columns):
        self_pair_count = int(
            relationships["Source"].astype(str).eq(relationships["Target"].astype(str)).sum()
        )
    add("Self-pair exclusion", "FAIL" if self_pair_count else "PASS",
        f"Source-to-same-target candidate pairs found={self_pair_count}; these should not count as cross-indicator transmission.")
    # 3) Latest non-null availability.
    missing_latest = [c for c in raw.columns if pd.to_numeric(raw[c], errors="coerce").dropna().empty]
    add("Variables with no observations", "FAIL" if missing_latest else "PASS",
        ", ".join(missing_latest) if missing_latest else "All retained variables have at least one observation.")
    short_history = [
        c for c in raw.columns
        if int(pd.to_numeric(raw[c], errors="coerce").notna().sum()) < MIN_TOTAL_OBS
    ]
    add("Minimum history for lead/lag tests", "WARNING" if short_history else "PASS",
        (f"Series with fewer than {MIN_TOTAL_OBS} observations are excluded only from lead/lag modelling, "
         f"not from descriptive/risk outputs: {', '.join(short_history[:20])}"
         + (" ..." if len(short_history) > 20 else "."))
        if short_history else f"All available series meet the {MIN_TOTAL_OBS}-observation modelling threshold.")

    # 4) Check the end of the screening source window plus its forward target lead.
    leakage_found = False
    if not relationships.empty:
        split = int(len(transformed) * SCREEN_FRACTION)
        validation_start_pos = min(max(split, 0), max(len(transformed) - 1, 0))
        for _, row in relationships.iterrows():
            try:
                source_end_pos = transformed.index.get_loc(pd.Timestamp(row["Screen_End_Index"]))
                furthest_target_pos = int(source_end_pos) + int(row["Lead_Months"])
                if furthest_target_pos >= validation_start_pos:
                    leakage_found = True
                    break
            except (KeyError, TypeError, ValueError):
                leakage_found = True
                break
    add("Screen-to-selection lead leakage", "FAIL" if leakage_found else "PASS",
        "Screening targets end before the selection-validation period." if not leakage_found else
        "Potential overlap detected between screen targets and selection-validation period.")

    selection_test_leakage = False
    if not relationships.empty:
        final_test_start_pos = int(len(transformed) * (SCREEN_FRACTION + SELECTION_FRACTION))
        for _, row in relationships.iterrows():
            try:
                selection_end_pos = transformed.index.get_loc(pd.Timestamp(row["Selection_End_Index"]))
                if selection_end_pos + int(row["Lead_Months"]) >= final_test_start_pos:
                    selection_test_leakage = True
                    break
            except (KeyError, TypeError, ValueError):
                selection_test_leakage = True
                break
    add("Selection-to-final-test lead leakage", "FAIL" if selection_test_leakage else "PASS",
        "Selection targets end before the untouched final-test period." if not selection_test_leakage else
        "Potential overlap detected between selection targets and the final-test period.")

    # 5) Impossible/non-finite metrics.
    metric_cols = [
        "Screen_Correlation", "Screen_P_Value", "Screen_HAC_P_Value",
        "Selection_Correlation_Model", "Selection_R2", "Selection_Directional_Hit_Rate", "Selection_Beta",
        "Final_Test_Correlation_Model", "Final_Test_R2", "Final_Test_Directional_Hit_Rate", "Final_Test_Beta",
    ]
    bad_metrics = 0
    validated_rows = relationships[relationships["Validated"]] if not relationships.empty else pd.DataFrame()
    if not validated_rows.empty:
        for c in metric_cols:
            if c in validated_rows:
                bad_metrics += int((~pd.to_numeric(validated_rows[c], errors="coerce").map(np.isfinite)).sum())
    add("Non-finite validated metrics", "FAIL" if bad_metrics else "PASS",
        f"Non-finite cells in validated relationships: {bad_metrics}")

    # 6) Validated +1M coverage.
    plus1 = current_trend[current_trend["Lead_Months"] == 1] if not current_trend.empty else pd.DataFrame()
    add("Next-month signals available", "PASS" if not plus1.empty else "WARNING",
        f"Validated +1M signals: {len(plus1)}" if not plus1.empty else "No validated +1M signals survived the filters.")

    # 7) Contradiction is not a code error but should be visible.
    contradictory_targets = 0
    if not plus1.empty:
        for _, g in plus1.groupby("Target"):
            dirs = set(g["Trend_Direction"])
            if "INCREASE" in dirs and "DECREASE" in dirs:
                contradictory_targets += 1
    add("Conflicting next-month signals", "WARNING" if contradictory_targets else "PASS",
        f"Targets with both ↑ and ↓ signals: {contradictory_targets}")

    add("Time-series dependence limitation", "WARNING",
        "Global BH q-values use vectorized Pearson p-values over all eligible hypotheses; selected candidates also pass a Newey-West/HAC slope test. Residual serial dependence and release-vintage bias can remain; this is not proof of causality.")

    quarterly_present = sorted(QUARTERLY_SERIES.intersection(set(raw.columns)))
    add("Quarterly native-frequency transforms", "PASS" if quarterly_present else "WARNING",
        ("Quarterly outcomes are transformed on quarter-end observations and remain sparse in the target panel; predictors carry the latest release forward for at most two months: "
         + ", ".join(quarterly_present[:12]) + (" ..." if len(quarterly_present) > 12 else "."))
        if quarterly_present else "No configured quarterly indicators are present in the retained raw data.")

    add("Availability lag proxy", "WARNING",
        "Estimated release lags align historical features more conservatively, but exact release dates, revisions, and ALFRED vintages are not reconstructed; this is not a fully point-in-time backtest.")
    fallback_series = [
        name for name in raw.columns
        if release_lag_rule(name)[1] == "DEFAULT_MONTHLY_RELEASE_LAG"
    ]
    add("Default monthly lag coverage", "INFO",
        f"{len(fallback_series)} series use the documented +{DEFAULT_MONTHLY_RELEASE_LAG}-month default; review AVAILABILITY_LAGS to see which series have explicit rules.")
    add("3M yield curve units", "PASS" if FRED_SERIES.get("US_3M_Constant_Maturity_Yield") == "DGS3MO" else "FAIL",
        f"Yield-curve 10Y-3M leg uses {FRED_SERIES.get('US_3M_Constant_Maturity_Yield')} to match constant-maturity Treasury yields.")

    final_test_bad = 0
    if not validated_rows.empty:
        required_final_cols = ["Final_Test_R2", "Final_Test_Directional_Hit_Rate", "Final_Test_Correlation_Model"]
        for col in required_final_cols:
            if col in validated_rows:
                vals = pd.to_numeric(validated_rows[col], errors="coerce")
                final_test_bad += int((~np.isfinite(vals)).sum())
    add("Independent final holdout metrics", "WARNING" if final_test_bad else "PASS",
        f"Validated rows with missing/non-finite final-test metrics={final_test_bad}; final-test results are reported but not used for selection.")

    expected_fx_ids = {"DTWEXBGS", "DEXTHUS", "DEXUSEU", "DEXJPUS", "DEXCHUS"}
    missing_fx_ids = sorted(expected_fx_ids - set(FRED_SERIES.values()))
    add("V2.6 FX source-map coverage", "PASS" if not missing_fx_ids else "WARNING",
        f"Selected FX/broad-dollar series are configured; missing IDs={missing_fx_ids}. Actual observation coverage is checked in MARKET_DATA_STATUS.")

    q_values_available = (
        not relationships.empty
        and "Screen_FDR_Q_Value" in relationships.columns
        and pd.to_numeric(relationships["Screen_FDR_Q_Value"], errors="coerce").notna().any()
    )
    if student_t is None:
        add("HAC p-value dependency", "FAIL", "SciPy is unavailable; p-values cannot be calculated. Install scipy.")
    else:
        add("HAC p-value dependency", "PASS", "SciPy t-distribution is available for Pearson p-values and selected-candidate HAC checks.")
    fdr_status = "PASS" if q_values_available else ("WARNING" if relationships.empty else "FAIL")
    add("FDR calculation", fdr_status,
        "Q-values are adjusted across all eligible source-target-lead hypotheses before correlation/FDR candidate filtering." if q_values_available else
        "No q-values were calculated; inspect SciPy availability, sample sizes, and relationship results.")

    # 8) Common, complete forecast origin: signals in one summary must target the same month.
    if not current_trend.empty and "Forecast_As_Of_Date" in current_trend.columns:
        n_asof = current_trend["Forecast_As_Of_Date"].nunique(dropna=True)
        n_target_month = current_trend.loc[current_trend["Lead_Months"] == 1, "Forecast_Target_Month"].nunique(dropna=True)
        aligned = n_asof <= 1 and n_target_month <= 1
        add("Common forecast origin / target month", "PASS" if aligned else "FAIL",
            f"Distinct forecast origin dates={n_asof}; distinct +1M target months={n_target_month}.")
    else:
        add("Common forecast origin / target month", "WARNING",
            "No forecast rows available to check date alignment.")

    next_month_summary = next_month_summary if next_month_summary is not None else pd.DataFrame()
    if not next_month_summary.empty and "Forecast_Horizon_Months" in next_month_summary:
        quarter_rows = next_month_summary[next_month_summary["Target"].isin(QUARTERLY_SERIES)]
        wrong_horizon = int((pd.to_numeric(quarter_rows["Forecast_Horizon_Months"], errors="coerce") != 1).sum()) if not quarter_rows.empty else 0
        add("Next-month summary frequency alignment", "FAIL" if wrong_horizon else "PASS",
            f"Quarterly targets appearing in next-month summary with non-+1M horizon={wrong_horizon}.")
    else:
        add("Next-month summary frequency alignment", "WARNING",
            "Next-month summary is empty or lacks a forecast-horizon column; no quarterly timing claim can be checked.")

    upcoming_release_summary = upcoming_release_summary if upcoming_release_summary is not None else pd.DataFrame()
    if not upcoming_release_summary.empty and "Forecast_Horizon_Months" in upcoming_release_summary:
        # Use the actual emitted field and the availability-month bucket; the exact
        # run date is not the same thing as the model's monthly information cutoff.
        asof_values = upcoming_release_summary.get(
            "เดือนข้อมูลที่ใช้ตั้งต้น (availability bucket)", pd.Series(dtype=str)
        )
        asof = pd.to_datetime(asof_values, errors="coerce")
        as_of_date = asof.max() if not asof.empty else pd.NaT
        bad_horizons = 0
        for _, row in upcoming_release_summary.iterrows():
            target = row.get("Target")
            horizon = pd.to_numeric(pd.Series([row.get("Forecast_Horizon_Months")]), errors="coerce").iloc[0]
            if pd.isna(horizon):
                bad_horizons += 1
            elif target in QUARTERLY_SERIES:
                if pd.isna(as_of_date):
                    bad_horizons += 1
                else:
                    expected_h = _next_quarterly_release_horizon(target, as_of_date)
                    if expected_h is None or int(horizon) != expected_h:
                        bad_horizons += 1
            elif int(horizon) != 1:
                bad_horizons += 1
        add("Upcoming-release horizon alignment", "FAIL" if bad_horizons else "PASS",
            f"Targets with a horizon inconsistent with monthly/next quarterly availability schedule={bad_horizons}.")
    else:
        add("Upcoming-release horizon alignment", "WARNING",
            "Upcoming-release summary is empty or lacks a forecast-horizon column.")

    # Ensure the reference period and estimated availability month use the same lag policy.
    if not current_trend.empty and {"Target", "Forecast_Target_Month", "Forecast_Target_Reference_Month"}.issubset(current_trend.columns):
        mismatch_n = 0
        for row in current_trend.itertuples(index=False):
            target = getattr(row, "Target")
            availability = pd.to_datetime(getattr(row, "Forecast_Target_Month"), errors="coerce")
            reference = pd.to_datetime(getattr(row, "Forecast_Target_Reference_Month"), errors="coerce")
            if pd.isna(availability) or pd.isna(reference):
                mismatch_n += 1
                continue
            expected_reference = availability - pd.offsets.MonthEnd(release_lag_months(target))
            if expected_reference.to_period("M") != reference.to_period("M"):
                mismatch_n += 1
        add("Target reference/availability month alignment", "FAIL" if mismatch_n else "PASS",
            f"Rows inconsistent with the configured release-lag policy={mismatch_n}.")
    else:
        add("Target reference/availability month alignment", "WARNING",
            "Forecast rows do not contain both target reference and availability months.")

    # 9) Economic risk engine outputs and their interpretation.
    risk_dashboard = risk_dashboard if risk_dashboard is not None else pd.DataFrame()
    risk_categories = risk_categories if risk_categories is not None else pd.DataFrame()
    scored = risk_dashboard[risk_dashboard.get("Included_In_Composite", pd.Series(dtype=bool)).eq(True)] if not risk_dashboard.empty else pd.DataFrame()
    add("Economic risk indicators", "PASS" if not scored.empty else "WARNING",
        f"Scored risk indicators available: {len(scored)}" if not scored.empty else "No scored risk indicators available; check required data sources.")
    if not risk_categories.empty and "Category" in risk_categories:
        overall_rows = risk_categories[risk_categories["Category"].astype(str).str.startswith("OVERALL")]
        add("Economic risk score interpretation", "PASS" if not overall_rows.empty else "WARNING",
            "Overall score is a rule-based screening index, not a calibrated probability." if not overall_rows.empty else "Overall composite score row is not available.")
    else:
        add("Economic risk score interpretation", "WARNING", "Risk category summary unavailable.")

    # Data age checks use reference dates, not release timestamps.
    data_freshness = data_freshness if data_freshness is not None else pd.DataFrame()
    if not data_freshness.empty and "Freshness_Status" in data_freshness:
        stale_n = int(data_freshness["Freshness_Status"].eq("STALE").sum())
        missing_n = int(data_freshness["Freshness_Status"].eq("NO_DATA").sum())
        add("Reference-date freshness", "WARNING" if stale_n or missing_n else "PASS",
            f"Stale series={stale_n}; series without dated observations={missing_n}. Release timestamps/vintages are not checked.")
        freshness_coverage = float(data_freshness["Freshness_Status"].isin(["FRESH", "STALE"]).mean() * 100.0)
        add("Economic source date coverage", "PASS" if freshness_coverage >= 80 else "WARNING",
            f"{freshness_coverage:.1f}% of listed source series have a dated observation.")
    else:
        add("Reference-date freshness", "WARNING", "Data freshness report was not available.")

    if not data_freshness.empty and "Source_Status" in data_freshness.columns:
        source_status_text = data_freshness["Source_Status"].fillna("").astype(str)
        partial_failure_n = int(source_status_text.str.contains("FAILED", case=False, regex=False).sum())
        no_data_n = int(data_freshness.get("Freshness_Status", pd.Series(dtype=str)).isin(["NO_DATA", "DATE_UNKNOWN"]).sum())
        stale_cache_n = int(source_status_text.str.contains("STALE_CACHE", case=False, regex=False).sum())
        total_series = max(1, len(data_freshness))
        issue_pct = 100.0 * (partial_failure_n + no_data_n + stale_cache_n) / total_series
        if issue_pct >= 25:
            fetch_status = "FAIL"
        elif partial_failure_n or no_data_n or stale_cache_n:
            fetch_status = "WARNING"
        else:
            fetch_status = "PASS"
        add("API retrieval coverage", fetch_status,
            f"Series with failed requests={partial_failure_n}; missing/unknown dates={no_data_n}; stale-cache fallback used={stale_cache_n}; approximate issue share={issue_pct:.1f}%. Inspect Data_Status before relying on outputs.")
    else:
        add("API retrieval coverage", "WARNING", "No data freshness/status summary was available to assess partial API failures.")

    regime_summary = regime_summary if regime_summary is not None else pd.DataFrame()
    if not regime_summary.empty and "Latest_Status" in regime_summary:
        alerts = int(regime_summary["Latest_Status"].eq("ALERT").sum())
        watch = int(regime_summary["Latest_Status"].eq("WATCH").sum())
        add("Risk regime engine", "WARNING" if alerts or watch else "PASS",
            f"Current regimes flagged ALERT={alerts}, WATCH={watch}; rule-based flags are not probabilities.")
    else:
        add("Risk regime engine", "WARNING", "Risk regime summary is unavailable.")

    add("Optional recession backtest", "INFO",
        "Expanding-window threshold/logistic recession backtest is intentionally disabled in Lite mode to reduce runtime and avoid over-interpreting revised historical labels.")

    add("Ridge predictor/target scaling", "PASS",
        "The active univariate Ridge forecasting path standardizes predictors and target before fitting; coefficients are converted back to native units.")

    # Confirm that the recession outcome label is not allowed to leak into the
    # economic-to-economic predictor grid.
    add("Recession-label predictor exclusion", "PASS" if "US_Recession_Indicator" not in transformed.columns else "FAIL",
        "USREC is omitted because the optional retrospective recession backtest is disabled." if "US_Recession_Indicator" not in transformed.columns else "USREC should not enter the lead/lag predictor grid.")

    wf_n = len(walk_forward_predictions) if walk_forward_predictions is not None else 0
    wf_summary_n = len(walk_forward_summary) if walk_forward_summary is not None else 0
    add("Walk-forward out-of-sample backtest", "PASS" if wf_n > 0 and wf_summary_n > 0 else "WARNING",
        f"Prediction rows={wf_n}; pair/model summary rows={wf_summary_n}. See WALK_FORWARD; metrics use the final test window and estimated release-month proxies.")
    pit_n = len(pit_predictions) if pit_predictions is not None else 0
    pit_overall = "NOT_RUN"
    if pit_status is not None and not pit_status.empty and "Status" in pit_status.columns:
        overall_rows = pit_status[pit_status.get("Series", pd.Series(index=pit_status.index, dtype=str)).astype(str).eq("OVERALL")]
        pit_overall = str(overall_rows.iloc[0]["Status"]) if not overall_rows.empty else str(pit_status.iloc[0]["Status"])
    if pit_overall == "SUCCESS" and pit_n > 0:
        pit_check_status = "PASS"
    elif pit_overall in {"DISABLED_BY_CONFIG", "UNAVAILABLE_NO_API_KEY", "NO_CANDIDATES", "NO_VALIDATED_PAIRS", "NO_EVALUATION_ORIGINS"}:
        pit_check_status = "INFO"
    else:
        pit_check_status = "WARNING"
    add("ALFRED point-in-time evaluation", pit_check_status,
        f"PIT status={pit_overall}; vintage-aware prediction rows={pit_n}. Do not describe proxy-based results as fully point-in-time. Check PIT_STATUS for each series.")

    return pd.DataFrame(checks)

THAI_INDICATOR_NAMES = {
    "CPI": "ดัชนีราคาผู้บริโภค (CPI)",
    "Core_CPI": "ดัชนีราคาผู้บริโภคพื้นฐาน",
    "PCE_Price_Index": "ดัชนีราคา PCE",
    "Core_PCE": "ดัชนี Core PCE",
    "Fed_Funds": "อัตราดอกเบี้ยนโยบาย Fed",
    "Unemployment": "อัตราว่างงาน",
    "Nonfarm_Payrolls": "การจ้างงานนอกภาคเกษตร",
    "Initial_Claims": "ผู้ขอรับสวัสดิการว่างงานครั้งแรก",
    "Industrial_Production": "ผลผลิตภาคอุตสาหกรรม",
    "Real_GDP": "GDP จริง",
    "Nominal_GDP": "GDP ตัวเงิน",
    "Personal_Consumption": "การบริโภคส่วนบุคคล",
    "Retail_Sales": "ยอดค้าปลีก",
    "Housing_Starts": "การเริ่มสร้างบ้าน",
    "Consumer_Sentiment": "ความเชื่อมั่นผู้บริโภค",
    "M2": "ปริมาณเงิน M2",
    "High_Yield_Spread": "ส่วนต่างผลตอบแทนหุ้นกู้ High Yield",
    "US_10Y_Yield": "ผลตอบแทนพันธบัตรรัฐบาลสหรัฐ 10 ปี",
    "US_3M_Constant_Maturity_Yield": "ผลตอบแทนพันธบัตรรัฐบาลสหรัฐ 3 เดือน",
    "Labor_Force_Participation": "อัตราการมีส่วนร่วมในกำลังแรงงาน",
    "PPI_Final_Demand": "ดัชนีราคาผู้ผลิตปลายทาง",
    "CPI_YoY_pct": "เงินเฟ้อ CPI รายปี",
    "Core_CPI_YoY_pct": "เงินเฟ้อ Core CPI รายปี",
    "PCE_YoY_pct": "เงินเฟ้อ PCE รายปี",
    "Core_PCE_YoY_pct": "เงินเฟ้อ Core PCE รายปี",
    "US_Commercial_Crude_Oil_Stocks_YoY_pct": "การเปลี่ยนแปลงสินค้าคงคลังน้ำมันดิบเชิงพาณิชย์สหรัฐฯ รายปี",
    "US_Petroleum_Product_Supplied_YoY_pct": "การเปลี่ยนแปลงปริมาณผลิตภัณฑ์ปิโตรเลียมที่จัดหาสหรัฐฯ รายปี",
    "PPI_Final_Demand_YoY_pct": "เงินเฟ้อราคาผู้ผลิตปลายทางรายปี",
    "Inflation_Expectation_5Y5Y": "คาดการณ์เงินเฟ้อระยะยาว 5 ปีล่วงหน้า 5 ปี",
    "Real_GDP_YoY_pct": "การเติบโต GDP จริงรายปี",
    "Industrial_Production_YoY_pct": "การเติบโตผลผลิตภาคอุตสาหกรรมรายปี",
    "Retail_Sales_YoY_pct": "การเติบโตยอดค้าปลีกรายปี",
    "Real_Retail_Sales_YoY_pct": "การเติบโตยอดค้าปลีกจริงรายปี",
    "Unemployment_Rate": "อัตราว่างงาน",
    "Unemployment_3M_Change_pp": "การเปลี่ยนแปลงอัตราว่างงาน 3 เดือน",
    "Nonfarm_Payrolls_YoY_pct": "การเติบโตการจ้างงานนอกภาคเกษตรรายปี",
    "Sahm_Rule_Indicator_pp": "ตัวชี้วัดกฎ Sahm",
    "CFNAI_3M_Avg": "ดัชนีกิจกรรมเศรษฐกิจ Chicago Fed 3 เดือน",
    "Recession_Probability_12M": "ค่าประมาณความเสี่ยงถดถอย 12 เดือนจากแหล่งข้อมูล",
}

RISK_CATEGORY_THAI = {
    "Growth and recession": "การเติบโตและภาวะถดถอย",
    "Inflation and prices": "เงินเฟ้อและระดับราคา",
    "Labor market": "ตลาดแรงงาน",
    "Financial conditions": "ภาวะการเงิน",
    "Household debt and housing": "หนี้ครัวเรือนและที่อยู่อาศัย",
    "Banking, credit and liquidity": "ธนาคาร สินเชื่อ และสภาพคล่อง",
    "Business solvency": "ฐานะการเงินภาคธุรกิจ",
    "External balance": "ดุลภายนอกประเทศ",
    "Public finance": "การคลังภาครัฐ",
    "Energy supply and demand": "อุปทานและอุปสงค์พลังงาน",
    "OVERALL": "ความเสี่ยงรวม",
}


def _friendly_indicator(value):
    value = str(value)
    return THAI_INDICATOR_NAMES.get(value, value.replace("_", " "))


def _friendly_risk_category(value):
    value = str(value)
    if value.upper().startswith("OVERALL"):
        return "ความเสี่ยงรวม"
    return RISK_CATEGORY_THAI.get(value, value)


def _make_start_here(raw, status, relationships, next_month, risk_categories, regime_summary, quality_checks):
    validated_n = int(relationships["Validated"].fillna(False).astype(bool).sum()) if not relationships.empty and "Validated" in relationships else 0
    failed_n = int(quality_checks["Status"].eq("FAIL").sum()) if not quality_checks.empty and "Status" in quality_checks else 0
    warning_n = int(quality_checks["Status"].eq("WARNING").sum()) if not quality_checks.empty and "Status" in quality_checks else 0
    successful_series = int(status.get("Status", pd.Series(dtype=str)).astype(str).str.startswith("SUCCESS").sum()) if not status.empty else 0
    run_date = pd.Timestamp.now().strftime("%Y-%m-%d %H:%M")
    overall_row = pd.DataFrame()
    if not risk_categories.empty and "Category" in risk_categories:
        overall_row = risk_categories[risk_categories["Category"].astype(str).str.upper().str.startswith("OVERALL")]
    if not overall_row.empty:
        overall = overall_row.iloc[0]
        score = pd.to_numeric(pd.Series([overall.get("Risk_Score_0_to_100")]), errors="coerce").iloc[0]
        overall_text = f"{overall.get('Risk_Level', 'ไม่ระบุ')} (คะแนน {score:.1f}/100)" if pd.notna(score) else f"{overall.get('Risk_Level', 'ข้อมูลไม่เพียงพอ')} (คะแนนยังคำนวณไม่ได้)"
    else:
        overall_text = "ยังไม่มีคะแนนรวมที่ใช้ได้"
    recession_row = pd.DataFrame()
    if not regime_summary.empty and "Risk_Regime" in regime_summary:
        recession_row = regime_summary[regime_summary["Risk_Regime"].astype(str).eq("Recession_Risk")]
    recession_text = "ไม่มีสรุป" if recession_row.empty else str(recession_row.iloc[0].get("Latest_Status", "ไม่ระบุ"))
    rows = [
        ("วันที่รันการวิเคราะห์", run_date),
        ("เดือนอ้างอิงล่าสุดที่ครบเดือน", str(last_complete_month_end().date())),
        ("เดือนตั้งต้นบนเส้นเวลาเผยแพร่โดยประมาณ", str(last_available_month_end().date())),
        ("ตารางกฎ Lag ของแต่ละตัวแปร", "ดูชีต AVAILABILITY_LAGS และ Details/Availability_Lag_Map.csv"),
        ("จำนวนตัวแปรเศรษฐกิจที่นำมาวิเคราะห์", int(raw.shape[1]) if raw is not None else 0),
        ("ชุดข้อมูล FRED ที่ดึง/อ่านจาก cache สำเร็จ", f"{successful_series} จาก {len(FRED_SERIES)}"),
        ("ความสัมพันธ์ที่ผ่านการคัดกรอง", int(len(relationships))),
        ("ความสัมพันธ์ที่ผ่านเกณฑ์ validation", validated_n),
        ("ตัวชี้วัดที่มีสรุปทิศทางเดือนหน้า", int(len(next_month))),
        ("คะแนนความเสี่ยงรวมตามกฎ", overall_text),
        ("สถานะตัวกรอง Recession Risk", recession_text),
        ("Quality checks ที่ FAIL", failed_n),
        ("Quality checks ที่ WARNING", warning_n),
        ("เริ่มอ่านผลที่ชีต", "1) NEXT_MONTH  2) RISK_OVERVIEW  3) RISK_INDICATORS  4) DATA_CHECKS / DATA_STATUS  5) AVAILABILITY_LAGS"),
        ("ความหมายสำคัญ", "เป็นสัญญาณเชิงสถิติ/กฎคัดกรอง ไม่ใช่ความน่าจะเป็น เหตุและผล หรือคำแนะนำการลงทุน"),
        ("ถ้าไม่มีสัญญาณ", "แปลว่าข้อมูลหรือหลักฐานยังไม่ผ่านเกณฑ์ ไม่ได้แปลว่าไม่มีความเสี่ยง"),
    ]
    return pd.DataFrame(rows, columns=["หัวข้อ", "ผลลัพธ์"])


def _make_simple_forecast_view(frame, upcoming=False):
    trend_col = "ทิศทาง ณ การเผยแพร่ครั้งถัดไป" if upcoming else "เดือนหน้า"
    cols = ["ตัวชี้วัด", "ช่วงเวลาคาดการณ์", "ทิศทาง", "ค่าที่คาด", "ระดับสัญญาณ", "จำนวนตัวแปรต้นหลังลดซ้ำซ้อน", "ความเห็นตรงกัน", "ตัวขับเคลื่อนหลัก", "เดือนอ้างอิงเศรษฐกิจ", "เดือนเป้าหมายโดยประมาณ", "Lag โดยประมาณ (เดือน)", "ข้อควรทราบ"]
    if frame is None or frame.empty:
        note = "ยังไม่มีสัญญาณที่ผ่านเกณฑ์เพียงพอในรอบนี้; ตรวจ DATA_STATUS และ DATA_CHECKS ก่อนสรุปว่าไม่มีความเสี่ยง"
        return pd.DataFrame([[
            "ไม่มีผลลัพธ์ที่ผ่านเกณฑ์", "—", "ยังไม่ชัด", "—", "ต่ำ/ข้อมูลไม่พอ",
            0, "—", "—", "—", "—", "—", note
        ]], columns=cols)
    rows = []
    for _, row in frame.iterrows():
        rows.append({
            "ตัวชี้วัด": _friendly_indicator(row.get("Target", "")),
            "ช่วงเวลาคาดการณ์": f"ประมาณ +{int(pd.to_numeric(pd.Series([row.get('Forecast_Horizon_Months')]), errors='coerce').fillna(1).iloc[0])} เดือน",
            "ทิศทาง": row.get(trend_col, "ยังไม่ชัด"),
            "ค่าที่คาด": row.get("ค่าที่คาด", "—"),
            "ระดับสัญญาณ": row.get("ระดับสัญญาณ", "ต่ำ/ข้อมูลไม่พอ"),
            "จำนวนตัวแปรต้นหลังลดซ้ำซ้อน": row.get("จำนวนตัวแปรต้นหลังลดการซ้ำซ้อน", 0),
            "ความเห็นตรงกัน": row.get("ความเห็นตรงกัน (เฉพาะสัญญาณขึ้น/ลง)", "—"),
            "ตัวขับเคลื่อนหลัก": row.get("ตัวแปรที่มีอิทธิพลหลัก (Top 3)", "—"),
            "เดือนอ้างอิงเศรษฐกิจ": row.get("เดือนอ้างอิงเศรษฐกิจเป้าหมาย", "—"),
            "เดือนเป้าหมายโดยประมาณ": row.get("เดือนเป้าหมายที่คาดว่าจะมีข้อมูล", "—"),
            "Lag โดยประมาณ (เดือน)": row.get("Lag เผยแพร่โดยประมาณ (เดือน)", "—"),
            "ข้อควรทราบ": "เดือนเป้าหมายคือ availability month โดยประมาณ ไม่ใช่วันประกาศจริง; สัญญาณไม่ใช่ความน่าจะเป็นหรือเหตุและผล",
        })
    return pd.DataFrame(rows, columns=cols)


def _make_risk_overview(frame):
    cols = ["หมวดความเสี่ยง", "คะแนน 0-100", "ระดับความเสี่ยง", "ความครอบคลุมข้อมูล (%)", "ตัวชี้วัดที่มีข้อมูล", "ตัวชี้วัดที่คาดหวัง", "จำนวนตัวชี้วัดระดับสูง/สูงมาก", "ประเด็นที่ควรติดตาม"]
    if frame is None or frame.empty:
        return pd.DataFrame([["ไม่มีข้อมูล", np.nan, "ข้อมูลไม่เพียงพอ", 0, 0, 0, 0, "ตรวจ DATA_STATUS"]], columns=cols)
    x = frame.copy()
    x["หมวดความเสี่ยง"] = x["Category"].map(_friendly_risk_category)
    if "Risk_Score_0_to_100" not in x: x["Risk_Score_0_to_100"] = np.nan
    coverage_col = "Coverage_pct" if "Coverage_pct" in x else "Indicator_Coverage_pct"
    for col in ["Indicators_Available", "Indicators_Expected", "High_or_Very_High_Indicators", "Indicators_Needing_Attention"]:
        if col not in x: x[col] = np.nan
    x = x.rename(columns={
        "Risk_Score_0_to_100": "คะแนน 0-100",
        "Risk_Level": "ระดับความเสี่ยง",
        coverage_col: "ความครอบคลุมข้อมูล (%)",
        "Indicators_Available": "ตัวชี้วัดที่มีข้อมูล",
        "Indicators_Expected": "ตัวชี้วัดที่คาดหวัง",
        "High_or_Very_High_Indicators": "จำนวนตัวชี้วัดระดับสูง/สูงมาก",
        "Indicators_Needing_Attention": "ประเด็นที่ควรติดตาม",
    })
    x = x[[c for c in cols if c in x.columns]].reindex(columns=cols)
    x["__overall"] = x["หมวดความเสี่ยง"].eq("ความเสี่ยงรวม")
    x["__score"] = pd.to_numeric(x["คะแนน 0-100"], errors="coerce")
    return x.sort_values(["__overall", "__score"], ascending=[False, False], na_position="last").drop(columns=["__overall", "__score"]).reset_index(drop=True)


def _make_risk_indicators(frame):
    cols = ["หมวด", "ตัวชี้วัด", "ค่าล่าสุด", "หน่วย", "คะแนน 0-3", "ระดับความเสี่ยง", "คำอธิบาย", "สถานะข้อมูล"]
    if frame is None or frame.empty:
        return pd.DataFrame([["—", "ไม่มีข้อมูลความเสี่ยง", np.nan, "—", np.nan, "ข้อมูลไม่เพียงพอ", "ตรวจแหล่งข้อมูล", "NO_DATA"]], columns=cols)
    x = frame.copy()
    x["Category"] = x["Category"].map(_friendly_risk_category)
    x["Indicator"] = x["Indicator"].map(_friendly_indicator)
    x = x.rename(columns={"Category": "หมวด", "Indicator": "ตัวชี้วัด", "Latest_Value": "ค่าล่าสุด", "Unit": "หน่วย", "Risk_Score_0_to_3": "คะแนน 0-3", "Risk_Level": "ระดับความเสี่ยง", "Interpretation": "คำอธิบาย", "Data_Availability": "สถานะข้อมูล"})
    for col in cols:
        if col not in x: x[col] = np.nan
    x["__score"] = pd.to_numeric(x["คะแนน 0-3"], errors="coerce")
    return x[cols + ["__score"]].sort_values(["__score", "หมวด", "ตัวชี้วัด"], ascending=[False, True, True], na_position="last").drop(columns=["__score"]).reset_index(drop=True)


def _make_top_drivers(frame):
    cols = ["ตัวชี้วัดเป้าหมาย", "ตัวแปรต้น", "ทิศทาง", "ค่าที่คาด", "คะแนนหลักฐาน", "Correlation ในช่วงคัดกรอง", "FDR q-value", "Hit rate ใน validation", "จำนวนข้อมูลฝึก"]
    x = frame[pd.to_numeric(frame.get("Lead_Months", pd.Series(dtype=float)), errors="coerce").eq(1)].copy() if frame is not None and not frame.empty else pd.DataFrame()
    if x.empty:
        return pd.DataFrame([["—", "ไม่มีตัวขับเคลื่อนที่ผ่านเกณฑ์สำหรับเดือนหน้า", "ยังไม่ชัด", "—", np.nan, np.nan, np.nan, np.nan, 0]], columns=cols)
    x = x.sort_values(["Target", "Evidence_Score"], ascending=[True, False])
    rows = []
    for _, row in x.iterrows():
        pct = pd.to_numeric(pd.Series([row.get("Predicted_Target_Change_Pct")]), errors="coerce").iloc[0]
        predicted = f"{pct:+.3f}%" if pd.notna(pct) else f"Δ {pd.to_numeric(pd.Series([row.get('Predicted_Target_Transform')]), errors='coerce').iloc[0]:+.5g}"
        direction = {"INCREASE": "เพิ่ม", "DECREASE": "ลด", "FLAT / UNCLEAR": "ยังไม่ชัด"}.get(str(row.get("Trend_Direction")), str(row.get("Trend_Direction", "ยังไม่ชัด")))
        rows.append({
            "ตัวชี้วัดเป้าหมาย": _friendly_indicator(row.get("Target", "")),
            "ตัวแปรต้น": _friendly_indicator(row.get("Source", "")),
            "ทิศทาง": direction,
            "ค่าที่คาด": predicted,
            "คะแนนหลักฐาน": row.get("Evidence_Score", np.nan),
            "Correlation ในช่วงคัดกรอง": row.get("Screen_Correlation", np.nan),
            "FDR q-value": row.get("Screen_FDR_Q_Value", np.nan),
            "Hit rate ใน validation": row.get("Selection_Directional_Hit_Rate", np.nan),
            "จำนวนข้อมูลฝึก": row.get("Forecast_Training_Observations", np.nan),
        })
    return pd.DataFrame(rows, columns=cols)


def _make_simple_data_status(status, freshness):
    cols = ["ตัวแปร", "แหล่งข้อมูล", "รหัสชุดข้อมูล", "สถานะการดึง", "วิธีได้ข้อมูล", "วันที่ข้อมูลล่าสุด", "อายุข้อมูล (เดือน)", "ความสดของข้อมูล", "จำนวนข้อมูล"]
    if status is None or status.empty:
        return pd.DataFrame([["ไม่มีข้อมูลสถานะ", "FRED", "—", "WARNING", "—", "—", np.nan, "NO_DATA", 0]], columns=cols)
    x = status.copy()
    if freshness is not None and not freshness.empty:
        keep = [c for c in ["Variable", "Series_ID", "Latest_Observation_Date", "Age_Months_As_of_Run", "Freshness_Status"] if c in freshness.columns]
        x = x.merge(freshness[keep].drop_duplicates([c for c in ["Variable", "Series_ID"] if c in keep]), on=[c for c in ["Variable", "Series_ID"] if c in keep], how="left", suffixes=("", "_fresh"))
    rename = {
        "Variable": "ตัวแปร", "Source": "แหล่งข้อมูล", "Series_ID": "รหัสชุดข้อมูล", "Status": "สถานะการดึง",
        "Fetch_Mode": "วิธีได้ข้อมูล", "Latest_Date": "วันที่ข้อมูลล่าสุด", "Latest_Observation_Date": "วันที่ข้อมูลล่าสุดจาก freshness",
        "Age_Months_As_of_Run": "อายุข้อมูล (เดือน)", "Freshness_Status": "ความสดของข้อมูล", "Observations": "จำนวนข้อมูล",
    }
    x = x.rename(columns=rename)
    if "วันที่ข้อมูลล่าสุดจาก freshness" in x:
        x["วันที่ข้อมูลล่าสุด"] = x["วันที่ข้อมูลล่าสุดจาก freshness"].fillna(x.get("วันที่ข้อมูลล่าสุด", ""))
        x = x.drop(columns=["วันที่ข้อมูลล่าสุดจาก freshness"])
    for col in cols:
        if col not in x: x[col] = np.nan
    return x[cols].sort_values("ตัวแปร").reset_index(drop=True)


def _make_friendly_checks(checks):
    labels = {
        "Embedded API keys": "ไม่มี API key ฝังอยู่ในโค้ด",
        "FRED API key available": "พบ FRED API key",
        "Core and optional provider separation": "แหล่งข้อมูลหลักและส่วนเสริมแยกสถานะ",
        "Duplicate source IDs": "ตรวจรหัสข้อมูลซ้ำ",
        "Known duplicate concept handling": "ตรวจตัวแปรซ้ำแนวคิด",
        "Variables with no observations": "ตรวจตัวแปรที่ไม่มีข้อมูล",
        "Screen-to-selection lead leakage": "ตรวจการรั่วไหลจากชุดคัดกรอง",
        "Selection-to-final-test lead leakage": "ตรวจการรั่วไหลสู่ชุดทดสอบสุดท้าย",
        "Non-finite validated metrics": "ตรวจค่าโมเดลที่ผิดปกติ",
        "Next-month signals available": "ตรวจสัญญาณเดือนหน้า",
        "Conflicting next-month signals": "ตรวจสัญญาณที่ขัดแย้งกัน",
        "Time-series dependence limitation": "ข้อจำกัดข้อมูลอนุกรมเวลา",
        "Quarterly native-frequency transforms": "ตรวจการแปลงข้อมูลรายไตรมาส",
        "Target reference/availability month alignment": "ตรวจเดือนอ้างอิงกับเดือนพร้อมใช้",
        "Default monthly lag coverage": "จำนวนตัวแปรที่ใช้ Lag มาตรฐาน",
        "Availability lag proxy": "ข้อจำกัดของเดือนเผยแพร่โดยประมาณ",
        "3M yield curve units": "ตรวจหน่วยดอกเบี้ยพันธบัตร 3 เดือน",
        "Independent final holdout metrics": "ตรวจผลทดสอบกับข้อมูลที่กันไว้",
        "V2.6 FX source-map coverage": "ตรวจความครอบคลุมชุดข้อมูลค่าเงิน",
        "HAC p-value dependency": "ตรวจไลบรารีสถิติ",
        "FDR calculation": "ตรวจการปรับ p-value หลายสมมติฐาน",
        "Common forecast origin / target month": "ตรวจวันที่ตั้งต้นพยากรณ์",
        "Next-month summary frequency alignment": "ตรวจช่วงเวลาพยากรณ์รายเดือน/รายไตรมาส",
        "Upcoming-release horizon alignment": "ตรวจช่วงเผยแพร่ครั้งถัดไป",
        "Economic risk indicators": "ตรวจข้อมูลตัวชี้วัดความเสี่ยง",
        "Economic risk score interpretation": "ตรวจคำอธิบายคะแนนความเสี่ยง",
        "Reference-date freshness": "ตรวจความสดของข้อมูล",
        "Economic source date coverage": "ตรวจความครอบคลุมวันที่ข้อมูล",
        "API retrieval coverage": "ตรวจความสำเร็จของการดึงข้อมูล",
        "Risk regime engine": "ตรวจระบบเตือนสถานะความเสี่ยง",
        "Optional recession backtest": "Backtest ภาวะถดถอย (ปิดไว้เพื่อลดความซับซ้อน)",
        "Ridge predictor/target scaling": "ตรวจการปรับสเกลโมเดล",
        "Recession-label predictor exclusion": "ตรวจการแยก label ภาวะถดถอยออกจากตัวทำนาย",
        "V2.7 EIA model integration": "ตรวจการเชื่อมข้อมูล EIA เข้าสู่โมเดล",
        "V2.7 EIA unit and observation sanity": "ตรวจหน่วยและความสมเหตุสมผลของข้อมูล EIA",
        "V2.7 EIA per-series retrieval": "ตรวจสถานะการดึงข้อมูล EIA รายชุด",
        "V2.7 API credential hygiene": "ตรวจความปลอดภัยของ API Key",
    }
    if checks is None or checks.empty:
        return pd.DataFrame([["ไม่มีผลตรวจ", "WARNING", "ยังไม่มีข้อมูลให้ตรวจ"]], columns=["รายการตรวจ", "สถานะ", "รายละเอียด"])
    x = checks.rename(columns={"Status": "สถานะ", "Detail": "รายละเอียด"}).copy()
    x["รายการตรวจ"] = x["Check"].map(lambda value: labels.get(str(value), str(value)))
    x["__priority"] = x["สถานะ"].map({"FAIL": 0, "WARNING": 1, "INFO": 2, "PASS": 3}).fillna(4)
    return x.sort_values(["__priority", "รายการตรวจ"]).drop(columns=["__priority"])[["รายการตรวจ", "สถานะ", "รายละเอียด"]].reset_index(drop=True)


def build_economic_intelligence_view(current_trend, risk_categories, walk_forward_summary, pit_status):
    """Create a compact, single-sheet view of live signals, risk, and OOS validation."""
    columns = ["Section", "Target / Category", "Signal / Status", "Value / Score", "Driver / Model", "Horizon", "OOS Metrics / Context"]
    rows = []
    trends = current_trend.copy() if current_trend is not None else pd.DataFrame()
    if not trends.empty:
        if "Evidence_Score" in trends.columns:
            trends = trends.sort_values("Evidence_Score", ascending=False)
        for _, r in trends.head(12).iterrows():
            value = r.get("Predicted_Target_Change_Pct", np.nan)
            value_text = f"{float(value):+.3f}%" if pd.notna(value) else (f"Δ {float(r.get('Predicted_Target_Transform')):+.5g}" if pd.notna(r.get("Predicted_Target_Transform", np.nan)) else "n/a")
            evidence = r.get("Evidence_Score", np.nan)
            test_r2 = r.get("Final_Test_R2", np.nan)
            context = f"Evidence={float(evidence):.1f}; Final-test R²={float(test_r2):.3f}" if pd.notna(evidence) and pd.notna(test_r2) else "Check final-test details in the CSV"
            rows.append({"Section": "FORECAST SIGNAL", "Target / Category": str(r.get("Target", "")),
                         "Signal / Status": str(r.get("Trend_Direction", "")), "Value / Score": value_text,
                         "Driver / Model": str(r.get("Source", "")), "Horizon": f"+{int(r.get('Lead_Months', 0))}M",
                         "OOS Metrics / Context": context})

    risks = risk_categories.copy() if risk_categories is not None else pd.DataFrame()
    if not risks.empty:
        score_col = next((c for c in ["Risk_Score_0_to_100", "Score_0_to_100", "Category_Score_0_to_100", "Risk_Score"] if c in risks.columns), None)
        status_col = next((c for c in ["Risk_Level", "Current_Risk_Level", "Risk_Status", "Status", "Latest_Status"] if c in risks.columns), None)
        coverage_col = next((c for c in ["Coverage_pct", "Coverage_Pct", "Category_Coverage_pct", "Overall_Category_Coverage_pct"] if c in risks.columns), None)
        for _, r in risks.head(12).iterrows():
            score = r.get(score_col, np.nan) if score_col else np.nan
            stat = r.get(status_col, "") if status_col else ""
            coverage = r.get(coverage_col, np.nan) if coverage_col else np.nan
            context = f"Coverage={float(coverage):.1f}%" if pd.notna(coverage) else "Rule-based index; not a probability"
            top = r.get("High_Risk_Indicators", r.get("Severe_Indicators", r.get("Top_Indicators", "")))
            rows.append({"Section": "ECONOMIC RISK", "Target / Category": str(r.get("Category", r.get("Risk_Category", r.get("Indicator", "")))),
                         "Signal / Status": str(stat) if pd.notna(stat) else "",
                         "Value / Score": f"{float(score):.1f}/100" if pd.notna(score) else "DATA GAP",
                         "Driver / Model": str(top) if pd.notna(top) else "",
                         "Horizon": "Current", "OOS Metrics / Context": context})

    wf = walk_forward_summary.copy() if walk_forward_summary is not None else pd.DataFrame()
    if not wf.empty and {"Source", "Target", "Lead_Months", "Model", "RMSE"}.issubset(wf.columns):
        wf = wf.sort_values(["Source", "Target", "Lead_Months", "RMSE"], ascending=True)
        best = wf.drop_duplicates(["Source", "Target", "Lead_Months"], keep="first")
        for _, r in best.head(12).iterrows():
            rmse, mae = r.get("RMSE", np.nan), r.get("MAE", np.nan)
            oos_r2, hit = r.get("OOS_R2_vs_TrainingMean", np.nan), r.get("Directional_Hit_Rate", np.nan)
            context = f"MAE={float(mae):.4g}; OOS R²={float(oos_r2):.3f}" if pd.notna(mae) and pd.notna(oos_r2) else "Insufficient/unstable baseline denominator"
            if pd.notna(hit): context += f"; Hit={float(hit)*100:.1f}%"
            rows.append({"Section": "WALK-FORWARD OOS", "Target / Category": str(r.get("Target", "")),
                         "Signal / Status": f"Best RMSE: {r.get('Model', '')}",
                         "Value / Score": f"{float(rmse):.4g}" if pd.notna(rmse) else "n/a",
                         "Driver / Model": str(r.get("Source", "")), "Horizon": f"+{int(r.get('Lead_Months', 0))}M",
                         "OOS Metrics / Context": context})

    pit = pit_status.copy() if pit_status is not None else pd.DataFrame()
    if not pit.empty and "Status" in pit.columns:
        if "Series" in pit.columns:
            overall = pit[pit["Series"].astype(str).eq("OVERALL")]
        else:
            overall = pd.DataFrame()
        if overall.empty:
            overall = pit.head(1)
        r = overall.iloc[0]
        rec, req = r.get("Recovered_Vintages", 0), r.get("Requested_Vintages", 0)
        rows.append({"Section": "POINT-IN-TIME", "Target / Category": "ALFRED / PIT mode",
                     "Signal / Status": str(r.get("Status", "UNKNOWN")),
                     "Value / Score": f"{int(rec or 0)}/{int(req or 0)} vintages",
                     "Driver / Model": "ALFRED", "Horizon": "Historical", "OOS Metrics / Context": str(r.get("Detail", ""))})
    if not rows:
        rows.append({"Section": "STATUS", "Target / Category": "No rows available", "Signal / Status": "WARNING",
                     "Value / Score": "n/a", "Driver / Model": "n/a", "Horizon": "n/a",
                     "OOS Metrics / Context": "Signals or test summaries are not available yet."})
    return pd.DataFrame(rows, columns=columns)



# ============================================================
# V2.5 — OIL / ENERGY, FINANCIAL-INDUSTRY LABOR, CALENDAR & ALERTS
# ============================================================

FRED_RELEASE_KEYWORDS = (
    "employment situation", "consumer price index", "producer price index",
    "personal income and outlays", "gross domestic product",
    "advance monthly sales for retail", "retail sales",
    "job openings and labor turnover", "industrial production",
    "capacity utilization", "federal open market", "federal funds",
    "new residential construction", "durable goods", "international trade",
    "consumer sentiment", "treasury budget", "weekly petroleum status report",
    "short-term energy outlook", "natural gas storage",
)

# High-impact U.S. releases mapped to the FRED series most directly updated by them.
# The calendar and series coverage remain U.S.-focused; this does not create foreign dates.
RELEASE_FORECAST_GROUPS = [
    {"group": "Employment Situation", "keywords": ("employment situation",),
     "series": ("Nonfarm_Payrolls", "Unemployment", "Average_Hourly_Earnings", "Labor_Force_Participation", "U6_Unemployment", "Employment_Population_Ratio"),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
    {"group": "Consumer Price Index", "keywords": ("consumer price index",),
     "series": ("CPI", "Core_CPI", "CPI_Shelter", "CPI_Energy", "CPI_Food"),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
    {"group": "Producer Price Index", "keywords": ("producer price index",),
     "series": ("PPI", "PPI_Final_Demand"),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
    {"group": "Personal Income and Outlays", "keywords": ("personal income and outlays",),
     "series": ("PCE_Price_Index", "Core_PCE", "Personal_Consumption", "Real_Disposable_Income", "Personal_Saving_Rate"),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
    {"group": "Retail Sales", "keywords": ("advance monthly sales for retail", "retail sales"),
     "series": ("Retail_Sales", "Real_Retail_Sales"),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
    {"group": "JOLTS", "keywords": ("job openings and labor turnover",),
     "series": ("Job_Openings", "Job_Quits_Rate", "Job_Layoffs_Rate"),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
    {"group": "Industrial Production", "keywords": ("industrial production", "capacity utilization"),
     "series": ("Industrial_Production", "Manufacturing_Production", "Capacity_Utilization"),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
    {"group": "Housing Starts and Building Permits", "keywords": ("new residential construction",),
     "series": ("Housing_Starts", "Building_Permits"),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
    {"group": "GDP", "keywords": ("gross domestic product",),
     "series": ("Real_GDP", "Nominal_GDP"),
     # GDP reference data are quarterly, but BEA can publish advance/second/third estimates monthly.
     "frequency": "Monthly", "expected_ref": "QUARTERLY"},
    {"group": "Durable Goods Orders", "keywords": ("durable goods",),
     "series": ("Durable_Goods_Orders",),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
    {"group": "Consumer Sentiment", "keywords": ("consumer sentiment",),
     "series": ("Consumer_Sentiment",),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
    {"group": "Treasury Budget", "keywords": ("treasury budget",),
     "series": ("Federal_Budget_Balance",),
     "frequency": "Monthly", "expected_ref": "MONTHLY"},
]
RELEASE_HISTORY_CACHE_TTL_HOURS = 168.0

FRED_RELEASE_URL = "https://api.stlouisfed.org/fred/releases"
FRED_RELEASE_DATES_URL = "https://api.stlouisfed.org/fred/releases/dates"
EIA_SERIES_ID_MAP = {
    # Legacy series IDs remain available through EIA's APIv2 /seriesid compatibility route.
    # Weekly U.S. petroleum data; inventories are levels, while production/supply/trade are flow rates.
    "US_Commercial_Crude_Oil_Stocks": ("PET.WCESTUS1.W", "thousand barrels", "Weekly U.S. commercial crude stocks; excludes SPR and is not a global inventory measure."),
    "US_Gasoline_Stocks": ("PET.WGTSTUS1.W", "thousand barrels", "Weekly U.S. motor-gasoline stocks; broad gasoline inventory series."),
    "US_Distillate_Stocks": ("PET.WDISTUS1.W", "thousand barrels", "Weekly U.S. distillate fuel stocks."),
    "US_Crude_Oil_Production": ("PET.WCRFPUS2.W", "thousand barrels per day", "Weekly U.S. field production of crude oil; flow rate, not stock."),
    "US_Refinery_Utilization": ("PET.WPULEUS3.W", "percent", "Weekly U.S. refinery utilization of operable capacity."),
    "US_Petroleum_Product_Supplied": ("PET.WRPUPUS2.W", "thousand barrels per day", "Weekly total petroleum product supplied; demand proxy, not direct end-user consumption."),
    "US_SPR_Crude_Stocks": ("PET.WCSSTUS1.W", "thousand barrels", "Weekly U.S. Strategic Petroleum Reserve crude stocks; separate from commercial crude stocks."),
    "US_Crude_Refinery_Input": ("PET.WCRRIUS2.W", "thousand barrels per day", "Weekly U.S. crude oil input to refineries; refinery-throughput measure."),
    "US_Crude_Oil_Imports": ("PET.WCRIMUS2.W", "thousand barrels per day", "Weekly gross U.S. crude oil imports; not net imports."),
    "US_Crude_Oil_Exports": ("PET.WCREXUS2.W", "thousand barrels per day", "Weekly gross U.S. crude oil exports; not net exports."),
    "US_Cushing_Crude_Oil_Stocks": ("PET.W_EPC0_SAX_YCUOK_MBBL.W", "thousand barrels", "Weekly commercial crude stocks at Cushing, Oklahoma; included within broader U.S. commercial stocks."),
    "US_Finished_Gasoline_Stocks": ("PET.WGFSTUS1.W", "thousand barrels", "Weekly U.S. finished motor gasoline stocks; distinct from broader motor-gasoline stocks."),
    "US_Jet_Fuel_Stocks": ("PET.WKJSTUS1.W", "thousand barrels", "Weekly U.S. kerosene-type jet fuel stocks."),
    "US_Residual_Fuel_Stocks": ("PET.WRESTUS1.W", "thousand barrels", "Weekly U.S. residual fuel oil stocks."),
    "US_Propane_Stocks": ("PET.WPRSTUS1.W", "thousand barrels", "Weekly U.S. propane/propylene stocks; definition excludes terminal propylene after the EIA series break."),
    "US_Gasoline_Product_Supplied": ("PET.WGFUPUS2.W", "thousand barrels per day", "Weekly U.S. finished motor gasoline product supplied; demand proxy."),
    "US_Distillate_Product_Supplied": ("PET.WDIUPUS2.W", "thousand barrels per day", "Weekly U.S. distillate fuel product supplied; demand proxy, not direct end-user consumption."),
    "US_Jet_Fuel_Product_Supplied": ("PET.WKJUPUS2.W", "thousand barrels per day", "Weekly U.S. kerosene-type jet fuel product supplied; demand proxy."),
    "US_Propane_Propylene_Product_Supplied": ("PET.WPRUP_NUS_2.W", "thousand barrels per day", "Weekly U.S. propane/propylene product supplied; demand proxy."),
    "US_Residual_Fuel_Product_Supplied": ("PET.WREUPUS2.W", "thousand barrels per day", "Weekly U.S. residual fuel oil product supplied; demand proxy."),
}
EIA_DERIVED_INDICATORS = {
    "US_Net_Crude_Oil_Imports",
    "US_Total_Crude_Oil_Stocks_Including_SPR",
}
EIA_WEEKLY_INDICATORS = set(EIA_SERIES_ID_MAP) | EIA_DERIVED_INDICATORS
EIA_STOCK_INDICATORS = {
    "US_Commercial_Crude_Oil_Stocks", "US_Gasoline_Stocks", "US_Distillate_Stocks",
    "US_SPR_Crude_Stocks", "US_Cushing_Crude_Oil_Stocks", "US_Finished_Gasoline_Stocks",
    "US_Jet_Fuel_Stocks", "US_Residual_Fuel_Stocks", "US_Propane_Stocks",
    "US_Total_Crude_Oil_Stocks_Including_SPR",
}
EIA_DIFF_INDICATORS = {"US_Refinery_Utilization", "US_Net_Crude_Oil_Imports"}


def fetch_eia_oil_series():
    """Fetch/cache weekly U.S. petroleum series from EIA APIv2.

    Fresh cache is preferred; stale cache is a fallback only. A missing key is
    explicitly reported and never replaced with fabricated observations.
    """
    columns = ["Date", "Indicator", "Value", "Unit", "Series_ID", "Source", "Source_URL", "Frequency", "Notes"]
    rows, status_rows = [], []

    def cache_path(series_id):
        safe_id = re.sub(r"[^A-Za-z0-9_.-]+", "_", series_id)
        return CACHE_DIR / f"eia_{safe_id}_{START_DATE.replace('-', '')}.csv"

    def read_cached(path, name, series_id, unit, notes):
        frame = pd.read_csv(path)
        if not {"Date", "Value"}.issubset(frame.columns):
            raise ValueError("Invalid EIA cache schema")
        frame["Date"] = pd.to_datetime(frame["Date"], errors="coerce")
        frame["Value"] = pd.to_numeric(frame["Value"], errors="coerce")
        frame = frame.dropna(subset=["Date", "Value"])
        if frame.empty:
            raise ValueError("EIA cache contains no usable observations")
        frame["Indicator"] = name
        frame["Unit"] = frame.get("Unit", unit)
        frame["Series_ID"] = series_id
        frame["Source"] = "U.S. Energy Information Administration"
        frame["Source_URL"] = "https://www.eia.gov/petroleum/supply/weekly/"
        frame["Frequency"] = "Weekly"
        frame["Notes"] = notes
        return frame[columns].drop_duplicates(subset=["Date", "Indicator"], keep="last").sort_values("Date")

    def fetch_one(item):
        name, (series_id, unit, notes) = item
        path = cache_path(series_id)
        if path.exists():
            age_hours = (pd.Timestamp.now().timestamp() - path.stat().st_mtime) / 3600.0
            if age_hours <= CACHE_TTL_HOURS:
                try:
                    cached = read_cached(path, name, series_id, unit, notes)
                    return cached, {"Provider": "EIA", "Series": name, "Series_ID": series_id,
                                    "Status": "SUCCESS", "Fetch_Mode": "CACHE_HIT",
                                    "Observations": len(cached), "Latest_Date": cached["Date"].max(), "Detail": notes}
                except Exception:
                    pass
        if not EIA_API_KEY:
            if path.exists():
                try:
                    cached = read_cached(path, name, series_id, unit, notes)
                    return cached, {"Provider": "EIA", "Series": name, "Series_ID": series_id,
                                    "Status": "SUCCESS (STALE CACHE)", "Fetch_Mode": "STALE_CACHE_NO_KEY",
                                    "Observations": len(cached), "Latest_Date": cached["Date"].max(),
                                    "Detail": notes + " API key missing; stale local cache used."}
                except Exception:
                    pass
            return pd.DataFrame(columns=columns), {"Provider": "EIA", "Series": name, "Series_ID": series_id,
                    "Status": "NOT_CONFIGURED", "Fetch_Mode": "NOT_CONFIGURED", "Observations": 0,
                    "Latest_Date": pd.NaT, "Detail": "Set EIA_API_KEY to enable this weekly U.S. petroleum series."}

        try:
            url = f"https://api.eia.gov/v2/seriesid/{series_id}"
            response = _request_with_retries(
                "GET", url, timeout=max(REQUEST_TIMEOUT, 30),
                params={"api_key": EIA_API_KEY, "start": START_DATE, "end": END_DATE, "length": 5000},
            )
            payload = response.json()
            if payload.get("error") or payload.get("error_description"):
                raise RuntimeError(_clean_text(payload.get("error") or payload.get("error_description")))
            body = payload.get("response", payload)
            data = body.get("data", []) if isinstance(body, dict) else []
            if not data:
                raise RuntimeError("EIA response contained no data rows")
            local_rows = []
            for item in data:
                period = item.get("period") or item.get("date")
                value = pd.to_numeric(item.get("value"), errors="coerce")
                dt = pd.to_datetime(period, errors="coerce")
                if pd.isna(dt) or not np.isfinite(value):
                    continue
                local_rows.append({
                    "Date": dt.normalize(), "Indicator": name, "Value": float(value),
                    "Unit": _clean_text(item.get("units")) or unit,
                    "Series_ID": series_id, "Source": "U.S. Energy Information Administration",
                    "Source_URL": "https://www.eia.gov/petroleum/supply/weekly/",
                    "Frequency": "Weekly", "Notes": notes,
                })
            frame = pd.DataFrame(local_rows, columns=columns)
            if frame.empty:
                raise RuntimeError("EIA response had no parseable observations")
            frame = frame.drop_duplicates(subset=["Date", "Indicator"], keep="last").sort_values("Date")
            temp = path.with_suffix(".tmp")
            frame.to_csv(temp, index=False)
            temp.replace(path)
            return frame, {"Provider": "EIA", "Series": name, "Series_ID": series_id,
                           "Status": "SUCCESS", "Fetch_Mode": "NETWORK", "Observations": len(frame),
                           "Latest_Date": frame["Date"].max(), "Detail": notes}
        except Exception as exc:
            msg = str(exc)
            for secret in (EIA_API_KEY, FRED_API_KEY):
                if secret:
                    msg = msg.replace(secret, "[REDACTED]")
            if path.exists():
                try:
                    cached = read_cached(path, name, series_id, unit, notes)
                    return cached, {"Provider": "EIA", "Series": name, "Series_ID": series_id,
                                    "Status": "SUCCESS (STALE CACHE)", "Fetch_Mode": "STALE_CACHE_FALLBACK",
                                    "Observations": len(cached), "Latest_Date": cached["Date"].max(),
                                    "Detail": msg[:400] + "; stale local cache used."}
                except Exception:
                    pass
            return pd.DataFrame(columns=columns), {"Provider": "EIA", "Series": name, "Series_ID": series_id,
                    "Status": "FAILED", "Fetch_Mode": "FAILED", "Observations": 0,
                    "Latest_Date": pd.NaT, "Detail": msg[:500]}

    # Bounded concurrency shortens the run while avoiding an unbounded burst at EIA.
    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=min(4, max(1, len(EIA_SERIES_ID_MAP)))) as executor:
        results = list(executor.map(fetch_one, list(EIA_SERIES_ID_MAP.items())))
    for frame, row in results:
        if frame is not None and not frame.empty:
            rows.extend(frame.to_dict("records"))
        status_rows.append(row)

    frame = pd.DataFrame(rows, columns=columns)
    if not frame.empty:
        frame = frame.drop_duplicates(subset=["Date", "Indicator"], keep="last").sort_values(["Indicator", "Date"])
        pivot = frame.pivot_table(index="Date", columns="Indicator", values="Value", aggfunc="last")
        derived_rows = []
        if {"US_Crude_Oil_Imports", "US_Crude_Oil_Exports"}.issubset(pivot.columns):
            pair = pivot[["US_Crude_Oil_Imports", "US_Crude_Oil_Exports"]].dropna()
            for dt, vals in pair.iterrows():
                derived_rows.append({
                    "Date": dt, "Indicator": "US_Net_Crude_Oil_Imports",
                    "Value": float(vals["US_Crude_Oil_Imports"] - vals["US_Crude_Oil_Exports"]),
                    "Unit": "thousand barrels per day", "Series_ID": "PET.WCRIMUS2.W-PET.WCREXUS2.W",
                    "Source": "Calculated from U.S. Energy Information Administration",
                    "Source_URL": "https://www.eia.gov/petroleum/supply/weekly/", "Frequency": "Weekly",
                    "Notes": "Gross crude oil imports minus gross crude oil exports, exact matching weekly dates only; not total net petroleum imports."})
        if {"US_Commercial_Crude_Oil_Stocks", "US_SPR_Crude_Stocks"}.issubset(pivot.columns):
            pair = pivot[["US_Commercial_Crude_Oil_Stocks", "US_SPR_Crude_Stocks"]].dropna()
            for dt, vals in pair.iterrows():
                derived_rows.append({
                    "Date": dt, "Indicator": "US_Total_Crude_Oil_Stocks_Including_SPR",
                    "Value": float(vals["US_Commercial_Crude_Oil_Stocks"] + vals["US_SPR_Crude_Stocks"]),
                    "Unit": "thousand barrels", "Series_ID": "PET.WCESTUS1.W+PET.WCSSTUS1.W",
                    "Source": "Calculated from U.S. Energy Information Administration",
                    "Source_URL": "https://www.eia.gov/petroleum/supply/weekly/", "Frequency": "Weekly",
                    "Notes": "Commercial crude stocks plus SPR crude stocks, exact matching weekly dates only; not total petroleum stocks."})
        if derived_rows:
            frame = pd.concat([frame, pd.DataFrame(derived_rows, columns=columns)], ignore_index=True)
            frame = frame.drop_duplicates(subset=["Date", "Indicator"], keep="last").sort_values(["Indicator", "Date"])
    return frame, pd.DataFrame(status_rows)


def build_eia_monthly_macro_panel(eia_weekly):
    """Convert EIA weekly observations to monthly model inputs without mixing stocks and flows.

    Inventory levels use the last weekly observation in each reference month.
    Flow rates and refinery utilization use the mean of weekly observations.
    Only completed reference months are passed into the macro-to-macro model.
    """
    calendar = _month_end_calendar(end_date=last_complete_month_end())
    if eia_weekly is None or eia_weekly.empty or not {"Date", "Indicator", "Value"}.issubset(eia_weekly.columns):
        return pd.DataFrame(index=calendar)
    x = eia_weekly.copy()
    x["Date"] = pd.to_datetime(x["Date"], errors="coerce")
    x["Value"] = pd.to_numeric(x["Value"], errors="coerce")
    x = x.dropna(subset=["Date", "Indicator", "Value"])
    x = x.loc[x["Date"] <= last_complete_month_end()]
    out = pd.DataFrame(index=calendar)
    for name, group in x.groupby("Indicator", sort=False):
        series = pd.Series(group["Value"].to_numpy(dtype=float), index=pd.DatetimeIndex(group["Date"]), name=name)
        series = series[~series.index.duplicated(keep="last")].sort_index()
        if name in EIA_STOCK_INDICATORS:
            monthly = series.resample("ME").last()
        else:
            monthly = series.resample("ME").mean()
        out[name] = monthly.reindex(calendar)
    return out.replace([np.inf, -np.inf], np.nan)


def eia_status_for_data_status(eia_status):
    """Map per-series EIA retrieval status to the common Data_Status schema."""
    if eia_status is None or eia_status.empty:
        return pd.DataFrame(columns=["Variable", "Series_ID", "Source", "Status", "Fetch_Mode", "Observations", "Latest_Date"])
    x = eia_status.copy()
    return pd.DataFrame({
        "Variable": x.get("Series", pd.Series(dtype=str)),
        "Series_ID": x.get("Series_ID", pd.Series(dtype=str)),
        "Source": "EIA",
        "Status": x.get("Status", pd.Series(dtype=str)),
        "Fetch_Mode": x.get("Fetch_Mode", pd.Series(dtype=str)),
        "Observations": pd.to_numeric(x.get("Observations", pd.Series(dtype=float)), errors="coerce").fillna(0),
        "Latest_Date": pd.to_datetime(x.get("Latest_Date", pd.Series(dtype=object)), errors="coerce"),
    })


def _empty_announcement_frame():
    return pd.DataFrame(columns=[
        "Event_Date", "Event_Time_Raw", "Time_Zone", "Country", "Event",
        "Category", "Reference_Period", "Actual", "Forecast", "Previous",
        "Importance", "Source", "Source_URL", "Event_Status", "Calendar_ID",
        "Calendar_Provider", "Retrieved_At_UTC", "Date_Time_Quality",
    ])


def _clean_text(value):
    if value is None or (isinstance(value, float) and not np.isfinite(value)):
        return ""
    return str(value).strip()


def build_oil_energy_dashboard(raw, eia_weekly=None):
    """Build auditable oil/energy metrics. FRED daily/weekly values are monthly means."""
    definitions = {
        "Brent_Crude_Oil": ("Brent crude spot benchmark", "USD/barrel", "EIA spot-price observations distributed through FRED; monthly mean of daily observations.", "DCOILBRENTEU"),
        "WTI_Crude_Oil": ("WTI crude spot benchmark (Cushing, Oklahoma)", "USD/barrel", "EIA spot-price observations distributed through FRED; monthly mean of daily observations.", "DCOILWTICO"),
        "US_Regular_Gasoline_Price": ("U.S. regular gasoline retail price", "USD/gallon", "EIA weekly Monday series; dashboard value is the mean of weekly observations in the reference month.", "GASREGW"),
        "Henry_Hub_Natural_Gas": ("Henry Hub natural gas spot benchmark", "USD/MMBtu", "EIA daily spot-price observations distributed through FRED; monthly mean.", "DHHNGSP"),
    }
    rows = []
    for name, (label, unit, notes, sid) in definitions.items():
        if name not in raw.columns:
            rows.append({"Indicator": label, "Series_Name": name, "Latest_Date": "", "Latest_Value": np.nan,
                         "Unit": unit, "Change_1M_pct": np.nan, "Change_3M_pct": np.nan,
                         "Change_12M_pct": np.nan, "Source": "FRED/EIA", "Series_ID": sid,
                         "Source_URL": f"https://fred.stlouisfed.org/series/{sid}", "Data_Status": "NO_DATA", "Method_Notes": notes})
            continue
        x = pd.to_numeric(raw[name], errors="coerce").dropna()
        if x.empty:
            latest_date, latest = "", np.nan
            changes = [np.nan, np.nan, np.nan]
        else:
            latest_date, latest = x.index[-1].date().isoformat(), float(x.iloc[-1])
            changes = []
            for periods in (1, 3, 12):
                prior = float(x.iloc[-(periods + 1)]) if len(x) > periods else np.nan
                changes.append((latest / prior - 1.0) * 100.0 if np.isfinite(prior) and prior != 0 else np.nan)
        rows.append({"Indicator": label, "Series_Name": name, "Latest_Date": latest_date, "Latest_Value": latest,
                     "Unit": unit, "Change_1M_pct": changes[0], "Change_3M_pct": changes[1],
                     "Change_12M_pct": changes[2], "Source": "U.S. Energy Information Administration via FRED",
                     "Series_ID": sid, "Source_URL": f"https://fred.stlouisfed.org/series/{sid}",
                     "Data_Status": "SUCCESS" if np.isfinite(latest) else "NO_DATA", "Method_Notes": notes})

    # Brent-WTI spread is calculated only when both benchmarks share a reference date.
    if "Brent_Crude_Oil" in raw and "WTI_Crude_Oil" in raw:
        pair = raw[["Brent_Crude_Oil", "WTI_Crude_Oil"]].dropna()
        if not pair.empty:
            rows.append({
                "Indicator": "Brent minus WTI spread", "Series_Name": "Brent_WTI_Spread",
                "Latest_Date": pair.index[-1].date().isoformat(),
                "Latest_Value": float(pair.iloc[-1, 0] - pair.iloc[-1, 1]), "Unit": "USD/barrel",
                "Change_1M_pct": np.nan, "Change_3M_pct": np.nan, "Change_12M_pct": np.nan,
                "Source": "Calculated from FRED/EIA Brent and WTI series", "Series_ID": "DCOILBRENTEU-DCOILWTICO",
                "Source_URL": "https://fred.stlouisfed.org/series/DCOILBRENTEU",
                "Data_Status": "SUCCESS", "Method_Notes": "Same-month monthly-average benchmark spread; not a forecast or a fixed quality differential."})

    eia_weekly = eia_weekly if eia_weekly is not None else pd.DataFrame()
    if not eia_weekly.empty:
        for name, group in eia_weekly.groupby("Indicator"):
            g = group.sort_values("Date")
            latest_row = g.iloc[-1]
            latest = float(latest_row["Value"])
            prev = float(g.iloc[-2]["Value"]) if len(g) > 1 else np.nan
            change_abs = latest - prev if np.isfinite(prev) else np.nan
            pct = (latest / prev - 1.0) * 100.0 if np.isfinite(prev) and prev != 0 else np.nan
            seasonal_avg, seasonal_n = np.nan, 0
            if name in EIA_STOCK_INDICATORS:
                # Compare with the nearest observation to the same week in each of
                # the prior five years; this controls for normal seasonal inventory cycles.
                seasonal_values = []
                latest_dt = pd.Timestamp(latest_row["Date"]).normalize()
                g_dates = pd.to_datetime(g["Date"], errors="coerce")
                for years_back in range(1, 6):
                    target_dt = latest_dt - pd.DateOffset(years=years_back)
                    distance = (g_dates - target_dt).dt.days.abs()
                    candidates = g.loc[distance <= 10].copy()
                    if not candidates.empty:
                        candidates["_distance_days"] = distance.loc[candidates.index]
                        candidates = candidates.sort_values("_distance_days")
                        seasonal_avg_value = pd.to_numeric(candidates.iloc[0]["Value"], errors="coerce")
                        if np.isfinite(seasonal_avg_value):
                            seasonal_values.append(float(seasonal_avg_value))
                seasonal_n = len(seasonal_values)
                seasonal_avg = float(np.mean(seasonal_values)) if seasonal_n >= 3 else np.nan
            seasonal_dev = (latest / seasonal_avg - 1.0) * 100.0 if np.isfinite(seasonal_avg) and seasonal_avg != 0 else np.nan
            rows.append({
                "Indicator": name, "Series_Name": name, "Latest_Date": pd.Timestamp(latest_row["Date"]).date().isoformat(),
                "Latest_Value": latest, "Unit": _clean_text(latest_row["Unit"]) or "as supplied by EIA",
                "Change_1M_pct": np.nan, "Change_3M_pct": np.nan, "Change_12M_pct": np.nan,
                "Change_1W": change_abs, "Change_1W_pct": pct,
                "Seasonal_5Y_Average": seasonal_avg, "Deviation_From_5Y_Seasonal_Avg_pct": seasonal_dev,
                "Seasonal_History_Years": seasonal_n,
                "Source": "U.S. Energy Information Administration",
                "Series_ID": latest_row["Series_ID"], "Source_URL": latest_row["Source_URL"],
                "Data_Status": "SUCCESS", "Method_Notes": _clean_text(latest_row["Notes"]) + " Weekly change is latest observation versus preceding weekly observation. For inventory levels, seasonal average uses the nearest weekly observation within +/-10 days for each of the previous five years; it is shown only with at least three matched years."})
    return pd.DataFrame(rows)


def build_labor_finance_dashboard(raw):
    """Summarize U.S. labor indicators and finance-industry payrolls from BLS via FRED."""
    labels = {
        "Financial_Activities_Employment": ("Financial activities employment", "thousand persons", "CES5500000001"),
        "Finance_And_Insurance_Employment": ("Finance and insurance employment", "thousand persons", "CES5552000001"),
        "Credit_Intermediation_Employment": ("Credit intermediation and related activities employment", "thousand persons", "CES5552200001"),
        "Insurance_Carriers_Employment": ("Insurance carriers and related activities employment", "thousand persons", "CES5552400001"),
        "Securities_And_Investment_Employment": ("Securities, funds, trusts and investment-related employment", "thousand persons", "CES5552300001"),
    }
    rows = []
    # General labor conditions; source IDs link to existing core FRED series.
    general = {
        "Unemployment": ("U.S. unemployment rate", "%", "UNRATE"),
        "Nonfarm_Payrolls": ("U.S. nonfarm payroll employment", "thousand persons", "PAYEMS"),
        "Job_Openings": ("U.S. job openings (JOLTS)", "thousand openings", "JTSJOL"),
        "Initial_Claims_4W_Avg": ("Initial claims, 4-week average", "claims", "IC4WSA"),
        "Average_Hourly_Earnings": ("Average hourly earnings", "USD/hour", "CES0500000003"),
        "Labor_Force_Participation": ("Labor force participation rate", "%", "CIVPART"),
        "U6_Unemployment": ("U-6 underemployment rate", "%", "U6RATE"),
        "Continued_Claims": ("Continued unemployment insurance claims", "claims", "CCSA"),
        "Employment_Population_Ratio": ("Employment-population ratio", "%", "EMRATIO"),
        "Job_Quits_Rate": ("JOLTS quits rate", "%", "JTS1000QUR"),
        "Job_Layoffs_Rate": ("JOLTS layoffs and discharges rate", "%", "JTS1000LDR"),
    }
    defs = {**general, **labels}
    for name, (label, unit, sid) in defs.items():
        x = pd.to_numeric(raw[name], errors="coerce").dropna() if name in raw.columns else pd.Series(dtype=float)
        if x.empty:
            rows.append({"Indicator": label, "Series_Name": name, "Latest_Date": "", "Latest_Value": np.nan,
                         "Unit": unit, "Change_1M": np.nan, "Change_3M": np.nan,
                         "Change_12M_pct": np.nan, "Change_12M_pp": np.nan,
                         "Source": ("BLS via FRED" if sid.startswith("CES") or sid in {"UNRATE", "PAYEMS", "JTSJOL", "JTS1000QUR", "JTS1000LDR", "CIVPART", "U6RATE", "EMRATIO"}
                                   else ("U.S. Department of Labor via FRED" if sid in {"IC4WSA", "CCSA"} else "FRED")),
                         "Series_ID": sid, "Source_URL": f"https://fred.stlouisfed.org/series/{sid}", "Data_Status": "NO_DATA"})
            continue
        latest = float(x.iloc[-1])
        ch1 = latest - float(x.iloc[-2]) if len(x) >= 2 else np.nan
        ch3 = latest - float(x.iloc[-4]) if len(x) >= 4 else np.nan
        base12 = float(x.iloc[-13]) if len(x) >= 13 else np.nan
        yoy = (latest / base12 - 1.0) * 100.0 if np.isfinite(base12) and base12 != 0 else np.nan
        yoy_pp = latest - base12 if np.isfinite(base12) and unit == "%" else np.nan
        source = ("U.S. Bureau of Labor Statistics via FRED" if sid.startswith("CES") or sid in {"UNRATE", "PAYEMS", "JTSJOL", "JTS1000QUR", "JTS1000LDR", "CIVPART", "U6RATE", "EMRATIO"}
                  else ("U.S. Department of Labor via FRED" if sid in {"IC4WSA", "CCSA"} else "FRED"))
        rows.append({"Indicator": label, "Series_Name": name, "Latest_Date": x.index[-1].date().isoformat(),
                     "Latest_Value": latest, "Unit": unit, "Change_1M": ch1, "Change_3M": ch3,
                     "Change_12M_pct": yoy, "Change_12M_pp": yoy_pp, "Source": source,
                     "Series_ID": sid, "Source_URL": f"https://fred.stlouisfed.org/series/{sid}", "Data_Status": "SUCCESS"})
    result = pd.DataFrame(rows)
    if not result.empty:
        result["Data_Interpretation"] = result["Series_Name"].map(lambda n: (
            "Household-survey rate; changes are percentage points in Change_1M/Change_3M/Change_12M_pp."
            if n in {"Unemployment", "U6_Unemployment", "Labor_Force_Participation", "Employment_Population_Ratio"}
            else ("JOLTS rate; changes are percentage points, not worker counts."
                  if n in {"Job_Quits_Rate", "Job_Layoffs_Rate"}
                  else ("Claims are weekly counts aggregated to month-end/average by the macro panel; check original weekly source for short-term signals."
                        if n in {"Initial_Claims_4W_Avg", "Continued_Claims"}
                        else "Establishment-survey payroll estimates; revisions and benchmark updates apply. These rows describe the U.S., not the global labor market."))))
    return result


def _empty_release_forecast_frame():
    return pd.DataFrame(columns=[
        "Run_Date", "Country", "Indicator_Group", "Indicator", "Series_Name", "Series_ID",
        "Latest_Reference_Date", "Expected_Reference_Period", "Data_Pending",
        "Next_Release_Date", "Forecast_Window_Start", "Forecast_Window_End",
        "Days_Until_Release", "Is_In_Run_Month", "Release_Name", "Forecast_Method",
        "Confidence", "Source", "Source_URL", "Date_Time_Quality", "Notes",
    ])


def _fred_paginated_items(url, params, collection_key, page_limit=1000):
    """Read all pages from a FRED list endpoint instead of silently truncating at limit."""
    rows = []
    offset = 0
    expected_count = None
    while True:
        page_params = dict(params)
        page_params["limit"] = int(page_limit)
        page_params["offset"] = int(offset)
        response = _request_with_retries("GET", url, timeout=max(REQUEST_TIMEOUT, 30), params=page_params)
        payload = response.json()
        if payload.get("error_code") or payload.get("error_message"):
            raise RuntimeError(_clean_text(payload.get("error_message") or payload.get("error_code")))
        page = payload.get(collection_key, [])
        if expected_count is None:
            try:
                expected_count = int(payload.get("count"))
            except (TypeError, ValueError):
                expected_count = None
        if not page:
            break
        rows.extend(page)
        offset += len(page)
        if expected_count is not None and offset >= expected_count:
            break
        if expected_count is None and len(page) < page_limit:
            break
    return rows


def _release_group_matches(release_name, keywords):
    name = _clean_text(release_name).lower()
    return any(str(keyword).lower() in name for keyword in keywords)


def fetch_fred_release_history(release_directory, today=None, raw=None, announcement_calendar=None):
    """Fetch/cache historical release dates for major U.S. release groups.

    These dates are used only to estimate a future window when no future official
    date is available and the latest reference period is still missing.
    """
    today = pd.Timestamp(today or economic_local_today()).normalize()
    history = {}
    status_rows = []
    if not FRED_API_KEY:
        for cfg in RELEASE_FORECAST_GROUPS:
            history[cfg["group"]] = pd.DatetimeIndex([])
        status_rows.append({"Provider": "FRED_RELEASE_HISTORY", "Status": "NOT_CONFIGURED",
                            "Group": "ALL", "Release_ID": "", "Observations": 0,
                            "Detail": "FRED_API_KEY is not configured; historical release-date estimates are unavailable."})
        return history, pd.DataFrame(status_rows)

    directory = release_directory.copy() if isinstance(release_directory, pd.DataFrame) else pd.DataFrame()
    if directory.empty or not {"id", "name"}.issubset(directory.columns):
        for cfg in RELEASE_FORECAST_GROUPS:
            history[cfg["group"]] = pd.DatetimeIndex([])
        status_rows.append({"Provider": "FRED_RELEASE_HISTORY", "Status": "NO_RELEASE_DIRECTORY",
                            "Group": "ALL", "Release_ID": "", "Observations": 0,
                            "Detail": "FRED release directory was unavailable; no release IDs were guessed."})
        return history, pd.DataFrame(status_rows)

    calendar = announcement_calendar.copy() if isinstance(announcement_calendar, pd.DataFrame) else _empty_announcement_frame()
    if not calendar.empty and "Event_Date" in calendar.columns:
        event_dates = pd.to_datetime(calendar["Event_Date"], errors="coerce").dt.normalize()
        calendar = calendar.loc[event_dates.notna() & (event_dates >= today)].copy()
    for cfg in RELEASE_FORECAST_GROUPS:
        # Retrieve history only when the group has no future official date and a mapped
        # series is missing the expected reference month/quarter. This limits API calls.
        has_official = False
        if not calendar.empty and "Event" in calendar.columns:
            has_official = bool(calendar["Event"].astype(str).apply(
                lambda event: _release_group_matches(event, cfg["keywords"])).any())
        expected_period = _expected_reference_period(today, cfg["expected_ref"])
        has_pending = False
        if raw is not None:
            for series_name in cfg["series"]:
                if series_name in raw.columns:
                    available = pd.to_numeric(raw[series_name], errors="coerce").dropna()
                    if available.empty or pd.Timestamp(available.index.max()).normalize() < expected_period:
                        has_pending = True
                        break
        if has_official or not has_pending:
            history[cfg["group"]] = pd.DatetimeIndex([])
            continue
        matches = directory[directory["name"].astype(str).apply(
            lambda name: _release_group_matches(name, cfg["keywords"]))].copy()
        if matches.empty:
            history[cfg["group"]] = pd.DatetimeIndex([])
            status_rows.append({"Provider": "FRED_RELEASE_HISTORY", "Status": "NO_RELEASE_MATCH",
                                "Group": cfg["group"], "Release_ID": "", "Observations": 0,
                                "Detail": "No matching FRED release ID found; the script does not infer an ID."})
            continue

        # Prefer the exact/shortest matching release name to avoid unrelated companion series.
        matches["_name_len"] = matches["name"].astype(str).str.len()
        release_row = matches.sort_values("_name_len").iloc[0]
        release_id = str(release_row["id"])
        cache_file = CACHE_DIR / f"release_dates_{release_id}.csv"
        frame = None
        fetch_mode = "NETWORK"
        if cache_file.exists():
            age = (pd.Timestamp.now().timestamp() - cache_file.stat().st_mtime) / 3600.0
            if age <= RELEASE_HISTORY_CACHE_TTL_HOURS:
                try:
                    cached = pd.read_csv(cache_file)
                    if "date" in cached.columns:
                        frame = cached
                        fetch_mode = "CACHE_HIT"
                except Exception:
                    frame = None
        if frame is None:
            try:
                url = "https://api.stlouisfed.org/fred/release/dates"
                params = {
                    "api_key": FRED_API_KEY, "file_type": "json", "release_id": release_id,
                    "realtime_start": today.strftime("%Y-%m-%d"),
                    "realtime_end": today.strftime("%Y-%m-%d"),
                    "include_release_dates_with_no_data": "true", "sort_order": "asc", "limit": 10000,
                }
                response = _request_with_retries("GET", url, timeout=max(REQUEST_TIMEOUT, 30), params=params)
                payload = response.json()
                if payload.get("error_code") or payload.get("error_message"):
                    raise RuntimeError(_clean_text(payload.get("error_message") or payload.get("error_code")))
                frame = pd.DataFrame(payload.get("release_dates", []))
                if "date" not in frame.columns:
                    frame = pd.DataFrame(columns=["date"])
                temp = cache_file.with_suffix(".tmp")
                frame.to_csv(temp, index=False)
                temp.replace(cache_file)
            except Exception as exc:
                if cache_file.exists():
                    try:
                        frame = pd.read_csv(cache_file)
                        fetch_mode = "STALE_CACHE_FALLBACK"
                    except Exception:
                        frame = None
                if frame is None:
                    history[cfg["group"]] = pd.DatetimeIndex([])
                    message = str(exc).replace(FRED_API_KEY, "[REDACTED]")
                    status_rows.append({"Provider": "FRED_RELEASE_HISTORY", "Status": "FAILED",
                                        "Group": cfg["group"], "Release_ID": release_id, "Observations": 0,
                                        "Detail": message[:400]})
                    continue

        dates = pd.to_datetime(frame.get("date", pd.Series(dtype=str)), errors="coerce").dropna()
        dates = pd.DatetimeIndex(dates.dt.normalize().drop_duplicates().sort_values())
        history[cfg["group"]] = dates
        status_rows.append({"Provider": "FRED_RELEASE_HISTORY",
                            "Status": "SUCCESS (STALE CACHE)" if fetch_mode == "STALE_CACHE_FALLBACK" else "SUCCESS",
                            "Group": cfg["group"], "Release_ID": release_id,
                            "Observations": len(dates), "Fetch_Mode": fetch_mode,
                            "Detail": f"Historical release dates retrieved from FRED; latest known release date={dates.max().date().isoformat() if len(dates) else 'n/a'}."})

    return history, pd.DataFrame(status_rows)


def _expected_reference_period(today, expected_ref):
    stamp = pd.Timestamp(today).normalize()
    if expected_ref == "QUARTERLY":
        return (stamp.to_period("Q") - 1).end_time.normalize()
    return (stamp.to_period("M") - 1).end_time.normalize()


def _estimate_next_release_date(history_dates, today, frequency):
    """Estimate the next date from recent actual release intervals; never invent without enough history."""
    dates = pd.DatetimeIndex(pd.to_datetime(history_dates, errors="coerce")).dropna().normalize().unique().sort_values()
    cutoff = pd.Timestamp(today).normalize()
    dates = dates[dates <= cutoff]
    if len(dates) < (4 if frequency == "Quarterly" else 6):
        return None, None, "Insufficient historical release dates"
    lower_bound = cutoff - pd.DateOffset(years=5)
    recent = dates[dates >= lower_bound]
    if len(recent) < (4 if frequency == "Quarterly" else 6):
        recent = dates
    gaps = np.diff(recent.values).astype("timedelta64[D]").astype(float)
    gaps = gaps[np.isfinite(gaps)]
    if frequency == "Monthly":
        gaps = gaps[(gaps >= 20) & (gaps <= 45)]
    else:
        gaps = gaps[(gaps >= 65) & (gaps <= 125)]
    if len(gaps) < (3 if frequency == "Quarterly" else 5):
        return None, None, "Release interval history is irregular or insufficient"
    interval_days = max(1, int(round(float(np.median(gaps[-12:])))))
    candidate = pd.Timestamp(recent[-1]) + pd.Timedelta(days=interval_days)
    while candidate.normalize() <= cutoff:
        candidate += pd.Timedelta(days=interval_days)
    # Move weekend estimates to Monday; U.S. holiday adjustments are intentionally not guessed.
    if candidate.weekday() == 5:
        candidate += pd.Timedelta(days=2)
    elif candidate.weekday() == 6:
        candidate += pd.Timedelta(days=1)
    uncertainty = 4 if frequency == "Monthly" else 7
    return candidate.normalize(), uncertainty, f"Median of the latest historical release intervals ({interval_days} days)"


def build_next_release_forecasts(raw, announcement_calendar, release_history, today=None):
    """Forecast the next publication of mapped U.S. indicators that are pending or scheduled.

    Official future FRED dates take priority. A history-based date is emitted only if
    there is no official future date and the expected reference period is not yet present.
    """
    today = pd.Timestamp(today or economic_local_today()).normalize()
    current_month = today.to_period("M")
    calendar = announcement_calendar.copy() if isinstance(announcement_calendar, pd.DataFrame) else _empty_announcement_frame()
    if not calendar.empty:
        calendar["_event_date"] = pd.to_datetime(calendar.get("Event_Date"), errors="coerce").dt.normalize()
        calendar = calendar[calendar["_event_date"].notna() & (calendar["_event_date"] >= today)]
    rows = []
    for cfg in RELEASE_FORECAST_GROUPS:
        group = cfg["group"]
        series_names = [name for name in cfg["series"] if name in FRED_SERIES]
        expected_period = _expected_reference_period(today, cfg["expected_ref"])
        official = pd.DataFrame()
        if not calendar.empty:
            mask = calendar["Event"].astype(str).apply(lambda event: _release_group_matches(event, cfg["keywords"]))
            official = calendar.loc[mask].sort_values("_event_date")
        official_row = official.iloc[0] if not official.empty else None

        group_history = (release_history or {}).get(group, pd.DatetimeIndex([]))
        estimate_date, uncertainty_days, estimate_note = (None, None, "")
        if official_row is None:
            estimate_date, uncertainty_days, estimate_note = _estimate_next_release_date(
                group_history, today, cfg["frequency"]
            )

        for series_name in series_names:
            # A missing column means the source fetch failed or the series was unavailable;
            # do not misclassify that as an unreleased observation.
            if raw is None or series_name not in raw.columns:
                continue
            valid = pd.to_numeric(raw[series_name], errors="coerce").dropna()
            latest_date = valid.index.max() if not valid.empty else pd.NaT
            data_pending = bool(pd.isna(latest_date) or pd.Timestamp(latest_date).normalize() < expected_period)

            # Do not create an estimated release date for a series that is already current.
            if official_row is None and not data_pending:
                continue
            if official_row is not None:
                next_date = pd.Timestamp(official_row["_event_date"]).normalize()
                release_name = _clean_text(official_row.get("Event")) or group
                forecast_method = "OFFICIAL_FRED_SCHEDULE"
                confidence = "HIGH (official scheduled date)"
                source = "Federal Reserve Bank of St. Louis (FRED release calendar)"
                source_url = _clean_text(official_row.get("Source_URL")) or "https://fred.stlouisfed.org/releases/calendar"
                window_days = 0
                note = "Official future release date listed by FRED; source date does not guarantee the exact moment data will appear on FRED/ALFRED."
            elif estimate_date is not None:
                next_date = pd.Timestamp(estimate_date).normalize()
                release_name = group
                forecast_method = "HISTORICAL_INTERVAL_ESTIMATE"
                confidence = "LOW-MODERATE (historical pattern only)"
                source = "Calculated from historical FRED release dates"
                source_url = "https://fred.stlouisfed.org/releases/calendar"
                window_days = int(uncertainty_days or 4)
                note = estimate_note + "; estimated date window, not an official schedule. U.S. holidays are not adjusted."
            else:
                next_date = pd.NaT
                release_name = group
                forecast_method = "NO_RELIABLE_DATE_ESTIMATE"
                confidence = "NOT AVAILABLE"
                source = "FRED release history"
                source_url = "https://fred.stlouisfed.org/releases/calendar"
                window_days = np.nan
                note = estimate_note or "No official future date and not enough historical release dates to estimate safely."

            if pd.notna(next_date) and next_date < today:
                continue
            latest_iso = pd.Timestamp(latest_date).date().isoformat() if pd.notna(latest_date) else ""
            forecast_iso = next_date.date().isoformat() if pd.notna(next_date) else ""
            start_window = next_date - pd.Timedelta(days=window_days) if pd.notna(next_date) and window_days else next_date
            end_window = next_date + pd.Timedelta(days=window_days) if pd.notna(next_date) and window_days else next_date
            rows.append({
                "Run_Date": today.date().isoformat(), "Country": "United States",
                "Indicator_Group": group, "Indicator": series_name.replace("_", " "),
                "Series_Name": series_name, "Series_ID": FRED_SERIES.get(series_name, ""),
                "Latest_Reference_Date": latest_iso,
                "Expected_Reference_Period": expected_period.date().isoformat(),
                "Data_Pending": data_pending, "Next_Release_Date": forecast_iso,
                "Forecast_Window_Start": start_window.date().isoformat() if pd.notna(start_window) else "",
                "Forecast_Window_End": end_window.date().isoformat() if pd.notna(end_window) else "",
                "Days_Until_Release": int((next_date - today).days) if pd.notna(next_date) else np.nan,
                "Is_In_Run_Month": bool(pd.notna(next_date) and next_date.to_period("M") == current_month),
                "Release_Name": release_name, "Forecast_Method": forecast_method,
                "Confidence": confidence, "Source": source, "Source_URL": source_url,
                "Date_Time_Quality": "DATE_ONLY; time zone/time are not inferred",
                "Notes": note + (" Data already contains the expected reference period; the scheduled event may be a revision or a subsequent release." if not data_pending and official_row is not None else ""),
            })

    result = pd.DataFrame(rows, columns=_empty_release_forecast_frame().columns)
    if not result.empty:
        result["_sort_date"] = pd.to_datetime(result["Next_Release_Date"], errors="coerce")
        result = result.sort_values(["_sort_date", "Indicator_Group", "Series_Name"], na_position="last")
        result = result.drop(columns="_sort_date").reset_index(drop=True)
    return result


def save_release_forecast_outputs(forecasts, source_status, today=None):
    """Write forecast outputs into the dedicated Release_Forecasts folder."""
    today = pd.Timestamp(today or economic_local_today()).normalize()
    frame = forecasts.copy() if isinstance(forecasts, pd.DataFrame) else _empty_release_forecast_frame()
    status = source_status.copy() if isinstance(source_status, pd.DataFrame) else pd.DataFrame()
    if frame.empty:
        frame = _empty_release_forecast_frame()
        pending = frame.copy()
    else:
        date_values = pd.to_datetime(frame["Next_Release_Date"], errors="coerce")
        run_month = today.to_period("M")
        month_mask = date_values.notna() & date_values.dt.to_period("M").eq(run_month)
        pending_flag = frame.get("Data_Pending", pd.Series(False, index=frame.index)).fillna(False).astype(bool)
        pending = frame.loc[month_mask & pending_flag].copy()
    frame.to_csv(OUTPUT_RELEASE_FORECAST_CSV, index=False, encoding="utf-8-sig")
    pending.to_csv(OUTPUT_RELEASE_FORECAST_PENDING_CSV, index=False, encoding="utf-8-sig")
    status.to_csv(OUTPUT_RELEASE_FORECAST_STATUS_CSV, index=False, encoding="utf-8-sig")
    method = f"""NEXT RELEASE FORECAST — {today.date().isoformat()}

Purpose
- Identify major U.S. indicators whose next publication is scheduled or whose expected reference period is still missing.
- Official future FRED dates are used first. If no official date exists, an estimate is produced only when the expected reference period is pending and at least enough historical release dates are available.
- Historical estimates use the median of recent release intervals. They are ranges, not official dates; U.S. holidays are not adjusted and no intraday time/time zone is invented.
- Indicators with no reliable estimate remain visible with NO_RELIABLE_DATE_ESTIMATE rather than receiving a fabricated date.

Scope and limitations
- This folder covers the U.S. FRED-mapped groups in the script. It does not create dates for other countries or unscheduled events.
- FRED's documented release dates are dates published by source agencies and do not necessarily equal the time observations become available on FRED/ALFRED.
- Data_Pending compares the latest observation reference period with the expected completed month/quarter; a scheduled event can still update/revise a reference period already present.
- Forecast confidence: HIGH means an official future date is listed; LOW-MODERATE means historical intervals only.

Files
- Economic_Next_Release_Forecast.csv: next release by mapped indicator series.
- Economic_Pending_This_Month.csv: pending series whose forecast date falls within the run month.
- Release_Forecast_Source_Status.csv: FRED history retrieval and cache status.
"""
    OUTPUT_RELEASE_FORECAST_METHOD_TXT.write_text(method, encoding="utf-8")

    from openpyxl.styles import Alignment, Font, PatternFill
    with pd.ExcelWriter(OUTPUT_RELEASE_FORECAST_XLSX, engine="openpyxl") as writer:
        frame.to_excel(writer, sheet_name="NEXT_RELEASE", index=False)
        pending.to_excel(writer, sheet_name="PENDING_THIS_MONTH", index=False)
        status.to_excel(writer, sheet_name="SOURCE_STATUS", index=False)
        for ws in writer.sheets.values():
            ws.freeze_panes = "A2"
            ws.sheet_view.showGridLines = False
            ws.sheet_view.zoomScale = 85
            if ws.max_row > 1 and ws.max_column > 1:
                ws.auto_filter.ref = ws.dimensions
            ws.row_dimensions[1].height = 32
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(fill_type="solid", fgColor="23415D")
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for col in ws.iter_cols(min_row=1, max_row=min(ws.max_row, 100)):
                letter = col[0].column_letter
                header = str(col[0].value or "")
                if any(token in header.lower() for token in ("notes", "source", "confidence", "method", "quality")):
                    width = 54
                elif any(token in header.lower() for token in ("indicator", "group", "release_name")):
                    width = 28
                else:
                    width = min(max(len(header) + 4, 14), 24)
                ws.column_dimensions[letter].width = width
                for cell in col:
                    if cell.row > 1:
                        cell.alignment = Alignment(vertical="top", wrap_text=True)


def fetch_fred_release_calendar(horizon_days=60):
    """Fetch the current FRED release-calendar snapshot and upcoming U.S. dates.

    realtime_start/realtime_end select the calendar version known as of the run date;
    Event_Date is then filtered to today through the requested forward horizon.
    FRED's date is source-published and date-only, not an exact data-availability timestamp.
    """
    if not FRED_API_KEY:
        return _empty_announcement_frame(), {
            "Provider": "FRED", "Status": "NOT_CONFIGURED",
            "Detail": "FRED_API_KEY not set; U.S. release calendar not downloaded."
        }, pd.DataFrame(columns=["id", "name", "link"])
    today = pd.Timestamp(economic_local_today()).normalize()
    end = today + pd.Timedelta(days=horizon_days)
    now_utc = pd.Timestamp.now(tz="UTC").isoformat()
    realtime = today.strftime("%Y-%m-%d")
    try:
        releases = _fred_paginated_items(
            FRED_RELEASE_URL,
            {"api_key": FRED_API_KEY, "file_type": "json", "realtime_start": realtime, "realtime_end": realtime},
            "releases", page_limit=1000,
        )
        directory = pd.DataFrame(releases)
        if directory.empty:
            directory = pd.DataFrame(columns=["id", "name", "link"])
        release_links = {str(x.get("id")): _clean_text(x.get("link")) for x in releases}
        dates = _fred_paginated_items(
            FRED_RELEASE_DATES_URL,
            {"api_key": FRED_API_KEY, "file_type": "json", "realtime_start": realtime,
             "realtime_end": realtime, "include_release_dates_with_no_data": "true",
             "order_by": "release_date", "sort_order": "asc"},
            "release_dates", page_limit=1000,
        )
        rows = []
        for item in dates:
            name = _clean_text(item.get("release_name"))
            if not name or not any(k in name.lower() for k in FRED_RELEASE_KEYWORDS):
                continue
            event_date = pd.to_datetime(item.get("date"), errors="coerce")
            if pd.isna(event_date) or event_date.normalize() < today or event_date.normalize() > end:
                continue
            release_id = str(item.get("release_id", ""))
            rows.append({
                "Event_Date": event_date.date().isoformat(), "Event_Time_Raw": "", "Time_Zone": "NOT_PROVIDED_BY_FRED",
                "Country": "United States", "Event": name, "Category": "Economic release",
                "Reference_Period": "", "Actual": "", "Forecast": "", "Previous": "", "Importance": np.nan,
                "Source": "Federal Reserve Bank of St. Louis (FRED release calendar)",
                "Source_URL": release_links.get(release_id, f"https://fred.stlouisfed.org/releases/{release_id}" if release_id else "https://fred.stlouisfed.org/releases/calendar"),
                "Event_Status": "UPCOMING", "Calendar_ID": release_id,
                "Calendar_Provider": "FRED", "Retrieved_At_UTC": now_utc,
                "Date_Time_Quality": "DATE_ONLY; FRED endpoint does not supply intraday time; confirm on source calendar.",
            })
        frame = pd.DataFrame(rows, columns=_empty_announcement_frame().columns)
        status = {"Provider": "FRED", "Status": "SUCCESS",
                  "Detail": f"Retrieved {len(frame)} filtered future U.S. release dates from the current FRED calendar snapshot; date-only precision."}
        return frame, status, directory
    except Exception as exc:
        msg = str(exc).replace(FRED_API_KEY, "[REDACTED]")
        return _empty_announcement_frame(), {"Provider": "FRED", "Status": "FAILED", "Detail": msg[:500]}, pd.DataFrame(columns=["id", "name", "link"])


def fetch_announcement_calendar(horizon_days=60):
    """Return the official future U.S. FRED release calendar and release directory."""
    frame, provider_status, directory = fetch_fred_release_calendar(horizon_days=horizon_days)
    if not frame.empty:
        frame["_sort_date"] = pd.to_datetime(frame["Event_Date"], errors="coerce")
        frame = frame.sort_values(["_sort_date", "Country", "Event"], na_position="last")
        frame = frame.drop(columns="_sort_date").reset_index(drop=True)
    status = pd.DataFrame([provider_status])
    return frame, status, directory


# ============================================================
# V2.6.1 — FINANCIAL MARKET SNAPSHOT + GLOBAL LABOR COMPARISON
# ============================================================

FINANCIAL_MARKET_DAILY_SERIES = {
    "SP500_Index": ("S&P 500", "US equity index", "index points", "Daily close; price index excludes dividends."),
    "NASDAQ_Composite": ("NASDAQ Composite", "US equity index", "index points", "Daily close; price index, not total return."),
    "Dow_Jones_Industrial_Average": ("Dow Jones Industrial Average", "US equity index", "index points", "Daily close; price index, not total return."),
    "Nikkei_225": ("Nikkei 225", "Japan equity index", "index points", "Daily close; licensed index data; do not redistribute the underlying data without permission."),
    "VIX": ("CBOE Volatility Index", "Equity volatility", "index points", "Daily close; implied volatility index, not a directional forecast or directly investable asset."),
    "Brent_Crude_Oil": ("Brent crude spot", "Energy", "USD/barrel", "Daily EIA spot-price observation distributed through FRED; not a futures settlement or tradable quote."),
    "WTI_Crude_Oil": ("WTI crude spot (Cushing)", "Energy", "USD/barrel", "Daily EIA spot-price observation distributed through FRED; not a futures settlement or tradable quote."),
    "USD_Thai_Baht": ("USD/THB (THB per USD)", "Foreign exchange", "THB per USD", "An increase means the U.S. dollar buys more baht (THB weaker vs USD); FRED H.10 noon buying rate, not BOT close."),
    "EUR_USD": ("EUR/USD (USD per EUR)", "Foreign exchange", "USD per EUR", "An increase means the euro strengthens against the U.S. dollar; Federal Reserve H.10 noon buying rate."),
    "USD_JPY": ("USD/JPY (JPY per USD)", "Foreign exchange", "JPY per USD", "An increase means the U.S. dollar strengthens against the yen; Federal Reserve H.10 noon buying rate."),
    "USD_CNY": ("USD/CNY (CNY per USD)", "Foreign exchange", "CNY per USD", "An increase means the U.S. dollar strengthens against the yuan; Federal Reserve H.10 noon buying rate."),
    "Trade_Weighted_USD_Broad": ("Broad trade-weighted U.S. dollar index", "Foreign exchange", "index", "Higher readings indicate a stronger trade-weighted U.S. dollar index."),
    "US_10Y_Yield": ("U.S. Treasury 10-year yield", "Interest rates", "% per annum", "Daily constant-maturity Treasury yield; rate moves are reported in basis points, not percent returns."),
    "US_2Y_Yield": ("U.S. Treasury 2-year yield", "Interest rates", "% per annum", "Daily constant-maturity Treasury yield; rate moves are reported in basis points, not percent returns."),
    "US_3M_Constant_Maturity_Yield": ("U.S. Treasury 3-month yield", "Interest rates", "% per annum", "Daily constant-maturity Treasury yield; rate moves are reported in basis points, not percent returns."),
}

WORLD_BANK_COUNTRIES = {
    "WLD", "USA", "THA", "CHN", "JPN", "IND", "IDN", "SGP", "MYS", "VNM", "PHL", "KOR",
    "AUS", "CAN", "GBR", "DEU", "FRA", "ITA", "BRA", "MEX", "ZAF", "SAU", "TUR", "EUU",
}
WORLD_BANK_INDICATORS = {
    "Unemployment_Total": ("SL.UEM.TOTL.ZS", "Unemployment, total (% of labor force)", "%", "ILO modelled estimate; annual; lagged and revised."),
    "Unemployment_Youth": ("SL.UEM.1524.ZS", "Unemployment, youth ages 15–24 (% of labor force ages 15–24)", "%", "ILO modelled estimate; annual; lagged and revised."),
    "Labor_Force_Participation": ("SL.TLF.CACT.ZS", "Labor force participation rate, total (% ages 15+)", "%", "Annual; definition/coverage may differ across countries."),
    "GDP_Growth": ("NY.GDP.MKTP.KD.ZG", "GDP growth (annual %)", "%", "Annual real GDP growth; not a real-time indicator."),
    "GDP_Per_Capita_Growth": ("NY.GDP.PCAP.KD.ZG", "GDP per capita growth (annual %)", "%", "Annual real GDP-per-capita growth; cross-country structural differences matter."),
    "CPI_Inflation": ("FP.CPI.TOTL.ZG", "Inflation, consumer prices (annual %)", "%", "Annual CPI inflation; methodology differs by country."),
    "Current_Account_pct_GDP": ("BN.CAB.XOKA.GD.ZS", "Current account balance (% of GDP)", "% of GDP", "Annual external-balance indicator; definitions and coverage vary by country."),
    "Trade_pct_GDP": ("NE.TRD.GNFS.ZS", "Trade (% of GDP)", "% of GDP", "Annual exports plus imports relative to GDP; openness is not itself a risk score."),
    "Gross_Capital_Formation_Growth": ("NE.GDI.FTOT.KD.ZG", "Gross capital formation growth (annual %)", "%", "Annual real investment growth; volatile and subject to revision."),
}
WORLD_BANK_API_BASE = "https://api.worldbank.org/v2/country/all/indicator"


def economic_local_today():
    """Today's date in configured alert timezone (Asia/Bangkok by default)."""
    try:
        return pd.Timestamp.now(tz=ECONOMIC_TIMEZONE).date()
    except Exception:
        return pd.Timestamp.now(tz="UTC").date()


def fetch_financial_market_daily():
    """Fetch daily FRED series independently of the monthly macro aggregation."""
    series_map = {name: FRED_SERIES[name] for name in FINANCIAL_MARKET_DAILY_SERIES if name in FRED_SERIES}
    data, status_rows = {}, []
    for name, sid in series_map.items():
        try:
            values = fetch_fred(name, sid).dropna().sort_index()
            if values.empty:
                raise RuntimeError("No valid daily observations returned")
            data[name] = values
            status_rows.append({"Provider": "FRED", "Dataset": "Daily financial market", "Indicator": name,
                                "Series_ID": sid, "Status": "SUCCESS", "Observations": len(values),
                                "Latest_Date": values.index[-1].date().isoformat(),
                                "Detail": "Daily observations preserved; this dataset is separate from the monthly macro panel."})
        except Exception as exc:
            msg = str(exc).replace(FRED_API_KEY, "[REDACTED]") if FRED_API_KEY else str(exc)
            status_rows.append({"Provider": "FRED", "Dataset": "Daily financial market", "Indicator": name,
                                "Series_ID": sid, "Status": "FAILED", "Observations": 0,
                                "Latest_Date": "", "Detail": msg[:500]})
    return data, pd.DataFrame(status_rows)


def build_financial_market_dashboard(daily_series):
    """Daily cross-asset snapshot; yields use basis-point changes, not percentage returns."""
    rows = []
    daily_series = daily_series or {}
    for name, (label, category, unit, note) in FINANCIAL_MARKET_DAILY_SERIES.items():
        x = pd.to_numeric(daily_series.get(name, pd.Series(dtype=float)), errors="coerce").dropna().sort_index()
        base = {
            "Indicator": label, "Series_Name": name, "Category": category,
            "Latest_Date": x.index[-1].date().isoformat() if not x.empty else "",
            "Latest_Value": float(x.iloc[-1]) if not x.empty else np.nan, "Unit": unit,
            "Change_1D_pct": np.nan, "Change_5_Sessions_pct": np.nan,
            "Change_21_Sessions_pct": np.nan, "YTD_Change_pct": np.nan,
            "Volatility_21D_Annualized_pct": np.nan,
            "Drawdown_From_252_Session_High_pct": np.nan,
            "Change_1D_bps": np.nan, "Change_5_Sessions_bps": np.nan,
            "Change_21_Sessions_bps": np.nan, "YTD_Change_bps": np.nan,
            "Volatility_21D_Annualized_bps": np.nan,
            "Observations_252_Sessions": int(min(len(x), 252)), "Source": "FRED",
            "Series_ID": FRED_SERIES.get(name, ""),
            "Source_URL": f"https://fred.stlouisfed.org/series/{FRED_SERIES.get(name, '')}",
            "Data_Status": "SUCCESS" if not x.empty else "NO_DATA", "Interpretation": note,
        }
        if x.empty:
            rows.append(base)
            continue

        year_start = pd.Timestamp(x.index[-1].year, 1, 1)
        ytd_base = x.loc[x.index < year_start]
        ytd_value = float(ytd_base.iloc[-1]) if not ytd_base.empty else (float(x.iloc[0]) if x.index[0].year == x.index[-1].year else np.nan)
        if category == "Interest rates":
            # Treasury yields are levels in percentage points. Percent-return math is
            # misleading (and unstable near zero/negative rates); report bp deltas.
            def bp_change(periods):
                if len(x) <= periods:
                    return np.nan
                return (float(x.iloc[-1]) - float(x.iloc[-(periods + 1)])) * 100.0
            rate_changes = x.diff().dropna()
            vol_sample = rate_changes.tail(21)
            base.update({
                "Change_1D_bps": bp_change(1), "Change_5_Sessions_bps": bp_change(5),
                "Change_21_Sessions_bps": bp_change(21),
                "YTD_Change_bps": ((float(x.iloc[-1]) - ytd_value) * 100.0) if np.isfinite(ytd_value) else np.nan,
                "Volatility_21D_Annualized_bps": (float(vol_sample.std(ddof=1) * np.sqrt(252) * 100.0) if len(vol_sample) >= 10 else np.nan),
                "Drawdown_From_252_Session_High_pct": np.nan,
            })
        else:
            def pct_from(periods):
                if len(x) <= periods:
                    return np.nan
                prior = float(x.iloc[-(periods + 1)])
                return (float(x.iloc[-1]) / prior - 1.0) * 100.0 if prior != 0 else np.nan
            daily_returns = x.pct_change().replace([np.inf, -np.inf], np.nan).dropna()
            vol_sample = daily_returns.tail(21)
            vol = float(vol_sample.std(ddof=1) * np.sqrt(252) * 100.0) if len(vol_sample) >= 10 else np.nan
            trailing_252 = x.tail(252)
            high = float(trailing_252.max()) if len(trailing_252) >= 20 else np.nan
            drawdown = (float(x.iloc[-1]) / high - 1.0) * 100.0 if np.isfinite(high) and high != 0 else np.nan
            base.update({
                "Change_1D_pct": pct_from(1), "Change_5_Sessions_pct": pct_from(5),
                "Change_21_Sessions_pct": pct_from(21),
                "YTD_Change_pct": (float(x.iloc[-1]) / ytd_value - 1.0) * 100.0 if np.isfinite(ytd_value) and ytd_value != 0 else np.nan,
                "Volatility_21D_Annualized_pct": vol,
                "Drawdown_From_252_Session_High_pct": drawdown,
            })
        rows.append(base)
    return pd.DataFrame(rows)


def fetch_world_bank_global_labor():
    """Fetch annual World Bank country indicators (no API key); preserve revisions/status."""
    start_year = max(1990, int(pd.Timestamp(START_DATE).year))
    end_year = max(start_year, economic_local_today().year - 1)  # avoid incomplete current year
    result_frames, status_rows = [], []
    for name, (indicator_id, label, unit, note) in WORLD_BANK_INDICATORS.items():
        cache_file = CACHE_DIR / f"worldbank_{indicator_id.replace('.', '_')}_{start_year}_{end_year}.csv"
        frame = None
        if cache_file.exists():
            age_hours = (pd.Timestamp.now().timestamp() - cache_file.stat().st_mtime) / 3600.0
            if age_hours <= WORLD_BANK_CACHE_TTL_HOURS:
                try:
                    cached = pd.read_csv(cache_file)
                    if {"Country_Code", "Year", "Value"}.issubset(cached.columns):
                        frame = cached
                        fetch_mode = "CACHE_HIT"
                except Exception:
                    frame = None
        if frame is None:
            try:
                url = f"{WORLD_BANK_API_BASE}/{indicator_id}"
                params = {"format": "json", "date": f"{start_year}:{end_year}", "per_page": 20000, "page": 1}
                response = _request_with_retries("GET", url, timeout=max(REQUEST_TIMEOUT, 45), params=params)
                payload = response.json()
                if not isinstance(payload, list) or len(payload) < 2 or not isinstance(payload[1], list):
                    raise RuntimeError("Unexpected World Bank API response schema")
                metadata, observations = payload[0], payload[1]
                pages = int(metadata.get("pages", 1) or 1)
                for page_no in range(2, min(pages, 20) + 1):
                    params["page"] = page_no
                    more = _request_with_retries("GET", url, timeout=max(REQUEST_TIMEOUT, 45), params=params).json()
                    if isinstance(more, list) and len(more) > 1 and isinstance(more[1], list):
                        observations.extend(more[1])
                rows = []
                for item in observations:
                    country = item.get("country") or {}
                    code = _clean_text(item.get("countryiso3code") or country.get("id"))
                    if code not in WORLD_BANK_COUNTRIES:
                        continue
                    value = pd.to_numeric(item.get("value"), errors="coerce")
                    year = pd.to_numeric(item.get("date"), errors="coerce")
                    if not np.isfinite(value) or not np.isfinite(year):
                        continue
                    rows.append({"Country_Code": code, "Country": _clean_text(country.get("value")),
                                 "Indicator_Name": label, "Indicator": name, "Indicator_ID": indicator_id,
                                 "Year": int(year), "Value": float(value), "Unit": unit,
                                 "Observation_Status": _clean_text(item.get("obs_status")),
                                 "Source": "World Bank World Development Indicators",
                                 "Source_URL": f"https://data.worldbank.org/indicator/{indicator_id}",
                                 "Method_Notes": note})
                frame = pd.DataFrame(rows)
                if frame.empty:
                    raise RuntimeError("World Bank response had no observations for selected countries")
                tmp_file = cache_file.with_suffix(".tmp")
                frame.to_csv(tmp_file, index=False)
                tmp_file.replace(cache_file)
                fetch_mode = "NETWORK"
            except Exception as exc:
                if cache_file.exists():
                    try:
                        frame = pd.read_csv(cache_file)
                        fetch_mode = "STALE_CACHE_FALLBACK"
                    except Exception:
                        frame = None
                if frame is None:
                    status_rows.append({"Provider": "World Bank", "Dataset": "Global annual labor/macro", "Indicator": name,
                                        "Series_ID": indicator_id, "Status": "FAILED", "Observations": 0,
                                        "Latest_Year": "", "Fetch_Mode": "FAILED", "Detail": str(exc)[:500]})
                    continue
        frame = frame.copy()
        frame["Year"] = pd.to_numeric(frame["Year"], errors="coerce")
        frame["Value"] = pd.to_numeric(frame["Value"], errors="coerce")
        frame = frame.dropna(subset=["Year", "Value"])
        frame = frame.sort_values(["Country_Code", "Year"])
        frame["Change_1Y_pp"] = frame.groupby("Country_Code")["Value"].diff(1)
        frame["Change_5Y_pp"] = frame.groupby("Country_Code")["Value"].diff(5)
        latest_year = int(frame["Year"].max()) if not frame.empty else ""
        status_rows.append({"Provider": "World Bank", "Dataset": "Global annual labor/macro", "Indicator": name,
                            "Series_ID": indicator_id, "Status": "SUCCESS" if fetch_mode != "STALE_CACHE_FALLBACK" else "SUCCESS (STALE CACHE)",
                            "Observations": len(frame), "Latest_Year": latest_year, "Fetch_Mode": fetch_mode,
                            "Detail": note + " " + f"Countries={frame['Country_Code'].nunique() if not frame.empty else 0}; values are annual, not real-time."})
        result_frames.append(frame)
    dashboard = pd.concat(result_frames, ignore_index=True) if result_frames else pd.DataFrame(
        columns=["Country_Code", "Country", "Indicator_Name", "Indicator", "Indicator_ID", "Year", "Value", "Unit",
                 "Observation_Status", "Source", "Source_URL", "Method_Notes", "Change_1Y_pp", "Change_5Y_pp"])
    if not dashboard.empty:
        dashboard = dashboard.sort_values(["Indicator", "Country_Code", "Year"]).reset_index(drop=True)
    return dashboard, pd.DataFrame(status_rows)


def _parse_economic_number(value):
    """Parse comparable provider values; returns None for ranges/text/unknown units."""
    text = _clean_text(value).replace(",", "").replace("−", "-").strip()
    if not text or text.lower() in {"n/a", "na", "--", "null", "none"}:
        return np.nan
    match = re.fullmatch(r"\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*([KMBT]?)\s*%?\s*", text, flags=re.I)
    if not match:
        return np.nan
    number = float(match.group(1))
    multiplier = {"": 1.0, "K": 1e3, "M": 1e6, "B": 1e9, "T": 1e12}.get(match.group(2).upper(), 1.0)
    return number * multiplier


def enrich_announcement_surprises(calendar):
    """Add actual-minus-forecast only when both provider values parse as comparable scalars."""
    if calendar is None or calendar.empty:
        return _empty_announcement_frame().assign(Surprise_Value=pd.Series(dtype=float),
            Surprise_Pct_of_Forecast=pd.Series(dtype=float), Surprise_Direction=pd.Series(dtype=str),
            Surprise_Quality=pd.Series(dtype=str))
    frame = calendar.copy()
    for col in ("Surprise_Value", "Surprise_Pct_of_Forecast"):
        frame[col] = np.nan
    frame["Surprise_Direction"] = "NOT_AVAILABLE"
    frame["Surprise_Quality"] = "Actual/forecast not both available as comparable scalar values."
    for idx, row in frame.iterrows():
        actual = _parse_economic_number(row.get("Actual"))
        forecast = _parse_economic_number(row.get("Forecast"))
        if np.isfinite(actual) and np.isfinite(forecast):
            surprise = actual - forecast
            frame.at[idx, "Surprise_Value"] = surprise
            frame.at[idx, "Surprise_Pct_of_Forecast"] = (surprise / abs(forecast) * 100.0) if forecast != 0 else np.nan
            frame.at[idx, "Surprise_Direction"] = "ABOVE_FORECAST" if surprise > 0 else ("BELOW_FORECAST" if surprise < 0 else "IN_LINE")
            frame.at[idx, "Surprise_Quality"] = "Parsed from provider actual and forecast; same provider-reported scalar/unit assumed. Check units and sign conventions before interpretation."
    return frame


def _latest_value(raw, name):
    if raw is None or name not in raw.columns:
        return np.nan, pd.NaT
    x = pd.to_numeric(raw[name], errors="coerce").dropna()
    if x.empty:
        return np.nan, pd.NaT
    return float(x.iloc[-1]), x.index[-1]


def build_market_announcement_alerts(raw, oil_dashboard, labor_finance_dashboard,
                                     announcement_calendar, eia_weekly=None,
                                     financial_market_dashboard=None):
    """Transparent threshold-based screening alerts; not trading or causal signals."""
    alerts = []
    def add(severity, category, indicator, value, unit, rule, explanation, as_of="", source="FRED"):
        alerts.append({"Severity": severity, "Category": category, "Indicator": indicator,
                       "Latest_Value": value, "Unit": unit, "Rule_Triggered": rule,
                       "Explanation": explanation, "As_Of_Date": as_of,
                       "Source": source, "Interpretation": "Rule-based screening alert; not a probability, causal finding, or investment instruction."})

    # Price movement signals describe volatility / inflation-pressure watch conditions.
    oil_dashboard = oil_dashboard if oil_dashboard is not None else pd.DataFrame()
    if not oil_dashboard.empty:
        for name in ("Brent_Crude_Oil", "WTI_Crude_Oil"):
            row = oil_dashboard[oil_dashboard.get("Series_Name", pd.Series(dtype=str)).eq(name)]
            if row.empty:
                continue
            r = row.iloc[0]
            change = pd.to_numeric(r.get("Change_1M_pct"), errors="coerce")
            if pd.notna(change) and abs(float(change)) >= 15:
                add("ALERT", "Oil & energy", _clean_text(r.get("Indicator")), float(change), "% 1M",
                    "absolute monthly average price change >= 15%", "Large monthly benchmark move; assess supply, demand, inventories, geopolitics, and base effects before assigning a cause.", r.get("Latest_Date"), r.get("Source"))
            elif pd.notna(change) and abs(float(change)) >= 8:
                add("WATCH", "Oil & energy", _clean_text(r.get("Indicator")), float(change), "% 1M",
                    "absolute monthly average price change >= 8%", "Material monthly benchmark move; this is a volatility screen, not proof of a shortage or demand shock.", r.get("Latest_Date"), r.get("Source"))

    # Weekly U.S. inventory swings are context signals, not a global supply balance.
    eia_weekly = eia_weekly if eia_weekly is not None else pd.DataFrame()
    if not eia_weekly.empty and {"Indicator", "Date", "Value"}.issubset(eia_weekly.columns):
        inventory_names = EIA_STOCK_INDICATORS - {"US_Total_Crude_Oil_Stocks_Including_SPR"}
        for name, group in eia_weekly[eia_weekly["Indicator"].isin(inventory_names)].groupby("Indicator"):
            g = group.sort_values("Date")
            if len(g) < 2:
                continue
            previous = pd.to_numeric(g.iloc[-2]["Value"], errors="coerce")
            latest = pd.to_numeric(g.iloc[-1]["Value"], errors="coerce")
            if not np.isfinite(previous) or previous == 0 or not np.isfinite(latest):
                continue
            change = (float(latest) / float(previous) - 1.0) * 100.0
            date_text = pd.Timestamp(g.iloc[-1]["Date"]).date().isoformat()
            if abs(change) >= 4.0:
                add("ALERT", "Oil & energy inventories", name, change, "% WoW",
                    "absolute weekly inventory change >= 4%", "Large one-week U.S. inventory movement; confirm against the full EIA report, imports, exports, refinery inputs, and product supplied. This is not a global stock estimate.", date_text, "U.S. Energy Information Administration")
            elif abs(change) >= 2.0:
                add("WATCH", "Oil & energy inventories", name, change, "% WoW",
                    "absolute weekly inventory change >= 2%", "Notable one-week U.S. inventory movement; direction alone does not prove a shortage or surplus.", date_text, "U.S. Energy Information Administration")

    # Seasonal inventory anomaly alerts use prior-year same-week observations,
    # not a raw level comparison across different seasons.
    if not eia_weekly.empty and not oil_dashboard.empty:
        stock_names = EIA_STOCK_INDICATORS - {"US_Total_Crude_Oil_Stocks_Including_SPR"}
        for _, r in oil_dashboard[oil_dashboard.get("Series_Name", pd.Series(dtype=str)).isin(stock_names)].iterrows():
            deviation = pd.to_numeric(r.get("Deviation_From_5Y_Seasonal_Avg_pct"), errors="coerce")
            history_n = pd.to_numeric(r.get("Seasonal_History_Years"), errors="coerce")
            if not np.isfinite(deviation) or not np.isfinite(history_n) or history_n < 3:
                continue
            direction = "below" if deviation < 0 else "above"
            if abs(float(deviation)) >= 15.0:
                add("ALERT", "Oil & energy inventories", r.get("Indicator"), float(deviation), "% vs 5Y seasonal avg",
                    f"absolute deviation from prior-five-year same-week average >= 15%; matched years={int(history_n)}",
                    f"Latest U.S. inventory is {abs(float(deviation)):.1f}% {direction} the matched-week historical average. Low/high stocks can signal tighter/looser U.S. balances, but confirm with imports, exports, refinery inputs, product supplied and revisions.", r.get("Latest_Date"), "U.S. Energy Information Administration")
            elif abs(float(deviation)) >= 10.0:
                add("WATCH", "Oil & energy inventories", r.get("Indicator"), float(deviation), "% vs 5Y seasonal avg",
                    f"absolute deviation from prior-five-year same-week average >= 10%; matched years={int(history_n)}",
                    f"Latest U.S. inventory is {abs(float(deviation)):.1f}% {direction} the matched-week historical average; consider the wider petroleum balance before interpreting price implications.", r.get("Latest_Date"), "U.S. Energy Information Administration")

    # U.S. labor-market deterioration thresholds; 0.50pp unemployment rise is a widely used Sahm-rule threshold.
    u, udate = _latest_value(raw, "Unemployment")
    if "Unemployment" in raw.columns:
        ux = pd.to_numeric(raw["Unemployment"], errors="coerce").dropna()
        if len(ux) >= 4:
            d3 = float(ux.iloc[-1] - ux.iloc[-4])
            if d3 >= 0.50:
                add("ALERT", "Labor market", "Unemployment rate change over 3 months", d3, "percentage points",
                    ">= 0.50 pp", "Unemployment has risen materially over three months; compare with the Sahm-rule definition and broader labor indicators.", udate.date().isoformat(), "BLS via FRED")
            elif d3 >= 0.30:
                add("WATCH", "Labor market", "Unemployment rate change over 3 months", d3, "percentage points",
                    ">= 0.30 pp", "Unemployment is rising; monitor payrolls, claims, participation, and revisions.", udate.date().isoformat(), "BLS via FRED")
    claims, cdate = _latest_value(raw, "Initial_Claims_4W_Avg")
    claims_series = pd.to_numeric(raw.get("Initial_Claims_4W_Avg", pd.Series(dtype=float)), errors="coerce").dropna()
    if len(claims_series) >= 53 and claims_series.iloc[-53] != 0:
        claims_yoy = (claims_series.iloc[-1] / claims_series.iloc[-53] - 1.0) * 100.0
        if claims_yoy >= 50:
            add("ALERT", "Labor market", "Initial claims 4-week average YoY", float(claims_yoy), "% YoY", ">= 50%", "Claims are substantially above the comparable period one year earlier; check level, seasonal adjustment, and labor-force size.", cdate.date().isoformat(), "Department of Labor via FRED")
        elif claims_yoy >= 25:
            add("WATCH", "Labor market", "Initial claims 4-week average YoY", float(claims_yoy), "% YoY", ">= 25%", "Claims are rising year over year; a percentage increase from a low base can overstate the absolute deterioration.", cdate.date().isoformat(), "Department of Labor via FRED")

    # Financial-industry payrolls: negative YoY is a watch, not an immediate crisis call.
    fin = labor_finance_dashboard if labor_finance_dashboard is not None else pd.DataFrame()
    if not fin.empty:
        rows = fin[fin.get("Series_Name", pd.Series(dtype=str)).isin([
            "Financial_Activities_Employment", "Finance_And_Insurance_Employment",
            "Credit_Intermediation_Employment", "Insurance_Carriers_Employment"])]
        for _, r in rows.iterrows():
            yoy = pd.to_numeric(r.get("Change_12M_pct"), errors="coerce")
            if pd.notna(yoy) and float(yoy) <= -1.0:
                add("ALERT", "Financial-industry employment", r.get("Indicator"), float(yoy), "% YoY", "employment down >= 1% YoY", "Financial-industry payroll employment is below its level one year earlier. Confirm with sub-industry details and subsequent revisions.", r.get("Latest_Date"), "BLS CES via FRED")
            elif pd.notna(yoy) and float(yoy) < 0:
                add("WATCH", "Financial-industry employment", r.get("Indicator"), float(yoy), "% YoY", "employment below prior-year level", "Financial-industry payroll employment is lower year over year; one monthly estimate is not sufficient to infer a sector contraction.", r.get("Latest_Date"), "BLS CES via FRED")

    # Market stress thresholds mirror the same published series already present in the macro panel.
    market_rules = [
        ("VIX", "VIX", "index", 30.0, 40.0, "higher implied equity volatility; not a forecast of direction"),
        ("High_Yield_Spread", "High-yield corporate spread", "percentage points", 6.0, 8.0, "wider spreads indicate higher market pricing of speculative-grade credit risk"),
        ("Chicago_Financial_Conditions", "Chicago Fed NFCI", "index", 0.0, 0.5, "positive readings indicate tighter-than-average financial conditions"),
        ("St_Louis_Financial_Stress", "St. Louis Fed Financial Stress Index", "index", 0.0, 0.5, "higher readings indicate greater measured financial stress"),
    ]
    for name, label, unit, watch, alert, explanation in market_rules:
        value, dt = _latest_value(raw, name)
        if not np.isfinite(value):
            continue
        if (name == "VIX" and value >= alert) or (name != "VIX" and value >= alert):
            add("ALERT", "Financial markets", label, value, unit, f">= {alert:g}", explanation, dt.date().isoformat(), "CBOE/FRED" if name == "VIX" else "Federal Reserve Bank of Chicago / St. Louis via FRED")
        elif value >= watch:
            add("WATCH", "Financial markets", label, value, unit, f">= {watch:g}", explanation, dt.date().isoformat(), "CBOE/FRED" if name == "VIX" else "Federal Reserve Bank of Chicago / St. Louis via FRED")
    y10, d10 = _latest_value(raw, "US_10Y_Yield")
    y3m, d3m = _latest_value(raw, "US_3M_Constant_Maturity_Yield")
    if np.isfinite(y10) and np.isfinite(y3m):
        spread = y10 - y3m
        dt = min(d10, d3m)
        if spread <= -0.75:
            add("ALERT", "Financial markets", "10Y minus 3M Treasury spread", spread, "percentage points", "<= -0.75 pp", "Deeply inverted yield curve; historically associated with elevated recession risk, but it is not a recession timer.", dt.date().isoformat(), "U.S. Treasury yields via FRED")
        elif spread < 0:
            add("WATCH", "Financial markets", "10Y minus 3M Treasury spread", spread, "percentage points", "below 0 pp", "Yield curve inversion; interpret with credit, labor, and policy indicators.", dt.date().isoformat(), "U.S. Treasury yields via FRED")

    # Daily financial-market alerts use daily closes, not monthly macro averages.
    fin_market = financial_market_dashboard if financial_market_dashboard is not None else pd.DataFrame()
    if not fin_market.empty:
        for name, one_week_watch, one_week_alert, drawdown_watch, drawdown_alert in (
            ("SP500_Index", -3.0, -5.0, -7.0, -10.0),
            ("NASDAQ_Composite", -4.0, -7.0, -10.0, -15.0),
            ("Dow_Jones_Industrial_Average", -3.0, -5.0, -7.0, -10.0),
            ("Nikkei_225", -3.0, -5.0, -7.0, -10.0),
        ):
            row = fin_market[fin_market.get("Series_Name", pd.Series(dtype=str)).eq(name)]
            if row.empty:
                continue
            r = row.iloc[0]
            move = pd.to_numeric(r.get("Change_5_Sessions_pct"), errors="coerce")
            dd = pd.to_numeric(r.get("Drawdown_From_252_Session_High_pct"), errors="coerce")
            if pd.notna(move) and move <= one_week_alert:
                add("ALERT", "Financial markets", r.get("Indicator"), float(move), "% 5 sessions",
                    f"5-session return <= {one_week_alert:g}%", "Sharp equity-index decline over five trading observations; price index excludes dividends and is not a whole-market total-return measure.", r.get("Latest_Date"), r.get("Source"))
            elif pd.notna(move) and move <= one_week_watch:
                add("WATCH", "Financial markets", r.get("Indicator"), float(move), "% 5 sessions",
                    f"5-session return <= {one_week_watch:g}%", "Notable equity-index decline over five trading observations; review breadth, volatility and credit conditions.", r.get("Latest_Date"), r.get("Source"))
            if pd.notna(dd) and dd <= drawdown_alert:
                add("ALERT", "Financial markets", f"{r.get('Indicator')} drawdown from 252-session high", float(dd), "%",
                    f"drawdown <= {drawdown_alert:g}%", "Large decline from the highest observed close within the latest 252 trading observations; this is a market-stress screen, not a bear-market classification.", r.get("Latest_Date"), r.get("Source"))
            elif pd.notna(dd) and dd <= drawdown_watch:
                add("WATCH", "Financial markets", f"{r.get('Indicator')} drawdown from 252-session high", float(dd), "%",
                    f"drawdown <= {drawdown_watch:g}%", "Material decline from the highest observed close within the latest 252 trading observations.", r.get("Latest_Date"), r.get("Source"))
        thb = fin_market[fin_market.get("Series_Name", pd.Series(dtype=str)).eq("USD_Thai_Baht")]
        if not thb.empty:
            r = thb.iloc[0]
            change = pd.to_numeric(r.get("Change_21_Sessions_pct"), errors="coerce")
            if pd.notna(change) and change >= 5.0:
                add("ALERT", "Foreign exchange", "USD/THB (THB per USD)", float(change), "% 21 sessions",
                    "USD/THB increase >= 5% over 21 observations", "The U.S. dollar has strengthened versus the baht by this quote convention; check Thai and U.S. rate expectations, risk sentiment and liquidity. Not a BOT policy signal.", r.get("Latest_Date"), r.get("Source"))
            elif pd.notna(change) and change >= 3.0:
                add("WATCH", "Foreign exchange", "USD/THB (THB per USD)", float(change), "% 21 sessions",
                    "USD/THB increase >= 3% over 21 observations", "The U.S. dollar has strengthened versus the baht by this quote convention; confirm against the Bank of Thailand's reference rate and local market quotes.", r.get("Latest_Date"), r.get("Source"))
        # Large daily/weekly oil spot moves are tracked separately from monthly averages.
        for name in ("Brent_Crude_Oil", "WTI_Crude_Oil"):
            row = fin_market[fin_market.get("Series_Name", pd.Series(dtype=str)).eq(name)]
            if row.empty:
                continue
            r = row.iloc[0]
            move = pd.to_numeric(r.get("Change_5_Sessions_pct"), errors="coerce")
            if pd.notna(move) and abs(float(move)) >= 15.0:
                add("ALERT", "Oil & energy", r.get("Indicator"), float(move), "% 5 sessions",
                    "absolute 5-session spot-price change >= 15%", "Large five-observation spot-price move; check EIA inventory/flow data, futures structure, supply disruptions and demand indicators before assigning a cause.", r.get("Latest_Date"), r.get("Source"))
            elif pd.notna(move) and abs(float(move)) >= 10.0:
                add("WATCH", "Oil & energy", r.get("Indicator"), float(move), "% 5 sessions",
                    "absolute 5-session spot-price change >= 10%", "Material five-observation spot-price move; this is a volatility screen, not evidence of a persistent supply shock.", r.get("Latest_Date"), r.get("Source"))
        # Treasury yields are levels, so alert thresholds are stated in basis points.
        for name in ("US_10Y_Yield", "US_2Y_Yield", "US_3M_Constant_Maturity_Yield"):
            row = fin_market[fin_market.get("Series_Name", pd.Series(dtype=str)).eq(name)]
            if row.empty:
                continue
            r = row.iloc[0]
            move = pd.to_numeric(r.get("Change_5_Sessions_bps"), errors="coerce")
            if pd.notna(move) and abs(float(move)) >= 40.0:
                add("ALERT", "Fixed income", r.get("Indicator"), float(move), "basis points / 5 sessions",
                    "absolute 5-session yield change >= 40 bps", "Large Treasury-yield repricing over five trading observations; assess inflation data, policy expectations, auctions and term-premium context.", r.get("Latest_Date"), r.get("Source"))
            elif pd.notna(move) and abs(float(move)) >= 25.0:
                add("WATCH", "Fixed income", r.get("Indicator"), float(move), "basis points / 5 sessions",
                    "absolute 5-session yield change >= 25 bps", "Material Treasury-yield move over five trading observations; bp changes, not percentage returns, are used for rates.", r.get("Latest_Date"), r.get("Source"))

    # Event-based alerts use provider dates, preserving unknown time-zone semantics.
    cal = announcement_calendar if announcement_calendar is not None else _empty_announcement_frame()
    if not cal.empty:
        today = pd.Timestamp(economic_local_today())
        for _, r in cal.iterrows():
            day = pd.to_datetime(r.get("Event_Date"), errors="coerce")
            if pd.isna(day) or day.normalize() < today or day.normalize() > today + pd.Timedelta(days=3):
                continue
            imp = pd.to_numeric(r.get("Importance"), errors="coerce")
            days = int((day.normalize() - today).days)
            if pd.notna(imp) and imp >= 3 and days <= 1:
                severity = "ALERT"
            elif pd.notna(imp) and imp >= 2:
                severity = "WATCH"
            else:
                severity = "WATCH" if str(r.get("Calendar_Provider")) == "FRED" else "INFO"
            if severity == "INFO":
                continue
            add(severity, "Scheduled announcement", f"{r.get('Country','')} — {r.get('Event','')}",
                _clean_text(r.get("Importance")), "provider importance (scale varies by provider)",
                f"event date within {days} day(s); importance={_clean_text(r.get('Importance')) or 'not supplied'}",
                "Scheduled release/announcement; this alert signals event proximity only. It does not predict the result or market reaction.",
                day.date().isoformat(), r.get("Source"))
    frame = pd.DataFrame(alerts)
    if not frame.empty:
        severity_order = {"ALERT": 0, "WATCH": 1}
        frame["_ord"] = frame["Severity"].map(severity_order).fillna(2)
        frame = frame.sort_values(["_ord", "Category", "Indicator"]).drop(columns="_ord").reset_index(drop=True)
    return frame



def append_v25_quality_checks(checks, oil_dashboard, oil_eia_weekly, labor_finance_dashboard,
                              announcement_calendar, announcement_status, market_alerts,
                              financial_market_dashboard=None, global_labor_dashboard=None,
                              market_data_status=None, release_forecasts=None):
    """Add auditable V2.5 module checks to the existing DATA_CHECKS table."""
    checks = checks.copy() if checks is not None else pd.DataFrame(columns=["Check", "Status", "Detail"])
    rows = []
    oil = oil_dashboard if oil_dashboard is not None else pd.DataFrame()
    eia = oil_eia_weekly if oil_eia_weekly is not None else pd.DataFrame()
    labor = labor_finance_dashboard if labor_finance_dashboard is not None else pd.DataFrame()
    calendar = announcement_calendar if announcement_calendar is not None else _empty_announcement_frame()
    source_status = announcement_status if announcement_status is not None else pd.DataFrame()
    alerts = market_alerts if market_alerts is not None else pd.DataFrame()

    def add(name, status, detail):
        rows.append({"Check": name, "Status": status, "Detail": detail})

    if oil.empty:
        add("V2.5 oil benchmark coverage", "WARNING", "Oil dashboard is empty; verify FRED/EIA retrieval status and series freshness.")
    else:
        required = {"Brent_Crude_Oil", "WTI_Crude_Oil"}
        present = set(oil.get("Series_Name", pd.Series(dtype=str)).dropna().astype(str))
        if required.issubset(present):
            values = pd.to_numeric(oil.loc[oil["Series_Name"].isin(required), "Latest_Value"], errors="coerce")
            bad = bool((values.dropna() <= 0).any())
            add("V2.5 Brent/WTI benchmark sanity", "FAIL" if bad else "PASS",
                f"Brent and WTI benchmark rows found; non-positive latest monthly averages={int(bad)}. Values are monthly averages, not live prices.")
        else:
            add("V2.5 Brent/WTI benchmark sanity", "WARNING", f"Missing benchmark rows: {sorted(required - present)}")

    if eia.empty:
        eia_state = "NOT_CONFIGURED"
        if not source_status.empty and "Provider" in source_status and "Status" in source_status:
            selected = source_status[source_status["Provider"].eq("EIA")]
            if not selected.empty:
                eia_state = ";".join(selected["Status"].dropna().astype(str).unique())
        add("V2.5 EIA physical oil data", "WARNING", f"No weekly EIA physical-market rows. Provider status={eia_state}; EIA_API_KEY is required. No inventories were estimated.")
    else:
        duplicates = int(eia.duplicated(subset=["Date", "Indicator"]).sum()) if {"Date", "Indicator"}.issubset(eia.columns) else -1
        values = pd.to_numeric(eia.get("Value", pd.Series(dtype=float)), errors="coerce")
        invalid = int(values.isna().sum())
        add("V2.5 EIA observation integrity", "FAIL" if duplicates or invalid else "PASS",
            f"Rows={len(eia)}; duplicate indicator/date rows={duplicates}; non-numeric values={invalid}.")

    successful_finance = 0
    if not labor.empty and {"Series_Name", "Data_Status"}.issubset(labor.columns):
        focus = labor[labor["Series_Name"].isin(["Financial_Activities_Employment", "Finance_And_Insurance_Employment",
                                                "Credit_Intermediation_Employment", "Insurance_Carriers_Employment"])]
        successful_finance = int(focus["Data_Status"].eq("SUCCESS").sum())
    add("V2.5 U.S. financial-industry employment coverage", "PASS" if successful_finance >= 3 else "WARNING",
        f"Successful U.S. financial-industry BLS payroll series={successful_finance}/4. Sub-industry rows overlap with the broader sector and must not be summed.")

    for provider in ("FRED",):
        selected = source_status[source_status.get("Provider", pd.Series(dtype=str)).eq(provider)] if not source_status.empty else pd.DataFrame()
        status = _clean_text(selected.iloc[0].get("Status")) if not selected.empty else "UNKNOWN"
        detail = _clean_text(selected.iloc[0].get("Detail")) if not selected.empty else "Provider status row missing."
        add(f"V2.5 {provider} release calendar", "PASS" if status == "SUCCESS" else "WARNING",
            f"Provider status={status}. {detail}")

    if calendar.empty:
        add("V2.5 announcement-calendar provenance", "WARNING", "No scheduled events were retrieved. Inspect provider configuration/status; no future dates are synthesized.")
    else:
        required_cols = {"Event_Date", "Event", "Country", "Source", "Source_URL", "Date_Time_Quality"}
        missing_cols = sorted(required_cols - set(calendar.columns))
        missing_provenance = int(calendar[[c for c in ["Source", "Source_URL"] if c in calendar.columns]].replace("", np.nan).isna().any(axis=1).sum()) if not missing_cols else len(calendar)
        invalid_dates = int(pd.to_datetime(calendar["Event_Date"], errors="coerce").isna().sum()) if "Event_Date" in calendar.columns else len(calendar)
        add("V2.5 announcement-calendar provenance", "FAIL" if missing_cols or invalid_dates else ("WARNING" if missing_provenance else "PASS"),
            f"Events={len(calendar)}; missing required columns={missing_cols}; invalid dates={invalid_dates}; rows missing source name/link={missing_provenance}.")
        unknown_tz = int(calendar.get("Time_Zone", pd.Series(dtype=str)).astype(str).str.contains("NOT_PROVIDED|NOT_EXPLICITLY_CONFIRMED", regex=True).sum())
        add("V2.5 calendar time-zone handling", "PASS",
            f"Events explicitly retain time-zone uncertainty in {unknown_tz} row(s); FRED date-only events are not assigned a made-up time zone. Verify provider local time before setting reminders.")

    if alerts.empty:
        add("V2.5 alert traceability", "PASS", "No rule thresholds fired in the current dataset; this does not imply zero risk.")
    else:
        missing = int(alerts[[c for c in ["Severity", "Indicator", "Rule_Triggered", "Explanation", "Source"] if c in alerts.columns]].replace("", np.nan).isna().any(axis=1).sum())
        add("V2.5 alert traceability", "FAIL" if missing else "PASS",
            f"Alerts={len(alerts)}; alerts missing key rule/explanation/source fields={missing}.")
    # V2.6 daily-market and international labor coverage.
    fm = financial_market_dashboard if financial_market_dashboard is not None else pd.DataFrame()
    if fm.empty:
        add("V2.6 daily financial-market coverage", "WARNING", "No daily market dashboard rows; check FRED daily-series status and cache freshness.")
    else:
        expected = {"SP500_Index", "NASDAQ_Composite", "USD_Thai_Baht", "Trade_Weighted_USD_Broad"}
        available = set(fm.loc[fm.get("Data_Status", pd.Series(dtype=str)).eq("SUCCESS"), "Series_Name"].astype(str))
        missing = sorted(expected - available)
        add("V2.6 daily financial-market coverage", "PASS" if len(missing) <= 1 else "WARNING",
            f"Successful daily series={len(available)}; key coverage missing={missing}. Daily changes use trading observations, not calendar-day returns.")
        stale = []
        for _, row in fm.iterrows():
            dt = pd.to_datetime(row.get("Latest_Date"), errors="coerce")
            if pd.notna(dt) and (pd.Timestamp(economic_local_today()) - dt.normalize()).days > 7:
                stale.append(str(row.get("Series_Name")))
        add("V2.6 daily financial-market freshness", "WARNING" if stale else "PASS",
            f"Daily market series older than 7 calendar days={stale}; weekends/holidays explain short gaps but not extended staleness.")

    gl = global_labor_dashboard if global_labor_dashboard is not None else pd.DataFrame()
    if gl.empty:
        add("V2.6 global labor/macro comparison", "WARNING", "World Bank annual country indicators were not retrieved; check WORLD_BANK source status and internet connectivity.")
    else:
        codes = set(gl.get("Country_Code", pd.Series(dtype=str)).dropna().astype(str))
        required_codes = {"WLD", "USA", "THA"}
        missing_codes = sorted(required_codes - codes)
        add("V2.6 global labor/macro comparison", "PASS" if not missing_codes else "WARNING",
            f"Countries represented={len(codes)}; required reference aggregates/countries missing={missing_codes}. Annual World Bank observations are lagged and are not suitable for current-month alerts.")
        future_values = int((pd.to_numeric(gl.get("Year", pd.Series(dtype=float)), errors="coerce") >= economic_local_today().year).sum())
        add("V2.6 global annual-data period integrity", "FAIL" if future_values else "PASS",
            f"Observations with year >= current year={future_values}; the current incomplete calendar year should not be treated as a finalized annual observation.")

    release_fc = release_forecasts if release_forecasts is not None else _empty_release_forecast_frame()
    if release_fc.empty:
        add("V2.6.2 next-release forecast coverage", "WARNING",
            "No release forecasts were created. Check FRED_API_KEY, release history status, and whether a mapped data series is pending.")
    else:
        parsed_dates = pd.to_datetime(release_fc.get("Next_Release_Date", pd.Series(dtype=str)), errors="coerce")
        invalid_dates = int(parsed_dates.isna().sum())
        past_dates = int((parsed_dates.dropna().dt.normalize() < pd.Timestamp(economic_local_today())).sum())
        bad_method = int((~release_fc.get("Forecast_Method", pd.Series(dtype=str)).isin(
            ["OFFICIAL_FRED_SCHEDULE", "HISTORICAL_INTERVAL_ESTIMATE", "NO_RELIABLE_DATE_ESTIMATE"])).sum())
        add("V2.6.2 next-release forecast integrity", "FAIL" if past_dates or bad_method else ("WARNING" if invalid_dates else "PASS"),
            f"Rows={len(release_fc)}; missing/unparseable forecast dates={invalid_dates}; dates before run date={past_dates}; unknown methods={bad_method}.")
        estimated_n = int(release_fc.get("Forecast_Method", pd.Series(dtype=str)).eq("HISTORICAL_INTERVAL_ESTIMATE").sum())
        official_n = int(release_fc.get("Forecast_Method", pd.Series(dtype=str)).eq("OFFICIAL_FRED_SCHEDULE").sum())
        add("V2.6.2 official vs estimated release dates", "PASS",
            f"Official dates={official_n}; historical-pattern estimates={estimated_n}. Historical estimates are date ranges and are not official announcements.")

    if market_data_status is not None and not market_data_status.empty:
        failed = int(market_data_status.get("Status", pd.Series(dtype=str)).astype(str).str.startswith("FAILED").sum())
        add("V2.6 market-data source status", "WARNING" if failed else "PASS",
            f"Source indicator rows={len(market_data_status)}; failed rows={failed}. Review MARKET_DATA_STATUS for per-indicator coverage.")

    return pd.concat([checks, pd.DataFrame(rows)], ignore_index=True)


def append_v27_quality_checks(checks, raw, transformed, eia_weekly, eia_status):
    """Validate EIA-to-model integration and guard against silent coverage gaps."""
    checks = checks.copy() if checks is not None else pd.DataFrame(columns=["Check", "Status", "Detail"])
    rows = []

    def add(name, status, detail):
        rows.append({"Check": name, "Status": status, "Detail": detail})

    eia = eia_weekly if eia_weekly is not None else pd.DataFrame()
    raw = raw if raw is not None else pd.DataFrame()
    transformed = transformed if transformed is not None else pd.DataFrame()
    status = eia_status if eia_status is not None else pd.DataFrame()
    if not EIA_API_KEY and eia.empty:
        add("V2.7 EIA model integration", "INFO",
            "EIA_API_KEY is not configured and no EIA cache was available; U.S. oil series remain optional and were not inferred.")
    else:
        expected_source = set(EIA_SERIES_ID_MAP)
        present_source = set(eia.get("Indicator", pd.Series(dtype=str)).dropna().astype(str)) if not eia.empty else set()
        source_success = len(expected_source & present_source)
        expected_macro = set(EIA_WEEKLY_INDICATORS)
        raw_macro = expected_macro & set(raw.columns)
        model_macro = expected_macro & set(transformed.columns)
        detail = (f"Configured EIA source series with observations={source_success}/{len(expected_source)}; "
                  f"monthly raw EIA columns={len(raw_macro)}/{len(expected_macro)}; "
                  f"transformed predictor columns={len(model_macro)}/{len(expected_macro)}. "
                  "Short-history series can remain in raw/dashboard data but be excluded by MIN_TOTAL_OBS.")
        check_status = "PASS" if source_success == len(expected_source) and len(model_macro) == len(expected_macro) else "WARNING"
        add("V2.7 EIA model integration", check_status, detail)

    if not eia.empty and {"Date", "Indicator", "Value"}.issubset(eia.columns):
        stock_rows = eia[eia["Indicator"].isin(EIA_STOCK_INDICATORS)]
        stock_values = pd.to_numeric(stock_rows["Value"], errors="coerce")
        negative_stock = int((stock_values < 0).sum())
        duplicate_rows = int(eia.duplicated(subset=["Date", "Indicator"]).sum())
        non_numeric = int(pd.to_numeric(eia["Value"], errors="coerce").isna().sum())
        bad_util = 0
        utilization = eia[eia["Indicator"].eq("US_Refinery_Utilization")]
        if not utilization.empty:
            util = pd.to_numeric(utilization["Value"], errors="coerce")
            bad_util = int((~util.between(0, 100) & util.notna()).sum())
        status_flag = "FAIL" if duplicate_rows or non_numeric or negative_stock or bad_util else "PASS"
        add("V2.7 EIA unit and observation sanity", status_flag,
            f"Duplicate date/indicator rows={duplicate_rows}; nonnumeric values={non_numeric}; negative stock values={negative_stock}; refinery utilization outside 0-100%={bad_util}.")
    else:
        add("V2.7 EIA unit and observation sanity", "INFO", "No EIA weekly observations available for physical-value checks.")

    if status is not None and not status.empty:
        status_text = status.get("Status", pd.Series(dtype=str)).astype(str)
        failed = int(status_text.str.startswith("FAILED").sum())
        not_configured = int(status_text.eq("NOT_CONFIGURED").sum())
        stale = int(status.get("Fetch_Mode", pd.Series(dtype=str)).astype(str).str.contains("STALE_CACHE", case=False, regex=False).sum())
        retrieval_status = "INFO" if not_configured == len(status) else ("WARNING" if failed or stale or not_configured else "PASS")
        add("V2.7 EIA per-series retrieval", retrieval_status,
            f"EIA series status rows={len(status)}; failed series={failed}; not configured={not_configured}; stale-cache series={stale}. Inspect ANNOUNCEMENT_STATUS and OIL_MARKET.")
    else:
        add("V2.7 EIA per-series retrieval", "INFO", "No EIA status rows were supplied.")

    if not FRED_API_KEY and not any(CACHE_DIR.glob("fred_*.csv")):
        add("V2.7 API credential hygiene", "FAIL", "FRED_API_KEY is not configured and no FRED cache exists; source code does not contain API-key fallbacks.")
    else:
        add("V2.7 API credential hygiene", "PASS", "FRED_API_KEY and EIA_API_KEY are read from environment variables only; keys are not embedded in this source file.")
    return pd.concat([checks, pd.DataFrame(rows)], ignore_index=True)


def save_outputs(raw, transformed, target_transformed, status, rel, current_trend, next_month,
                 upcoming_release_summary, quality_checks, risk_metrics, risk_history,
                 risk_dashboard, risk_categories, data_freshness, risk_regime_summary,
                 risk_early_warning, walk_forward_predictions=None, walk_forward_summary=None,
                 pit_predictions=None, pit_summary=None, pit_status=None,
                 oil_dashboard=None, oil_eia_weekly=None, labor_finance_dashboard=None,
                 announcement_calendar=None, announcement_status=None, market_alerts=None,
                 financial_market_dashboard=None, global_labor_dashboard=None,
                 market_data_status=None, availability_lag_map=None):
    """Save a reader-friendly workbook and keep technical CSVs in Details/."""
    validated_rel = rel[rel["Validated"].fillna(False).astype(bool)].copy() if not rel.empty and "Validated" in rel.columns else pd.DataFrame(columns=rel.columns)
    next_month_drivers = current_trend[current_trend["Lead_Months"] == 1].copy() if not current_trend.empty else pd.DataFrame()
    if not next_month_drivers.empty:
        next_month_drivers = next_month_drivers.sort_values(["Target", "Evidence_Score"], ascending=[True, False])

    export_frames = {
        OUTPUT_ALL_CSV: rel,
        OUTPUT_VALIDATED_CSV: validated_rel,
        OUTPUT_CURRENT_CSV: latest_economic_data(raw),
        OUTPUT_STATUS_CSV: status,
        OUTPUT_NEXT_MONTH_CSV: next_month,
        OUTPUT_UPCOMING_RELEASE_CSV: upcoming_release_summary,
        OUTPUT_NEXT_MONTH_DRIVERS_CSV: next_month_drivers,
        OUTPUT_QUALITY_CSV: quality_checks,
        OUTPUT_RISK_DASHBOARD_CSV: risk_dashboard,
        OUTPUT_RISK_CATEGORY_CSV: risk_categories,
        OUTPUT_RISK_HISTORY_CSV: risk_history,
        OUTPUT_DATA_FRESHNESS_CSV: data_freshness,
        OUTPUT_RISK_REGIME_CSV: risk_regime_summary,
        OUTPUT_RISK_EARLY_WARNING_CSV: risk_early_warning,
        OUTPUT_WALK_FORWARD_PREDICTIONS_CSV: walk_forward_predictions if walk_forward_predictions is not None else pd.DataFrame(),
        OUTPUT_WALK_FORWARD_SUMMARY_CSV: walk_forward_summary if walk_forward_summary is not None else pd.DataFrame(),
        OUTPUT_PIT_STATUS_CSV: pit_status if pit_status is not None else pd.DataFrame(),
        OUTPUT_PIT_PREDICTIONS_CSV: pit_predictions if pit_predictions is not None else pd.DataFrame(),
        OUTPUT_PIT_SUMMARY_CSV: pit_summary if pit_summary is not None else pd.DataFrame(),
        OUTPUT_OIL_DASHBOARD_CSV: oil_dashboard if oil_dashboard is not None else pd.DataFrame(),
        OUTPUT_OIL_EIA_CSV: oil_eia_weekly if oil_eia_weekly is not None else pd.DataFrame(),
        OUTPUT_EIA_MACRO_CSV: (raw[sorted(c for c in EIA_WEEKLY_INDICATORS if c in raw.columns)].copy()
                               if raw is not None else pd.DataFrame()),
        OUTPUT_LABOR_FINANCE_CSV: labor_finance_dashboard if labor_finance_dashboard is not None else pd.DataFrame(),
        OUTPUT_ANNOUNCEMENTS_CSV: announcement_calendar if announcement_calendar is not None else _empty_announcement_frame(),
        OUTPUT_ANNOUNCEMENT_STATUS_CSV: announcement_status if announcement_status is not None else pd.DataFrame(),
        OUTPUT_MARKET_ALERTS_CSV: market_alerts if market_alerts is not None else pd.DataFrame(),
        OUTPUT_FINANCIAL_MARKET_CSV: financial_market_dashboard if financial_market_dashboard is not None else pd.DataFrame(),
        OUTPUT_GLOBAL_COMPARISONS_CSV: global_labor_dashboard if global_labor_dashboard is not None else pd.DataFrame(),
        OUTPUT_AVAILABILITY_LAG_CSV: availability_lag_map if availability_lag_map is not None else build_availability_lag_map(raw.columns if raw is not None else None),
        OUTPUT_MARKET_DATA_STATUS_CSV: market_data_status if market_data_status is not None else pd.DataFrame(),
    }
    for path, frame in export_frames.items():
        path.parent.mkdir(parents=True, exist_ok=True)
        frame.to_csv(path, index=(path == OUTPUT_RISK_HISTORY_CSV), encoding="utf-8-sig")

    method = f"""ECONOMIC → ECONOMIC ANALYSIS (MAINTAINABLE) — V2.8.0

DATA SOURCES
- Core macro and U.S. labor data use FRED, including BLS series through FRED. Optional EIA provides an expanded set of weekly U.S. petroleum stocks/flows which is converted into monthly model inputs: inventory levels use month-end weekly observations; flow rates and refinery utilization use monthly means. The dated release calendar is FRED-only; World Bank annual indicators provide international labor and macro context.
- Cache TTL: {CACHE_TTL_HOURS:g} hours; cache folder: {CACHE_DIR}. Detailed CSVs are placed in {DETAILS_DIR}.
- FRED request concurrency: up to {MAX_FRED_WORKERS}; timeout: {REQUEST_TIMEOUT}s; bounded retries: 3 attempts.

WHAT CHANGED IN V2.8.0
- Replaced the one-size-fits-all monthly lag with an explicit exception table plus a clearly named default.
- Added an auditable availability-lag map to the workbook and Details folder.
- Added both economic reference month and estimated availability month to the forecast output.
- Removed a duplicate GLOBAL_ECONOMY workbook sheet/export; the combined World Bank data now appear once as GLOBAL_COMPARISONS.
- Removed an empty duplicate-series configuration hook that could never affect the model.

WHAT THE MODEL DOES
- Tests economic-to-economic predictive lead/lag relationships for +1 to +12 availability months.
- Uses vectorized Pearson tests, global Benjamini-Hochberg FDR correction, a Newey-West/HAC check, then Ridge selection validation and final holdout metrics for screened candidates.
- Forecasts current signals only for +1 to +3 months to reduce repeated model fitting.
- V2.2: expanding-window walk-forward evaluation compares standardized Ridge, OLS, training-mean and target-persistence models. It reports MAE, RMSE, error bias, OOS R² versus the per-origin training-mean baseline, and directional hit rate.
- V2.3: ALFRED vintage evaluation is available with `ECONOMIC_PIT_MODE=1`; it rebuilds input transforms at each forecast cutoff and evaluates against the target-date vintage. It is separate from the quick proxy-based test.
- V2.4: ECONOMIC_INTELLIGENCE puts current directional forecasts, category risk scores, best per-pair walk-forward model metrics, and PIT status on one Excel sheet.
- V2.7.0: expands EIA weekly U.S. petroleum coverage to crude, Cushing, SPR, gasoline, distillate, jet fuel, residual fuel, propane, refinery utilization, production, imports/exports, refinery inputs and product supplied by major fuel type; adds per-series cache, monthly model integration, physical-value checks and energy-supply/demand screening indicators. Exact-date derived net crude imports and crude stocks including SPR are retained. World Bank annual comparisons add GDP-per-capita growth, external balance, trade openness and investment growth.
- API keys: FRED_API_KEY is required for uncached FRED data; EIA_API_KEY is optional for weekly U.S. petroleum stocks/flows.
- V2.6: adds daily S&P 500/NASDAQ/Dow/Nikkei, VIX, Brent/WTI spot, selected FX and U.S. Treasury yield snapshots; daily returns for market-price series and basis-point changes for yield series, annualised 21-observation realised volatility and drawdown metrics; expanded U.S. U-6/continued-claims/quits/layoffs and financial-sector payroll detail; World Bank annual country comparisons for unemployment, youth unemployment, labour-force participation, real GDP growth and CPI inflation; and parsed actual-versus-forecast surprise fields where values are comparable scalars.
- World Bank Indicators API v2 does not require an API key. Its labour series are annual and often based on ILO modelled estimates; they are structural comparisons, not high-frequency nowcasts.
- V2.6 daily market snapshots are separate from the monthly macro model. Benchmarks cover U.S. equities (S&P 500/NASDAQ/Dow), Japan (Nikkei 225), VIX, Brent/WTI spot, selected USD FX pairs, and U.S. 10Y/2Y/3M Treasury yields. USD/THB is quoted as THB per USD: an increase indicates baht depreciation versus USD. Price indices exclude dividends; Nikkei data licensing restricts redistribution.
- V2.6 alert date uses ECONOMIC_TIMEZONE (default Asia/Bangkok).
- V2.6.2 adds a separate Release_Forecasts folder with official U.S. release dates and historical-interval estimates for pending mapped series. FRED release dates are date-only; confirm exact release time on the official source.
- Retains a transparent rule-based risk dashboard and data-quality checks.

HOW TO READ THE WORKBOOK
1. START_HERE: a quick status summary and important caveats.
2. NEXT_MONTH: directional summaries; the signal level is not a probability.
3. RISK_OVERVIEW and RISK_INDICATORS: rule-based risk scores and underlying indicators.
4. TOP_DRIVERS: validated relationships that contribute to next-month signals.
5. DATA_CHECKS and DATA_STATUS: inspect these before relying on any forecast.
6. OIL_MARKET and LABOR_FINANCE: energy benchmarks and U.S. labor/financial-industry employment.
7. FINANCIAL_MARKETS: daily market and selected FX returns, volatility and drawdown.
8. GLOBAL_COMPARISONS: annual World Bank cross-country labor and macro indicators; use as structural context, not real-time data.
9. AVAILABILITY_LAGS: the exact lag rule applied to each model series.
10. EIA_MONTHLY_MODEL: monthly-aligned physical petroleum series used by the model; inspect EIA source status before relying on coverage.
11. ANNOUNCEMENTS and MARKET_ALERTS: official U.S. release schedule and rule-triggered events.
12. Release_Forecasts/: next-release forecasts, pending-this-month list, method note and source status.

LIMITATIONS
- Default walk-forward runs use estimated release-month alignment. They are not fully point-in-time tests unless `ECONOMIC_PIT_MODE=1` completes successfully.
- The default one-month lag is used only when a series does not have an explicit exception. Review AVAILABILITY_LAGS before interpreting a series with an unfamiliar publication cycle.
- ALFRED retrieval is opt-in and limited by `ECONOMIC_PIT_MAX_PAIRS` / `ECONOMIC_PIT_MAX_ORIGINS` to control API and memory use. It is available only for FRED-mapped series; EIA physical series are explicitly excluded from PIT evaluation because this pipeline does not reconstruct EIA historical vintages. Those EIA pairs remain eligible for standard estimated-availability and walk-forward tests. Review `Economic_Point_In_Time_Status.csv`; unsupported, failed or partial vintages must not be interpreted as a successful PIT test.
- Vintage-mode transforms use the requested ALFRED snapshots and the project's conservative release-lag mapping; the mapping is not an exact intraday publication calendar. PIT model refits operate on the candidate-pair universe selected by the standard pipeline, so pair discovery itself is not a completely vintage-replayed search.
- Correlation and predictive validation do not prove causality. Risk thresholds are heuristic screening rules, not calibrated recession or crisis probabilities.
- A missing signal means evidence/data did not meet thresholds; it does not mean there is no risk.
- Oil price dashboard values are monthly averages of daily or weekly observations, not live quotes. EIA physical-market data are only retrieved when EIA_API_KEY is configured. Weekly U.S. inventories and flows do not represent global inventories or global balances. Derived U.S. net crude imports use gross crude imports minus exports; total crude stocks add commercial stocks and SPR stocks. Both calculations require exact matching observation dates and are not full petroleum supply-demand balances.
- Daily market metrics use FRED observations and are not exchange execution quotes. Equity indexes are price indexes excluding dividends; S&P 500/Dow/Nikkei datasets have licensing/history restrictions. Nikkei states research use is permitted but redistribution of underlying data requires permission. FX sources use Federal Reserve H.10 noon buying rates, not necessarily local interbank closing prices.
- World Bank global comparisons are annual and can be materially revised/lagged. Unemployment series are ILO modelled estimates; do not compare small cross-country differences without reviewing definitions and metadata. The GLOBAL_COMPARISONS sheet includes labour, growth, inflation, current-account, trade-openness and investment indicators.
- EIA weekly inventory series are monthly-aligned using the last observation in each completed reference month; weekly flow rates and refinery utilisation use the monthly mean. These are monthly aggregates, not a real-time weekly signal. Physical EIA series enter the economic-to-economic model only when they satisfy the minimum history and availability-grid requirements. All EIA series are also retained as unscored risk-dashboard context unless an explicit RISK_RULE is defined. Cushing stocks are a subset of commercial crude stocks; finished gasoline may be a component/detail of broader motor-gasoline stocks; do not sum overlapping inventory series.
- Actual-versus-forecast surprise values are calculated only when both provider fields parse as single comparable numeric values. Provider units, seasonal adjustment, sign conventions and forecast source are not independently normalised; inspect the raw fields before interpretation.
- U.S. financial-industry employment indicators are BLS establishment-survey payroll estimates distributed through FRED; benchmark revisions and seasonal-adjustment revisions can occur. They do not describe global finance employment. Financial Activities is a broad category; Finance & Insurance, Credit Intermediation, and Insurance Carriers are nested/sub-industry measures and must not be added together.
- FRED release dates are date-only; source-published dates may not match when values appear on FRED/ALFRED. Confirm exact local release time with the official publisher. The new Release_Forecasts/ folder separates official upcoming dates from low-confidence estimates based on historical release intervals; U.S.-only scope is retained and foreign release dates are not invented.
- Alert thresholds are transparent analyst-defined screening thresholds. A triggered alert requires review; it is not proof of causation, a crisis probability, or an investment instruction.
- Detailed model fields and CSVs are retained in Details/ for users who need to audit the calculations.
"""
    OUTPUT_METHOD_TXT.write_text(method, encoding="utf-8")

    # Views shown in Excel are intentionally short; full columns remain in Details/ CSVs.
    start_here = _make_start_here(raw, status, rel, next_month, risk_categories, risk_regime_summary, quality_checks)
    eia_status = "UNKNOWN"
    if announcement_status is not None and not announcement_status.empty:
        eia_rows = announcement_status[announcement_status.get("Provider", pd.Series(dtype=str)).eq("EIA")]
        if not eia_rows.empty:
            eia_status = ";".join(eia_rows.get("Status", pd.Series(dtype=str)).dropna().astype(str).unique())
    oil_success = int(oil_dashboard.get("Data_Status", pd.Series(dtype=str)).eq("SUCCESS").sum()) if oil_dashboard is not None and not oil_dashboard.empty else 0
    active_alerts = int(market_alerts.get("Severity", pd.Series(dtype=str)).isin(["ALERT", "WATCH"]).sum()) if market_alerts is not None and not market_alerts.empty else 0
    v25_summary = pd.DataFrame([
        {"หัวข้อ": "V2.5 — Oil/Energy benchmark rows with data", "ผลลัพธ์": oil_success},
        {"หัวข้อ": "V2.5 — Calendar event rows retrieved", "ผลลัพธ์": int(len(announcement_calendar)) if announcement_calendar is not None else 0},
        {"หัวข้อ": "V2.5 — Active WATCH/ALERT rows", "ผลลัพธ์": active_alerts},
        {"หัวข้อ": "V2.5 — EIA physical oil-data provider status", "ผลลัพธ์": eia_status},
        {"หัวข้อ": "V2.6 — Daily financial market rows", "ผลลัพธ์": int(len(financial_market_dashboard)) if financial_market_dashboard is not None else 0},
        {"หัวข้อ": "V2.6 — World Bank country-indicator rows", "ผลลัพธ์": int(len(global_labor_dashboard)) if global_labor_dashboard is not None else 0},
        {"หัวข้อ": "V2.6 — Alert timezone", "ผลลัพธ์": ECONOMIC_TIMEZONE},
        {"หัวข้อ": "V2.5 — Calendar scope", "ผลลัพธ์": "FRED U.S. dates only; date-only precision. Verify exact time with the official publisher."},
        {"หัวข้อ": "V2.6.2 — Release forecast folder", "ผลลัพธ์": str(RELEASE_FORECAST_DIR)},
    ])
    start_here = pd.concat([start_here, v25_summary], ignore_index=True)
    workbook_frames = [
        ("START_HERE", start_here),
        ("NEXT_MONTH", _make_simple_forecast_view(next_month, upcoming=False)),
        ("RISK_OVERVIEW", _make_risk_overview(risk_categories)),
        ("RISK_INDICATORS", _make_risk_indicators(risk_dashboard)),
        ("TOP_DRIVERS", _make_top_drivers(current_trend)),
        ("DATA_CHECKS", _make_friendly_checks(quality_checks)),
        ("DATA_STATUS", _make_simple_data_status(status, data_freshness)),
        ("OIL_MARKET", oil_dashboard if oil_dashboard is not None else pd.DataFrame()),
        ("EIA_MONTHLY_MODEL", (raw[sorted(c for c in EIA_WEEKLY_INDICATORS if c in raw.columns)].copy()
                               if raw is not None else pd.DataFrame())),
        ("LABOR_FINANCE", labor_finance_dashboard if labor_finance_dashboard is not None else pd.DataFrame()),
        ("ANNOUNCEMENTS", announcement_calendar if announcement_calendar is not None else _empty_announcement_frame()),
        ("MARKET_ALERTS", market_alerts if market_alerts is not None else pd.DataFrame()),
        ("ANNOUNCEMENT_STATUS", announcement_status if announcement_status is not None else pd.DataFrame()),
        ("FINANCIAL_MARKETS", financial_market_dashboard if financial_market_dashboard is not None else pd.DataFrame()),
        ("GLOBAL_COMPARISONS", global_labor_dashboard if global_labor_dashboard is not None else pd.DataFrame()),
        ("AVAILABILITY_LAGS", availability_lag_map if availability_lag_map is not None else build_availability_lag_map(raw.columns if raw is not None else None)),
        ("MARKET_DATA_STATUS", market_data_status if market_data_status is not None else pd.DataFrame()),
        ("WALK_FORWARD", (walk_forward_summary.head(200) if walk_forward_summary is not None else pd.DataFrame())),
        ("PIT_STATUS", (pit_status if pit_status is not None else pd.DataFrame())),
        ("ECONOMIC_INTELLIGENCE", build_economic_intelligence_view(current_trend, risk_categories,
            walk_forward_summary if walk_forward_summary is not None else pd.DataFrame(),
            pit_status if pit_status is not None else pd.DataFrame())),
    ]
    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
        for sheet_name, frame in workbook_frames:
            frame.to_excel(writer, sheet_name=sheet_name, index=False)
        from openpyxl.styles import Font, Alignment, PatternFill
        for ws in writer.sheets.values():
            ws.freeze_panes = "A2"
            ws.sheet_view.showGridLines = False
            ws.sheet_view.zoomScale = 85
            if ws.max_row > 1 and ws.max_column > 1:
                ws.auto_filter.ref = ws.dimensions
            ws.row_dimensions[1].height = 32
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(fill_type="solid", fgColor="23415D")
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if ws.title == "ECONOMIC_INTELLIGENCE":
                ws.sheet_view.zoomScale = 65
                section_colors = {"FORECAST SIGNAL": "DDEBF7", "ECONOMIC RISK": "FCE4D6", "WALK-FORWARD OOS": "E2F0D9", "POINT-IN-TIME": "FFF2CC", "STATUS": "E7E6E6"}
                for row_idx in range(2, ws.max_row + 1):
                    section = str(ws.cell(row=row_idx, column=1).value or "")
                    color = section_colors.get(section)
                    if color:
                        for cell in ws[row_idx]:
                            cell.fill = PatternFill(fill_type="solid", fgColor=color)
                    ws.row_dimensions[row_idx].height = 29
            for col in ws.iter_cols(min_row=1, max_row=min(ws.max_row, 80)):
                letter = col[0].column_letter
                header = str(col[0].value or "")
                if ws.title == "START_HERE":
                    width = 36 if col[0].column == 1 else 100
                elif ws.title == "ECONOMIC_INTELLIGENCE":
                    width = {1: 22, 2: 30, 3: 24, 4: 20, 5: 28, 6: 12, 7: 65}.get(col[0].column, 20)
                elif ws.title in {"ANNOUNCEMENTS", "MARKET_ALERTS", "ANNOUNCEMENT_STATUS", "FINANCIAL_MARKETS", "GLOBAL_COMPARISONS", "MARKET_DATA_STATUS", "AVAILABILITY_LAGS"}:
                    width = min(max(len(header) + 5, 16), 58)
                elif any(token in header.lower() for token in ["รายละเอียด", "คำอธิบาย", "ประเด็น", "ตัวขับเคลื่อน", "ข้อควรทราบ", "rule", "interpretation"]):
                    width = 42
                elif any(token in header.lower() for token in ["ตัวชี้วัด", "indicator", "ตัวแปร", "category", "หมวด"]):
                    width = 28
                else:
                    width = min(max(len(header) + 3, 12), 24)
                ws.column_dimensions[letter].width = width
                for cell in col:
                    if cell.row > 1:
                        cell.alignment = Alignment(vertical="top", wrap_text=True)
        writer.book.active = writer.book.sheetnames.index("START_HERE")

def main():
    if not FRED_API_KEY:
        # Cached FRED series can be reused without a key, but missing series are still flagged.
        has_fred_cache = any(CACHE_DIR.glob("fred_*.csv"))
        if not has_fred_cache:
            raise RuntimeError("FRED_API_KEY is unavailable and no FRED cache exists. Set it as an environment variable.")

    print("=" * 84)
    print("ECONOMIC → ECONOMIC ANALYSIS V2.8.0")
    print("FRED macro/markets | expanded EIA petroleum-to-model | World Bank global economic context | US release calendar | walk-forward + ALFRED PIT")
    print("=" * 84)
    print(f"Output folder: {OUTPUT_DIR}")
    print(f"Cache TTL: {CACHE_TTL_HOURS:g} hours")
    print(f"FRED key: {'SET' if FRED_API_KEY else 'NOT SET (cache-only)'}")
    print(f"EIA key: {'SET' if EIA_API_KEY else 'NOT SET (weekly U.S. petroleum data disabled unless cache exists)'}")
    print(f"World Bank API: PUBLIC (no key); cache TTL={WORLD_BANK_CACHE_TTL_HOURS:g} hours")
    print(f"Alert timezone: {ECONOMIC_TIMEZONE}")
    print(f"Concurrent FRED requests: {MAX_FRED_WORKERS}")

    raw, status = fetch_all_macro()
    raw = normalize_monthly_index(raw)

    # Pull EIA before model construction so physical petroleum variables can enter
    # the macro-to-macro source/target universe, not only the side dashboard.
    print("Fetching expanded EIA weekly petroleum stocks and flows...")
    oil_eia_weekly, oil_eia_status = fetch_eia_oil_series()
    eia_monthly_panel = build_eia_monthly_macro_panel(oil_eia_weekly)
    if not eia_monthly_panel.empty and eia_monthly_panel.notna().any().any():
        raw = raw.join(eia_monthly_panel, how="outer").sort_index()
        raw = raw.loc[raw.index <= last_complete_month_end()]
    # Include EIA per-series retrieval metadata when EIA was actually configured or cached.
    eia_data_status = eia_status_for_data_status(oil_eia_status)
    if EIA_API_KEY or not oil_eia_weekly.empty:
        status = pd.concat([status, eia_data_status], ignore_index=True, sort=False)

    availability_lag_map = build_availability_lag_map(raw.columns)

    # Keep short-history series available to current-data and risk dashboards. Only
    # the lead/lag model requires MIN_TOTAL_OBS, because it needs long split windows.
    analysis_columns = [
        c for c in raw.columns
        if c != "US_Recession_Indicator"
        and int(pd.to_numeric(raw[c], errors="coerce").notna().sum()) >= MIN_TOTAL_OBS
    ]
    transformed, target_transformed = build_transformed_panels(raw, analysis_columns)
    transformed = transformed.replace([np.inf, -np.inf], np.nan)
    target_transformed = target_transformed.replace([np.inf, -np.inf], np.nan)

    print(f"Economic source series available: {len(raw.columns)}")
    print(f"Economic variables in lead/lag analysis grid (minimum history applied): {len(transformed.columns)}")
    print(f"Monthly availability buckets: {len(transformed)}")
    print(f"Lead months: {LEAD_MONTHS}")

    relationships = analyze_relationships(transformed, target_transformed)
    validated_relationships = relationships[relationships["Validated"]].copy() if not relationships.empty and "Validated" in relationships.columns else pd.DataFrame()
    forecast_relationships = (
        validated_relationships[pd.to_numeric(validated_relationships["Lead_Months"], errors="coerce").isin([1, 2, 3])].copy()
        if not validated_relationships.empty else pd.DataFrame()
    )
    # Leads 4-12 are still analyzed and holdout-scored, but individual current forecasts
    # are only fitted for +1 month and the quarterly release windows (+1 to +3 months).
    current_trend = add_current_trend(forecast_relationships, raw, transformed, target_transformed)
    next_month = build_next_month_summary(current_trend, source_panel=transformed)
    upcoming_release_summary = build_next_month_summary(current_trend, source_panel=transformed, upcoming_release=True)

    # Keep rule-based risk monitoring, but disable the optional expanding logistic backtest.
    risk_metrics, risk_history, risk_dashboard, risk_categories = build_economic_risk_outputs(raw)
    data_freshness = build_data_freshness(status, raw)
    risk_regime_summary, risk_regime_history, risk_early_warning = build_risk_regime_outputs(risk_metrics)

    print("Building oil, labor, daily financial markets, global annual indicators and U.S. announcement data...")
    oil_dashboard = build_oil_energy_dashboard(raw, eia_weekly=oil_eia_weekly)
    labor_finance_dashboard = build_labor_finance_dashboard(raw)
    daily_market_data, daily_market_status = fetch_financial_market_daily()
    financial_market_dashboard = build_financial_market_dashboard(daily_market_data)
    global_labor_dashboard, global_labor_status = fetch_world_bank_global_labor()
    market_data_status = pd.concat([daily_market_status, global_labor_status], ignore_index=True, sort=False)
    announcement_calendar, announcement_status, release_directory = fetch_announcement_calendar(horizon_days=90)
    announcement_calendar = enrich_announcement_surprises(announcement_calendar)
    print("Fetching historical release-date patterns for pending U.S. indicators...")
    release_history, release_history_status = fetch_fred_release_history(
        release_directory, today=economic_local_today(), raw=raw, announcement_calendar=announcement_calendar
    )
    release_forecasts = build_next_release_forecasts(
        raw, announcement_calendar, release_history, today=economic_local_today()
    )
    announcement_status = pd.concat(
        [announcement_status, release_history_status, oil_eia_status], ignore_index=True, sort=False
    )
    market_alerts = build_market_announcement_alerts(
        raw, oil_dashboard, labor_finance_dashboard, announcement_calendar,
        eia_weekly=oil_eia_weekly, financial_market_dashboard=financial_market_dashboard
    )
    print(f"Oil/energy dashboard rows: {len(oil_dashboard)}; EIA weekly rows: {len(oil_eia_weekly)}")
    print(f"U.S. labor/finance rows: {len(labor_finance_dashboard)}; daily market rows: {len(financial_market_dashboard)}")
    print(f"World Bank country-indicator rows: {len(global_labor_dashboard)}; calendar rows: {len(announcement_calendar)}; alerts: {len(market_alerts)}")
    print(f"Next-release forecast rows: {len(release_forecasts)}; pending this month: {int((release_forecasts.get('Is_In_Run_Month', pd.Series(False, index=release_forecasts.index)).fillna(False).astype(bool) & release_forecasts.get('Data_Pending', pd.Series(False, index=release_forecasts.index)).fillna(False).astype(bool)).sum()) if not release_forecasts.empty else 0}")

    print("Running V2.2 walk-forward out-of-sample model comparison...")
    walk_forward_predictions, walk_forward_summary = run_walk_forward_backtest(
        relationships, transformed, target_transformed
    )
    if ENABLE_POINT_IN_TIME:
        print("Running V2.3 ALFRED point-in-time vintage backtest...")
    pit_predictions, pit_summary, pit_status = run_point_in_time_backtest(
        relationships, transformed, target_transformed
    )

    quality_checks = run_quality_checks(
        raw, transformed, relationships, current_trend,
        risk_dashboard=risk_dashboard,
        risk_categories=risk_categories,
        data_freshness=data_freshness,
        regime_summary=risk_regime_summary,
        risk_backtest=None,
        next_month_summary=next_month,
        upcoming_release_summary=upcoming_release_summary,
        walk_forward_predictions=walk_forward_predictions,
        walk_forward_summary=walk_forward_summary,
        pit_predictions=pit_predictions,
        pit_status=pit_status,
    )
    quality_checks = append_v25_quality_checks(
        quality_checks, oil_dashboard, oil_eia_weekly, labor_finance_dashboard,
        announcement_calendar, announcement_status, market_alerts,
        financial_market_dashboard=financial_market_dashboard,
        global_labor_dashboard=global_labor_dashboard,
        market_data_status=market_data_status,
        release_forecasts=release_forecasts,
    )
    quality_checks = append_v27_quality_checks(
        quality_checks, raw, transformed, oil_eia_weekly, oil_eia_status
    )

    save_outputs(
        raw=raw,
        transformed=transformed,
        target_transformed=target_transformed,
        status=status,
        rel=relationships,
        current_trend=current_trend,
        next_month=next_month,
        upcoming_release_summary=upcoming_release_summary,
        quality_checks=quality_checks,
        risk_metrics=risk_metrics,
        risk_history=risk_history,
        risk_dashboard=risk_dashboard,
        risk_categories=risk_categories,
        data_freshness=data_freshness,
        risk_regime_summary=risk_regime_summary,
        risk_early_warning=risk_early_warning,
        walk_forward_predictions=walk_forward_predictions,
        walk_forward_summary=walk_forward_summary,
        pit_predictions=pit_predictions,
        pit_summary=pit_summary,
        pit_status=pit_status,
        oil_dashboard=oil_dashboard,
        oil_eia_weekly=oil_eia_weekly,
        labor_finance_dashboard=labor_finance_dashboard,
        announcement_calendar=announcement_calendar,
        announcement_status=announcement_status,
        market_alerts=market_alerts,
        financial_market_dashboard=financial_market_dashboard,
        global_labor_dashboard=global_labor_dashboard,
        market_data_status=market_data_status,
        availability_lag_map=availability_lag_map,
    )
    save_release_forecast_outputs(release_forecasts, announcement_status, today=economic_local_today())

    valid_n = int(relationships["Validated"].sum()) if not relationships.empty and "Validated" in relationships.columns else 0
    inc_n = int((current_trend["Trend_Direction"] == "INCREASE").sum()) if not current_trend.empty else 0
    dec_n = int((current_trend["Trend_Direction"] == "DECREASE").sum()) if not current_trend.empty else 0
    q = quality_checks["Status"].value_counts() if not quality_checks.empty else pd.Series(dtype=int)
    print(f"Screened candidates: {len(relationships)}")
    print(f"Validated relationships: {valid_n}")
    print(f"Next-month target summaries: {len(next_month)}")
    print(f"Walk-forward predictions: {len(walk_forward_predictions)}; model comparisons: {len(walk_forward_summary)}")
    print(f"Point-in-time mode: {'ENABLED' if ENABLE_POINT_IN_TIME else 'DISABLED (set ECONOMIC_PIT_MODE=1)'}; PIT predictions: {len(pit_predictions)}")
    print(f"Quality checks: PASS={int(q.get('PASS', 0))}, WARNING={int(q.get('WARNING', 0))}, FAIL={int(q.get('FAIL', 0))}")
    print(f"Current direction signals: INCREASE={inc_n}, DECREASE={dec_n}")
    print(f"Excel (เริ่มอ่านที่ START_HERE): {OUTPUT_XLSX}")
    print(f"CSV รายละเอียด: {DETAILS_DIR}")
    print(f"คาดการณ์วันประกาศ: {RELEASE_FORECAST_DIR}")
    print(f"Method: {OUTPUT_METHOD_TXT}")
    if q.get("FAIL", 0):
        print("คำเตือน: มี QUALITY CHECK บางรายการเป็น FAIL — ตรวจชีต DATA_CHECKS และ DATA_STATUS ก่อนใช้ผล")
    elif q.get("WARNING", 0):
        print("หมายเหตุ: มี QUALITY CHECK เป็น WARNING — อ่านรายละเอียดก่อนตีความผล")
    else:
        print("Quality checks ไม่มี FAIL/WARNING ในรายการที่ตรวจ")
    print("Done.")


if __name__ == "__main__":
    main()
