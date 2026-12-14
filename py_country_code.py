import re
import unicodedata
import pandas as pd

import pycountry
import us
from rapidfuzz import process, fuzz


def build_country_mapping(
    country_series: pd.Series,
    df_country_codes: pd.DataFrame,
    *,
    fuzzy_threshold: int = 90,
) -> pd.DataFrame:
    """
    Build country fields from an Airbnb-like 'country' column (e.g. "Vive em Bedford, Reino Unido").

    Inputs
    - country_series: pd.Series with strings (can contain NaN)
    - df_country_codes: DataFrame with columns ["Código", "Descrição"] (Portuguese descriptions)

    Returns
    A DataFrame with columns:
    - country_code: ISO2 code (e.g., "US", "PT", "NA")
    - country_desc: matched description from df_country_codes (Portuguese)
    """

    def normalize_text(x):
        if pd.isna(x):
            return pd.NA
        x = str(x).strip().lower()
        x = unicodedata.normalize("NFKD", x)
        x = "".join(ch for ch in x if not unicodedata.combining(ch))  # remove accents
        x = re.sub(r"\s+", " ", x)
        return x

    # --- Prep reference table (robust against blanks / NA issues) ---
    cc = df_country_codes.copy()
    cc["desc_norm"] = cc["Descrição"].map(normalize_text)

    # Map normalized description -> ISO2
    desc_norm_to_iso2 = dict(zip(cc["desc_norm"], cc["Código"]))
    choices = cc["desc_norm"].dropna().unique().tolist()
    valid_iso2 = set(cc["Código"].dropna().unique().tolist())

    # --- Offline classifier helpers ---
    US_TRIGGER_TERMS = {
        "alabama", "alasca", "alaska", "arizona", "arkansas", "california", "colorado",
        "connecticut", "delaware", "florida", "georgia", "havaii", "hawaii", "idaho",
        "illinois", "indiana", "iowa", "kansas", "kentucky", "louisiana", "maine",
        "maryland", "massachusetts", "michigan", "minnesota", "mississippi", "missouri",
        "montana", "nebraska", "nevada", "new hampshire", "novo hampshire",
        "new jersey", "nova jersia", "new mexico", "novo mexico", "new york", "nova iorque",
        "north carolina", "carolina do norte", "south carolina", "carolina do sul",
        "north dakota", "dacola do norte", "south dakota", "dacola do sul",
        "ohio", "oklahoma", "oregon", "pennsylvania", "pensilvania", "rhode island",
        "tennessee", "texas", "utah", "vermont", "virginia", "west virginia", "virginia ocidental",
        "washington", "wisconsin", "wyoming",
        "district of columbia", "distrito de columbia", "washington dc", "washington d c",
    }

    def looks_like_us_subdivision(val_norm: str) -> bool:
        if pd.isna(val_norm) or val_norm is None:
            return False
        s = str(val_norm).strip().lower()
        if not s:
            return False
        if s in US_TRIGGER_TERMS:
            return True
        if len(s) == 2 and us.states.lookup(s.upper()):
            return True
        if us.states.lookup(s):
            return True
        return False

    def pycountry_to_iso2(val_raw: str):
        if pd.isna(val_raw) or val_raw is None:
            return pd.NA
        try:
            c = pycountry.countries.lookup(str(val_raw).strip())
            return c.alpha_2
        except LookupError:
            return pd.NA

    def fuzzy_desc_to_iso2(val_norm: str, threshold: int):
        if pd.isna(val_norm) or val_norm is None:
            return pd.NA
        m = process.extractOne(val_norm, choices, scorer=fuzz.WRatio)
        if not m:
            return pd.NA
        best, score, _ = m
        return desc_norm_to_iso2.get(best) if score >= threshold else pd.NA

    def classify_to_iso2(val_raw: str, val_norm: str, full_location: str):
        if pd.isna(val_raw) or val_raw is None:
            return pd.NA

        raw = str(val_raw).strip()
        raw_upper = raw.upper()

        # already ISO2?
        if len(raw_upper) == 2 and raw_upper in valid_iso2:
            return raw_upper

        # Georgia is both a country and a US state. Resolve explicit context;
        # leave genuinely ambiguous names for manual review.
        if val_norm == 'georgia':
            location = normalize_text(full_location)
            city = location.rsplit(',', 1)[0].strip()
            if re.search(r'\b(atlanta|savannah|augusta)\b', city):
                return 'US'
            if re.search(r'\b(tbilisi|batumi)\b', city) or raw.lower() == 'geórgia':
                return 'GE'
            return pd.NA

        # US subdivision?
        if looks_like_us_subdivision(val_norm):
            return "US"

        # pycountry country lookup
        iso2 = pycountry_to_iso2(raw)
        if pd.notna(iso2):
            return iso2

        # fuzzy fallback (Portuguese official list)
        iso2 = fuzzy_desc_to_iso2(val_norm, threshold=fuzzy_threshold)
        if pd.notna(iso2):
            return iso2

        return pd.NA

    # take last comma-separated part (state/country)
    country_last_part = (
        country_series
        .str.split(",")
        .str[-1]
        .str.strip()
    )

    country_norm = country_last_part.map(normalize_text)

    country_code = pd.Series(
        (classify_to_iso2(raw, norm, full) for raw, norm, full in zip(country_last_part, country_norm, country_series)),
        index=country_series.index,
        dtype="string",
    )

    return pd.DataFrame(
        {
            "country_code": country_code,
        },
        index=country_series.index,
    )