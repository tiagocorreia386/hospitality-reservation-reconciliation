import argparse
import pandas as pd
from py_country_code import build_country_mapping


def repair(df_reservations_full, df_country_codes):
    # mask rows with missing country_code
    mask_missing = (
        df_reservations_full["country_code"].isna() |
        (df_reservations_full["country_code"].astype(str).str.strip() == "")
    )

    # build mapping only for missing rows
    result = build_country_mapping(
        df_reservations_full.loc[mask_missing, "country"],
        df_country_codes
    )

    # update only missing rows
    df_reservations_full.loc[mask_missing, "country_code"] = result["country_code"].values
    return df_reservations_full


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Fill missing country codes in a local export")
    parser.add_argument("source")
    parser.add_argument("country_codes", help="Separate reference workbook (Código, Descrição)")
    parser.add_argument("output")
    args = parser.parse_args()
    repair(pd.read_excel(args.source), pd.read_excel(args.country_codes)).to_excel(args.output, index=False)
