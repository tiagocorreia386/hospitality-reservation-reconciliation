import argparse
import pandas as pd
from pandas import DataFrame

def process_airbnb_reservations(df: DataFrame) -> DataFrame:

    # only reservation records - ignore Payout
    df = df[
        df["Tipo"].isin(["Reserva", "Passar Pelo Total"])
    ].copy()

    # financial columns - convert to numbers
    financial_columns = [
        "Montante",
        "Taxa de serviço",
        "Taxa de limpeza",
        "Rendimentos brutos"
    ]

    for col in financial_columns:
        df[col] = pd.to_numeric(
            df[col]
            .astype(str)
            .str.replace(",", ".", regex=False),  # type: ignore
            errors="coerce"
        )

    # split record types
    df_reserva = df[
        df["Tipo"].eq("Reserva")
    ].copy()

    df_passar_total = df[
        df["Tipo"].eq("Passar Pelo Total")
    ].copy()

    # total earnings = Reserva + Passar Pelo Total
    ganhos = (
        df
        .groupby("Código de Confirmação")["Montante"]
        .sum()
    )

    # property taxes = Montante from Passar Pelo Total
    impostos_propriedade = (
        df_passar_total
        .groupby("Código de Confirmação")["Montante"]
        .sum()
    )

    # calculate financial fields directly on Reserva rows
    df_reserva["Ganhos"] = (
        df_reserva["Código de Confirmação"]
        .map(ganhos)
    )

    df_reserva["estadia"] = (
        df_reserva["Rendimentos brutos"]
        - df_reserva["Taxa de limpeza"]
    )

    df_reserva["taxa_limpeza_hospede"] = (
        df_reserva["Taxa de limpeza"]
    )

    df_reserva["taxa_servico_anfitriao"] = (
        df_reserva["Taxa de serviço"]
    )

    df_reserva["impostos_propriedade"] = (
        df_reserva["Código de Confirmação"]
        .map(impostos_propriedade)
    )

    # keep required columns
    df_final = df_reserva[
        [
            "Código de Confirmação",
            "Viajante",
            "Data de início",
            "Data de fim",
            "Noites",
            "Data da reserva",
            "Anúncio",
            "host_name",
            "Ganhos",
            "estadia",
            "taxa_limpeza_hospede",
            "taxa_servico_anfitriao",
            "impostos_propriedade"
        ]
    ].copy()

    # rename columns
    df_final = df_final.rename(
        columns={
            "Código de Confirmação": "Código de confirmação",
            "Viajante": "Nome da pessoa",
            "Noites": "# de noites",
            "Data da reserva": "Reservado"
        }
    )

    return df_final

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Process a local reservation export")
    parser.add_argument("source")
    parser.add_argument("output")
    args = parser.parse_args()
    process_airbnb_reservations(pd.read_excel(args.source)).to_excel(args.output, index=False)
