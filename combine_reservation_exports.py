import argparse
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Border
from openpyxl.utils import get_column_letter

def save_dataframe(
    df: pd.DataFrame,
    output_path: str,
    sheet_name: str = "Sheet1",
    freeze_panes: str = "B2",
    index: bool = True
) -> None:

    df.to_excel(output_path, sheet_name=sheet_name, index=index)

    workbook = load_workbook(output_path)
    worksheet = workbook[sheet_name]

    worksheet.freeze_panes = freeze_panes

    worksheet.auto_filter.ref = worksheet.dimensions

    # Remove default pandas/openpyxl index formatting, but keep header bold
    for row in worksheet.iter_rows():
        for cell in row:
            is_header = cell.row == 1

            cell.font = Font(
                name=cell.font.name,
                size=cell.font.sz,
                bold=is_header,
            )

            cell.border = Border()

    # Auto-fit columns
    for column_index, column_cells in enumerate(worksheet.iter_cols(), start=1):
        max_length = 0
        column_letter = get_column_letter(column_index)

        for cell in column_cells:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))

        worksheet.column_dimensions[column_letter].width = max_length + 2

    workbook.save(output_path)
    print(f"Saved Excel file: {output_path}")


def combine_exports(sources):
    dfs_pages = [pd.read_csv(source, encoding="utf-8") for source in sources]
    df_reservations_full = pd.concat(dfs_pages, ignore_index=True)
    # set the reservation as the index
    df_reservations_full = df_reservations_full.set_index("Código de confirmação")

    # convert the required columns to date
    df_reservations_full["Data de início"] = pd.to_datetime(df_reservations_full["Data de início"], format="%d/%m/%Y")
    df_reservations_full["Data de fim"] = pd.to_datetime(df_reservations_full["Data de fim"], format="%d/%m/%Y")
    df_reservations_full["Reservado"] = pd.to_datetime(df_reservations_full["Reservado"], format="%Y-%m-%d")
    return df_reservations_full


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Combine local reservation CSV pages")
    parser.add_argument("output")
    parser.add_argument("sources", nargs="+")
    args = parser.parse_args()
    save_dataframe(combine_exports(args.sources), args.output)
