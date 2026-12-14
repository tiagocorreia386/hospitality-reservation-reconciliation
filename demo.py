"""Run the original reconciliation engine on two fictional reservations."""
import argparse
import tempfile
from datetime import date
from pathlib import Path
from unittest.mock import patch

import airbnb_core_v8_5 as core
import bulk_update as bulk
from example_workbooks import make_inputs


def run(folder):
    clients, current, source, selection = make_inputs(folder)
    with patch.object(bulk, 'HOME', folder):
        bulk.run_bulk(clients, selection, source, 1, 2025, run_date=date(2025, 2, 1))
    updated = bulk.latest_for(current)
    rows = core.table(core.excel_rows(updated)['Airbnb Data'])
    print('\nReservation   Invoice total   VAT     Commission')
    for row in rows:
        print(f"{row['code']:13} {row['invoice_expected']:13.2f} {row['vat']:7.2f} {row['commission']:12.2f}")


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output', type=Path, help='Create a new folder for the example workbooks.')
    args = parser.parse_args()
    if args.output:
        args.output.mkdir(parents=True, exist_ok=False)
        run(args.output.resolve())
    else:
        with tempfile.TemporaryDirectory() as temp:
            run(Path(temp))
