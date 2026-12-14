# Reservation reconciliation

I built these scripts to update property workbooks from Airbnb reservation exports without overwriting financial figures that had already been checked. The bulk updater assigns reservations to the appropriate workbook, checks the allocation before making changes and builds a consolidated monthly and annual report.

The core preserves the existing Excel workbook by working directly with XLSX XML rather than recreating the sheet, keeping its formulas, styles and monthly layout.

```text
Reservation export -> transaction cleanup -> workbook allocation and preflight
                                            -> dated workbook copies
                                            -> consolidated Excel report
```

A reservation is allocated to the month with the most nights. Rates are read from the workbook inputs; a repeat run with the same data does not add the reservations again. Bulk processing rolls back newly created files if publishing the consolidated report fails.

## Run the example

```sh
python -m pip install -r requirements.txt
python demo.py --output example_run
python -m unittest discover -s tests -v
```

The example creates a new folder containing fictional workbooks. A historical reservation is preserved and a new one is added:

| Reservation | Invoice total (€) | VAT (€) | Commission (€) |
|---|---:|---:|---:|
| DIRECT-001 | 100.00 | 5.00 | 8.50 |
| DIRECT-002 | 200.00 | 10.00 | 16.60 |

The tests cover repeat runs, rollback, financial rounding, transaction consolidation, country repair and the invoice preview. The workbook layout is synthetic, not a real property workbook.

## Files

- `airbnb_core_v8_5.py` — workbook reconciliation, including allocation and financial calculations.
- `bulk_update.py` — batch preflight, updates and consolidated reporting.
- `process_reservations.py`, `combine_reservation_exports.py` — local export processing.
- `py_country_code.py`, `repair_country_codes.py` — country classification and missing-code repair.
- `invoice_preview.py` — review eligible validated rows, planned amounts and pending journal entries. It cannot issue invoices or mark rows invoiced.
- `wait_for_download.py` — the original local download-detection utility; no browser is launched.

## About this version

These are adapted historical operational scripts. Live browser acquisition and invoice issuance are not included. Historical default rates were replaced with explicit inputs. The country classifier leaves ambiguous Georgia locations unresolved instead of automatically treating them as US locations. Country extraction is based on the location text and does not resolve every ambiguous or incomplete address.

This public version includes offline adaptations, fictional examples, tests and review corrections. The reconciliation and bulk-update design and financial rules come from the historical code.
