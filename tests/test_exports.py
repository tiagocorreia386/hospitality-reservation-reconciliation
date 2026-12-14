"""Checks for the local reservation export and invoice preview utilities."""
import hashlib
import tempfile
import time
import unittest
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from combine_reservation_exports import combine_exports, save_dataframe
from example_workbooks import make_inputs
from invoice_preview import check_journal, check_source, read_selection, workbook_plan
from process_reservations import process_airbnb_reservations
from wait_for_download import wait_for_download


class ExportTests(unittest.TestCase):
    def test_payout_excluded_and_tax_combined(self):
        common = {
            'Código de Confirmação': 'DEMO-001', 'Viajante': 'Guest A',
            'Data de início': '2025-02-01', 'Data de fim': '2025-02-03',
            'Noites': 2, 'Data da reserva': '2025-01-01',
            'Anúncio': 'Example Listing', 'host_name': 'Example Host',
        }
        rows = pd.DataFrame([
            {**common, 'Tipo': 'Reserva', 'Montante': '90,50', 'Taxa de serviço': '9,50',
             'Taxa de limpeza': '10,00', 'Rendimentos brutos': '100,00'},
            {**common, 'Tipo': 'Passar Pelo Total', 'Montante': '5,00', 'Taxa de serviço': None,
             'Taxa de limpeza': None, 'Rendimentos brutos': None},
            {**common, 'Tipo': 'Payout', 'Montante': '999', 'Taxa de serviço': 0,
             'Taxa de limpeza': 0, 'Rendimentos brutos': 0},
        ])
        result = process_airbnb_reservations(rows)
        self.assertEqual(len(result), 1)
        self.assertEqual(result.iloc[0]['Ganhos'], 95.5)
        self.assertEqual(result.iloc[0]['estadia'], 90)
        self.assertEqual(result.iloc[0]['impostos_propriedade'], 5)
        self.assertEqual(result.iloc[0]['taxa_servico_anfitriao'], 9.5)

    def test_invoice_preview_does_not_change_workbook_and_rejects_pending(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            clients, current, source, selection = make_inputs(folder)
            wb = load_workbook(current)
            inputs = wb['Inputs']
            inputs['G5'], inputs['H5'] = 'RNAL', 'EXAMPLE'
            inputs['G6'], inputs['H6'] = 'NIF', '000000000'
            inputs['E5'] = .04
            data = wb['Airbnb Data']
            data['U6'], data['X6'], data['T6'] = 'Validated', 'No', 'Stay DIRECT-001'
            wb.save(current)
            wb.close()
            selection.write_text('Run,Client,Workbook,Invoice\nYes,Example Client,example.xlsx,Yes\n', encoding='utf-8')
            digest = hashlib.sha256(current.read_bytes()).hexdigest()
            plans = [workbook_plan(*item) for item in read_selection(selection, clients.resolve())]
            self.assertEqual(len(plans[0]['items']), 1)
            self.assertEqual(plans[0]['items'][0]['total'], 100)
            self.assertNotIn('password', plans[0])
            check_journal(plans, folder / 'empty.jsonl')
            check_source(plans[0])
            self.assertEqual(hashlib.sha256(current.read_bytes()).hexdigest(), digest)
            pending = folder / 'pending.jsonl'
            pending.write_text('{"code":"DIRECT-001","state":"PENDING"}\n', encoding='utf-8')
            with self.assertRaises(ValueError):
                check_journal(plans, pending)

    def test_combine_pages_preserves_codes_and_formatting(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            pages = []
            for i in range(2):
                path = folder / f'page{i}.csv'
                pd.DataFrame({
                    'Código de confirmação': [f'EXAMPLE-{i}'],
                    'Data de início': ['01/02/2025'], 'Data de fim': ['03/02/2025'],
                    'Reservado': ['2025-01-01'],
                }).to_csv(path, index=False)
                pages.append(path)
            result = combine_exports(pages)
            self.assertEqual(result.index.tolist(), ['EXAMPLE-0', 'EXAMPLE-1'])
            report = folder / 'combined.xlsx'
            save_dataframe(result, report)
            wb = load_workbook(report)
            self.assertEqual(wb.active.freeze_panes, 'B2')
            wb.close()

    def test_local_download_detection(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            start = time.time() - 1
            downloaded = folder / 'export.csv'
            downloaded.write_text('example\n')
            self.assertEqual(Path(wait_for_download(folder, start)), downloaded)


if __name__ == '__main__':
    unittest.main()
