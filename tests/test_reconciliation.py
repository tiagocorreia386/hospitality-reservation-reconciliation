"""Synthetic workbook regression checks added for portfolio preparation."""
import hashlib
import os
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook
import airbnb_core_v8_5 as core
import bulk_update as bulk


from example_workbooks import make_inputs


class ReconciliationTests(unittest.TestCase):
    def test_rounding_and_month(self):
        self.assertEqual(core.money('1.005'),1.01)
        self.assertEqual(core.reservation_month('2024-12-31','2025-01-03'),(2025,1))

    def test_bulk_update_and_repeat(self):
        with tempfile.TemporaryDirectory() as temp:
            folder=Path(temp)
            clients,current,source,selection=make_inputs(folder)
            original=hashlib.sha256(current.read_bytes()).hexdigest()
            with patch.object(bulk,'HOME',folder):
                bulk.run_bulk(clients,selection,source,1,2025,dry_run=True,run_date=date(2025,2,1))
                self.assertEqual(list(clients.glob('*.xlsx')),[current])
                bulk.run_bulk(clients,selection,source,1,2025,run_date=date(2025,2,1))
                updated=bulk.latest_for(current)
                self.assertNotEqual(updated,current)
                rows={r['code']:r for r in core.table(core.excel_rows(updated)['Airbnb Data'])}
                self.assertEqual(set(rows),{'DIRECT-001','DIRECT-002'})
                self.assertEqual(rows['DIRECT-001']['invoice_expected'],100)
                self.assertEqual(rows['DIRECT-001']['commission'],8.5)
                self.assertEqual(rows['DIRECT-002']['invoice_expected'],200)
                self.assertEqual(rows['DIRECT-002']['vat'],10)
                self.assertEqual(rows['DIRECT-002']['tax_expected'],4)
                self.assertEqual(rows['DIRECT-002']['commission'],16.6)
                report=folder/'Consolidated Reports'/'Consolidated_Client_Summary_2025-01.xlsx'
                self.assertEqual(len(core.excel_rows(report)),13)
                wb=load_workbook(updated); self.assertTrue(wb['Summary']['E7'].value.startswith('=')); wb.close()
                before=set(clients.glob('*.xlsx'))
                bulk.run_bulk(clients,selection,source,1,2025,run_date=date(2025,2,1))
                self.assertEqual(set(clients.glob('*.xlsx')),before)
                self.assertEqual(hashlib.sha256(current.read_bytes()).hexdigest(),original)

    def test_failed_report_publish_rolls_back(self):
        with tempfile.TemporaryDirectory() as temp:
            folder=Path(temp); clients,current,source,selection=make_inputs(folder)
            report_folder=folder/'Consolidated Reports'; report_folder.mkdir()
            report=report_folder/'Consolidated_Client_Summary_2025-01.xlsx'; report.write_bytes(b'old report')
            real_replace = os.replace
            report_attempted = []
            def replace(src, dst):
                if Path(dst) == report:
                    self.assertEqual(len(list(clients.glob('*.xlsx'))), 2)
                    report_attempted.append(True)
                    raise PermissionError('synthetic locked report')
                return real_replace(src, dst)
            with patch.object(bulk,'HOME',folder),patch.object(bulk.os,'replace',side_effect=replace):
                with self.assertRaises(bulk.ValidationError):
                    bulk.run_bulk(clients,selection,source,1,2025,run_date=date(2025,2,1))
            self.assertEqual(report_attempted,[True])
            self.assertEqual(list(clients.glob('*.xlsx')),[current]); self.assertEqual(report.read_bytes(),b'old report')

if __name__=='__main__':
    unittest.main()
