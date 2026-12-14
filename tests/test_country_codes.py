"""Country repair uses fictional location strings and a small reference list."""
import importlib.util
import unittest

import pandas as pd


@unittest.skipUnless(importlib.util.find_spec('us'), 'us dependency not installed')
class CountryTests(unittest.TestCase):
    def setUp(self):
        self.codes = pd.DataFrame({
            'Código': ['PT', 'US', 'GB', 'GE'],
            'Descrição': ['Portugal', 'Estados Unidos', 'Reino Unido', 'Geórgia'],
        })

    def test_existing_code_is_preserved(self):
        from repair_country_codes import repair
        reservations = pd.DataFrame({
            'country': ['Vive em Lisboa, Portugal', 'Vive em Los Angeles, California', 'Vive em UK'],
            'country_code': [pd.NA, pd.NA, 'GB'],
        })
        self.assertEqual(repair(reservations, self.codes).country_code.tolist(), ['PT', 'US', 'GB'])

    def test_georgia_country_and_us_state(self):
        from py_country_code import build_country_mapping
        locations = pd.Series(['Vive em Tbilisi, Geórgia', 'Vive em Atlanta, Georgia', 'Georgia'])
        result = build_country_mapping(locations, self.codes).country_code
        self.assertEqual(result.iloc[:2].tolist(), ['GE', 'US'])
        self.assertTrue(pd.isna(result.iloc[2]))


if __name__ == '__main__':
    unittest.main()
