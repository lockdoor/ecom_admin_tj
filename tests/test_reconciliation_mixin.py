import unittest
from unittest.mock import patch

import pandas as pd

from ecom_admin_tj.common.reconciliation_mixin import ReconciliationMixin


class TestReconciliationMixin(unittest.TestCase):
    def test_finance_check_reports_duplicate_order_ids_and_admin_date(self):
        class TestFinanceChecker(ReconciliationMixin):
            def _get_finance_column_mapping(self):
                return {}

        reported_df = pd.DataFrame({
            'admin_record_file': [pd.NA],
        })
        admin_df = pd.DataFrame({
            'หมายเลขคำสั่งซื้อ': ['order-1', 'order-1'],
        })

        with patch(
            'ecom_admin_tj.common.reconciliation_mixin.pd.read_excel',
            side_effect=[reported_df, admin_df]
        ):
            with self.assertRaisesRegex(
                ValueError,
                r"duplicate order IDs.*2026-06-12.*order-1"
            ):
                TestFinanceChecker.finance_check(
                    reported_file='report.xlsx',
                    admin_file='admin_20260612_output.xlsx',
                    dry_run=True
                )


if __name__ == '__main__':
    unittest.main()
