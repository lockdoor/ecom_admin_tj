import sqlite3
import tempfile
import unittest
from pathlib import Path

import pandas as pd

from ecom_admin_tj.common.base import Base


class DummyProcessor(Base):
    PLATFORM_NAME = 'dummy'
    ORDER_ID_COLUMN = 'order_id'

    def __init__(
        self,
        input_file,
        output_file,
        database_path,
        order_ids,
        fail_export=False,
        allow_duplicate_orders=False
    ):
        super().__init__(
            input_file=input_file,
            output_file=output_file,
            database_path=database_path,
            allow_duplicate_orders=allow_duplicate_orders
        )
        self.order_ids = order_ids
        self.fail_export = fail_export

    def load_mapping(self):
        return pd.DataFrame()

    def load_main_df(self):
        self.main_df = pd.DataFrame({'order_id': self.order_ids})
        self.order_sn_unique = self.main_df['order_id'].nunique()
        return self.main_df

    def merge_mapping(self):
        return self.main_df

    def calculate_invoice(self):
        return self.main_df

    def calculate_finance_df(self):
        return self.main_df

    def export_excel(self):
        if self.fail_export:
            raise RuntimeError('Synthetic export failure')
        Path(self.output_file).write_text('synthetic output', encoding='utf-8')


class OtherPlatformProcessor(DummyProcessor):
    PLATFORM_NAME = 'other'


class TestOrderRegistry(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.directory = Path(self.temp_dir.name)
        self.database_path = self.directory / 'orders.sqlite3'
        self.input_path = self.directory / 'orders.xlsx'
        self.input_path.touch()

    def tearDown(self):
        self.temp_dir.cleanup()

    def create_processor(self, output_name, processor_class=DummyProcessor, **kwargs):
        return processor_class(
            input_file=str(self.input_path),
            output_file=str(self.directory / output_name),
            database_path=str(self.database_path),
            **kwargs
        )

    def get_registered_rows(self):
        with sqlite3.connect(self.database_path) as connection:
            return connection.execute(
                'SELECT platform, order_id, output_path FROM processed_orders'
            ).fetchall()

    def test_same_input_and_output_can_be_rerun_and_order_ids_are_unique(self):
        processor = self.create_processor('same_output.xlsx', order_ids=['order-1', 'order-1'])

        processor.process()
        processor.process()

        self.assertEqual(
            self.get_registered_rows(),
            [('dummy', 'order-1', str((self.directory / 'same_output.xlsx').resolve()))]
        )

    def test_repeated_order_id_with_different_output_is_rejected(self):
        self.create_processor('first_output.xlsx', order_ids=['order-1']).process()
        second_output = self.directory / 'second_output.xlsx'
        processor = self.create_processor('second_output.xlsx', order_ids=['order-1'])

        with self.assertRaisesRegex(ValueError, 'already processed'):
            processor.process()

        self.assertFalse(second_output.exists())

    def test_explicit_override_tracks_order_id_in_both_outputs(self):
        self.create_processor('first_output.xlsx', order_ids=['order-1']).process()
        self.create_processor(
            'second_output.xlsx',
            order_ids=['order-1'],
            allow_duplicate_orders=True
        ).process()

        rows = self.get_registered_rows()
        self.assertEqual(len(rows), 2)
        self.assertEqual({row[1] for row in rows}, {'order-1'})

    def test_order_ids_are_scoped_by_platform(self):
        self.create_processor('dummy_output.xlsx', order_ids=['order-1']).process()
        self.create_processor(
            'other_output.xlsx',
            processor_class=OtherPlatformProcessor,
            order_ids=['order-1']
        ).process()

        self.assertEqual(len(self.get_registered_rows()), 2)

    def test_failed_export_does_not_register_order_ids(self):
        processor = self.create_processor(
            'failed_output.xlsx',
            order_ids=['order-1'],
            fail_export=True
        )

        with self.assertRaisesRegex(RuntimeError, 'Synthetic export failure'):
            processor.process()

        self.assertEqual(self.get_registered_rows(), [])


if __name__ == '__main__':
    unittest.main()
