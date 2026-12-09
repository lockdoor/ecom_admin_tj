import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from ecom_admin_tj.lazada.lazada import Lazada
from ecom_admin_tj.shopee.shopee import Shopee
from ecom_admin_tj.tiktok.tiktok import Tiktok


class TestMappingResolution(unittest.TestCase):
    platforms = (
        (Shopee, 'shopee_item_mapping.xlsx'),
        (Tiktok, 'tiktok_item_mapping.xlsx'),
        (Lazada, 'lazada_item_mapping.xlsx'),
    )

    def test_working_directory_mapping_is_preferred(self):
        for platform_class, filename in self.platforms:
            with self.subTest(platform=platform_class.__name__):
                with tempfile.TemporaryDirectory() as temp_dir:
                    working_directory = Path(temp_dir)
                    mapping_path = working_directory / filename
                    mapping_path.touch()

                    with patch('pathlib.Path.cwd', return_value=working_directory):
                        processor = platform_class(input_file='orders.xlsx')

                    self.assertEqual(processor.MAPPING_FILE, mapping_path)

    def test_package_default_is_used_when_working_directory_has_no_mapping(self):
        for platform_class, filename in self.platforms:
            with self.subTest(platform=platform_class.__name__):
                with tempfile.TemporaryDirectory() as temp_dir:
                    working_directory = Path(temp_dir)

                    with patch('pathlib.Path.cwd', return_value=working_directory):
                        processor = platform_class(input_file='orders.xlsx')

                    self.assertEqual(
                        processor.MAPPING_FILE,
                        processor.SCRIPT_DIR / filename
                    )

    def test_explicit_mapping_file_takes_precedence(self):
        for platform_class, _ in self.platforms:
            with self.subTest(platform=platform_class.__name__):
                with tempfile.TemporaryDirectory() as temp_dir:
                    working_directory = Path(temp_dir)
                    explicit_mapping = working_directory / 'custom_mapping.xlsx'

                    with patch('pathlib.Path.cwd', return_value=working_directory):
                        processor = platform_class(
                            input_file='orders.xlsx',
                            mapping_file=str(explicit_mapping)
                        )

                    self.assertEqual(processor.MAPPING_FILE, str(explicit_mapping))


if __name__ == '__main__':
    unittest.main()
