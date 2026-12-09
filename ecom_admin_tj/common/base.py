from abc import ABC, abstractmethod
import pandas as pd
from pathlib import Path
import argparse
import sqlite3
from datetime import datetime
from .excel_format_mixin import ExcelFormatMixin

class Base(ABC, ExcelFormatMixin):
    SCRIPT_DIR: Path | None = None
    MAPPING_FILE: Path | None = None
    ORIGINAL_SHEET_NAME: str | None = None
    PLATFORM_NAME: str | None = None
    ORDER_ID_COLUMN: str | None = None
    
    def __init__(
        self,
        input_file: str,
        output_file: str = None,
        shipping_date: datetime = None,
        mapping_file: str = None,
        database_path: str = None,
        allow_duplicate_orders: bool = False
    ):
        """
        Initialize with input file path
        
        Args:
            input_file: Path to the input Excel file
            output_file: Optional custom output file path
            shipping_date: Optional date for filtering/processing
            mapping_file: Optional custom mapping workbook path
            database_path: Optional SQLite database path
            allow_duplicate_orders: Allow order IDs already in another output
        """
        self.input_file: str = input_file
        self.output_file: str = output_file or self._generate_output_filename()
        self.shipping_date: datetime | None = shipping_date
        self.database_path = (
            Path(database_path).expanduser().resolve()
            if database_path
            else Path.cwd() / 'orders.sqlite3'
        )
        self.allow_duplicate_orders = allow_duplicate_orders
        self.mapping_df: pd.DataFrame | None = None
        self.original_df: pd.DataFrame | None = None
        self.main_df: pd.DataFrame | None = None
        self.finance_df: pd.DataFrame | None = None
        self.merged_df: pd.DataFrame | None = None
        self.invoice_df: pd.DataFrame | None = None
        self.canceled_orders_df: pd.DataFrame | None = None
        self.order_sn_unique: int = 0
        self.merge_left : str | None = None
        self.merge_right : str | None = None
        self.MAPPING_FILE = mapping_file
    
    def _generate_output_filename(self) -> str:
        """Generate output filename from input filename"""
        if self.input_file.endswith('_output.xlsx'):
            return self.input_file
        return self.input_file.replace('.xlsx', '_output.xlsx')

    def _resolve_default_mapping_file(self, default_path: Path) -> Path:
        """Prefer a platform mapping workbook in the current working directory."""
        working_directory_path = Path.cwd() / default_path.name
        if working_directory_path.is_file():
            print(f'Using mapping file from working directory: {working_directory_path}')
            return working_directory_path
        return default_path
    
    @abstractmethod
    def load_mapping(self) -> pd.DataFrame:
        """Load item mapping from Excel file"""
        pass
    
    @abstractmethod
    def load_main_df(self) -> pd.DataFrame:
        """Load main data from input file"""
        pass

    @abstractmethod
    def calculate_finance_df(self) -> pd.DataFrame:
        """Calculate finance dataframe from main_df dataframe"""
        pass

    def load_canceled_orders(self) -> pd.DataFrame:
        """Load canceled orders from input file if exists"""
        if self.canceled_orders_df is None:
            try :
                self.canceled_orders_df = pd.read_excel(self.input_file, sheet_name='canceled_orders', dtype={'canceled_orders_sn': str})
            # ValueError occurs when sheet does not exist
            except (ValueError):
                print('No canceled orders sheet found. Continuing without excluding any orders.')
                self.canceled_orders_df = pd.DataFrame(columns=['canceled_orders_sn'], dtype=str)
        return self.canceled_orders_df
    
    def merge_mapping(self) -> pd.DataFrame:
        """Merge main dataframe with mapping"""
        
        if self.merge_left is None or self.merge_right is None:
            raise ValueError("merge_left and merge_right attributes must be set before merging.")
        
        self.merged_df = pd.merge(
            self.main_df, 
            self.mapping_df, 
            left_on=self.merge_left, 
            right_on=self.merge_right, 
            how='left')
        
        # check NaN after merge
        missing_mapping = self.merged_df[self.merged_df['multiplier'].isna()]
        if not missing_mapping.empty:
            print(f"Warning: No mapping found for")
            for index, row in missing_mapping.iterrows():
                print(row)
            raise ValueError("Mapping incomplete: some items in main_df have no corresponding entry in mapping_df.")

        return self.merged_df
    
    @abstractmethod
    def calculate_invoice(self) -> pd.DataFrame:
        """Calculate invoice from merged dataframe"""
        pass
    
    @abstractmethod
    def export_excel(self) -> None:
        """Export invoice to Excel file"""
        pass
    
    def _cancel_orders_to_excel(self, writer: pd.ExcelWriter) -> None:
        """Export canceled orders to Excel with formatting"""
        self.canceled_orders_df.to_excel(writer, sheet_name='canceled_orders', index=False)
        canceled_sheet = writer.sheets['canceled_orders']
        canceled_sheet.column_dimensions['A'].width = 25  # canceled_orders_sn
        self._formating_header(
            canceled_sheet, row_height=30, font_color='FFFFFF', font_size=16,
            start_color='FF0000', end_color='FF0000', fill_type='solid',
            horizontal='center', vertical='center', wrap_text=True)
        self._formatting_body(
            canceled_sheet, start_row=2, end_row=200, start_col=1, end_col=1,
            row_height=24, font_color='FF0000', font_size=14)

    def _connect_order_database(self) -> sqlite3.Connection:
        """Create the order registry table and return a SQLite connection."""
        if not self.database_path.parent.is_dir():
            raise FileNotFoundError(
                f"Database directory does not exist: {self.database_path.parent}"
            )

        connection = sqlite3.connect(self.database_path, timeout=30)
        try:
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS processed_orders (
                    platform TEXT NOT NULL,
                    order_id TEXT NOT NULL,
                    source_path TEXT NOT NULL,
                    output_path TEXT NOT NULL,
                    processed_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    PRIMARY KEY (platform, order_id, output_path)
                )
                """
            )
            connection.commit()
        except Exception:
            connection.close()
            raise
        return connection

    def _get_order_ids_for_registry(self) -> list[str]:
        if self.ORDER_ID_COLUMN is None:
            raise ValueError(
                f"{self.__class__.__name__} must define ORDER_ID_COLUMN to use the order database."
            )
        if self.main_df is None or self.ORDER_ID_COLUMN not in self.main_df.columns:
            raise ValueError(
                f"Order ID column '{self.ORDER_ID_COLUMN}' was not found in the processed data."
            )

        order_ids = (
            self.main_df[self.ORDER_ID_COLUMN]
            .dropna()
            .map(lambda order_id: str(order_id).strip())
        )
        return list(dict.fromkeys(order_id for order_id in order_ids if order_id))

    def _check_order_ids_not_previously_processed(
        self,
        connection: sqlite3.Connection,
        order_ids: list[str]
    ) -> None:
        if self.PLATFORM_NAME is None:
            raise ValueError(
                f"{self.__class__.__name__} must define PLATFORM_NAME to use the order database."
            )

        source_path = str(Path(self.input_file).expanduser().resolve())
        output_path = str(Path(self.output_file).expanduser().resolve())
        conflicts = {}

        for start in range(0, len(order_ids), 500):
            batch = order_ids[start:start + 500]
            placeholders = ','.join('?' for _ in batch)
            rows = connection.execute(
                f"""
                SELECT order_id, source_path, output_path
                FROM processed_orders
                WHERE platform = ? AND order_id IN ({placeholders})
                """,
                [self.PLATFORM_NAME, *batch]
            ).fetchall()
            for order_id, previous_source, previous_output in rows:
                if previous_source != source_path or previous_output != output_path:
                    conflicts.setdefault(order_id, set()).add(previous_output)

        if conflicts:
            if self.allow_duplicate_orders:
                print(
                    f"⚠️  Allowing {len(conflicts)} previously processed order ID(s) "
                    f"for {self.PLATFORM_NAME} because --allow-duplicate-orders was specified."
                )
                return

            conflict_details = [
                f"{order_id} (previous output: {', '.join(sorted(previous_outputs))})"
                for order_id, previous_outputs in list(conflicts.items())[:5]
            ]
            raise ValueError(
                f"❌ Found {len(conflicts)} order ID(s) already processed for "
                f"{self.PLATFORM_NAME}: {', '.join(conflict_details)}"
                f"{'...' if len(conflicts) > 5 else ''}. "
                "Reruns are allowed only with the same input and output paths."
            )

    def _save_processed_order_ids(
        self,
        connection: sqlite3.Connection,
        order_ids: list[str]
    ) -> None:
        source_path = str(Path(self.input_file).expanduser().resolve())
        output_path = str(Path(self.output_file).expanduser().resolve())

        connection.execute(
            "DELETE FROM processed_orders WHERE platform = ? AND output_path = ?",
            (self.PLATFORM_NAME, output_path)
        )
        connection.executemany(
            """
            INSERT INTO processed_orders (platform, order_id, source_path, output_path)
            VALUES (?, ?, ?, ?)
            """,
            [
                (self.PLATFORM_NAME, order_id, source_path, output_path)
                for order_id in order_ids
            ]
        )

    def process(self) -> None:
        """Main execution flow - template method pattern"""
        print(f"Starting {self.__class__.__name__}...")
        print(f'Reading input file: {self.input_file}')
        print(f'Processing date: {self.shipping_date.strftime("%Y-%m-%d") if self.shipping_date else "Not specified"}')
        
        connection = self._connect_order_database()
        try:
            self.mapping_df = self.load_mapping()
            self.main_df = self.load_main_df()

            connection.execute("BEGIN IMMEDIATE")
            order_ids = self._get_order_ids_for_registry()
            self._check_order_ids_not_previously_processed(connection, order_ids)

            self.merged_df = self.merge_mapping()
            self.invoice_df = self.calculate_invoice()
            self.finance_df = self.calculate_finance_df()

            print(f'Unique order numbers processed: {self.order_sn_unique}')

            print(f'Exporting to Excel file: {self.output_file}')
            self.export_excel()

            self._save_processed_order_ids(connection, order_ids)
            connection.commit()
            print("Process completed successfully!")
        except Exception:
            if connection.in_transaction:
                connection.rollback()
            raise
        finally:
            connection.close()
    
    @classmethod
    def create_argument_parser(cls) -> argparse.ArgumentParser:
        """
        Create argument parser with common arguments
        Subclasses can override to add custom arguments
        
        Returns:
            Configured ArgumentParser instance
        """
        platform_name = cls.__module__.split('.')[-2]
        
        parser = argparse.ArgumentParser(
            description=f'Process {platform_name.capitalize()} orders and generate invoice',
            formatter_class=argparse.RawDescriptionHelpFormatter
        )
        
        parser.add_argument(
            'input_file',
            type=str,
            help='Path to input Excel file'
        )
        
        parser.add_argument(
            '-o', '--output',
            type=str,
            dest='output_file',
            help='Path to output Excel file (default: input_file_output.xlsx)'
        )
        
        parser.add_argument(
            '-d', '--shipping_date',
            type=str,
            dest='shipping_date',
            help='Processing date in YYYY-MM-DD format (default: None)'
        )

        parser.add_argument(
            '-m', '--mapping_file',
            type=str,
            dest='mapping_file',
            help='Path to custom mapping Excel file (default: built-in mapping file)'
        )

        parser.add_argument(
            '--database',
            type=str,
            dest='database_path',
            help='Path to SQLite order database (default: ./orders.sqlite3)'
        )

        parser.add_argument(
            '--allow-duplicate-orders',
            action='store_true',
            help='Allow order IDs already registered in another output file'
        )
        
        return parser
    
    @classmethod
    def from_args(cls, args: list[str] = None):
        """
        Factory method to create instance from command line arguments
        
        Args:
            args: Command line arguments (defaults to sys.argv[1:])
        
        Returns:
            Instance of the class
        """
        parser = cls.create_argument_parser()
        parsed_args = parser.parse_args(args)
        
        # Parse date if provided
        shipping_date = None
        if parsed_args.shipping_date:
            try:
                shipping_date = datetime.strptime(parsed_args.shipping_date, '%Y-%m-%d')
            except ValueError:
                parser.error(f'Invalid date format: {parsed_args.shipping_date}. Use YYYY-MM-DD')

        if parsed_args.mapping_file:
            print(f'Using custom mapping file: {parsed_args.mapping_file}')
        
        return cls(
            input_file=parsed_args.input_file,
            output_file=parsed_args.output_file,
            shipping_date=shipping_date,
            mapping_file=parsed_args.mapping_file,
            database_path=parsed_args.database_path,
            allow_duplicate_orders=parsed_args.allow_duplicate_orders
        )
