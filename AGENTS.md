# Project Guide

## Purpose and Structure

This Python package processes Excel order exports for Shopee, TikTok, and Lazada. It joins marketplace items to internal stock items, produces invoice/stock summaries, and provides platform-specific finance reconciliation.

- `ecom_admin_tj/common/base.py` defines the order-processing flow and shared mapping behavior.
- `ecom_admin_tj/common/cli/platform_runner.py` runs marketplace processors from their module entry points.
- `ecom_admin_tj/common/finance_base_mixin.py` and `reconciliation_mixin.py` provide shared finance processing.
- Platform-specific parsing and calculations live under `ecom_admin_tj/shopee/`, `ecom_admin_tj/tiktok/`, and `ecom_admin_tj/lazada/`.

## Business Rules

- Shopee combines orders marked `No` for tax invoices into one invoice group; orders marked `Yes` are invoiced separately by order.
- TikTok and Lazada currently produce stock-item summaries without Shopee's tax-request grouping.
- Mapping workbooks are maintained by users. One platform item may map to multiple stock items. `multiplier` converts sold quantity to stock quantity; Shopee's `ratio` allocates the net sale amount across mapped stock items.
- An item without a valid mapping is an error. Do not silently drop unmapped items or continue with incomplete stock quantities.
- Preserve marketplace-specific calculations and workbook sheet/column names when changing shared processing code.

## Environment and Commands

Use `uv` for environment setup and execution. The intended runtime is Python 3.10 or newer on supported operating systems.

```sh
uv sync
uv run python -m ecom_admin_tj.shopee input.xlsx
uv run python -m ecom_admin_tj.tiktok input.xlsx
uv run python -m ecom_admin_tj.lazada input.xlsx
```

The order-processing CLI accepts `-o/--output` for an output path, `-d/--shipping_date` for a processing date, and `-m/--mapping_file` for a custom mapping workbook. The shipping date is used by Shopee; TikTok and Lazada do not use it.

Mapping-template entry points include `uv run python -m ecom_admin_tj.tiktok.mapping` and `uv run python -m ecom_admin_tj.lazada.mapping`. Run them from the repository root: their scripts use repository-relative paths and generate Excel files from local catalog inputs. Review and back up manually maintained mapping workbooks before regenerating them.

The `Makefile` includes Shopee shortcuts, but some recipes use Unix shell utilities. Prefer the direct `uv run python -m ...` commands on Windows.

## Data Safety

- Treat order exports, admin finance workbooks, mapping workbooks, `stock_items.csv`, and marketplace catalog exports as local/business data. Do not commit them, include their contents in documentation, or inspect unrelated customer rows. The repository ignores or excludes these data files from package distributions.
- Processing an input whose name ends in `_output.xlsx` may write back to that same path. Use a copy or an explicit output path before processing an existing output workbook.
- Finance reconciliation updates report/admin workbooks unless run with `--dry-run`. Use dry-run first and work on copies when validating changes. Use `--allow-replace` only when intentionally replacing existing reconciliation records.
- Do not run order, mapping, or finance commands against real user workbooks as part of routine code validation.

## Python Compatibility and Tests

- The project owner confirmed Python 3.10+ as the actual minimum. `pyproject.toml` currently says `requires-python = ">=3.8"`; this metadata is inconsistent with the intended minimum and should be corrected in a dedicated change. Do not claim or test Python 3.8/3.9 compatibility without resolving that mismatch.
- The repository currently has fixtures but no automated Python test suite. Do not report tests as passing when none were run. For behavior changes, add focused tests with synthetic workbooks that do not contain real business data.
- Keep generated files, caches, virtual environments, and local workbook data out of source changes unless the task specifically requires otherwise.