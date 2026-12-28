"""使い方:
    python make_report.py --orders data/sample/orders.csv \
        --products data/sample/products.csv --customers data/sample/customers.csv \
        --config config.json --out output/sample_report.xlsx
"""

from csv_report.cli import run

if __name__ == "__main__":
    raise SystemExit(run())
