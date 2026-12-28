"""コマンドラインからの実行入口。"""

from __future__ import annotations

import argparse
import json
import sys
import time
from datetime import datetime
from pathlib import Path

from .aggregate import summarize
from .excel import write_report
from .io import read_csv
from .validate import ORDER_COLUMNS, validate_orders

DEFAULT_CONFIG = {
    "price_tolerance_rate": 0.2,
    "high_amount_threshold": 500000,
    "date_formats": ["%Y-%m-%d", "%Y/%m/%d"],
    "period_start": None,
    "period_end": None,
}


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="受注CSVを読み込み、Excelの集計表と要確認リストを作ります。")
    p.add_argument("--orders", required=True, help="受注データCSV")
    p.add_argument("--products", required=True, help="商品マスタCSV（商品コード,商品名,カテゴリ,標準単価）")
    p.add_argument("--customers", required=True, help="顧客マスタCSV（顧客コード,顧客名,地域）")
    p.add_argument("--out", default="output/report.xlsx", help="出力するExcelファイル")
    p.add_argument("--config", help="しきい値などの設定JSON（省略時は既定値）")
    return p


def load_config(path: str | None) -> dict:
    config = dict(DEFAULT_CONFIG)
    if path:
        config.update(json.loads(Path(path).read_text(encoding="utf-8")))
    return config


def run(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    started = time.perf_counter()
    try:
        config = load_config(args.config)
        orders = read_csv(args.orders, ORDER_COLUMNS)
        products_t = read_csv(args.products, ["商品コード", "商品名", "カテゴリ", "標準単価"])
        customers_t = read_csv(args.customers, ["顧客コード", "顧客名", "地域"])
    except (OSError, ValueError) as exc:
        print(f"エラー: {exc}", file=sys.stderr)
        return 1

    products = {r["商品コード"].upper(): r for r in products_t.rows}
    customers = {r["顧客コード"].upper(): r for r in customers_t.rows}

    records, issues = validate_orders(orders.rows, products, customers, config)
    summary = summarize(len(orders.rows), records, issues)
    elapsed = time.perf_counter() - started

    log = [
        ("実行日時", f"{datetime.now():%Y-%m-%d %H:%M:%S}"),
        ("受注データ", f"{orders.path.name}（{orders.encoding}、{len(orders.rows):,} 行）"),
        ("商品マスタ", f"{products_t.path.name}（{products_t.encoding}、{len(products_t.rows):,} 件）"),
        ("顧客マスタ", f"{customers_t.path.name}（{customers_t.encoding}、{len(customers_t.rows):,} 件）"),
        ("集計対象", f"{summary.valid_rows:,} 行"),
        ("要修正（集計外）", f"{summary.fix_rows:,} 行"),
        ("要確認（集計に含む）", f"{summary.check_rows:,} 行"),
        ("指摘の総数", f"{len(issues):,} 件"),
        ("単価のずれ許容", f"±{float(config['price_tolerance_rate']):.0%}"),
        ("高額受注のしきい値", f"{int(config['high_amount_threshold']):,} 円"),
        ("処理時間", f"{elapsed:.2f} 秒"),
    ]
    out = write_report(args.out, summary, records, issues, log, orders.path.name)

    print(f"出力しました: {out}")
    print(f"  読み込み {len(orders.rows):,} 行 → 集計 {summary.valid_rows:,} 行 / 売上合計 ¥{summary.total_amount:,}")
    print(f"  要修正 {summary.fix_rows} 行・要確認 {summary.check_rows} 行"
          f"（指摘 {len(issues)} 件は「要確認リスト」シート）")
    return 0


if __name__ == "__main__":
    raise SystemExit(run())
