"""受注データのチェック。

- 要修正: そのままでは集計できない行。集計から外し、要確認リストに載せる。
- 要確認: 集計には含めるが、人の目で確かめてほしい行。
"""

from __future__ import annotations

import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime

LEVEL_FIX = "要修正"
LEVEL_CHECK = "要確認"

ORDER_COLUMNS = ["受注ID", "受注日", "顧客コード", "担当者", "商品コード", "数量", "単価"]
REQUIRED_FIELDS = ["受注ID", "受注日", "顧客コード", "商品コード", "数量"]


@dataclass
class Issue:
    level: str
    row_no: int
    order_id: str
    item: str
    value: str
    message: str
    action: str


@dataclass
class OrderRecord:
    row_no: int
    order_id: str
    order_date: date
    customer_code: str
    customer_name: str
    region: str
    staff: str
    product_code: str
    product_name: str
    category: str
    quantity: int
    unit_price: int
    amount: int
    flags: list[str] = field(default_factory=list)


def normalize(value: str) -> str:
    """全角数字・全角英字・余分な空白をそろえる。"""
    return unicodedata.normalize("NFKC", value or "").strip()


def parse_number(value: str) -> float | None:
    text = normalize(value).replace(",", "").replace("¥", "").replace("円", "")
    if text == "":
        return None
    try:
        return float(text)
    except ValueError:
        return None


def parse_date(value: str, formats: list[str]) -> date | None:
    text = normalize(value)
    for fmt in formats:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def validate_orders(
    rows: list[dict[str, str]],
    products: dict[str, dict[str, str]],
    customers: dict[str, dict[str, str]],
    config: dict,
) -> tuple[list[OrderRecord], list[Issue]]:
    tolerance = float(config.get("price_tolerance_rate", 0.2))
    high_amount = int(config.get("high_amount_threshold", 500000))
    formats = config.get("date_formats") or ["%Y-%m-%d", "%Y/%m/%d"]
    period_start = _optional_date(config.get("period_start"))
    period_end = _optional_date(config.get("period_end"))

    records: list[OrderRecord] = []
    issues: list[Issue] = []
    seen_ids: dict[str, int] = {}

    for row in rows:
        row_no = int(row["_row_no"])
        order_id = normalize(row.get("受注ID", ""))
        fix: list[Issue] = []
        check: list[Issue] = []

        def add(bucket, level, item, value, message, action):
            bucket.append(Issue(level, row_no, order_id, item, value, message, action))

        # 1. 必須項目
        for col in REQUIRED_FIELDS:
            if normalize(row.get(col, "")) == "":
                add(fix, LEVEL_FIX, col, "", f"{col}が空欄です", "元データに値を入力してください")

        # 2. 受注IDの重複
        if order_id:
            if order_id in seen_ids:
                add(fix, LEVEL_FIX, "受注ID", order_id,
                    f"受注IDが {seen_ids[order_id]} 行目と重複しています",
                    "二重登録でないか確認し、不要な行を削除してください")
            else:
                seen_ids[order_id] = row_no

        # 3. 受注日
        raw_date = row.get("受注日", "")
        order_date = parse_date(raw_date, formats) if normalize(raw_date) else None
        if normalize(raw_date) and order_date is None:
            add(fix, LEVEL_FIX, "受注日", raw_date, "日付として読めません（書式違い・存在しない日付）",
                "YYYY-MM-DD 形式の正しい日付で入力してください")
        if order_date and period_start and order_date < period_start:
            add(fix, LEVEL_FIX, "受注日", raw_date, "対象期間より前の日付です", "対象月が正しいか確認してください")
        if order_date and period_end and order_date > period_end:
            add(fix, LEVEL_FIX, "受注日", raw_date, "対象期間より後の日付です", "対象月が正しいか確認してください")

        # 4. 数量
        raw_qty = row.get("数量", "")
        qty = parse_number(raw_qty)
        if normalize(raw_qty) and qty is None:
            add(fix, LEVEL_FIX, "数量", raw_qty, "数量が数値ではありません", "数値で入力してください")
        elif qty is not None and (qty <= 0 or qty != int(qty)):
            add(fix, LEVEL_FIX, "数量", raw_qty, "数量が 1 以上の整数ではありません",
                "返品は別伝票で処理するなど、入力ルールを確認してください")

        # 5. 商品マスタ
        product_code = normalize(row.get("商品コード", "")).upper()
        product = products.get(product_code)
        if product_code and product is None:
            add(fix, LEVEL_FIX, "商品コード", product_code, "商品マスタに登録がありません",
                "商品コードの誤りか、マスタへの追加漏れか確認してください")

        # 6. 単価
        raw_price = row.get("単価", "")
        price = parse_number(raw_price)
        if normalize(raw_price) and price is None:
            add(fix, LEVEL_FIX, "単価", raw_price, "単価が数値ではありません", "数値で入力してください")
        elif price is not None and price < 0:
            add(fix, LEVEL_FIX, "単価", raw_price, "単価がマイナスです", "値引きは別行で処理しているか確認してください")
        elif price is None and product is not None:
            price = float(product["標準単価"])
            add(check, LEVEL_CHECK, "単価", "", "単価が空欄のため標準単価で計算しました",
                "標準単価で正しいか確認してください")
        elif price is not None and product is not None:
            std = float(product["標準単価"])
            if std > 0 and abs(price - std) / std > tolerance:
                add(check, LEVEL_CHECK, "単価", raw_price,
                    f"標準単価 {int(std):,} 円から {abs(price - std) / std:.0%} 離れています",
                    "特別価格・入力ミスのどちらか確認してください")

        # 7. 顧客マスタ・担当者
        customer_code = normalize(row.get("顧客コード", "")).upper()
        customer = customers.get(customer_code)
        if customer_code and customer is None:
            add(check, LEVEL_CHECK, "顧客コード", customer_code,
                "顧客マスタに登録がありません（「未登録顧客」として集計）",
                "新規顧客ならマスタに追加してください")
        staff = normalize(row.get("担当者", ""))
        if staff == "":
            add(check, LEVEL_CHECK, "担当者", "", "担当者が空欄です（「未設定」として集計）",
                "担当者を入力してください")

        if fix:
            issues.extend(fix + check)
            continue

        amount = int(round(qty * price))
        if amount >= high_amount:
            add(check, LEVEL_CHECK, "金額", f"{amount:,}",
                f"金額が {high_amount:,} 円以上の高額受注です", "受注内容に誤りがないか確認してください")

        issues.extend(check)
        records.append(OrderRecord(
            row_no=row_no,
            order_id=order_id,
            order_date=order_date,
            customer_code=customer_code,
            customer_name=customer["顧客名"] if customer else "未登録顧客",
            region=customer["地域"] if customer else "不明",
            staff=staff or "未設定",
            product_code=product_code,
            product_name=product["商品名"],
            category=product["カテゴリ"],
            quantity=int(qty),
            unit_price=int(round(price)),
            amount=amount,
            flags=[i.item for i in check],
        ))

    issues.sort(key=lambda i: (0 if i.level == LEVEL_FIX else 1, i.row_no))
    return records, issues


def _optional_date(value) -> date | None:
    if not value:
        return None
    return datetime.strptime(str(value), "%Y-%m-%d").date()
