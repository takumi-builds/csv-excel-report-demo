"""集計処理。チェックを通った行だけを集計する。"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass

from .validate import LEVEL_CHECK, LEVEL_FIX, Issue, OrderRecord


@dataclass
class GroupRow:
    key: str
    count: int
    quantity: int
    amount: int
    share: float  # 売上構成比（0〜1）


@dataclass
class Summary:
    total_rows: int
    valid_rows: int
    fix_rows: int
    check_rows: int
    total_amount: int
    average_amount: int
    period_from: str
    period_to: str
    monthly: list[GroupRow]
    by_category: list[GroupRow]
    by_staff: list[GroupRow]
    by_customer: list[GroupRow]
    by_product: list[GroupRow]


def _group(records: list[OrderRecord], keyfunc, total: int, sort_by_key: bool = False) -> list[GroupRow]:
    acc: dict[str, list[int]] = defaultdict(lambda: [0, 0, 0])
    for r in records:
        a = acc[keyfunc(r)]
        a[0] += 1
        a[1] += r.quantity
        a[2] += r.amount
    rows = [GroupRow(k, c, q, amt, (amt / total) if total else 0.0) for k, (c, q, amt) in acc.items()]
    if sort_by_key:
        rows.sort(key=lambda g: g.key)
    else:
        rows.sort(key=lambda g: (-g.amount, g.key))
    return rows


def summarize(total_rows: int, records: list[OrderRecord], issues: list[Issue]) -> Summary:
    total = sum(r.amount for r in records)
    fix_rows = len({i.row_no for i in issues if i.level == LEVEL_FIX})
    check_rows = len({i.row_no for i in issues if i.level == LEVEL_CHECK} - {i.row_no for i in issues if i.level == LEVEL_FIX})
    dates = sorted(r.order_date for r in records)
    return Summary(
        total_rows=total_rows,
        valid_rows=len(records),
        fix_rows=fix_rows,
        check_rows=check_rows,
        total_amount=total,
        average_amount=int(round(total / len(records))) if records else 0,
        period_from=dates[0].isoformat() if dates else "-",
        period_to=dates[-1].isoformat() if dates else "-",
        monthly=_group(records, lambda r: r.order_date.strftime("%Y-%m"), total, sort_by_key=True),
        by_category=_group(records, lambda r: r.category, total),
        by_staff=_group(records, lambda r: r.staff, total),
        by_customer=_group(records, lambda r: f"{r.customer_code} {r.customer_name}", total),
        by_product=_group(records, lambda r: f"{r.product_code} {r.product_name}", total),
    )
