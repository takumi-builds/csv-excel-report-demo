from pathlib import Path

from openpyxl import load_workbook

from csv_report.aggregate import summarize
from csv_report.cli import DEFAULT_CONFIG, run
from csv_report.io import read_csv
from csv_report.validate import LEVEL_CHECK, LEVEL_FIX, validate_orders

PRODUCTS = {"P-1": {"商品コード": "P-1", "商品名": "用紙", "カテゴリ": "用紙", "標準単価": "1000"}}
CUSTOMERS = {"C1": {"顧客コード": "C1", "顧客名": "テスト社", "地域": "東京"}}


def row(n, **kw):
    base = {"受注ID": f"OD{n}", "受注日": "2026-10-01", "顧客コード": "C1", "担当者": "営業A",
            "商品コード": "P-1", "数量": "2", "単価": "1000", "_row_no": str(n)}
    base.update(kw)
    return base


def check(rows):
    return validate_orders(rows, PRODUCTS, CUSTOMERS, DEFAULT_CONFIG)


def test_clean_row_is_aggregated():
    records, issues = check([row(2)])
    assert issues == []
    assert records[0].amount == 2000


def test_messy_but_readable_values_are_normalized():
    records, issues = check([row(2, 受注日="2026/10/01", 数量="１２", 単価="1,000", 商品コード="p-1")])
    assert issues == []
    assert records[0].quantity == 12 and records[0].product_code == "P-1"


def test_fix_level_rows_are_excluded():
    rows = [row(2, 数量=""), row(3, 数量="-1"), row(4, 受注日="2026/11/31"),
            row(5, 商品コード="P-9"), row(6, 単価="abc")]
    records, issues = check(rows)
    assert records == []
    assert {i.row_no for i in issues if i.level == LEVEL_FIX} == {2, 3, 4, 5, 6}


def test_duplicate_order_id_flags_second_row_only():
    records, issues = check([row(2), row(3, 受注ID="OD2")])
    assert [r.row_no for r in records] == [2]
    assert issues[0].row_no == 3 and issues[0].level == LEVEL_FIX


def test_check_level_rows_stay_in_totals():
    rows = [row(2, 単価="1500"), row(3, 顧客コード="C9"), row(4, 担当者=""), row(5, 単価="")]
    records, issues = check(rows)
    assert len(records) == 4
    assert all(i.level == LEVEL_CHECK for i in issues)
    assert records[3].unit_price == 1000  # 空欄は標準単価で補完


def test_summary_counts_rows_not_issues():
    rows = [row(2, 単価="", 数量="600"), row(3)]  # 1 行に要確認が 2 つ（単価補完・高額）
    records, issues = check(rows)
    s = summarize(len(rows), records, issues)
    assert len(issues) == 2 and s.check_rows == 1 and s.total_amount == 602000


def test_cp932_csv_and_full_run(tmp_path: Path):
    header = "受注ID,受注日,顧客コード,担当者,商品コード,数量,単価\n"
    (tmp_path / "o.csv").write_bytes((header + "OD1,2026-10-01,C1,営業A,P-1,3,1000\n"
                                      "OD2,2026-10-02,C1,営業A,P-1,=1+1,1000\n").encode("cp932"))
    (tmp_path / "p.csv").write_text("商品コード,商品名,カテゴリ,標準単価\nP-1,用紙,用紙,1000\n", encoding="utf-8-sig")
    (tmp_path / "c.csv").write_text("顧客コード,顧客名,地域\nC1,テスト社,東京\n", encoding="utf-8-sig")
    assert read_csv(tmp_path / "o.csv").encoding == "cp932"
    out = tmp_path / "r.xlsx"
    assert run(["--orders", str(tmp_path / "o.csv"), "--products", str(tmp_path / "p.csv"),
                "--customers", str(tmp_path / "c.csv"), "--out", str(out)]) == 0
    wb = load_workbook(out)
    assert wb.sheetnames == ["サマリー", "内訳", "明細", "要確認リスト", "処理ログ"]
    assert wb["サマリー"]["B6"].value == 3000
    cell = wb["要確認リスト"]["E2"]
    assert cell.value == "=1+1" and cell.data_type == "s"  # 数式として埋め込まない
