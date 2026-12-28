"""デモ用の架空データを作る。実在の会社・人物とは関係ありません。

現場の CSV でよく起きる「汚れ」をわざと混ぜています:
日付の書式ゆれ、全角数字、桁区切りカンマ、空欄、重複行、マスタ未登録コード、単価の入力ミスなど。

使い方: python tools/generate_sample_data.py data/sample
"""

from __future__ import annotations

import csv
import random
import sys
from datetime import date, timedelta
from pathlib import Path

PRODUCTS = [
    ("P-1001", "コピー用紙 A4 5000枚", "用紙", 3200),
    ("P-1002", "コピー用紙 A3 1500枚", "用紙", 3800),
    ("P-2001", "ボールペン 黒 10本", "筆記具", 900),
    ("P-2002", "油性マーカー 8色", "筆記具", 1200),
    ("P-3001", "クリアファイル A4 100枚", "ファイル", 1500),
    ("P-3002", "フラットファイル 10冊", "ファイル", 1100),
    ("P-4001", "トナーカートリッジ 黒", "OA消耗品", 18000),
    ("P-4002", "トナーカートリッジ カラー", "OA消耗品", 26000),
    ("P-5001", "オフィスチェア", "什器", 42000),
    ("P-5002", "収納キャビネット", "什器", 68000),
    ("P-6001", "梱包テープ 50巻", "梱包材", 7500),
    ("P-6002", "段ボール 100枚", "梱包材", 9800),
]

CUSTOMERS = [
    ("C001", "サンプル物産株式会社", "東京"),
    ("C002", "株式会社テスト工業", "東京"),
    ("C003", "デモ商会合同会社", "神奈川"),
    ("C004", "架空建設株式会社", "埼玉"),
    ("C005", "株式会社みほん製作所", "千葉"),
    ("C006", "例示ロジスティクス株式会社", "東京"),
    ("C007", "株式会社ダミー総研", "大阪"),
    ("C008", "試作電機株式会社", "愛知"),
    ("C009", "株式会社モック企画", "東京"),
    ("C010", "仮名フーズ株式会社", "福岡"),
]

STAFF = ["営業A", "営業B", "営業C", "営業D"]

FULLWIDTH = str.maketrans("0123456789", "０１２３４５６７８９")


def generate(out_dir: Path, seed: int = 42, n: int = 300) -> None:
    rng = random.Random(seed)
    out_dir.mkdir(parents=True, exist_ok=True)

    # マスタは UTF-8(BOM付き)、受注データは Excel で保存した想定の Shift_JIS(CP932)
    with open(out_dir / "products.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["商品コード", "商品名", "カテゴリ", "標準単価"])
        w.writerows(PRODUCTS)
    with open(out_dir / "customers.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["顧客コード", "顧客名", "地域"])
        w.writerows(CUSTOMERS)

    start = date(2026, 10, 1)
    rows = []
    for i in range(n):
        d = start + timedelta(days=rng.randrange(92))
        code, _, cat, price = rng.choices(PRODUCTS, weights=[9, 4, 8, 5, 7, 5, 6, 4, 2, 1, 4, 4])[0]
        qty = rng.randint(1, 3) if cat in ("什器", "OA消耗品") else rng.randint(1, 30)
        unit = price if rng.random() < 0.85 else int(price * rng.choice([0.9, 0.95, 1.05]))
        rows.append([f"OD{26000 + i + 1}", d.isoformat(), rng.choice(CUSTOMERS)[0],
                     rng.choice(STAFF), code, str(qty), str(unit)])
    rows.sort(key=lambda r: r[1])

    # --- 現場によくある汚れを混ぜる（行の位置はランダム） ---
    picks = rng.sample(range(len(rows)), 24)
    def r(k): return rows[picks[k]]
    r(0)[1] = r(0)[1].replace("-", "/")                 # 日付の書式ゆれ（読める）
    r(1)[1] = r(1)[1].replace("-", "/")
    r(2)[5] = r(2)[5].translate(FULLWIDTH)              # 全角数字（読める）
    r(3)[6] = f"{int(r(3)[6]):,}"                      # 桁区切りカンマ（読める）
    r(4)[1] = "2026/11/31"                              # 存在しない日付 → 要修正
    r(5)[1] = "11月5日"                                 # 日付として読めない → 要修正
    r(6)[5] = ""                                        # 数量空欄 → 要修正
    r(7)[5] = "-2"                                      # マイナス数量 → 要修正
    r(8)[5] = "3個"                                     # 数量に文字 → 要修正
    r(9)[4] = "P-9999"                                  # 商品マスタ未登録 → 要修正
    r(10)[4] = "P-10O1"                                 # 打ち間違い（0とO） → 要修正
    r(11)[2] = "C099"                                   # 顧客マスタ未登録 → 要確認
    r(12)[3] = ""                                       # 担当者空欄 → 要確認
    r(13)[3] = ""
    r(14)[6] = ""                                       # 単価空欄 → 標準単価で補完・要確認
    r(15)[6] = str(int(r(15)[6]) * 10)                 # 単価の桁間違い → 要確認
    r(16)[6] = str(int(r(16)[6]) // 10)
    r(17)[4], r(17)[5], r(17)[6] = "P-5002", "9", "68000"   # 高額受注 → 要確認
    r(18)[0] = ""                                       # 受注ID空欄 → 要修正
    r(19)[4] = r(19)[4].lower()                         # 小文字コード（読める）
    rows.insert(picks[20] + 1, list(rows[picks[20]]))  # 二重登録 → 2件目が要修正
    rows.insert(picks[21] + 1, list(rows[picks[21]]))

    with open(out_dir / "orders.csv", "w", encoding="cp932", newline="") as f:
        w = csv.writer(f)
        w.writerow(["受注ID", "受注日", "顧客コード", "担当者", "商品コード", "数量", "単価"])
        w.writerows(rows)
    print(f"作成しました: {out_dir} （受注 {len(rows)} 行）")


if __name__ == "__main__":
    generate(Path(sys.argv[1] if len(sys.argv) > 1 else "data/sample"))
