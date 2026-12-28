"""CSV の読み込み。現場の CSV によくある文字コードの違いを吸収する。"""

from __future__ import annotations

import csv
from dataclasses import dataclass
from pathlib import Path

# Excel で保存した CSV は Shift_JIS(CP932)、システム出力は UTF-8(BOM 付き含む) が多い
ENCODING_CANDIDATES = ("utf-8-sig", "cp932")


@dataclass
class CsvTable:
    path: Path
    encoding: str
    header: list[str]
    rows: list[dict[str, str]]  # 各行に "_row_no"(CSV 上の行番号) を付ける


def read_csv(path: str | Path, required_columns: list[str] | None = None) -> CsvTable:
    path = Path(path)
    raw = path.read_bytes()
    last_error: Exception | None = None
    for enc in ENCODING_CANDIDATES:
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError as exc:
            last_error = exc
    else:
        raise ValueError(f"{path.name}: 文字コードを判定できませんでした ({last_error})")

    reader = csv.DictReader(text.splitlines())
    header = [h.strip() for h in (reader.fieldnames or [])]
    reader.fieldnames = header

    if required_columns:
        missing = [c for c in required_columns if c not in header]
        if missing:
            raise ValueError(f"{path.name}: 必要な列がありません: {', '.join(missing)}")

    rows: list[dict[str, str]] = []
    for i, row in enumerate(reader, start=2):  # 1 行目は見出し
        if not any((v or "").strip() for k, v in row.items() if k is not None):
            continue  # 空行は読み飛ばす
        clean = {k: (v or "").strip() for k, v in row.items() if k is not None}
        clean["_row_no"] = str(i)
        rows.append(clean)
    return CsvTable(path=path, encoding=enc, header=header, rows=rows)
