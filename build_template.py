"""维护工具：从原始「钢筋.xlsx」重建干净模板。

用法：
    python build_template.py --source "C:/Users/Administrator/Desktop/钢筋.xlsx"

仅保留「重要信息」与「原始记录模板 (2)」，清空「重要信息」B2:B26 业务数据，
保留 A 列标签、B30/B33 日期公式、模板主表结构与 R3:T18 直径对照表。
"""

from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import load_workbook

from src.constants import COMMISSION_ROWS, TEMPLATE_SHEET

ROOT = Path(__file__).resolve().parent
DEFAULT_OUTPUT = ROOT / "template" / "钢筋原始记录模板.xlsx"
SOURCE_TEMPLATE_NAME = "原始记录模板 (2)"


def build(source: Path, output: Path) -> None:
    wb = load_workbook(source)
    if "重要信息" not in wb.sheetnames or SOURCE_TEMPLATE_NAME not in wb.sheetnames:
        raise ValueError(f"源表缺少「重要信息」或「{SOURCE_TEMPLATE_NAME}」工作表")

    for ws in list(wb.worksheets):
        if ws.title not in ("重要信息", SOURCE_TEMPLATE_NAME):
            del wb[ws.title]

    wb[SOURCE_TEMPLATE_NAME].title = TEMPLATE_SHEET
    info = wb["重要信息"]
    for row in COMMISSION_ROWS.values():
        if row not in (30, 33):  # 保留 B30/B33 日期公式
            info.cell(row=row, column=2).value = None

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    print(f"已重建干净模板：{output}")


def main() -> None:
    parser = argparse.ArgumentParser(description="从原始钢筋.xlsx 重建干净模板")
    parser.add_argument("--source", "-s", type=Path, required=True, help="原始 钢筋.xlsx 路径")
    parser.add_argument("--output", "-o", type=Path, default=DEFAULT_OUTPUT, help="输出模板路径")
    args = parser.parse_args()
    build(args.source, args.output)


if __name__ == "__main__":
    main()
