"""钢筋（材）物理性能检验原始记录批量生成器。

用法：
    python src/generator.py --input examples/input_sample.json --output output/钢筋原始记录.xlsx

只写入原始实测值与必要表头信息，所有派生量（下屈服强度、抗拉强度、最大力总延伸率、
强屈比、超屈比、试样总长度、重量偏差、日期等）一律保留 Excel 公式联动，
与「钢筋.xlsx」的公式体系保持一致。
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

from constants import (
    COMMISSION_ROWS,
    COMMISSION_SHEET,
    DIAMETER_TABLE,
    EQUIPMENT_ITEMS,
    TEMPLATE_SHEET,
)

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_TEMPLATE = ROOT / "template" / "钢筋原始记录模板.xlsx"

FONT_CHECKED = InlineFont(rFont="Wingdings", sz=10)
FONT_UNCHECKED_BOX = InlineFont(rFont="仿宋", sz=10)
FONT_BODY = InlineFont(rFont="宋体", sz=10)
FONT_CODE = InlineFont(rFont="Times New Roman", sz=10)


def parse_date(value: str | dt.date | dt.datetime) -> dt.date:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日"):
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"无法识别日期格式：{value!r}（支持 YYYY-MM-DD）")


def safe_sheet_name(name: str, used: set[str]) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", "_", str(name)).strip()[:31]
    candidate = cleaned or "原始记录"
    i = 2
    while candidate in used:
        suffix = f"_{i}"
        candidate = cleaned[: 31 - len(suffix)] + suffix
        i += 1
    used.add(candidate)
    return candidate


def fill_commission(ws, commission: dict) -> None:
    """将委托信息写入「重要信息」B 列；B30 / B33 保持公式不动。"""
    for key, row in COMMISSION_ROWS.items():
        if key not in commission or commission[key] in (None, ""):
            continue
        value = commission[key]
        if key == "commission_date":
            value = parse_date(value)
        ws.cell(row=row, column=2, value=value)


def build_equipment_cell(selected: list[str], note: str = "") -> CellRichText:
    """生成保留原字体（Wingdings 勾选框 / 宋体 / Times New Roman）的富文本。"""
    selected = set(selected or [])
    blocks: list[TextBlock | str] = []
    for idx, (code, label, suffix) in enumerate(EQUIPMENT_ITEMS):
        if idx:
            blocks.append(TextBlock(FONT_BODY, "\n"))
        checked = code in selected
        blocks.append(
            TextBlock(FONT_CHECKED if checked else FONT_UNCHECKED_BOX, "þ" if checked else "□")
        )
        # 还原「编号SJ-106 WEW-600B」/「万能试验机」的分段字体
        body = label[len("编号"):]
        parts = body.split(" ", 1)
        blocks.append(TextBlock(FONT_BODY, "编号"))
        blocks.append(TextBlock(FONT_CODE, parts[0]))
        if len(parts) > 1:
            blocks.append(TextBlock(FONT_CODE, " " + parts[1]))
        blocks.append(TextBlock(FONT_BODY, suffix))
    if note:
        blocks.append(TextBlock(FONT_BODY, "\n" + note))
    return CellRichText(*blocks)


def yield_floor(grade: str | None, override: int | None = None) -> int:
    """超屈比公式 E10/400 中的 400 来自 HRB400E 牌号；按牌号自动匹配。"""
    if override:
        return int(override)
    match = re.search(r"(\d{3})", str(grade or ""))
    return int(match.group(1)) if match else 400


def validate_record(item: dict, index: int) -> tuple[int, float, float, float | None]:
    try:
        diameter = int(item["diameter"])
    except (KeyError, TypeError, ValueError) as exc:
        raise ValueError(f"第 {index} 条记录缺少有效的 diameter（公称直径）") from exc
    if diameter not in DIAMETER_TABLE:
        raise ValueError(f"第 {index} 条记录的直径 {diameter} 不在对照表中：{sorted(DIAMETER_TABLE)}")
    area, unit_weight, tolerance = DIAMETER_TABLE[diameter]
    specimens = item.get("specimens")
    if not isinstance(specimens, list) or len(specimens) != 2:
        raise ValueError(f"第 {index} 条记录（Ø{diameter}）需要恰好 2 根拉伸试样 specimens")
    for j, sp in enumerate(specimens, 1):
        for field in ("FeL", "Fm", "Ag0", "Ag1"):
            if sp.get(field) in (None, ""):
                raise ValueError(f"第 {index} 条记录（Ø{diameter}）第 {j} 根试样缺少 {field}")
    lengths = item.get("lengths")
    if not isinstance(lengths, list) or len(lengths) != 5:
        raise ValueError(f"第 {index} 条记录（Ø{diameter}）需要恰好 5 根单根长度 lengths")
    if item.get("total_weight") in (None, ""):
        raise ValueError(f"第 {index} 条记录（Ø{diameter}）缺少 total_weight（试样总重量）")
    return diameter, area, unit_weight, tolerance


def create_record_sheet(
    wb,
    template_ws,
    item: dict,
    index: int,
    total: int,
    commission: dict,
    used_names: set[str],
) -> tuple[str, float | None, float | None]:
    diameter, area, unit_weight, tolerance = validate_record(item, index)
    bend_factor = int(item.get("bend_factor", 6 if diameter >= 28 else 5))
    floor = yield_floor(commission.get("grade"), item.get("yield_floor"))
    seq = str(item.get("sample_seq") or f"{index:02d}")
    page_text = str(item.get("page") or f"共 {total} 页 第 {index} 页")

    sheet_name = safe_sheet_name(item.get("sheet_name") or f"原始记录{diameter}", used_names)
    ws = wb.copy_worksheet(template_ws)
    ws.title = sheet_name

    # 表头联动（与已填原始记录一致）
    ws["N2"] = page_text
    ws["D3"] = "=重要信息!B7"
    ws["K3"] = "=重要信息!B11"
    ws["O3"] = f'=重要信息!B6&"-{seq}"'
    ws["D4"] = "=重要信息!B9"
    ws["O4"] = "=重要信息!B5"
    ws["O5"] = "=重要信息!B26"
    # D5 (=重要信息!B16) 与 N20 (=重要信息!B25) 模板已内置

    # 两根拉伸试样：A10:A11 合并，B10/B11 面积，C10/C11 原始标距
    ws["A10"] = diameter
    ws["B10"] = area
    ws["B11"] = area
    for row, sp in zip((10, 11), item["specimens"]):
        ws[f"C{row}"] = "=A10*5"
        ws[f"D{row}"] = sp["FeL"]
        ws[f"E{row}"] = f"=MROUND(D{row}/B{row}*1000,5)"
        ws[f"F{row}"] = sp["Fm"]
        ws[f"G{row}"] = f"=MROUND(F{row}/B{row}*1000,5)"
        ws[f"H{row}"] = sp["Ag0"]
        ws[f"I{row}"] = sp["Ag1"]
        ws[f"J{row}"] = f"=I{row}-H{row}+G{row}/2000"
        ws[f"K{row}"] = f"=A10*{bend_factor}"
        ws[f"L{row}"] = f"=G{row}/E{row}"
        ws[f"M{row}"] = f"=E{row}/{floor}"
        ws[f"N{row}"] = sp.get("bend_result", "无裂纹")
        ws[f"O{row}"] = sp.get("conclusion", "合格")

    # 重量偏差区
    for row, length in zip(range(13, 18), item["lengths"]):
        ws[f"B{row}"] = length
    total_length = sum(item["lengths"])
    total_weight = float(item["total_weight"])
    ws["E13"] = "=SUM(B13:D17)"
    ws["G13"] = total_weight
    ws["K13"] = f"=ROUND((G13-E13*{unit_weight})/(E13*{unit_weight})*100,1)"
    ws["O13"] = item.get("weight_conclusion", "合格")

    # 主要仪器设备及使用情况（勾选框富文本）+ 备注
    ws["C18"] = build_equipment_cell(item.get("equipment"), item.get("equipment_note", ""))
    if item.get("remark"):
        ws["I18"] = item["remark"]

    # 检测日期与签字栏：默认仅公式联动日期，签名文字留空由人工签署
    ws["N21"] = "=重要信息!B30"
    if item.get("checker"):
        ws["B21"] = item["checker"]
    if item.get("tester"):
        ws["G21"] = item["tester"]

    deviation = round((total_weight - total_length * unit_weight) / (total_length * unit_weight) * 100, 1)
    return sheet_name, deviation, tolerance


def generate(config_path: Path, output_path: Path, template_path: Path, keep_template: bool = False) -> None:
    config = json.loads(config_path.read_text(encoding="utf-8-sig"))
    commission = config.get("commission", {})
    records = config.get("records", [])
    if not records:
        raise ValueError("输入文件的 records 为空，至少需要一条原始记录")

    if not template_path.is_file():
        raise FileNotFoundError(f"找不到模板文件：{template_path}")

    wb = load_workbook(template_path)
    if TEMPLATE_SHEET not in wb.sheetnames or COMMISSION_SHEET not in wb.sheetnames:
        raise ValueError(f"模板必须包含工作表「{COMMISSION_SHEET}」与「{TEMPLATE_SHEET}」")

    fill_commission(wb[COMMISSION_SHEET], commission)
    template_ws = wb[TEMPLATE_SHEET]
    used_names = {COMMISSION_SHEET, TEMPLATE_SHEET}
    warnings: list[str] = []

    for idx, item in enumerate(records, 1):
        name, deviation, tolerance = create_record_sheet(
            wb, template_ws, item, idx, len(records), commission, used_names
        )
        line = f"  [{idx:02d}] {name}: 重量偏差 {deviation:+.1f}%"
        if tolerance is not None:
            line += f"（允许 ±{tolerance:.1f}%）"
            if abs(deviation) > tolerance:
                warnings.append(f"{name} 重量偏差 {deviation:+.1f}% 超出 ±{tolerance:.1f}%")
                line += "  <-- 超限"
        print(line)

    if not keep_template:
        del wb[TEMPLATE_SHEET]

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"\n已生成 {len(records)} 张原始记录：{output_path}")
    if warnings:
        print("注意（需人工复核）：")
        for warning in warnings:
            print("  - " + warning)
    print("提示：强度、延伸率、重量偏差与日期均由 Excel 公式联动，正式出具前请与实测记录核对。")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="批量生成钢筋（材）物理性能检验原始记录")
    parser.add_argument("--input", "-i", type=Path, required=True, help="输入 JSON 路径")
    parser.add_argument("--output", "-o", type=Path, default=ROOT / "output" / "钢筋原始记录.xlsx",
                        help="输出 xlsx 路径")
    parser.add_argument("--template", "-t", type=Path, default=DEFAULT_TEMPLATE, help="模板 xlsx 路径")
    parser.add_argument("--keep-template", action="store_true", help="输出中保留空白「原始记录模板」表")
    args = parser.parse_args(argv)
    try:
        generate(args.input, args.output, args.template, args.keep_template)
    except (ValueError, KeyError, FileNotFoundError, json.JSONDecodeError) as exc:
        print(f"生成失败：{exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
