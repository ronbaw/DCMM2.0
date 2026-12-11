#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""DCMM2.0 收资表 Excel 生成器。

用法：
  python build_assessment_workbook.py --input 评分表.csv --domain 数据生存周期 --output 输出.xlsx

基于技能内置固定模板（assets/templates/DCMM2.0收资表/）生成指定能力域的收资表：
  - 在模板「必答条款」列后插入「符合度」列，写入四个等级词（完全满足/大部分满足/一般满足/不满足）；
  - 主行「备注」写入判定依据（整段，不拆分）；
  - 每个证据文件生成一行证据行（C 列 = [证据] 条款编号，I 列 = 证据文件名称，J 列 = 文件内容解读）；
  - 输出始终是新文件，不修改模板。

评分表 CSV 列：能力域, 能力项, 条款编号, 条款名称, 适用等级, 得分, 得分出处,
判定依据, 主证据, 辅证据, 条款权重, 证据文件的内容解读, 差距分析, 改进建议, 优先级, 必答条款
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from copy import copy
from pathlib import Path

from assessment_validation import (
    check_clause_level, integer_choice, normalize_clause_id, text, validate_unique_ids,
)

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError:
    print("[ERROR] 需要 openpyxl（bundled Python 已内置）", file=sys.stderr)
    sys.exit(2)


DOMAIN_TEMPLATES = {
    "数据战略": "DCMM收资表_数据战略.xlsx",
    "数据治理": "DCMM收资表_数据治理.xlsx",
    "数据架构": "DCMM收资表_数据架构.xlsx",
    "数据资产": "DCMM收资表_数据资产.xlsx",
    "数据标准": "DCMM收资表_数据标准.xlsx",
    "数据质量": "DCMM收资表_数据质量.xlsx",
    "数据安全": "DCMM收资表_数据安全.xlsx",
    "数据生存周期": "DCMM收资表_数据生存周期.xlsx",
    "数据应用流通": "DCMM收资表_数据应用流通.xlsx",
}

LEVEL_NAMES = {
    1: "初始级",
    2: "受管理级",
    3: "稳健级",
    4: "量化管理级",
    5: "优化级",
}
SCORE_LABELS = {
    100: "完全满足",
    70: "改进项",
    50: "一般满足",
    0: "不满足",
}
ALLOWED_SCORES = {0, 50, 70, 100}
REQUIRED_FIELDS = ["能力域", "能力项", "条款编号", "条款名称", "适用等级", "得分", "得分出处", "判定依据"]
PLACEHOLDERS = {"", "无", "-", "/", "—", "N/A", "n/a", "NA", "na", "暂无", "待填写"}

def split_evidence(text: str) -> list[str]:
    return [p.strip() for p in re.split(r"[;；\n]", str(text)) if p.strip() and p.strip() not in PLACEHOLDERS]


def split_interpretation(text: str) -> list[str]:
    return [p.strip() for p in re.split(r"[;；]", str(text)) if p.strip()]


def load_rows(path: Path) -> list[dict]:
    rows = []
    with path.open("r", encoding="utf-8-sig", newline="") as fh:
        for idx, row in enumerate(csv.DictReader(fh), 2):
            missing = [f for f in REQUIRED_FIELDS if not text(row.get(f))]
            if missing:
                raise ValueError(f"第 {idx} 行缺少必填列：{'、'.join(missing)}")
            score = integer_choice(row['得分'], ALLOWED_SCORES, f'第{idx}行得分')
            level = integer_choice(row['适用等级'], range(1, 6), f'第{idx}行适用等级')
            check_clause_level(normalize_clause_id(row['条款编号']), level, f'第{idx}行')
            rows.append(
                {
                    "_row_number": idx,
                    "能力域": str(row.get("能力域", "")).strip(),
                    "能力项": str(row.get("能力项", "")).strip(),
                    "条款编号": str(row.get("条款编号", "")).strip(),
                    "条款名称": str(row.get("条款名称", "")).strip(),
                    "适用等级": level,
                    "得分": score,
                    "得分出处": str(row.get("得分出处", "")).strip(),
                    "判定依据": str(row.get("判定依据", "")).strip(),
                    "主证据": str(row.get("主证据", "")).strip(),
                    "辅证据": str(row.get("辅证据", "")).strip(),
                    "证据文件的内容解读": str(row.get("证据文件的内容解读", "")).strip(),
                    "必答条款": str(row.get("必答条款", "")).strip(),
                }
            )
    validate_unique_ids(rows)
    return rows


def copy_row_style(ws, src_row: int, dst_row: int, max_col: int) -> None:
    for col in range(1, max_col + 1):
        src = ws.cell(row=src_row, column=col)
        dst = ws.cell(row=dst_row, column=col)
        dst._style = copy(src._style)
    if src_row in ws.row_dimensions and ws.row_dimensions[src_row].height:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height


def fill_workbook(wb, rows: list[dict], domain: str) -> dict:
    # 先完整核对，任何未知、重复、错归工作表或等级不符均在修改工作簿前报错。
    validate_unique_ids(rows)
    if domain not in DOMAIN_TEMPLATES:
        raise ValueError(f'未知能力域：{domain}')
    domain_rows = [r for r in rows if r["能力域"] == domain]
    if not domain_rows:
        raise ValueError(f'输入中没有能力域「{domain}」的评分记录')
    summary = {"sheets": 0, "filled_clauses": 0, "evidence_rows": 0,
               "input_rows": len(rows), "selected_rows": len(domain_rows),
               "ignored_other_domains": len(rows) - len(domain_rows),
               "unprocessed": [], "mappings": []}
    indexes = {}
    for ws in wb.worksheets:
        index = {}
        for row_number in range(3, ws.max_row + 1):
            value = ws.cell(row_number, 3).value
            if not text(value) or text(value).startswith('[证据]'):
                continue
            key = normalize_clause_id(value)
            if key in index:
                raise ValueError(f'模板工作表「{ws.title}」条款编号重复：{key}')
            index[key] = row_number
        indexes[ws.title] = index
    by_item: dict[str, list[dict]] = {}
    for r in domain_rows:
        label = f"第{r.get('_row_number', '?')}行 {r['条款编号']}"
        key = normalize_clause_id(r['条款编号'])
        level = integer_choice(r['适用等级'], range(1, 6), label + '适用等级')
        score = integer_choice(r['得分'], ALLOWED_SCORES, label + '得分')
        check_clause_level(key, level, label)
        item = r['能力项']
        reason = None
        if item not in indexes:
            reason = f'模板缺少对应工作表「{item}」'
        elif key not in indexes[item]:
            locations = [name for name, ids in indexes.items() if key in ids]
            reason = f'编号对应工作表为「{locations[0]}」，输入能力项为「{item}」' if locations else '模板没有该完整条款编号'
        if reason:
            summary['unprocessed'].append(f'{label}：{reason}')
            continue
        planned = dict(r, 得分=score, 适用等级=level, _clause_key=key)
        by_item.setdefault(item, []).append(planned)
        summary['mappings'].append({'input_id': r['条款编号'], 'template_id': key,
                                    'sheet': item, 'source_row': indexes[item][key]})
    if summary['unprocessed']:
        raise ValueError('收资表未写入，以下记录无法精确匹配：\n' + '\n'.join(summary['unprocessed']))

    # 所有 sheet 统一插入「符合度」列（F），保持整本工作簿版式一致
    for ws in wb.worksheets:
        for rng in list(ws.merged_cells.ranges):
            if rng.min_row == 1:
                ws.unmerge_cells(str(rng))
        ws.insert_cols(6)
        ws.cell(row=2, column=6, value="符合度")
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
        ws.merge_cells(start_row=1, start_column=7, end_row=1, end_column=11)
        ws.cell(row=1, column=1, value="标准和审核要点要求")
        ws.cell(row=1, column=7, value="证据资料")
        # 修复插入后列宽（与已梳理版附件一致）
        for col, width in {
            "A": 16, "B": 14, "C": 13, "D": 58, "E": 18,
            "F": 14, "G": 42, "H": 60, "I": 35, "J": 48, "K": 30,
        }.items():
            ws.column_dimensions[col].width = width
        # 新 F 列继承相邻列的边框样式
        for r in range(1, ws.max_row + 1):
            src = ws.cell(row=r, column=5)
            dst = ws.cell(row=r, column=6)
            dst._style = copy(src._style)

    for ws in wb.worksheets:
        item_name = ws.title
        item_rows = by_item.get(item_name, [])
        sheet_evidence = 0
        if item_rows:
            summary["sheets"] += 1

            # 2) 建立模板主行索引（C 列条款编号）
            main_rows = dict(indexes[item_name])

            def bump_index(gt_row: int, n: int) -> None:
                for k in list(main_rows):
                    if main_rows[k] > gt_row:
                        main_rows[k] += n

            # 3) 逐条填充
            for r in item_rows:
                key = r['_clause_key']
                target = main_rows[key]

                ws.cell(row=target, column=6, value=SCORE_LABELS.get(r["得分"], ""))
                ws.cell(row=target, column=11, value=r["判定依据"])
                summary["filled_clauses"] += 1

                # 4) 证据行
                files = split_evidence(r["得分出处"])
                if not files:
                    continue
                interps = split_interpretation(r["证据文件的内容解读"])
                if len(interps) == len(files):
                    per_file = interps
                else:
                    per_file = [r["证据文件的内容解读"]] + [""] * (len(files) - 1)
                ws.insert_rows(target + 1, amount=len(files))
                bump_index(target, len(files))
                main_c = str(ws.cell(row=target, column=3).value)
                for k, (fname, interp) in enumerate(zip(files, per_file)):
                    row = target + 1 + k
                    copy_row_style(ws, target, row, 11)
                    ws.cell(row=row, column=1, value=ws.cell(row=target, column=1).value)
                    ws.cell(row=row, column=2, value=ws.cell(row=target, column=2).value)
                    ws.cell(row=row, column=3, value=f"[证据] {main_c}")
                    ws.cell(row=row, column=9, value=fname)
                    ws.cell(row=row, column=10, value=interp)
                    summary["evidence_rows"] += 1
                    sheet_evidence += 1

        # 末尾补一行空行（与已梳理附件一致）；无证据行的 sheet 合并 A:K
        prev_last = ws.max_row
        last = prev_last + 1
        copy_row_style(ws, prev_last, last, 11)
        if sheet_evidence == 0:
            ws.merge_cells(start_row=last, start_column=1, end_row=last, end_column=11)
    if summary['filled_clauses'] != summary['selected_rows']:
        raise ValueError(f"填写数量不一致：应写{summary['selected_rows']}条，实际{summary['filled_clauses']}条")
    return summary


def main() -> int:
    parser = argparse.ArgumentParser(description="DCMM2.0 收资表 Excel 生成器")
    parser.add_argument("--input", type=Path, required=True, help="评分表 CSV 路径")
    parser.add_argument("--domain", required=True, choices=sorted(DOMAIN_TEMPLATES), help="能力域")
    parser.add_argument("--output", type=Path, required=True, help="输出 xlsx 路径（新文件，不覆盖模板）")
    parser.add_argument(
        "--template-dir",
        type=Path,
        default=Path(__file__).resolve().parent.parent / "assets" / "templates" / "DCMM2.0收资表",
        help="模板目录（默认技能内置模板）",
    )
    args = parser.parse_args()

    template = args.template_dir / DOMAIN_TEMPLATES[args.domain]
    if not template.exists():
        print(f"[ERROR] 找不到模板：{template}", file=sys.stderr)
        return 2
    if args.output.exists():
        print(f"[ERROR] 输出文件已存在，请换一个文件名：{args.output}", file=sys.stderr)
        return 2

    try:
        rows = load_rows(args.input)
    except (OSError, ValueError) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    wb = openpyxl.load_workbook(template)
    try:
        summary = fill_workbook(wb, rows, args.domain)
    except ValueError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
    wb.save(args.output)
    print(f"[OK] 已生成：{args.output}")
    print(f"      能力域：{args.domain}，填写条款 {summary['filled_clauses']} 条，证据行 {summary['evidence_rows']} 行")
    print(f"      输入 {summary['input_rows']} 条，本域 {summary['selected_rows']} 条，其他域未导出 {summary['ignored_other_domains']} 条，未处理 {len(summary['unprocessed'])} 条")
    return 0


if __name__ == "__main__":
    sys.exit(main())
