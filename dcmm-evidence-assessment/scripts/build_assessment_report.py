#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""DCMM 评估报告生成器（GB/T 36073—2025）。

用法：
  python build_assessment_report.py --template [--output 评分表模板.csv]
  python build_assessment_report.py --input 评分表.csv [--output 评估报告.md]
      [--bonus 0.00] [--target-level 3] [--org 企业名称] [--date YYYY-MM-DD]
      [--junior-cert-count 经核验初级份数] [--intermediate-cert-count 经核验中级份数]

输入 CSV 列（UTF-8，可用 BOM）：
  能力域, 能力项, 条款编号, 条款名称, 适用等级, 得分, 得分出处, 判定依据,
  主证据, 辅证据, 条款权重, 证据文件的内容解读, 差距分析, 改进建议, 优先级, 必答条款

规则：
  - 条款得分仅允许 0 / 50 / 70 / 100；
  - 适用等级为条款所属能力等级（1~5）；
  - 每个能力项下第 1~5 级条款全部参与评分；
  - 等级得分 = 该等级条款得分加权平均（默认等权，可填「条款权重」，0~100）；
  - 能力项得分 = 五个等级得分之和 ÷ 100（0~5）；
  - 能力域得分 = 能力项得分均值；综合得分 = 能力域得分均值；
  - 最终评分 = 综合得分 + 加分，四舍五入保留两位小数。
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import statistics
import sys
from collections import OrderedDict, defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path

from assessment_validation import (
    bonus_value, check_clause_level, decimal_number, integer_choice,
    normalize_clause_id, round_score, text, validate_unique_ids,
)

from assessment_checks import (
    assessment_state, context_template, prepare_assessment_rows, read_json,
    requirements, validate_model_rows,
)
from assessment_levels import LEVEL_BANDS, compare_score, in_target_band, target_score_reached


REQUIRED_FIELDS = [
    "能力域",
    "能力项",
    "条款编号",
    "条款名称",
    "适用等级",
    "得分",
    "得分出处",
    "判定依据",
    "主证据",
    "辅证据",
]
OPTIONAL_FIELDS = ["条款权重", "证据文件的内容解读", "差距分析", "改进建议", "优先级", "必答条款"]
ALL_FIELDS = REQUIRED_FIELDS + OPTIONAL_FIELDS
ALLOWED_SCORES = {0, 50, 70, 100}
MAX_LEVEL = 5
LEVEL_NAMES = {
    1: "初始级",
    2: "受管理级",
    3: "稳健级",
    4: "量化管理级",
    5: "优化级",
}
MANDATORY_YES = {"是", "y", "Y", "yes", "Yes", "YES", "1", "true", "True", "TRUE"}


def certificate_bonus(junior_count: int = 0, intermediate_count: int = 0) -> tuple[Decimal, Decimal]:
    """0706版：经核验初级、中级证书各自封顶0.03，返回两个单项分。"""
    for count in (junior_count, intermediate_count):
        if isinstance(count, bool) or not isinstance(count, int) or count < 0:
            raise ValueError("证书份数应为非负整数")
    junior = min(Decimal(junior_count) * Decimal("0.005"), Decimal("0.03"))
    intermediate = min(Decimal(intermediate_count) * Decimal("0.01"), Decimal("0.03"))
    return junior, intermediate


def level_name(level: int) -> str:
    return LEVEL_NAMES.get(level, f"{level} 级")


def band_for(score) -> str:
    return compare_score(score, 1)['score_level_name']


def target_band_ok(score, target: int) -> bool:
    """兼容旧调用：仅表示进入目标区间，不能用此结果直接表示达标。"""
    return in_target_band(score, target)


def load_rows(path: Path) -> list[dict]:
    if path.suffix.lower() == ".json":
        data = json.loads(path.read_text(encoding="utf-8-sig"), parse_float=Decimal)
        if isinstance(data, dict) and isinstance(data.get("records"), list):
            data = data["records"]
        if not isinstance(data, list):
            raise ValueError("JSON 输入应为记录数组，或包含 records 数组的对象")
        return data
    with path.open("r", encoding="utf-8-sig", newline="") as fh:
        return list(csv.DictReader(fh))


def normalize_row(row: dict, idx: int) -> dict:
    if not isinstance(row, dict):
        raise ValueError(f"第{idx}行必须为记录对象")
    missing = [f for f in REQUIRED_FIELDS if not text(row.get(f))]
    if missing:
        raise ValueError(f"第 {idx} 行缺少必填列：{'、'.join(missing)}")
    out = {}
    for f in ALL_FIELDS:
        out[f] = text(row.get(f))
    # 差距和建议保留原文；仅在报告单元格中处理显示格式。
    for f in ("差距分析", "改进建议"):
        value = row.get(f)
        out[f] = "" if value is None else str(value)
    # CSV 内的 CRLF 是证据字段中的换行，避免残留回车拆坏报告表格。
    for f in ("得分出处", "主证据", "辅证据", "证据文件的内容解读"):
        out[f] = out[f].replace("\r\n", "\n")
    out["_row_number"] = idx
    out["_level"] = integer_choice(out["适用等级"], range(1, 6), f"第{idx}行适用等级")
    out["_score"] = integer_choice(out["得分"], ALLOWED_SCORES, f"第{idx}行得分")
    cid = normalize_clause_id(out["条款编号"])
    check_clause_level(cid, out["_level"], f"第{idx}行")
    w = out["条款权重"].strip()
    if w:
        out["_weight"] = decimal_number(w, f"第{idx}行条款权重", positive=True)
    else:
        out["_weight"] = None
    out["_mandatory"] = out["必答条款"] in MANDATORY_YES
    out["_priority"] = out["优先级"] or "P2"
    validate_model_rows([out])
    return out


def compute(rows: list[dict], target_level: int = 3) -> dict:
    validate_unique_ids(rows)
    rows = prepare_assessment_rows(rows, target_level)
    # 条款按 (能力域, 能力项, 等级) 分组
    by_item_level: dict[tuple[str, str, int], list[dict]] = defaultdict(list)
    for r in rows:
        by_item_level[(r["能力域"], r["能力项"], r["_level"])].append(r)

    # 等级得分：该等级条款得分加权平均（默认等权，0~100）
    level_scores: dict[tuple[str, str, int], Decimal] = {}
    weight_warnings: list[str] = []
    for key, rs in by_item_level.items():
        weights = [r["_weight"] for r in rs]
        if any(w is not None for w in weights) and not all(w is not None for w in weights):
            raise ValueError(f"{key[0]} / {key[1]} 第{key[2]}级条款权重填写不完整：同组需全部留空等权，或全部填写有限正数")
        if all(w is None for w in weights):
            weights = [Decimal(1)] * len(rs)
        else:
            weights = [decimal_number(w, '条款权重', positive=True) for w in weights]
        total_w = sum(weights, Decimal(0))
        level_scores[key] = sum((Decimal(r['_score']) * w for r, w in zip(rs, weights)), Decimal(0)) / total_w

    # 能力项得分：五个等级得分之和 ÷ 100（0~5）；缺失等级按 0 计
    item_keys = sorted({(d, i) for d, i, _ in by_item_level}, key=lambda x: (x[0], x[1]))
    item_scores: dict[tuple[str, str], Decimal] = {}
    item_level_detail: dict[tuple[str, str], dict[int, Decimal]] = {}
    missing_level_warnings: list[str] = []
    for key in item_keys:
        detail: dict[int, Decimal] = {}
        total = Decimal(0)
        for lv in range(1, MAX_LEVEL + 1):
            s = level_scores.get((key[0], key[1], lv), Decimal(0))
            detail[lv] = s
            total += s
            if (key[0], key[1], lv) not in level_scores and any(
                (key[0], key[1], l2) in level_scores for l2 in range(lv + 1, MAX_LEVEL + 1)
            ):
                missing_level_warnings.append(
                    f"{key[0]} / {key[1]}：缺少第 {lv} 级条款，该等级按 0 分计"
                )
        item_scores[key] = total / Decimal(100)
        item_level_detail[key] = detail

    # 能力域得分
    domain_keys = sorted({d for d, _ in item_keys})
    domain_scores: dict[str, Decimal] = {}
    for d in domain_keys:
        items = [item_scores[k] for k in item_keys if k[0] == d]
        domain_scores[d] = statistics.mean(items)

    overall = statistics.mean(domain_scores.values())
    achievements = [r for r in rows if r["_score"] >= 70]
    gaps = [r for r in rows if r["_score"] <= 50]
    mandatory_fail = [r for r in rows if r["_mandatory"] and r["_score"] < 70]
    evidence = OrderedDict()
    for r in rows:
        for field in ("得分出处", "主证据", "辅证据"):
            for piece in re_split(r[field]):
                if not is_placeholder(piece) and piece not in evidence:
                    evidence[piece] = r["能力域"]
    return {
        "rows": rows,
        "by_item_level": by_item_level,
        "level_scores": level_scores,
        "item_keys": item_keys,
        "item_scores": item_scores,
        "item_level_detail": item_level_detail,
        "domain_keys": domain_keys,
        "domain_scores": domain_scores,
        "overall": overall,
        "achievements": achievements,
        "gaps": gaps,
        "mandatory_fail": mandatory_fail,
        "evidence": evidence,
        "weight_warnings": weight_warnings,
        "missing_level_warnings": missing_level_warnings,
    }


def re_split(text: str) -> list[str]:
    import re

    return [p.strip() for p in re.split(r"[;；\n]", text) if p.strip()]


def is_placeholder(text: str) -> bool:
    return text in {"", "无", "-", "/", "—", "N/A", "n/a", "NA", "na", "暂无", "待填写"}


def md_note(value: str) -> str:
    """把差距和建议作为纯文本安全放入 Markdown 单元格，保留换行与原文标点。"""
    escaped = {
        "&": "&amp;", "<": "&lt;", ">": "&gt;", "|": "&#124;",
        "\\": "&#92;", "`": "&#96;", "*": "&#42;", "_": "&#95;",
        "[": "&#91;", "]": "&#93;", "~": "&#126;", "\t": "&#9;",
    }
    lines = value.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    rendered = []
    for line in lines:
        chars = []
        for i, char in enumerate(line):
            # 将行首、行尾及连续空格编码，避免 Markdown 表格修剪它们。
            if char == " " and (i == 0 or i == len(line) - 1 or line[i - 1] == " " or line[i + 1] == " "):
                chars.append("&#32;")
            else:
                chars.append(escaped.get(char, char))
        rendered.append("".join(chars))
    text = "<br>".join(rendered)
    # HTML 的 pre 保留行首尾、连续空格和制表符的实际显示；普通文字维持原表格样式。
    significant_space = any(line.startswith(" ") or line.endswith(" ") or "  " in line or "\t" in line for line in lines)
    return f"<pre>{text}</pre>" if significant_space else text


def md_table(headers: list[str], rows: list[list[str]]) -> str:
    lines = ["| " + " | ".join(headers) + " |", "| " + " | ".join(["---"] * len(headers)) + " |"]
    for r in rows:
        cells = [str(c).replace("|", "\\|").replace("\n", "<br>") for c in r]
        lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines)


def render(rows: list[dict], args) -> str:
    rows = prepare_assessment_rows(rows, args.target_level)
    state = assessment_state(rows, args)
    c = compute(rows, args.target_level)
    junior_count = getattr(args, "junior_cert_count", None)
    intermediate_count = getattr(args, "intermediate_cert_count", None)
    has_certificate_counts = junior_count is not None or intermediate_count is not None
    junior_bonus, intermediate_bonus = certificate_bonus(junior_count or 0, intermediate_count or 0)
    other_bonus = bonus_value(args.bonus)
    total_bonus = other_bonus + junior_bonus + intermediate_bonus
    final = round_score(c["overall"] + total_bonus)
    level = band_for(final)
    coverage = state["coverage"]
    verified = state["score_review"]
    score_comparison = state["score_comparison"]
    def answer(value):
        return "未核查" if value is None else "是" if value else "否"
    out = []
    out.append("# DCMM 条款诊断" if state["mode"] == "diagnostic" else "# DCMM 完整自评核查汇总")
    out.append("")
    out.append(f"> 评估对象：{args.org}　评估日期：{args.date}")
    out.append(f"> 目标等级：{args.target_level} 级（{level_name(args.target_level)}）")
    out.append(f"> 申请角色：{requirements()['role_labels'][state['role']]}；模式：{state['mode']}")
    out.append(f"> 条款记录数：{len(rows)}　生成时间：{date.today().isoformat()}")
    if state["mode"] == "self-assessment":
        context = getattr(args, "assessment_context", None) or {}
        out.append(f"> 申请核验人：{context.get('reviewer', '未填')}；核验日期：{context.get('review_date', '未填')}；初评/再评：{context.get('assessment_type', '未填')}")
    out.append("")
    out.append("> 说明：以下脚本算术分仅供核对，不代表组织等级。F08递进计分及F11乙方加权/CS采信尚未完整实现；完整自评须另填有依据、出处和核验人的最终评分复核记录，且已包含核验加分，不重复叠加。本文件为内部核查汇总。")
    out.append("")

    out.append("## 一、评估结论")
    out.append("")
    conclusion = [
        ["核查结论", state["status"]],
        ["目标等级条件是否全部通过", state["target_result"]],
        ["脚本综合算术参考", f"{round_score(c['overall']):.2f}"],
        ["输入加分（待材料核验）", f"{total_bonus:.3f}"],
        ["脚本含加分算术参考", f"{final:.2f}"],
        ["算术分区间参考（非组织等级）", level],
        ["经独立复核最终评分", str(verified["score"]) if verified["verified"] else "未核查"],
        ["经复核分数对应区间（非评定等级）", score_comparison["score_level_name"]],
        ["经复核分数是否进入目标区间", answer(score_comparison["in_target_band"])],
        ["经复核分数是否达到目标门槛（仅数值）", answer(score_comparison["minimum_met"])],
        ["全范围覆盖", f"{coverage['provided_domains']}/9域；{coverage['provided_items']}/33项；{coverage['provided_clauses']}/576条"],
        ["缺少条款数", str(len(coverage["missing_clauses"]))],
        ["必答应有/通过/失败/缺失", f"{coverage['mandatory_expected']}/{coverage['mandatory_passed']}/{len(coverage['mandatory_failed'])}/{len(coverage['mandatory_missing'])}"],
        ["申请/准入不满足数", str(len(state['checks']['failed'])) if state['mode'] == 'self-assessment' else "未开展（条款诊断模式）"],
        ["申请/准入未核查数", str(len(state['checks']['pending'])) if state['mode'] == 'self-assessment' else "未开展（条款诊断模式）"],
    ]
    out.append(md_table(["指标", "数值"], conclusion))
    out.append("")
    for reason in state["failed_reasons"] + state["pending_reasons"] + state["notes"]:
        out.append(f"- {reason}")
    out.append("")
    if has_certificate_counts:
        out.append("**人员证书加分明细（初级、中级分别封顶）**：")
        out.append("")
        out.append(md_table(
            ["项目", "经核验份数", "每份加分", "单项上限", "计入加分"],
            [
                ["初级证书", str(junior_count or 0), "0.005", "0.030", f"{junior_bonus:.3f}"],
                ["中级证书", str(intermediate_count or 0), "0.010", "0.030", f"{intermediate_bonus:.3f}"],
                ["人员证书合计", "", "", "", f"{junior_bonus + intermediate_bonus:.3f}"],
                ["其他加分（手工填写，不含上述证书）", "", "", "", f"{Decimal(str(args.bonus)):.3f}"],
            ],
        ))
        out.append("")

    if c["weight_warnings"]:
        out.append("**权重填写告警**：")
        for w in c["weight_warnings"]:
            out.append(f"- {w}")
        out.append("")
    if c["missing_level_warnings"]:
        out.append("**缺失等级告警**：")
        for w in c["missing_level_warnings"]:
            out.append(f"- {w}")
        out.append("")

    out.append("## 二、必答条款检查")
    out.append("")
    if coverage['mandatory_expected'] == 0:
        out.append("本次申请为1或2级，0706附件三未设置相应必答集合；不使用‘全部必答通过’替代准入核查。")
    elif coverage['mandatory_missing']:
        out.append(f"必答核查未完成：缺失{len(coverage['mandatory_missing'])}条，未达70分{len(coverage['mandatory_failed'])}条。")
    elif coverage['mandatory_failed']:
        out.append(f"必答不满足：{len(coverage['mandatory_failed'])}条未达70分。")
    else:
        out.append(f"已按目标等级完整核对{coverage['mandatory_expected']}条必答，均达到70分；这只代表必答条件通过。")
    if coverage['mandatory_rows']:
        out.append(md_table(["条款编号", "能力域", "能力项", "得分", "核查状态", "出处"],
                            [[r['id'], r['domain'], r['item'], r['score'], r['result'], r['evidence']] for r in coverage['mandatory_rows']]))
    out.append("")
    out.append("### 申请与准入逐项核查")
    out.append("")
    if state['mode'] == 'self-assessment':
        out.append(md_table(["核查编号", "类别", "要求", "结果", "实际值", "判定依据/未完成原因", "证据出处", "规则来源"],
                            [[r['id'], r['category'], r['requirement'], r['result'], r['observed'],
                              r['basis'] + ('；' + r['pending_reason'] if r['pending_reason'] else ''), r['evidence'], r['source']]
                             for r in state['checks']['rows']]))
        out.append("")
        out.append("### 最终评分复核")
        out.append("")
        out.append(md_table(["状态", "含加分最终评分", "复核依据", "证据出处", "复核人", "复核日期"],
                            [["已复核" if verified['verified'] else "未核查", str(verified['score']) if verified['verified'] else "",
                              verified['basis'], verified['evidence'], verified.get('reviewer', ''), verified.get('review_date', '')]]))
    else:
        out.append("仅开展所列条款诊断；未进行全量申请与准入核查，不形成整体等级结论。")
    out.append("")
    if coverage['missing_clauses']:
        out.append("### 全范围未提供条款")
        out.append("")
        if state['mode'] == 'self-assessment':
            out.append("、".join(coverage['missing_clauses']))
        else:
            out.append("条款诊断模式只列覆盖统计；缺少的全域材料不据此判定企业未开展相应活动。")
        out.append("")
    out.append("## 三、分域得分总览")
    out.append("")
    domain_rows = []
    for d in c["domain_keys"]:
        items = [k for k in c["item_keys"] if k[0] == d]
        scores = [c["item_scores"][k] for k in items]
        domain_rows.append(
            [
                d,
                str(len(items)),
                str(len([r for r in rows if r["能力域"] == d])),
                f"{round_score(c['domain_scores'][d]):.2f}",
                band_for(round_score(c["domain_scores"][d])),
            ]
        )
    domain_rows.append(["综合", str(len(c["item_keys"])), str(len(rows)), f"{round_score(c['overall']):.2f}", band_for(round_score(c["overall"]))])
    out.append(md_table(["能力域", "能力项数", "条款数", "算术参考分", "分数区间参考"], domain_rows))
    out.append("")

    out.append("## 四、能力项等级得分（五级全评）")
    out.append("")
    level_rows = []
    for key in c["item_keys"]:
        detail = c["item_level_detail"][key]
        cells = [key[0], key[1]]
        cells += [f"{detail.get(lv, 0.0):.2f}" for lv in range(1, MAX_LEVEL + 1)]
        cells.append(f"{c['item_scores'][key]:.2f}")
        level_rows.append(cells)
    out.append(
        md_table(
            ["能力域", "能力项", "1级(0~100)", "2级(0~100)", "3级(0~100)", "4级(0~100)", "5级(0~100)", "能力项得分(0~5)"],
            level_rows,
        )
    )
    out.append("")

    out.append("## 五、当前成就（得分 ≥ 70）")
    out.append("")
    if c["achievements"]:
        ach_rows = [
            [
                r["能力域"],
                r["条款编号"],
                r["条款名称"],
                str(r["_score"]),
                r["得分出处"],
                r["判定依据"],
            ]
            for r in c["achievements"]
        ]
        out.append(md_table(["能力域", "条款编号", "条款名称", "得分", "得分出处", "判定依据"], ach_rows))
    else:
        out.append("无得分 ≥ 70 的条款。")
    out.append("")

    out.append("## 六、现有不足与改进建议（得分 ≤ 50）")
    out.append("")
    if c["gaps"]:
        gap_rows = [
            [
                r["能力域"],
                r["条款编号"],
                r["条款名称"],
                str(r["_score"]),
                md_note(r["差距分析"]),
                md_note(r["改进建议"]),
                r["_priority"],
            ]
            for r in c["gaps"]
        ]
        out.append(md_table(["能力域", "条款编号", "条款名称", "得分", "差距分析", "改进建议", "优先级"], gap_rows))
    else:
        out.append("无得分 ≤ 50 的条款。")
    out.append("")

    out.append("## 七、条款评分明细")
    out.append("")
    detail_rows = [
        [
            r["能力域"],
            r["能力项"],
            r["条款编号"],
            r["条款名称"],
            str(r["_level"]),
            str(r["_score"]),
            r["得分出处"],
            r["判定依据"],
            r["主证据"],
            r["辅证据"],
            r["条款权重"] if r["_weight"] is not None else "等权",
            r["证据文件的内容解读"],
            md_note(r["差距分析"]),
            md_note(r["改进建议"]),
            r["_priority"],
            "是" if r["_mandatory"] else "否",
        ]
        for r in rows
    ]
    out.append(
        md_table(
            ["能力域", "能力项", "条款编号", "条款名称", "适用等级", "得分", "得分出处", "判定依据", "主证据", "辅证据", "条款权重", "证据文件的内容解读", "差距分析", "改进建议", "优先级", "必答条款"],
            detail_rows,
        )
    )
    out.append("")

    out.append("## 八、证据出处清单")
    out.append("")
    if c["evidence"]:
        ev_rows = [[i, path, c["evidence"][path]] for i, path in enumerate(c["evidence"], 1)]
        out.append(md_table(["序号", "出处/证据", "涉及能力域"], ev_rows))
    else:
        out.append("无证据出处记录。")
    out.append("")

    out.append("## 九、等级区间参考")
    out.append("")
    out.append(
        md_table(
            ["分数区间", "等级"],
            [[f"{lo:.2f} ~ {hi:.2f}", name] for lo, hi, name in LEVEL_BANDS],
        )
    )
    return "\n".join(out)


def write_new_text(path: Path, content: str, *, encoding: str = "utf-8", newline=None) -> None:
    """以独占创建写入新文件；既有文件及其链接均不能被覆盖。"""
    try:
        with path.open("x", encoding=encoding, newline=newline) as fh:
            fh.write(content)
    except FileExistsError:
        raise ValueError(f"输出文件已存在，请换一个新文件名：{path}") from None


def check_output_target(output: Path, sources: list[tuple[str, Path | None]]) -> None:
    """拒绝输出到输入文件，包括相对路径、符号链接和已有硬链接别名。"""
    resolved_output = output.resolve()
    for label, source in sources:
        if source is None:
            continue
        same = resolved_output == source.resolve()
        if not same and output.exists() and source.exists():
            same = output.samefile(source)
        if same:
            raise ValueError(f"输出文件与{label}指向同一文件，请换一个新文件名：{output}")


def write_template(path: Path) -> None:
    with io.StringIO(newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(ALL_FIELDS)
        writer.writerow(
            [
                "数据战略",
                "数据战略规划",
                "6.1.4 c)3)",
                "制定反映组织发展需求、独立发布的数据战略",
                "3",
                "70",
                "证据/数据战略.pdf 第 12 页;证据/宣贯记录.docx 第 2 页",
                "主证据充分；辅证据运行记录不连续",
                "数据战略文件",
                "宣贯会议纪要",
                "1",
                "战略文件含差距分析/愿景/能力框架/路线规划；发布通知注明经董事会审议通过",
                "宣贯记录仅 1 次，缺少年度跟进",
                "补充战略宣贯与年度评估记录",
                "P0",
                "是",
            ]
        )
        content = fh.getvalue()
    write_new_text(path, content, encoding="utf-8-sig", newline="")


def main() -> int:
    parser = argparse.ArgumentParser(description="DCMM 评估报告生成器")
    templates = parser.add_mutually_exclusive_group()
    templates.add_argument("--template", action="store_true", help="生成评分表模板")
    templates.add_argument("--context-template", action="store_true", help="生成对应角色/等级的申请准入核查JSON模板")
    parser.add_argument("--mode", choices=["diagnostic", "self-assessment"], default="diagnostic", help="默认条款诊断；完整自评需指定self-assessment")
    parser.add_argument("--role", choices=["owner", "provider"], default="owner", help="申请角色，owner甲方/provider乙方")
    parser.add_argument("--context", type=Path, help="申请准入核查JSON，含逐项结果及最终评分复核")
    parser.add_argument("--input", type=Path, help="评分表 CSV/JSON 路径")
    parser.add_argument("--output", type=Path, help="输出新文件路径；默认按模板或报告类型使用不同文件名")
    parser.add_argument("--bonus", type=bonus_value, default=Decimal(0), help="有限非负手工加分；填写证书数量参数时仅含其他加分，勿重复包含人员证书")
    parser.add_argument("--junior-cert-count", type=int, default=None, help="经核验的本单位初级证书份数，非负整数，每份0.005且该类最高0.03")
    parser.add_argument("--intermediate-cert-count", type=int, default=None, help="经核验的本单位中级证书份数，非负整数，每份0.01且该类最高0.03")
    parser.add_argument("--target-level", type=int, default=3, help="目标等级（默认 3）")
    parser.add_argument("--org", default="（待填写）", help="评估对象名称")
    parser.add_argument("--date", default=date.today().isoformat(), help="评估日期")
    args = parser.parse_args()

    if not 1 <= args.target_level <= 5:
        parser.error("--target-level 应为 1~5")
    try:
        sources = [("输入评分表", args.input), ("申请准入核查文件", args.context)]
        if args.context_template:
            output = args.output or Path("申请准入核查模板.json")
            check_output_target(output, sources)
            content = json.dumps(context_template(args.role, args.target_level), ensure_ascii=False, indent=2)
            write_new_text(output, content)
            print(f"[OK] 已生成申请准入核查模板：{output}")
            return 0
        if args.context and args.mode != "self-assessment":
            parser.error("--context仅用于--mode self-assessment")
        if args.template:
            output = args.output or Path("评分表模板.csv")
            check_output_target(output, sources)
            write_template(output)
            print(f"[OK] 已生成评分表模板：{output}")
            return 0
        if not args.input:
            parser.error("请提供 --input，或使用 --template 生成模板")
        if any(n is not None and n < 0 for n in (args.junior_cert_count, args.intermediate_cert_count)):
            parser.error("证书份数应为非负整数")

        output = args.output or Path("评估报告.md")
        check_output_target(output, sources)
        args.assessment_context = read_json(args.context) if args.context else None
        raw = load_rows(args.input)
        rows = [normalize_row(r, i) for i, r in enumerate(raw, 2)]
        report = render(rows, args)
        write_new_text(output, report)
    except (OSError, ValueError) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    print(f"[OK] 已生成评估报告：{output}")
    print(f"      脚本算术参考（不代表组织等级）：{statistics.mean(compute(rows, args.target_level)['domain_scores'].values()):.2f}")
    print(f"      核查结论：{assessment_state(prepare_assessment_rows(rows, args.target_level), args)['status']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
