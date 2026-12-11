"""报告与收资表共用的数值校验、完整编号规范化及0706编号对应。"""
from __future__ import annotations

import json
import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from functools import lru_cache
from pathlib import Path

CLAUSE_ID = re.compile(r"^([1-9]\d*)\.([1-9]\d*)\.([a-e])\.([1-9]\d*)$")
GB_ID = re.compile(r"^(\d+)\.([1-9]\d*)\.4\s*([a-e])\)\s*([1-9]\d*)\)?$")
GB_CHAPTER = {6: 1, 7: 2, 8: 3, 9: 4, 10: 5, 11: 6, 12: 7, 13: 8, 14: 9}


def text(value) -> str:
    return "" if value is None else str(value).strip()


def decimal_number(value, label: str, *, positive=False, nonnegative=False) -> Decimal:
    try:
        if isinstance(value, bool):
            raise ValueError
        result = Decimal(text(value))
        if not result.is_finite():
            raise ValueError
        if positive and result <= 0 or nonnegative and result < 0:
            raise ValueError
        return result
    except (InvalidOperation, ValueError):
        expected = "有限正数" if positive else "有限非负数" if nonnegative else "有限数字"
        raise ValueError(f"{label}必须为{expected}，实际为：{value!r}") from None


def integer_choice(value, choices, label: str) -> int:
    result = decimal_number(value, label)
    if result != result.to_integral_value() or result not in choices:
        raise ValueError(f"{label}必须为整数且属于 {sorted(choices)}，实际为：{value!r}")
    return int(result)


@lru_cache(maxsize=1)
def clause_aliases() -> dict[str, str]:
    path = Path(__file__).resolve().parent.parent / 'assets/templates/DCMM2.0收资表/模板来源与编号对应.json'
    data = json.loads(path.read_text(encoding='utf-8-sig'))
    return {row['国标模型编号']: row['模板及0706原编号'] for row in data['资产运营编号对应']}


def normalize_clause_id(value) -> str:
    """只规范完整编号；国标章节转换后应用F04已登记的六组对应，不猜前缀。"""
    cid = text(value)
    match = CLAUSE_ID.fullmatch(cid)
    if not match:
        gb = GB_ID.fullmatch(cid)
        if not gb or int(gb[1]) not in GB_CHAPTER:
            raise ValueError(f"条款编号不完整或格式无效：{cid!r}；请使用4.2.a.1或9.2.4 a)1)等完整编号")
        cid = f"{GB_CHAPTER[int(gb[1])]}.{gb[2]}.{gb[3]}.{gb[4]}"
    return clause_aliases().get(cid, cid)


def check_clause_level(cid: str, level: int, label: str) -> None:
    expected = ord(cid.split('.')[2]) - ord('a') + 1
    if level != expected:
        raise ValueError(f"{label}：条款{cid}所属等级为{expected}，与填写的适用等级{level}不一致")


def validate_unique_ids(rows: list[dict]) -> None:
    if not rows:
        raise ValueError('评分记录为空，不能生成评估结果')
    seen = {}
    for index, row in enumerate(rows, 2):
        line = row.get('_row_number', index)
        cid = normalize_clause_id(row.get('条款编号'))
        if cid in seen:
            raise ValueError(f"第{line}行条款编号重复：{row.get('条款编号')}；规范编号{cid}已在第{seen[cid]}行出现")
        seen[cid] = line


def round_score(value) -> Decimal:
    return decimal_number(value, '评分').quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)


def bonus_value(value) -> Decimal:
    return decimal_number(value, '加分', nonnegative=True)
