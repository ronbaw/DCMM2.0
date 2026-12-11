"""F07/F09：模型、必答、申请及准入核查；不替代F08/F11的正式计分。"""
from __future__ import annotations

import json
from datetime import date
from decimal import Decimal
from functools import lru_cache
from pathlib import Path

from assessment_validation import decimal_number, integer_choice, normalize_clause_id, round_score, text
from assessment_levels import compare_score

REF = Path(__file__).resolve().parent.parent / 'references/assessment-standards'
PLACEHOLDERS = {'', '无', '-', '/', '—', 'N/A', 'n/a', '暂无', '待填写', '（待填写）', '实际核验人', '申请单位名称'}
RESULTS = {'满足', '不满足', '未核查', '不适用'}


def meaningful(value) -> bool:
    return text(value) not in PLACEHOLDERS


def read_json(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'), parse_float=Decimal)


@lru_cache(maxsize=1)
def model_catalog() -> dict:
    data = read_json(REF / '10-能力条款目录.json')
    records = data['clauses']
    result = {normalize_clause_id(r['id']): r for r in records}
    if len(records) != 576 or len(result) != 576:
        raise ValueError('能力条款目录不是576个唯一编号')
    return result


def validate_model_rows(rows: list[dict]) -> None:
    model = model_catalog()
    for index, r in enumerate(rows, 2):
        cid = normalize_clause_id(r.get('条款编号'))
        line = r.get('_row_number', index)
        if cid not in model:
            raise ValueError(f'第{line}行未知条款：{cid}，不属于已校核的576条目录')
        expected = model[cid]
        if r.get('能力域') != expected['domain'] or r.get('能力项') != expected['item']:
            raise ValueError(f"第{line}行{cid}应属于{expected['domain']} / {expected['item']}，请纠正域项归属")
        level = integer_choice(r.get('_level', r.get('适用等级')), range(1, 6), f'第{line}行等级')
        if level != expected['level']:
            raise ValueError(f'第{line}行条款{cid}等级与目录不符')


def mandatory_ids(target: int) -> set[str]:
    integer_choice(target, range(1, 6), '目标等级')
    if target < 3:
        return set()
    data = read_json(REF / '02-必答条款数据.json')
    ids = [normalize_clause_id(cid) for cid in data['levels'][str(target)]]
    if len(ids) != len(set(ids)) or any(cid not in model_catalog() for cid in ids):
        raise ValueError('必答数据存在重复或未知条款，停止等级核查')
    return set(ids)


def prepare_assessment_rows(rows: list[dict], target: int) -> list[dict]:
    validate_model_rows(rows)
    required = mandatory_ids(target)
    return [dict(r, _clause_id=normalize_clause_id(r['条款编号']),
                 _mandatory=normalize_clause_id(r['条款编号']) in required) for r in rows]


def coverage_and_mandatory(rows: list[dict], target: int) -> dict:
    model = model_catalog()
    required = mandatory_ids(target)
    found = {normalize_clause_id(r['条款编号']): r for r in rows}
    missing = sorted(set(model) - set(found))
    failed = sorted(cid for cid in required & set(found) if found[cid]['_score'] < 70)
    missing_mandatory = sorted(required - set(found))
    return {'expected_clauses': len(model), 'provided_clauses': len(found),
            'provided_domains': len({r['能力域'] for r in rows}),
            'provided_items': len({(r['能力域'], r['能力项']) for r in rows}),
            'missing_clauses': missing, 'complete': not missing,
            'mandatory_expected': len(required), 'mandatory_failed': failed,
            'mandatory_missing': missing_mandatory,
            'mandatory_passed': len(required) - len(failed) - len(missing_mandatory),
            'mandatory_complete_pass': not failed and not missing_mandatory,
            'mandatory_rows': [{'id': cid, 'domain': model[cid]['domain'], 'item': model[cid]['item'],
                                'score': str(found[cid]['_score']) if cid in found else '未提供',
                                'result': ('满足' if found[cid]['_score'] >= 70 else '不满足') if cid in found else '未核查',
                                'evidence': found[cid]['得分出处'] if cid in found else ''}
                               for cid in sorted(required)]}


@lru_cache(maxsize=1)
def requirements() -> dict:
    return read_json(REF / '09-申请与准入核查规则.json')


def requirement_list(role: str, target: int) -> list[dict]:
    if role not in {'owner', 'provider'}:
        raise ValueError('角色只允许owner（甲方）或provider（乙方）')
    target = integer_choice(target, range(1, 6), '目标等级')
    return requirements()['levels'][role][str(target)]


def evidence_text(value) -> str:
    if not isinstance(value, list):
        return ''
    entries = []
    for item in value:
        if not isinstance(item, dict) or not meaningful(item.get('file')) or not meaningful(item.get('location')):
            return ''
        entries.append(f"{text(item['file'])} {text(item['location'])}")
    return '; '.join(entries)


def valid_review_date(value) -> bool:
    try:
        return date.fromisoformat(text(value)).isoformat() == text(value)
    except ValueError:
        return False


def context_template(role: str, target: int) -> dict:
    records = []
    for rule in requirement_list(role, target):
        entry = {'id': rule['id'], 'requirement': rule['requirement'], 'source': rule['source'],
                 'result': '未核查', 'basis': '', 'evidence': []}
        if rule['kind'] == 'minimum':
            entry.update(value=None, unit=rule['unit'])
        records.append(entry)
    return {'role': role, 'target_level': target, 'organisation': '',
            'assessment_type': 'initial', 'reviewer': '', 'review_date': '',
            'checks': records,
            'score_review': {'result': '未核查', 'final_score': None, 'includes_bonus': True,
                             'basis': '', 'reviewer': '', 'review_date': '', 'evidence': []}}


def check_context(context, role: str, target: int, org: str) -> dict:
    rules = requirement_list(role, target)
    if context is None:
        context = {}
    if not isinstance(context, dict):
        raise ValueError('申请准入核查文件须为JSON对象')
    if context and (context.get('role') != role or type(context.get('target_level')) is not int or context.get('target_level') != target):
        raise ValueError('核查文件的role/target_level与命令行申请角色或等级不一致')
    if context and text(context.get('organisation')) != text(org):
        raise ValueError('核查文件organisation与--org不一致')
    records = context.get('checks', [])
    if not isinstance(records, list):
        raise ValueError('checks须为逐项核查记录数组')
    rule_ids = {r['id'] for r in rules}
    supplied = {}
    for r in records:
        if not isinstance(r, dict) or r.get('id') not in rule_ids:
            raise ValueError(f'核查记录包含未知项目：{r!r}')
        if r['id'] in supplied:
            raise ValueError(f"核查项目重复：{r['id']}")
        if r.get('result') not in RESULTS:
            raise ValueError(f"{r['id']}的result只允许满足/不满足/未核查/不适用")
        supplied[r['id']] = r
    identity_ok = meaningful(org) and meaningful(context.get('reviewer')) and valid_review_date(context.get('review_date')) and context.get('assessment_type') in {'initial', 'reassessment'}
    output = []
    for rule in rules:
        r = supplied.get(rule['id'], {})
        status = r.get('result', '未核查')
        basis = text(r.get('basis'))
        evidence = evidence_text(r.get('evidence'))
        observed = ''
        reasons = []
        if status == '不适用' and not rule['conditional']:
            raise ValueError(f"{rule['id']}为必核查条件，不允许标为不适用")
        if status in {'满足', '不满足', '不适用'}:
            if not meaningful(basis):
                reasons.append('缺判定依据')
            if status != '不适用' and not evidence:
                reasons.append('缺文件和具体位置')
            if not identity_ok:
                reasons.append('申请单位、初评再评类型、核验人或日期未填完整')
            if rule['kind'] == 'minimum' and status != '不适用':
                if r.get('value') is None:
                    reasons.append('缺实际数值')
                else:
                    value = decimal_number(r['value'], rule['id']+'实际数值', nonnegative=True)
                    if rule.get('integer') and value != value.to_integral_value():
                        raise ValueError(f"{rule['id']}人数/份数必须为整数")
                    if r.get('unit') != rule['unit']:
                        raise ValueError(f"{rule['id']}单位必须为{rule['unit']}，请先完成单位换算")
                    observed = f"{value}{rule['unit']}"
                    if value < Decimal(rule['minimum']):
                        status = '不满足'
                        basis = f"实际{observed}，低于{rule['minimum']}{rule['unit']}；{basis}"
            if reasons:
                status = '未核查'
        output.append(dict(rule, result=status, basis=basis, evidence=evidence,
                           observed=observed, pending_reason='；'.join(reasons)))
    return {'rows': output,
            'failed': [r for r in output if r['result'] == '不满足'],
            'pending': [r for r in output if r['result'] == '未核查'],
            'complete_pass': all(r['result'] in {'满足', '不适用'} for r in output)}


def reviewed_score(context) -> dict:
    r = context.get('score_review', {}) if isinstance(context, dict) else {}
    if not isinstance(r, dict):
        raise ValueError('score_review须为对象')
    result = {'verified': False, 'score': None, 'basis': text(r.get('basis')), 'evidence': evidence_text(r.get('evidence')),
              'reviewer': text(r.get('reviewer')), 'review_date': text(r.get('review_date'))}
    if r.get('result') not in {None, '未核查', '满足'}:
        raise ValueError('score_review.result只允许未核查/满足')
    if r.get('result') != '满足':
        return result
    ready = (meaningful(r.get('basis')) and meaningful(r.get('reviewer')) and valid_review_date(r.get('review_date'))
             and result['evidence'] and r.get('includes_bonus') is True and r.get('final_score') is not None)
    if ready:
        score = decimal_number(r['final_score'], '经复核最终评分', nonnegative=True)
        if score > 5 or score != round_score(score):
            raise ValueError('经复核最终评分须在0~5之间，且最多两位小数；包含已核验加分，不得再次叠加')
        result.update(verified=True, score=score)
    return result


def assessment_state(rows, args) -> dict:
    mode = getattr(args, 'mode', 'diagnostic')
    role = getattr(args, 'role', 'owner')
    if mode not in {'diagnostic', 'self-assessment'}:
        raise ValueError('模式只允许diagnostic或self-assessment')
    context = getattr(args, 'assessment_context', None)
    coverage = coverage_and_mandatory(rows, args.target_level)
    checks = check_context(context, role, args.target_level, args.org) if mode == 'self-assessment' else {'rows': [], 'failed': [], 'pending': [], 'complete_pass': False}
    score = reviewed_score(context) if mode == 'self-assessment' else {'verified': False, 'score': None, 'basis': '', 'evidence': ''}
    score_comparison = compare_score(score["score"] if score["verified"] else None, args.target_level)
    notes = []
    definite = []
    pending = []
    if coverage['mandatory_failed']:
        definite.append(f"必答未达70分：{len(coverage['mandatory_failed'])}条")
    if checks['failed']:
        definite.append(f"申请/准入不满足：{len(checks['failed'])}项")
    if not coverage['complete']:
        pending.append(f"全范围缺少{len(coverage['missing_clauses'])}条记录")
    if coverage['mandatory_missing']:
        pending.append(f"必答缺少{len(coverage['mandatory_missing'])}条")
    if mode == 'diagnostic':
        status, target = '条款诊断，不判整体等级', '未判定'
    else:
        if checks['pending']:
            pending.append(f"申请/准入未核查：{len(checks['pending'])}项")
        if not score['verified']:
            pending.append('最终评分未独立复核；F08递进计分、F11乙方加权/采信尚未在本脚本完整实现')
        elif not score_comparison['minimum_met']:
            definite.append('经复核最终评分低于目标等级分数门槛')
        elif not score_comparison['in_target_band']:
            notes.append(f"经复核分数对应{score_comparison['score_level_name']}区间；本次只核查目标{args.target_level}级条件，不据此授予更高等级。")
        if definite:
            status, target = '不满足申请等级条件', '否'
        elif pending:
            status, target = '核查未完成，尚不能判断', '未判定'
        else:
            status, target = '自评条件核查通过，正式结果以评估机构为准', '是'
    return {'mode': mode, 'role': role, 'coverage': coverage, 'checks': checks, 'score_review': score,
            'status': status, 'target_result': target, 'failed_reasons': definite, 'pending_reasons': pending,
            'score_comparison': score_comparison, 'notes': notes}
