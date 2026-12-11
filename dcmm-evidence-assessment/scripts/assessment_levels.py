"""分数区间、目标分数门槛；均不单独代表组织等级条件通过。"""
from decimal import Decimal
from assessment_validation import decimal_number, integer_choice, round_score

LEVEL_BANDS = [
    (Decimal('0.60'), Decimal('1.00'), '初始级'),
    (Decimal('1.01'), Decimal('2.00'), '受管理级'),
    (Decimal('2.01'), Decimal('3.00'), '稳健级'),
    (Decimal('3.01'), Decimal('4.00'), '量化管理级'),
    (Decimal('4.01'), Decimal('5.00'), '优化级'),
]


def compare_score(score, target: int) -> dict:
    target = integer_choice(target, range(1, 6), '目标等级')
    lower, upper, target_name = LEVEL_BANDS[target-1]
    result = {'available': score is not None, 'score': None, 'score_level': None,
              'score_level_name': '未核查', 'target_level': target, 'target_name': target_name,
              'target_lower': lower, 'target_upper': upper,
              'within_model_range': None, 'in_target_band': None, 'minimum_met': None}
    if score is None:
        return result
    value = round_score(decimal_number(score, '评分'))
    result.update(score=value, minimum_met=value >= lower, in_target_band=lower <= value <= upper,
                  within_model_range=Decimal('.60') <= value <= Decimal('5.00'),
                  score_level_name='（超出0.60~5.00分数区间）')
    for level, (lo, hi, name) in enumerate(LEVEL_BANDS, 1):
        if lo <= value <= hi:
            result.update(score_level=level, score_level_name=name)
            break
    return result


def in_target_band(score, target: int) -> bool:
    """是否恰好落入目标区间；高于区间返回False不表示未达目标门槛。"""
    return compare_score(score, target)['in_target_band'] is True


def target_score_reached(score, target: int) -> bool:
    """仅判断数值门槛；完整自评还须范围、必答、申请准入和评分复核通过。"""
    return compare_score(score, target)['minimum_met'] is True
