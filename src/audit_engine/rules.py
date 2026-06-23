# -*- coding:utf-8 -*-
"""
规则执行器（传统模式）：formula / sum_check / periodicity
"""
from .matchers import get_indicator_value, find_col_by_hint
from .utils import parse_number


def run_formula_rule(rule: dict, ws) -> dict:
    """执行 formula 类型的规则"""
    formula = rule.get('formula', {})
    num_field = formula.get('numerator', {}).get('field', '')
    num_hint = formula.get('numerator', {}).get('col_hint', '')
    den_field = formula.get('denominator', {}).get('field', '')
    den_hint = formula.get('denominator', {}).get('col_hint', '')
    result_field = formula.get('result_field', '')
    result_hint = formula.get('result_col_hint', '')
    multiplier = formula.get('multiplier', 1)

    num_val = get_indicator_value(ws, [num_field], num_hint)
    den_val = get_indicator_value(ws, [den_field], den_hint)

    if num_val is None or den_val is None or den_val == 0:
        return {
            'status': 'fail',
            'actual_value': None,
            'expected_value': None,
            'diff': None,
            'detail': f'无法提取数据（{num_field}={num_val}, {den_field}={den_val}）'
        }

    calculated = (num_val / den_val) * multiplier

    # 读报告中的实际值
    reported = None
    if result_field:
        reported = get_indicator_value(ws, [result_field], result_hint)

    tolerance = rule.get('tolerance', 0.01)
    unit = rule.get('unit', '%')
    tol_type = rule.get('tolerance_type', 'percent')

    if reported is None:
        return {
            'status': 'warn',
            'actual_value': f'{calculated:.4f}{unit}',
            'expected_value': '报告值未找到',
            'diff': None,
            'detail': f'计算值={calculated:.4f}{unit}，但报告中的{result_field}未找到'
        }

    diff_abs = abs(calculated - reported)

    if tol_type == 'percent':
        diff_pct = (diff_abs / abs(reported) * 100) if reported != 0 else 0
        is_pass = diff_pct <= tolerance
        detail = f'计算={calculated:.4f}{unit}，报告={reported:.4f}{unit}，误差={diff_pct:.4f}%'
        diff_out = diff_pct
    else:
        diff_pct = None
        is_pass = diff_abs <= tolerance
        detail = f'计算={calculated:.4f}{unit}，报告={reported:.4f}{unit}，差值={diff_abs:.4f}'
        diff_out = diff_abs

    status = 'pass' if is_pass else 'fail'
    return {
        'status': status,
        'actual_value': f'{reported:.4f}{unit}',
        'expected_value': f'{calculated:.4f}{unit}',
        'diff': diff_out,
        'diff_percent': diff_pct,
        'detail': detail
    }


def run_sum_check_rule(rule: dict, ws) -> dict:
    """执行 sum_check 类型的规则"""
    sum_check = rule.get('sum_check', {})
    target_field = sum_check.get('target_field', '')
    target_hint = sum_check.get('target_col_hint', '')
    components = sum_check.get('components', [])
    # 支持多行求和: sum_col_hint + start_row + end_row
    sum_col_hint = sum_check.get('sum_col_hint', '')
    sum_start_row = sum_check.get('sum_start_row')
    sum_end_row = sum_check.get('sum_end_row')

    target_val = get_indicator_value(ws, [target_field], target_hint)

    # 多行求和模式（用于 LCR 等：多个子项在同列不同行）
    unit = rule.get('unit', '')
    if sum_col_hint and sum_start_row and sum_end_row:
        col_idx = find_col_by_hint(ws, sum_col_hint)
        col_sum = 0.0
        cnt = 0
        for r in range(sum_start_row, sum_end_row + 1):
            v = parse_number(ws.cell(r, col_idx).value)
            if v is not None:
                col_sum += v
                cnt += 1
        if target_val is not None:
            diff_abs = abs(target_val - col_sum)
            tolerance = rule.get('tolerance', 1000)
            is_pass = diff_abs <= tolerance
            status = 'pass' if is_pass else 'fail'
            return {
                'status': status,
                'actual_value': f'{target_val:.0f}{unit}',
                'expected_value': f'{col_sum:.0f}{unit}',
                'diff': diff_abs,
                'detail': f'目标={target_val:.0f}，多行求和({cnt}行)={col_sum:.0f}，差值={diff_abs:.0f}'
            }
        else:
            return {
                'status': 'warn',
                'actual_value': '未找到目标',
                'expected_value': f'求和={col_sum:.0f}',
                'diff': None,
                'detail': f'求和={col_sum:.0f}（{cnt}行），但目标字段 [{target_field}] 未找到'
            }

    # 单行分量模式
    component_vals = []
    component_names = []
    for comp in components:
        comp_field = comp.get('field', '')
        comp_hint = comp.get('col_hint', '')
        sign = comp.get('sign', 1)
        val = get_indicator_value(ws, [comp_field], comp_hint)
        if val is not None:
            component_vals.append(val * sign)
            component_names.append(comp_field)

    tolerance = rule.get('tolerance', 1000)
    unit = rule.get('unit', '')

    if target_val is not None and component_vals:
        calculated_sum = sum(component_vals)
        diff_abs = abs(target_val - calculated_sum)
        is_pass = diff_abs <= tolerance
        status = 'pass' if is_pass else 'fail'
        parts_str = ' + '.join([f'{v:.0f}' if v >= 0 else f'({abs(v):.0f})' for v in component_vals])
        detail = f'目标={target_val:.0f}，分项=({parts_str})={calculated_sum:.0f}，差值={diff_abs:.0f}'
        return {
            'status': status,
            'actual_value': f'{target_val:.0f}{unit}',
            'expected_value': f'{calculated_sum:.0f}{unit}',
            'diff': diff_abs,
            'detail': detail
        }
    elif target_val is None and component_vals:
        calculated_sum = sum(component_vals)
        parts_str = ' + '.join([f'{v:.0f}' if v >= 0 else f'({abs(v):.0f})' for v in component_vals])
        return {
            'status': 'warn',
            'actual_value': '未找到合计值',
            'expected_value': f'分项计算={calculated_sum:.0f}{unit}',
            'diff': None,
            'detail': f'分项之和=({parts_str})={calculated_sum:.0f}，目标行 [{target_field}] 未找到'
        }
    elif target_val is not None and not component_vals:
        return {
            'status': 'warn',
            'actual_value': f'{target_val:.0f}{unit}',
            'expected_value': '未找到任何分项',
            'diff': None,
            'detail': f'目标={target_val:.0f}，但未找到任何分项数据'
        }
    else:
        return {
            'status': 'fail',
            'actual_value': None,
            'expected_value': None,
            'diff': None,
            'detail': f'无法提取目标字段 [{target_field}] 和任何分项数据'
        }


def run_periodicity_rule(rule: dict, ws) -> dict:
    """执行 periodicity 类型的跨期一致性规则"""
    periodicity = rule.get('periodicity', {})
    field_keywords = [periodicity.get('field', '')]
    periods = periodicity.get('periods', [])
    tolerance = rule.get('tolerance', 0.5)
    unit = rule.get('unit', '%')

    period_vals = []
    period_labels = []
    for p in periods:
        hint = p.get('col_hint', '')
        label = p.get('label', hint)
        val = get_indicator_value(ws, field_keywords, hint)
        period_vals.append(val)
        period_labels.append(label)

    valid_vals = [(l, v) for l, v in zip(period_labels, period_vals) if v is not None]

    if len(valid_vals) < 2:
        return {
            'status': 'warn',
            'actual_value': ', '.join([f'{v}' if v else 'N/A' for v in period_vals]),
            'expected_value': '需要至少2期数据',
            'diff': None,
            'detail': f'仅找到 {len(valid_vals)} 期数据，无法进行跨期比对'
        }

    issues = []
    for i in range(1, len(valid_vals)):
        prev_label, prev_val = valid_vals[i - 1]
        curr_label, curr_val = valid_vals[i]
        diff = abs(curr_val - prev_val)
        if diff > tolerance:
            issues.append(f'{prev_label}→{curr_label}: {prev_val:.4f}→{curr_val:.4f} (变化{diff:.4f}{unit})')

    if issues:
        status = 'fail'
        detail = '跨期波动超过容差: ' + '; '.join(issues)
    else:
        status = 'pass'
        detail = '各期数据连续性正常: ' + ', '.join([f'{l}={v:.4f}' for l, v in valid_vals])

    return {
        'status': status,
        'actual_value': ', '.join([f'{v:.4f}' if v else 'N/A' for _, v in valid_vals]),
        'expected_value': '跨期一致性',
        'diff': None,
        'detail': detail
    }
