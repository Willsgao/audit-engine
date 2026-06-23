# -*- coding:utf-8 -*-
"""
DAL 模式辅助函数与规则执行器

通过数据访问层（DAL）读取数据，支持从 Excel 或未来从数据库读取。
与 BankDataViz 解耦，使用鸭子类型访问数据对象（需要 .name / .headers / .rows 属性）。
"""
import re
from typing import Any, Optional

from .utils import _clean_header, _match_hint, parse_number


def _find_sheet_by_name_keywords_dal(all_sheets, keywords: list[str]):
    """
    DAL模式：根据关键词列表，在所有 sheet 中找最佳匹配。
    返回 (sheet_name, score)。

    all_sheets 中的每个元素需要具有:
      - .name: str
      - .headers: list[list]  表头行列表
    """
    best_sheet_name = None
    best_score = 0

    for sd in all_sheets:
        score = 0
        sheet_name = sd.name.lower()

        for kw in keywords:
            kw_lower = kw.lower()
            # Sheet 名匹配权重最高
            if kw_lower in sheet_name:
                score += 20

            # 检查表头内容
            for header_row in sd.headers:
                for cell_val in header_row:
                    if cell_val:
                        cell_str = str(cell_val).lower().replace('\n', ' ')
                        if kw_lower in cell_str:
                            score += 3
                            break

        if score > best_score:
            best_score = score
            best_sheet_name = sd.name

    return best_sheet_name, best_score


def _extract_period_from_headers_dal(headers: list) -> str:
    """从表头中提取报告期"""
    for header_row in headers:
        for cell_val in header_row:
            if cell_val and re.search(r'202[0-9]年\d{1,2}月\d{1,2}日', str(cell_val)):
                return str(cell_val)
    return None


def _find_row_by_keywords_dal(sheet_data, keywords: list[str]) -> Optional[int]:
    """
    DAL模式：根据行关键词查找数据行。
    返回行索引（从1开始）。

    查找策略：
    1. 优先检查前5列（纵向表头通常在前面几列）
    2. 精确匹配优先于包含匹配
    3. 支持部分匹配（如"风险加权资产"可以匹配"风险加权资产合计"）

    sheet_data 需要具有:
      - .headers: list[list]
      - .rows: list[dict]  每行是 {col_1: val, col_2: val, ...}
    """
    best_row_idx = None
    best_score = 0
    best_match_info = ""

    # 检查前5列作为纵向表头列
    header_col_keys = [f"col_{i}" for i in range(1, 6)]

    for row_idx, row_data in enumerate(sheet_data.rows, start=len(sheet_data.headers) + 1):
        row_score = 0
        match_info = ""

        for col_key in header_col_keys:
            cell_val = row_data.get(col_key)
            if cell_val is None:
                continue

            cell_str = str(cell_val)
            cell_clean = _clean_header(cell_str)
            cell_lower = cell_clean.lower()

            for kw in keywords:
                kw_clean = kw.lower().strip()

                # 精确匹配：kw 完全等于某个 >> 段
                cell_parts = [p.strip() for p in cell_clean.split('>>') if p.strip()]
                for part in cell_parts:
                    if part.lower() == kw_clean:
                        row_score = max(row_score, 100)
                        match_info = f"精确匹配: '{kw}' == '{part}'"
                        break

                # 包含匹配：cell 包含 kw
                if kw_clean in cell_lower:
                    row_score = max(row_score, 20)
                    if not match_info:
                        match_info = f"包含匹配: '{kw}' in '{cell_clean[:30]}'"

                # 反向包含：kw 包含 cell（部分匹配）
                elif cell_lower and cell_lower in kw_clean and len(cell_lower) >= 4:
                    row_score = max(row_score, 15)
                    if not match_info:
                        match_info = f"部分匹配: '{cell_clean[:30]}' in '{kw}'"

        if row_score > 0 and row_score > best_score:
            best_score = row_score
            best_row_idx = row_idx
            best_match_info = match_info

    # 调试日志
    if best_row_idx:
        print(f"[DAL查找] 关键词 {keywords} -> 行{best_row_idx}, 得分{best_score}, {best_match_info}")
    else:
        print(f"[DAL查找] 关键词 {keywords} -> 未找到匹配")

    return best_row_idx


def _find_col_by_hint_dal(sheet_data, hint: str, row_idx: int = None) -> Optional[int]:
    """
    DAL模式：根据列 hint 查找列索引。

    sheet_data 需要具有:
      - .headers: list[list]
      - .rows: list[dict]
    """
    if row_idx is None:
        # 在表头中查找
        for col_idx in range(1, 100):
            for header_row in sheet_data.headers:
                if col_idx <= len(header_row):
                    cell_val = header_row[col_idx - 1]
                    if cell_val and _match_hint(cell_val, hint):
                        return col_idx
        return None
    else:
        # 在指定行查找
        row_data = sheet_data.rows[row_idx - len(sheet_data.headers) - 1]
        if row_data:
            for col_idx in range(1, 100):
                col_key = f"col_{col_idx}"
                if col_key in row_data:
                    cell_val = row_data[col_key]
                    if cell_val and _match_hint(cell_val, hint):
                        return col_idx
        return None


def _get_cell_value_dal(sheet_data, row_idx: int, col_idx: int):
    """
    DAL模式：获取单元格值。

    sheet_data 需要具有:
      - .headers: list[list]
      - .rows: list[dict]
    """
    if row_idx <= len(sheet_data.headers):
        # 表头行
        header_row = sheet_data.headers[row_idx - 1]
        if col_idx <= len(header_row):
            return header_row[col_idx - 1]
    else:
        # 数据行
        data_row_idx = row_idx - len(sheet_data.headers) - 1
        if 0 <= data_row_idx < len(sheet_data.rows):
            row_data = sheet_data.rows[data_row_idx]
            col_key = f"col_{col_idx}"
            return row_data.get(col_key)
    return None


def _get_indicator_value_dal(sheet_data, field_keywords: list[str], col_hint: str) -> Optional[float]:
    """DAL模式：从 sheet 中提取某指标在指定列的值"""
    row_idx = _find_row_by_keywords_dal(sheet_data, field_keywords)
    if row_idx is None:
        return None

    col_idx = _find_col_by_hint_dal(sheet_data, col_hint, row_idx)
    if col_idx is None:
        return None

    # 尝试解析数值
    val = _get_cell_value_dal(sheet_data, row_idx, col_idx)
    if val is None:
        return None

    p = parse_number(val)
    if p is not None and not (p == 0 and isinstance(val, (int, float))):
        return p

    # 向下回退
    for row_offset in range(1, 5):
        adj_row = row_idx + row_offset
        if adj_row > len(sheet_data.headers) + len(sheet_data.rows):
            break
        val = _get_cell_value_dal(sheet_data, adj_row, col_idx)
        p = parse_number(val)
        if p is not None and not (p == 0 and isinstance(val, (int, float))):
            return p

    # 向右偏移
    for offset in range(1, 5):
        adj_col = col_idx + offset
        val = _get_cell_value_dal(sheet_data, row_idx, adj_col)
        p = parse_number(val)
        if p is not None and not (p == 0 and isinstance(val, (int, float))):
            return p

    return None


# =============================================================================
# DAL 模式规则执行器
# =============================================================================

def run_formula_rule_dal(rule: dict, sheet_data) -> dict:
    """DAL模式：执行 formula 类型的规则"""
    formula = rule.get('formula', {})
    num_field = formula.get('numerator', {}).get('field', '')
    num_hint = formula.get('numerator', {}).get('col_hint', '')
    den_field = formula.get('denominator', {}).get('field', '')
    den_hint = formula.get('denominator', {}).get('col_hint', '')
    result_field = formula.get('result_field', '')
    result_hint = formula.get('result_col_hint', '')
    multiplier = formula.get('multiplier', 1)

    # 调试：打印表头行内容
    print(f"\n=== [DAL Formula Rule: {rule.get('name', rule.get('id'))}] ===")
    print(f"Sheet: {sheet_data.name}, 数据行数: {len(sheet_data.rows)}")
    print(f"表头行 ({len(sheet_data.headers)} 行):")
    for i, header_row in enumerate(sheet_data.headers):
        print(f"  Row {i+1}: {header_row[:8]}")  # 只打印前8列

    # 调试：打印第一行数据的所有列（了解数据结构）
    if sheet_data.rows:
        first_row = sheet_data.rows[0]
        all_cols = {k: v for k, v in first_row.items() if v is not None}
        print(f"第一行数据前10列: {dict(list(all_cols.items())[:10])}")

    num_val = _get_indicator_value_dal(sheet_data, [num_field], num_hint)
    den_val = _get_indicator_value_dal(sheet_data, [den_field], den_hint)

    if num_val is None or den_val is None or den_val == 0:
        return {
            'status': 'fail',
            'actual_value': None,
            'expected_value': None,
            'diff': None,
            'detail': f'无法提取数据（{num_field}={num_val}, {den_field}={den_val}）'
        }

    calculated = (num_val / den_val) * multiplier

    reported = None
    if result_field:
        reported = _get_indicator_value_dal(sheet_data, [result_field], result_hint)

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


def run_sum_check_rule_dal(rule: dict, sheet_data) -> dict:
    """DAL模式：执行 sum_check 类型的规则"""
    sum_check = rule.get('sum_check', {})
    target_field = sum_check.get('target_field', '')
    target_hint = sum_check.get('target_col_hint', '')
    components = sum_check.get('components', [])
    sum_col_hint = sum_check.get('sum_col_hint', '')
    sum_start_row = sum_check.get('sum_start_row')
    sum_end_row = sum_check.get('sum_end_row')

    target_val = _get_indicator_value_dal(sheet_data, [target_field], target_hint)
    unit = rule.get('unit', '')

    # 多行求和模式
    if sum_col_hint and sum_start_row and sum_end_row:
        col_idx = _find_col_by_hint_dal(sheet_data, sum_col_hint)
        col_sum = 0.0
        cnt = 0
        for r in range(sum_start_row, sum_end_row + 1):
            v = _get_cell_value_dal(sheet_data, r, col_idx)
            p = parse_number(v)
            if p is not None:
                col_sum += p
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
    for comp in components:
        comp_field = comp.get('field', '')
        comp_hint = comp.get('col_hint', '')
        sign = comp.get('sign', 1)
        val = _get_indicator_value_dal(sheet_data, [comp_field], comp_hint)
        if val is not None:
            component_vals.append(val * sign)

    tolerance = rule.get('tolerance', 1000)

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
    else:
        return {
            'status': 'fail',
            'actual_value': None,
            'expected_value': None,
            'diff': None,
            'detail': f'无法提取目标字段 [{target_field}] 和任何分项数据'
        }


def run_periodicity_rule_dal(rule: dict, sheet_data) -> dict:
    """DAL模式：执行 periodicity 类型的跨期一致性规则"""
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
        val = _get_indicator_value_dal(sheet_data, field_keywords, hint)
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
            issues.append(f'{prev_label}->{curr_label}: {prev_val:.4f}->{curr_val:.4f} (diff={diff:.4f}{unit})')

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
