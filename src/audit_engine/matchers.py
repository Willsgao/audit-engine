# -*- coding:utf-8 -*-
"""
匹配器：列查找、行查找、指标值提取
"""
from typing import Any, Optional

from .utils import _match_hint, _is_date_hint, _clean_header, read_cell, parse_number


def _find_period_date_col(ws, date_hint: str) -> Optional[int]:
    """
    智能查找含日期的列，处理多种 Excel 表头结构。

    关键判断逻辑（对每个候选列独立判断）：
    - Row3 无数据（None）→ 需要偏移 +1（如 P005）
    - Row3 有"年"但无"日"（如"2024年第四季度"）→ 需要偏移 +1（如 P036_2）
    - Row3 有完整日期（含"日"，如"2024年12月31日"）→ 不偏移，用 Row3 日期匹配

    策略：
    1. 在 Row1 找所有含 date_hint 的列 → candidates
    2. 对每个候选列独立检查 Row3 是否为完整日期
    3. Row3 有完整日期 → 用 Row3 日期匹配该候选列
    4. Row3 无完整日期 → 该候选列需要偏移 +1
    """
    def _has_full_date(val):
        """判断 Row3 值是否是完整的年月日日期"""
        if val is None:
            return False
        s = str(val).replace(' ', '').replace('\n', '')
        return '年' in s and '日' in s

    def _is_period_label(val):
        """判断 Row3 值是否是期间标签（只有"年"，没有"日"）"""
        if val is None:
            return False
        s = str(val).replace(' ', '').replace('\n', '')
        return '年' in s and '日' not in s

    # 1. 在 Row1 找所有匹配列
    candidates = []
    for col_idx in range(1, min(ws.max_column + 1, 20)):
        cell_val = ws.cell(1, col_idx).value
        if cell_val and _match_hint(cell_val, date_hint):
            candidates.append(col_idx)

    if not candidates:
        return None

    # 2. 对每个候选列，检查其 Row3 是否为完整日期
    for col_idx in candidates:
        row3_val = ws.cell(3, col_idx).value
        if row3_val and _has_full_date(row3_val):
            # Row3 有完整日期 → 检查是否与 hint 匹配
            if _match_hint(row3_val, date_hint):
                return col_idx  # Row3 日期精确匹配该列 → 无偏移

    # 3. 所有候选列 Row3 无完整日期 → 对每个候选列判断偏移
    for col_idx in candidates:
        row3_val = ws.cell(3, col_idx).value
        if row3_val and _is_period_label(row3_val):
            # Row3 有期间标签（有"年"无"日"）→ 偏移 +1
            return col_idx + 1
        elif row3_val is None:
            # Row3 无数据 → 偏移 +1
            return col_idx + 1

    # 4. 兜底：返回最左候选 +1
    return min(candidates) + 1


def find_col_by_hint(ws, hint: str, max_rows: int = 3) -> Optional[int]:
    """
    根据列 hint 在前几行找到匹配的列索引。
    智能处理：
    - 日期类 hint：使用 _find_period_date_col 处理列偏移
    - 标签类 hint：在前 max_rows 行模糊搜索
    """
    # 日期类 hint 使用专用方法
    if _is_date_hint(hint):
        return _find_period_date_col(ws, hint)

    # 非日期 hint：前几行模糊搜索
    for row_idx in range(1, max_rows + 1):
        for col_idx in range(1, ws.max_column + 1):
            cell_val = ws.cell(row=row_idx, column=col_idx).value
            if cell_val and _match_hint(cell_val, hint):
                return col_idx
    return None


def find_row_by_keywords(ws, keywords: list[str], start_row: int = 1) -> Optional[int]:
    """
    根据行关键词查找数据行。

    优先级策略：
    1. 精确匹配：>>段内关键词完全相等 → 最高优先级
    2. 包含匹配：关键词是单元格值的一部分 → 次优先级
    3. 数值验证：匹配行必须有数值型数据，否则跳过（排除标题行）

    从第2/3列开始找，避免误匹配期号列。
    """
    best_row = None
    best_score = 0  # 精确匹配=100, 包含=10

    for row_idx in range(start_row, ws.max_row + 1):
        has_numeric = False
        row_score = 0

        for col_idx in range(2, min(ws.max_column + 1, 10)):
            cell_val = ws.cell(row=row_idx, column=col_idx).value
            if cell_val:
                cell_str = str(cell_val)
                cell_clean = _clean_header(cell_str)
                cell_lower = cell_clean.lower()

                for kw in keywords:
                    kw_clean = kw.lower().strip()

                    # 精确匹配：kw 完全等于某个 >> 段
                    cell_parts = [p.strip() for p in cell_clean.split('>>') if p.strip()]
                    for part in cell_parts:
                        if part.lower() == kw_clean:
                            row_score = max(row_score, 100)  # 精确匹配得分 100
                            break

                    # 包含匹配：kw 是 cell_clean 的一部分
                    if kw_clean in cell_lower:
                        row_score = max(row_score, 10)  # 包含匹配得分 10

                # 检查是否有数值数据（排除标题行）
                if not isinstance(cell_val, str):
                    has_numeric = True
                else:
                    stripped = cell_val.strip().replace(',', '').replace('(', '-').replace(')', '').replace(' ', '')
                    try:
                        float(stripped)
                        has_numeric = True
                    except (ValueError, TypeError):
                        pass

        if row_score > 0:
            # 精确匹配优先于包含匹配
            if row_score > best_score:
                best_score = row_score
                best_row = row_idx

    return best_row


def get_indicator_value(ws, field_keywords: list[str], col_hint: str) -> Optional[float]:
    """
    从 sheet 中提取某指标在指定列的值。

    策略：先找行，再找列。
    - 目标行该列：优先尝试 parse_number（数字和含逗号字符串都能解析）
    - 如果解析失败，向右偏移找实际数据
    - 如果向右都找不到，尝试下一行（同列向下回退）
    """
    row_idx = find_row_by_keywords(ws, field_keywords)
    if row_idx is None:
        return None

    col_idx = find_col_by_hint(ws, col_hint)
    if col_idx is None:
        return None

    def _try_parse(ws, row, col):
        """尝试解析指定单元格数值，排除行标记列的数字0"""
        v = read_cell(ws, row, col)
        if v is None:
            return None
        p = parse_number(v)
        # 排除纯数字 0（通常是列末的行标记）
        if p is not None and p == 0 and isinstance(v, (int, float)):
            return None
        return p

    # 1. 目标行该列
    val = _try_parse(ws, row_idx, col_idx)
    if val is not None:
        return val

    # 2. 向下回退（标题行偏移，如 Row4 无数据但 Row5 有）
    for row_offset in range(1, 5):
        adj_row = row_idx + row_offset
        if adj_row <= ws.max_row:
            val = _try_parse(ws, adj_row, col_idx)
            if val is not None:
                return val

    # 3. 向右偏移（处理表头偏移情况）
    for offset in range(1, 5):
        adj = col_idx + offset
        if adj <= ws.max_column:
            val = _try_parse(ws, row_idx, adj)
            if val is not None:
                return val

    return None
