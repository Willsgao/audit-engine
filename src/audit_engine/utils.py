# -*- coding:utf-8 -*-
"""
工具函数：数值解析、模糊匹配、表头清理、单元格读取等
"""
import re
from typing import Any, Optional


def parse_number(val: Any) -> Optional[float]:
    """将字符串/数字转为 float，处理千分位逗号和括号负数"""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or s == '-' or s == '—':
        return None
    if s.startswith('(') and s.endswith(')'):
        s = '-' + s[1:-1]
    s = s.replace(',', '')
    s = s.replace('%', '')
    try:
        return float(s)
    except (ValueError, TypeError):
        return None


def fuzzy_match(text: str, keywords: list[str]) -> bool:
    """判断文本是否包含任意一个关键词（模糊匹配）"""
    if not text or not keywords:
        return False
    text_lower = text.lower()
    for kw in keywords:
        if kw.lower() in text_lower:
            return True
    return False


def _clean_header(val: str) -> str:
    """清理表头：移除 a>>/b>> 等前缀和多余空白"""
    if not val:
        return ''
    # 移除前缀 a>> b>> c>> d>>
    s = re.sub(r'^[a-d]>>', '', str(val), flags=re.IGNORECASE)
    # 移除多余空白
    s = re.sub(r'\s+', '', s)
    return s


def _match_hint(cell_val: Any, hint: str) -> bool:
    """判断单元格值是否匹配 hint"""
    if not cell_val or not hint:
        return False
    cell_str = str(cell_val)
    hint_lower = hint.lower().replace(' ', '')
    cell_clean = cell_str.lower().replace(' ', '').replace('\n', '').replace('\r', '')
    # 移除 a>> b>> 等前缀后比对
    cell_clean = _clean_header(cell_clean)
    hint_clean = _clean_header(hint_lower)
    return hint_clean in cell_clean or cell_clean in hint_clean


def find_sheet_by_hint(wb, sheet_hint: str):
    """根据 sheet_hint 找到匹配的 sheet"""
    for ws in wb.worksheets:
        if sheet_hint.lower() in ws.title.lower():
            return ws
    return None


def read_cell(ws, row_idx: int, col_idx: int):
    """安全读取单元格"""
    try:
        return ws.cell(row=row_idx, column=col_idx).value
    except Exception:
        return None


def _normalize_date_str(s: str) -> str:
    """标准化日期字符串以便比对（提取纯日期部分）"""
    if not s:
        return ''
    s = str(s)
    # 移除所有 a>>/b>>/c>>/d>> 前缀和中间的分隔符
    s = re.sub(r'[a-z]>>', '', s, flags=re.IGNORECASE)
    # 移除多余空白
    s = re.sub(r'\s+', '', s)
    # 标准化格式：年.月.日 → 年月日
    s = s.replace('年', '').replace('月', '').replace('日', '')
    s = s.replace('.', '').replace('/', '')
    return s


def _is_date_hint(hint: str) -> bool:
    """判断 hint 是否是日期类"""
    return bool(re.search(r'202\d|20\d{2}|年月|季度|期间', hint))
