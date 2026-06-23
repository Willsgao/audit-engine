# -*- coding:utf-8 -*-
"""
会计勾稽规则引擎

从 Excel 文件读取数据，按规则执行勾稽校验，返回结构化结果。
不依赖数据库，直接读 Excel 文件。

支持两种数据源模式：
1. 传统模式：传入 excel_path，直接读取文件
2. DAL模式：传入 data_source 和 file_id，使用数据访问层
"""

from .engine import run_audit, run_rule, load_rules
from .rules import run_formula_rule, run_sum_check_rule, run_periodicity_rule
from .utils import parse_number, fuzzy_match
from .matchers import find_col_by_hint, find_row_by_keywords, get_indicator_value
from .dal import (
    run_formula_rule_dal,
    run_sum_check_rule_dal,
    run_periodicity_rule_dal,
)

__all__ = [
    "run_audit",
    "run_rule",
    "load_rules",
    "run_formula_rule",
    "run_sum_check_rule",
    "run_periodicity_rule",
    "parse_number",
    "fuzzy_match",
    "find_col_by_hint",
    "find_row_by_keywords",
    "get_indicator_value",
    "run_formula_rule_dal",
    "run_sum_check_rule_dal",
    "run_periodicity_rule_dal",
]
__version__ = "0.1.0"
