# -*- coding:utf-8 -*-
"""
引擎主入口：规则编排、Sheet 匹配、审计执行
"""
import json
import os
import re
import traceback
import uuid as uuid_lib
from datetime import datetime
from typing import Any, Optional

import openpyxl

from .rules import run_formula_rule, run_sum_check_rule, run_periodicity_rule
from .dal import (
    _find_sheet_by_name_keywords_dal,
    _extract_period_from_headers_dal,
    run_formula_rule_dal,
    run_sum_check_rule_dal,
    run_periodicity_rule_dal,
)


def _extract_rule_keywords(rule: dict) -> list[str]:
    """从规则配置中提取关键词，用于自动匹配 Sheet"""
    import re
    keywords = []
    name = rule.get('name', '')
    # 从名称提取，去除勾稽/校验等后缀
    for kw in name.replace('勾稽', '').replace('校验', '').split('、'):
        kw = kw.strip()
        if len(kw) >= 2 and isinstance(kw, str):
            keywords.append(kw)
    # 从 description 提取中文关键词
    desc = rule.get('description', '')
    for m in re.findall(r'[\u4e00-\u9fa5]{2,10}', desc):
        if m not in ['分项', '目标', '计算', '报告', '数值', '目标行']:
            keywords.append(m)
    # 从 formula/sum_check 的 field 提取
    if 'formula' in rule:
        for part in ['numerator', 'denominator', 'result_field']:
            v = rule['formula'].get(part, '')
            # 处理嵌套字典情况 (如 numerator: {field: ..., col_hint: ...})
            if isinstance(v, dict):
                v = v.get('field', '')
            if v and isinstance(v, str):
                keywords.append(v)
    if 'sum_check' in rule:
        target = rule['sum_check'].get('target_field', '')
        if target and isinstance(target, str):
            keywords.append(target)
        for comp in rule['sum_check'].get('components', []):
            field = comp.get('field', '')
            if field and isinstance(field, str):
                keywords.append(field)
    # 确保所有元素都是字符串
    keywords = [k for k in keywords if isinstance(k, str)]
    return list(set(keywords))


def _find_sheet_by_keywords(wb, keywords: list[str]):
    """
    根据关键词列表，在所有 sheet 中找最佳匹配。
    返回 (worksheet, score)。
    """
    best_ws = None
    best_score = 0

    for ws in wb.worksheets:
        score = 0
        sheet_name = ws.title.lower()
        for kw in keywords:
            kw_lower = kw.lower()
            # Sheet 名匹配权重最高
            if kw_lower in sheet_name:
                score += 20
            # 检查前几行表头
            for row_idx in range(1, 4):
                for col_idx in range(1, min(ws.max_column + 1, 10)):
                    cell_val = ws.cell(row_idx, col_idx).value
                    if cell_val:
                        cell_str = str(cell_val).lower().replace('\n', ' ')
                        if kw_lower in cell_str:
                            score += 3
            # 检查前几列表头
            for col_idx in range(1, 4):
                for row_idx in range(1, min(ws.max_row + 1, 10)):
                    cell_val = ws.cell(row_idx, col_idx).value
                    if cell_val:
                        cell_str = str(cell_val).lower().replace('\n', ' ')
                        if kw_lower in cell_str:
                            score += 2

        if score > best_score:
            best_score = score
            best_ws = ws

    return best_ws, best_score


def load_rules(config_path: str = None) -> list[dict]:
    """加载勾稽规则配置"""
    if config_path is None:
        return []

    if not os.path.exists(config_path):
        return []

    with open(config_path, 'r', encoding='utf-8') as f:
        rules = json.load(f)

    return [r for r in rules if r.get('enabled', True)]


def run_rule(rule: dict, excel_path: str = None, sheet_mapping: dict = None,
              file_id: str = None, data_source = None) -> dict:
    """
    对一条规则执行校验。

    支持两种模式：
    1. 传统模式（excel_path）：直接传入Excel文件路径
    2. DAL模式（data_source + file_id）：使用数据访问层

    Args:
        rule: 规则配置 dict
        excel_path: Excel 文件路径（传统模式）
        sheet_mapping: 可选，{rule_id: sheet_name} 映射。
                      如果传入，则直接使用指定 sheet，不做自动匹配。
        file_id: 档案ID（DAL模式）
        data_source: 数据源（DAL模式）
    """
    rule_id = rule.get('id', '')
    rule_type = rule.get('rule_type', '')
    rule_name = rule.get('name', '')

    # 确定使用哪种模式
    use_dal = data_source is not None and file_id is not None
    wb = None

    try:
        # DAL模式：使用数据访问层
        if use_dal:
            # 获取所有Sheet数据用于规则匹配
            all_sheets = data_source.get_all_sheets_data(file_id)
            if not all_sheets:
                return {
                    'rule_id': rule_id, 'rule_name': rule_name,
                    'sheet_name': None, 'period': None,
                    'status': 'fail', 'actual_value': None,
                    'expected_value': None, 'diff': None,
                    'diff_percent': None,
                    'detail': f'未找到任何 Sheet（档案ID: {file_id}）'
                }

            # 确定使用哪个 sheet
            target_sheet_name = None
            if sheet_mapping and rule_id in sheet_mapping:
                # 人工指定的 sheet
                target_sheet_name = sheet_mapping[rule_id]
            else:
                # 自动匹配：用内容关键词找 sheet
                keywords = _extract_rule_keywords(rule)
                target_sheet_name, match_score = _find_sheet_by_name_keywords_dal(
                    all_sheets, keywords
                )
                if target_sheet_name is None:
                    return {
                        'rule_id': rule_id, 'rule_name': rule_name,
                        'sheet_name': None, 'period': None,
                        'status': 'fail', 'actual_value': None,
                        'expected_value': None, 'diff': None,
                        'diff_percent': None,
                        'detail': f'未找到匹配的 Sheet（关键词={keywords}）'
                    }

            # 获取指定Sheet的完整数据
            sheet_data = None
            for sd in all_sheets:
                if sd.name == target_sheet_name:
                    sheet_data = sd
                    break

            if sheet_data is None:
                return {
                    'rule_id': rule_id, 'rule_name': rule_name,
                    'sheet_name': target_sheet_name, 'period': None,
                    'status': 'fail', 'actual_value': None,
                    'expected_value': None, 'diff': None,
                    'diff_percent': None,
                    'detail': f'指定的 Sheet 不存在: {target_sheet_name}'
                }

            # 提取报告期
            period = _extract_period_from_headers_dal(sheet_data.headers)

            # 使用DAL模式执行规则
            if rule_type == 'formula':
                result = run_formula_rule_dal(rule, sheet_data)
            elif rule_type == 'sum_check':
                result = run_sum_check_rule_dal(rule, sheet_data)
            elif rule_type == 'periodicity':
                result = run_periodicity_rule_dal(rule, sheet_data)
            else:
                result = {'status': 'fail', 'detail': f'未知规则类型: {rule_type}'}

            return {
                'rule_id': rule_id,
                'rule_name': rule_name,
                'sheet_name': sheet_data.name,
                'period': period or rule.get('sheet_hint', ''),
                **result
            }

        # 传统模式：直接读取Excel文件
        elif excel_path:
            wb = openpyxl.load_workbook(excel_path, data_only=True)

            # 确定使用哪个 sheet
            ws = None
            if sheet_mapping and rule_id in sheet_mapping:
                # 人工指定的 sheet，直接按名称查找
                target_sheet = sheet_mapping[rule_id]
                for ws_candidate in wb.worksheets:
                    if ws_candidate.title == target_sheet:
                        ws = ws_candidate
                        break
                if ws is None:
                    return {
                        'rule_id': rule_id, 'rule_name': rule_name,
                        'sheet_name': target_sheet, 'period': None,
                        'status': 'fail', 'actual_value': None,
                        'expected_value': None, 'diff': None,
                        'diff_percent': None,
                        'detail': f'指定的 Sheet 不存在: {target_sheet}'
                    }
            else:
                # 自动匹配：用内容关键词找 sheet
                keywords = _extract_rule_keywords(rule)
                ws, match_score = _find_sheet_by_keywords(wb, keywords)
                if ws is None:
                    return {
                        'rule_id': rule_id, 'rule_name': rule_name,
                        'sheet_name': None, 'period': None,
                        'status': 'fail', 'actual_value': None,
                        'expected_value': None, 'diff': None,
                        'diff_percent': None,
                        'detail': f'未找到匹配的 Sheet（关键词={keywords}）'
                    }

            # 提取报告期
            period = None
            for row_idx in range(1, 4):
                for col_idx in range(1, min(ws.max_column + 1, 12)):
                    cell_val = ws.cell(row_idx, col_idx).value
                    if cell_val and re.search(r'202[0-9]年\d{1,2}月\d{1,2}日', str(cell_val)):
                        period = str(cell_val)
                        break
                if period:
                    break

            if rule_type == 'formula':
                result = run_formula_rule(rule, ws)
            elif rule_type == 'sum_check':
                result = run_sum_check_rule(rule, ws)
            elif rule_type == 'periodicity':
                result = run_periodicity_rule(rule, ws)
            else:
                result = {'status': 'fail', 'detail': f'未知规则类型: {rule_type}'}

            return {
                'rule_id': rule_id,
                'rule_name': rule_name,
                'sheet_name': ws.title,
                'period': period or rule.get('sheet_hint', ''),
                **result
            }
        else:
            return {
                'rule_id': rule_id, 'rule_name': rule_name,
                'sheet_name': None, 'period': None,
                'status': 'fail', 'actual_value': None,
                'expected_value': None, 'diff': None,
                'diff_percent': None,
                'detail': '必须提供 excel_path 或 (data_source + file_id)'
            }

    except FileNotFoundError:
        return {
            'rule_id': rule_id, 'rule_name': rule_name,
            'sheet_name': None, 'period': None,
            'status': 'fail', 'actual_value': None,
            'expected_value': None, 'diff': None,
            'diff_percent': None,
            'detail': f'Excel 文件未找到: {excel_path}'
        }
    except Exception as e:
        return {
            'rule_id': rule_id, 'rule_name': rule_name,
            'sheet_name': None, 'period': None,
            'status': 'fail', 'actual_value': None,
            'expected_value': None, 'diff': None,
            'diff_percent': None,
            'detail': f'规则执行异常: {str(e)}\n{traceback.format_exc()}'
        }
    finally:
        if wb:
            wb.close()


def run_audit(file_id: str, file_name: str, excel_path: str = None,
               rule_ids: list[str] = None, sheet_mapping: dict = None,
               data_source = None, config_path: str = None) -> dict:
    """
    对一份 Excel 执行所有勾稽规则。

    支持两种模式:
    1. 传统模式(excel_path): 直接传入Excel文件路径
    2. DAL模式(data_source + file_id): 使用数据访问层

    Args:
        file_id: 档案ID
        file_name: 档案名称
        excel_path: Excel 文件路径
        rule_ids: 可选, 要执行的规则ID列表
        sheet_mapping: 可选, {rule_id: sheet_name} 映射, 用于人工指定规则对应的 Sheet
        data_source: 数据源实例(DAL模式)
        config_path: 规则配置文件路径（必填，独立库不内置默认路径）
    """
    run_uuid = str(uuid_lib.uuid4())[:8]
    started_at = datetime.now().isoformat()

    rules = load_rules(config_path)
    if rule_ids:
        rules = [r for r in rules if r['id'] in rule_ids]

    results = []
    for rule in rules:
        # 根据模式选择调用方式
        if data_source is not None:
            result = run_rule(rule, excel_path=excel_path, sheet_mapping=sheet_mapping,
                            file_id=file_id, data_source=data_source)
        else:
            result = run_rule(rule, excel_path=excel_path, sheet_mapping=sheet_mapping)
        results.append(result)

    completed_at = datetime.now().isoformat()

    pass_count = sum(1 for r in results if r['status'] == 'pass')
    warn_count = sum(1 for r in results if r['status'] == 'warn')
    fail_count = sum(1 for r in results if r['status'] == 'fail')

    return {
        'run_uuid': run_uuid,
        'file_id': file_id,
        'file_name': file_name,
        'started_at': started_at,
        'completed_at': completed_at,
        'status': 'completed',
        'total': len(results),
        'pass_count': pass_count,
        'warn_count': warn_count,
        'fail_count': fail_count,
        'results': results
    }
