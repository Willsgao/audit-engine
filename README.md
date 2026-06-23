# audit-engine

会计勾稽规则引擎 — 从 Excel 文件读取数据，按规则执行勾稽校验，返回结构化结果。

## 功能

- **公式校验** (formula)：验证财务指标公式计算是否准确（如 ROA = 净利润/总资产）
- **合计勾稽** (sum_check)：检查合计项与分项之和是否一致
- **跨期一致性** (periodicity)：检查同一指标在不同报告期的数据连续性
- **智能 Sheet 匹配**：根据规则关键词自动定位正确的 Excel Sheet
- **DAL 模式**：支持通过数据访问层读取数据，不直接依赖 Excel 文件路径

## 安装

```bash
pip install git+https://github.com/Willsgao/audit-engine.git
```

## 快速开始

```python
from audit_engine import run_audit

result = run_audit(
    file_id="12345",
    file_name="建设银行2024年报.xlsx",
    excel_path="/path/to/excel.xlsx",
)

print(f"通过: {result['pass_count']}, 警告: {result['warn_count']}, 失败: {result['fail_count']}")
for r in result['results']:
    print(f"  [{r['status']}] {r['rule_name']}: {r['detail']}")
```

## 依赖

- Python >= 3.10
- openpyxl >= 3.1.0

## 协议

MIT
