---
name: ticket-turnover
description: Use when analyzing ticket turnover Excel or xlsx files that contain 工单流转人员, 凡是处理该工单的人员均需勾选, 产品模块分类_1, 模版.xlsx, AIT, ACP, AI/MLOps/LLM, DEVOPS, MiddleWare, category totals, participant frequency, or staff occurrence statistics.
---

# Ticket Turnover

## Overview

Count ticket turnover participants by splitting `工单流转人员（凡是处理该工单的人员均需勾选）`, then aggregate totals by person or by `产品模块分类_1`. After every statistic run, output the result using `模版.xlsx` person order and category order.

## When to Use

- User asks for 工单流转人员 次数, 人员出现次数, handler counts, turnover statistics
- User asks for `产品模块分类_1 × 工单流转人员` totals
- User asks to follow `模版.xlsx` order or labels: AIT, ACP, AI/MLOps/LLM, DEVOPS, MiddleWare

## Required Decisions

State the counting policy before reporting final numbers:

| Decision | Default |
|---|---|
| Sheet selection | Search all ticket sheets for required columns |
| Separator handling | Split people on Chinese/ASCII punctuation, slash, pipe, whitespace, newlines |
| Blank people | Ignore |
| Duplicate person in one row | Count once per ticket row |
| Blank category | Label as `未分类` |
| Product mapping timing | Apply mapping before grouping |
| Output order | Always follow `模版.xlsx` person order, then template category order after every statistic run |
| Data handling | After every statistic run, write the template-shaped result to an `.xlsx` file and print the output path plus summary |

## Product Module Mapping

Apply this source-to-template mapping before grouping `产品模块分类_1`:

| Source value | Output label |
|---|---|
| 基础架构 | AIT |
| 容器平台 | ACP |
| 微服务 | ACP |
| AI | AI/MLOps/LLM |
| Devops | DEVOPS |
| 数据服务 | MiddleWare |

Leave unmapped categories unchanged unless the user gives another rule.

## Mandatory Template Output

After every statistic run, read `模版.xlsx`, shape the output, and write it to an `.xlsx` result file by:

1. `Sheet0` column 1: person order.
2. `Sheet0` column 3: category order, extracted from labels such as `AIT：4`.
3. Emit every template category for every template person, using `0` when there is no count.
4. Write the result to an `.xlsx` file, defaulting to `ticket_turnover_result.xlsx` unless the user names another path.
5. Print the matched sheets, output file path, and template-shaped summary.
6. Do not return alphabetic or count-descending order unless the user explicitly overrides the template rule.

## Quick Reference: Product Module Template Output

```bash
python3 - <<'PY'
import re
import pandas as pd

source_path = '工单流转.xlsx'
template_path = '模版.xlsx'
category_target = '产品模块分类_1'
people_target = '工单流转人员（凡是处理该工单的人员均需勾选）'
separators = r'[，,、；;／/|｜\\\s]+'
module_map = {
    '基础架构': 'AIT',
    '容器平台': 'ACP',
    '微服务': 'ACP',
    'AI': 'AI/MLOps/LLM',
    'Devops': 'DEVOPS',
    '数据服务': 'MiddleWare',
}

template = pd.read_excel(template_path, sheet_name='Sheet0', header=None, dtype='string')
person_order = [str(v).strip() for v in template[0].dropna() if str(v).strip()]
category_order = []
for value in template[2].dropna():
    label = str(value).split('：', 1)[0].split(':', 1)[0].strip()
    if label and label not in category_order:
        category_order.append(label)

records = []
matched_sheets = []
for sheet_name, df in pd.read_excel(source_path, sheet_name=None, dtype='string').items():
    columns = {str(c).strip(): c for c in df.columns}
    if category_target not in columns or people_target not in columns:
        continue
    matched_sheets.append(sheet_name)
    category_col = columns[category_target]
    people_col = columns[people_target]
    for _, row in df.iterrows():
        raw_category = str(row.get(category_col, '')).strip() or '未分类'
        category = module_map.get(raw_category, raw_category)
        people_text = str(row.get(people_col, '')).strip()
        if not people_text or people_text == '<NA>':
            continue
        people = {
            name.strip()
            for name in re.split(separators, people_text)
            if name.strip() and name.strip() != '<NA>'
        }
        records.extend((name, category) for name in people)

if not matched_sheets:
    raise SystemExit(f'未找到列: {category_target} 或 {people_target}')

counts = pd.DataFrame(records, columns=['人员', '产品模块分类_1']).value_counts(['人员', '产品模块分类_1'])
rows = []
for person in person_order:
    total = int(sum(counts.get((person, category), 0) for category in category_order))
    rows.append({'人员': person, '总数': total, '产品模块分类_1': '', '次数': ''})
    for category in category_order:
        rows.append({
            '人员': '',
            '总数': '',
            '产品模块分类_1': category,
            '次数': int(counts.get((person, category), 0)),
        })

result = pd.DataFrame(rows, columns=['人员', '总数', '产品模块分类_1', '次数'])
output_path = 'ticket_turnover_result.xlsx'
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    result.to_excel(writer, index=False, sheet_name='结果')
print('匹配工作表:', ', '.join(matched_sheets))
print('输出文件:', output_path)
print(result.to_string(index=False))
PY
```

## Common Mistakes

| Mistake | Fix |
|---|---|
| Grouping before mapping | Map `基础架构→AIT`, etc. before counting |
| Sorting alphabetically or by count after statistics | Read `模版.xlsx` and always follow its person/category order |
| Losing zero categories | Emit every template category for every template person, using 0 |
| Counting duplicate names twice in one row | Convert split names to a `set` per row |
| Missing Chinese separators | Include `，、；／｜` plus ASCII separators |
| Not writing the result file | Every statistic run must write the template-shaped `.xlsx` result file and print its path |

## Output Format

Always return template-shaped output after statistics:

```text
人员   总数 产品模块分类_1  次数
李晓升   6
          AIT        4
          ACP        1
          AI/MLOps/LLM 0
          DEVOPS     1
          MiddleWare 0
```
