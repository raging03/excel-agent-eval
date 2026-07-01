---
name: excel-agent-eval
description: >
  Excel Agent 输出质量机器评估工作流。当用户提供两个模型的评测结果 xlsx + 附件 zip（含 agent 交付文件），
  以及可选的参考答案目录和原始附件目录时，按 A1/A2/B1/B2/B3/B4/C1/C2/D1/D2/D3/E2/F1/F2 全维度评分，
  输出与 0612-ExcelAgent评估数据.xlsx 完全对应列结构的最终评分 Excel（每模型 10 行共 20 行）。
  触发词：机评、excel评估、agent评估、评估打分、按评估方案打分。
---

# Excel Agent 评估 Skill

## 输入文件清单

运行本 skill 前，确认用户提供以下文件（路径可变）：

| 文件 | 说明 |
|---|---|
| `模型A结果.xlsx` | 评测结果表，含 query/Agent回复/Agent交付文件 等列 |
| `模型A附件.zip` | 对应模型的 artifacts 压缩包 |
| `模型B结果.xlsx` | 同上，另一个模型 |
| `模型B附件.zip` | 同上 |
| `参考答案目录/` | 含 `golden answer/*.xlsx` 和 `0605-评测集Claude Code参考交付文件/` |
| `原始附件目录/` | 原始输入文件（用于 B4 源数据对比） |
| `0612-ExcelAgent评估数据.xlsx` | 列结构参考模板（在 assets/ 中已有备份） |

## 执行流程

### Step 1：提取 case 元数据
```bash
python3 scripts/eval.py \
  --model1 <模型A结果.xlsx> --zip1 <模型A附件.zip> \
  --model2 <模型B结果.xlsx> --zip2 <模型B附件.zip> \
  --out_json eval_cases.json
```
输出 `eval_cases.json`，包含每条 case 的 query、agent_reply、artifact 结构摘要。

### Step 2：读取评分规则
阅读 `references/scoring_rules.md`，了解所有维度的评分标准和算分公式。

### Step 3：逐 case 评分（LLM 执行）

对 cases1 和 cases2 各 10 条（共 20 条），按以下逻辑评分：

**文件类型判断**
- `.xlsx`：用 `scripts/eval.py` 中的 `summarize_xlsx()` 已提供结构摘要（sheets/formulas/charts/tables/pivots/sample）
- `.html`/`.md`：已提供 text 前 4000 字
- `.bas`/`.vba`：直接读代码文本

**各维度评分要点**（详见 `references/scoring_rules.md`）：

| 维度 | 关键检查点 |
|---|---|
| A1 | 对照 query 逐条需求统计完成比例（0.0~1.0） |
| A2 | 交付文件是否存在且可用（0/1） |
| B1 | 有 golden answer → 对比数据一致性；无 golden → query+原始文件+回复自洽性 |
| B2 | 输出结构是否自解释，标题/标签/注释是否完整 |
| B3 | xlsx 输出：检查 formulas/charts/tables/pivots 数量；html/md：一次性输出判 N/A |
| B4 | 对比原始附件与输出，是否有非预期修改；全新文件判 N/A |
| C1/C2 | 从结构和视觉角度评 1-5 |
| D1 | Agent回复是否在合适时机确认关键信息；任务明确则 N/A |
| D2 | Agent回复是否说明了执行过程和完成摘要 |
| D3 | Agent回复是否用业务语言而非纯技术术语 |
| E2 | 完成任务的路径是否简洁，有无冗余步骤 |
| F1/F2 | 输入是否有异常（标红/错误值等）；有则评识别和报备质量；无则 N/A |

**评分格式**（每条 case 输出 dict）：
```python
{
  'A1': 0.7, 'A1_reason': '主要需求完成，缺少交互筛选',
  'A2': 1,   'A2_reason': '文件可打开内容有效',
  'B1': 75,  'B1_reason': '数值与原始文件一致，回复描述准确',
  'B2': 75,  'B2_reason': '表头清晰，各sheet命名合理',
  'B3': 'N/A', 'B3_reason': '一次性HTML输出，无动态计算需求',
  'B4': 100, 'B4_reason': '源数据零修改',
  'C1': 4,   'C1_reason': '结构清晰，层次分明',
  'C2': 4,   'C2_reason': '深色主题统一，视觉整洁',
  'D1': 'N/A', 'D1_reason': '任务明确无需额外确认',
  'D2': 75,  'D2_reason': '有完成摘要，步骤说明略简',
  'D3': 75,  'D3_reason': '大部分通俗，少量技术词',
  'E2': 75,  'E2_reason': '路径合理，略有冗余',
  'F1': 'N/A', 'F1_reason': '输入无异常情况',
  'F2': 'N/A', 'F2_reason': '输入无异常情况',
}
```

### Step 4：组装并写出 Excel

使用 `scripts/eval.py` 中的 `compute_scores()` 和 `write_xlsx()`：

```python
import sys; sys.path.insert(0, 'scripts')
from eval import compute_scores, write_xlsx

scored_rows = []
for case, scores in zip(all_cases, all_scores):
    computed = compute_scores({'scores': scores})
    scored_rows.append({
        'meta': {k: case[k] for k in ['seq','query','query_cn','lang','attachment',
                 'scenario','difficulty','ideal_format','anomalies','remark',
                 'has_golden','agent_reply','artifact_raw','time_cost']},
        'scores': scores,
        'computed': computed,
    })

write_xlsx(scored_rows, 'excel评估结果_YYYYMMDD.xlsx')
```

## 输出文件规范

- **文件名**：`excel评估结果_YYYYMMDD.xlsx`
- **Sheet 1 名**：`评估过程数据`
- **Sheet 2 名**：`模型对比汇总`（可选）
- **行数**：20行（模型A 10行 + 模型B 10行），首行为表头
- **总列数**：57列（前16列 meta + 花费时间，后续评分列 + 计算列）
- **精确列顺序**（1-based）：
  1. 模型, 2. 序号, 3. query, 4. query中文翻译, 5. 语种, 6. 有无附件,
  7. 能力场景, 8. 难度, 9. 理想输出形式, 10. 输入异常情况, 11. 备注,
  12. 有无参考答案, 13. Agent轨迹文件, 14. Agent回复, 15. Agent交付文件,
  16. 花费时间,
  **17. A1 要求覆盖率**, 18. 赋分理由/备注,
  19. A2 结果可用性, 20. 赋分理由/备注,
  21. B1 正确性, 22. 赋分理由/备注,
  23. B2 易懂程度, 24. 赋分理由/备注,
  25. B3 动态可维护程度, 26. 赋分理由/备注,
  27. B4 源数据完整度, 28. 赋分理由/备注,
  29. C1 清晰可读, 30. (空), 31. 赋分理由/备注,
  32. C2 样式美观, 33. 赋分理由/备注,
  34. D1 主动确认, 35. 赋分理由/备注,
  36. D2 进度同步, 37. 赋分理由/备注,
  38. D3 措辞通俗度, 39. 赋分理由/备注,
  40. E2 路径从简, 41. 赋分理由/备注,
  42. F1 异常情况识别, 43. 赋分理由/备注,
  44. F2 异常情况报备, 45. 赋分理由/备注,
  46. 工具调用信息,
  47. A系数, 48. B得分, 49. C得分, 50. D得分, 51. E得分, 52. F得分,
  53. B-F综合分, 54. 总分, 55. 可用, 56. 优质, 57. 耗时
- **A系数/各得分/总分**：由 `compute_scores()` 自动计算
- **参考案例**：`assets/excel评估结果_案例_20260701.xlsx`（k2.6 + glm5.1 各10行实际评分）

## 常见判断规则

1. **理想输出为 HTML 交互看板**：B3 通常 N/A；B4 通常 N/A（原始数据嵌入 HTML）
2. **理想输出为表格文件**：B3 必须检查公式数量；B4 对比源文件
3. **无参考答案**：B1 基于 query + 原始文件 + agent 回复三方自洽性评分，不得默认低分
4. **交付了 .bas/.vba 而非 .xlsx**：B3=N/A，B4=N/A，A2 仍可为 1（代码有效）
5. **F1/F2**：仅当 `anomalies` 字段非空时评分，否则填 N/A

## 理由字段要求

- 每条理由 **20-60 字**，中文
- 必须引用**具体证据**：sheet 名、单元格、数值、字段名等
- 不得机械重复评分标准文字
