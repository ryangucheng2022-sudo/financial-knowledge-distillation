# financial-knowledge-distillation

[English](README.md)

面向 AI Agent 的**历史财务底稿知识蒸馏技能包与零依赖取证工具链**：从历史成本/费用 Excel 底稿、制度文本与跨期手调记录中提取带溯源的候选规则、定位跨月人工覆盖硬编码、并用独立重算结果按键盲对账验证。

> **交付对象是证据，不是未经批准的新会计政策。** 严格区分「格子算了什么」「业务为什么这样算」「哪些期间允许这样算」。

## 核心工具与方法

1. **纯标准库 OOXML 底稿静默取证器（`scripts/workbook_evidence.py`）**：
   - 不依赖 Excel / `openpyxl`，禁用 DTD 解析、不运行宏、不刷新外链、限制单 XML 体积，全程只读原件。
   - `scan`：盘点隐藏/可见 Sheet、VBA/外链/透视表/Power Query 特征、自定义名称及公式与缓存状态。
   - `diff`：对比相邻期间同表坐标，自动标出 **疑似人工覆盖（`possible_manual_override`，公式变常量）** 与公式变更（`formula_changed`）。
2. **独立回测逐键核对器（`scripts/check_replay.py`）**：
   - 用精确 `Decimal` 逐键核对「已审核基线 CSV」与「纯净重算 CSV」（`--key ... --measure ...`）。
   - 对重复主键、缺列、非有限数及同文件自比直接退出码 `2`（`BLOCK`），发现差异退出码 `1`。
3. **七阶段逆向手册与 M1–M5 成熟度评估（`references/`、`templates/workpack.md`）**：
   - 配套合成反例演练（`references/synthetic-allocation.md`），防止把 `IFERROR(...,0)` 误读为合法免分摊规则。

## 快速使用

```bash
# 1. 只读扫描基线底稿结构与公式
python3 scripts/workbook_evidence.py scan baseline_202609.xlsx --period 202609

# 2. 跨期对比，找出公式变常量（疑似人工覆盖）与公式变动
python3 scripts/workbook_evidence.py diff baseline_202609.xlsx next_202610.xlsx \
  --old-period 202609 --new-period 202610

# 3. 独立重算 CSV 与审核基线按复合主键核对
python3 scripts/check_replay.py audited.csv recomputed.csv \
  --key period --key sku --measure cost_amount

# 4. 运行离线单元测试
python3 -m unittest discover -s tests -v
```

## 开源协议

MIT License，详见 [LICENSE](LICENSE)。
