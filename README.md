# financial-knowledge-distillation

[中文文档](README.zh-CN.md)

An AI Agent Skill and **zero-dependency forensic Excel/CSV toolkit** for distilling candidate accounting rules from historical finance workbooks, policies, and period-over-period overrides — with strict evidence provenance, manual override detection, and independent replay verification.

> **Deliver evidence, not unapproved accounting policies.** Separate *what the cell calculated*, *why the business calculated it that way*, and *which periods allow it*.

## Key Capabilities

1. **Read-Only OOXML Workbook Evidence Extractor (`scripts/workbook_evidence.py`)**:
   - Pure Python stdlib (`zipfile` + DTD-blocked `xml.etree.ElementTree`) — zero external dependencies, never executes macros, never refreshes external links, and refuses >64 MiB XML parts.
   - `scan`: inventories sheets, visibility (`hidden`/`veryHidden`), features (`vba`, `external_links`, `pivot`, `query_tables`, `data_model`), defined names, and stored formulas + cache state.
   - `diff`: aligns two period snapshots by sheet + coordinate to surface **`possible_manual_override`** (formula replaced by a hardcoded literal), **`formula_changed`**, and shifted/removed formulas.
2. **Independent Replay Key Checker (`scripts/check_replay.py`)**:
   - Compares two independent CSV outputs (frozen audited baseline vs. clean-room recomputation) by composite business keys (`--key ... --measure ...`) using exact `Decimal` arithmetic.
   - Fails closed (`exit 2`) on duplicate keys, malformed rows, non-finite numbers, or comparing a file against itself (`exit 1` on any key/value mismatch).
3. **7-Stage Excel Reverse-Engineering & M1–M5 Maturity Playbook (`references/playbook.md`, `templates/workpack.md`)**:
   - Standardizes multi-period coverage, gap marking (`[待确认]`), and a worked synthetic allocation trap (`references/synthetic-allocation.md`).

## Quick Start

```bash
# 1. Scan a frozen baseline workbook safely (read-only)
python3 scripts/workbook_evidence.py scan baseline_202609.xlsx --period 202609

# 2. Detect formula changes and suspected manual overrides across periods
python3 scripts/workbook_evidence.py diff baseline_202609.xlsx next_202610.xlsx \
  --old-period 202609 --new-period 202610

# 3. Verify independent recomputation vs. audited baseline CSV by composite key
python3 scripts/check_replay.py audited.csv recomputed.csv \
  --key period --key sku --measure cost_amount

# 4. Run offline tests
python3 -m unittest discover -s tests -v
```

## Ecosystem Companions

- [`company-knowledge-to-skill`](https://github.com/ryangucheng2022-sudo/company-knowledge-to-skill) — Reconcile distilled candidate rules & build tested knowledge skills
- [`auditable-agent-pipeline`](https://github.com/ryangucheng2022-sudo/auditable-agent-pipeline) — Run productionized rules inside period-guarded, human-gated, verifiable pipelines
- [`excel-recalc-gate`](https://github.com/ryangucheng2022-sudo/excel-recalc-gate) — LibreOffice headless recalculation & Excel structural QA

## License

MIT License — see [LICENSE](LICENSE).
