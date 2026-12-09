---
name: performance-selection
description: Scan local performance evidence and select the strongest combination for scoring requirements.
---

# Performance Selection

## Workflow

1. Call local tool `scan_performance_inventory`.
2. Review evidence grades, duplicate keys, excluded items, and missing types locally.
3. Minimize identifiers before cloud analysis.
4. With approval, call `perf-selector/select_performance`.
5. Explain selected items, uncovered land-use types, and evidence weaknesses.

## Rules

- Contracts, invoices, seals, and source PDFs stay local.
- Do not invent project details from filename guesses.
- Mark uncertain evidence as `unknown`.
- Require user confirmation before treating selected items as bid-ready.
