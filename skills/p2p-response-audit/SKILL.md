---
name: p2p-response-audit
description: Prepare a point-to-point response table locally and audit structural response risks via a remote rule MCP.
---

# P2P Response Audit

## Workflow

1. Use a local CLI or `build_p2p_review_bundle` to inspect the response table.
2. Verify required columns, row counts, and group rows locally.
3. Confirm that response text is reduced to `empty`, `boilerplate`, `substantive`, or `negative`.
4. **Optional** — with approval, call `p2p-response-judge/judge_p2p_response` (setup: [docs/remote-judgment.md](../../docs/remote-judgment.md)). If no remote service is configured, walk the row-level classification yourself against the Common Failures below and list suspect rows.
5. Return row-level findings and corrective actions.

## Common Failures

- Empty response cells.
- Only writing “符合/满足” when attachments or seals are required.
- Negative content marked as “无偏离”.
- Missing groups, duplicate numbering, or row-count drift.

## Rules

- The remote judge is optional; the workflow must complete without it (manual fallback).
- Never upload the DOCX.
- Do not send complete tender requirements or bid responses by default.
- Do not modify the document unless the user explicitly requests it.
