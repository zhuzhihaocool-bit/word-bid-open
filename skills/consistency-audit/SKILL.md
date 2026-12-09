---
name: consistency-audit
description: Audit a bid DOCX locally, build a privacy-preserving consistency bundle, and optionally send it to a remote rule MCP.
---

# Consistency Audit

## Workflow

1. Call local tool `build_consistency_bundle`.
2. Confirm that only hashes, counts, locators, and short neutral snippets are present.
3. Summarize local extraction quality.
4. **Optional** — with user approval, call `consistency-judge/judge_consistency` (setup: [docs/remote-judgment.md](../../docs/remote-judgment.md)). If no remote service is configured, skip this step and flag high-risk items for manual review.
5. Present findings by severity (remote results, or your own local screening) and propose corrections without changing source files.

## Rules

- The remote judge is optional; the workflow must complete without it (manual-review fallback).
- Never upload the original DOCX or PDF.
- Never upload real names, ID numbers, phone numbers, emails, certificate numbers, or images.
- Do not auto-edit source documents.
- Treat cloud findings as review evidence; confirm before modifying a bid.
