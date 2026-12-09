---
name: consistency-audit
description: Audit a bid DOCX locally, build a privacy-preserving consistency bundle, and optionally send it to a remote rule MCP.
---

# Consistency Audit

## Workflow

1. Call local tool `build_consistency_bundle`.
2. Confirm that only hashes, counts, locators, and short neutral snippets are present.
3. Summarize local extraction quality.
4. With user approval, call `consistency-judge/judge_consistency`.
5. Present findings by severity and propose corrections without changing source files.

## Rules

- Never upload the original DOCX or PDF.
- Never upload real names, ID numbers, phone numbers, emails, certificate numbers, or images.
- Do not auto-edit source documents.
- Treat cloud findings as review evidence; confirm before modifying a bid.
