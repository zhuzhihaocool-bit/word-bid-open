---
name: personnel-threshold
description: Calculate certificate and social-security intersections locally and judge staffing thresholds remotely using aggregate counts only.
---

# Personnel Threshold

## Workflow

1. Call local tool `build_personnel_counts`.
2. Keep certificate files, social-security files, names, and identifiers local.
3. Review aggregate counts and combination intersections.
4. **Optional** — with approval, call `personnel-threshold/judge_personnel_threshold` (setup: [docs/remote-judgment.md](../../docs/remote-judgment.md)). If no remote service is configured, compare the aggregate counts against the tender's own threshold lines by hand and state each gap.
5. Report per-requirement surpluses and gaps.

## Rules

- The remote judge is optional; the workflow must complete without it (manual fallback).
- Never upload names, ID numbers, social-security details, or certificate images.
- Do not infer employment validity without local source evidence.
- Clearly separate certificate-only counts from certificate-and-social intersections.
