---
name: personnel-threshold
description: Calculate certificate and social-security intersections locally and judge staffing thresholds remotely using aggregate counts only.
---

# Personnel Threshold

## Workflow

1. Call local tool `build_personnel_counts`.
2. Keep certificate files, social-security files, names, and identifiers local.
3. Review aggregate counts and combination intersections.
4. With approval, call `personnel-threshold/judge_personnel_threshold`.
5. Report per-requirement surpluses and gaps.

## Rules

- Never upload names, ID numbers, social-security details, or certificate images.
- Do not infer employment validity without local source evidence.
- Clearly separate certificate-only counts from certificate-and-social intersections.
