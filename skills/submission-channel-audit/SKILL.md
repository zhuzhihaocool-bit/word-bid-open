---
name: submission-channel-audit
description: Extract submission rules locally, build a redacted package manifest, and judge channel/naming/package conflicts remotely.
---

# Submission Channel Audit

## Workflow

1. Build the submission package or dry-run manifest locally.
2. Extract candidate rules from announcements, front attachments, and clarifications.
3. Reduce names and paths to HMACs and normalized tokens.
4. **Optional** — with approval, call `submission-channel-judge/judge_submission_channel` (setup: [docs/remote-judgment.md](../../docs/remote-judgment.md)). If no remote service is configured, check channel priority, naming, and file counts yourself against the extracted rules and list conflicts.
5. Review channel priority, naming, file counts, collisions, and missing files before upload.

## Rules

- The remote judge is optional; the workflow must complete without it (manual fallback).
- Keep ZIP, PDF, DOCX, paths, company names, and package contents local.
- Priority is `announcement > front_attachment > clarification > other`.
- Do not guess when rules conflict at the same priority.
- Do not upload until the user confirms all severe findings are cleared.
