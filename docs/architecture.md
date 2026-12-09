# Architecture

## Usage patterns (how the pieces fit together)

The same pipeline supports three ways of working — pick per task:

```text
[1] Human + scripts          [2] AI agent, fully offline        [3] AI agent + remote judgment
─────────────────────        ───────────────────────────        ─────────────────────────────────
run tools/l0-local/*.py      agent loads skills/*/SKILL.md      same as [2], plus:
and tools/l2-rendering/      agent calls local-mcp tools        after user approval, agent
*.py directly by hand        (build_*_bundle, scan_*)           calls judge MCPs at
results reviewed by          agent summarizes findings          /mcp/{server_key} (~0.01/call)
you                          no network needed                  findings returned by severity
```

- **Mode 1** — no AI, no network. Every script is a standalone CLI.
- **Mode 2** — an AI agent (WorkBuddy, Claude, Codex, or any host that reads
  Agent-Skills format) loads a `SKILL.md`, drives the local MCP, and produces
  the review summary. Skills encode the workflow knowledge; the agent provides
  judgment; everything stays local.
- **Mode 3** — adds optional remote rule services for machine-grade checking
  (severity-ranked findings). Without them, mode 2 still completes via manual
  review. See [remote-judgment.md](remote-judgment.md).

Skills and agents describe *how* to orchestrate; `local-mcp/` and `tools/`
do the heavy work; `schemas/` is the contract between local and remote.

## Local-first boundary

```text
DOCX / PDF / ZIP / XLSX / images
        |
        v
local Python MCP
  parse, OCR, extract, render, package
        |
        v
bounded JSON with hashes and aggregate counts
        |
        v
optional remote rule MCP
```

The local MCP may use Python and document-processing dependencies because it runs on the
user's computer. The remote side must not receive source files, paths, real names, identity
numbers, phone numbers, emails, certificate numbers, package binaries, or unredacted text.

## Remote limits

Remote rules should:

- accept JSON only;
- cap request bodies at 200 KB;
- finish within two seconds;
- avoid OCR, Office conversion, ZIP extraction, and temporary files;
- avoid Python or Node child processes;
- charge once per complete judgment request;
- refund failed judgments and deduplicate retries.

## Versioning

Breaking changes to local output require a new `schema_version` or `extractor_version`.
Remote services should reject unsupported versions instead of guessing.
