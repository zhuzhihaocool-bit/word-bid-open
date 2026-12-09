# Word Bid Open

**English** | [简体中文](README.zh-CN.md)

Open-source local tools, MCP servers, skills, and agent workflows for bid-document review and delivery.

## Scope

This repository is for reusable local capabilities:

- DOCX, PDF, XLSX, OCR, and image processing tools that run on the user's computer.
- Local MCP tools that extract structured, privacy-preserving JSON.
- Full skill packages (`bid-document`, `bid-personnel`) distilled from real bid-production work, plus lightweight workflow skills that coordinate local extraction with optional remote judgment.
- Agent expert workflows and prompts.
- Versioned JSON schemas for exchanging structured bid-review data.
- Sanitized templates and examples.

## Explicitly out of scope

- Customer bid documents, certificates, identity documents, invoices, contracts, or archive databases.
- Production credentials, cloud deployment files, billing ledgers, or private rule implementations.
- Server-side OCR, document conversion, Word COM automation, image handling, or template rendering.
- Any data upload that is not initiated and reviewed by the user.

## Architecture

```text
local document
  -> local MCP extraction
  -> user-controlled structured JSON
  -> optional remote rule service
  -> findings returned to the user
```

The local side performs compute-heavy and privacy-sensitive work. Remote services should only receive bounded JSON needed for rule evaluation.

## Implemented local MCP tools

Extraction/judgment bundle tools:

- `build_consistency_bundle`
- `scan_performance_inventory`
- `build_personnel_counts`
- `build_p2p_review_bundle`
- `build_submission_rule_bundle`

Standalone document/PDF tools (see `tools/l0-local/`):

- `extract_pdf_pages` — split a source PDF by page ranges
- `check_tax_amount` — sum tax lines from a tax-certificate PDF and cross-check the declared total
- 22 more: PDF extract/clean/merge, docx validation, certificate OCR checks, table layout fixes, pagination, and so on

The optional remote services are examples of lightweight JSON-only judgment:

- consistency
- performance combination selection
- personnel threshold
- point-to-point response audit
- submission channel and package audit

## How the pieces fit together

Three ways to work with this repo — same pipeline, pick per task:

| Mode | What you use | Network | Best for |
|---|---|---|---|
| **1. Human + scripts** | run `tools/` scripts by hand | none | one-off fixes, no AI at hand |
| **2. AI agent, fully offline** | agent loads a `SKILL.md`, drives `local-mcp/` | none | regular bid review with an AI assistant |
| **3. AI agent + remote judgment** | mode 2 + optional `judge` MCPs | optional, pay-per-call | machine-grade severity-ranked checking |

Skills describe *how* to orchestrate, the agent provides judgment, local tools
do the heavy work, and `schemas/` is the local↔remote contract. Mode 2 is fully
functional without any account; remote judgment in mode 3 is always optional.

Details: [docs/architecture.md](docs/architecture.md) ·
remote setup: [docs/remote-judgment.md](docs/remote-judgment.md)

## Roadmap

- [ ] Single-file CLI entry (`bidtool <subcommand>`) wrapping the L0/L2 scripts for humans and agents
- [ ] One-command install of skill packages into agent hosts that read the Agent-Skills format
- [ ] Packaged local MCP distribution (single executable / pip package)
- [ ] More sanitized templates and synthetic examples
- [ ] Unit tests and CI for the top-risk tools (docx surgery, PDF slicing)

## Remote judgment services (optional, pay-per-call)

The five workflow skills under `skills/` can optionally send locally-extracted,
privacy-preserving JSON bundles to lightweight remote rule services —
consistency, performance combination selection, personnel thresholds,
P2P response, submission channel — at about ¥0.01 per successful call.

**The repo is fully usable without them.** Every local tool works offline, and
each workflow falls back to manual review when no remote service is configured.
The remote side only accepts bounded JSON; no files, no OCR, no uploads of
source documents.

- Setup guide (register → create key → top up → paste config):
  [docs/remote-judgment.md](docs/remote-judgment.md)
- Ready-made client config:
  [examples/client-configs/remote-judgment.mcp.json](examples/client-configs/remote-judgment.mcp.json)

## Repository layout

```text
local-mcp/             Local MCP server and packaging
tools/l0-local/        Local collection and extraction tools (24 scripts)
tools/l2-rendering/    Local document-delivery and rendering tools (16 scripts)
tools/shared/          Shared utilities
skills/                Skill packages
  bid-document/          Full bid-document production skill (docs + scripts + templates)
  bid-personnel/         Full personnel qualification skill
  <workflow>/            Lightweight workflow skills (consistency, personnel, ...)
agents/                Agent expert workflows and prompts
schemas/               Versioned JSON contracts
examples/sanitized/    Fully anonymized examples
examples/client-configs/ Client configuration patterns
templates/sanitized/   Sanitized, redistributable templates
tests/                 Unit and integration tests
docs/                  Architecture and contribution documentation
```

## Company identity configuration

Scripts that produce bidder-facing documents (envelopes, letters, submission
packages) read company identity from `skills/bid-document/assets/company.json`.
The committed file contains **placeholder values only** (`某某评估…`,
masked phone/tax/account numbers). Replace every field with your own company's
real information locally — and never commit the real values.

## Safety rules

- Never commit real customer or company documents.
- Never commit credentials, API keys, tokens, identity data, or private endpoints.
- Treat DOCX/PDF files, macros, embedded objects, and external links as untrusted input.
- Do not silently upload source documents or extracted personal data.
- New examples must be synthetic or irreversibly sanitized.

## License

Apache License 2.0. See [LICENSE](LICENSE) and [NOTICE](NOTICE).
