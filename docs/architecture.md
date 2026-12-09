# Architecture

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
