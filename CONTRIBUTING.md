# Contributing

## Before submitting

- Use synthetic or irreversibly sanitized examples only.
- Remove names, ID numbers, phone numbers, email addresses, certificate numbers, company data, project data, and local file paths.
- Do not include credentials, private endpoints, deployment manifests, or proprietary rule implementations.
- Add tests for new parsers and MCP tools.
- Keep compute-heavy document operations on the local side.

## Pull requests

Describe:

1. The user problem.
2. Whether the change runs locally or remotely.
3. Input/output schema changes.
4. Privacy and performance impact.
5. New third-party dependencies and their licenses.

## Commit hygiene

Do not commit generated build artifacts, virtual environments, caches, customer documents, or secrets.
