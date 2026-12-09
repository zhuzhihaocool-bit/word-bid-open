# Security Policy

## Reporting

Report vulnerabilities privately to the repository maintainers. Do not include
customer data, identity documents, credentials, or exploit payloads containing
real personal information in a public issue.

## Security boundaries

- Source documents are untrusted input.
- Local parsers must avoid executing macros or embedded programs.
- Remote services must receive only bounded, versioned JSON.
- Credentials must never be written into skills, agents, examples, or logs.
- Logs must not contain raw documents, full names, identity numbers, or keys.

## Supported versions

Security fixes target the latest released minor version.
