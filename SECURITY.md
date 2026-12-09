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
- The only public service endpoints referenced in this repo are the documented
  remote judgment services in `docs/remote-judgment.md` and their client-config
  example. Private/internal endpoints must never be committed.

## Supported versions

Security fixes target the latest released minor version.
