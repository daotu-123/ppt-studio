# Security

## Reporting

Do not open a public issue for a vulnerability.

Use GitHub's private vulnerability reporting:

<https://github.com/daotu-123/ppt-studio/security/advisories/new>

Include:

- affected version or commit;
- operating system and Python version;
- reproduction steps or a minimal proof of concept;
- impact: what data or execution the issue exposes.

You should get an acknowledgement within 7 days. Please do not publish details until a fix or mitigation is available.

## Scope

In scope:

- command injection or path traversal in `pptflow`;
- unsafe archive extraction or symlink handling in `pack`;
- executing untrusted content from `deck.json`, templates or source documents;
- secret leakage in logs, QA reports or delivery archives.

Out of scope:

- the visual quality of a generated deck;
- factual errors in content authored by the operator;
- vulnerabilities in PowerPoint, `python-pptx`, `ppt-director`, `ppt-effect-studio` or `ppt-master` (report those upstream);
- a machine-local `local_paths.json` that points at an unintended directory.

## Handling secrets

This project does not need credentials. Do not put tokens, cookies, private deck content or personal paths into issues, fixtures or example decks.
