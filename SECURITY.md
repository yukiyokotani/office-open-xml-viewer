# Security Policy

## Supported versions

Security fixes generally target the latest stable release. Backports to older
releases are not guaranteed. Users are encouraged to keep the library up to
date.

## Reporting a vulnerability

Please report security vulnerabilities privately through
[GitHub Private Vulnerability Reporting](https://github.com/yukiyokotani/office-open-xml-viewer/security/advisories/new),
rather than through public issues, pull requests or discussions.

Where possible, include:

- The affected package and version.
- Steps to reproduce the vulnerability.
- A proof of concept or sample file, where applicable.
- The potential security impact.

Ordinary rendering defects and performance issues without a security impact can
be reported through public issues.

## Response

This project is maintained by an independent maintainer. Security reports are
investigated and addressed on a best-effort basis. No specific response time,
remediation deadline or service level is guaranteed.

Please allow a reasonable amount of time for investigation and remediation
before publicly disclosing a vulnerability.

## Handling untrusted documents

The library processes documents that may originate from untrusted sources.
Potential security vulnerabilities include denial of service through crafted
documents, bypasses of resource limits, unintended code execution, unexpected
network requests, information disclosure and unauthorized file access.

The library includes resource limits and other defensive measures, as described
in [Security & Privacy](README.md#security--privacy) in the README. These
measures reduce risk but do not constitute a security sandbox or guarantee safe
processing of arbitrary hostile documents.

Applications that process untrusted documents should consider the following:

- **Resource limits.** Retain the default limits unless your application
  requires otherwise. Increasing `resourceLimits`, `internalLimitScale` or
  worksheet limits may increase memory and CPU consumption. A Web Worker
  (`mode: 'worker'`) moves processing off the main thread but does not provide
  memory or process isolation. In server-side environments, consider running
  document processing in an isolated process with appropriate memory, CPU and
  execution time limits, and minimal privileges.
- **Document-derived content.** Treat text, names, link targets, error details
  and other document-derived values as untrusted input. When displaying plain
  text in the DOM, use `textContent` rather than `innerHTML`. Extracted text or
  Markdown should also be treated as untrusted input when passed to other
  systems, including AI agents, where document content may contain malicious
  instructions.
- **Hyperlinks.** The viewers' default click action opens only allowed URL
  schemes. A custom `onHyperlinkClick` handler receives the target from the
  document and replaces the default check. Use `openExternalHyperlink` or
  implement appropriate URL validation before opening document-derived links.
- **Fonts.** Configured font sources may receive font names derived from the
  document and make network requests from the user's browser. Consider the
  privacy implications of external font services when processing sensitive
  documents, and use self-hosted font sources where appropriate.
- **Encrypted files.** Successful decryption does not establish that a document
  is authentic or safe. The current decryption implementation does not verify
  the file's integrity tag. Treat decrypted content as untrusted input and do not
  rely on successful decryption as evidence of document integrity.
- **MCP server.** `ooxml-mcp-server` can read any local file accessible to its
  process unless access is restricted to
  [allowed roots](packages/mcp-server/README.md#restricting-file-access-allowed-roots).
  When exposing the server to untrusted users or agents, configure appropriate
  allowed roots and run it with the minimum filesystem permissions necessary.
