# Security Policy

## Supported versions

| Version | Supported |
| --- | --- |
| 0.0.x | Yes |

Security fixes are released on the latest `0.0.x` version only.

## Reporting a vulnerability

Please report security issues privately through the repository's **Security → Report a vulnerability** form rather than opening a public issue. Include the plugin version, the DeepSeek Harness version, reproduction steps and the impact you observed.

You can expect an acknowledgement within three working days and a status update within ten working days. Please allow time for a fix and a release before disclosing the issue publicly.

## Security model

This plugin runs inside DeepSeek Harness and reads local session data, so its attack surface is deliberately narrow.

### Data access

- Reads session logs, workspace metadata and archive state from the host data directory (`~/.dsh` by default) using read-only file operations.
- Writes only three things: the exported file at the destination the user selects, a summary cache at `~/.dsh/cache/dsh-data-export/sessions.json`, and UI preferences in the browser's `localStorage` and IndexedDB.
- Never reads credentials, tokens or environment files.

### Local endpoint

- The HTTP endpoint binds to `127.0.0.1` only and rejects requests whose `Origin` header identifies a different host, preventing cross-site access from other pages.
- Requests are limited to the export and session-listing routes; there is no arbitrary file read or write route.
- Export payloads are validated for format, date syntax, sheet identifiers and field layout before use, and paths are derived from the host session index rather than from client input.

### Network

- No outbound network requests. Session content, prompts and costs are never transmitted anywhere.
- The plugin does not load remote scripts, styles or fonts.

### File writes

- Export destinations come from the system save dialog or, when unavailable, the browser download folder. The plugin does not choose paths on its own.
- A failed write aborts the partial file before falling back to a download, so no truncated file is left at the destination.

## Dependencies

The plugin ships without runtime npm dependencies; it uses only Node.js built-ins and an in-tree xlsx writer. The bundled zstd decompressor is documented in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
