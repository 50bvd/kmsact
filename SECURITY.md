# Security Policy

## Supported versions

Only the latest release receives security fixes.

| Version | Supported |
|---------|-----------|
| 4.0.x | ✅ |
| < 4.0 | ❌ please upgrade |

## Reporting a vulnerability

**Do not open a public issue.** Report it privately through
[GitHub Security Advisories](https://github.com/50bvd/kmsact/security/advisories/new).

Please include the app version, your Windows version and the steps to reproduce.
You should receive an answer within 7 days. Once a fix is released, the advisory is published
and you are credited unless you prefer otherwise.

## Good to know

- The app runs **elevated** (administrator) because Windows/Office activation
  requires it. Review what it runs (`slmgr.vbs`, `ospp.vbs`) before use.
- Releases are built by GitHub Actions and carry an Authenticode signature.
  Until a trusted certificate is configured (see `CODE_SIGNING.md`), the
  signature is **self-signed**: verify the SHA-256 published in `RELEASE_INFO.txt`
  against your download.
- The built-in update check only performs a read-only HTTPS request to the
  GitHub Releases API and never downloads or executes anything automatically —
  it just opens the release page in your browser.
