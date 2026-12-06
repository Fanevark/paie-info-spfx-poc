# paie-info-spfx

## Summary

SharePoint Framework (SPFx) solution for ABC's client payroll portal. It currently ships one web part, **DocumentUpload**, that lets a signed-in client submit payroll documents (`.xlsx`, `.pdf`) directly from a SharePoint page into a document library on the same site.

This is the V1.0 proof-of-concept described in [docs/superpowers/forms-v1.md](docs/superpowers/forms-v1.md): a minimal, working slice (selection, validation, upload, basic error handling) meant to validate feasibility before the fuller feature set described there (bilingual UI, per-file progress, duplicate handling, accessibility pass, permission testing with a guest account, etc.).

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.24.1-green.svg)

## Solution

| Web part | Description |
| --- | --- |
| DocumentUpload | Drag-and-drop (or browse) submission of `.xlsx`/`.pdf` files to a document library on the current site. |

## Prerequisites

- Node.js version matching `engines` in `package.json`. `flake.nix` in this repo provides a matching Nix dev shell (`nix develop`, or `direnv allow` if using direnv) with Node, `yo`, `@microsoft/generator-sharepoint`, and `@rushstack/heft` already available.
- A SharePoint Online site to test against, with a document library to receive submissions (see Configuration below).

## Getting started

```bash
npm install
npx heft trust-dev-cert   # one-time: trust the local dev HTTPS certificate
npm run start             # builds, watches, and serves on https://localhost:4321
```

## Debugging on a SharePoint page

The SharePoint Online **hosted workbench** (`/_layouts/15/workbench.aspx`) is deprecated (retiring December 1, 2026) and has become unreliable for loading local manifests. Debug against a real modern page instead, with `npm run start` running:

```
https://<tenant>.sharepoint.com/sites/<site>/SitePages/<page>.aspx?loadSPFX=true&debugManifestsFile=https://localhost:4321/temp/build/manifests.js
```

SharePoint shows a **"Load debug scripts?"** prompt the first time you load the page this way — accept it, then edit the page and add the web part from the toolbox (search "Soumission de documents").

`.vscode/launch.json` has a ready-to-use VS Code launch configuration — update its `url` to your site/page and press F5.

### Troubleshooting

| Symptom | Cause | Fix |
| --- | --- | --- |
| Certificate warning for `localhost:4321` | Dev cert not trusted in the browser | `npx heft trust-dev-cert`; if it persists, open `https://localhost:4321/temp/build/manifests.js` directly in the same browser once and accept the warning |
| Page loads, web part never appears; Chrome/Edge console mentions local network access | Chromium 142+ blocks a public-origin page from silently fetching `localhost` | Accept the browser's **"Allow this site to access devices on your local network?"** prompt, or allow it manually in that site's permissions |
| `RequireJS Script error for ".../manifests.js"` (seen in Firefox too) | The dev server bound to the IPv6 loopback (`[::1]`) only; the browser resolved `localhost` to `127.0.0.1` and the connection was refused | Fixed via `"ipAddress": "0.0.0.0"` in `config/serve.json`, which binds the dev server to all interfaces. Restart `npm run start` after pulling this change. |
| Hosted/local workbench looks empty with no console errors | Expected — no web parts are on the canvas until you click **+** and add one | n/a |

## Configuration (property pane)

- **Target document library** — the title of the document library, on the same site as the page, that receives submitted files. Resolved at runtime by title (no hardcoded URL or library GUID); if the library can't be resolved, submission is blocked with no fallback destination. Defaults to `DocumentSubmission`, matching the ABC client site model (`docs/superpowers/forms-v1.md`); change it per site if a library uses a different title.

## What this PoC does and does not do yet

Implemented:
- Drag-and-drop or browse-to-select, multiple files at once
- Validation restricted to `.xlsx` and `.pdf`: rejected files are never added to the selection and never reach the upload call
- Upload runs under the signed-in user's own SharePoint identity (`SPHttpClient`), so the library's native **Created By** records who submitted each file
- Error banner (no redirect) on validation or upload failure; success banner on completion

Deferred to the next phase (tracked in `docs/superpowers/forms-v1.md`):
- Bilingual FR/EN UI, configurable per instance
- Per-file upload progress and retry of partial failures
- Automatic renaming of duplicate file names instead of failing
- Accessibility pass (keyboard navigation, screen reader labels)
- Permission testing with a real guest/external account; folder or per-client scoping

## Build and package for a tenant

```bash
npm run build
```

Produces `sharepoint/solution/paie-info-spfx.sppkg`. See "Publish for wider testing" below to deploy it to a site.

## Tests

```bash
npx heft test
```

## References

- [SharePoint Framework overview](https://aka.ms/spfx)
- [Debug SharePoint Framework solutions on modern SharePoint pages](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/debug-modern-pages)
- [docs/superpowers/forms-v1.md](docs/superpowers/forms-v1.md) — full product spec for DocumentUpload V1.0 and the planned V2.0 DocumentViewer
- [docs/Developper/README.md](docs/Developper/README.md) — dev environment setup notes

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**
