<div align="center">

<img src="public/favicon.svg" width="72" alt="SCRIBE logo" />

# SCRIBE

**Edit DOCX together, lose nothing.**

A collaborative word processor for the browser that opens `.docx` files, edits them on real pages,
and keeps the parts it can't edit instead of throwing them away.

[**Open the live app**](https://scribe-pi-indol.vercel.app) · [Compatibility](docs/compatibility.md) · [Architecture](docs/architecture.md) · [Report a problem](https://github.com/krishnashahane/Scribe/issues)

<img src="docs/screenshot.png" width="900" alt="A document open in the SCRIBE editor, with the ribbon above the page" />

</div>

## Why SCRIBE

Many editors quietly drop what they don't understand when they open a Word file. SCRIBE exports from the
**original package**: it rewrites only the parts you edited, keeps the rest, and lists anything it had to
simplify in a compatibility report. Your uploaded original is never modified.

## Features

- **Write on real pages:** styles, lists, tables, images, headers and footers, sections and columns
- **Work together:** live collaboration, sharing with roles, comments, tracked changes and version history
- **Insert:** footnotes, endnotes, tables of contents, charts, shapes, drawings, equations and symbols
- **Edit what's already there:** text boxes, SmartArt text, chart data and custom XML in imported files
- **Cite and merge:** APA, MLA and Chicago citations with a bibliography, and mail merge from CSV
- **Proofread on your device:** English grammar and style checks that send nothing to a server
- **Export:** DOCX, PDF, HTML and plain text
- **Start instantly:** no sign-in needed; edits are saved on your device first, then synced

## Quick start

You need Node.js 22 or newer.

```bash
git clone https://github.com/krishnashahane/Scribe.git
cd Scribe
npm install
npm run dev
```

Open <http://localhost:5173>. The API runs on port 8787 with an embedded database in `./data`, so there is
nothing else to set up.

To run the production build locally:

```bash
npm run build
npm start        # http://127.0.0.1:8787
```

## Configuration

Everything is optional for local use. Copy [`.env.example`](.env.example) to `.env.local`, which the local server
reads at startup. On Vercel, set the variables in the project settings. All of them are server-side only.

| Variable | Purpose |
|---|---|
| `DATABASE_URL` | PostgreSQL connection string. Unset: embedded database in `./data/pglite` |
| `SCRIBE_AI_BASE_URL` | Turns on the AI assistant. Base address of any service or local model server with a `/chat/completions` endpoint |
| `SCRIBE_AI_MODEL` | Model id to use (required with the base address) |
| `SCRIBE_AI_API_KEY` | Key for that service, if it needs one |
| `ALLOWED_ORIGINS` | Extra origins allowed to call the API. Default: same origin only |
| `PORT`, `HOST`, `SCRIBE_DB_DIR` | Local server only |

## Deploy to Vercel

The client is a static Vite build and the API is a single Vercel Function backed by Postgres.
The database schema is created on the first request.

```bash
vercel link
vercel integration add neon    # creates Postgres and sets DATABASE_URL
vercel --prod
```

## Tests

```bash
npm run lint
npm run typecheck
npm test                                # unit and integration tests
npx playwright install chromium         # once, before the browser tests
npm run test:e2e                        # browser tests against the production build
```

To also check exported files with other software, run `npm run verify:python-docx` (needs `python-docx`) or
`./scripts/verify-libreoffice.sh` (needs LibreOffice) after the tests.

## Project layout

| Path | What's there |
|---|---|
| [`src/docx`](src/docx) | DOCX reader, writer and validator |
| [`src/model`](src/model) | Document model and editor schema |
| [`src/layout`](src/layout) | Pagination |
| [`src/editor`](src/editor) | Find and replace, tracked changes, sections |
| [`src/features`](src/features), [`src/objects`](src/objects) | Citations, grammar, mail merge; charts, shapes, equations |
| [`src/collab`](src/collab) | Offline copy and live sync |
| [`src/ui`](src/ui) | React interface |
| [`server`](server), [`api`](api) | Express API and its Vercel entry point |
| [`tests`](tests) | Unit, integration and browser tests, plus sample DOCX files |

Built with React, TypeScript, Tiptap/ProseMirror, Yjs, Express and Postgres.

## Good to know

SCRIBE is careful, not magic: a few structures are simplified on import and always reported, grammar checks are
English-only, and PDF export uses the browser's print engine. The full list is in
[Known limitations](docs/compatibility.md#known-limitations).
