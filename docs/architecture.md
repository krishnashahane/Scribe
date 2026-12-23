# Architecture

[← Back to the README](../README.md)

**Document model.** The body is ProseMirror JSON with stable block ids (`nid`). Paragraph and run formatting is
stored in OOXML units (twips, half-points) so values round-trip exactly. Pages, sections, headers/footers,
comments, notes, styles and metadata live in `DocMeta`. Documents carry a schema version and pass through
`migrateDocument()` on load.

**DOCX round trip.** Import parses the package (zip-bomb, path-traversal and DOCTYPE/entity guards), resolves
styles, themes and numbering, and maps OOXML to the model. Anything SCRIBE cannot edit (text boxes, shapes, charts,
equations, SmartArt, content-control TOCs, unknown elements, unknown property children) is kept **verbatim** in
opaque nodes or `*Extra` attributes and reported in the compatibility report. Export starts from the **original
package**, replaces only the story parts SCRIBE edits (document, headers, footers, comments when changed), adds
new numbering/styles/media, and keeps every other part untouched. Every export runs through `validatePackage()`
(well-formed XML, relationships, content types, schema child order, numbering and comment references) and is
refused if it fails. Exports are always new files; the uploaded original is never modified.

**Persistence and recovery.** The live document is a Yjs CRDT. Edits are saved to IndexedDB on the device
immediately (crash/offline recovery) and synced over HTTP to the server (push on change, pull every ~1.2 s),
which appends them to Postgres and periodically compacts them. HTTP sync works on serverless hosts that don't
support WebSockets. Images and original DOCX files are stored in Postgres in chunks that fit serverless request
limits; images are served from `/api/media/<id>`. JSON snapshots are saved every 4 seconds, automatic versions every
10 minutes, named versions on demand (`⌘/Ctrl+S`).

**Security.** zod validation on every request body and route parameter; server-side sanitising of stored
content (unsafe link/image URLs and unknown node types removed); authorization on every route (owner / editor /
viewer; viewers' sync writes are refused); rate limits stored in the database (auth, guest creation, uploads, AI,
general API) so they hold across serverless instances; parameterised SQL only; strict same-origin CORS; CSRF header
check; CSP, HSTS, X-Frame-Options, X-Content-Type-Options, Referrer-Policy, COOP, Permissions-Policy; HttpOnly
SameSite=Strict Secure session cookies, replaced on every sign-in and when a guest upgrades to an account; expired
sessions, stale presence and abandoned uploads cleaned up automatically; share invitations rate-limited; scrypt password hashes with constant-time comparison; no-login guest
identities can't be signed into with a password; uploads verified by magic bytes; generic error messages with no
stack traces; no source maps in production; XML entity and zip-bomb defences in the DOCX reader.
