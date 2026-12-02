# GridCraft × WordCraft collaboration add-ins

Office task-pane add-ins for the GridCraft (spreadsheet) and WordCraft (document) apps.

**Monorepo by design:** both hosts use the *same* add-in code — one task pane, one transport/protocol
client, one Office.js bridge — differing only in the manifest (`Workbook` vs `Document`) and the
document calls (`Excel.run` vs `Word.run`). Keeping them together prevents the two copies from
drifting, which is exactly what the upstream add-in work exists to avoid.

## Layout

```
addins/
  collab/        task pane, session client, coauthoring writers, tests, docs
  template/      minimal manifest + pane skeleton for new add-ins
```

## Add-ins here

- `collab` — joins a document session, shows presence, shares the selection, applies remote edits.
  Two manifests: `manifest.excel.xml` (Workbook) and `manifest.word.xml` (Document).
  - Embedded (pane inside Excel/Word Online): Office.js edits coauthor natively.
  - Host (pane inside GridCraft/WordCraft): `src/coauth.js` speaks the host's coauthoring endpoint;
    `src/wac-coauth.js` implements the browser-companion path with a captured request template.
  - Captured live protocols: `docs/coauthoring.md` (Excel `SetRichTextCell`) and
    `docs/coauthoring-word.md` (Word `PutChanges` revision manifest).

## Run

```
cd addins/collab
npm test           # 27 node tests, no dependencies
node dev-relay.mjs --port 8787
# serve the folder over https (see the protocol repo's https-host) and point an Office host at
# the manifest's SourceLocation
```

## Related

- Protocol/specification and captures: https://github.com/lallolapalooza/m365-collaboration-protocol
- Improvements proposed upstream: storytold/gridcraft#4984, storytold/wordcraft#8297
