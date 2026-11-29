# GH #463 U1a fixtures -- the REAL DS render of the U0b capture documents (2026-11-24)

Derived from the dispatcher's LIVE capture (nine disposable documents, `docx-gh463-u0b-object-capture.live.cjs`, production DS ROUTE_II render). Per document:

- `document.xml`, `document.xml.rels`, `parts.txt`: the SAVED package's body, relationships and part names (the `native` document carries the engine's OWN shape and chart from the product writes).
- `render.json`: per page the pdfinfo frame and the pdftotext word count, plus the `docx_rendered_objects` pairing result (`pageIndex`, `pictures`, `drawings`, `unpairedRenderImages`) of the SAME render.
- `p<N>.svg`: `pdftocairo -svg -f N -l N render.pdf` of each page, with ONLY the base64 image payloads replaced by `STRIPPED` (the structure -- defs, clip paths, patterns, uses, rects, glyphs -- is byte-for-byte the poppler output).

The render PDFs themselves are not committed (binary, not allowlisted).
