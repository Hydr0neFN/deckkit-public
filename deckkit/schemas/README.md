# Vendored ECMA-376 schemas (used by `deck check --xsd`)

Files: `pml.xsd`, `dml-main.xsd`, `dml-chart.xsd`, `dml-chartDrawing.xsd`, `dml-diagram.xsd`,
`dml-picture.xsd`, `dml-lockedCanvas.xsd`, `shared-commonSimpleTypes.xsd`,
`shared-relationshipReference.xsd` — the PresentationML / DrawingML / shared-types subset that
`pml.xsd` imports, byte-for-byte as shipped (not edited).

- Standard: ECMA-376, 5th edition (December 2016), Office Open XML File Formats,
  **Transitional** schemas.
- Source: Ecma International, https://ecma-international.org/publications-and-standards/standards/ecma-376/
  -> "Part 4: Transitional Migration Features" download
  https://ecma-international.org/wp-content/uploads/ECMA-376-4_5th_edition_december_2016.zip
  -> `OfficeOpenXML-XMLSchema-Transitional.zip`. Fetched 2026-10-21.
- Licence: copyright Ecma International, distributed by Ecma at no charge as part of the ECMA-376
  standard (see the Ecma page above for its copyright and patent policy). They are NOT taken from
  any other project (in particular not from the Anthropic pptx skill, whose licence is proprietary).
- Not vendored (not needed for slides/layouts/masters): sml, wml, vml-*, shared-math,
  shared-bibliography, dml-spreadsheetDrawing, dml-wordprocessingDrawing, ...

Extension namespaces (p14, p15, a14, ...) have no schema here; `deckkit/check.py` drops them
before validating.

Packaging: `pyproject.toml` `package-data` must list `schemas/*` for non-editable installs.
