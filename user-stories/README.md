# User story catalogue

Reviewed source: `main` (after package v0.1.1).

## Index

| Story       | Action                                                                                                             | Spec                                                                                                                                                                |
| ----------- | ------------------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| US-SHEET-01 | Stream bounded RFC 4180 CSV rows, encodings, empty rows, batches and custom header rows                            | [reader.spec.ts](../tests/reader.spec.ts)                                                                                                                           |
| US-SHEET-02 | Stream pull-driven CSV downloads, headerless exports and async-disposable writers                                  | [writer.spec.ts](../tests/writer.spec.ts)                                                                                                                           |
| US-SHEET-03 | Preview, validate and atomically apply declarative CSV imports                                                     | [importer.spec.ts](../tests/importer.spec.ts)                                                                                                                       |
| US-SHEET-04 | Read, write (dates, column widths, freeze panes and bounded styles), template and import bounded `.xlsx` workbooks | [xlsx_reader.spec.ts](../tests/xlsx_reader.spec.ts), [xlsx_writer.spec.ts](../tests/xlsx_writer.spec.ts), [import_formats.spec.ts](../tests/import_formats.spec.ts) |
