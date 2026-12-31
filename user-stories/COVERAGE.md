# Capability coverage

The [source review](README.md) covers 7 actions. Existing IDs carry forward. New means newly documented in this catalogue.

| Story                                           | Action                         | Access                                                                | Status  | Catalogue |
| ----------------------------------------------- | ------------------------------ | --------------------------------------------------------------------- | ------- | --------- |
| [US-SHEET-01](US-SHEET-01-read-rows.md)         | Read bounded CSV rows          | Readable input within host limits                                     | Current | Existing  |
| [US-SHEET-02](US-SHEET-02-stream-download.md)   | Stream a spreadsheet download  | Host provides authorized rows and an HTTP response or stream consumer | Current | Existing  |
| [US-SHEET-03](US-SHEET-03-preview-import.md)    | Preview an import              | A host-defined schema and permitted source                            | Current | Existing  |
| [US-SHEET-04](US-SHEET-04-read-workbook.md)     | Select and read a worksheet    | Readable XLSX bytes and the workbook driver                           | Current | Existing  |
| [US-SHEET-05](US-SHEET-05-apply-import.md)      | Apply a validated import       | Host authorizes the operation and owns the persistence transaction    | Current | New       |
| [US-SHEET-06](US-SHEET-06-generate-template.md) | Generate an import template    | Importer accepts the requested built-in format                        | Current | New       |
| [US-SHEET-07](US-SHEET-07-write-file.md)        | Write a CSV or styled workbook | Host owns the output location or stream                               | Current | New       |
