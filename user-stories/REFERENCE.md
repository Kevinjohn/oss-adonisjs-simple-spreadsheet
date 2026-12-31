# Roles and shared rules

Current means available under the stated conditions. Operator covers setup and maintenance. These labels describe availability. Test links identify supporting scenarios.

The host authorizes uploads, access to exported records and all writes. An application developer chooses input bounds and format policy. The [public exports](../index.ts), [types](../src/types.ts) and [design decisions](../DECISIONS.md) define the shared contract.

## Sources and bounds

For repeat reads use a string, buffer, file path via `fromFile`, or uploaded file with a usable `tmpPath`. `fromStream` is single-pass. Reopen or retain the bytes for a second pass. CSV defaults to comma and strict UTF-8. Choose a single-character `delimiter` or supported `encoding` for other files. Workbook XML is UTF-8.

[Limits](../src/csv_parser.ts) default to 2 MiB input, 10,000 data rows and 64 columns. Workbooks also default to 20 MiB uncompressed, a compression ratio of 100, 256 archive entries and 100,000 shared strings. The compressed workbook is buffered. The reader limits decompressed data during parsing. Preambles are capped at the larger of 1,000 and `maxRows`. Preserved empty rows count towards the row budget.

## Formula policy

The reader defaults to `allow`, the importer to `reject` and the writer to `escape`. Choose deliberately. Checks precede value trimming. The reader uses a stored workbook result for an allowed formula and never calculates it. [Formula helpers](../src/formula_protection.ts) expose prefix detection, escaping and policy application. Raw records and `parseCsvText` are lower-level parsing interfaces. Apply host policy before using their values.

## Writer settings

CSV uses a comma, a leading UTF-8 byte order mark (`bom: true`) and CRLF by default. Change `delimiter`, `bom` or `lineEnding` (LF or CRLF). `formatCsvCell` and `formatCsvRow` format individual values and rows. The [writer](../src/csv_writer.ts) accepts arrays in positional order or records projected onto header keys. Inferred headers use the first accepted record. `noHeaderRow` suppresses output of header names while retaining record order. Workbook-only sheet and style settings are rejected by CSV.
