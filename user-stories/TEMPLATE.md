# Story format

A story records one meaningful user action and why it matters. Use actual permission roles,
visible control names and current form fields. Keep implementation contracts in the repository's
authoritative decision record, instructions in guides and runnable scenarios in the test suite.

Create stories beside this template. Copy the example below, change its ID and links, and
replace the example with the actual action. Keep the maintenance guidance in TEMPLATE.md.
Omit Coverage when no useful test link exists. For forms, record each visible label, control,
required state, default, limits and conditional behaviour in a field table. For library and
operator actions, describe inputs, defaults, controls and results as in the example.

## Story example

````markdown
# US-SHEET-01 — Read bounded CSV rows

As an application developer, I want to map incoming records to headers so that I can process large inputs in batches.

**Status:** Current
**Access:** Readable input within host limits
**Entry:** `SimpleSpreadsheetReader.from(source, options)` or a source-specific factory
**Documentation:** [Guide](../docs/guide/getting-started.md#streaming-reads)
**Source:** [reader.ts](../src/reader.ts)
**Coverage:** [reader.spec.ts](../tests/reader.spec.ts)

## Acceptance criteria

- Select [source and limits](REFERENCE.md#sources-and-bounds). By default the first nonblank record supplies names. `headerOnRow(n)` selects a one-based physical header. A missing or blank selected row fails. Do not combine with `noHeaderRow()`.
- `useHeaders(names)` replaces names but still skips a file header unless headerless. `skipHeaderRow()` discards it. Headerless rows without custom names have zero-based string keys. `normalizeHeaders()` or `formatHeadersUsing(formatter)` changes names. Duplicate custom names fail.
- Inspect effective names with `getHeaders()` or file names with `getOriginalHeaders()`. Avoid a second pass on streams. Use `preserveEmptyRows()` to include blanks.
- `skip(count)` and `take(count)` select data rows. `rows()` yields `rowNumber` and `data`. [Formula handling](REFERENCE.md#formula-policy) precedes optional `trimValues()` and `mapValues((value, header) => ...)`. `chunks(size)` groups rows and `toArray()` collects them. Malformed input, extra nonempty cells or exceeded limits stop iteration.

## User flow

```mermaid
flowchart TD
    A["Choose the file and column rules"] --> B["Read headers or use positional columns"]
    B -->|Missing required header row| C["Correct the layout and reopen the source"]
    B -->|Ready| D["Read records or batches"]
    D -->|Invalid data or limit reached| C
    D -->|Complete| E["Use the mapped rows"]
```

## Code flow

```mermaid
flowchart TD
    A["SimpleSpreadsheetReader.rows prepares #read and resolves custom headers"] --> B["csvDriver.read streams parseCsvChunks"]
    B -->|Malformed or over limit| C["Stop iteration with error"]
    B -->|Header expected| D["Read or skip the selected header"]
    B -->|noHeaderRow| E
    D -->|Invalid| C
    D --> E["Apply skip and take, then check row width"]
    E -->|Extra populated columns| C
    E --> F["Use names or positional keys, then readCell, optional trim and mapper"]
    F -->|Rejected| C
    F -->|Accepted| G["Yield rowNumber and data"]
```

**Code references:** [reader.ts](../src/reader.ts), [source.ts](../src/source.ts), [csv_driver.ts](../src/csv_driver.ts), [csv_parser.ts](../src/csv_parser.ts), [formula_protection.ts](../src/formula_protection.ts)
````

## Actions without input fields

Replace the field table with a short list of controls and their visible results. Do not create
empty or artificial field rows. For example, the result of a command can be described as follows.

```markdown
## Acceptance criteria

- Report the result and explain what the caller can do if the operation fails.
```

Use the actual control and behavior in the product. Include confirmation controls and relevant
cancellation or failure results when they affect the action. Keep both diagrams in these stories.

## Writing and maintenance rules

- Use one story per meaningful outcome. An inseparable set of controls may share a story;
  independently useful actions deserve their own. Create and edit are distinct actions.
  Keep inputs, decisions and recovery focused on that one action; do not create stories for its
  internal guards, helpers or technical variants.
  When splitting, preserve the original ID/path for one outcome and give the other the next unused
  ID; update catalogue references and counts together.
- Include every relevant field, including conditional and read-only fields. Record exact labels,
  required/optional state, defaults, limits, available options and dependent choices. For dynamic
  choices, describe their source and filtering rules rather than listing transient data.
- Edit forms include current-value prefills. API/library/CLI actions document real argument names,
  required values, omission/null defaults, flag/prompt behavior and limits. Verify what callbacks
  receive before assigning host policy to them.
- Move repeated or lengthy field lists, technical schemas and protocol details to one cohesive
  repository guide/reference with a direct section link. Keep relevant controls, outcomes and
  action-specific differences clear locally; do not make readers chase several links for a form.
- Keep acceptance criteria concise and observable. Avoid detailed test scripts and exhaustive
  backend guarantees; keep those in tests and the authoritative decision record.
- Keep identifiers and filenames stable. Add the next unused identifier within the area. Retain
  intent and mark availability when a feature disappears, unless retirement is explicitly authorized.
- Use the availability definitions below. Explain unavailable entries and identify historical or
  intended controls clearly. Retention does not promise restoration or authorize new functionality.
  State opt-in capabilities and required hooks; trace account-state and permission requirements
  for this operation instead of copying them from a neighboring action.
- An optional **Coverage:** test link identifies supporting tests; it does not claim they were run.
  Keep runtime results separate from source-reviewed availability.
- Verify source rather than inheriting stale copy. Update the index (README.md), coverage matrix
  (COVERAGE.md), shared reference (REFERENCE.md) and decision gaps (GAPS.md) alongside affected stories.
  Adapt these names to the repository's established equivalents.
- Reconcile copied examples in TEMPLATE.md too. Close review findings with source evidence for
  each correction; green checks alone do not establish that an inaccurate claim is fixed.
- Record differences between agreed targets and current implementation in the gaps record without
  silently changing either. “New” in the coverage matrix means newly documented, not newly implemented.

## Availability definitions

| Status   | Meaning                                                                 |
| -------- | ----------------------------------------------------------------------- |
| Current  | Exposed, subject to stated roles, configuration and conditions          |
| Hidden   | Implementation remains but its ordinary entry or trigger is unavailable |
| Removed  | Historical capability has no current product entry                      |
| Demo     | Available only in the specified demo context                            |
| Operator | Installation, hosting or recovery outside the ordinary application UI   |
| Planned  | Agreed target without an ordinary implemented journey                   |

Read Status with Access and Entry. A configured feature switch is a condition, not proof of removal.
Current describes availability, not a browser test result. Preserve equivalent repository status
semantics and explain their mapping where an established scheme differs.

## Diagram conventions

- Every story has User flow and Code flow sections, each containing a Mermaid flowchart. The first
  uses screens, actions, decisions and outcomes a person understands; the second names the actual
  implementation. Link supporting files under Code references.
- Keep diagrams focused on the action. Include meaningful choices, cancellation, refusal, failure
  and recovery where they affect the journey; avoid repeating every validation or security rule.
  Use the owning handler/service/transaction as the default code-flow unit. Group routine field/proof
  validation into one boundary with one refusal path; field rules stay in criteria or a reference.
  Expand only for materially different access, persisted effects, commit/consumption or recovery.
  Preserve material ordering without making a node for each field, message or helper.
- Trace producers and consumers: entry, handler, state or service, persistence where applicable
  and resulting UI. A retained component or setter alone does not prove a reachable journey.
- Distinguish server writes, device preferences and read-only actions. Verify the demo's actual
  path. Do not infer server authorization from hidden controls.
- Trace each client and authentication strategy separately. Show actual response fields and
  prerequisite-token sources; browser rendering, API acknowledgements and audit events may differ.
  Keep real calls on the branches that execute them, including client-specific queries.
- Place guards and validation before the operations they govern. Include early no-op returns,
  scope/replacement effects and refusals that consume proof or leave committed state in place.
  Distinguish confirmation/completion recipients and attempted cleanup from guaranteed removal;
  show recovery when these differences affect the action. Bounded counts describe the current run.
- Code labels must name existing symbols or explicitly identify absent/intended controls. State
  the scope when a diagram stops at a shared boundary.
- For Hidden, Removed or Planned features, label the intended user flow as unavailable. Show the
  actual missing entry/trigger and retained support in the code flow without implying execution.
- Reconcile labels and branches against source. Parse changed Mermaid diagrams and inspect
  representative rendering; report any check that could not be completed. Syntax validation does
  not establish behavioral correctness or prove a browser journey was exercised.

## Verification and sign-off

Agree whether the task covers a catalogue baseline, named stories or an agreed finding list.
Sign off that scope only after reconciling it with source and obtaining the applicable checks and
required review. In the existing handoff or final response, record the reviewed scope/source and
content revision, supporting source references and finding dispositions, actual checks/skips/limits,
review outcome when required, and delivery/PR state. CI evidence must match the final published
head. Keep source review, documentation checks and runtime journeys distinct.

For correction rounds, verify the agreed items and affected guarantees; record unrelated new
observations separately. Recheck introduced defects and invalidated review evidence while retaining
acceptance for unaffected content. Closing the latest finding list establishes that list's closure;
a catalogue-wide baseline claim needs reconciliation of the agreed catalogue scope. Preserve the
requested merge boundary; catalogue work grants no merge permission.
