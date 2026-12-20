# Execution model

A WorkbookPlan describes intended work. A host-owned ExecutionGrant independently permits
read resources, a finite aggregate input-snapshot byte budget, operation IDs, workbook target
scope, publication and secret references.
Plan content cannot manufacture authority. Java and CLI execution use the same grant model.

Admission validates structure and defaults before binding request-owned paths. The JSON
pipeline decodes UTF-8, recovers syntax and independent structural findings, and constructs each
valid canonical fragment once. Omission defaults apply to legitimately absent fields; malformed,
duplicate-owned and explicit-null fields cannot acquire executable values through recovery.
Doctor retains independently valid fragments for diagnosis. A static refusal stops before
host input qualification or native provider initialization. Java callers can use
`GridGrindEngine.admit` with a canonical plan or tolerant intake to obtain a partial
diagnosis, a refusal for a complete plan, or a statically admitted request with its
authored locations. Each admission can enter bound diagnosis or execution once. Host
inputs and authorization are checked during that invocation. Static doctor needs no
native capsule. Bound preflight retains independent input and source findings.

## Paths and secrets

File requests establish their containing directory as the execution root; stdin requests need
an explicit root. Relative and absolute request-owned paths must remain under that root.
Descriptor-relative no-follow access rejects symlinks and unsafe ancestors. Grants authorize
exact resources rather than bypassing those protections. Filesystem-native case and Unicode
aliases use verified stored directory-entry names consistently for containment, grant matching and
snapshot reuse. Separate hard-link names require separate grants and consume separate snapshot
bytes. An ambiguous non-exact alias refuses; use its exact stored name. Missing output suffixes
retain their exact authored spelling. Unused nonexistent or outside-root grants grant no access and
do not invalidate other grants. Trusted ancestors above the host root need only traversal for
ordinary contained paths; proving an alternate absolute root spelling also requires readable
directory metadata. On Windows, use stored NTFS names in requests and avoid
[8.3 short names](LIMITATIONS.md#lim-053--windows-short-names) when creating entries.
Response output is host transport.

`maxInputSnapshotBytes` is required, finite and nonnegative. It covers source workbooks,
formula workbooks, FILE/UTF8_FILE payloads and standard input, including source-backed host
acceptance selectors. Actual bytes are charged while snapshotting; aliases of one admitted
resource and repeated stdin uses share one immutable snapshot. Zero permits NEW/inline work
when the grant authorizes its operations. An overflow or failed snapshot read blocks further reads in that run; already
completed snapshots remain reusable. Overflow consumes the remaining allowance, with at most one
lookahead byte read to detect it. The allowance does not bound decompression, native
workbook memory, output growth or general scratch capacity. Authority documents reject duplicate,
unknown, malformed and explicit-null fields and trailing roots as a whole. Invalid authority is
`INVALID_AUTHORITY` with `READ_AUTHORITY` context, the selected grant file and reliable JSON
coordinates. CLI run and doctor reject it before workbook execution with exit 2; they accept no
partial or default authority. A valid insufficient grant instead yields `AUTHORITY_DENIED`.
The JSON authority boundary limits each document to 16 MiB (16,777,216 bytes). For
a stream it reads no more than one byte past the limit and reports the offset of that
first excess byte. The caller retains ownership of borrowed streams. The CLI qualifies the
regular-file target of the host-selected authority path before opening it. The host owns the
path and must keep it stable during the read. An unavailable or nonregular authority path
is an I/O failure in `READ_AUTHORITY` context. Unknown reader and provider defects remain internal.
When the request uses stdin, a plan payload conflict is refused before authority intake.
A grant-only payload conflict is refused after authority parsing and before secret, scratch
or workbook acquisition.

Secret references are resolved by the trusted host and separately allowed by the grant.
The CLI file provider reads each no-follow leaf through EOF, rejecting more than 65,536 bytes
and malformed UTF-8. File size is only an early hint; growth cannot bypass the actual read limit.
Diagnostic redaction covers authored secret-capable input. Encrypted package plaintext and
run scratch have explicit owners and cleanup lifetimes.

Native execution uses a private provider realm for each invocation, with fixed en-US rendering
and a UTC civil-date bridge. Embedding host locale, time zone and provider settings remain owned
by the host. Run-owned native scratch stays within its admitted private root. Cleanup failures retain an existing primary problem and completed execution evidence.

## Authored media

Picture, embedded-object preview and signature-line preview inputs are checked before native
mutation. Declared formats select the engine's bounded Java structural reader; no external
image utility or PostScript interpreter is required. Format signatures alone do not establish
admission. Nested raster data, coding, declared spans and format-specific relationships must
satisfy the supported profile.

The [media limits](LIMITATIONS.md#lim-042--authored-media-payload-bytes) separately bound one
payload, authored uses, inspection, raster pixels, expansion, structural records, nesting and
EPS parsing work. Repeated authored uses charge even when source bytes share one input
snapshot. These controls do not certify a renderer's visual output or bound all workbook heap
use. Existing observed media and newly authored operands retain separate contracts.

## Execution

The execution journal records authority checks separately from input resolution. A grant
denial fails the `authority` phase and leaves `inputResolution` unstarted. `SUMMARY` omits
timing that was not measured, including the plan outcome duration. Calculation reports omit
the default policy instead of emitting an empty `policy` object.

Specs carry complete authored choices, patches carry partial updates, reports carry observed
facts, and resolved types exist where source binding changes the contract. Selectors resolve
to concrete targets once. Prepared steps retain original authored sources and occurrence locations
separately from bound operands; failure evidence reports original selectors alongside observations.
DATE and DATE_TIME are Gregorian civil values, without an inferred time zone. Authoring uses
1900-01-01 through 9999-12-31 for a 1900 workbook, or 1904-01-01 through 9999-12-31 for a
1904 workbook. DATE_TIME accepts millisecond precision; finer fractions refuse rather than
rounding silently. Intrinsic temporal operands are checked after the actual source calendar is
known and before plan mutations. A mapped XML DATE is checked against the bindings used by
that import, before its first cell, row or table mutation; missing mappings retain their no-op
semantics. Mapped dates must be valid, timezone-free XML Schema dates. An explicit offset is
refused, never discarded.

TEMPORAL is an optional interpretation beside the factual numeric VALUE and format. Its closed
outcomes are NOT_TEMPORAL, INTERPRETED and UNREPRESENTABLE. Unsupported serials, the fictitious
1900 leap day and elapsed formats retain the original number without acquiring a fabricated ISO
date. Time-only interpretation uses the nonnegative fractional day; elapsed hours are not wrapped
into a clock time. Request VALUE alongside TEMPORAL when the original number is needed.

Calculation, display assertions, normal and cached-formula formatting, and deterministic column
sizing use the same fixed en-US policy. A spreadsheet civil time is not converted through a host
DST gap. UTC serves only as the neutral bridge for legacy date APIs. No request locale/timezone
field or fallback policy is implied.

FULL_XSSF performs the complete in-memory workflow. EVENT_READ and
STREAMING_WRITE have explicit reduced operation capabilities; unsupported operations are rejected.
Admission selects the concrete backend and its required full-workbook views once. Eligible
EVENT_READ requests against an existing source without publication validate package security,
passwords and workbook metadata through the event path, retaining the readable source for
execution. A scanned worksheet summary requires an OOXML worksheet root and one direct
worksheet data section, which may be empty. Event-only summaries read row and cell
coordinates, column definitions, sheet views and sheet protection from their worksheet XML
paths. An omitted index follows the greatest previously resolved index on its axis. Column
inference starts fresh in each row. Both readers use OOXML protection defaults. Opaque extension content
does not contribute to these summaries.
Worksheet coordinates and formula structure are checked when the request uses a full native workbook view.
FULL_XSSF retains its prepared native source and formula environment for execution;
other admitted EVENT_READ requests require XSSF materialization.

STREAMING_WRITE uses SXSSF for append authoring followed by terminal observations, which share
one serialized snapshot and full XSSF view. A plan that mutates after an observation selects the
reported FULL_XSSF backend so each observation sees its authored state; that plan requires full
workbook memory. Streaming source, operation and calculation restrictions still apply. Host terminal assertions share one final artifact view, and
scalar append-only publication verifies staged worksheet relationships, the worksheet data hierarchy,
row and cell addresses, and typed cell values with a streaming XML reader. Append targets use
the same exact-first, unique NFC case-insensitive worksheet matching as full workbook execution.
The journal and bounded artifact verification use the stored worksheet spelling. Styled, formula and terminal-observation routes use a full workbook view. Required host
acceptance is never dropped to preserve a mode label. Neither mode guarantees bounded
end-to-end heap use.

Result admission evidence reports the selected `executionStrategy.backend` and whether
`fullWorkbookMaterializationRequired` is true. This describes the admitted requirements; it does
not claim that every required stage completed successfully. An absent strategy means no strategy
was admitted. Structural, calculation, assertion and publication evidence report established facts
separately.

Steps preserve authored order. Assertions may collect after the terminal assertion phase
begins; no later mutation is legal. Inspections may interleave. Factual observations retain
stored labels and unsupported details without authoring them as new valid identifiers.

### Formula, display and reporting evidence

Formula reads evaluate a scalar without writing the workbook cache. `VALUE` gives the fresh
scalar; `STORED_VALUE` exposes a usable typed cache as a stored fact. An absent
or unusable cache yields no stored value. An explicit numeric zero and an explicit empty
string are valid stored values. A nonzero numeric literal that rounds to zero yields no stored value. After edits, deferred
calculation clears potentially stale caches. Targeted calculation clears potentially stale
caches outside the evaluated targets after workbook mutations. `EVALUATE_TARGETS` requires every
listed formula cell to be evaluable. The preflight resolves stored worksheet identities before
checking the formulas, refuses aliases that select the same formula cell twice, and lists invalid
or duplicate selections in `targetFailures`. Formula counts include distinct, resolved
formula cells only. `EVALUATE_ALL` applies that requirement to the entire workbook.
Either strategy fails before publication when its required calculation cannot finish. A formula can successfully evaluate to a spreadsheet error. The recalculation-on-open
flag records client intent separately from completed calculation.

Numeric display and temporal interpretation select the active number-format section using the
number and workbook date system. Calendar interpretation is millisecond-precision. The result
reports unsupported elapsed civil interpretations and fictitious 1900 serial 60 explicitly. For serial 60, GridGrind omits Gregorian date display. Whole-second
display at the final supported civil date stays within the calendar domain; native clients can use
different rendering rules.

Host terminal assertions over saved workbooks observe the verified staged workbook. A stored
formula assertion requires an actual cache value, even when fresh calculation produces the same
expected number. A completed no-save workflow reports the view it observed. Assertion evidence
identifies the origin, the occurrence within that origin, and the observation point.

Supported authored chart caches are finalized against staged worksheet values. Copies of charts authored in the same execution keep that finalization and verification requirement. Each copy uses its final bound sources. Published chart references to workbook-scoped names use the destination filename for Excel lookup. Imported
chart snapshots expose the stored references and caches, whose freshness is unknown. Saving an
existing workbook under a new filename rebinds chart references proved to target its own
workbook-scoped names. The staged check verifies the rebound formulas and preserved imported caches.
Ambiguous self-qualifiers cause a refusal. A Save As using the source basename still checks its
local name bindings. Deleting a defined name or table is refused when it would break a
surviving worksheet formula, validation or conditional-formatting formula, defined name,
chart, pivot table or document hyperlink. The preflight follows scoped name bindings,
including expressions, and checks structured table references. It also refuses an affected
reference it cannot resolve. Clear the dependent first to release its source. External
references keep their original targets. Validation health follows defined-name bindings
in scope. Missing or cyclic bindings and deleted references are errors. External
references and other formulas that cannot be assessed produce warnings. Quoted text is read
as a literal.
Pivot refresh intent, cache records and occupied report cells are independent facts. Persisted row
visibility is independent of autofilter criteria.

### Resolved targets and structural refusals

The step journal records resolved target identities. For example, a keyed table cell is
reported by its worksheet and cell address. An entity query or assertion records the
matching objects. A step that finds no target or fails before binding can have an empty
`resolvedTargets` list. Problem contexts still identify the authored selector. Scoped defined
name lookups use the exact stored spelling first and accept a case-insensitive Unicode match
only when it is unique within that scope. A by-name query can report matches across scopes.

Before renaming, deleting, moving or copying a sheet, or inserting, deleting or shifting rows
or columns, the engine inspects raw OOXML relationships. It checks relationship type, link mode,
and the source and destination part types. Unknown, unsupported or dangling links cause a
refusal before the structural change. This includes links owned by other sheets because they can
refer to the edited sheet. The engine also checks references stored inside parts. Sheet renames
rewrite supported direct formulas, metadata and document hyperlinks. A sheet copy rebinds
references to the copied sheet and its tables across worksheet formulas, modeled rule formulas
and local defined names. Structured references keep their table and column semantics after the copy.
External references, unrelated references and literal text are preserved. Copy checks that a
packaged external workbook link has a modeled binding and an absolute target URI. Copy refuses
affected references whose binding cannot be established. Deletion refuses surviving dependencies on the
removed sheet. Sheet rename and copy update both the stored and live versions of affected
shared formulas. Row edits expand affected shared groups into per-cell formulas where their
references or coordinates can change independently. Row edits refuse groups whose expansion
would lose structured table bindings. Row and column insertion and deletion shift references to following worksheet
coordinates, including empty cells beyond populated data. Column edits
still refuse workbooks with unsupported formulas. Insertions refuse populated cells, column
definitions or supported metadata that would overflow. References to discarded
empty coordinates become `#REF!` or contract if part of the range survives. Insertion refuses
array groups it would move or split. An entire array group can still be shifted as a unit. A structural edit refuses a merge or hyperlink range that it can only move
or overwrite partially. A complete move preserves the range. Fully displaced hyperlink records
and unused relationship IDs are removed, while moved hyperlinks keep their targets. Coordinate edits refuse affected chart, pivot and document
hyperlink targets when the operation cannot preserve them. Destructive row and column edits also
refuse affected validation formulas, even when their covered cells would stay in place. Operations that change sheet order
or shift coordinates refuse three-dimensional formula ranges when their impact is unresolved.
Ordinary cell edits do not invoke these package-wide checks.

Workbook admission requires one internal root officeDocument relationship to a supported
workbook part with a SpreadsheetML workbook root. It also requires a canonical OPC
content-types manifest with direct declarations
and unique extension and part mappings. Relationship targets must be valid URI references.
An omitted relationship mode means Internal. An explicit mode must be Internal or External.
Workbook admission also requires the OPC relationship root and direct relationship entries. It
checks stored IDs before the native reader can replace a relationship with another entry. The workbook must contain one direct sheets section, which
may be empty. Before reading a sheet, both readers check sheet entry names, IDs,
relationship roles, target part types and distinct internal part ownership. The event
reader checks these bindings without opening any full worksheet view. An active tab outside the available sheet
indices falls back to the first sheet for summary purposes.

Full workbook open also checks each worksheet hyperlink anchor with an explicit relationship
ID. The ID must bind to a hyperlink relationship. Location-only document links need no
relationship. Event-only worksheet summaries do not inspect hyperlink anchors.

Full workbook open requires one worksheet data section and checks stored row and cell
coordinates before binding cells. An omitted
coordinate advances past the highest previous row in the worksheet or column in the row.
The native workbook records inferred addresses explicitly so later edits preserve their identity.
GridGrind refuses duplicate or invalid coordinates and explicit cell addresses that disagree
with their enclosing row.

Full workbook open also checks stored shared formula identity before evaluation. Each
worksheet index must identify one master, and each physical shared follower must belong to
its declared range. A shared range can contain holes. Full staged reopens and XLSX workbooks
admitted as calculation bindings use the same coordinate and shared formula checks.
Coordinate and group refusals report the known worksheet part and field with repair guidance.
Array formula membership comes from the declared rectangle. Cell observations refuse
missing members. Calculation and formula reads that need fresh values check array completeness
across the workbook because a formula can depend on cells outside its own sheet. Formula text
and cache observations of present array members check their sheet. Staged publication checks
the entire workbook's array declarations and members before host acceptance. An array
diagnostic identifies its stored master and names the affected member where one is known. Targeted evaluation of a
complete group can store a cache for one selected member. Cell and range value writes refuse
changes to multi-cell array members before creating cells. `CLEAR_ARRAY_FORMULA` removes the
entire group when addressed through any member. A clear may materialize missing cell records
and is limited to 250,000 cells per group.

## Publication and evidence

Publication requires matching host authority. The engine stages and verifies a complete artifact
in a private destination sibling. On qualified JDK filesystem providers, create-only publication
uses atomic hard-link creation; replacement uses atomic rename. Neither path exposes an incomplete
final artifact. The destination parent and ancestors must remain trusted and stable through the
pathname-based commit; descriptor-relative reads and topology rechecks do not close the final
pathname scheduling gap. Unsupported required primitives fail closed.

GridGrind holds a per-destination sibling lock from before destination reverification through
commit. Replacement requires an existing workbook and the host's approved destination SHA-256.
A competing writer reports `DESTINATION_BUSY` while the lock is held. When the destination has
changed, replacement reports `DESTINATION_PRECONDITION_FAILED`. Both outcomes leave publication
at `NOT_ATTEMPTED`. A later request can replace newly approved bytes. Edits by other programs inside
the final reverification-to-commit window remain outside the coordinated-writer guarantee.
The lock is `.<destination leaf>.gridgrind-lock`; for leaves too long to fit the filesystem's
entry limit with that suffix, its name uses a SHA-256 digest of the leaf instead.
On POSIX, the writer keeps the lock and its verification descriptor open until publication
finishes. A subsequent writer can reclaim a lock file left by a dead process.

NOT_ATTEMPTED means the final mutation primitive was never invoked. NOT_PUBLISHED proves that
this run did not commit; COLLISION_OBSERVED records occupancy at a refused rename or create-only primitive,
not the destination's later state. PUBLISHED requires verified complete content and file-sync
evidence, with directory-sync evidence reported separately. UNCERTAIN preserves whether the
primitive returned successfully and requires inspection before retrying. Identical destination
bytes alone never establish this run's commit. Cleanup and optional progress failures cannot erase
known publication occurrence or completed assertion and inspection results.
Definite access-denied, sharing and collision refusals from the primitive return NOT_PUBLISHED with
DESTINATION_UNAVAILABLE and permit retry after the destination is available. The private sibling
is deleted after these refusals. If the commit call gives an ambiguous result, publication
remains UNCERTAIN and a private staging sibling may remain for inspection.
On POSIX, the JDK reports some rename failures only as localized text without errno. These
failures remain UNCERTAIN. Inspect the destination before retrying.
Response publication is separate from workbook publication; if it fails, the already-rendered
primary payload can fall back to stdout with a structured stderr notice.

Journals record execution evidence. VERBOSE progress goes to the diagnostic stream rather than
duplicating events in the primary response. A progress-sink RuntimeException disables that sink
once and adds one structured warning; caller Error propagates after resource unwinding. One final
plan outcome is emitted after required session cleanup. Runtime before/after acceptance snapshots, package
relation snapshots and unsupported native-style acquisition snapshots are operational state,
not duplicate core model types.

See [limits](LIMITATIONS.md), [problems](ERRORS.md), [CLI](CLI.md) and the
[generated reference](reference/README.md) for exact fields and supported variants.
