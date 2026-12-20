## CLI runtime diagnostics

Runtime export failures exit2 with fixed stderr `error: workbook export failed` and no JSON. Raw filesystem paths, package member names, cell coordinates and parser exception text are not echoed by this runtime handler. This intentionally changes earlier diagnostic text; callers should use exit status, not parse old exception messages. The Python API preserves detailed exceptions for deliberate caller handling. Success JSON still explicitly contains the selected sheet and output path. Ordinary argparse usage errors/help remain unchanged. This is a narrow runtime error policy, not general output/argument redaction or a hostile-document sandbox. Four actual CLI regression methods verify source/output preservation, malformed/missing inputs, detailed API behavior, success0 and refusal2. Local behavioral analysis only; no new protocol/formula/upstream claim or external material is introduced. Existing source ledger, dependency pins and licensing remain applicable.

# excel-copy

## Opt-in canonical Boolean literals

With `--strict-sheet-references`, a cell explicitly typed t="b" with no formula must use exact decoded value text `0` or `1` when a v element is present. The existing pinned loader otherwise converts integer2 to True; this option refuses such noncanonical literals before loading. Default behavior remains unchanged.

```sh
python3 excel_copy.py source.xlsx new-output.xlsx --strict-sheet-references
python3 -m unittest discover -s tests
```

Supported synthetic cell XML: `<c r="A1" t="b"><v>0</v></c>` exports False; value1 exports True, including decoded character reference &#49;. A Boolean cell without v remains a blank; an explicitly empty v rejects. Other integers, signs, decimal/whitespace forms, true/false spellings and non-ASCII digits reject. Inline-string content on t=b rejects. The strict streaming check retains at most one decoded value character; overlong text rejects without accumulating the complete value. All referenced worksheets, including unselected targets, are checked from the captured source; one-byte parser chunks are covered.

This literal-only policy skips cached formula values when an f element exists. Formula preflight acceptance does not authorize export or establish correct calculation/cache content: values-only export still rejects formulas. Numeric and other cell types remain outside this Boolean rule. Existing child/namespace/coordinate/ZIP/XML limits, source immutability and no-clobber output remain. Valid alternate lexical forms may be rejected by this deliberately narrow original policy. It is not full XML Schema/OOXML/type/value/authenticity or hostile-resource validation. No evaluation, COM, template fidelity, live workbook data or equipment access.

Primary references read2026-12-18UTC: [Microsoft CellValues, Open XML3.0.1](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.cellvalues?view=openxml-3.0.1) identifies Boolean type b; [Retrieve cell values](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/how-to-retrieve-the-values-of-cells-in-a-spreadsheet) discusses0/1 Boolean values. Its illustrative fallback is not a validator. Existing installed openpyxl3.1.5 parse_cell implementation was inspected and the integer2-to-True behavior reproduced with a synthetic package. No upstream code/prose/paid standards/private workbooks copied. Original check/fixtures under existing MIT; openpyxl3.1.5/et-xmlfile2.0.0 MIT and defusedxml0.7.1 PSF2 pins/notices unchanged. No credentials/rates/live-data freshness claim.

## Opt-in cell child policy

With `--strict-sheet-references`, preflight now checks recognized cell children `f`, `v`, and `is` in every referenced worksheet, including unselected targets. Each must use the supported SpreadsheetML namespace and appear directly inside a cell. Each occurs at most once per cell; inline content cannot coexist with formula/value content; a formula must precede its cached value. Formula/value elements cannot contain nested markup. Empty cells/elements and inline rich-text descendants remain accepted at this stage.

```sh
python3 excel_copy.py source.xlsx new-output.xlsx --strict-sheet-references
python3 -m unittest discover -s tests
```

A formula followed by its cached value can pass preflight; values-only export still rejects formulas. These checks do not validate cell type/value agreement, formula syntax or cached-value freshness, inline rich-text grammar, shared strings, extension semantics, full OOXML conformance or document authenticity. Defaults, captured-source immutability and no-clobber publication are unchanged. No hostile-document sandbox guarantee.

Technical references read 2026-12-17: [Microsoft Cell class, Open XML3.0.1](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.cell?view=openxml-3.0.1) and [Working with formulas](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-formulas). Original narrow subset policy/code/synthetic fixtures under existing MIT; no source prose/code/paid standards or private workbooks copied. No live-source-data freshness claim. Existing dependency pins/notices unchanged.

## Optional row and cell-coordinate consistency

The existing --strict-sheet-references flag and strict_sheet_references=True APIs now require explicit coordinates on core worksheet rows and cells, before openpyxl. Default False is unchanged. Install the pinned requirements, then run:

```sh
python3 -m pip install -r requirements.txt
python3 excel_copy.py source.xlsx new-output.xlsx --strict-sheet-references
python3 -m unittest discover -s tests -v
```

Every row requires an unqualified r attribute with canonical ASCII decimal1..1048576, no leading zeros/sign/whitespace. Row indices must strictly increase across the table, allowing gaps and empty rows. Each cell requires unqualified r in uppercase A1 notation:1..3 ASCII letters followed by canonical positive decimal row digits. Columns must be A..XFD (1..16384), strictly increasing within each row; cell row digits must equal its containing row index. Missing coordinates, duplicate/out-of-order rows or cells, mismatched row numbers, out-of-grid bounds, lowercase/Unicode, dollar signs, ranges and qualified sheet references reject. Sparse gaps and empty/absent tables retain acceptance. Per-target state retains only the current row/column integers plus the existing bounded stack, no coordinate set or retained XML tree. Every referenced target is checked, including unselected sheets; namespace prefixes remain interchangeable through expanded names.

API rejects with ValueError; CLI exits2/stderr/no partial output, before loader entry. Source bytes and existing output remain unchanged. Existing source capture, XML/ZIP/CRC/depth and origin-rectangle export limits apply; preflight acceptance at XFD1048576 does not authorize exporting an oversized origin rectangle. Other row/cell attributes, spans/dimensions semantics, values/types/formulas, merge/shared-string consistency, extension semantics, authenticity and complete schema remain unchecked. Explicit coordinates, canonical spelling and strict ordering are an original supported-subset policy; valid packages using omitted/inferred coordinates or other lexical forms can reject. This does not claim complete OOXML conformance, document safety, successful loading or a hostile-resource sandbox. No Excel/COM/template, network or equipment operation.

Five new synthetic/actual CLI methods and64 workbook tests pass;281 unchanged toolkit tests/17 harness also pass. New fixtures produced24 failures against previous checks, then all64 passed after implementation without repair. Cases include missing/noncanonical/bounded indices, row mismatch, duplicate/descending records, sparse values, empty rows/table, preflight grid boundaries, three-byte chunks, unselected targets, source immutability and no-clobber output. Existing prefix/root/child tests remain passing. Uses existing pinned environment; pip check passed, no fresh local installation claim. Hosted/deployed evidence recorded separately in engineering-status.

Primary references read2026-12-17UTC: [Microsoft working with sheets](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-sheets), row index and A1 cell references; [Excel specifications and limits](https://support.microsoft.com/en-us/excel/excel-specifications-and-limits),1048576 rows and16384 columns. Public rendered material read, no restricted sign-in attempted. These support coordinate concepts/bounds, not the entire strict policy. No source prose/code, paid standard text, figures or private workbooks copied. Original MIT code/fixtures; unchanged openpyxl3.1.5/et-xmlfile2.0.0 MIT, defusedxml0.7.1 PSF2 pins/notices. No credentials/rate limits or upstream-data measurement/publication refresh. Earlier exclusions below are superseded only for this coordinate subset.

## Optional worksheet child structure

The existing --strict-sheet-references / strict_sheet_references=True option now checks a bounded cell-table subset in every referenced worksheet, including unselected targets, before openpyxl. Default False retains prior behavior. Install with python3 -m pip install -r requirements.txt, then run:

```sh
python3 excel_copy.py source.xlsx new-output.xlsx --strict-sheet-references
python3 -m unittest discover -s tests -v
```

Any element whose local name is sheetData, row or c must use the SpreadsheetML2006 main namespace and occur on exactly the worksheet/sheetData/row/c chain. At most one sheetData is permitted. Direct children of sheetData must be rows; direct children of rows must be cells. Foreign/unqualified lookalikes, misplaced core elements, duplicate tables and wrapper elements inside that chain reject with API ValueError or CLI2/stderr before loader entry, with no output or source change. Namespace prefixes are interchangeable. Existing output bytes remain intact on refusal. Existing bounded capture, depth64, ZIP/CRC/XML checks and independent content-type policy still apply, without a second filesystem read or retained element tree.

This deliberately narrow policy does not require sheetData to exist: absent/empty tables retain previous preflight acceptance, although the format describes a required cell table and export may independently reject missing dimensions. Attributes, row/cell addresses, types, cell children/values, ordering of other worksheet children, extension semantics and full schema validity remain unchecked. Unknown names outside sheetData/row can pass unless they use one of the three reserved local names. Even extension content with a reserved local name rejects; this supported subset may reject valid extended packages. No complete OOXML/OPC, authenticity, completeness, hostile-resource or successful-loading guarantee. No formula calculation, template/COM, network or equipment operations.

Six new synthetic/actual CLI methods and59 workbook tests pass in a fresh pinned environment; pip check passes. Covers foreign/unqualified children, wrong parents, duplicates/wrappers, unselected sheets, three-byte chunks, prefixed populated and empty/absent tables, actual CLI0/2, source immutability and no-clobber output. Regressions failed against prior code. One populated success fixture initially lacked a dimension declaration and correctly hit the existing export refusal; the fixture was corrected without weakening that check.

Primary context read2026-12-17UTC: [Microsoft working with sheets](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-sheets), particularly the cell-table/row/cell hierarchy, and [document structure](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/structure-of-a-spreadsheetml-document), updated2025-01-14, for worksheet namespace context. Public rendered text was readable despite generic authorization banners; no restricted access attempted. Only technical concepts referenced, no upstream prose/code, standard text, figures or private workbook materials copied. Original MIT implementation/fixtures; unchanged openpyxl3.1.5 and et-xmlfile2.0.0 MIT, defusedxml0.7.1 PSF2 dependencies. No API credentials/rates, live integration or upstream measurement/publication freshness claim. Earlier root-only limitations below describe the previous stage and are superseded for these three child names.

Offline literal-value export from one XLSX sheet to a **new** XLSX workbook. Python 3.12; no Excel installation or COM required.

```sh
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
python excel_copy.py source.xlsx result.xlsx --sheet Data
python -m unittest discover -s tests -v
```

Omit `--sheet` for the first worksheet. Success prints JSON and exits 0; failures exit 2. The output directory must exist. Existing output paths (including symlinks), source/output aliases, unsupported extensions, missing sheets, formulas and error cells are rejected. Literal text starting with `=` stays text. A hard-link no-clobber publication requires a supporting filesystem. Temporary output is cleaned on normal exceptions. Source bytes are never written.

This exports cell coordinates, booleans, numbers, literal text and date/time values into one new sheet. Date number formatting is generated by openpyxl. It does not copy styles, comments, hyperlinks, merges, charts, templates, macros, external links or other sheets. It does not calculate formulas or trust cached formula values. The prior in-place COM example is superseded; COM execution and template fidelity are not validated.

Use trusted local workbooks only. ZIP metadata budgets below and a 100000-cell recomputed origin-rectangle limit bound normal use, not hostile-document parsing or all resource usage. Full-sheet exports now reject missing or underreported worksheet dimensions after recomputing actual bounds. Explicit ranges acknowledge subset selection; see below. No network calls, API keys or rate limits. No service or equipment operation.

## Verification and runtime

Thirty-nine synthetic behavioral tests include literal preservation, date/boolean values, sheet selection, source immutability, formula/error rejection, malformed input, bounds, concurrent output creation and actual CLI execution. Standalone CI installs pinned dependencies in a fresh environment and runs these tests. The shared hourly runtime now creates a fresh temporary virtual environment, installs these pinned requirements and executes the nonempty product suite. Failed installation, empty suites and test failures cannot pass. Deployed check evidence is in .agent/engineering-status.json.

## Sources and licensing

Original code is MIT licensed under the project identity in LICENSE. Dependencies are installed from PyPI, not vendored; their distributions retain upstream licenses and attribution. openpyxl 3.1.5 and et-xmlfile 2.0.0 are MIT licensed. Versions and license metadata were checked locally and against upstream PyPI on 2026-12-15. Version pins are reproducibility choices, not claims of latest version or absence of vulnerabilities.

Technical references reviewed 2026-12-15:

- https://openpyxl.readthedocs.io/en/stable/tutorial.html (read-only loading, formula/cache semantics, overwrite behavior and fidelity limits)
- https://pypi.org/project/openpyxl/3.1.5/ (version, dependencies, MIT and XML parsing limits)
- https://pypi.org/project/et-xmlfile/2.0.0/ (version and MIT)

No upstream code or documentation copied. No private workbooks or data included. See .agent/engineering-status.json for current verification evidence and next task.


## Explicit ranges and dimension validation

Use `python excel_copy.py source.xlsx result.xlsx --sheet Data --range B2:F10` or API `copy_values(source, output, sheet='Data', cell_range='B2:F10')`. Exactly uppercase rectangular A1:B2 notation is accepted, including single-cell rectangles such as F3:F3. Dollar signs, sheet qualifiers, whole columns, reversed/zero coordinates and coordinates outside Excel bounds are rejected. The existing 100000-cell rectangle limit is measured from A1 to the range end, not just the subset area. Output preserves original coordinates; it is not rebased to A1. Blank selected cells stay blank.

Before export, declared maximum row/column are saved, read-only dimensions reset and actual worksheet bounds scanned. Without a range, missing or underreported maxima fail rather than silently omit data. Overreported dimensions are allowed; recomputed bounds drive export. An explicit range allows selection despite inaccurate declared maxima, but the entire recomputed worksheet must still satisfy the 100000-cell origin rectangle limit. Formulas/error cells are rejected within the selected rectangle only; unselected cells are not exported or validated as values. This is not whole-workbook correctness or hostile-file validation. Recomputing bounds scans the worksheet before size checks; archive limits do not guarantee bounded parser CPU/memory. Trusted local workbooks only.

Primary reference reviewed 2026-12-15: https://openpyxl.readthedocs.io/en/stable/optimized.html , worksheet dimensions and reset_dimensions. The failure contract, range grammar and synthetic fixtures are original conventions. No source text/code copied, no dependency/license change. Three added regressions failed before the fix; all 11 tests including actual range CLI success and malformed-range exit 2 pass. Source immutability and no-clobber publication remain tested.

## ZIP metadata preflight

Every export captures the source, then applies ZIP/XML preflight to that capture before load_workbook. No new options or dependencies. The preflight API returns None on acceptance; policy rejections raise ValueError, invalid ZIP/filesystem errors may retain native exceptions. CLI failures exit 2 without output publication. No members are extracted. After metadata acceptance, all member streams are read as described below.

| Budget | Inclusive maximum |
| --- | --- |
| Actual source bytes before ZipFile opens | 20,000,000 |
| Members after central-directory parsing | 1,000, minimum 1 |
| Declared uncompressed bytes per member | 10,000,000 |
| Total declared uncompressed bytes | 20,000,000 |
| Total declared compressed bytes | 20,000,000 |

Fixed policies can reject otherwise valid large workbooks. Names cannot contain leading slashes, backslashes, colons, empty/dot/dot-dot components, ASCII control characters or NUL-truncated representations. One trailing directory slash is allowed. Duplicate names compare after removing trailing slashes and Unicode case folding: a versus A and a versus a/ are rejected. Encryption bits 0 or 6 being set reject the member; no decryption/password prompt.

Six new synthetic methods cover paths/duplicates, inclusive boundaries using small patched budgets, encryption/NUL fixtures, rejection before the workbook parser, source preservation and real CLI success/error. All 17 tests include existing no-clobber/range/literal behavior.

These are declared metadata limits, not verified expansion bounds. ZipFile parses the central directory before the count check. CRC, returned-byte and strict XML checks are described below; atomic capture guarantees and parser CPU/memory sandbox remain unimplemented. Trusted, stable local files only. Passing preflight proves neither XLSX validity nor safe XML.

Primary references reviewed 2026-12-16 UTC: https://docs.python.org/3/library/zipfile.html (size/flag fields, decompression pitfalls); https://raw.githubusercontent.com/python/cpython/3.12/Lib/zipfile/__init__.py (encryption masks and original filename handling); https://openpyxl.readthedocs.io/en/stable/ (security limitations). The retrieved openpyxl page identifies documentation 3.1.3, distinct from pinned installed package 3.1.5. Sources linked for API facts, not redistributed. Original policy/code under existing MIT, unchanged pinned dependencies/licenses. No operational data, credentials, rate limits or source-freshness claims.

## ZIP stream integrity checks

After every member passes metadata policy, preflight opens each member as a read-only ZipExtFile stream. Requests are at most 65,536 bytes and shrink near the existing 10,000,000-byte per-member and 20,000,000-byte aggregate budgets. A one-byte sentinel distinguishes exact-budget EOF from excess; exceeding either returned-byte budget aborts before load_workbook. Bytes are counted and discarded, not extracted or retained as whole members. Empty members are allowed. At EOF, returned length and computed CRC32 must equal the declared length and CRC, including for empty streams. Native zipfile corruption/CRC exceptions propagate; the CLI converts failures to exit 2 with no output publication.

No new command options: run the existing documented export or `python -m unittest discover -s tests -v`. Five new synthetic methods cover a corrupt stored payload before parser entry, inconsistent declared lengths including zero, bounded requests/exact-budget EOF/empty streams, independent returned-byte budgets using instrumented fake streams, explicit CRC mismatch and actual corrupt-member CLI rejection. All 22 product tests pass, including existing valid CLI, source immutability, selection and no-clobber behavior. Fake-stream budget tests are distinguished from real ZIP corruption fixtures.

These checks cover bytes returned by ZipExtFile. CPython constrains returned data using declared sizes; counting returned bytes does not independently establish full underlying compressed-payload expansion, decompressor CPU/memory bounds or detection of forged metadata/CRC pairs. CRC is error detection, not authenticity. Archive members are reread from the same captured bytes during workbook parsing; see the capture contract below. Central-directory allocation and XML parsing are outside these stream budgets. This tool is not an XML/entity or hostile-document sandbox.

Primary implementation references reviewed 2026-12-16 UTC: https://docs.python.org/3.12/library/zipfile.html (ZipFile.open read-only file-like/context-manager semantics) and https://raw.githubusercontent.com/python/cpython/3.12/Lib/zipfile/__init__.py (ZipExtFile returned-data limiting and CRC handling). The branch reference is moving, not a pinned interpreter implementation; tests above establish behavior only in tested environments. Facts referenced, no upstream code or documentation redistributed. Original implementation, unchanged pinned dependencies and existing MIT license. No live source data or freshness claims.

## Strict XML member preflight

Install the updated requirements in the clean venv above: defusedxml==0.7.1 is now required. copy_values checks that openpyxl uses the defusedxml fromstring and iterparse functions. Environments selecting lxml or disabling defusedxml reject before workbook loading; no unsafe fallback is used. Existing command arguments and ZIP budgets are unchanged.

During the existing bounded stream pass, members whose names end in .xml or .rels (case-insensitive) are fed incrementally to defusedxml.ElementTree.XMLParser with forbid_dtd, forbid_entities and forbid_external all true. An event sink discards tree/text events; it does not retain a document tree. Parser close validates document completion. Malformed/truncated XML, DTD declarations and entities/external DTD declarations reject before load_workbook. This includes unselected or unused named XML parts. UTF-8 and UTF-16 fixtures, three-byte feed boundaries, comments and predefined/numeric XML entities are covered. Opaque binary members retain the ZIP-only policy.

Five new test methods failed against the prior implementation (four failures and25 errors including subcases), then all27 passed with the implementation. Real CLI tests cover success, XML rejection, disabled backend rejection and no output publication; existing source/no-clobber/range tests remain passing. Small synthetic declarations are used, without executing large expansion payloads or fetching external resources.

The named-member pass is not OOXML schema or relationship-target validation. Nonstandard member extensions are not explicitly DTD-scanned; openpyxl parser-backend requirements are enforced separately. Element attributes/large tokens/depth and parser/decompressor CPU-memory are not sandboxed. ZIP metadata/CRC limitations remain. Capture is not atomic against concurrent writers; use trusted stable local workbooks. No claim of safe arbitrary hostile-document handling.

Primary references reviewed2026-12-16: https://pypi.org/project/defusedxml/0.7.1/ (parser options and PSF license), https://github.com/tiran/defusedxml/blob/v0.7.1/defusedxml/ElementTree.py (target/parser interface and declaration handlers). Installed0.7.1 metadata/license and openpyxl3.1.5 backend identities were checked in a fresh venv; pip check passed. defusedxml retains its Python Software Foundation License Version2; it is installed, not vendored or relicensed as MIT. Existing openpyxl/et-xmlfile MIT pins remain. References supply API facts only, with no upstream prose/code copied. No live data, credentials or rate-limit contract.

## One bounded source capture

Commands, input/output paths and the public preflight(path) API remain unchanged. Export now opens the source path once in read-only binary mode, checks descriptor metadata, and requests at most MAX_ARCHIVE_BYTES+1 bytes (20,000,001). Nonregular descriptors or an initial size above20,000,000 reject. Returned data above the limit rejects too. A length different from the initial size, or a change in device/inode/size/mtime_ns/ctime_ns between descriptor checks, rejects as an observed capture mutation.

Accepted bytes become a private in-memory BytesIO buffer. ZIP/XML validation reads that buffer, it is rewound, and openpyxl parses those same bytes throughout export. The source path is not reopened for parsing. Replacing or retargeting the path after capture cannot substitute a different workbook into this export. Standalone preflight(path) captures and validates independently without exporting. Buffers/descriptors close on normal failures; no temporary source files are written. Existing hard-link no-clobber output publication and cleanup remain unchanged.

The source-byte limit is not a total RAM limit: the capture, buffers, parser and workbook objects consume additional memory. Metadata is not a lock, signature or authenticity proof. Concurrent writers may escape detection or produce a mixed capture; use trusted stable local files. Path replacement before opening selects whichever file opens. Special-file/path races and blocking I/O are not contained; descriptor type is checked after open. There is no guaranteed atomic filesystem snapshot, CPU/memory sandbox or portable hostile-filesystem guarantee. All earlier ZIP/XML limits still apply.

Five new regression methods failed before the implementation (three failures/two errors) and pass afterward; all32 product tests pass. Fixtures replace the path or retarget a POSIX symlink during validation, append during capture, check exact byte bounds/nonregular inputs and verify buffer cleanup. Real CLI checks exercise valid export and oversized rejection with no output. The POSIX symlink test does not establish cross-platform behavior.

Primary API references reviewed2026-12-16: https://docs.python.org/3.12/library/io.html#io.BytesIO (memory buffer/close/seek), https://docs.python.org/3.12/library/os.html#os.fstat (descriptor metadata), https://docs.python.org/3.12/library/zipfile.html#zipfile.ZipFile (file-like input). Original policy/code, no upstream code/prose copied. Existing three dependency pins/licenses and project MIT remain unchanged. No credentials, data service, rate limits or upstream-data freshness claim.

## Optional internal relationship policy

Use the same pinned clean environment and add `--strict-relationships`:

```sh
python excel_copy.py source.xlsx result.xlsx --strict-relationships
python -m unittest discover -s tests -v
```

Python APIs accept `copy_values(source, output, strict_relationships=True)` and `preflight(source, strict_relationships=True)`. The default is False, preserving prior syntax-only relationship handling. This additive option deliberately rejects some valid OPC packages. Strict-mode failures raise ValueError; CLI exits2 without output publication. Existing range/sheet flags, immutable source capture and hard-link no-clobber output remain.

The existing bounded ZIP/XML stream pass now optionally validates every member ending in .rels (case-insensitive detection), including unused relationships. It uses a streaming event sink, not an XML tree or a second pathname read. Existing DTD/entity/external-declaration rejection, CRC and byte budgets apply before workbook loading. No target is opened, extracted or fetched by this validator.

Supported relationship part names are exactly _rels/.rels for the package and parent/_rels/name.rels for an existing source part parent/name. The .rels suffix and _rels component must have that case. A source cannot itself be a relationship part. Root markup must be Relationships in the http://schemas.openxmlformats.org/package/2006/relationships namespace, with no root attributes. Direct Relationship children require exactly Id, Type, Target plus optional TargetMode; nested markup, extra attributes and non-whitespace text reject. Comments and whitespace are ignored by the parser. This is a narrow supported subset, not full OPC schema validation.

Ids must match [A-Za-z_][A-Za-z0-9_.-]{0,127} and be unique within each relationship part. A shared10000-relationship budget covers the entire package. Type must be1..2048 non-whitespace printable ASCII characters; its URI syntax, registration and semantic suitability are not verified. Missing TargetMode defaults to Internal; only that exact value is accepted. External, unknown or differently cased modes reject, including legitimate external hyperlinks. No claim that ordinary default export previously fetched those links.

Target is1..2048 unescaped ASCII letters, digits, underscore, dot, slash or hyphen. Percent escapes, Unicode, spaces, URI schemes, queries, fragments, backslashes and authority-style double-leading slashes are unsupported. A leading single slash starts at package root; otherwise resolution starts beside the source part, not beside its .rels file. Dot segments normalize; parent segments may move up but cannot escape package root. Empty components/trailing slash reject. Resolved targets must match an existing nondirectory member with exact case and cannot end in .rels. Relative and root paths from normal openpyxl-generated workbooks are tested. The validator does not follow a relationship graph recursively.

Seven new synthetic methods cover root/source-relative/parent paths with three-byte parser feeds, missing/case-mismatched/escaping targets, unsupported modes/URI forms, duplicate Ids, markup/part naming, count-budget rejection and actual strict CLI success/exit2. New preflight regressions failed against the prior code; all39 product tests now pass, including source replacement/symlink capture, XML/ZIP budgets, literal/range and no-clobber checks. The count fixture patches the budget to0; it does not allocate10001 relationships. Default syntax-only acceptance is separately checked. These tests establish software behavior, not authentic or safe arbitrary documents.

No validation of content types, workbook references to relationship Ids, required relationships, unreachable parts, signature/trust, target content or full OOXML schema. Nonstandard relationship parts not named .rels are outside detection. Existing parser/decompressor resource, central-directory allocation, capture race and hostile-filesystem limitations remain; attribute/string parsing occurs before application length checks. Trusted stable local workbooks only.

Primary references reviewed2026-12-16: https://learn.microsoft.com/en-us/previous-versions/windows/desktop/opc/relationships-overview (relationship source/target/mode and sets), https://learn.microsoft.com/en-us/dotnet/api/system.io.packaging.packagerelationship.targeturi?view=netframework-4.8.1 (source-relative resolution), https://learn.microsoft.com/en-us/dotnet/api/system.io.packaging.packagepart.createrelationship?view=windowsdesktop-11.0 (root-relative internal targets, identifiers and relationship-target restrictions). These are API documentation references, not an assertion of complete standards conformance; linked standards were not copied. Original policy/code/fixtures under existing project MIT; no third-party prose/code or private workbooks redistributed. Pinned openpyxl3.1.5, et-xmlfile2.0.0, defusedxml0.7.1 and their existing MIT/MIT/PSF licenses unchanged. No new dependencies, credentials, source-data freshness or equipment integration.

## Optional conventional content-type policy

Run `python excel_copy.py source.xlsx output.xlsx --strict-content-types` after the pinned installation above. API equivalents: `preflight(source, strict_content_types=True)` and `copy_values(source, output, strict_content_types=True)`. Default False preserves prior behavior. This option can be combined with --strict-relationships. Success exits0 with the existing JSON report; invalid declarations exit2 with stderr and no output file/partial JSON. Source bytes and existing output remain unchanged. Tests create original synthetic workbooks with openpyxl; no private documents are needed.

After existing full captured-source ZIP/CRC/XML checks, strict mode makes a second streaming pass over [Content_Types].xml from the same bounded memory capture, discarding text/element events while retaining at most2000 declarations. No filesystem re-read. It requires exact conventional [Content_Types].xml and xl/workbook.xml paths, the package2006 content-types namespace, attribute-free Types root, direct Default/Override children with exactly Extension/ContentType or PartName/ContentType attributes. Nested markup/non-whitespace text reject. Extensions are1..32 ASCII alphanumerics, compared lowercase; duplicate Default extensions or exact Override paths reject. Overrides require a leading slash and an exact existing nondirectory member. Media strings use the documented implementation's bounded ASCII type/subtype policy, without parameters; this is not complete MIME grammar.

For xl/workbook.xml the resolved type must be application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml. Each direct xl/worksheets/*.xml member must resolve to application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml. An exact Override takes precedence over the lowercase xml Default; absent/wrong types reject before load_workbook. Other part content types are not semantically checked. Arbitrary relocated workbook/worksheet paths, Strict OOXML types, encoded URI aliases, MIME parameters and full part-schema validation are outside this supported subset. It may reject valid OPC documents. This is neither full OPC/OOXML conformance nor proof of content identity, authenticity, safety or workbook completeness. Relationship-Id references remain unverified. Existing parser/decompressor and hostile-resource sandbox limitations remain.

Four new synthetic/actual CLI methods bring the suite to43 tests. They cover valid export, Default fallback/Override precedence, missing manifest/part, duplicates, wrong namespace/attributes/types, pre-loader failure, unchanged input and no-clobber output. A worksheet declared text/plain passes default syntax preflight but rejects in strict mode, demonstrating the semantic gap. Initial local test imports failed because defusedxml was absent; a fresh venv installed all three unchanged pins, pip check and all43 passed. No new dependencies or license changes: original MIT code/fixtures; openpyxl3.1.5 and et-xmlfile2.0.0 MIT, defusedxml0.7.1 PSF2.

Primary references read2026-12-16: https://learn.microsoft.com/en-us/office/open-xml/about-the-open-xml-sdk (updated2025-01-21; ZIP parts, content-type manifest and relationships) and https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-sheets (worksheet part/root and workbook sheet reference). Only technical concepts are paraphrased; no upstream prose/code, ISO standard text, figures or workbooks redistributed. The narrower conventional-path/MIME policy is original. Offline only, no network calls, credentials, rate limits or refreshed source dataset. Keep unchanged pinned dependencies and existing read-only CI.

## Optional worksheet relationship references

Run `python excel_copy.py source.xlsx result.xlsx --strict-sheet-references` after the pinned installation above. APIs preflight and copy_values accept strict_sheet_references=True. This defaults to False; existing flags and default behavior are unchanged. The new option implies the existing strict internal-relationship policy for all named .rels parts. Add --strict-content-types independently if desired. Success retains the existing JSON/exit0; rejected input exits2 with stderr and no partial JSON/output publication. Tests synthesize a one-cell literal workbook; no private workbooks are required.

The policy requires exact xl/workbook.xml and xl/_rels/workbook.xml.rels paths. After the full captured-source ZIP/CRC/XML/internal-relationship pass, it streams those two parts again from the same memory capture using DTD/entity/external-declaration rejection, without a second filesystem read. Event sinks retain a tag stack (at most64 elements), at most10000 unique sheet reference IDs and the existing bounded relationship type map. The workbook root must use the SpreadsheetML2006 main namespace. Each sheet in that namespace must be a direct child of workbook/sheets; at least one sheet is required. Its officeDocument2006 relationships id attribute must match [A-Za-z_][A-Za-z0-9_.-]{0,127}, be nonempty and unique across declared sheets. Every ID must resolve in the workbook relationships to exact type http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet. Referenced targets already must satisfy the implied internal relationship policy and exist as exact nondirectory members. Missing references, duplicate IDs and other sheet relationship types reject before load_workbook.

This worksheet-only supported subset can reject valid OPC packages containing chartsheets/dialogsheets, relocated workbooks or Strict OOXML namespaces. It does not validate sheet names/numeric sheetId, all workbook schema, all relationship semantics, unreachable/unused parts, target XML root/content, content authentication or complete OPC/OOXML conformance. Two distinct relationship IDs may still alias one target; no physical sheet-identity proof is inferred. Existing content-type checks remain a separate option. Source capture/no-clobber and XML/ZIP budgets are preserved; this is not a parser/decompressor CPU-memory or hostile-filesystem sandbox. No network access, credentials, rate limits, external fetching or equipment operations.

Four new synthetic/actual CLI methods bring the suite to47 tests. Fixtures cover valid combined flags, three-byte feeds, missing/empty/absent/duplicate sheet IDs, wrong relationship type before loader, implied target checks, patched relationship budget, source immutability and no-clobber output. The relationship-only policy accepts the malformed sheet-reference fixtures, demonstrating the gap; the new policy rejects them. All47 passed locally on the first functional run in the existing pinned environment; pip check passed. No fresh local installation claim this run. Hosted/deployed evidence is recorded separately in .agent/engineering-status.json.

Primary guidance re-read2026-12-16: https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-sheets and https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/structure-of-a-spreadsheetml-document . These explain workbook/sheets/sheet structure and sheet relationship references. Concepts paraphrased only; no upstream code/prose/standard text, figures or private data copied. Policy/fixtures are original MIT; existing openpyxl3.1.5/et-xmlfile2.0.0 MIT and defusedxml0.7.1 PSF2 pins/licenses unchanged. No source-data freshness or standards certification claimed.

## Referenced worksheet roots

The existing optional --strict-sheet-references flag now also parses every unique referenced worksheet target from the same captured archive before openpyxl runs. The expanded XML root must be exactly {http://schemas.openxmlformats.org/spreadsheetml/2006/main}worksheet. Namespace prefixes are allowed; missing/foreign/Strict namespaces, chartsheet roots and nested worksheet decoys reject. All referenced worksheets are checked, including unselected sheets. A .xml extension or worksheet relationship Type alone does not establish the root. Targets with other suffixes are still parsed as XML. Malformed XML, DTDs/entities/external references reject; streaming nesting is limited to64 elements including the root. Validated literal internal relationship paths are normalized using POSIX path rules, without URI decoding or network access.

```sh
python3 excel_copy.py source.xlsx new-output.xlsx --strict-sheet-references --strict-content-types
```

Installation remains python3 -m pip install -r requirements.txt with the existing pinned dependencies. API copy_values/preflight accept strict_sheet_references=True. Default False and independent strict-content-types behavior remain unchanged. Invalid target roots fail with API ValueError and CLI exit2/stderr/no output; no partial export. Existing source immutability and no-clobber output apply. A valid populated synthetic workbook succeeds; existing output bytes remain intact on refusal. Unique target names are deduplicated and sorted; aliasing distinct IDs is not rejected or authenticated. The complete captured ZIP stream pass has already verified size/CRC and member/total budgets before these extra bounded target parses. No second filesystem read or retained element tree. This is not an OS/parser resource sandbox or full XML/OPC conformance validator.

This policy validates root identity and supported namespace only, not sheetData/child namespaces, attributes, workbook schema, numeric sheetId/name rules, content authenticity or arbitrary unused parts. A correctly named root can still contain unsupported or invalid content. A supported root under a .bin suffix may pass this check when independent content-type policy is omitted; this does not promise successful workbook loading. Packages outside the supported conventional/Transitional subset can reject despite being valid elsewhere. No COM/template/formula-evaluation, device/network operation or field-data validation.

Six new synthetic/actual CLI methods and53 workbook tests pass. Covers foreign/unqualified/Strict/chart roots, nested decoys, namespace prefixes, tiny chunks, unselected sheets, non-XML suffixes, malformed/DTD/deep targets, source immutability and no-clobber output. The initial five-method fixture run produced3 failures and5 errors against the old implementation, demonstrating loader entry and missing target checks. An initial wrong-directory setup command created no files and ran zero tests; it was corrected before the actual regression run. No successful-check claim from that setup failure.

Primary reference read2026-12-17UTC: https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/structure-of-a-spreadsheetml-document (page updated2025-01-14). Its part/root table and worksheet example support the supported worksheet root/namespace distinction. This strict subset and resource budgets are original policy, not full standards conformance. Technical reference linked only, no copied prose/code/figures/standard text. Original MIT implementation/fixtures; unchanged openpyxl3.1.5/et-xmlfile2.0.0 MIT and defusedxml0.7.1 PSF2 dependencies. No API credentials, rates, upstream measurements/publication or dataset refresh.


## Finite numeric literals in strict mode

~~~sh
python excel_copy.py input.xlsx output.xlsx --strict-sheet-references
~~~

The opt-in worksheet check now validates nonempty numeric literal v text before openpyxl loads any referenced worksheet, including unselected sheets. It covers cells with t=n or absent t and no preceding formula f. Decoded text must fit128 characters, use ASCII signed decimal/scientific notation, and convert to a finite Python float. Examples1.25e2, -2, +2, .5 and1. are accepted; NaN, INF, Infinity,1e309, whitespace, underscores and Unicode digits are rejected. Text capture is bounded across parser chunks. XML character references are checked after decoding. Empty/missing v stays blank; formula caches, inline and other cell types keep previous scope. Export still rejects formulas. Default mode retains prior behavior.

This closes demonstrated loss: installed openpyxl3.1.5 could load1e309 as infinity and save it as a blank cell. The check is a narrow original policy, not full OOXML validation or a guarantee of decimal precision, date semantics or physical validity. Nonzero numeric literals that convert to zero are rejected in strict mode; other rounding remains possible. Long otherwise finite literals can be rejected by the128-character policy. Existing source immutability, no-clobber output and ZIP/XML limits remain.

Five new synthetic methods exercise the loss demonstration, rejection before loader, valid forms/defaults, scope, chunk boundaries, unselected sheets and actual CLI0/2. Original MIT code, stdlib math addition; dependency/license/workflow pins unchanged. Primary references read during implementation2026-12-18UTC: https://docs.python.org/3.12/library/math.html#math.isfinite and https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.cellvalues?view=openxml-3.0.1 . The retrieved Microsoft enum body identifies n despite access boilerplate. Installed openpyxl3.1.5 parser inspected; no upstream code/prose or private workbooks redistributed. No live-data, API credential, rate-limit or equipment authorization claims.


## Numeric underflow-to-zero

~~~sh
python excel_copy.py input.xlsx output.xlsx --strict-sheet-references
~~~

In strict mode, existing validated numeric literals whose float conversion yields either sign of zero are rejected if the mantissa contains any nonzero ASCII digit. Examples1e-9999 and2.4e-324 reject before loading; exact zero mantissas such as-0, +0.0, 00.000E-9999 and0e9999 remain accepted regardless of exponent digits. Representable subnormals such as5e-324 remain accepted. The check examines the bounded mantissa after existing lexical/128-character validation, without converting an unbounded exponent to an integer. Existing blank/formula/inline scope, unselected-sheet checks and default mode are unchanged.

Acceptance uses numerical zero, not preservation of its sign. The guard prevents one loss mode; it does not guarantee arbitrary decimal precision, eliminate subnormal rounding or establish full OOXML conformance. Four synthetic methods and actual CLI0/2 bring the suite to83 tests. They cover prior default loss, independent Decimal nonzero references, exact signed/exponent zeros, subnormals, cell reset, one-byte chunks, unselected sheets, early loader refusal, source immutability and no-clobber output. Primary reference read during implementation2026-12-18UTC: https://docs.python.org/3.12/library/decimal.html#decimal.Decimal.is_zero . Decimal string construction and zero classification supply independent test references for selected cases; implementation uses bounded lexical digits. Original code/fixtures, existing MIT and dependency licenses retained; no new imports/dependencies/workflows, upstream prose/code or private workbooks. No live data, credentials or equipment operations.

## Declared ZIP expansion policy

All preflight/export modes reject a member when its declared uncompressed size exceeds 1000 times its declared compressed size, before any member stream opens. Integer multiplication avoids division/rounding. Exactly 1000:1 is admitted by this check. Positive uncompressed size with zero compressed size rejects; empty entries retain integrity checks.

1000:1 is an original resource policy, not a ZIP/XLSX standard requirement or Python recommendation. Highly repetitive legitimate workbooks may reject. Existing archive/member/total budgets, streamed byte counts, size/CRC and XML checks remain necessary because metadata can be false. This cannot bound all CPU/memory use or hostile-document behavior and is not a sandbox. Source immutability and no-clobber output remain unchanged.

Use the existing installation/CLI; no new dependencies/options. Rejection exits2 without partial JSON/output. Run `python -m unittest discover -s tests -p test_zip_ratio.py` for synthetic boundaries, a real high-expansion DEFLATE fixture, early loader refusal and immutable CLI checks. The full suite includes successful real exports.

Technical source ledger: https://docs.python.org/3/library/zipfile.html , ZipInfo.compress_size/file_size and Decompression pitfalls, public documentation reviewed2026-12-20UTC (served Python3.15.3; tested Python3.12). Source documents size metadata/resource pitfalls, not this threshold. Original MIT code/tests; no documentation code copied. Existing pinned dependencies/licenses unchanged. No API credentials, rate limits, equipment access or upstream data refresh.
