## Runtime diagnostic privacy

- Replace raw CLI runtime exception text with one fixed failure diagnostic, preserving exit2, API details, successful output and no-clobber behavior.
- Add four actual CLI methods and align nine existing CLI stderr assertions; validation/API assertions remain.

## Unreleased: ZIP expansion preflight

- Reject declared member expansion above1000:1 before opening ZIP member streams in every mode. Positive size with zero compressed size rejects.
- Add three tests covering exact metadata boundaries, real expansion, early refusal, CLI0/2 contract and immutable/no-clobber behavior. Existing full-suite success checks remain.
- This original resource policy can reject legitimate highly repetitive files; it is not a ZIP standard requirement or a hostile-document sandbox.

# Changelog

## Unreleased underflow guard

- Strict numeric validation rejects nonzero mantissas that convert to zero; exact zeros, representable subnormals and previous/default scope remain.
- Four new synthetic and actual CLI methods bring the workbook suite to83 passing tests. No dependency, license or workflow changes.


## Unreleased

- Under strict-sheet-references, reject unsupported or nonfinite numeric literal text before loading; cap capture at128 characters. Preserve default behavior, blank cells and formula-cache scope.
- Add five synthetic regression methods, including actual CLI0/2, unselected-sheet validation and source/no-clobber checks;79 workbook tests pass locally.


## Canonical Boolean literal policy

Extend optional strict-sheet-references to require decoded0/1 Boolean literal values before loading. Preserve missing-value blanks, default behavior and formula-cache preflight scope; refuse empty/alternate/noncanonical literals and Boolean inline content. Five synthetic/actual CLI methods;74 workbook tests pass. No full schema/evaluation/authenticity claim; source/no-clobber/dependencies/licenses/workflows unchanged.

## Optional cell child ambiguity checks

Extend strict-sheet-references with singleton/direct namespace checks for f/v/is, inline conflicts, formula-before-cache order and scalar leaf markup. Five synthetic/actual CLI methods;69 product tests. Default export, immutability/no-clobber, dependency/license/workflow contracts unchanged. No type/formula/full schema/authenticity claim.

## Explicit worksheet coordinate consistency

Extend optional strict-sheet-references with explicit canonical row indices/A1 cell references, grid bounds, matching containing rows and increasing unique row/column order. Five synthetic/actual CLI methods;64 workbook tests. Default/source/no-clobber behavior and dependencies/licenses unchanged. Narrow supported subset can reject valid omitted/inferred-coordinate packages; no full schema guarantee.

## Supported worksheet child structure

Extend optional strict-sheet-references to enforce main2006 sheetData/row/c namespace and direct ancestry, at most one table and row/cell-only direct table children. Six new regression/actual CLI methods;59 product tests. Defaults, dependencies, licensing and source/no-clobber behavior unchanged. Missing tables and other schema semantics remain outside this bounded policy.

## Referenced worksheet root validation

Extend optional strict-sheet-references to parse every referenced worksheet target, require the supported worksheet root/namespace and reject malformed/DTD/deep target XML before openpyxl. Six new methods;53 workbook tests. Default behavior, dependencies and licenses unchanged. No full schema/authenticity/sandbox claim.

## Optional relationship checks

Add --strict-relationships and matching keyword APIs for a bounded streaming internal-only relationship policy. Resolve source/root-relative targets, require existing exact-case members, reject external/unsupported URI forms and duplicate Ids, and enforce a shared relationship count budget. Defaults preserve prior behavior. Seven synthetic/CLI methods;39 product tests. No full OPC/OOXML schema or hostile-document guarantee.

## 0.6.0

Capture one bounded source image in memory and use it for both ZIP/XML validation and workbook parsing. Reject observed descriptor metadata/length changes during capture; retain no-clobber output and existing budgets. Five new replacement/mutation/cleanup/CLI methods;32 product tests. Capture consistency does not establish atomicity or authenticity against concurrent writers.

## 0.5.0

Strict incremental XML/.rels preflight rejects DTD/entity declarations and malformed XML before workbook parsing. Pin defusedxml0.7.1 and require its openpyxl parser backend, preserving ZIP budgets and output/source contracts. Five new synthetic/CLI methods;27 product tests. Named-part policy and backend checks do not establish a hostile-document sandbox or stable-source protection.

## 0.4.0

Read all ZIP member streams before workbook parsing with bounded requests, per-member/aggregate returned-byte budgets and size/CRC comparisons. Five new synthetic/CLI methods; 22 product tests total. Returned stream consistency is not authenticity, unrestricted expansion validation or an XML sandbox.

## 0.3.0

ZIP metadata preflight before workbook parsing: fixed file/member/declared-size budgets, encryption-bit and ambiguous-name rejection. Six new synthetic/CLI methods; all 17 product tests pass. Metadata policy does not establish actual expansion or hostile-XML safety.

## 0.2.0

Explicit bounded --range export with preserved coordinates and recomputed worksheet dimensions. Full-sheet export rejects missing/underreported dimensions. Three failing-before regressions added; 11 product tests pass. No source overwrite, dependency or license changes.

## 0.1.0

Original non-destructive literal-value XLSX export, explicit sheet selection, formula/error rejection, atomic no-clobber output, eight synthetic tests and standalone read-only CI. Shared hourly product registration remains pending.

## Optional content-type validation

Add --strict-content-types and matching API keyword for conventional workbook/worksheet declaration checks over the existing captured bytes. Default behavior unchanged; reject duplicate/missing/mismatched declarations before loading. Four new synthetic/actual CLI methods;43 product tests. No full OPC conformance, authentication or hostile-resource sandbox claim.

## Optional sheet reference validation

Add --strict-sheet-references and API keyword, implying existing internal relationship checks and requiring each declared worksheet reference to resolve uniquely by ID to a worksheet relationship type. Conventional paths/namespaces only; no full OPC conformance or target authenticity. Four new synthetic/actual CLI methods;47 product tests, unchanged dependencies/licenses and default behavior.
