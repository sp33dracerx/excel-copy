# Engineering handoff

## Authoritative continuation, range validation, 2026-12-15

Explicit --range selection and recomputed dimension checks are complete. Three added regressions failed before implementation; all 11 behavior/CLI tests passed afterward. Synthetic XLSX XML fixtures underreport dimensions, demonstrating old omission and new default rejection; explicit bounded selection recovers selected values at original coordinates. Source/test blobs match checked local bytes: 910ccc7ea0f602fb472d5a7f27b2fba1922f6892 and 04b2301a9755c4d635626a612698a71466451ec3. Hosted CI passed at 9371c83d2441645cd4dc5ef6977ea6c8a62aceae: https://github.com/sp33dracerx/excel-copy/actions/runs/49680038027 .

Graph completed: current head/instructions -> official openpyxl dimension-reset guidance -> strict range/default rejection contract -> failing-before fixtures -> passing tests/CLI -> byte comparison and hosted CI. Existing pinned MIT dependencies unchanged. Source and no-clobber guarantees preserved. README records exact range grammar, limit and formula-selection scope. Trusted input only; recomputing dimensions scans before bound enforcement and is not a hostile-file resource sandbox. No COM/template fidelity claims. Earlier continuation sections below are historical.

Exact next workbook candidate: XML parser hardening and bounded enumeration with explicit resource-failure tests, after dependency/source review. Next cross-domain engineering candidate is offline Modbus point-map validation with synthetic register layouts; no device reads/writes. Keep shared harness pin 267e7a486c53603aa1c9cbd7271f7582d213281e and no other-owner checkpoint edits. Recent runtime reports were stale and must be verified separately from standalone CI.

## Verified capability, 2026-12-15

Original excel_copy.py exports one selected XLSX sheet's literal values into a new workbook. Eight synthetic unittest cases and real CLI success/failure checks passed locally. Source/test/dependency/license/CI Git blob hashes matched tested local bytes. Hosted CI passed at https://github.com/sp33dracerx/excel-copy/actions/runs/49635643555 . Later documentation runs have independent evidence.

Acceptance: source bytes unchanged; existing/concurrently created output preserved; formulas/errors explicitly rejected; literal equals-prefixed text stays text; dates/booleans and coordinates preserved; missing sheets, bad ZIP, extension and cell bounds fail. No private workbooks used. Initial test invocation from the parent workspace failed import; running the documented command from the repository root passed. Do not interpret a working-directory setup error as product failure.

Source ledger and dependency/license review are in README.md. openpyxl 3.1.5 and et-xmlfile 2.0.0 remain installed dependencies with their upstream MIT notices, not vendored code. Original source uses project MIT identity. Credential/permission settings and account-generated commit identity are unchanged.

Graph: inspect README-only gap -> bounded literal export -> synthetic behavior and actual CLI -> license/privacy review -> byte comparison and hosted CI. Completed for standalone export. No Excel COM, template fidelity, formula calculation, hostile-document sandbox or cross-platform filesystem validation claimed. Hard-link publication requires filesystem support. Incorrect worksheet dimension metadata is a known read-only enumeration limitation.

## Current continuation, 2026-12-15

Shared product registration is complete at 267e7a486c53603aa1c9cbd7271f7582d213281e. Source/test bytes matched checked local hashes. Both new regression methods failed before registration; all 17 harness and 68 toolkit tests passed afterward. Eight actual workbook behavior/CLI tests passed in an isolated local environment; deployed run https://github.com/sp33dracerx/excel-copy/actions/runs/49648388292 published successful venv creation, pinned dependency installation and nonempty product checks. All five consumers deliberately use the reviewed pin. The initial report remained partial only because it consumed the older partial engineering checkpoint. Fresh checkpoint/run evidence is in .agent/engineering-status.json.

The runtime removes publisher credentials from product subprocesses, skips this repository's old global dependency install and cleans the temporary environment. Linux hosted checks do not establish Windows filesystem behavior, template fidelity, formula evaluation or hostile-file safety. No domain-source freshness claimed.

Exact next workbook candidate: explicit range and strict dimension validation with synthetic malformed-dimension fixtures, without changing source or overwrite contracts. Coordinate broader commissioning retest/evidence revision work in the toolkit. Do not redo registration or downgrade shared pins. Preserve other owners' domain checkpoints. Connector403 persists; authorized signed-in browser publication succeeded.
