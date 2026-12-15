# Engineering handoff

## Verified capability, 2026-12-15

Original excel_copy.py exports one selected XLSX sheet's literal values into a new workbook. Eight synthetic unittest cases and real CLI success/failure checks passed locally. Source/test/dependency/license/CI Git blob hashes matched tested local bytes. Hosted CI passed at https://github.com/sp33dracerx/excel-copy/actions/runs/49635643555 . Later documentation runs have independent evidence.

Acceptance: source bytes unchanged; existing/concurrently created output preserved; formulas/errors explicitly rejected; literal equals-prefixed text stays text; dates/booleans and coordinates preserved; missing sheets, bad ZIP, extension and cell bounds fail. No private workbooks used. Initial test invocation from the parent workspace failed import; running the documented command from the repository root passed. Do not interpret a working-directory setup error as product failure.

Source ledger and dependency/license review are in README.md. openpyxl 3.1.5 and et-xmlfile 2.0.0 remain installed dependencies with their upstream MIT notices, not vendored code. Original source uses project MIT identity. Credential/permission settings and account-generated commit identity are unchanged.

Graph: inspect README-only gap -> bounded literal export -> synthetic behavior and actual CLI -> license/privacy review -> byte comparison and hosted CI. Completed for standalone export. No Excel COM, template fidelity, formula calculation, hostile-document sandbox or cross-platform filesystem validation claimed. Hard-link publication requires filesystem support. Incorrect worksheet dimension metadata is a known read-only enumeration limitation.

## Exact next node

Register excel-copy in the shared harness with dependency installation in an isolated environment and nonempty passing/failing product regressions. Test shared harness and toolkit, publish source, deliberately update all five consumer pins, then inspect deployed product reports before removing legacy partial classification. Do not modify other owners' domain checkpoints. Current shared pin is 183a5548be3ff19f653e51836e722d5423067700.

Keep engineering/runtime partial until that deployment is verified. Preserve broader toolkit backlog. Subsequent candidates are explicit range selection and strict dimension validation, then template support only with a defined fidelity contract. Maximum three substantive nodes and two repair attempts per failed node. Connector mutation returned 403; authorized signed-in browser publication worked; do not repeat identical access denials.
