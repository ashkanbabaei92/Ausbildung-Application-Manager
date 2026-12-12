# Changelog

## Phase 5 - Read-only preflight of the status dry run (2026-12-11, branch `phase5-preflight`)

Still read-only: no migration, no cell/protection/filter/visibility change, no backup, rollback or stamp.
`ApprovedStatusMap` is still empty; the four phase 3b inconsistencies were not touched.

### Added
- `modStatusMigration`: preflight record (`NewPreflight`, `StatusMigrationScanEx`) - AutoFilter vs. applied filter vs.
  table filter (separate states, `Unknown` when the host cannot tell), hidden rows (still read; cause never guessed),
  worksheet and workbook-structure protection, Locked state (All Locked / All Unlocked / Mixed / Unknown), expected /
  actual / read row ranges, independent cell-by-cell row count. Data outside the expected range or a row-count
  mismatch ABORTS the dry run; an empty workbook does not.
- Tests: VBA preflight pure report (84 checks, in `CALLS.txt`) and sheet report (212 checks, 17 scenarios incl. S5);
  Python/UNO snapshot tests independent of the VBA report; `P5_MUTATIONS` (20 mutants, each run on a temporary copy,
  with a control run before and after).

### Fixed
- `TESTS/vba/modTestStatusMigration.bas`: `Private m_Scen As Long` was declared after the first procedure. LibreOffice
  accepts this, Microsoft Excel does not compile it. Moved to the declarations section.
- `TOOLS/lint_vba.py`: new error E012 (module-level declaration after the first Sub/Function/Property) with tests in
  `TESTS/test_tools.py` (negative, positive and whole-repository scans of SRC, VBA and TESTS/vba).
- The pure test "rows read <> size of the range" was masked by the earlier read = classified + skipped check, so the
  mutant that disabled the range-size check survived. The test now builds a record where only that check can fire.

- README, "Phase 5 preflight: manual Excel checklist" (independent audit, 2026-12-12, checked against the code and measured in LibreOffice): step 13 named column B as the abort trigger - only the ID (A) and Status (J) columns are checked; step 4 claimed that the sheet test restores the workbook - it resets the sheet states to neutral, clears `Bewerbungen` A5:U3010 and overwrites `Listen` A5:B54; missing instructions to create the two sheets, to save before each run (`ThisWorkbook.Saved`) and to remove the AutoFilter before creating a table; hidden-row cause in step 8 is exactly `Manual` in Excel; the `SUMPRODUCT(LEN())` checksum replaced by a content printout; `/tmp/t` replaced by any folder. No code changed.

### Known limits
- LibreOffice raises error 423 for `FilterMode` and `ListObjects` -> filter states are `Unknown` there (see README
  "Testing limits", item 7). Not verified in real Microsoft Excel.

## Phase 4 - Read-only dry run of the status migration (2026-12-10)

Base: `bcdec9c` (identical to `origin/main`). **Nothing is migrated and no data is changed.**
The four inconsistencies documented in phase 3b were not touched.

### Added
- `SRC/modStatusMigration.bas` (+ generated `VBA/modStatusMigration.bas`): classifies every status cell of
  `Bewerbungen` as Unchanged / Normalizable / Explicit Mapping / Custom / Unknown / Empty / Ambiguous /
  Target Not In List and returns a report string (`StatusMigrationDryRunReport`). Writes nothing, creates no
  sheet or file. Built-in mapping table `ApprovedStatusMap` is empty (no semantic mapping invented).
  No fuzzy matching; formulas, numbers, errors are Unknown and never proposed.
- `TESTS/vba/modTestStatusMigration.bas`: `TestStatusMigrationPureReport` (361 checks, in `CALLS.txt`) and
  `TestStatusMigrationSheetReport` (184 checks, runs the real scan/report on a synthetic workbook, compares
  the whole workbook before/after; not in `CALLS.txt` because it writes test data).
- `TESTS/test_status_migration.py` (35 tests): static source checks (no write statement, scanner proven
  non-vacuous, no cycle, no status literals, SRC=VBA, empty built-in table); UNO proof from Python that every
  cell/formula/sheet is identical after two real dry runs; row-by-row result check; abort cases (no
  `Bewerbungen`, no `Listen`, missing headers, empty list, invalid mapping); explicit-mapping support;
  10 mutation tests + a control through the same loading path (a mutant that returns empty/errors does not count).
- README section "Status migration dry run"; README manual test now lists the new report.

### Findings while testing
- Test-module compile problem in LibreOffice Basic: a parameter named `label` / a local named `base` made
  the whole module silently uncompilable (every call returned `None`). Found by bisecting; renamed. An empty
  result is treated as failure everywhere.
- A custom list entry that differs from an official status only in case (`ABSAGE`) must not be skipped as
  "official" - it is a collision and makes the value Ambiguous (fixed during development, covered by tests).

### Not done (out of scope, as requested)
Real migration, writing to the Status column, "Geändert am", backup, rollback, report sheet/file,
CRUD changes. Microsoft Excel: NOT tested (not available).

## Phase 3b - Audit of `modStatus`, mutation test fixed, migration plan (2026-12-09)

Base: `7902cee` (clean, identical to `origin/main`). Audit step; **no program code
(`SRC/*.bas`, `VBA/*.bas`) was changed**, no data migration was implemented.

### Findings
- **The old mutation test was a false-confidence risk.** The report that showed
  `replace('"Keine Antwort"', '"Keine Antwort"')` was not what the repository contains:
  `7902cee` replaced it with `'"Keine  Antwort"'` (a double blank, so a real change). The
  test did detect it, but (a) a whitespace-only change is a weak fault, (b) the test only
  asserted `startswith("FAIL")`, so any runtime error of the harness would not have been
  told apart from a detection, and (c) there was no control proving that the same loading
  path PASSES for the unchanged source.
- `APP_DEFAULT_STATUS`: a `Const` that refers to another module's constant does not compile
  in LibreOffice Basic (tested 3 ways); `Function` stays. Details: README design decision 3.
- Custom statuses: behaviour measured, four inconsistencies documented (README), none fixed.

### Changed (tests and docs only)
- `TESTS/test_status.py`: mutation tests rewritten.
  - Mutations replace an official status by a visibly different wrong name:
    `"Keine Antwort"` -> `"Keine Antwrt"`, `"Absage"` -> `"Absgae"`, `"Zur" & ChrW(252) &
    "ckgezogen"` -> `"Zur" & "u" & "ckgezogen"` (3 parametrised tests).
  - Each asserts that the target text occurs exactly once, that the text really changed, that
    the result starts with `FAIL` **and names the broken status**.
  - New control test: the unchanged `modStatus` loaded through the same path must `PASS`.
  - New: 2 mutations of `modApplications` (closed check ignores the sheet; status list
    ignores the sheet) must make the custom-status test `FAIL`; control for that path.
  - New: `test_cross_module_const_is_not_possible_in_libreoffice_basic`.
  - New: `test_custom_status_behaviour_with_edited_listen`.
- `TESTS/vba/modTestStatus.bas`: `TestStatusReport` 237 -> 238 checks (`APP_DEFAULT_STATUS =
  modStatus.STATUS_APPLIED`); new `TestCustomStatusSheetReport` (45 checks, needs the sheets
  `Bewerbungen`/`Listen`, therefore not in `CALLS.txt`).
- README: design decision 3 rewritten with the evidence; new sections "Custom statuses and the
  sheet Listen" and "Plan: migration of old status values (NOT implemented)".

### Proof of the mutation test (performed by hand, in place, then restored)
`STATUS_NO_RESPONSE = "Keine Antwrt"` in `SRC/modStatus.bas` + rebuild: `TestStatusReport`
-> `FAIL` with 18 failed checks, runner exit status 1. Original restored: SHA-256 of
`SRC/modStatus.bas` and `VBA/modStatus.bas` identical to before, `PASS: 237 checks`.
While developing the custom-status mutations one run returned an EMPTY result (runtime error
in the test helper, not a failed check). That is not a detection; the helper was fixed
(`StatusInRow` no longer raises) and the pytest assertion requires `FAIL`.

### Not done (out of scope, as requested)
Migration of Excel data, cell/sheet changes, CRUD rewrite, rollback system, renaming or
removing statuses. Microsoft Excel: NOT tested (not available).

## Phase 3 - Central status module `modStatus` (2026-12-09)

Base: `0caa4f3` (clean, identical to `origin/main`).

### Problem
The default status list lived in `modApplications.DefaultStatuses`, the closed list
in `DefaultClosedStatuses` (separate literals), and `"Entwurf"` / `"Zusage"` /
`"Absage"` were hard-coded in `modValidation` and in five places of `modApplications`.

### Added
- `SRC/modStatus.bas` (+ generated `VBA/modStatus.bas`): the 10 official statuses
  (unchanged names and order), open/closed split, `OfficialStatuses`,
  `OfficialClosedStatuses`, `OfficialOpenStatuses`, `IsOfficialStatus`,
  `IsOfficialClosedStatus`, `IsOfficialOpenStatus`, `IsDraftStatus`, `IsDecisionStatus`,
  `CanonicalStatus`, `InitialStatusFor`, constants `STATUS_*` and umlaut functions
  `StatusConfirmation/Inquiry/Interview/Withdrawn`. Depends only on `modUtilities`.
- `TESTS/vba/modTestStatus.bas`: `TestStatusReport` (237 pure checks, in `CALLS.txt`) and
  `TestStatusSheetReport` (worksheet checks of `AddApplication`, `SetApplicationStatus`,
  `PrepareNewApplicationRow`).
- `TESTS/test_status.py`: 18 pytest tests (static: independent expected list, no status
  literals in other modules, no cycle, SRC/VBA in sync; LibreOffice: both VBA reports,
  sheet content, mutation test).

### Changed (behaviour preserved)
- `modApplications`: `DefaultStatuses` / `DefaultClosedStatuses` return the `modStatus`
  lists; `AddApplication` uses `InitialStatusFor`; `SetApplicationStatus` uses
  `IsDraftStatus` / `IsDecisionStatus`; `PrepareNewApplicationRow` uses `STATUS_DRAFT`.
- `modValidation.ValidateApplicationRecord`: draft rule uses `modStatus.IsDraftStatus`;
  the message text is unchanged.
- `modApplications.APP_DEFAULT_STATUS`: `Const` -> parameterless `Function`, same value
  (see README "Design decisions" no. 3; unused elsewhere in the repository).
- `TESTS/test_calendar_sheet_lo.py`: `modStatus` added to the module lists of the
  LibreOffice sessions (required because `modApplications` now references it).
- README: `modStatus` section; module count five -> six.

### Dependent modules
`modApplications`, `modValidation` -> `modStatus` -> `modUtilities`.

### Not done (out of scope)
Migration of old status values in Excel data, sheet/database changes, CRUD rewrite,
transactional rollback, full mutation testing.

### Tests actually run
- Baseline before the change: pytest 142 passed / 1 skipped (`jdatetime` not installed),
  runner 100023 / 123 / 55 checks PASS.
- After: build OK (6 modules), lint 0 errors / 0 warnings, pytest 160 passed / 1 skipped,
  runner 100023 / 123 / 55 / 237 checks PASS.
- Two hand-made mutations of `modStatus` ("Keine  Antwort" with double blank; "Keine
  Antwort" removed from the closed list): both detected.
- Microsoft Excel: NOT tested (not available).

## Phase 2c-1 - Fix `JalaliText` (#NAME?) in the application sheet (2026-12-09)

### Problem
`modApplications` wrote `=IF(RC[-1]="","",JalaliText(RC[-1]))` into column N, but no
module defined `JalaliText`, so Excel showed `#NAME?` (reproduced in LibreOffice by a
test that loads the workbook without the new module).

### Added
- `SRC/modCalendarSheet.bas` (+ generated `VBA/modCalendarSheet.bas`):
  `JalaliText(dateValue [, format [, persianDigits]])` worksheet function and
  `TryJalaliText` core. Reuses `modValidation.ParseDateFlexible` (input) and
  `modCalendar.FormatJalaliFromDate` (output); no calendar logic duplicated.
  Empty -> `""`, invalid -> `#VALUE!`, Persian/Arabic digits accepted, `#N/A` etc. passed through.
- `modApplications.JalaliFormulaR1C1()` - single source of the formula text.
- `TESTS/vba/modTestSheet.bas` - 55 VBA-level checks (listed in `CALLS.txt`) and a helper that
  writes applications through the real code path.
- `TESTS/test_calendar_sheet_lo.py` - 115 pytest tests with real cell formulas in
  LibreOffice Calc; expected values from `TESTS/jalali_reference.py`.

### Changed
- `modApplications.WriteJalaliFormula` uses `JalaliFormulaR1C1()` (formula text unchanged).
- README: usage of `JalaliText`, LibreOffice-vs-Excel differences, manual Excel test.

### Tests actually run
- Build OK (5 modules), lint 0 errors / 0 warnings, pytest 143 passed, LibreOffice runner:
  `CalendarSelfTestReport` 100023, `TestCoreReport` 123, `TestCalendarSheetReport` 55 checks PASS.
- Mutation check of the new module (6 hand-made faults: invalid->empty, no invisible-char
  cleanup, digit flag ignored, empty->error, blank->error, wrong default format): all 6 detected.
- Microsoft Excel: NOT tested (not available). See README "Testing limits".

## Phase 2a - Calendar module and build pipeline (2026-12-08)

The repository contained only README.md / .gitattributes at the start of this
session (the earlier session's files had never been committed), so everything
below was re-created from scratch.

### Added
- `TESTS/jalali_reference.py` - Python reference (jalaali-js 1.2.7 algorithm and
  break table). Verified against `jdatetime` for every day 1925-2100.
- `SRC/modCalendar.bas` - VBA port (all required functions + extras).
- `TOOLS/build_vba.py`, `TOOLS/lint_vba.py`, `TOOLS/vbacommon.py`.
- `TESTS/lo_vba_runner.py` - runs VBA modules in LibreOffice via UNO.
- `TESTS/test_jalali_reference.py`, `TESTS/test_tools.py`.

### Tests actually run
- Python reference vs jdatetime: pass.
- modCalendar in LibreOffice Basic (VBA mode): 100,023 checks pass; a mutated
  module (wrong break table / leap count) is detected and fails.
- Microsoft Excel compile/run: NOT tested (no Excel available).
