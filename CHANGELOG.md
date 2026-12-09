# Changelog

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
