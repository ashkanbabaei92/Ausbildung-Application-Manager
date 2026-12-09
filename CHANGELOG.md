# Changelog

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
