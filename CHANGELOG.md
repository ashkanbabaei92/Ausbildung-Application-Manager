# Changelog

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
