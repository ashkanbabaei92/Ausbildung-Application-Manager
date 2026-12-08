"""Reference implementation of the Jalali (Persian) calendar.

Algorithm: Borkowski / Jalaali "breaks" algorithm (jalaali-js by Behrang
Noruzi Niya, based on Kazimierz M. Borkowski's work).  Valid for Jalali
years -61 .. 3177 (table copied verbatim from jalaali-js 1.2.7).  The VBA port in SRC/modCalendar.bas follows this code
step by step.
"""
from __future__ import annotations

BREAKS = [-61, 9, 38, 199, 426, 686, 756, 818, 1111, 1181, 1210,
          1635, 2060, 2097, 2192, 2262, 2324, 2394, 2456, 3178]

MIN_YEAR = -61
MAX_YEAR = 3177


def _div(a: int, b: int) -> int:
    """Integer division truncating toward zero (jalaali-js '~~(a/b)').
    Identical to the VBA integer-division operator '\\'."""
    q = abs(a) // abs(b)
    return q if (a >= 0) == (b > 0) else -q


def _mod(a: int, b: int) -> int:
    """Remainder with the sign of the dividend (jalaali-js 'mod').
    Identical to the VBA 'Mod' operator."""
    return a - _div(a, b) * b


def jal_cal(jy: int):
    """Return (leap, gy, march): leap = years since last leap year (0 = leap),
    gy = Gregorian year of Nowruz, march = day of March of Nowruz."""
    if jy < BREAKS[0] or jy >= BREAKS[-1]:
        raise ValueError("Invalid Jalali year %d" % jy)
    bl = len(BREAKS)
    gy = jy + 621
    leap_j = -14
    jp = BREAKS[0]
    jump = 0
    for i in range(1, bl):
        jm = BREAKS[i]
        jump = jm - jp
        if jy < jm:
            break
        leap_j += _div(jump, 33) * 8 + _div(_mod(jump, 33), 4)
        jp = jm
    n = jy - jp
    leap_j += _div(n, 33) * 8 + _div(_mod(n, 33) + 3, 4)
    if _mod(jump, 33) == 4 and jump - n == 4:
        leap_j += 1
    leap_g = _div(gy, 4) - _div((_div(gy, 100) + 1) * 3, 4) - 150
    march = 20 + leap_j - leap_g
    if jump - n < 6:
        n = n - jump + _div(jump + 4, 33) * 33
    leap = _mod(_mod(n + 1, 33) - 1, 4)
    if leap == -1:
        leap = 4
    return leap, gy, march


def is_leap_jalali_year(jy: int) -> bool:
    return jal_cal(jy)[0] == 0


def jalali_month_length(jy: int, jm: int) -> int:
    if jm <= 6:
        return 31
    if jm <= 11:
        return 30
    return 30 if is_leap_jalali_year(jy) else 29


def g2d(gy: int, gm: int, gd: int) -> int:
    d = (_div((gy + _div(gm - 8, 6) + 100100) * 1461, 4)
         + _div(153 * (_mod(gm + 9, 12)) + 2, 5) + gd - 34840408)
    d = d - _div(_div(gy + 100100 + _div(gm - 8, 6), 100) * 3, 4) + 752
    return d


def d2g(jdn: int):
    j = 4 * jdn + 139361631
    j = j + _div(_div(4 * jdn + 183187720, 146097) * 3, 4) * 4 - 3908
    i = _div(_mod(j, 1461), 4) * 5 + 308
    gd = _div(_mod(i, 153), 5) + 1
    gm = (_mod(_div(i, 153), 12)) + 1
    gy = _div(j, 1461) - 100100 + _div(8 - gm, 6)
    return gy, gm, gd


def j2d(jy: int, jm: int, jd: int) -> int:
    _leap, gy, march = jal_cal(jy)
    return g2d(gy, 3, march) + (jm - 1) * 31 - _div(jm, 7) * (jm - 7) + jd - 1


def d2j(jdn: int):
    gy = d2g(jdn)[0]
    jy = gy - 621
    leap, _gy, march = jal_cal(jy)
    jdn1f = g2d(gy, 3, march)
    k = jdn - jdn1f
    if k >= 0:
        if k <= 185:
            return jy, 1 + _div(k, 31), _mod(k, 31) + 1
        k -= 186
    else:
        jy -= 1
        k += 179
        if leap == 1:
            k += 1
    return jy, 7 + _div(k, 30), _mod(k, 30) + 1


def gregorian_to_jalali(gy: int, gm: int, gd: int):
    return d2j(g2d(gy, gm, gd))


def jalali_to_gregorian(jy: int, jm: int, jd: int):
    return d2g(j2d(jy, jm, jd))


def is_valid_jalali(jy: int, jm: int, jd: int) -> bool:
    return (MIN_YEAR <= jy < MAX_YEAR and 1 <= jm <= 12
            and 1 <= jd <= jalali_month_length(jy, jm))
