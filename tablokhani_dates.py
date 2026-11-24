"""Jalali (Solar Hijri) date helpers and filename sanitising for the Tablokhani exporter.

Kept free of third-party imports so it can be unit-checked on its own.

The conversion is a faithful port of the jalaali-js algorithm by Behrang Noruzi Niya
(MIT licence), which is the same arithmetic used by ``jdatetime`` / ``persiantools``.
"""

from __future__ import annotations

import re
from datetime import datetime
from typing import Tuple

__all__ = [
    "JALALI_MONTHS",
    "FOLDER_STAMP_TEMPLATE",
    "FILE_STAMP_TEMPLATE",
    "gregorian_to_jalali",
    "format_jalali",
    "jalali_date",
    "safe_filename",
]

JALALI_MONTHS = (
    "فروردین",
    "اردیبهشت",
    "خرداد",
    "تیر",
    "مرداد",
    "شهریور",
    "مهر",
    "آبان",
    "آذر",
    "دی",
    "بهمن",
    "اسفند",
)

# Jalali stamps. Both default to the same shape as the original project's
# ``20231119_143000`` example, only in the Jalali calendar: ``14050829_143000``.
FOLDER_STAMP_TEMPLATE = "{Y}{m}{d}_{H}{M}{S}"
FILE_STAMP_TEMPLATE = "{Y}{m}{d}_{H}{M}{S}"

_BREAKS = (
    -61,
    9,
    38,
    199,
    426,
    686,
    756,
    818,
    1111,
    1181,
    1210,
    1635,
    1701,
    1932,
    2117,
    2164,
)

_WINDOWS_INVALID = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def _div(a: int, b: int) -> int:
    """Integer division truncated toward zero (JavaScript's ``~~(a / b)``)."""
    q = abs(a) // abs(b)
    return q if (a < 0) == (b < 0) else -q


def _mod(a: int, b: int) -> int:
    return a - _div(a, b) * b


def _jal_cal(jy: int, without_leap: bool = False) -> Tuple[int, int, int]:
    """Return ``(leap, gregorian_year, march_day)`` for a Jalali year."""
    bl = len(_BREAKS)
    gy = jy + 621
    leap_j = -14
    jp = _BREAKS[0]
    if jy < jp or jy >= _BREAKS[-1]:
        raise ValueError(f"Invalid Jalaali year {jy}")

    jump = 0
    for i in range(1, bl):
        jm = _BREAKS[i]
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

    leap = 0
    if not without_leap:
        if jump - n < 6:
            n = n - jump + _div(jump + 4, 33) * 33
        leap = _mod(_mod(n + 1, 33) - 1, 4)
        if leap == -1:
            leap = 4

    return leap, gy, march


def _g2d(gy: int, gm: int, gd: int) -> int:
    """Gregorian date -> Julian day number."""
    d = (
        _div((gy + _div(gm - 8, 6) + 100100) * 1461, 4)
        + _div(153 * _mod(gm + 9, 12) + 2, 5)
        + gd
        - 34840408
    )
    d = d - _div(_div(gy + 100100 + _div(gm - 8, 6), 100) * 3, 4) + 752
    return d


def _d2g(jdn: int) -> Tuple[int, int, int]:
    """Julian day number -> Gregorian ``(year, month, day)``."""
    j = 4 * jdn + 139361631
    j = j + _div(_div(4 * jdn + 183187720, 146097) * 3, 4) * 4 - 3908
    i = _div(_mod(j, 1461), 4) * 5 + 308
    gd = _div(_mod(i, 153), 5) + 1
    gm = _mod(_div(i, 153), 12) + 1
    gy = _div(j, 1461) - 100100 + _div(8 - gm, 6)
    return gy, gm, gd


def gregorian_to_jalali(gy: int, gm: int, gd: int) -> Tuple[int, int, int]:
    """Convert a Gregorian date to ``(jalali_year, jalali_month, jalali_day)``."""
    jdn = _g2d(gy, gm, gd)
    gy2 = _d2g(jdn)[0]
    jy = gy2 - 621
    leap, _, march = _jal_cal(jy, False)
    jdn1f = _g2d(gy2, 3, march)

    k = jdn - jdn1f
    if k >= 0:
        if k <= 185:
            jm = 1 + _div(k, 31)
            jd = _mod(k, 31) + 1
            return jy, jm, jd
        k -= 186
    else:
        jy -= 1
        k += 179
        if leap == 1:
            k += 1

    jm = 7 + _div(k, 30)
    jd = _mod(k, 30) + 1
    return jy, jm, jd


def jalali_date(dt: datetime) -> str:
    """Return ``YYYY-MM-DD`` in the Jalali calendar, e.g. ``1405-08-29``."""
    jy, jm, jd = gregorian_to_jalali(dt.year, dt.month, dt.day)
    return f"{jy:04d}-{jm:02d}-{jd:02d}"


def format_jalali(dt: datetime, template: str) -> str:
    """Render ``dt`` through a Jalali-aware template.

    Tokens: ``{Y}`` Jalali year, ``{m}`` month (2 digits), ``{d}`` day (2 digits),
    ``{H}``/``{M}``/``{S}`` time parts, ``{B}`` Jalali month name.
    """
    jy, jm, jd = gregorian_to_jalali(dt.year, dt.month, dt.day)
    return template.format(
        Y=f"{jy:04d}",
        m=f"{jm:02d}",
        d=f"{jd:02d}",
        H=f"{dt.hour:02d}",
        M=f"{dt.minute:02d}",
        S=f"{dt.second:02d}",
        B=JALALI_MONTHS[jm - 1],
    )


def safe_filename(text: str, max_len: int = 80) -> str:
    """Make ``text`` safe as a Windows/Linux file or sheet name."""
    cleaned = _WINDOWS_INVALID.sub("_", text or "")
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len].rstrip(" ._")
    return cleaned or "table"


if __name__ == "__main__":  # quick manual check: python tablokhani_dates.py
    from datetime import datetime as _dt

    for iso in ("2023-11-19", "2024-03-20", "2025-03-21", "2026-11-20"):
        d = _dt.fromisoformat(iso)
        print(iso, "->", jalali_date(d), format_jalali(d, FOLDER_STAMP_TEMPLATE))
