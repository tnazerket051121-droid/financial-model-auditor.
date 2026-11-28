"""
fmt.py — безопасное форматирование результатов для сайта, бота и отчётов.

Любое значение, которое не является конечным числом (None, NaN, текст «n/a», ошибка
Excel «#N/A», bool), выводится как «н/д» — форматирование никогда не падает.
"""
import math

NA = "н/д"
MINUS = "−"


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)


def as_number(v):
    """Число или None. Принимает и numpy-числа."""
    try:
        import numpy as np
        if isinstance(v, np.generic):
            v = v.item()
    except ImportError:                       # pragma: no cover
        pass
    return float(v) if is_number(v) else None


def _out(s, typographic):
    s = s.replace(",", " " if typographic == "thin" else " ")
    return s.replace("-", MINUS) if typographic else s


def fmt_num(v, digits=1, signed=False, typographic=True, na=NA):
    """1234.5 -> '1 234.5'; signed=True -> '+1 234.5'; не число -> 'н/д'."""
    x = as_number(v)
    if x is None:
        return na
    return _out(f"{x:{'+' if signed else ''},.{digits}f}", typographic)


def fmt_pct(v, digits=1, signed=False, typographic=True, na=NA):
    """0.2282 -> '22.8%'; не число -> 'н/д'."""
    x = as_number(v)
    if x is None:
        return na
    return _out(f"{x:{'+' if signed else ''}.{digits}%}", typographic)


def fmt_money(v, unit="", digits=1, signed=False, typographic=True, na=NA):
    """99.77, 'KZT bn' -> '99.8 KZT bn'; не число -> 'н/д' (без единиц)."""
    s = fmt_num(v, digits, signed, typographic, na)
    return f"{s} {unit}" if unit and s != na else s


def fmt_years(v, digits=2, na=NA):
    x = as_number(v)
    return na if x is None else f"{x:.{digits}f} лет"


def fmt_g(v, digits=4, na=NA):
    """Короткое число: 0.85 -> '0.85', 135.0 -> '135'."""
    x = as_number(v)
    return na if x is None else _out(f"{x:,.{digits}g}", True)
