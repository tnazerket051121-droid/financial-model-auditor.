"""fmt.py: форматирование никогда не падает; не число -> «н/д»."""
import math

import numpy as np
import pytest

from fmt import NA, as_number, fmt_g, fmt_money, fmt_num, fmt_pct, fmt_years

BAD = [None, float("nan"), float("inf"), "n/a", "#N/A", "Err:502", "", True, [1], {"x": 1}]


@pytest.mark.parametrize("v", BAD, ids=repr)
def test_not_a_number_gives_na(v):
    assert as_number(v) is None
    assert fmt_num(v) == fmt_pct(v) == fmt_money(v, "USD m") == fmt_years(v) == fmt_g(v) == NA


def test_numbers():
    assert fmt_pct(0.22817) == "22.8%"
    assert fmt_pct(-0.009) == "−0.9%"
    assert fmt_num(-1234.56) == "−1 234.6"
    assert fmt_num(5, 2, signed=True) == "+5.00"
    assert fmt_num(-5, 1, signed=True, typographic=False) == "-5.0"    # ASCII для дельты st.metric
    assert fmt_money(99.77, "KZT bn") == "99.8 KZT bn"
    assert fmt_years(6.768) == "6.77 лет"
    assert fmt_pct(np.float64(0.5)) == "50.0%" and as_number(np.int64(3)) == 3.0
    assert math.isclose(as_number(0.1), 0.1)
