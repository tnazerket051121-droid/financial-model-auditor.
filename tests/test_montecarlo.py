"""montecarlo.py: диапазоны, отбор, план, метамодель — без LibreOffice."""
import numpy as np
import pytest

import market_data as md
import montecarlo as mc


@pytest.fixture(scope="module")
def market():
    return md.load(offline=True)          # тесты не ходят в сеть: только кэш


def test_ranges_sources(info, market):
    rs = {r["label"].strip(): r for r in mc.ranges(info, market)}
    assert "Project discount rate / WACC" not in rs          # мёртвый рычаг не разыгрываем
    brent = rs["Scenario multiplier"]
    q = md.change_quantiles(market, "brent")
    assert brent["source"] == "рыночные данные"
    assert (brent["lo"], brent["peak"], brent["hi"]) == pytest.approx((1 + q["p10"], 1 + q["p50"], 1 + q["p90"]))
    assert rs["USD/KZT multiplier"]["source"] == "рыночные данные"
    capex = rs["Development and sustaining CAPEX multiplier"]
    assert capex["source"] == "из модели" and (capex["lo"], capex["hi"]) == pytest.approx((0.9, 1.15))
    # без рыночных данных — всё из модели
    assert all(r["source"] == "из модели" for r in mc.ranges(info, None))


def test_select_keeps_market(info, market):
    rs = mc.ranges(info, market)
    torn = [dict(id=r["id"], swing=i) for i, r in enumerate(rs)]     # «рыночные» нарочно слабые
    chosen, excluded = mc.select(rs, torn, top_k=3)
    assert {r["market"] for r in chosen} >= {"brent", "usdkzt"}
    assert len(chosen) + len(excluded) == len(rs)


def test_design_covers_ranges_and_rounds(info, market):
    rs = mc.ranges(info, market)
    X = mc.design(rs, 60)
    for j, r in enumerate(rs):
        assert X[:, j].min() >= r["lo"] - 1e-9 and X[:, j].max() <= r["hi"] + 1e-9
        if r["discrete"]:
            assert np.all(X[:, j] == np.round(X[:, j]))


def test_metamodel_recovers_known_function(info, market):
    rs = mc.ranges(info, market)[:5]
    X = mc.design(rs, 80)
    Z = mc._scale(X, rs)
    y = 100 + 50 * Z[:, 0] - 30 * Z[:, 1] ** 2 + 10 * Z[:, 2] * Z[:, 3]
    is_test = np.zeros(80, bool); is_test[-16:] = True
    mm = mc.fit(X, y, is_test, rs)
    assert mm["kind"] == "quadratic" and mm["r2"] > 0.999999
    Xs, npv, _ = mc.simulate(mm, rs, n=5000)
    assert npv.shape == (5000,) and 0 <= mc.stats(npv)["prob_npv_neg"] <= 1
