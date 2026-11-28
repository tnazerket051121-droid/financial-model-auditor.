"""levers.py: поиск рычагов на модели Aksai North."""
import pytest

import recalc


def test_finds_known_levers(by_label):
    for name in ["First oil delay", "Scenario multiplier", "USD/KZT multiplier",
                 "2P Recoverable Reserves", "Development and sustaining CAPEX multiplier",
                 "Project discount rate / WACC", "Inflation adjustment"]:
        assert name in by_label, name


def test_shock_rules_match_recalc(by_label):
    # те же правила, что в ручном recalc.LEVERS
    brent, fx = by_label["Scenario multiplier"], by_label["USD/KZT multiplier"]
    assert (brent["kind"], brent["mode"], brent["target"]) == \
        ("curve_multiplier", "mult", recalc.LEVERS["oil_price"]["cells"][0])
    assert fx["target"] == recalc.LEVERS["fx"]["cells"][0]
    capex = by_label["Development and sustaining CAPEX multiplier"]
    assert (capex["mode"], capex["target"]) == ("mult", recalc.LEVERS["capex"]["cells"][0])
    res = by_label["2P Recoverable Reserves"]
    assert (res["mode"], res["target"]) == ("mult", recalc.LEVERS["reserves"]["cells"][0])
    delay = by_label["First oil delay"]
    assert (delay["kind"], delay["mode"], delay["target"]) == \
        ("years", "add", recalc.LEVERS["first_oil_delay"]["cells"][0])


def test_values_and_ranges(by_label):
    v = by_label["2P Recoverable Reserves"]["values"]
    assert (v["down"]["mean"], v["base"]["mean"], v["up"]["mean"]) == (135, 160, 185)
    rng = by_label["2P Recoverable Reserves"]["model_range"]
    assert rng["lo"] == pytest.approx(135 / 160) and rng["hi"] == pytest.approx(185 / 160)
    # ставка, меняющая знак, — сдвиг, а не множитель
    infl = by_label["Inflation adjustment"]
    assert infl["mode"] == "add" and infl["model_range"]["hi"] == pytest.approx(0.03)


def test_dead_lever_detected(by_label):
    wacc = by_label["Project discount rate / WACC"]
    assert wacc["used"] is False and wacc["select"].endswith("C49:V49")
    assert all(lv["used"] for name, lv in by_label.items() if name != "Project discount rate / WACC")


def test_market_tags(by_label):
    assert by_label["Scenario multiplier"]["market"] == "brent"
    assert by_label["USD/KZT multiplier"]["market"] == "usdkzt"
    assert sum(1 for lv in by_label.values() if lv["market"]) == 2


def test_discount_scenario_outputs(info):
    assert info["discount"]["cell"] == "15_WACC!C19"
    assert info["scenario"]["cell"] == "00_Cover!B19"
    assert info["scenario"]["options"] == {1: "Downside", 2: "Base", 3: "Upside"}
    assert info["outputs"]["npv"] == "16_Result!B13"
    assert info["outputs"]["fcf_row"] == "16_DCF!C14:V14"


@pytest.mark.slow
def test_shocks_through_libreoffice(info, by_label, model_path):
    sc = info["scenario"]["cell"]
    out = info["outputs"] | {"discount": info["discount"]["cell"]}

    def shock(lv, v):
        return {lv["target"]: {"mode": lv["mode"], "value": v}}
    cases = [{sc: "Base"},
             {sc: "Base", **shock(by_label["Scenario multiplier"], 0.8)},
             {sc: "Base", **shock(by_label["Project discount rate / WACC"], 2.0)}]
    base, brent, dead = recalc.recalc_many(cases, model_path, outputs=out)
    assert base["npv"] == pytest.approx(99.7712, abs=1e-3)
    assert brent["npv"] == pytest.approx(-102.02, abs=0.01)      # как в прежнем торнадо
    assert dead["npv"] == pytest.approx(base["npv"], abs=1e-9)   # мёртвый рычаг не влияет
    assert base["wacc_used"] == pytest.approx(0.1805, abs=1e-4)
