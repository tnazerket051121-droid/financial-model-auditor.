"""
Универсальный режим: модели НЕ по шаблону курса (синтетика tests/make_generic_model.py)
и подложенная ошибка в копии модели курса.
"""
from pathlib import Path

import pytest
from openpyxl import load_workbook

import levers
import pipeline
from make_generic_model import build

_ROOT = Path(__file__).resolve().parent.parent
_EVENT_NAME = "Event_Constructor_Financial_Model.xlsx"
EVENT = next((p for p in (_ROOT / "tests" / "fixtures" / _EVENT_NAME, _ROOT / _EVENT_NAME) if p.exists()), None)


def _check_na_rendering(res):
    """Анализ завершён; там, где значения нет, отчёт и бот показывают «н/д», а не падают."""
    import bot
    report = (Path(res["out_dir"]) / "report.md").read_text(encoding="utf-8")
    for s in res["scenarios"]:
        for key in ("npv", "irr", "payback_years", "disc_payback_years"):
            assert s[key] is None or isinstance(s[key], float), (key, s[key])   # никаких строк
        if s["irr"] is None or s["payback_years"] is None:
            assert "н/д" in report
    for note in res.get("value_notes") or []:
        assert note in report
    for fn in (bot.summary_text, bot.scenarios_text, bot.tornado_text, bot.mc_text):
        fn(res)                                                                   # не падает
    return report


def test_text_valued_irr_shown_as_na(tmp_path):
    """Воспроизведение ошибки с сайта: ячейка IRR возвращает текст «n/a» -> «н/д» + пометка, без исключения."""
    p = build(tmp_path / "events_text_irr.xlsx", True)
    wb = load_workbook(p)
    wb["Summary"]["B3"] = '=IFERROR(IRR(Calc!C11:J11)*0+"x","n/a")'
    wb.save(p)
    res = pipeline.run(p, "quick", force=True)
    assert res["status"] == "full" and res["base"]["irr"] is None and res["base"]["npv"] is not None
    assert any("IRR в Summary!B3" in n and "n/a" in n for n in res["value_notes"])
    report = _check_na_rendering(res)
    assert "| Base | 4.4 | н/д |" in report


@pytest.mark.skipif(EVENT is None, reason=f"нет {_EVENT_NAME}: положите файл в tests/fixtures/ или в корень проекта")
def test_event_constructor_quick():
    """Event Constructor (быстрый режим): анализ завершается без исключения, «н/д» там, где значения нет."""
    res = pipeline.run(EVENT, "quick")
    assert res["status"] in ("full", "no_levers", "audit_only")
    assert any("не по шаблону курса" in n for n in res["audit"]["notes"])
    _check_na_rendering(res)


@pytest.fixture(scope="module")
def generic(tmp_path_factory):
    d = tmp_path_factory.mktemp("generic")
    return dict(scen=build(d / "Events_Scenarios.xlsx", True), plain=build(d / "Events_NoScenarios.xlsx", False))


# ---------- быстрые: структура без LibreOffice ----------
def test_generic_levers_cell_style_choose(generic):
    info = levers.discover(generic["scen"])
    names = {lv["name"]: lv for lv in info["levers"]}
    assert set(names) == {"Ticket price", "Attendance"}
    assert names["Ticket price"]["target"] == "Inputs!C4:J6" and names["Ticket price"]["used"]
    assert info["scenario"]["kind"] == "number" and info["outputs"]["npv"] == "Summary!B2"
    d = levers.describe(generic["scen"], info)
    assert (d["project"], d["currency"], d["period"]) == ("Riverside Live Events", "USD m", (2027, 2034))


def test_generic_without_scenarios(generic):
    info = levers.discover(generic["plain"])
    assert info["levers"] == [] and info["scenario"] is None and info["scenario_unused"] == "Cover!B5"
    with pytest.raises(ValueError, match="формулы"):
        levers.manual_lever(generic["plain"], "Calc!C6:J6", 20)
    assert levers.manual_lever(generic["plain"], "Inputs!C9:J9", 20)["used"]
    assert not levers.manual_lever(generic["plain"], "Inputs!C8:J8", 20)["used"]   # «low» никто не читает


def test_planted_error_dead_lever(model_path, tmp_path):
    """Подложенная ошибка: цена Brent перестала зависеть от сценарного множителя."""
    bad = tmp_path / "planted.xlsx"
    wb = load_workbook(model_path)
    ws = wb["02_Gen_Assumptions"]
    for c in range(3, 23):
        col = ws.cell(35, c).column_letter
        ws.cell(35, c).value = f"={col}30"                     # было ={col}34*{col}30
    wb.save(bad)
    info = levers.discover(bad)
    brent = next(lv for lv in info["levers"] if lv["section"] == "BRENT OIL PRICE")
    assert brent["used"] is False                               # инструмент видит «мёртвый» рычаг
    rep = pipeline.audit_cached(bad, deep=False)
    s10 = next(c for c in rep["checks"] if c["id"] == "S-10")
    assert s10["status"] == "FAIL"                              # и аудит тоже
    assert model_path.read_bytes() != bad.read_bytes()          # испортили копию, не оригинал


# ---------- медленные: весь pipeline через LibreOffice ----------
@pytest.mark.slow
def test_pipeline_generic_with_scenarios(generic):
    res = pipeline.run(generic["scen"], "quick")
    assert res["status"] == "full"
    npv = {s["scenario"]: s["npv"] for s in res["scenarios"]}
    assert npv["Downside"] < npv["Base"] < npv["Upside"]
    assert {t["name"] for t in res["tornado"][:2]} == {"Ticket price", "Attendance"}
    m = res["montecarlo"]
    assert m["metamodel"]["r2"] > 0.99 and not m["market_applied"]
    assert {r["source"] for r in m["ranges"]} == {"из модели"}
    assert "универсальные проверки" in " ".join(res["audit"]["notes"])


@pytest.mark.slow
def test_pipeline_generic_no_levers_then_manual(generic):
    res = pipeline.run(generic["plain"], "quick")
    assert res["status"] == "no_levers" and res["tornado"] == [] and res["montecarlo"] is None
    assert res["base"]["npv"] is not None and any("не найдены" in x for x in res["limits"])

    res = pipeline.run(generic["plain"], "quick", manual=[{"cell": "Inputs!C9:J9", "pct": 25},
                                                          {"cell": "Inputs!C12:J12", "pct": 30},
                                                          {"cell": "Inputs!C8:J8", "pct": 10}])
    assert res["status"] == "full" and res["manual_count"] == 2
    assert any("ни на что не влияет" in x for x in res["limits"])       # Inputs!C8:J8 исключён
    assert {r["source"] for r in res["montecarlo"]["ranges"]} == {"ручной выбор"}
