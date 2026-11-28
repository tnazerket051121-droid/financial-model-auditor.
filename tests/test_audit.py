"""Тесты аудита: модель профессора должна давать известные находки; подложенные ошибки должны ловиться."""
import shutil
from pathlib import Path

import pytest
from openpyxl import load_workbook

from core.audit import audit_workbook, to_markdown, to_telegram

MODEL = Path(__file__).parent.parent / "model.xlsx"
pytestmark = pytest.mark.skipif(not MODEL.exists(), reason="нет model.xlsx")


def status(rep, cid):
    return next(c["status"] for c in rep["checks"] if c["id"] == cid)


@pytest.fixture(scope="module")
def base_rep():
    return audit_workbook(MODEL, deep=True)


def test_report_structure(base_rep):
    assert base_rep["overall"] in ("OK", "WARNING", "ERROR")
    assert len(base_rep["checks"]) >= 45
    assert len(base_rep["top_fixes"]) == 3
    assert "Топ-3" in to_markdown(base_rep) and "Аудит" in to_telegram(base_rep)


def test_known_findings_on_professor_model(base_rep):
    assert status(base_rep, "F-04") == "FAIL"      # накопленный FCF = сумма двух лет
    assert status(base_rep, "F-01") == "FAIL"      # сценарный WACC не используется
    assert status(base_rep, "S-11") == "WARN"      # устаревший кэш (NPV 1.28 vs 99.77)
    assert status(base_rep, "C-03") == "FAIL"      # first oil −1 → #REF!
    assert status(base_rep, "C-07") == "FAIL"      # 18_Audit слеп к ошибкам значений


def test_known_clean_blocks(base_rep):
    for cid in ("A-01", "A-04", "A-06", "A-08", "A-09", "A-11", "F-10", "F-11", "C-01", "C-02"):
        assert status(base_rep, cid) == "PASS", cid


def test_source_file_not_modified():
    before = MODEL.read_bytes()
    audit_workbook(MODEL, deep=False)
    assert MODEL.read_bytes() == before            # read-only


@pytest.mark.parametrize("sheet,addr,newval,expected", [
    ("07_Project_Capex_DDA", "F33", "=F15+F18+F21+F24+F27+F32", "A-01"),     # выпала компонента
    ("05_Project_Revenue_Opex", "H44", 100, "S-07"),                          # число поверх формулы
    ("13_Balance_Sheet", "H14", 5, "S-07"),
])
def test_planted_errors_detected(tmp_path, sheet, addr, newval, expected):
    p = tmp_path / "bad.xlsx"
    wb = load_workbook(MODEL)
    wb[sheet][addr].value = newval
    wb.save(p)
    rep = audit_workbook(p, deep=False)
    assert status(rep, expected) == "FAIL"


# ───────── ставка дисконтирования: одной ячейкой и по годам (F-G3, A-G4) ─────────
@pytest.mark.parametrize("rates", [
    None,                                                      # 12% только в первой ячейке, дальше пусто
    [0.12, 0.12, 0.13, 0.13, 0.14, 0.14, 0.15, 0.15],          # ставка реально меняется по годам
], ids=["scalar_rate", "rate_by_year"])
def test_discount_rate_single_cell_and_by_year(tmp_path, rates):
    from make_generic_model import build
    p = build(tmp_path / "events.xlsx", with_scenarios=False, rates=rates)
    rep = audit_workbook(p, deep=False)
    assert status(rep, "F-G3") == "PASS", next(c["detail"] for c in rep["checks"] if c["id"] == "F-G3")
    a4 = next(c for c in rep["checks"] if c["id"] == "A-G4")
    assert a4["status"] == "PASS", a4["detail"]
    assert any("не по шаблону курса" in n for n in rep["notes"])


# ───────── универсальный режим: модель НЕ Aksai ─────────
_ROOT = Path(__file__).resolve().parent.parent
_EVENT_NAME = "Event_Constructor_Financial_Model.xlsx"
EVENT = next((p for p in (_ROOT / "tests" / "fixtures" / _EVENT_NAME, _ROOT / _EVENT_NAME) if p.exists()),
             _ROOT / "tests" / "fixtures" / _EVENT_NAME)
_NO_EVENT = f"нет {_EVENT_NAME}: положите файл в tests/fixtures/ или в корень проекта"


@pytest.mark.skipif(not EVENT.exists(), reason=_NO_EVENT)
def test_generic_mode_on_other_model():
    rep = audit_workbook(EVENT, deep=True)
    assert any("не по шаблону курса" in n for n in rep["notes"])          # профиль определён верно
    assert not any(c["id"].startswith(("A-0", "F-0")) for c in rep["checks"])  # профильные проверки не запускались
    assert status(rep, "A-G2") == "PASS" and status(rep, "C-G1") == "PASS"


@pytest.mark.skipif(not EVENT.exists(), reason=_NO_EVENT)
def test_generic_planted_cumulative_bug(tmp_path):
    wb = load_workbook(EVENT)
    ws = wb["16_DCF"]
    assert "Cumulative FCFF" in ws["A31"].value
    for col in range(4, 26):                         # накопленный FCFF = сумма двух соседних лет (как в Aksai)
        L, P = ws.cell(31, col).column_letter, ws.cell(31, col - 1).column_letter
        ws.cell(31, col).value = f"={L}19+{P}19"
    p = tmp_path / "bad_event.xlsx"
    wb.save(p)
    rep = audit_workbook(p, deep=False)
    assert status(rep, "A-G3") == "FAIL"
