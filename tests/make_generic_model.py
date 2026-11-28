"""
Синтетическая модель НЕ по шаблону Aksai North — для проверки универсального режима.

Бизнес: организация мероприятий (8 лет, 2027–2034). Листы Inputs / Calc / Summary.
    with_scenarios=True  -> цена билета и посещаемость через CHOOSE(Scenario_number, Low, Base, High)
    with_scenarios=False -> только вводные числа, без сценариев (ручные рычаги)

    python tests/make_generic_model.py   # создаёт два файла в tests/fixtures/
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

YEARS = list(range(2027, 2035))
C0 = 3                                     # данные в колонках C..J


def col(i):
    return get_column_letter(C0 + i)


def build(path, with_scenarios=True, rates=None):
    """
    rates=None       -> ставка дисконтирования одной ячейкой (Inputs!C<строка>), остальные годы пустые;
    rates=[r1..r8]   -> ставка по годам (строка меняется), фактор = 1/(1+r_t)^t.
    """
    wb = Workbook()
    cov = wb.active
    cov.title = "Cover"
    cov["A1"], cov["A3"], cov["B3"] = "Event business model", "Project name", "Riverside Live Events"
    cov["A4"], cov["B4"] = "Model currency", "USD m"
    cov["A5"], cov["B5"] = "Scenario number", 2
    wb.defined_names["Scenario_number"] = DefinedName("Scenario_number", attr_text="Cover!$B$5")

    inp = wb.create_sheet("Inputs")
    inp["A2"] = "Name"
    inp["B2"] = "Units"
    for i, y in enumerate(YEARS):
        inp[f"{col(i)}2"] = y
    rows = {}
    r = 4

    def put(label, units, values):
        nonlocal r
        inp[f"A{r}"], inp[f"B{r}"] = label, units
        for i, v in enumerate(values):
            inp[f"{col(i)}{r}"] = v
        rows[label] = r
        r += 1

    inp["A3"] = "TICKET PRICE"
    put("Ticket price low", "USD", [40 + i for i in range(8)])
    put("Ticket price base", "USD", [50 + i for i in range(8)])
    put("Ticket price high", "USD", [58 + i for i in range(8)])
    r += 1
    inp[f"A{r - 1}"] = "ATTENDANCE"
    put("Attendance low", "k visitors", [60 + 5 * i for i in range(8)])
    put("Attendance base", "k visitors", [80 + 6 * i for i in range(8)])
    put("Attendance high", "k visitors", [95 + 7 * i for i in range(8)])
    r += 1
    inp[f"A{r - 1}"] = "COSTS AND CAPEX"
    put("Venue cost", "USD m", [0.8] * 8)
    put("Staff cost", "USD m", [0.6 + 0.05 * i for i in range(8)])
    put("Variable cost per visitor", "USD", [8] * 8)
    put("Capital expenditure", "USD m", [6, 2, 0, 0, 0, 0, 0, 0])
    put("Tax rate", "%", [0.2] * 8)
    inp[f"A{r}"], inp[f"B{r}"] = "Discount rate", "%"
    if rates:
        for i, v in enumerate(rates):
            inp[f"{col(i)}{r}"] = v
    else:
        inp[f"C{r}"] = 0.12
    disc_row = r

    calc = wb.create_sheet("Calc")
    calc["A2"] = "Name"
    for i, y in enumerate(YEARS):
        calc[f"{col(i)}2"] = y
    labels = ["Ticket price", "Attendance", "Revenue", "Operating costs", "EBITDA", "Tax",
              "Capital expenditure", "Free cash flow", "Discount factor", "Present value of free cash flow"]
    cr = {lab: 4 + k for k, lab in enumerate(labels)}
    for lab, rr in cr.items():
        calc[f"A{rr}"] = lab
    for i in range(8):
        c = col(i)
        lo, ba, hi = (rows[f"Ticket price {s}"] for s in ("low", "base", "high"))
        alo, aba, ahi = (rows[f"Attendance {s}"] for s in ("low", "base", "high"))
        if with_scenarios:
            calc[f"{c}{cr['Ticket price']}"] = f"=CHOOSE(Scenario_number,Inputs!{c}{lo},Inputs!{c}{ba},Inputs!{c}{hi})"
            calc[f"{c}{cr['Attendance']}"] = f"=CHOOSE(Scenario_number,Inputs!{c}{alo},Inputs!{c}{aba},Inputs!{c}{ahi})"
        else:
            calc[f"{c}{cr['Ticket price']}"] = f"=Inputs!{c}{ba}"
            calc[f"{c}{cr['Attendance']}"] = f"=Inputs!{c}{aba}"
        calc[f"{c}{cr['Revenue']}"] = f"={c}{cr['Ticket price']}*{c}{cr['Attendance']}/1000"
        calc[f"{c}{cr['Operating costs']}"] = (f"=Inputs!{c}{rows['Venue cost']}+Inputs!{c}{rows['Staff cost']}"
                                               f"+Inputs!{c}{rows['Variable cost per visitor']}*{c}{cr['Attendance']}/1000")
        calc[f"{c}{cr['EBITDA']}"] = f"={c}{cr['Revenue']}-{c}{cr['Operating costs']}"
        calc[f"{c}{cr['Tax']}"] = f"=MAX(0,{c}{cr['EBITDA']})*Inputs!{c}{rows['Tax rate']}"
        calc[f"{c}{cr['Capital expenditure']}"] = f"=Inputs!{c}{rows['Capital expenditure']}"
        calc[f"{c}{cr['Free cash flow']}"] = (f"={c}{cr['EBITDA']}-{c}{cr['Tax']}-{c}{cr['Capital expenditure']}")
        rate_ref = f"Inputs!{c}{disc_row}" if rates else f"Inputs!$C${disc_row}"
        calc[f"{c}{cr['Discount factor']}"] = f"=1/(1+{rate_ref})^{i + 1}"
        calc[f"{c}{cr['Present value of free cash flow']}"] = \
            f"={c}{cr['Free cash flow']}*{c}{cr['Discount factor']}"

    s = wb.create_sheet("Summary")
    fr, pr = cr["Free cash flow"], cr["Present value of free cash flow"]
    s["A2"], s["B2"], s["C2"] = "NPV", f"=SUM(Calc!C{pr}:J{pr})", "USD m"
    s["A3"], s["B3"] = "IRR", f"=IRR(Calc!C{fr}:J{fr})"
    wb.save(path)
    return path


if __name__ == "__main__":
    out = Path(__file__).parent / "fixtures"
    out.mkdir(exist_ok=True)
    print(build(out / "Generic_Events_Scenarios.xlsx", True))
    print(build(out / "Generic_Events_NoScenarios.xlsx", False))
