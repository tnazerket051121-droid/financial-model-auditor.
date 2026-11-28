"""
levers.py — автоматический поиск сценарных рычагов в Excel-модели.

Что ищем в книге:
  * рычаги: строки с формулой CHOOSE(Scenario_number, <Down>, <Base>, <Up>)
    -> подпись, единицы, раздел, значения трёх сценариев, кто от них зависит;
  * правило шока (как в recalc.py):
      - множитель с «кривой» (строка вида  =C34*C30)  -> умножаем кривую   (Brent, USD/KZT)
      - множитель без кривой и «уровни»              -> умножаем Down/Base/Up (CAPEX, запасы)
      - годы (задержка)                               -> прибавляем годы
  * ставку дисконтирования, которую реально использует DCF (может не быть рычагом!);
  * переключатель сценария и ячейки результатов (NPV, IRR, потоки DCF);
  * рыночные ряды: Brent / oil price -> "brent", USD/KZT / FX -> "usdkzt".

Запуск:
    python levers.py [модель.xlsx]      # таблица найденных рычагов
"""

import json
import re
import sys
import warnings
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

DEFAULT_MODEL = Path(__file__).parent / "Investment_Project_Model_audit_fixed.xlsx"

# Шоки для торнадо (как раньше в analysis.py)
TORNADO_MULT = (0.8, 1.2)
TORNADO_YEARS = (-1, 1)

MARKET_PATTERNS = {
    "brent":  re.compile(r"brent|oil\s*price|нефт", re.I),
    "usdkzt": re.compile(r"usd\s*/?\s*kzt|kzt|\bfx\b|exchange\s*rate|курс", re.I),
}

REF_RE = re.compile(
    r"(?:(?P<sheet>'[^']+'|[A-Za-z_][\w.]*)!)?"
    r"(?<![A-Za-z_\d.])(?P<c1>\$?[A-Z]{1,3})(?P<r1>\$?\d+)"
    r"(?::(?P<c2>\$?[A-Z]{1,3})(?P<r2>\$?\d+))?(?![\w(])")
NAME_RE = re.compile(r"(?<![\w.!$'])([A-Za-z_][\w.]*)(?![\w(!])")
# аргумент CHOOSE: [Лист!]C9 или [Лист!]C9:V9
_ARG = r"((?:(?:'[^']+'|[A-Za-z_][\w.]*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)"
CHOOSE_RE = re.compile(
    rf"CHOOSE\(\s*([A-Za-z_][\w.]*)\s*,\s*{_ARG}\s*,\s*{_ARG}\s*,\s*{_ARG}\s*\)", re.I)


def _parse_arg(arg, default_sheet):
    """'Inputs!$C$4' -> ('Inputs', row 4, col 3, col 3);  'C9:V9' -> (лист формулы, 9, 3, 22)."""
    sheet, rng = (arg.rsplit("!", 1) if "!" in arg else (default_sheet, arg))
    c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
    return sheet.strip("'"), r1, c1, c2


# ---------------------------------------------------------------------------
# Чтение книги и карта ссылок
# ---------------------------------------------------------------------------
def ftext(v):
    """Текст формулы ('=...') или None. Понимает формулы-массивы."""
    if hasattr(v, "text"):
        return "=" + v.text.lstrip("=")
    if isinstance(v, str) and v.startswith("="):
        return v
    return None


def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


class Book:
    """Книга с формулами, значениями и индексом «кто на кого ссылается»."""

    def __init__(self, path):
        self.path = Path(path)
        self.wf = load_workbook(self.path)                    # формулы
        self.wv = load_workbook(self.path, data_only=True)    # сохранённые значения
        self.names = {}                                       # имя -> (лист, (c1, r1, c2, r2))
        for name, dn in self.wf.defined_names.items():
            for sheet, ref in dn.destinations:
                try:
                    self.names[name.lower()] = (sheet, range_boundaries(ref.replace("$", "")))
                except ValueError:
                    pass
        self._build_refs()

    def formulas(self):
        for ws in self.wf.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    t = ftext(c.value)
                    if t:
                        yield ws.title, c, t

    def _build_refs(self):
        """refs: список (лист-источник, ячейка-источник, лист-цель, (c1, r1, c2, r2))."""
        self.refs = []
        for sheet, cell, text in self.formulas():
            body = re.sub(r'"[^"]*"', '""', text)              # строки в кавычках не ссылки
            for m in REF_RE.finditer(body):
                tgt = (m.group("sheet") or sheet).strip("'")
                c1, r1 = column_index_from_string(m.group("c1").strip("$")), int(m.group("r1").strip("$"))
                c2 = column_index_from_string(m.group("c2").strip("$")) if m.group("c2") else c1
                r2 = int(m.group("r2").strip("$")) if m.group("r2") else r1
                self.refs.append((sheet, cell.coordinate, tgt, (min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2))))
            for m in NAME_RE.finditer(REF_RE.sub(" ", body)):
                hit = self.names.get(m.group(1).lower())
                if hit:
                    self.refs.append((sheet, cell.coordinate, hit[0], hit[1]))

    def dependents(self, sheet, c1, r1, c2, r2):
        """Формулы, которые ссылаются на прямоугольник (кроме формул внутри него самого)."""
        out = []
        for s_sheet, s_cell, t_sheet, (a1, b1, a2, b2) in self.refs:
            if t_sheet != sheet or a2 < c1 or a1 > c2 or b2 < r1 or b1 > r2:
                continue
            if s_sheet == sheet:
                col, row = range_boundaries(s_cell)[:2]
                if c1 <= col <= c2 and r1 <= row <= r2:
                    continue
            out.append(f"{s_sheet}!{s_cell}")
        return sorted(set(out))

    def label(self, sheet, row):
        v = self.wf[sheet].cell(row, 1).value
        return str(v).strip() if v is not None else ""

    def units(self, sheet, row):
        v = self.wf[sheet].cell(row, 2).value
        return str(v).strip() if v is not None and not _num(v) else ""

    def section(self, sheet, row):
        """Ближайший заголовок раздела выше (строка с текстом в A и без чисел)."""
        ws = self.wf[sheet]
        for r in range(row - 1, 0, -1):
            a = ws.cell(r, 1).value
            if isinstance(a, str) and a.strip() and all(ws.cell(r, c).value is None for c in range(2, 8)):
                return a.strip()
        return ""

    def row_values(self, sheet, row, c1, c2):
        ws = self.wv[sheet]
        return [ws.cell(row, c).value for c in range(c1, c2 + 1)]


# ---------------------------------------------------------------------------
# Поиск рычагов
# ---------------------------------------------------------------------------
def _rows_of(rng):
    c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
    return r1, c1, c2


def _summary(vals):
    nums = [v for v in vals if _num(v)]
    if not nums:
        return None
    return dict(first=nums[0], mean=sum(nums) / len(nums), min=min(nums), max=max(nums),
                constant=max(nums) - min(nums) < 1e-12, n=len(nums))


def _curve_row(book, sheet, sel_row, c1):
    """Строка вида =C{sel}*C{x} (или x*sel), где x — вводные числа -> возвращает x."""
    col = get_column_letter(c1)
    pat = re.compile(rf"^=\s*\$?{col}\$?(\d+)\s*\*\s*\$?{col}\$?(\d+)\s*$")
    ws = book.wf[sheet]
    for row in ws.iter_rows(min_col=c1, max_col=c1):
        t = ftext(row[0].value)
        m = pat.match(t) if t else None
        if not m:
            continue
        a, b = int(m.group(1)), int(m.group(2))
        if sel_row in (a, b):
            other = b if a == sel_row else a
            if _num(ws.cell(other, c1).value):
                return other, row[0].row        # (строка кривой, строка результата)
    return None


def _market(text):
    for key, pat in MARKET_PATTERNS.items():
        if pat.search(text):
            return key
    return None


def find_choose_levers(book):
    """
    Строки выбора CHOOSE(Scenario_number, Down, Base, Up). Поддерживаются оба стиля:
      * шаблон курса: =CHOOSE(Scenario_number, C9:V9, C10:V10, C11:V11) — диапазоны на том же листе;
      * «по ячейкам»: =CHOOSE(Scenario_number, Inputs!C4, Inputs!C5, Inputs!C6) в каждой колонке.
    """
    groups = {}                                   # (лист, строка выбора) -> данные
    for sheet, cell, text in book.formulas():
        m = CHOOSE_RE.search(text)
        if not m or "scenario" not in m.group(1).lower():
            continue
        args = [_parse_arg(m.group(i), sheet) for i in (2, 3, 4)]
        g = groups.setdefault((sheet, cell.row), dict(cell=cell, args=args, c1=args[0][2], c2=args[0][3],
                                                      s1=cell.column, s2=cell.column))
        if cell.column < g["cell"].column:                 # «главная» — самая левая ячейка строки
            g.update(cell=cell, args=args)
        if args[0][2] == args[0][3]:
            # стиль «одна ячейка на колонку»: строки сценариев — объединение всех колонок
            g["c1"], g["c2"] = min(g["c1"], args[0][2]), max(g["c2"], args[0][3])
        else:
            # аргументы-диапазоны (C39:V39, D39:W39, …): колонки берём из самой левой ячейки
            g["c1"], g["c2"] = g["args"][0][2], g["args"][0][3]
        g["s1"], g["s2"] = min(g["s1"], cell.column), max(g["s2"], cell.column)

    levers = []
    for (sheet, sel), g in groups.items():
        cell, ((src, rd, _, _), (src_b, rb, _, _), (src_u, ru, _, _)) = g["cell"], g["args"]
        if not (src == src_b == src_u):
            continue                              # строки сценариев на разных листах — не трогаем
        c1, c2 = g["c1"], g["c2"]
        # колонки строки выбора: ref формулы-массива (C12:V12) или все CHOOSE в этой строке
        if hasattr(cell.value, "ref") and cell.value.ref:
            s1, _, s2, _ = range_boundaries(cell.value.ref)
        else:
            s1, s2 = g["s1"], g["s2"]
        vals = {k: _summary(book.row_values(src, r, c1, c2))
                for k, r in (("down", rd), ("base", rb), ("up", ru))}
        if any(v is None for v in vals.values()):
            continue

        label = book.label(sheet, sel) or book.label(src, rb)
        units = book.units(sheet, sel) or book.units(src, rb)
        section = book.section(src, rd)
        curve = _curve_row(book, sheet, sel, c1)
        deps = book.dependents(sheet, s1, sel, s2, sel)
        # имена (Defined Names), указывающие на строку выбора или результат кривой
        out_names = [n for n, (sh, (a1, b1, a2, b2)) in book.names.items()
                     if sh == sheet and b1 <= (curve[1] if curve else sel) <= b2]

        text_all = " ".join([label, section, units, " ".join(out_names)]
                            + ([book.label(sheet, curve[0])] if curve else []))
        lid = re.sub(r"\W+", "_", f"{sheet}_{sel}_{label}".lower()).strip("_")[:60]
        base_mean = vals["base"]["mean"]
        is_years = bool(re.search(r"year|лет|год", units, re.I)) or "delay" in label.lower()
        is_mult = bool(re.search(r"multiplier|множител", label, re.I)) or units.lower() in ("x", "х")

        means = [vals[k]["mean"] for k in ("down", "base", "up")]
        # строки сценариев: один диапазон, если идут подряд, иначе три через запятую
        L1, L2 = get_column_letter(c1), get_column_letter(c2)
        rows3 = sorted((rd, rb, ru))
        scen_target = (f"{src}!{L1}{rows3[0]}:{L2}{rows3[2]}" if rows3[2] - rows3[0] == 2
                       else ",".join(f"{src}!{L1}{r}:{L2}{r}" for r in rows3))
        # ставка/уровень, который около нуля или меняет знак, — умножать бессмысленно,
        # сдвигаем на величину Down/Up из модели
        crosses_zero = (min(means) < 0 < max(means)) or abs(base_mean) < 1e-12 or \
            (max(means) - min(means)) > abs(base_mean)
        if is_years or (crosses_zero and not is_mult):
            kind, mode = "years" if is_years else "level_add", "add"
            target = scen_target
            spread = [vals["down"]["mean"] - base_mean, 0.0, vals["up"]["mean"] - base_mean]
            tornado = TORNADO_YEARS if is_years else (min(spread), max(spread))
        elif is_mult and curve:
            kind, mode = "curve_multiplier", "mult"
            target = f"{sheet}!{get_column_letter(c1)}{curve[0]}:{get_column_letter(c2)}{curve[0]}"
            spread = [vals["down"]["mean"] / base_mean, 1.0, vals["up"]["mean"] / base_mean]
            tornado = TORNADO_MULT
        else:
            kind = "multiplier" if is_mult else "level"
            mode = "mult"
            target = scen_target
            spread = [vals["down"]["mean"] / base_mean, 1.0, vals["up"]["mean"] / base_mean]
            tornado = TORNADO_MULT

        lo, hi = min(spread), max(spread)
        curve_label = book.label(sheet, curve[0]) if curve else None
        # читаемое имя: у множителя кривой — подпись кривой ("Brent base price"),
        # у безликих "Scenario multiplier" — раздел
        name = curve_label or label
        if re.fullmatch(r"\s*scenario multiplier\s*", name, re.I) and section:
            name = section.title()
        levers.append(dict(
            id=lid, name=name, label=label, section=section, units=units, sheet=sheet, src_sheet=src,
            select=f"{sheet}!{get_column_letter(s1)}{sel}:{get_column_letter(s2)}{sel}",
            rows=dict(down=rd, base=rb, up=ru), values=vals,
            curve=(f"{sheet}!{get_column_letter(c1)}{curve[0]}:{get_column_letter(c2)}{curve[0]}"
                   if curve else None),
            curve_label=curve_label,
            kind=kind, mode=mode, target=target,
            neutral=0.0 if mode == "add" else 1.0,
            tornado=tornado,
            model_range=dict(lo=lo, mode=spread[1], hi=hi),
            discrete=kind == "years",
            used=bool(deps), dependents=len(deps), dependents_sample=deps[:5],
            market=_market(text_all),
            names=out_names,
        ))
    return levers


def find_discount_rate(book, lever_rows):
    """
    Ставка, которую реально использует DCF: ячейка с подписью WACC / discount rate,
    числом 0..1 и формулами-потребителями. Сценарные строки рычагов исключаем.
    """
    best = None
    for ws in book.wf.worksheets:
        for row in ws.iter_rows(min_col=1, max_col=1):
            a = row[0].value
            if not isinstance(a, str) or not re.search(r"\bwacc\b|discount rate", a, re.I):
                continue
            r = row[0].row
            if (ws.title, r) in lever_rows:
                continue
            for c in range(2, 6):
                v = book.wv[ws.title].cell(r, c).value
                if _num(v) and 0 < v < 1:
                    deps = book.dependents(ws.title, c, r, c, r)
                    # потребитель на листе DCF / с «discount» в подписи — сильный признак
                    score = len(deps) + 10 * any("dcf" in d.lower() for d in deps)
                    if deps and (best is None or score > best["score"]):
                        best = dict(cell=f"{ws.title}!{get_column_letter(c)}{r}", label=a.strip(),
                                    value=v, dependents=len(deps), dependents_sample=deps[:5],
                                    score=score)
                    break
    if best:
        best.pop("score")
        best.update(id="discount_rate", name=f"Ставка дисконтирования ({best['label']})",
                    kind="discount", mode="set",
                    tornado=TORNADO_MULT, market=None)
    return best


def find_scenario_selector(book):
    """Ячейка выбора сценария и список названий (1 -> Downside, 2 -> Base, 3 -> Upside)."""
    hit = book.names.get("scenario_number")
    if not hit:
        return None
    sheet, (c1, r1, _, _) = hit
    cell = book.wf[sheet].cell(r1, c1)
    t = ftext(cell.value)
    if not t:
        return dict(cell=f"{sheet}!{cell.coordinate}", kind="number",
                    options={1: "Downside", 2: "Base", 3: "Upside"})
    m = re.search(r"(?:VLOOKUP|MATCH)\(\s*(\$?[A-Z]+\$?\d+)\s*,\s*(?:('?[^'!]+'?)!)?(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+)", t, re.I)
    if not m:
        return None
    sel_cell = m.group(1).replace("$", "")
    lst_sheet = (m.group(2) or sheet).strip("'")
    a1, b1, a2, b2 = range_boundaries(m.group(3).replace("$", ""))
    options = {}
    for r in range(b1, b2 + 1):
        name, num = book.wv[lst_sheet].cell(r, a1).value, book.wv[lst_sheet].cell(r, a1 + 1).value
        if name is not None and _num(num):
            options[int(num)] = str(name)
    return dict(cell=f"{sheet}!{sel_cell}", kind="text", options=options,
                current=book.wv[sheet][sel_cell].value)


def find_outputs(book):
    """
    Где лежат NPV, IRR, потоки DCF, статус встроенного аудита.
    Ищем по подписям в колонках A–C (английские и русские названия), значение — первая
    ячейка правее подписи с формулой или числом.
    """
    out = {}

    def hits(pattern, prefer=None, series=False):
        found = []
        for ws in book.wf.worksheets:
            for row in ws.iter_rows(min_col=1, max_col=3):
                for c in row:
                    if isinstance(c.value, str) and re.search(pattern, c.value, re.I):
                        vals = [x for x in ws[c.row] if x.column > c.column and (ftext(x.value) or _num(x.value))]
                        if not vals or (series and len(vals) < 5):
                            continue
                        found.append((ws.title, c.row, vals))
                        break
        if prefer:
            found.sort(key=lambda h: 0 if re.search(prefer, h[0], re.I) else 1)
        return found[0] if found else None

    for key, pat in (("npv", r"^\s*(project\s+|net\s+present\s+value\s*\(?)?\s*npv\b\)?[^/]*$|^\s*net present value\b|^\s*чдд\b"),
                     ("irr", r"^\s*(project\s+)?irr\b(?!\s*less)|^\s*internal rate of return|^\s*вндх?\b")):
        h = hits(pat, prefer="result|summary|итог|dcf|valuation")
        if h:
            out[key] = f"{h[0]}!{h[2][0].coordinate}"
    for key, pat in (("fcf_row", r"^\s*(free cash flow|fcff?\b|net cash flow|unlevered free cash flow|свободный денежный поток)"),
                     ("pv_row", r"present value of .*cash flow|^\s*(discounted (free )?cash flow|pv of|дисконтированный)")):
        h = hits(pat, prefer="dcf|valuation|cash", series=True)
        if h:
            cols = [c.column for c in h[2]]
            out[key] = f"{h[0]}!{get_column_letter(min(cols))}{h[1]}:{get_column_letter(max(cols))}{h[1]}"
    st = book.names.get("check_status")
    if st:
        out["audit_status"] = f"{st[0]}!{get_column_letter(st[1][0])}{st[1][1]}"
    return out


def _label_value(book, pattern, sheet_pref=r"cover|title|титул|result|summary|итог|assumption"):
    """Значение справа от подписи (например, 'Project name' -> 'Aksai North Oil Field')."""
    sheets = sorted(book.wv.worksheets, key=lambda ws: 0 if re.search(sheet_pref, ws.title, re.I) else 1)
    for ws in sheets:
        for row in ws.iter_rows(min_col=1, max_col=3, max_row=80):
            for c in row:
                if isinstance(c.value, str) and re.fullmatch(pattern, c.value.strip(), re.I):
                    for x in ws[c.row]:
                        if x.column > c.column and x.value not in (None, ""):
                            return x.value, f"{ws.title}!{x.coordinate}"
    return None, None


def describe(path, info=None):
    """
    Сводка «что найдено в модели»: листы, период, сценарии, рычаги, ключевой результат,
    имя проекта, валюта. Работает на любой книге — ничего не найдено -> None в поле.
    """
    from core.audit import detect_timelines          # используем как есть, логику не меняем
    book = Book(path)
    info = info or discover(path)
    tl = detect_timelines(book.wv)
    years = []
    for sheet, (c1, c2, r) in tl.items():
        ys = [book.wv[sheet].cell(r, c).value for c in (c1, c2)]
        ys = [y.year if hasattr(y, "year") else y for y in ys]
        if all(isinstance(y, (int, float)) for y in ys):
            years.append((int(ys[0]), int(ys[1])))
    period = max(set(years), key=years.count) if years else None

    name, name_cell = _label_value(book, r"(project\s*name|project|название проекта|проект)")
    if isinstance(name, str) and name.startswith("="):
        name = None
    currency, _ = _label_value(book, r"(model\s+)?currency|валюта( модели)?|units?")
    npv_cell = info["outputs"].get("npv")
    npv_cached = npv_units = None
    if npv_cell:
        sh, addr = npv_cell.split("!")
        npv_cached = book.wv[sh][addr].value
        r = book.wv[sh][addr].row
        col = book.wv[sh][addr].column
        u = book.wv[sh].cell(r, col + 1).value
        npv_units = u if isinstance(u, str) and len(u) <= 20 else None
    sc = info["scenario"]
    used = [lv for lv in info["levers"] if lv["used"]]
    return dict(
        file=Path(path).name,
        project=str(name).strip() if name else Path(path).stem,
        project_from=name_cell or "имя файла",
        currency=(npv_units or (str(currency).strip() if currency else None)),
        sheets=len(book.wf.sheetnames), sheet_names=book.wf.sheetnames,
        period=period, start_year=period[0] if period else None,
        scenario_cell=sc["cell"] if sc else None,
        scenarios=[sc["options"][k] for k in sorted(sc["options"])] if sc else [],
        current_scenario=sc.get("current") if sc else None,
        levers=len(info["levers"]), levers_used=len(used),
        dead_levers=[lv["name"] for lv in info["levers"] if not lv["used"]],
        npv_cell=npv_cell, npv_cached=npv_cached if _num(npv_cached) else None,
        irr_cell=info["outputs"].get("irr"), fcf_row=info["outputs"].get("fcf_row"),
        discount_cell=info["discount"]["cell"] if info["discount"] else None,
    )


def manual_lever(path_or_book, address, pct, name=None):
    """
    Ручной вход: ячейка или диапазон с числами, шок ±pct% (множитель).
    Формулы трогать нельзя — только вводные числа.
    """
    book = path_or_book if isinstance(path_or_book, Book) else Book(path_or_book)
    if "!" not in address:
        raise ValueError("Адрес в виде Лист!C5 или Лист!C5:V5")
    sheet, rng = address.rsplit("!", 1)
    sheet = sheet.strip("'")
    if sheet not in book.wf.sheetnames:
        raise ValueError(f"Нет листа «{sheet}»")
    c1, r1, c2, r2 = range_boundaries(rng.replace("$", "").upper())
    cells = [book.wf[sheet].cell(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
    if any(ftext(c.value) for c in cells):
        raise ValueError(f"{address}: в диапазоне есть формулы — выберите ячейки с вводными числами")
    if not any(_num(c.value) for c in cells):
        raise ValueError(f"{address}: в диапазоне нет чисел")
    pct = abs(float(pct))
    if not 0 < pct < 100:
        raise ValueError("Диапазон ±% должен быть от 0 до 100")
    k = pct / 100
    lid = re.sub(r"\W+", "_", f"manual_{sheet}_{rng}".lower()).strip("_")
    deps = book.dependents(sheet, c1, r1, c2, r2)
    return dict(
        id=lid, name=name or book.label(sheet, r1) or address, label=book.label(sheet, r1) or address,
        section="ручной выбор", units=book.units(sheet, r1), sheet=sheet,
        select=f"{sheet}!{rng}", rows={}, values={}, curve=None, curve_label=None,
        kind="manual", mode="mult", target=f"{sheet}!{rng.upper()}", neutral=1.0,
        tornado=(1 - k, 1 + k), model_range=dict(lo=1 - k, mode=1.0, hi=1 + k), discrete=False,
        used=bool(deps), dependents=len(deps), dependents_sample=deps[:5], market=None, names=[],
        manual_pct=pct,
    )


def discover(path=DEFAULT_MODEL):
    """Главная функция: всё, что pipeline нужно знать о модели."""
    book = Book(path)
    levers = find_choose_levers(book)
    lever_rows = {(lv["src_sheet"], r) for lv in levers for r in lv["rows"].values()}
    lever_rows |= {(lv["sheet"], int(re.search(r"(\d+):", lv["select"]).group(1))) for lv in levers}
    scenario = find_scenario_selector(book)
    scenario_unused = None
    if scenario and not levers:
        # имя Scenario_number есть, но на него ничего не ссылается -> переключателя по сути нет
        sh, (c1, r1, _, _) = book.names["scenario_number"]
        if not book.dependents(sh, c1, r1, c1, r1):
            scenario_unused, scenario = scenario["cell"], None
    return dict(
        levers=levers,
        discount=find_discount_rate(book, lever_rows),
        scenario=scenario,
        scenario_unused=scenario_unused,
        outputs=find_outputs(book),
    )


def main():
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_MODEL
    info = discover(path)
    print(f"Модель: {path.name}")
    sc = info["scenario"]
    print(f"Переключатель сценария: {sc['cell'] if sc else '—'}  {sc['options'] if sc else ''}")
    print(f"Ставка дисконтирования в DCF: {info['discount']['cell']} = "
          f"{info['discount']['value']:.4f} ({info['discount']['label']})" if info["discount"] else "—")
    print(f"Результаты: {info['outputs']}\n")
    print(f"{'Рычаг':<46}{'вид':<17}{'шок':<5}{'Down/Base/Up':<24}{'исп.':>5} {'рынок':<7} цель")
    for lv in info["levers"]:
        v = lv["values"]
        dbu = "/".join(f"{v[k]['mean']:.4g}" for k in ("down", "base", "up"))
        name = f"{lv['label']}" + (f" [{lv['section']}]" if lv["section"] else "")
        print(f"{name[:45]:<46}{lv['kind']:<17}{lv['mode']:<5}{dbu:<24}"
              f"{lv['dependents']:>5} {lv['market'] or '':<7} {lv['target']}")
    dead = [lv for lv in info["levers"] if not lv["used"]]
    if dead:
        print("\nРычаги без зависимых ячеек (ни на что не влияют):")
        for lv in dead:
            print(f"  {lv['select']}  {lv['label']}")


if __name__ == "__main__":
    main()
