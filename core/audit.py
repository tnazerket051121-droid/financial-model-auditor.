"""
core/audit.py — AI-аудит финансовой модели (Aksai North) по чек-листу профессора.

Правила профессора, которые соблюдаются:
  * аудит READ-ONLY: исходный файл никогда не меняется (тесты идут на копиях);
  * допуск 0.001 для проверок равенства;
  * каждая находка = лист + ячейка + формула/число;
  * отчёт: статус OK / WARNING / ERROR, таблица проверок (PASS/FAIL/WARN/N/A),
    журнал находок по критичности, топ-3 исправления;
  * четыре блока: S (структура), A (арифметика), F (финансовая логика),
    C (change-тесты: меняем входы и смотрим, реагирует ли модель разумно).

Использование:
    from core.audit import audit_workbook, to_markdown, to_telegram
    rep = audit_workbook("model.xlsx", deep=True)      # deep=False -> без change-тестов
    print(to_markdown(rep))
CLI:
    python -m core.audit model.xlsx --out audit.md [--quick]
"""
from __future__ import annotations

import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import warnings
from dataclasses import dataclass, field, asdict
from pathlib import Path

import numpy as np
from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries

warnings.filterwarnings("ignore")

TOL = 0.001                 # допуск профессора
C0, C1 = 3, 22              # колонки C..V (2026..2045)
SEV_ORDER = {"critical": 0, "high": 1, "medium": 2, "low": 3, "info": 4}


# ───────────────────────────── модель данных ─────────────────────────────
@dataclass
class Check:
    id: str
    group: str                      # S / A / F / C
    name: str
    status: str = "PASS"            # PASS / WARN / FAIL / N/A
    severity: str = "info"          # critical / high / medium / low / info
    detail: str = ""
    refs: list = field(default_factory=list)   # ["16_DCF!C15", ...]
    fix: str = ""


# ───────────────────────────── LibreOffice ─────────────────────────────
def find_soffice() -> str | None:
    env = os.environ.get("SOFFICE_PATH")
    if env and Path(env).exists():
        return env
    for name in ("soffice", "libreoffice", "soffice.exe"):
        p = shutil.which(name)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/usr/bin/soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if Path(p).exists():
            return p
    return None


_XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>"""


def recalc_files(paths: list[Path], outdir: Path, soffice: str, timeout: int = 600) -> list[Path]:
    """Пересчитывает xlsx в LibreOffice (всегда с полным пересчётом) пачкой."""
    prof = outdir / "_lo_profile"
    (prof / "user").mkdir(parents=True, exist_ok=True)
    (prof / "user" / "registrymodifications.xcu").write_text(_XCU, encoding="utf-8")
    out = outdir / "recalc"
    out.mkdir(exist_ok=True)
    cmd = [soffice, f"-env:UserInstallation={prof.resolve().as_uri()}", "--headless", "--calc",
           "--convert-to", "xlsx", "--outdir", str(out)] + [str(p) for p in paths]
    subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=timeout)
    res = [out / p.name for p in paths]
    return [r for r in res if r.exists()]


# ───────────────────────────── контекст ─────────────────────────────
def _ftext(v):
    if v is None:
        return None
    if hasattr(v, "text"):
        return "=" + v.text.lstrip("=") if not str(v.text).startswith("=") else v.text
    return v


def _is_formula(v) -> bool:
    return hasattr(v, "text") or (isinstance(v, str) and v.startswith("="))


def detect_timelines(wb):
    """Автоопределение колонок с годами: ищем в первых 15 строках цепочку ≥5 подряд идущих лет (1990–2100)."""
    out = {}
    for ws in wb.worksheets:
        best = None
        for r in range(1, 16):
            run = []
            for c in range(1, min(ws.max_column, 80) + 1):
                v = ws.cell(r, c).value
                if hasattr(v, "year") and not isinstance(v, (int, float)):
                    v = v.year
                ok = isinstance(v, (int, float)) and float(v).is_integer() and 1990 <= v <= 2100
                if ok and run and v == run[-1][1] + 1:
                    run.append((c, v))
                elif ok:
                    if len(run) >= 5 and (best is None or len(run) > best[1] - best[0] + 1):
                        best = (run[0][0], run[-1][0], r)
                    run = [(c, v)]
                else:
                    if len(run) >= 5 and (best is None or len(run) > best[1] - best[0] + 1):
                        best = (run[0][0], run[-1][0], r)
                    run = []
            if len(run) >= 5 and (best is None or len(run) > best[1] - best[0] + 1):
                best = (run[0][0], run[-1][0], r)
        if best:
            out[ws.title] = best
    return out


class Ctx:
    def __init__(self, path: Path, recalc_path: Path | None):
        self.path = path
        self.F = load_workbook(path)                         # формулы
        self.C = load_workbook(path, data_only=True)         # кэш Excel
        self.V = load_workbook(recalc_path, data_only=True) if recalc_path else None  # пересчёт
        self.sheets = self.F.sheetnames
        self._names = {}
        for n, dn in self.F.defined_names.items():
            self._names[n] = dn.attr_text
        self.tl = detect_timelines(self.val)          # {лист: (первая колонка, последняя, строка с годами)}
        self.tsheets = [s_ for s_ in self.sheets if s_ in self.tl]
        self.is_aksai = (all(s_ in self.sheets for s_ in EXPECTED_SHEETS)
                         and self._lab("16_DCF", 14, "free cash flow") and self._lab("05_Project_Revenue_Opex", 44, "total operating")
                         and self._lab("07_Project_Capex_DDA", 33, "total capex") and self._lab("04_Project_Production", 66, "gross oil"))

    # --- значения (пересчитанные; если пересчёта нет — кэш)
    @property
    def val(self):
        return self.V if self.V is not None else self.C

    def _lab(self, sheet, r, sub):
        try:
            return sub in str(self.F[sheet].cell(r, 1).value or "").lower()
        except Exception:
            return False

    def has(self, sheet):
        return sheet in self.sheets

    def cell(self, sheet, addr, wb=None):
        wb = wb or self.val
        return wb[sheet][addr].value

    def row(self, sheet, r, wb=None) -> np.ndarray:
        wb = wb or self.val
        ws = wb[sheet]
        out = []
        a0, a1 = self.tl.get(sheet, (C0, C1, 6))[:2]
        for c in range(a0, a1 + 1):
            x = ws.cell(r, c).value
            if hasattr(x, "year") and not isinstance(x, (int, float)):
                x = x.year
            if x is None:
                out.append(0.0)
            elif isinstance(x, (int, float)):
                out.append(float(x))
            else:
                out.append(float("nan"))
        return np.array(out)

    def label(self, sheet, r):
        return str(self.F[sheet].cell(r, 1).value or "")

    def expect(self, sheet, r, *subs) -> bool:
        if not self.has(sheet):
            return False
        lab = self.label(sheet, r).lower()
        return all(s.lower() in lab for s in subs)

    def name_cells(self, name):
        """[(sheet, min_row, max_row, min_col, max_col)] для именованного диапазона."""
        txt = self._names.get(name)
        if not txt:
            return []
        out = []
        for part in txt.split(","):
            if "!" not in part:
                continue
            sh, rng = part.rsplit("!", 1)
            sh = sh.strip("'")
            try:
                c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
            except Exception:
                continue
            out.append((sh, r1, r2, c1, c2))
        return out


# ───────────────────────────── утилиты ─────────────────────────────
def close(a, b, tol=TOL):
    a, b = np.asarray(a, float), np.asarray(b, float)
    return np.all(np.abs(a - b) <= tol + 1e-9 * np.maximum(np.abs(a), np.abs(b)))


def maxdiff(a, b):
    d = np.abs(np.asarray(a, float) - np.asarray(b, float))
    d = np.nan_to_num(d, nan=1e9)
    i = int(np.argmax(d))
    return float(d[i]), i


def year(i):
    return 2026 + i


def irr_bisect(cf):
    """IRR: сканируем сетку ставок и берём первую смену знака (устойчиво к нескольким знакопеременным потокам)."""
    cf = np.asarray(cf, float)
    if not (cf.min() < 0 < cf.max()):
        return float("nan")
    n = np.arange(0, len(cf))
    f = lambda r: np.sum(cf / (1 + r) ** n)
    for grid in (np.linspace(0.0, 3.0, 1201), np.linspace(-0.5, 0.0, 201)):   # сначала положительные ставки
        r = _scan(f, grid)
        if r == r:
            return r
    return float("nan")


def _scan(f, grid):
    prev = f(grid[0])
    for a, b in zip(grid[:-1], grid[1:]):
        cur = f(b)
        if prev == 0:
            return float(a)
        if prev * cur < 0:
            lo, hi = a, b
            for _ in range(80):
                mid = (lo + hi) / 2
                if f(lo) * f(mid) <= 0:
                    hi = mid
                else:
                    lo = mid
            return (lo + hi) / 2
        prev = cur
    return float("nan")


def error_cells(wb, limit=2000):
    out = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and (v.startswith("#") or v.startswith("Err:")):
                    out.append(f"{ws.title}!{c.coordinate}={v}")
                    if len(out) >= limit:
                        return out
    return out


# ───────────────────────────── S: структура ─────────────────────────────
EXPECTED_SHEETS = ["00_Cover", "01_Lists", "02_Gen_Assumptions", "03_Project_Development",
                   "04_Project_Production", "05_Project_Revenue_Opex", "06_Working_Capital",
                   "07_Project_Capex_DDA", "08_Debt", "09_Project_Tax", "10_Cash_Flow", "11_Equity",
                   "12_Income_Statement", "13_Balance_Sheet", "14_Cash_Flow_Statement", "15_WACC",
                   "16_DCF", "16_Result", "17_Fin_Coefficients", "18_Audit"]
CALC_SHEETS = EXPECTED_SHEETS[2:15]


def _refs_in_formula(ctx: Ctx, sheet: str, ftxt: str):
    """Возвращает набор (sheet,row) строк, на которые ссылается формула (через адреса и имена)."""
    rows = set()
    try:
        tok = Tokenizer(ftxt)
    except Exception:
        return rows
    for t in tok.items:
        if t.type != "OPERAND" or t.subtype != "RANGE":
            continue
        v = t.value
        if v in ctx._names or v.lstrip("_") in ctx._names:
            for sh, r1, r2, c1, c2 in ctx.name_cells(v if v in ctx._names else v.lstrip("_")):
                for r in range(r1, r2 + 1):
                    rows.add((sh, r))
            continue
        sh = sheet
        rng = v
        if "!" in v:
            sh, rng = v.rsplit("!", 1)
            sh = sh.strip("'")
        try:
            c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
        except Exception:
            continue
        if r1 is None or r2 is None:
            continue
        for r in range(r1, r2 + 1):
            rows.add((sh, r))
    return rows


def run_structural(ctx: Ctx, checks: list):
    F = ctx.F
    # S-01 состав листов
    miss = [s for s in EXPECTED_SHEETS if s not in ctx.sheets]
    extra = [s for s in ctx.sheets if s not in EXPECTED_SHEETS]
    c = Check("S-01", "S", "Состав и порядок листов (00…18)")
    if not ctx.is_aksai:
        c.detail = f"Другой шаблон: {len(ctx.sheets)} листов, из них с временной шкалой {len(ctx.tsheets)}"
    elif miss:
        c.status, c.severity = "WARN", "medium"
        c.detail = f"Нет листов: {miss}. Блок специфичных проверок (A/F) для них пропущен."
    else:
        c.detail = f"Все {len(EXPECTED_SHEETS)} листов на месте" + (f"; лишние: {extra}" if extra else "")
    checks.append(c)

    # S-02 именованные диапазоны
    bad = []
    for n, txt in ctx._names.items():
        if "#REF" in txt:
            bad.append(f"{n}→{txt}")
            continue
        for part in txt.split(","):
            if "!" in part and part.rsplit("!", 1)[0].strip("'") not in ctx.sheets:
                bad.append(f"{n}→{txt}")
    c = Check("S-02", "S", f"Именованные диапазоны ({len(ctx._names)} шт.) указывают на существующие листы")
    if bad:
        c.status, c.severity, c.detail, c.refs = "FAIL", "high", f"Битые имена: {bad[:8]}", bad[:8]
    else:
        c.detail = "Все имена корректны"
    checks.append(c)

    # S-03 формулы с #REF!
    refbad = []
    for ws in F.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if _is_formula(cell.value) and "#REF!" in str(_ftext(cell.value)):
                    refbad.append(f"{ws.title}!{cell.coordinate}")
    c = Check("S-03", "S", "Формулы без #REF! (оборванные ссылки)")
    if refbad:
        c.status, c.severity, c.detail, c.refs = "FAIL", "critical", f"{len(refbad)} формул с #REF!", refbad[:10]
    else:
        c.detail = "Нет"
    checks.append(c)

    # S-04 ошибки значений в базовом пересчёте
    errs = error_cells(ctx.val)
    c = Check("S-04", "S", "Нет ошибок значений (#DIV/0!, #N/A, #VALUE!, Err:) в базовом сценарии")
    if errs:
        c.status, c.severity, c.detail, c.refs = "FAIL", "critical", f"{len(errs)} ячеек с ошибкой", errs[:10]
    else:
        c.detail = "Нет"
    checks.append(c)

    # S-05 единая временная шкала
    c = Check("S-05", "S", "Единая временная шкала: годы на всех расчётных листах совпадают и идут подряд")
    if ctx.tsheets:
        ref_s = ctx.tsheets[0]
        ref = ctx.row(ref_s, ctx.tl[ref_s][2])
        bad = []
        for s_ in ctx.tsheets:
            r6 = ctx.row(s_, ctx.tl[s_][2])
            n = min(len(r6), len(ref))
            if not np.array_equal(np.nan_to_num(r6[:n]), np.nan_to_num(ref[:n])):
                bad.append(f"{s_}!строка {ctx.tl[s_][2]}")
        if bad:
            c.status, c.severity, c.detail, c.refs = "FAIL", "high", f"Годы не совпадают: {bad}", bad
        else:
            c.detail = f"{int(ref[0])}–{int(ref[-1])}; найдено {len(ctx.tsheets)} листов с временной шкалой"
    else:
        c.status, c.detail = "N/A", "лист с годами не найден"
    checks.append(c)

    # S-06 однородность формул в строке (R1C1-паттерн)
    incons, spill_rows, nrows = [], [], 0
    for s in ctx.tsheets:
        ws = F[s]
        a0, a1, yr = ctx.tl[s]
        for r in range(yr + 1, ws.max_row + 1):
            cells = [ws.cell(r, c) for c in range(a0, a1 + 1)]
            fcells = [(c, _ftext(c.value)) for c in cells if _is_formula(c.value) and not hasattr(c.value, "ref")]
            if not fcells:
                continue
            nonf = [c for c in cells[1:] if c.value is not None and not _is_formula(c.value)]
            if _is_formula(cells[0].value) and len(nonf) >= 10 and len(fcells) <= 2:
                spill_rows.append(f"{s}!{r}")        # динамический массив (spill)
                continue
            if len(fcells) < 3:
                continue
            nrows += 1
            pats = {}
            for c, ft in fcells[1:] if _is_formula(cells[0].value) else fcells:
                try:
                    p = Translator(ft, origin=c.coordinate).translate_formula(f"Z{c.row}")
                except Exception:
                    p = ft
                pats.setdefault(p, []).append(c.coordinate)
            if len(pats) > 1:
                maj = max(pats.values(), key=len)
                for p, cs in pats.items():
                    if cs is not maj and len(cs) <= 3:
                        incons.append(f"{s}!{cs[0]}")
    c = Check("S-06", "S", "Формулы в строке однородны по годам (нет «выбивающихся» ячеек)")
    if incons:
        c.status, c.severity = "WARN", "medium"
        c.detail = f"Из {nrows} формульных строк выбиваются ячейки: {incons[:10]}"
        c.refs = incons[:10]
    else:
        c.detail = f"{nrows} формульных строк однородны"
    if spill_rows:
        c.detail += f"; {len(spill_rows)} строк — динамические массивы (spill), проверяются по значениям"
    checks.append(c)

    # S-07 числа, вбитые поверх формул
    hard = []
    for s in ctx.tsheets:
        ws = F[s]
        a0, a1, yr = ctx.tl[s]
        for r in range(yr + 1, ws.max_row + 1):
            cells = [ws.cell(r, c) for c in range(a0, a1 + 1)]
            nform = sum(1 for c in cells if _is_formula(c.value))
            if nform < 5:
                continue
            if _is_formula(cells[0].value) and sum(1 for c in cells[1:] if isinstance(c.value, (int, float))) >= 10 and nform <= 2:
                continue  # spill
            for c in cells:
                if isinstance(c.value, (int, float)) and nform >= 5:
                    hard.append(f"{s}!{c.coordinate}={c.value}")
    c = Check("S-07", "S", "Нет чисел, вбитых вручную внутрь формульных строк")
    if hard:
        c.status, c.severity = "FAIL", "high"
        c.detail, c.refs = f"{len(hard)} ячеек: {hard[:6]}", hard[:10]
        c.fix = "Заменить число формулой по образцу соседних ячеек."
    else:
        c.detail = "Не найдено"
    checks.append(c)

    # S-08 «магические числа» внутри формул
    ok_nums = {0, 1, 2, 10, 100, 1000, 0.5, 12, 365}
    magic = []
    for s in ctx.sheets:
        if not ctx.has(s) or re.search(r"cover|list|task", s, re.I):
            continue
        for row in F[s].iter_rows():
            for cell in row:
                if not _is_formula(cell.value):
                    continue
                try:
                    for t in Tokenizer(str(_ftext(cell.value))).items:
                        if t.type == "OPERAND" and t.subtype == "NUMBER":
                            x = float(t.value)
                            if abs(x) not in ok_nums:
                                magic.append(f"{s}!{cell.coordinate}: {t.value} в {_ftext(cell.value)}")
                                break
                except Exception:
                    pass
    c = Check("S-08", "S", "Нет «магических» констант внутри формул")
    if magic:
        rows_ = {}
        for m in magic:
            key_ = re.sub(r"[A-Z]+(\d+):.*", r"\1", m.split(":")[0]) if False else m.split(":")[0].rstrip("0123456789").rstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ") + "#" + re.sub(r"^.*?!([A-Z]+)(\d+).*$", r"\2", m.split(":")[0])
            rows_.setdefault(key_, m)
        c.status, c.severity = "WARN", ("medium" if len(rows_) <= 5 else "low")
        c.detail, c.refs = f"{len(rows_)} строк с константами, напр.: {list(rows_.values())[:3]}", list(rows_.values())[:10]
        c.fix = "Вынести константу в отдельную ячейку-вход с подписью и источником."
    else:
        c.detail = "Не найдено"
    checks.append(c)

    # S-09 сценарные строки: тройка Down/Base/Up и использование результата
    refd = set()
    for s in ctx.sheets:
        for row in F[s].iter_rows():
            for cell in row:
                if _is_formula(cell.value):
                    refd |= _refs_in_formula(ctx, s, str(_ftext(cell.value)))
    ctx.referenced = refd
    triples = []
    for s in ctx.tsheets:
        ws = F[s]
        a0 = ctx.tl[s][0]
        for r in range(ctx.tl[s][2] + 1, ws.max_row + 1):
            v = _ftext(ws.cell(r, a0).value)
            if isinstance(v, str) and v.upper().startswith("=CHOOSE(SCENARIO_NUMBER"):
                rows = [int(x) for x in re.findall(r"[A-Z]+(\d+):[A-Z]+\d+", v)]
                triples.append((s, r, rows))
    ctx.triples = triples
    c = Check("S-09", "S", f"Сценарные строки ({len(triples)} шт.): Down/Base/Up на месте и подписаны верно")
    bad = []
    for s, r, rows in triples:
        labs = [ctx.label(s, x).lower() for x in rows]
        if len(rows) != 3:
            continue
        if not (("down" in labs[0]) and ("base" in labs[1]) and ("up" in labs[2])):
            bad.append(f"{s}!A{r}: строки {rows} подписи {labs}")
    if bad:
        c.status, c.severity, c.detail, c.refs = "WARN", "medium", f"{bad[:4]}", bad[:8]
    else:
        c.detail = "Порядок подписей Downside → Base → Upside везде соблюдён"
    checks.append(c)

    c = Check("S-10", "S", "Каждая сценарная строка реально используется (на неё есть ссылки)")
    dead = []
    for s, r, rows in triples:
        if (s, r) not in refd:
            dead.append(f"{s}!C{r}:V{r} «{ctx.label(s, r)}»")
    if dead:
        c.status, c.severity = "FAIL", "high"
        c.detail = f"Сценарный вход не влияет ни на одну формулу: {dead}"
        c.refs = dead
        c.fix = "Подключить строку к расчёту (например, 16_DCF!C19 должна ссылаться на выбранный сценарием WACC) или удалить её."
    else:
        c.detail = "Все выбранные строки имеют зависимые формулы"
    checks.append(c)

    # S-11 кэш Excel vs пересчёт
    c = Check("S-11", "S", "Сохранённые значения в файле совпадают с полным пересчётом (кэш не устарел)")
    if ctx.V is None:
        c.status, c.detail = "N/A", "LibreOffice не найден — пересчёт не выполнен"
    else:
        nform = nmiss = ndiff = 0
        ex = []
        for s in ctx.sheets:
            wf, wc, wv = F[s], ctx.C[s], ctx.V[s]
            for row in wf.iter_rows():
                for cell in row:
                    if not _is_formula(cell.value):
                        continue
                    nform += 1
                    a, b = wc[cell.coordinate].value, wv[cell.coordinate].value
                    if a is None and b is not None:
                        nmiss += 1
                    elif isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) > 1e-6 * max(1, abs(b)):
                        ndiff += 1
                        if len(ex) < 5:
                            ex.append(f"{s}!{cell.coordinate}: кэш {a:.4g} ≠ пересчёт {b:.4g}")
        c.detail = f"Формул: {nform}; без сохранённого значения: {nmiss}; отличаются: {ndiff}"
        if nmiss or ndiff:
            c.status, c.severity = "WARN", "high"
            c.refs = ex
            if ctx.has("16_Result"):
                c.detail += (f". NPV в файле = {ctx.C['16_Result']['B13'].value}, после пересчёта = "
                             f"{ctx.V['16_Result']['B13'].value}")
            c.fix = "Открыть в Excel, нажать Ctrl+Alt+F9 и сохранить файл; не доверять числам, пока файл не пересчитан."
    checks.append(c)

    # S-12 настройки расчёта / скрытое
    c = Check("S-12", "S", "Режим расчёта, внешние связи, скрытые листы")
    notes = []
    wbp = F.calculation
    if wbp.iterate:
        notes.append("включены итеративные вычисления (возможна циклическая ссылка)")
    if getattr(F, "_external_links", None):
        notes.append(f"внешних связей: {len(F._external_links)}")
    hid = [ws.title for ws in F.worksheets if ws.sheet_state != "visible"]
    if hid:
        notes.append(f"скрытые листы: {hid}")
    if notes:
        c.status, c.severity, c.detail = "WARN", "medium", "; ".join(notes)
    else:
        c.detail = "Итераций нет, внешних связей нет, скрытых листов нет"
    checks.append(c)

    # S-13 встроенные проверки модели
    c = Check("S-13", "S", "Встроенный лист проверок модели (Audit/Check): все проверки OK")
    aud = [s_ for s_ in ctx.sheets if re.search(r"audit|check", s_, re.I)]
    if aud:
        ws = ctx.val[aud[0]]
        stat = []
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.strip().upper() in ("FAIL", "ERROR", "PASS", "OK"):
                    stat.append(cell.value.strip().upper())
        c.detail = f"{aud[0]}: PASS/OK {sum(1 for x in stat if x in ('PASS','OK'))}, FAIL/ERROR {sum(1 for x in stat if x in ('FAIL','ERROR'))}"
        if any(x in ("FAIL", "ERROR") for x in stat):
            c.status, c.severity = "FAIL", "critical"
    else:
        c.status, c.detail = "N/A", "в модели нет встроенного листа проверок — это само по себе замечание (рекомендуется добавить)"
    checks.append(c)

    # S-14 осиротевшие расчётные строки
    c = Check("S-14", "S", "Нет «осиротевших» расчётных строк (посчитано, но никуда не используется)")
    orphan = []
    for s in ctx.tsheets:
        if re.search(r"result|audit|dcf|coeff|ratio|check|summary", s, re.I):
            continue
        ws = F[s]
        a0 = ctx.tl[s][0]
        for r in range(ctx.tl[s][2] + 1, ws.max_row + 1):
            lab = ctx.label(s, r)
            if not lab or lab.isupper() or re.search(r"check|margin|flag|marker|index \(|reserve-life|balance sheet", lab, re.I):
                continue
            if not any(_is_formula(ws.cell(r, k).value) for k in (a0, a0 + 1)):
                continue
            if (s, r) not in refd and (s, r) not in {(a_, b_) for a_, b_, _ in triples}:
                orphan.append(f"{s}!A{r} «{lab[:40]}»")
    if orphan:
        c.status, c.severity = "WARN", "low"
        c.detail = f"{len(orphan)}: {orphan[:8]}"
        c.refs = orphan[:15]
        c.fix = "Проверить: либо расчёт лишний, либо к нему забыли подключить формулу (как с инфляционным индексом)."
    else:
        c.detail = "Не найдено"
    checks.append(c)


# ───────────────────────────── A: арифметика ─────────────────────────────
def run_arithmetic(ctx: Ctx, checks: list):
    R = ctx.row

    def mk(id_, name):
        c = Check(id_, "A", name)
        checks.append(c)
        return c

    def need(c, *pairs):
        for sh, r, *subs in pairs:
            if not ctx.expect(sh, r, *subs):
                c.status, c.detail = "N/A", f"структура модели отличается ({sh} строка {r} не «{' '.join(subs)}»)"
                return False
        return True

    def verdict(c, ok, detail_ok, detail_bad, sev="high", refs=None, fix=""):
        if ok:
            c.detail = detail_ok
        else:
            c.status, c.severity, c.detail, c.refs, c.fix = "FAIL", sev, detail_bad, refs or [], fix

    # A-01 Total CAPEX
    c = mk("A-01", "Total CAPEX = сумма семи компонент (07 стр. 33)")
    if need(c, ("07_Project_Capex_DDA", 33, "total capex")):
        s = "07_Project_Capex_DDA"
        calc = sum(R(s, r) for r in (15, 18, 21, 24, 27, 29, 32))
        d, i = maxdiff(R(s, 33), calc)
        verdict(c, d <= TOL, "Совпадает во всех годах", f"{s}!{get_column_letter(C0+i)}33: разница {d:.4f}", refs=[f"{s}!{get_column_letter(C0+i)}33"])

    # A-02 профили распределения CAPEX = 100%
    c = mk("A-02", "Профили распределения CAPEX (E&E, объекты, трубопровод, инфраструктура) в сумме = 100%")
    s = "07_Project_Capex_DDA"
    if ctx.has(s):
        bad = []
        for r in (13, 16, 19, 22):
            tot = float(np.nansum(R(s, r)))
            if abs(tot - 1) > TOL:
                bad.append(f"{s}!A{r} «{ctx.label(s, r)}» сумма {tot:.3f}")
        verdict(c, not bad, "Все четыре профиля = 100%", "; ".join(bad), "high", bad,
                "Поправить строки профилей, чтобы сумма была ровно 100%.")
    else:
        c.status, c.detail = "N/A", "нет листа"

    # A-03 Opex & fiscal totals
    c = mk("A-03", "Итоги OPEX (05 стр. 44) и фискальных платежей (стр. 54) = сумма компонент")
    s = "05_Project_Revenue_Opex"
    if need(c, (s, 44, "total operating"), (s, 54, "fiscal")):
        d1, i1 = maxdiff(R(s, 44), R(s, 32) + R(s, 34) + R(s, 36) + R(s, 38) + R(s, 43))
        d2, i2 = maxdiff(R(s, 54), R(s, 49) + R(s, 51) + R(s, 53))
        verdict(c, max(d1, d2) <= TOL, "Совпадает", f"OPEX разн. {d1:.4f}, налоги разн. {d2:.4f}", refs=[f"{s}!44", f"{s}!54"])

    # A-04 PP&E rollforward
    c = mk("A-04", "PP&E: начало + CAPEX − амортизация = конец (три блока и итог)")
    s = "07_Project_Capex_DDA"
    if need(c, (s, 45, "ending"), (s, 50, "ending"), (s, 55, "ending"), (s, 60, "ending")):
        bad = []
        for o, cap, dep, e in ((42, 43, 44, 45), (47, 48, 49, 50), (52, 53, 54, 55), (57, 58, 59, 60)):
            d, i = maxdiff(R(s, e), R(s, o) + R(s, cap) - R(s, dep))
            if d > TOL:
                bad.append(f"{s}!{get_column_letter(C0+i)}{e} (разн. {d:.4f})")
        endx = R(s, 45)
        opening_chain = np.concatenate([[0.0], R(s, 45)[:-1]])
        d, i = maxdiff(R(s, 42), opening_chain)
        if d > TOL:
            bad.append(f"{s}!{get_column_letter(C0+i)}42: открытие ≠ закрытию прошлого года")
        verdict(c, not bad, "Баланс основных средств сходится", "; ".join(bad), "high", bad)

    # A-05 Debt rollforward
    c = mk("A-05", "Долг: начало + привлечение − погашение = конец; погашения ≤ остатка")
    s = "08_Debt"
    if need(c, (s, 12, "ending")):
        d, i = maxdiff(R(s, 12), R(s, 9) + R(s, 10) - R(s, 11))
        neg = float(np.nanmin(R(s, 12)))
        verdict(c, d <= TOL and neg >= -TOL, f"Сходится; минимум остатка {neg:.2f}",
                f"разн. {d:.4f} в {get_column_letter(C0+i)}12; мин. остаток {neg:.3f}", refs=[f"{s}!{get_column_letter(C0+i)}12"])

    # A-06 tax loss
    c = mk("A-06", "Налоговые убытки: перенос сходится и не уходит в минус; убыток использован ≤ налогооблагаемой прибыли")
    s = "09_Project_Tax"
    if need(c, (s, 19, "closing tax-loss"), (s, 14, "taxable")):
        bad = []
        for o, cr, ut, cl, ti in ((16, 17, 18, 19, 14), (39, 40, 41, 42, 37)):
            d, i = maxdiff(R(s, cl), R(s, o) + R(s, cr) - R(s, ut))
            if d > TOL:
                bad.append(f"{s}!{get_column_letter(C0+i)}{cl}")
            if np.nanmin(R(s, cl)) < -TOL:
                bad.append(f"{s}!{cl}: отрицательный остаток")
            over = R(s, ut) - np.maximum(R(s, ti), 0)
            if np.nanmax(over) > TOL:
                bad.append(f"{s}!{ut}: убыток списан больше прибыли")
        verdict(c, not bad, "Перенос убытков корректен (оба блока)", "; ".join(bad), "high", bad)

    # A-07 NWC
    c = mk("A-07", "Оборотный капитал: ДЗ = дни×выручка/365, КЗ = дни×OPEX/365, изменение = Δ остатка")
    s = "06_Working_Capital"
    if need(c, (s, 16, "ending")):
        day = 365.0
        d1, _ = maxdiff(R(s, 10), R(s, 8) * R(s, 9) / day)
        d2, _ = maxdiff(R(s, 13), R(s, 11) * R(s, 12) / day)
        nwc = R(s, 10) - R(s, 13)
        d3, _ = maxdiff(R(s, 16), nwc)
        d4, i4 = maxdiff(R(s, 15), np.diff(np.concatenate([[0.0], nwc])))
        verdict(c, max(d1, d2, d3, d4) <= TOL, "Совпадает", f"разн.: ДЗ {d1:.3f}, КЗ {d2:.3f}, NWC {d3:.3f}, ΔNWC {d4:.3f}", refs=[f"{s}!15"])

    # A-08 reserves
    c = mk("A-08", "Запасы: добыча за весь период = исходные запасы − остаток; остаток ≥ 0; добыча ≤ мощность")
    s = "04_Project_Production"
    if need(c, (s, 66, "gross oil"), (s, 67, "closing")):
        init = ctx.cell("02_Gen_Assumptions", "C55")
        prod, close_ = R(s, 66), R(s, 67)
        bad = []
        if abs(np.nansum(prod) - (init - close_[-1])) > TOL:
            bad.append(f"Σ добычи {np.nansum(prod):.3f} ≠ запасы {init} − остаток {close_[-1]:.3f}")
        if np.nanmin(close_) < -TOL:
            bad.append("остаток запасов < 0")
        if np.nanmax(prod - R(s, 63)) > TOL:
            bad.append("добыча выше мощности подготовки")
        verdict(c, not bad, f"Σ добычи {np.nansum(prod):.1f} млн барр. из {init}; остаток на конец {close_[-1]:.1f}",
                "; ".join(bad), "high", [f"{s}!66", f"{s}!67"])

    # A-09 balance sheet independent
    c = mk("A-09", "Баланс: активы = пассивы + капитал в каждом году (пересчитано независимо)")
    s = "13_Balance_Sheet"
    if need(c, (s, 18, "total assets"), (s, 37, "total liabilities")):
        a = R(s, 9) + R(s, 10) + R(s, 11) + R(s, 12) + R(s, 14) + R(s, 15) + R(s, 16)
        l = R(s, 21) + R(s, 22) + R(s, 23) + R(s, 25) + R(s, 26) + R(s, 27) + R(s, 32) + R(s, 33) + R(s, 34) + R(s, 35)
        d, i = maxdiff(a, l)
        verdict(c, d <= TOL, f"Макс. расхождение {d:.2e}", f"{s}: {year(i)} расхождение {d:.4f}", "critical", [f"{s}!{get_column_letter(C0+i)}18"])

    # A-10 DCF recompute
    c = mk("A-10", "DCF: фактор дисконтирования, PV, NPV и IRR пересчитаны независимо")
    s = "16_DCF"
    if need(c, (s, 14, "free cash flow"), (s, 21, "present value")) and ctx.has("16_Result"):
        fcf = R(s, 14)
        w = R(s, 19)
        n = R(s, 18)
        df = 1 / (1 + w) ** n
        d1, _ = maxdiff(R(s, 20), df)
        pv = fcf * df
        d2, _ = maxdiff(R(s, 21), pv)
        npv_model = float(ctx.cell("16_Result", "B13"))
        d3 = abs(npv_model - pv.sum())
        irr_model = ctx.cell("16_Result", "B14")
        irr_mine = irr_bisect(fcf)
        d4 = abs(float(irr_model) - irr_mine) if isinstance(irr_model, (int, float)) and not math.isnan(irr_mine) else 0
        ok = max(d1, d2, d3) <= TOL and d4 <= 1e-4
        verdict(c, ok, f"NPV {npv_model:.3f} (пересчёт {pv.sum():.3f}); IRR {float(irr_model):.4f} (независимо {irr_mine:.4f})",
                f"DF {d1:.2e}, PV {d2:.2e}, NPV {d3:.3f}, IRR {d4:.5f}", "critical", ["16_Result!B13", "16_Result!B14"])

    # A-11 FCF recompute
    c = mk("A-11", "FCF = выручка − затраты − фискальные − CIT − ΔNWC − CAPEX (16_DCF стр. 14) и связь с листами-источниками")
    if need(c, (s, 14, "free cash flow")):
        calc = R(s, 8) - R(s, 9) - R(s, 10) - R(s, 11) - R(s, 12) - R(s, 13)
        d, i = maxdiff(R(s, 14), calc)
        src = {8: ("05_Project_Revenue_Opex", 22), 9: ("05_Project_Revenue_Opex", 44), 10: ("05_Project_Revenue_Opex", 54),
               12: ("06_Working_Capital", 15), 13: ("07_Project_Capex_DDA", 35)}
        bad = []
        for r, (sh, rr) in src.items():
            dd, ii = maxdiff(R(s, r), R(sh, rr))
            if dd > TOL:
                bad.append(f"{s}!{get_column_letter(C0+ii)}{r} ≠ {sh}!{rr} (разн. {dd:.3f})")
        verdict(c, d <= TOL and not bad, "FCF и входы DCF совпадают с листами-источниками",
                f"FCF разн. {d:.4f}; " + "; ".join(bad), "high", bad)


# ───────────────────────────── F: финансовая логика ─────────────────────────────
def run_financial(ctx: Ctx, checks: list):
    R = ctx.row
    sd = "16_DCF"

    def mk(id_, name):
        c = Check(id_, "F", name)
        checks.append(c)
        return c

    def na(c, why):
        c.status, c.detail = "N/A", why
        return c

    # F-01 WACC для DCF vs сценарный WACC
    c = mk("F-01", "Ставка дисконтирования в DCF берётся из сценариев (02 стр. 49), а не из отдельного расчёта")
    if ctx.has(sd) and ctx.has("02_Gen_Assumptions") and ctx.has("15_WACC"):
        f19 = str(_ftext(ctx.F[sd]["C19"].value))
        scen = R("02_Gen_Assumptions", 49)
        wacc_dcf = R(sd, 19)
        uses_scen = "02_Gen" in f19 or "wacc" in f19.lower() and "15_WACC" not in f19
        if "15_WACC" in f19 and (("02_Gen_Assumptions", 49) not in getattr(ctx, "referenced", set())):
            c.status, c.severity = "FAIL", "high"
            c.detail = (f"16_DCF!C19 = {f19} → {wacc_dcf[0]:.2%}, а сценарная ставка 02!C49 = {scen[0]:.2%} (Down/Base/Up 17/15/13%) "
                        f"нигде не используется. Переключение сценария не меняет ставку дисконтирования.")
            c.refs = ["16_DCF!C19", "02_Gen_Assumptions!C46:V49", "15_WACC!C19"]
            c.fix = ("Решить, какая ставка «главная»: либо 16_DCF!C19:V19 = '02_Gen_Assumptions'!C49, либо убрать строки 46–49 из 02 "
                     "и добавить в 15_WACC сценарную надбавку.")
        else:
            c.detail = "DCF использует сценарную ставку"
    else:
        na(c, "нет нужных листов")

    # F-02 CAPM
    c = mk("F-02", "WACC (15_WACC): формула CAPM и отсутствие зашитых констант")
    s = "15_WACC"
    if ctx.has(s):
        f17 = str(_ftext(ctx.F[s]["C17"].value))
        f16 = str(_ftext(ctx.F[s]["C16"].value))
        issues, refs = [], []
        if re.search(r"C5\+C15\*C6\b", f17.replace(" ", "")) and "-" not in f17:
            issues.append(f"C17 = {f17}: премия за риск = β×rm, где rm — «Market rate» {ctx.cell(s,'C6'):.2%}. "
                          f"Классическая CAPM: rf + β×(rm − rf). Если rm — доходность рынка, премия занижена/завышена: "
                          f"β(rm−rf) = {ctx.cell(s,'C15')*(ctx.cell(s,'C6')-ctx.cell(s,'C5')):.4f} против "
                          f"β·rm = {ctx.cell(s,'C15')*ctx.cell(s,'C6'):.4f}")
            refs.append(f"{s}!C17")
        if re.search(r"\d\.\d+", f16):
            issues.append(f"C16 = {f16}: инфляционный/девальвационный параметр 0.165 зашит внутри формулы")
            refs.append(f"{s}!C16")
        if issues:
            c.status, c.severity, c.detail, c.refs = "WARN", "medium", " | ".join(issues), refs
            c.fix = "Вынести 16.5% в ячейку-вход; подтвердить у преподавателя, rm — это доходность рынка или премия."
        else:
            c.detail = "OK"
    else:
        na(c, "нет 15_WACC")

    # F-03 Payback
    c = mk("F-03", "Срок окупаемости: формула сверена с независимым расчётом")
    if ctx.has(sd) and ctx.has("16_Result"):
        fcf = R(sd, 14)
        cum = np.cumsum(fcf)
        idx = next((i for i in range(1, len(cum)) if cum[i] > 0 and cum[i - 1] < 0), None)
        if idx is None:
            c.detail = "Накопленный FCF не переходит через 0 — окупаемости нет"
        else:
            true_pb = idx + (-cum[idx - 1]) / fcf[idx]          # idx лет полных + доля
            model_pb = ctx.cell("16_Result", "B16")
            fm = str(_ftext(ctx.F[sd]["C25"].value)) + " / " + str(_ftext(ctx.F[sd]["C26"].value))
            if abs(true_pb - float(model_pb)) > 0.01:
                c.status, c.severity = "FAIL", "high"
                my = int(ctx.cell("16_Result", "B15"))
                c.detail = (f"В модели срок окупаемости {float(model_pb):.2f} лет (год {my}), независимый расчёт даёт {true_pb:.2f} лет "
                            f"(год {year(idx)}). Причины: (1) накопленный FCF в стр. 15 посчитан неверно (см. F-04); "
                            f"(2) доля года в 16_DCF стр. 25 = {fm.split(' / ')[0]}, то есть накопленное на конец года / FCF года, "
                            f"а нужно −накопленное на начало года / FCF года.")
                c.refs = ["16_DCF!C25:V25", "16_DCF!C26:V26", "16_Result!B16"]
                c.fix = "После исправления стр. 15: в стр. 25 =-B15/C14*C24, в стр. 26 =(C18-1)*C24+C25; то же для дисконтированного (стр. 29)."
            else:
                c.detail = f"Модель {float(model_pb):.2f} = независимый {true_pb:.2f} лет"
        # дисконтированный
        pvc = np.cumsum(R(sd, 21))
        idx2 = next((i for i in range(1, len(pvc)) if pvc[i] > 0 and pvc[i - 1] < 0), None)
        if idx2 is not None:
            true_d = idx2 + (-pvc[idx2 - 1]) / R(sd, 21)[idx2]
            model_d = float(ctx.cell("16_Result", "B18"))
            if abs(true_d - model_d) > 0.01 and c.status == "PASS":
                c.status, c.severity = "FAIL", "high"
            if abs(true_d - model_d) > 0.01:
                c.detail += f" | дисконтированный: модель {model_d:.2f} vs независимо {true_d:.2f}"
    else:
        na(c, "нет 16_DCF/16_Result")

    # F-04 Накопленный FCF
    c = mk("F-04", "Накопленный FCF (16_DCF стр. 15 и 22) = нарастающий итог стр. 14 и 21; «Peak funding» на нём построен")
    if ctx.has(sd):
        cum_m, cumd_m = R(sd, 15), R(sd, 22)
        cum_t, cumd_t = np.cumsum(R(sd, 14)), np.cumsum(R(sd, 21))
        d1, i1 = maxdiff(cum_m, cum_t)
        i1 = int(np.argmax(np.abs(cum_m - cum_t) > TOL))
        d2, i2 = maxdiff(cumd_m, cumd_t)
        f15, f15b = str(_ftext(ctx.F[sd]["C15"].value)), str(_ftext(ctx.F[sd]["D15"].value))
        if d1 > TOL or d2 > TOL:
            pf = ctx.cell("16_Result", "B12") if ctx.has("16_Result") else None
            c.status, c.severity = "FAIL", "critical"
            c.detail = (f"16_DCF!D15 = {f15b} — это сумма двух соседних лет FCF, а не накопленный итог (ссылка на строку 14 вместо 15). "
                        f"Пример: {year(i1)} модель {cum_m[i1]:.1f}, должно быть {cum_t[i1]:.1f}. Аналогично строка 22 (дисконтированный). "
                        f"Из-за этого неверны: Peak funding requirement (16_Result!B12 = {pf if pf is None else round(float(pf),1)}, "
                        f"по нарастающему итогу {-cum_t.min():.1f}), год и срок окупаемости (16_Result!B15:B18).")
            c.refs = ["16_DCF!C15:V15", "16_DCF!C22:V22", "16_Result!B12", "16_Result!B15:B18"]
            c.fix = ("16_DCF!D15: =D14+C15 (а не =D14+C14); 16_DCF!D22: =D21+C22 (а не =D21+C21); перепроверить 16_Result!B12, B15–B18. "
                     "NPV и IRR от этой ошибки не страдают.")
        else:
            c.detail = "Строки 15 и 22 = нарастающий итог"
    else:
        na(c, "нет 16_DCF")

    # F-05 NPV vs IRR vs WACC
    c = mk("F-05", "Согласованность NPV, IRR и ставки: NPV>0 ⇔ IRR>WACC")
    if ctx.has("16_Result"):
        npv = float(ctx.cell("16_Result", "B13"))
        irr = ctx.cell("16_Result", "B14")
        w = float(R(sd, 19)[0])
        if isinstance(irr, (int, float)):
            ok = (npv > 0) == (irr > w)
            c.detail = f"NPV {npv:.2f}; IRR {irr:.2%}; WACC {w:.2%}"
            if not ok:
                c.status, c.severity = "FAIL", "high"
        else:
            c.status, c.severity, c.detail = "WARN", "medium", f"IRR не число ({irr})"
    else:
        na(c, "нет 16_Result")

    # F-06 CIT в DCF — без левереджа
    c = mk("F-06", "DCF использует налог БЕЗ долга (unlevered), а не налог с процентами")
    if ctx.has("09_Project_Tax") and ctx.has(sd):
        d1, _ = maxdiff(R(sd, 11), R("09_Project_Tax", 49))        # блок 2 — без процентов
        d2, _ = maxdiff(R(sd, 11), R("09_Project_Tax", 26))        # блок 1 — с процентами
        paid2 = R("09_Project_Tax", 50)
        if d1 <= TOL:
            c.detail = "16_DCF!C11 = налог из блока «без процентов» (09 стр. 49)"
        elif d2 <= TOL:
            c.status, c.severity = "FAIL", "high"
            c.detail = "DCF берёт налог с учётом процентов по долгу (09 стр. 26) — это смешивает финансирование и проект"
        else:
            # налог из DCF может быть кассовым (лаг в год) — сверим с «оплаченным»
            d3, _ = maxdiff(R(sd, 11), paid2)
            if d3 <= TOL:
                c.detail = "16_DCF!C11 = налог без процентов, оплаченный с лагом в год (09 стр. 50)"
            else:
                c.status, c.severity = "WARN", "medium"
                c.detail = f"16_DCF!C11 не совпадает ни с одним из блоков налога (разн. {min(d1,d2,d3):.3f})"
    else:
        na(c, "нет листов")

    # F-07 Дивиденды
    c = mk("F-07", "Дивиденды: ≥ 0, ≤ доступных денег, ≤ накопленной прибыли")
    s = "11_Equity"
    if ctx.has(s) and ctx.expect(s, 19, "dividends"):
        div, cash, prof = R(s, 19), R(s, 17), R(s, 18)
        bad = []
        if np.nanmin(div) < -TOL:
            bad.append("отрицательные дивиденды")
        if np.nanmax(div - cash) > TOL or np.nanmax(div - prof) > TOL:
            bad.append("дивиденды выше доступных денег/прибыли")
        c.detail = "OK" if not bad else "; ".join(bad)
        if bad:
            c.status, c.severity = "FAIL", "high"
    else:
        na(c, "структура отличается")

    # F-08 Деньги/овердрафт
    c = mk("F-08", "Денежные средства и овердрафт: оба ≥ 0 и не бывают положительными одновременно")
    s = "10_Cash_Flow"
    if ctx.has(s) and ctx.expect(s, 35, "cash on hand") and ctx.expect(s, 41, "overdraft"):
        cash, od = R(s, 35), R(s, 41)
        both = [year(i) for i in range(len(cash)) if cash[i] > TOL and od[i] > TOL]
        neg = np.nanmin(cash) < -TOL or np.nanmin(od) < -TOL
        if both or neg:
            c.status, c.severity = "FAIL", "high"
            c.detail = f"Одновременно деньги и овердрафт: {both}; отрицательные значения: {neg}"
        else:
            c.detail = f"Макс. овердрафт {np.nanmax(od):.1f} KZT bn; макс. остаток денег {np.nanmax(cash):.1f}"
    else:
        na(c, "структура отличается")

    # F-09 Мощность / первая нефть
    c = mk("F-09", "Добыча равна нулю до первой нефти и не превышает ограничения (запасы, мощность, потенциал)")
    s = "04_Project_Production"
    if ctx.has(s) and ctx.expect(s, 66, "gross"):
        prod = R(s, 66)
        fo = int(ctx.cell(s, "C64"))
        pre = [year(i) for i in range(len(prod)) if year(i) < fo and prod[i] > TOL]
        limit = np.minimum(np.minimum(R(s, 65), R(s, 62)), R(s, 63))
        over = np.nanmax(prod - limit)
        if pre or over > TOL:
            c.status, c.severity = "FAIL", "high"
            c.detail = f"Добыча до первой нефти: {pre}; превышение лимита {over:.3f}"
        else:
            c.detail = f"Первая нефть {fo}; пик добычи {np.nanmax(prod):.2f} млн барр."
    else:
        na(c, "структура отличается")

    # F-10 Водные затраты на produced water
    c = mk("F-10", "Затраты на воду считаются от Produced water, а не от добычи нефти (замечание лекции)")
    s = "05_Project_Revenue_Opex"
    if ctx.has(s):
        f = str(_ftext(ctx.F[s]["C34"].value))
        if "Produced_water" in f:
            c.detail = f"05!C34 = {f}"
        else:
            c.status, c.severity, c.detail = "FAIL", "high", f"05!C34 = {f} — не ссылается на Produced_water"
            c.refs = [f"{s}!C34"]
    else:
        na(c, "нет листа")

    # F-11 Экспортная пошлина и рента зависят от доли экспорта
    c = mk("F-11", "Пошлина и рентный налог начисляются только на экспортную часть выручки")
    if ctx.has(s):
        f51, f53 = str(_ftext(ctx.F[s]["C51"].value)), str(_ftext(ctx.F[s]["C53"].value))
        ok = "C17" in f51 and "C17" in f53
        c.detail = f"C51 = {f51}; C53 = {f53}"
        if not ok:
            c.status, c.severity = "FAIL", "high"
            c.refs = [f"{s}!C51", f"{s}!C53"]
    else:
        na(c, "нет листа")

    # F-12 Ликвидация (decommissioning)
    c = mk("F-12", "Затраты на ликвидацию месторождения учтены (бюджет > 0 ⇒ профиль не нулевой)")
    s = "07_Project_Capex_DDA"
    if ctx.has(s) and ctx.expect(s, 30, "site restoration"):
        prof = R(s, 30)
        budget = R(s, 31)
        if np.nansum(budget) > 0 and np.nansum(prof) == 0:
            c.status, c.severity = "WARN", "high"
            c.detail = (f"Бюджет ликвидации {budget[0]:.0f} USD m задан (07!C31), но профиль расходов (07!C30:V30) = 0% во всех годах → "
                        f"в модели затрат на ликвидацию нет, NPV завышен. В балансе нет резерва (13!A26 пусто).")
            c.refs = ["07_Project_Capex_DDA!C30:V30", "07_Project_Capex_DDA!C31"]
            c.fix = "Задать профиль (например, 100% в последний год добычи) и резерв на вывод из эксплуатации."
        else:
            c.detail = f"Профиль ликвидации Σ = {np.nansum(prof):.0%}"
    else:
        na(c, "структура отличается")

    # F-13 Порядок сценариев
    c = mk("F-13", "Сценарные входы: Base лежит между Downside и Upside (нет перепутанных сценариев)")
    bad = []
    for sh, r, rows in getattr(ctx, "triples", []):
        if len(rows) != 3:
            continue
        a, b, d = (ctx.row(sh, x) for x in rows)
        lo, hi = np.minimum(a, d), np.maximum(a, d)
        if np.any(b < lo - 1e-12) or np.any(b > hi + 1e-12):
            bad.append(f"{sh}!{r} «{ctx.label(sh, r)}»")
        elif np.allclose(a, d) and not np.allclose(a, b):
            bad.append(f"{sh}!{r}: Down = Up ≠ Base")
    if not getattr(ctx, "triples", []):
        na(c, "сценарные строки не найдены")
    elif bad:
        c.status, c.severity, c.detail, c.refs = "WARN", "medium", f"{bad[:6]}", bad[:8]
    else:
        c.detail = f"{len(ctx.triples)} троек: Base всегда между Down и Up"

    # F-14 Реальные/номинальные значения
    c = mk("F-14", "Инфляция: рассчитанный индекс инфляции реально применяется в затратах/ценах")
    s = "02_Gen_Assumptions"
    if ctx.has(s) and ctx.expect(s, 24, "inflation index"):
        used = (s, 24) in ctx.referenced
        used23 = (s, 23) in ctx.referenced
        if not used:
            c.status, c.severity = "WARN", "medium"
            c.detail = (f"Индекс инфляции 02!C24:V24 (вырастает до {ctx.row(s,24)[-1]:.2f}×) никуда не подключён; "
                        f"стоимости OPEX/CAPEX заданы в «реальных» USD и растут только через эскалацию постоянных затрат "
                        f"(02 стр. 27) — смесь реальных и номинальных величин при номинальной ставке дисконтирования.")
            c.refs = ["02_Gen_Assumptions!C21:V24"]
            c.fix = "Либо применить индекс к затратам и CAPEX, либо явно считать модель в постоянных ценах и снизить ставку до реальной."
        else:
            c.detail = "Индекс подключён"
    else:
        na(c, "структура отличается")

    # F-15 Остаток запасов в конце горизонта
    c = mk("F-15", "Горизонт модели покрывает срок жизни запасов (нет «недобытых» запасов без остаточной стоимости)")
    s = "04_Project_Production"
    if ctx.has(s) and ctx.expect(s, 67, "closing"):
        left = float(ctx.row(s, 67)[-1])
        init = float(ctx.cell("02_Gen_Assumptions", "C55"))
        if left > 0.02 * init:
            c.status, c.severity = "WARN", "low"
            c.detail = f"К {year(19)} остаётся {left:.1f} млн барр. ({left/init:.0%} запасов) — терминальной стоимости нет, NPV консервативен"
        else:
            c.detail = f"Остаток запасов на конец горизонта {left:.1f} млн барр."
    else:
        na(c, "структура отличается")

    # F-16 Налоговый учёт: убытки при отрицательной базе
    c = mk("F-16", "CIT: налог = ставка × налоговая база, не отрицательный; ставка в допустимых пределах")
    s = "09_Project_Tax"
    if ctx.has(s):
        rate = R(s, 24)
        cit = R(s, 26)
        base = R(s, 22)
        d, _ = maxdiff(cit, rate * base)
        okr = (np.nanmin(rate) >= 0) and (np.nanmax(rate) <= 0.5)
        if d > TOL or np.nanmin(cit) < -TOL or not okr:
            c.status, c.severity = "FAIL", "high"
            c.detail = f"разн. {d:.4f}; мин. налог {np.nanmin(cit):.3f}; ставка {rate[0]:.0%}"
        else:
            c.detail = f"Ставка {rate[0]:.0%}; налог = ставка × база во всех годах"
    else:
        na(c, "нет листа")

    # F-17 Проценты: ставка по долгу
    c = mk("F-17", "Затраты по долгу: проценты = ставка × (начало + привлечение); ставки в разумных границах (0–40%)")
    s = "08_Debt"
    if ctx.has(s) and ctx.expect(s, 14, "interest"):
        d, _ = maxdiff(R(s, 14), R(s, 13) * (R(s, 9) + R(s, 10)))
        rt = R(s, 13)
        if d > TOL or np.nanmax(rt) > 0.4 or np.nanmin(rt) < 0:
            c.status, c.severity = "WARN", "medium"
            c.detail = f"разн. {d:.4f}; ставка {np.nanmin(rt):.0%}–{np.nanmax(rt):.0%}"
        else:
            c.detail = f"Ставка {rt[0]:.0%}"
    else:
        na(c, "структура отличается")

    # F-18 Диапазон процентных входов
    c = mk("F-18", "Процентные входы лежат в диапазоне 0–100% (кроме инфляции/индексов)")
    bad = []
    for s in ctx.tsheets:
        ws = ctx.F[s]
        for r in range(ctx.tl[s][2] + 1, ws.max_row + 1):
            unit = str(ws.cell(r, 2).value or "")
            if unit.strip() == "%" and not _is_formula(ws.cell(r, ctx.tl[s][0]).value):
                vals = ctx.row(s, r)
                if np.nanmax(vals) > 1.0 + 1e-9 or np.nanmin(vals) < -0.5:
                    bad.append(f"{s}!{r} «{ctx.label(s, r)[:35]}» [{np.nanmin(vals):.2f}…{np.nanmax(vals):.2f}]")
    if bad:
        c.status, c.severity, c.detail, c.refs = "WARN", "medium", f"{bad[:5]}", bad[:8]
    else:
        c.detail = "Все %-входы в диапазоне"

    # F-19 Постоянные затраты после окончания добычи
    c = mk("F-19", "Постоянные затраты (OPEX) прекращаются, когда добыча закончилась")
    s5, s4 = "05_Project_Revenue_Opex", "04_Project_Production"
    if ctx.has(s5) and ctx.has(s4) and ctx.expect(s5, 36, "fixed field") and ctx.expect(s4, 66, "gross"):
        prod, fx = R(s4, 66), R(s5, 36)
        tail = [i for i in range(len(prod)) if prod[i] <= TOL and fx[i] > TOL and year(i) >= int(ctx.cell(s4, "C64"))]
        if tail:
            c.status, c.severity = "WARN", "high"
            c.detail = (f"Добыча = 0 в {[year(i) for i in tail]}, но постоянные затраты на месторождение продолжают начисляться "
                        f"({sum(fx[i] for i in tail):.1f} KZT bn, 05!{get_column_letter(C0+tail[0])}36…). Формула 05!C36 зависит только от флага «год ≥ первая нефть», "
                        f"а не от наличия добычи → отрицательные FCF в конце горизонта и заниженный NPV.")
            c.refs = [f"{s5}!C36:V36"]
            c.fix = "Умножить формулу 05!C36 на флаг (Gross_oil_production>0) или на 1 − флаг исчерпания запасов."
        else:
            c.detail = "Постоянные затраты прекращаются вместе с добычей"
    else:
        na(c, "структура отличается")


# ───────────────────────────── C: change-тесты ─────────────────────────────
def _edit(src: Path, dst: Path, edits: dict):
    wb = load_workbook(src)
    for (sheet, addr), v in edits.items():
        ws = wb[sheet]
        if ":" in addr:
            for row in ws[addr]:
                for cell in row:
                    cell.value = v(cell.value) if callable(v) else v
        else:
            ws[addr].value = v(ws[addr].value) if callable(v) else v
    wb.save(dst)


def _snap(path: Path):
    wb = load_workbook(path, data_only=True)
    out = {"errors": error_cells(wb, 50), "n_err": len(error_cells(wb, 5000))}
    try:
        out["npv"] = wb["16_Result"]["B13"].value
        out["irr"] = wb["16_Result"]["B14"].value
        out["status"] = wb["18_Audit"]["B4"].value
        out["bal"] = float(np.nansum([abs(wb["13_Balance_Sheet"].cell(39, c).value or 0) for c in range(C0, C1 + 1)
                                      if isinstance(wb["13_Balance_Sheet"].cell(39, c).value, (int, float))]))
        out["rev"] = float(sum(x for x in (wb["05_Project_Revenue_Opex"].cell(22, c).value for c in range(C0, C1 + 1))
                               if isinstance(x, (int, float))))
        out["wacc"] = wb["16_DCF"]["C19"].value
    except Exception as e:  # noqa
        out["exc"] = str(e)
    return out


def run_change_tests(ctx: Ctx, checks: list, soffice: str, workdir: Path):
    S = "02_Gen_Assumptions"
    variants = {
        "base": {},
        "down": {("00_Cover", "B19"): "Downside"},
        "up": {("00_Cover", "B19"): "Upside"},
        "brent_up": {(S, "C30:V30"): lambda v: v * 1.1 if isinstance(v, (int, float)) else v},
        "brent_dn": {(S, "C30:V30"): lambda v: v * 0.9 if isinstance(v, (int, float)) else v},
        "delay_p1": {(S, "C10:V10"): 1},
        "delay_m1": {(S, "C10:V10"): -1},
        "wacc_hi": {(S, "C47:V47"): 0.25},
        "capex_up": {("07_Project_Capex_DDA", "C10:V10"): 1.2},
        "brent_low": {(S, "C30:V30"): 10},
        "reserves_half": {(S, "C53:V53"): lambda v: v * 0.5 if isinstance(v, (int, float)) else v},
    }
    vd = workdir / "variants"
    vd.mkdir(exist_ok=True)
    files = []
    for k, ed in variants.items():
        p = vd / f"{k}.xlsx"
        try:
            _edit(ctx.path, p, ed)
            files.append(p)
        except Exception as e:
            checks.append(Check("C-00", "C", f"Не удалось создать вариант {k}", "N/A", detail=str(e)))
    done = recalc_files(files, workdir, soffice)
    snaps = {p.stem: _snap(p) for p in done}
    ctx.snaps = snaps
    g = snaps.get

    def npv(k):
        v = g(k, {}).get("npv")
        return float(v) if isinstance(v, (int, float)) else float("nan")

    # C-01 сценарии
    c = Check("C-01", "C", "Переключатель сценария: NPV строго Downside < Base < Upside, ошибок нет")
    if all(k in snaps for k in ("down", "base", "up")):
        d, b, u = npv("down"), npv("base"), npv("up")
        errs = sum(snaps[k]["n_err"] for k in ("down", "base", "up"))
        c.detail = f"NPV: Downside {d:.1f} | Base {b:.1f} | Upside {u:.1f}; ошибок: {errs}"
        if not (d < b < u) or errs:
            c.status, c.severity = "FAIL", "high"
    else:
        c.status, c.detail = "N/A", "варианты не посчитаны"
    checks.append(c)

    # C-02 Brent
    c = Check("C-02", "C", "Brent ±10%: NPV и выручка двигаются в нужную сторону")
    if all(k in snaps for k in ("brent_up", "brent_dn", "base")):
        up, dn, b = npv("brent_up"), npv("brent_dn"), npv("base")
        ru, rd, rb = snaps["brent_up"]["rev"], snaps["brent_dn"]["rev"], snaps["base"]["rev"]
        c.detail = f"NPV: −10% → {dn:.1f}; база {b:.1f}; +10% → {up:.1f}. Выручка: {rd/rb-1:+.1%} / {ru/rb-1:+.1%}"
        if not (dn < b < up) or not (rd < rb < ru):
            c.status, c.severity = "FAIL", "high"
        c.detail += f". Эластичность NPV к цене ≈ {(up-dn)/b/0.2:.1f}× " if b else ""
    else:
        c.status, c.detail = "N/A", "варианты не посчитаны"
    checks.append(c)

    # C-03 Сдвиг первой нефти
    c = Check("C-03", "C", "Сдвиг первой нефти ±1 год: модель не ломается (нет #REF!/#VALUE!), аудит срабатывает")
    if "delay_p1" in snaps and "delay_m1" in snaps:
        p, m = snaps["delay_p1"], snaps["delay_m1"]
        c.detail = (f"+1 год: NPV {npv('delay_p1'):.1f}, ошибок {p['n_err']}, 18_Audit {p['status']}; "
                    f"−1 год: NPV {npv('delay_m1'):.1f}, ошибок {m['n_err']}, 18_Audit {m['status']}")
        probs = []
        if p["n_err"]:
            probs.append(f"+1: {p['errors'][:3]}")
        if m["n_err"]:
            probs.append(f"−1: {m['errors'][:3]}")
        if probs:
            c.status, c.severity = "FAIL", "high"
            c.refs = (p["errors"] + m["errors"])[:6]
            c.detail += " | " + "; ".join(probs)
            c.fix = "Обернуть формулы в IFERROR/ограничить диапазон INDEX/MATCH; добавить в 18_Audit проверку на ошибки значений."
    else:
        c.status, c.detail = "N/A", "варианты не посчитаны"
    checks.append(c)

    # C-04 WACC
    c = Check("C-04", "C", "Изменение сценарного WACC (02 стр. 47) меняет NPV")
    if "wacc_hi" in snaps and "base" in snaps:
        b, w = npv("base"), npv("wacc_hi")
        c.detail = f"WACC base 15%→25%: NPV {b:.2f} → {w:.2f}"
        if abs(b - w) < TOL:
            c.status, c.severity = "FAIL", "high"
            c.detail += " — NPV не изменился: сценарная ставка в расчёте не участвует (см. F-01)"
            c.refs = ["02_Gen_Assumptions!C47:V47", "16_DCF!C19"]
    else:
        c.status, c.detail = "N/A", "варианты не посчитаны"
    checks.append(c)

    # C-05 CAPEX
    c = Check("C-05", "C", "CAPEX +20%: NPV падает, баланс сходится")
    if "capex_up" in snaps:
        b, x = npv("base"), npv("capex_up")
        c.detail = f"NPV {b:.1f} → {x:.1f} (Δ {x-b:+.1f}); баланс Σ|разн.| = {snaps['capex_up']['bal']:.2e}; 18_Audit {snaps['capex_up']['status']}"
        if not (x < b) or snaps["capex_up"]["bal"] > 0.01 or snaps["capex_up"]["n_err"]:
            c.status, c.severity = "FAIL", "high"
    else:
        c.status, c.detail = "N/A", "вариант не посчитан"
    checks.append(c)

    # C-06 Стресс
    c = Check("C-06", "C", "Стресс-тесты (Brent = 10 USD, запасы −50%): нет ошибок, баланс сходится, NPV отрицательный/меньше")
    if "brent_low" in snaps and "reserves_half" in snaps:
        a, r = snaps["brent_low"], snaps["reserves_half"]
        c.detail = (f"Brent 10: NPV {npv('brent_low'):.0f}, ошибок {a['n_err']}, баланс {a['bal']:.2e}, 18_Audit {a['status']} | "
                    f"запасы 50%: NPV {npv('reserves_half'):.0f}, ошибок {r['n_err']}, баланс {r['bal']:.2e}, 18_Audit {r['status']}")
        if a["bal"] > 0.01 or r["bal"] > 0.01 or not npv("brent_low") < 0:
            c.status, c.severity = "FAIL", "high"
        elif a["n_err"] or r["n_err"]:
            c.status, c.severity = "WARN", "medium"
            c.detail += f". Ошибки значений в стрессе: {(a['errors'] + r['errors'])[:4]} (IRR/окупаемость дают #N/A, когда проект не окупается)"
            c.fix = "Обернуть IRR и MATCH окупаемости в IFERROR(…;\"нет окупаемости\")."
    else:
        c.status, c.detail = "N/A", "варианты не посчитаны"
    checks.append(c)

    # C-07 Слепота встроенного аудита
    c = Check("C-07", "C", "Встроенный 18_Audit «видит» поломки: нет вариантов с ошибками значений и статусом PASS")
    blind = [k for k, s in snaps.items() if s.get("n_err", 0) > 0 and s.get("status") == "PASS"]
    if blind:
        c.status, c.severity = "FAIL", "high"
        c.detail = (f"В вариантах {blind} в модели есть ошибки ({[snaps[k]['errors'][:2] for k in blind][:2]}), но 18_Audit показывает PASS: "
                    f"его 5 проверок не ловят ошибки значений.")
        c.fix = "Добавить в 18_Audit строку: =SUMPRODUCT(--ISERROR(<ключевые диапазоны>)) = 0 и проверки на отрицательные запасы/денежные средства."
    else:
        c.detail = "Все поломки ловятся встроенным аудитом"
    checks.append(c)



# ───────────────────── УНИВЕРСАЛЬНЫЕ ПРОВЕРКИ (любая модель с временной шкалой) ─────────────────────
def _find_rows(ctx: Ctx, pattern: str, exclude: str | None = None, sheets=None):
    out = []
    for s_ in sheets or ctx.tsheets:
        ws = ctx.F[s_]
        for r in range(ctx.tl[s_][2] + 1, ws.max_row + 1):
            lab = str(ws.cell(r, 1).value or "")
            if not lab:
                continue
            if re.search(pattern, lab, re.I) and not (exclude and re.search(exclude, lab, re.I)):
                out.append((s_, r))
    return out


def _stem(lab: str) -> str:
    x = re.sub(r"\b(opening|beginning|begin|closing|ending|end|balance|of|the|at|year)\b", " ", lab.lower())
    return re.sub(r"[^a-zа-я0-9]+", " ", x).strip()


def _first_num(ctx: Ctx, sheet: str, row: int):
    ws = ctx.val[sheet]
    for c in range(2, 8):
        v = ws.cell(row, c).value
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return float(v), f"{sheet}!{get_column_letter(c)}{row}"
    return None, None


def _rate_series(ctx: Ctx, sheet: str, row: int, n: int | None = None) -> np.ndarray:
    """
    Ставка дисконтирования по годам.
      * строка меняется по годам -> берём как есть;
      * задана одной ячейкой: первая ячейка ненулевая, остальные пустые/нулевые -> эта ставка на все годы;
      * вся строка пустая -> первое число в колонках B..G (ставка слева от шкалы лет).
    """
    rt = ctx.row(sheet, row) if sheet in ctx.tl else np.array([])
    n = n or len(rt)
    if len(rt) and np.isfinite(rt).all():
        if rt[0] != 0 and np.allclose(rt[1:], 0):
            return np.full(n, float(rt[0]))
        if not np.allclose(rt, 0):
            return rt
    v, _ = _first_num(ctx, sheet, row)
    return np.full(n, v if v else 0.0)


def run_generic(ctx: Ctx, checks: list):
    R = ctx.row

    def mk(id_, group, name):
        c = Check(id_, group, name)
        checks.append(c)
        return c

    # A-G1 баланс
    c = mk("A-G1", "A", "Баланс: итого активы = итого обязательства + капитал (найдено по названиям строк)")
    ta = _find_rows(ctx, r"^\s*total assets")
    tl_ = _find_rows(ctx, r"^\s*total (liabilities (and|&) (share|stock)?holders?.?s?.? ?equity|equity (and|&) liabilities|liabilities (and|&) equity)")
    if ta and tl_:
        a, b = R(*ta[0]), R(*tl_[0])
        d, i = maxdiff(a, b)
        if d > TOL:
            c.status, c.severity = "FAIL", "critical"
            c.detail = f"{ta[0][0]}: расхождение {d:.4f} в колонке {get_column_letter(ctx.tl[ta[0][0]][0]+i)}"
            c.refs = [f"{ta[0][0]}!{get_column_letter(ctx.tl[ta[0][0]][0]+i)}{ta[0][1]}"]
        else:
            c.detail = f"{ta[0][0]} стр. {ta[0][1]} = стр. {tl_[0][1]} во всех периодах (макс. разн. {d:.1e})"
    else:
        c.status, c.detail = "N/A", "строки «Total assets» / «Total liabilities and equity» не найдены"

    # A-G2 непрерывность остатков (opening = прошлый closing)
    c = mk("A-G2", "A", "Остатки: начальный баланс периода = конечный баланс предыдущего (все блоки «opening/closing»)")
    opens = _find_rows(ctx, r"\b(opening|beginning)\b", r"check|rate|flag")
    closes = _find_rows(ctx, r"\b(closing|ending)\b", r"check|rate|flag")
    cmap = {}
    for s_, r in closes:
        cmap.setdefault((s_, _stem(ctx.label(s_, r))), []).append(r)
    bad, npair = [], 0
    for s_, r in opens:
        cand = [x for x in cmap.get((s_, _stem(ctx.label(s_, r))), []) if x > r]
        if not cand:
            continue
        rc = min(cand)
        npair += 1
        o, cl = R(s_, r), R(s_, rc)
        d, i = maxdiff(o[1:], cl[:-1])
        if d > TOL:
            bad.append(f"{s_}!{get_column_letter(ctx.tl[s_][0]+i+1)}{r} «{ctx.label(s_, r)[:30]}» ≠ закрытию прошлого периода (разн. {d:.3f})")
    if not npair:
        c.status, c.detail = "N/A", "пары «opening/closing» не найдены"
    elif bad:
        c.status, c.severity, c.detail, c.refs = "FAIL", "high", f"{len(bad)} из {npair}: {bad[:4]}", bad[:8]
    else:
        c.detail = f"{npair} блоков остатков связаны корректно"

    # A-G3 накопленные итоги
    c = mk("A-G3", "A", "Накопленные («cumulative») строки равны нарастающему итогу исходной строки")
    cums = _find_rows(ctx, r"cumulative|accumulated", r"depreciation|amortis|amortiz|deficit|ratio|%")
    bad, ok, unk = [], 0, []
    for s_, r in cums:
        m = R(s_, r)
        if not np.isfinite(m).all() or np.allclose(m, 0):
            continue
        found = False
        pairwise = None
        for rr in range(max(ctx.tl[s_][2] + 1, r - 14), r):
            lab = ctx.label(s_, rr)
            if not lab or re.search(r"cumulative|accumulated", lab, re.I):
                continue
            v = R(s_, rr)
            if not np.isfinite(v).all() or np.allclose(v, 0):
                continue
            if close(m, np.cumsum(v)):
                found = True
                break
            if close(m[1:], v[1:] + v[:-1]):
                pairwise = (rr, lab)
        if found:
            ok += 1
        elif pairwise:
            fm = ctx.F[s_].cell(r, ctx.tl[s_][0] + 1).value
            bad.append(f"{s_}!{get_column_letter(ctx.tl[s_][0]+1)}{r} «{ctx.label(s_, r)[:35]}» = {_ftext(fm)}: это сумма двух соседних периодов строки {pairwise[0]}, а не нарастающий итог")
        else:
            unk.append(f"{s_}!A{r} «{ctx.label(s_, r)[:35]}»")
    if not cums:
        c.status, c.detail = "N/A", "накопленные строки не найдены"
    elif bad:
        c.status, c.severity, c.detail, c.refs = "FAIL", "critical", " | ".join(bad[:3]), [b.split(" ")[0] for b in bad][:8]
        c.fix = "Накопленная строка: =предыдущая ячейка этой же строки + текущее значение исходной строки (например, =D14+C15)."
    elif unk:
        c.status, c.severity, c.detail = "WARN", "low", f"Источник не определён для: {unk[:4]}; корректны: {ok}"
    else:
        c.detail = f"{ok} накопленных строк = нарастающий итог"

    # A-G4 NPV / IRR
    fcf_rows = _find_rows(ctx, r"free cash flow", r"cumulative|discounted|present|accumulated|per ")
    npv_cells, irr_cells, rate_rows = [], [], []
    for s_ in ctx.sheets:
        ws = ctx.F[s_]
        for r in range(1, min(ws.max_row, 400) + 1):
            lab = str(ws.cell(r, 1).value or "")
            if re.search(r"^\s*(project |equity )?npv\b|net present value", lab, re.I) and not re.search(r"/|per|reserve", lab, re.I):
                npv_cells.append((s_, r))
            if re.search(r"^\s*(project |equity )?irr\b|internal rate", lab, re.I):
                irr_cells.append((s_, r))
    rate_rows = _find_rows(ctx, r"^\s*(project )?(wacc|discount rate)", r"downside|upside|base|cost of|unlevered|weight")
    c = mk("A-G4", "A", "NPV и IRR модели совпадают с независимым пересчётом по строке свободного денежного потока")
    if fcf_rows and npv_cells and rate_rows:
        npv_m, ref = _first_num(ctx, *npv_cells[0])
        scalar_rates = []
        for s2 in ctx.sheets:
            if s2 in ctx.tl:
                continue
            for r2 in range(1, min(ctx.F[s2].max_row, 120) + 1):
                if re.search(r"wacc|discount rate", str(ctx.F[s2].cell(r2, 1).value or ""), re.I) and _first_num(ctx, s2, r2)[0] is not None:
                    scalar_rates.append((s2, r2))
        best = None
        for fs_, fr_ in fcf_rows:
            fcf_ = R(fs_, fr_)
            if not np.isfinite(fcf_).all() or np.allclose(fcf_, 0):
                continue
            for rs_, rr2 in rate_rows + scalar_rates:
                rt = _rate_series(ctx, rs_, rr2, len(fcf_))
                if not np.isfinite(rt).all():
                    continue
                if len(rt) != len(fcf_) or np.allclose(rt, 0):
                    continue
                for k in (1, 0, 0.5):
                    val = float(np.sum(fcf_ / (1 + rt) ** np.arange(k, k + len(fcf_))))
                    err = abs(npv_m - val) if npv_m is not None else 1e9
                    if best is None or err < best[0]:
                        best = (err, val, fcf_, fs_, fr_, rs_, rr2)
        if best is None or npv_m is None:
            c.status, c.detail = "N/A", "значение NPV или подходящие строки FCF/ставки не найдены"
        else:
            v1 = best[1]
            fcf = best[2]
            det = f"NPV в модели {npv_m:.3f}; независимо по {best[3]}!{best[4]} и ставке {best[5]}!{best[6]}: {v1:.3f}"
        if best is None or npv_m is None:
            pass
        elif best[0] <= 0.01 * max(1, abs(npv_m)):
            c.detail = det
            if irr_cells:
                irr_m, _ = _first_num(ctx, *irr_cells[0])
                mine = irr_bisect(fcf)
                if irr_m is not None and mine == mine and abs(irr_m - mine) > 1e-3:
                    c.status, c.severity = "FAIL", "high"
                    c.detail += f"; IRR в модели {irr_m:.4f}, независимо {mine:.4f}"
                else:
                    c.detail += f"; IRR {irr_m if irr_m is None else round(irr_m,4)} совпадает"
        else:
            c.status, c.severity, c.refs = "WARN", "high", [ref]
            c.detail = det + " — не удалось воспроизвести NPV (конец/начало/середина года): проверьте ставку и строку FCF вручную"
        ctx.npv_ref = npv_cells[0]
    else:
        c.status, c.detail = "N/A", "не нашла строки Free cash flow / ставка дисконтирования / NPV"

    # F-G1 срок окупаемости
    c = mk("F-G1", "F", "Срок окупаемости совпадает с независимым расчётом по FCF")
    pb = []
    for s_ in ctx.sheets:
        ws = ctx.F[s_]
        for r in range(1, min(ws.max_row, 400) + 1):
            lab = str(ws.cell(r, 1).value or "")
            if re.search(r"payback", lab, re.I) and not re.search(r"year|discounted|flag|residual|calc|marker", lab, re.I):
                v, ref = _first_num(ctx, s_, r)
                if v is not None:
                    pb.append((v, ref))
    fcf_rows = [x for x in fcf_rows if np.isfinite(R(*x)).all() and not np.allclose(R(*x), 0)]
    if fcf_rows and pb:
        fcf = R(*fcf_rows[0])
        cum = np.cumsum(fcf)
        idx = next((i for i in range(1, len(cum)) if cum[i] > 0 and cum[i - 1] < 0), None)
        if idx is None:
            c.detail = "Накопленный FCF не становится положительным"
        else:
            mine = idx + (-cum[idx - 1]) / fcf[idx]
            alts = [mine, mine + 1, mine - 1]
            if any(abs(pb[0][0] - a) < 0.06 for a in alts):
                c.detail = f"Модель {pb[0][0]:.2f}; независимо {mine:.2f} лет"
            else:
                c.status, c.severity, c.refs = "FAIL", "high", [pb[0][1]]
                c.detail = f"Модель {pb[0][0]:.2f} лет, независимый расчёт {mine:.2f} (окупаемость в периоде {idx + 1})"
    else:
        c.status, c.detail = "N/A", "строка окупаемости или FCF не найдены"

    # F-G2 деньги не отрицательны
    c = mk("F-G2", "F", "Денежные средства не уходят в минус (если нет овердрафта)")
    cash = _find_rows(ctx, r"^\s*(closing |ending )?cash( and cash equivalents| on hand| balance| at end)?( \(?(closing|ending|end)\)?)?\s*$|cash (ending|closing) balance|cash on hand ending", r"flow|beginning|opening")
    cash = [x for x in cash if x[0] and np.isfinite(R(*x)).all()]
    has_od = bool(_find_rows(ctx, r"overdraft|revolver|credit line"))
    if has_od:
        cash = [x for x in cash if re.search(r"equivalents|on hand", ctx.label(*x), re.I)]
    if cash:
        mn = min(float(np.min(R(*x))) for x in cash)
        if mn < -TOL:
            c.status, c.severity = "FAIL", "high"
            c.detail = f"Минимум {mn:.2f} в {cash[0][0]}"
        else:
            c.detail = f"Минимальный остаток {mn:.2f}"
    else:
        c.status, c.detail = "N/A", "строка с остатком денег не найдена"

    # F-G3 коэффициент дисконтирования
    c = mk("F-G3", "F", "Фактор дисконтирования = 1/(1+ставка)^n")
    dfr = _find_rows(ctx, r"discount factor")
    if dfr and rate_rows:
        df = R(*dfr[0])
        ok = False
        for rr_ in rate_rows:
            rate = _rate_series(ctx, *rr_, len(df))
            if len(rate) == len(df) and np.isfinite(rate).all() and any(close(df, 1 / (1 + rate) ** np.arange(k, k + len(df)), 1e-6) for k in (0, 1)):
                ok = True
                break
        if not ok:
            c.status, c.severity, c.detail = "FAIL", "high", f"{dfr[0][0]}!{dfr[0][1]}: фактор не соответствует 1/(1+r)^n"
            c.refs = [f"{dfr[0][0]}!{dfr[0][1]}"]
        else:
            c.detail = "Совпадает"
    else:
        c.status, c.detail = "N/A", "не найдены строки Discount factor/ставка"


def run_generic_change(ctx: Ctx, checks: list, soffice: str, workdir: Path):
    """C-G1: переключатель сценариев (универсально) — NPV Downside < Base < Upside, ошибок нет."""
    c = Check("C-G1", "C", "Переключатель сценариев: NPV Downside < Base < Upside, без ошибок значений")
    checks.append(c)
    sel = None
    for n, txt in ctx._names.items():
        if re.search(r"selected.?scenario|scenario.?selected", n, re.I) and "!" in txt and ":" not in txt.replace("$B$4:$B$4", ""):
            sel = (n, txt)
            break
    npv_ref = getattr(ctx, "npv_ref", None)
    if not sel or not npv_ref:
        c.status, c.detail = "N/A", "переключатель сценариев (имя Selected_scenario) или ячейка NPV не найдены"
        return
    sh, addr = sel[1].rsplit("!", 1)
    sh, addr = sh.strip("'"), addr.replace("$", "")
    npv_cell = _first_num(ctx, *npv_ref)[1].split("!")[1]
    npv_sh = npv_ref[0]
    vd = workdir / "variants_g"
    vd.mkdir(exist_ok=True)
    files = []
    for k in ("Downside", "Base", "Upside"):
        p = vd / f"{k}.xlsx"
        try:
            _edit(ctx.path, p, {(sh, addr): k})
            files.append(p)
        except Exception as e:
            c.status, c.detail = "N/A", f"не удалось создать вариант: {e}"
            return
    out = {}
    for p in recalc_files(files, workdir, soffice):
        wb = load_workbook(p, data_only=True)
        v = wb[npv_sh][npv_cell].value
        out[p.stem] = (float(v) if isinstance(v, (int, float)) else float("nan"), len(error_cells(wb, 5000)))
    if len(out) < 3:
        c.status, c.detail = "N/A", "не все варианты посчитаны"
        return
    d, b, u = out["Downside"][0], out["Base"][0], out["Upside"][0]
    errs = sum(x[1] for x in out.values())
    c.detail = f"NPV: Downside {d:.1f} | Base {b:.1f} | Upside {u:.1f}; ошибок значений: {errs}"
    if not (d < b < u) or errs:
        c.status, c.severity = "FAIL", "high"


# ───────────────────────────── сборка отчёта ─────────────────────────────
def audit_workbook(path, deep: bool = True, workdir: str | None = None) -> dict:
    """READ-ONLY аудит. Исходный файл не меняется (все изменения — на копиях во временной папке)."""
    path = Path(path)
    own_tmp = workdir is None
    wd = Path(workdir or tempfile.mkdtemp(prefix="audit_"))
    wd.mkdir(parents=True, exist_ok=True)
    src = wd / "input.xlsx"
    shutil.copy(path, src)                       # работаем с копией
    soffice = find_soffice()
    recalc = None
    notes = []
    if soffice:
        try:
            res = recalc_files([src], wd, soffice)
            recalc = res[0] if res else None
        except Exception as e:
            notes.append(f"Пересчёт не удался: {e}")
    else:
        notes.append("LibreOffice не найден: пересчёт и change-тесты пропущены. Установите LibreOffice или задайте SOFFICE_PATH.")
    ctx = Ctx(src, recalc)
    checks: list[Check] = []
    for fn in (run_structural, run_generic):
        try:
            fn(ctx, checks)
        except Exception as e:
            checks.append(Check("X-00", "S", f"Блок {fn.__name__} прерван", "WARN", "medium", f"{type(e).__name__}: {e}"))
    _unused = None
    #                       # универсальные проверки — для любой модели
    if ctx.is_aksai:                               # профиль «Aksai North / шаблон курса»: расширенные проверки
        for fn in (run_arithmetic, run_financial):
            try:
                fn(ctx, checks)
            except Exception as e:                  # не даём одной проверке завалить весь аудит
                checks.append(Check("X-00", "F", f"Профильный блок {fn.__name__} прерван", "WARN", "medium",
                                    f"Структура файла отличается от ожидаемой: {type(e).__name__}: {e}"))
        if deep and soffice and recalc is not None:
            try:
                run_change_tests(ctx, checks, soffice, wd)
            except Exception as e:
                checks.append(Check("C-00", "C", "Change-тесты", "N/A", detail=f"Ошибка: {e}"))
        else:
            checks.append(Check("C-00", "C", "Change-тесты (сценарии, Brent, WACC, CAPEX, стресс)", "N/A", detail="пропущены (quick-режим или нет LibreOffice)"))
    else:
        notes.append("Модель не по шаблону курса (Aksai North): применены универсальные проверки по названиям строк. "
                     "Профильные проверки пропущены.")
        if deep and soffice and recalc is not None:
            try:
                run_generic_change(ctx, checks, soffice, wd)
            except Exception as e:
                checks.append(Check("C-G1", "C", "Переключатель сценариев", "N/A", detail=f"Ошибка: {e}"))
        else:
            checks.append(Check("C-G1", "C", "Переключатель сценариев", "N/A", detail="пропущен (quick-режим или нет LibreOffice)"))

    bad = [c for c in checks if c.status in ("FAIL", "WARN")]
    bad.sort(key=lambda c: (SEV_ORDER.get(c.severity, 9), 0 if c.status == "FAIL" else 1, c.id))
    if any(c.status == "FAIL" and c.severity in ("critical", "high") for c in checks):
        overall = "ERROR"
    elif bad:
        overall = "WARNING"
    else:
        overall = "OK"
    counts = {s: sum(1 for c in checks if c.status == s) for s in ("PASS", "WARN", "FAIL", "N/A")}
    key = {}
    try:
        if not ctx.is_aksai:
            raise KeyError
        key = {"npv_file": ctx.C["16_Result"]["B13"].value, "npv_recalc": ctx.val["16_Result"]["B13"].value,
               "irr_recalc": ctx.val["16_Result"]["B14"].value, "wacc_dcf": ctx.val["16_DCF"]["C19"].value,
               "scenario": ctx.val["16_Result"]["B6"].value}
    except Exception:
        pass
    rep = {
        "file": path.name, "overall": overall, "counts": counts, "tolerance": TOL, "key": key, "notes": notes,
        "checks": [asdict(c) for c in checks],
        "findings": [asdict(c) for c in bad],
        "top_fixes": [{"id": c.id, "severity": c.severity, "fix": c.fix or c.detail[:200], "refs": c.refs[:3]} for c in bad[:3]],
        "change_snapshots": getattr(ctx, "snaps", {}),
    }
    if own_tmp:
        shutil.rmtree(wd, ignore_errors=True)
    return rep


# ───────────────────────────── вывод ─────────────────────────────
_ICON = {"PASS": "✅", "WARN": "⚠️", "FAIL": "❌", "N/A": "➖"}
_SEV_RU = {"critical": "КРИТИЧНО", "high": "ВЫСОКАЯ", "medium": "СРЕДНЯЯ", "low": "НИЗКАЯ", "info": "инфо"}


def to_markdown(rep: dict) -> str:
    L = [f"# Аудит модели: {rep['file']}", "",
         f"**Статус: {rep['overall']}**  |  PASS {rep['counts']['PASS']} · WARN {rep['counts']['WARN']} · "
         f"FAIL {rep['counts']['FAIL']} · N/A {rep['counts']['N/A']}  |  допуск {rep['tolerance']}", ""]
    k = rep.get("key", {})
    if k:
        L += [f"Сценарий: {k.get('scenario')}; NPV в файле: {k.get('npv_file')}; NPV после полного пересчёта: {k.get('npv_recalc')}; "
              f"IRR: {k.get('irr_recalc')}; WACC в DCF: {k.get('wacc_dcf')}", ""]
    for n in rep.get("notes", []):
        L.append(f"> {n}")
    L += ["", "## Топ-3 исправления", ""]
    for i, f in enumerate(rep["top_fixes"], 1):
        L.append(f"{i}. **{f['id']}** ({_SEV_RU[f['severity']]}): {f['fix']} {('— ' + ', '.join(f['refs'])) if f['refs'] else ''}")
    L += ["", "## Таблица проверок", "", "| ID | Проверка | Результат | Детали |", "|---|---|---|---|"]
    for c in rep["checks"]:
        L.append(f"| {c['id']} | {c['name']} | {_ICON[c['status']]} {c['status']} | {c['detail'][:160].replace('|', '/')} |")
    L += ["", "## Журнал находок (по критичности)", ""]
    for c in rep["findings"]:
        L += [f"### {c['id']} — {c['name']}  [{_SEV_RU[c['severity']]}, {c['status']}]", c["detail"], ""]
        if c["refs"]:
            L.append("Ячейки: " + "; ".join(c["refs"][:6]))
        if c["fix"]:
            L.append(f"**Как исправить:** {c['fix']}")
        L.append("")
    L.append("_Аудит выполнен в режиме read-only: исходный файл не изменялся._")
    return "\n".join(L)


def to_telegram(rep: dict, maxlen: int = 3500) -> str:
    em = {"OK": "🟢", "WARNING": "🟡", "ERROR": "🔴"}[rep["overall"]]
    c = rep["counts"]
    L = [f"{em} Аудит: {rep['overall']}", f"Проверок: ✅{c['PASS']} ⚠️{c['WARN']} ❌{c['FAIL']} ➖{c['N/A']}"]
    k = rep.get("key", {})
    if k.get("npv_recalc") is not None:
        L.append(f"NPV (пересчитан): {float(k['npv_recalc']):.1f}")
    L.append("\nГлавное, что нужно исправить:")
    for i, f in enumerate(rep["top_fixes"], 1):
        L.append(f"{i}) [{f['id']}] {f['fix'][:260]}")
    other = [x for x in rep["findings"]][3:8]
    if other:
        L.append("\nЕщё замечания: " + "; ".join(f"{x['id']} {x['name'][:50]}" for x in other))
    return "\n".join(L)[:maxlen]


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--out", default="audit_report.md")
    ap.add_argument("--quick", action="store_true", help="без change-тестов")
    a = ap.parse_args()
    r = audit_workbook(a.xlsx, deep=not a.quick)
    Path(a.out).write_text(to_markdown(r), encoding="utf-8")
    Path(a.out).with_suffix(".json").write_text(json.dumps(r, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    print(to_telegram(r))
    print(f"\nОтчёт: {a.out}")
