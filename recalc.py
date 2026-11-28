"""
recalc.py — пересчёт модели Aksai North с изменёнными вводными через LibreOffice.

Идея:
    1. Копируем исходную книгу во временную папку (оригинал НЕ трогаем).
    2. В копии меняем нужные вводные через openpyxl.
    3. LibreOffice в фоновом режиме (headless) открывает копию, пересчитывает
       все формулы и сохраняет результат.
    4. Читаем NPV, IRR и срок окупаемости с листа 16_Result.

Использование из Python:
    from recalc import recalc
    recalc({"scenario": "Downside"})
    recalc({"scenario": "Base", "oil_price": 0.8, "capex": 1.2})
    recalc({"02_Gen_Assumptions!C30:V30": 60})       # прямой адрес ячеек

Из терминала:
    python recalc.py            # тест: Base / Downside / Upside
    python recalc.py --levers   # карта вводных с адресами и текущими значениями
"""

import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
import time
import warnings
from pathlib import Path

from openpyxl import load_workbook

from fmt import as_number
from reader import read_results

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

HERE = Path(__file__).parent
DEFAULT_MODEL = HERE / "Investment_Project_Model_audit_fixed.xlsx"
SOFFICE = Path(r"C:\Program Files\LibreOffice\program\soffice.com")

# Отдельный профиль LibreOffice: (а) в нём включён «всегда пересчитывать при
# открытии», (б) он не конфликтует с LibreOffice, если вы открыли его сами.
LO_PROFILE = Path(tempfile.gettempdir()) / "aksai_recalc_lo_profile"

SCENARIOS = ("Downside", "Base", "Upside")

# ---------------------------------------------------------------------------
# Карта рычагов. Для каждого: где лежит, что делает и как применяется.
#   mode = "set"  — записать значение во все ячейки диапазона
#   mode = "mult" — умножить текущие значения на коэффициент (шок поверх сценария)
#   mode = "add"  — прибавить число (например, +1 год задержки)
# ---------------------------------------------------------------------------
LEVERS = {
    "scenario": dict(
        cells=["00_Cover!B19"], mode="set",
        info="Переключатель сценария: Downside / Base / Upside",
    ),
    "oil_price": dict(
        cells=["02_Gen_Assumptions!C30:V30"], mode="mult",
        info="Множитель к базовой кривой Brent (USD/bbl)",
    ),
    "capex": dict(
        cells=["07_Project_Capex_DDA!C9:V11"], mode="mult",
        info="Множитель к CAPEX-множителям всех трёх сценариев",
    ),
    "fx": dict(
        cells=["02_Gen_Assumptions!C38:V38"], mode="mult",
        info="Множитель к базовой кривой USD/KZT (>1 — тенге слабее)",
    ),
    "reserves": dict(
        cells=["02_Gen_Assumptions!C52:V54"], mode="mult",
        info="Множитель к запасам 2P всех трёх сценариев",
    ),
    "first_oil_delay": dict(
        cells=["02_Gen_Assumptions!C9:V11"], mode="add",
        info="Дополнительные годы задержки первой нефти (целое число)",
    ),
    "wacc": dict(
        cells=["15_WACC!C19"], mode="set",
        info="Ставка дисконтирования, которую РЕАЛЬНО использует 16_DCF "
             "(заменяет формулу CAPM на число)",
    ),
}

# Что показываем справочно в --levers (здесь только чтение, не рычаги)
REFERENCE_CELLS = {
    "Сценарий (номер)":           "00_Cover!B20",
    "Базовый год первой нефти":   "00_Cover!B17",
    "Задержка: Down/Base/Up":     "02_Gen_Assumptions!C9:C11",
    "Задержка выбранная":         "02_Gen_Assumptions!C12",
    "Brent базовая кривая":       "02_Gen_Assumptions!C30:V30",
    "Brent множ.: Down/Base/Up":  "02_Gen_Assumptions!C31:C33",
    "Brent итоговая":             "02_Gen_Assumptions!C35:V35",
    "USD/KZT базовая кривая":     "02_Gen_Assumptions!C38:V38",
    "USD/KZT множ.: Down/Base/Up": "02_Gen_Assumptions!C39:C41",
    "USD/KZT итоговый":           "02_Gen_Assumptions!C43:V43",
    "WACC сценарный: Down/Base/Up": "02_Gen_Assumptions!C46:C48",
    "WACC сценарный выбранный":   "02_Gen_Assumptions!C49",
    "WACC в DCF (15_WACC)":       "15_WACC!C19",
    "Запасы 2P: Down/Base/Up":    "02_Gen_Assumptions!C52:C54",
    "Запасы 2P выбранные":        "02_Gen_Assumptions!C55",
    "CAPEX множ.: Down/Base/Up":  "07_Project_Capex_DDA!C9:C11",
    "Инфляция корр.: Down/Base/Up": "02_Gen_Assumptions!C18:C20",
}


# ---------------------------------------------------------------------------
# Вспомогательные функции
# ---------------------------------------------------------------------------
def _split(address):
    """'Лист!A1:B2' -> ('Лист', 'A1:B2')"""
    sheet, rng = address.rsplit("!", 1)
    return sheet.strip("'"), rng


def _cells(wb, address):
    """Все ячейки диапазона одним плоским списком."""
    sheet, rng = _split(address)
    area = wb[sheet][rng]
    if not isinstance(area, tuple):          # одна ячейка
        return [area]
    if not isinstance(area[0], tuple):       # одна строка/колонка
        return list(area)
    return [c for row in area for c in row]


def _is_formula(cell):
    v = cell.value
    return hasattr(v, "text") or (isinstance(v, str) and v.startswith("="))


def _apply(wb, address, mode, value):
    """Меняет ячейки диапазона в копии книги."""
    for cell in _cells(wb, address):
        if mode == "set":
            cell.value = value
            continue
        if _is_formula(cell):
            raise ValueError(f"{address}: {cell.coordinate} — формула, "
                             f"умножать/прибавлять можно только вводные-числа")
        if cell.value is None:
            continue
        cell.value = cell.value * value if mode == "mult" else cell.value + value


def _profile(slot=0):
    """Профиль LibreOffice для параллельного воркера: у каждого свой, иначе экземпляры мешают."""
    return LO_PROFILE if not slot else LO_PROFILE.with_name(f"{LO_PROFILE.name}_{slot}")


def _ensure_lo_profile(profile=LO_PROFILE):
    """Создаёт профиль LibreOffice с режимом «всегда пересчитывать xlsx»."""
    xcu = profile / "user" / "registrymodifications.xcu"
    if xcu.exists():
        return
    xcu.parent.mkdir(parents=True, exist_ok=True)
    xcu.write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<oor:items xmlns:oor="http://openoffice.org/2001/registry" '
        'xmlns:xs="http://www.w3.org/2001/XMLSchema" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
        # 0 = Always recalculate
        '<item oor:path="/org.openoffice.Office.Calc/Formula/Load">'
        '<prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>\n'
        '<item oor:path="/org.openoffice.Office.Calc/Formula/Load">'
        '<prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>\n'
        '</oor:items>\n',
        encoding="utf-8",
    )


def _libreoffice_recalc(sources, out_dir, slot=0):
    """
    Открывает файлы в LibreOffice, пересчитывает и сохраняет xlsx в out_dir.
    Все файлы обрабатываются ОДНИМ запуском LibreOffice — так намного быстрее.
    """
    if not SOFFICE.exists():
        raise FileNotFoundError(f"LibreOffice не найден: {SOFFICE}")
    profile = _profile(slot)
    _ensure_lo_profile(profile)
    cmd = [
        str(SOFFICE),
        f"-env:UserInstallation={profile.as_uri()}",
        "--headless", "--norestore", "--nolockcheck",
        "--convert-to", "xlsx:Calc MS Excel 2007 XML",
        "--outdir", str(out_dir), *map(str, sources),
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True,
                          timeout=120 + 30 * len(sources))
    results = [Path(out_dir) / Path(s).name for s in sources]
    missing = [r.name for r in results if not r.exists()]
    if proc.returncode != 0 or missing:
        raise RuntimeError(f"LibreOffice не смог пересчитать: {missing}\n"
                           f"{proc.stdout}\n{proc.stderr}")
    return results


def _num(x):
    """Ошибки Excel (#N/A, #NUM!) превращаем в None."""
    return None if isinstance(x, str) and x.startswith("#") else x


def _payback(flows):
    """
    Правильный срок окупаемости (лет от начала 2026 г.).
    Ищем первый год, когда НАКОПЛЕННЫЙ поток стал >= 0, и добавляем долю
    этого года, которая понадобилась, чтобы закрыть остаток минуса.
    None — проект не окупается за горизонт модели.
    """
    cum = 0.0
    for i, cf in enumerate(flows):
        prev, cum = cum, cum + cf
        if prev < 0 <= cum:
            return i + (-prev / cf)
    return None


def _peak_funding(flows):
    """Максимальный накопленный минус (сколько денег нужно вложить до выхода в плюс)."""
    cum, low = 0.0, 0.0
    for cf in flows:
        cum += cf
        low = min(low, cum)
    return -low


# ---------------------------------------------------------------------------
# Главная функция
# ---------------------------------------------------------------------------
def _apply_changes(wb, changes):
    """Записывает все изменения из словаря changes в открытую копию книги."""
    for key, value in changes.items():
        if key in LEVERS:
            lever = LEVERS[key]
            if key == "scenario" and value not in SCENARIOS:
                raise ValueError(f"Сценарий должен быть одним из {SCENARIOS}")
            for address in lever["cells"]:
                _apply(wb, address, lever["mode"], value)
        elif "!" in key and isinstance(value, dict):
            # общий вид: {"Лист!C30:V30": {"mode": "mult" | "add" | "set", "value": 0.9}};
            # несколько диапазонов через запятую: "Inputs!C4:J4,Inputs!C6:J6"
            for part in key.split(","):
                _apply(wb, part.strip(), value["mode"], value["value"])
        elif "!" in key:
            _apply(wb, key, "set", value)
        else:
            raise KeyError(f"Неизвестный рычаг '{key}'. Есть: {list(LEVERS)}")


def recalc(changes=None, model_path=DEFAULT_MODEL, keep_file=None):
    """
    Пересчитывает модель с изменёнными вводными.

    changes   — словарь: {имя_рычага: значение} и/или {"Лист!A1:B2": значение}
    keep_file — путь, куда сохранить пересчитанную копию (для проверки глазами)

    Возвращает словарь с NPV, IRR, сроками окупаемости, решением и статусом аудита.
    """
    return recalc_many([changes or {}], model_path, keep_dir=None,
                       keep_file=keep_file)[0]


DEFAULT_WORKERS = max(1, min(4, (os.cpu_count() or 2) // 2))


def recalc_many(changes_list, model_path=DEFAULT_MODEL, keep_dir=None,
                keep_file=None, batch_size=25, outputs=None, on_batch=None, workers=None):
    """
    То же, что recalc(), но для списка наборов изменений.
    Копии пересчитываются пачками по batch_size файлов за один запуск LibreOffice.
    outputs  — карта ячеек результатов (levers.find_outputs); None — адреса Aksai North.
    on_batch — callback(готово, всего) после каждой пачки (для индикатора выполнения).
    workers  — сколько LibreOffice работает параллельно (по умолчанию до 4).
    Возвращает список результатов в том же порядке.
    """
    workers = DEFAULT_WORKERS if workers is None else workers
    if workers > 1 and len(changes_list) > 4 and not keep_dir and not keep_file:
        return _recalc_parallel(changes_list, Path(model_path), outputs, on_batch, workers, batch_size)
    return _recalc_serial(changes_list, Path(model_path), keep_dir, keep_file, batch_size,
                          outputs, on_batch)


def _recalc_parallel(changes_list, model_path, outputs, on_batch, workers, batch_size):
    """
    Делим список на куски; каждый кусок — отдельный процесс Python со своим профилем
    LibreOffice (python recalc.py --worker job.json). Порядок результатов сохраняется.
    """
    import json
    import queue
    from concurrent.futures import ThreadPoolExecutor, as_completed

    n = len(changes_list)
    chunk = max(3, min(batch_size, -(-n // (workers * 2))))   # ≥2 куска на воркер — для прогресса
    chunks = [(i, changes_list[i:i + chunk]) for i in range(0, n, chunk)]
    slots = queue.Queue()
    for s in range(1, workers + 1):
        slots.put(s)
    results, done = [None] * n, 0

    def attempt(sub, slot):
        with tempfile.TemporaryDirectory(prefix="aksai_job_") as tmp:
            jf, of = Path(tmp) / "job.json", Path(tmp) / "out.json"
            jf.write_text(json.dumps(dict(model=str(model_path), changes=sub, outputs=outputs,
                                          slot=slot)), encoding="utf-8")
            p = subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "--worker",
                                  str(jf), str(of)], stdout=subprocess.PIPE,
                                 stderr=subprocess.PIPE, text=True)
            try:
                _, err = p.communicate(timeout=60 + 20 * len(sub))
            except subprocess.TimeoutExpired:
                # убиваем ВСЁ дерево: иначе soffice.bin остаётся жить и держит профиль слота
                _kill_tree(p.pid)
                p.communicate()
                raise TimeoutError(f"LibreOffice завис на куске из {len(sub)} файлов")
            if p.returncode != 0 or not of.exists():
                raise RuntimeError(f"Воркер пересчёта упал:\n{err[-1500:]}")
            return json.loads(of.read_text(encoding="utf-8"))

    def job(start, sub):
        slot = slots.get()
        try:
            try:
                return start, attempt(sub, slot)
            except (TimeoutError, RuntimeError):
                return start, attempt(sub, slot)          # одна повторная попытка
        finally:
            slots.put(slot)

    with ThreadPoolExecutor(workers) as ex:
        for fut in as_completed([ex.submit(job, s, sub) for s, sub in chunks]):
            start, res = fut.result()
            results[start:start + len(res)] = res
            done += len(res)
            if on_batch:
                on_batch(done, n)
    return results


def _kill_tree(pid):
    """Завершает процесс и всех его потомков (Python-воркер -> soffice.com -> soffice.bin)."""
    if os.name == "nt":
        subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    else:
        import signal
        try:
            os.killpg(os.getpgid(pid), signal.SIGKILL)
        except (ProcessLookupError, PermissionError):
            pass


def _worker_main(job_path, out_path):
    import json
    job = json.loads(Path(job_path).read_text(encoding="utf-8"))
    res = _recalc_serial(job["changes"], Path(job["model"]), None, None, 10_000,
                         job["outputs"], None, slot=job["slot"])
    Path(out_path).write_text(json.dumps(res), encoding="utf-8")


def _recalc_serial(changes_list, model_path, keep_dir, keep_file, batch_size, outputs, on_batch,
                   slot=0):
    model_path = Path(model_path)
    out = []
    for start in range(0, len(changes_list), batch_size):
        batch = changes_list[start:start + batch_size]
        with tempfile.TemporaryDirectory(prefix="aksai_") as tmp:
            tmp = Path(tmp)
            (tmp / "in").mkdir()
            (tmp / "out").mkdir()

            # 1–2. Копия книги на каждый набор изменений; меняем вводные в копии
            copies = []
            for i, changes in enumerate(batch):
                copy = tmp / "in" / f"run_{start + i:05d}.xlsx"
                shutil.copy2(model_path, copy)
                wb = load_workbook(copy)
                _apply_changes(wb, changes)
                wb.save(copy)
                copies.append(copy)

            # 3. Пересчёт всей пачки одним запуском LibreOffice
            results = _libreoffice_recalc(copies, tmp / "out", slot=slot)
            if keep_file and len(changes_list) == 1:
                shutil.copy2(results[0], keep_file)
            if keep_dir:
                Path(keep_dir).mkdir(parents=True, exist_ok=True)
                for f in results:
                    shutil.copy2(f, Path(keep_dir) / f.name)

            # 4. Читаем результаты
            out.extend(_read_result(f, outputs) for f in results)
            if on_batch:
                on_batch(len(out), len(changes_list))
    return out


# Адреса результатов модели Aksai North (если карту не передали)
AKSAI_OUTPUTS = {"npv": "16_Result!B13", "irr": "16_Result!B14",
                 "fcf_row": "16_DCF!C14:V14", "pv_row": "16_DCF!C21:V21",
                 "audit_status": "18_Audit!B4", "discount": "15_WACC!C19"}


def _read_result(result_file, outputs=None):
    """Достаёт показатели из пересчитанной книги (значения, не формулы)."""
    # карта передана -> только её адреса (никаких подстановок от Aksai для чужих моделей)
    o = dict(outputs) if outputs is not None else dict(AKSAI_OUTPUTS)
    res_wb = load_workbook(result_file, data_only=True)

    def cell(addr):
        if not addr:
            return None
        try:
            return _cells(res_wb, addr)[0].value
        except (KeyError, ValueError, IndexError):
            return None

    def row(addr):
        try:
            return [c.value for c in _cells(res_wb, addr)] if addr else []
        except (KeyError, ValueError):
            return []

    r = read_results(res_wb) if outputs is None and "16_Result" in res_wb.sheetnames else {}
    raw_fcf, raw_pv = row(o.get("fcf_row")), row(o.get("pv_row"))
    errors = sorted({v for v in raw_fcf + raw_pv if isinstance(v, str)})
    npv_raw, irr_raw = cell(o.get("npv")), cell(o.get("irr"))
    wacc = cell(o.get("discount"))
    # Числовые результаты принимаем ТОЛЬКО как числа. Текст («n/a», «-») и ошибки (#N/A, #NUM!)
    # -> None + пометка в value_notes; если не число именно NPV — прогон невалиден (errors).
    value_notes = []
    for key, label, raw in (("npv", "NPV", npv_raw), ("irr", "IRR", irr_raw),
                            ("discount", "Ставка дисконтирования", wacc)):
        if raw is not None and as_number(raw) is None:
            note = f"{label} в {o.get(key)}: «{raw}» — не число, показано «н/д»"
            value_notes.append(note)
            if key == "npv":
                errors.append(f"NPV: {raw}")
    fcf = [v if isinstance(v, (int, float)) else 0 for v in raw_fcf]
    pv = [v if isinstance(v, (int, float)) else 0 for v in raw_pv]
    audit = cell(o.get("audit_status"))
    capex = r.get("Total cash project CAPEX", (None,))[0] if r else None
    res_wb.close()

    def get(label):
        return _num(r.get(label, (None,))[0]) if r else None

    def getn(label):
        return as_number(r.get(label, (None,))[0]) if r else None

    return {
        "scenario": get("Scenario"),
        "npv": as_number(npv_raw),
        "irr": as_number(irr_raw),
        "value_notes": value_notes,
        "decision": get("Decision"),
        "irr_minus_wacc": getn("IRR less project WACC"),
        "audit": audit,
        # Окупаемость: правильный расчёт по потокам 16_DCF ...
        "payback_years": None if errors else _payback(fcf),
        "disc_payback_years": None if errors else _payback(pv),
        "peak_funding": None if errors else _peak_funding(fcf),
        "errors": errors,          # ошибки Excel в потоках DCF; пусто = прогон валиден
        # ... и то, что показывает лист 16_Result (с ошибкой в формулах модели)
        "model_payback_years": getn("Payback preiod"),   # опечатка как в модели
        "model_disc_payback_years": getn("Discounted payback preiod"),
        "model_peak_funding": getn("Peak funding requirement"),
        "total_capex": as_number(capex),
        "wacc_used": as_number(wacc),
        "fcf": fcf,
    }


# ---------------------------------------------------------------------------
# Режимы запуска из терминала
# ---------------------------------------------------------------------------
def _fmt_range(wb, address):
    vals = [c.value for c in _cells(wb, address)]
    vals = [v for v in vals if v is not None]
    if not vals:
        return "—"
    def f(v):
        return f"{v:g}" if isinstance(v, (int, float)) else str(v)
    if len(set(vals)) == 1:
        return f(vals[0]) + (f"  (×{len(vals)})" if len(vals) > 1 else "")
    if len(vals) <= 3:
        return " / ".join(f(v) for v in vals)
    return f"{f(vals[0])} … {f(vals[-1])}  ({len(vals)} знач.)"


def print_levers(model_path=DEFAULT_MODEL):
    wb = load_workbook(model_path, data_only=True)
    print("Рычаги, которые умеет менять recalc():")
    for name, lv in LEVERS.items():
        print(f"  {name:<16} {', '.join(lv['cells']):<32} [{lv['mode']}]  {lv['info']}")
    print("\nКлючевые вводные (сохранённые значения в файле):")
    w = max(map(len, REFERENCE_CELLS))
    for label, addr in REFERENCE_CELLS.items():
        print(f"  {label:<{w}}  {addr:<30} {_fmt_range(wb, addr)}")


def _sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _fmt(v, kind):
    if v is None:
        return "—"
    return {"pct": f"{v:.2%}", "bn": f"{v:,.2f}", "yr": f"{v:.2f}"}.get(kind, str(v))


def run_scenario_test():
    before = _sha256(DEFAULT_MODEL)
    print(f"{'Сценарий':<10}{'NPV, KZT bn':>13}{'IRR':>9}{'Окуп.':>8}{'Диск.окуп.':>12}"
          f"{'Пик финанс.':>13}{'IRR−WACC':>10}  {'Решение':<13}{'Аудит':<6}{'сек':>5}")
    rows = []
    for sc in SCENARIOS:
        t = time.time()
        r = recalc({"scenario": sc})
        rows.append(r)
        print(f"{sc:<10}{_fmt(r['npv'], 'bn'):>13}{_fmt(r['irr'], 'pct'):>9}"
              f"{_fmt(r['payback_years'], 'yr'):>8}{_fmt(r['disc_payback_years'], 'yr'):>12}"
              f"{_fmt(r['peak_funding'], 'bn'):>13}"
              f"{_fmt(r['irr_minus_wacc'], 'pct'):>10}  {str(r['decision']):<13}"
              f"{str(r['audit']):<6}{time.time() - t:>5.0f}")
        assert r["scenario"] == sc, f"В книге остался сценарий {r['scenario']}, а не {sc}"

    print("\nДля сравнения — что показывает лист 16_Result (формулы окупаемости с ошибкой):")
    for sc, r in zip(SCENARIOS, rows):
        print(f"  {sc:<10} окуп. {_fmt(r['model_payback_years'], 'yr')}, "
              f"диск. {_fmt(r['model_disc_payback_years'], 'yr')}, "
              f"пик финанс. {_fmt(r['model_peak_funding'], 'bn')}")

    after = _sha256(DEFAULT_MODEL)
    print("\nИсходный файл не изменился:", "да" if before == after else "НЕТ!")
    return rows


if __name__ == "__main__":
    if len(sys.argv) == 4 and sys.argv[1] == "--worker":
        _worker_main(sys.argv[2], sys.argv[3])
    elif "--levers" in sys.argv:
        print_levers()
    else:
        run_scenario_test()
