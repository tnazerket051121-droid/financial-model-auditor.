"""
pipeline.py — анализ ЗАГРУЖЕННОЙ финансовой модели (любой xlsx):

    аудит -> структура и рычаги -> сценарии -> торнадо -> Monte Carlo (метамодель) -> отчёт

Что делается, если в модели чего-то нет:
    * нет ячейки NPV                 -> только аудит (status="audit_only"), причина в result["limits"];
    * нет переключателя сценариев    -> база = файл как есть, таблица сценариев из одной строки;
    * нет сценарных рычагов (CHOOSE) -> торнадо и Monte Carlo только по ручным входам (manual=…),
                                        без них — только аудит и сценарии.

Результаты кэшируются в runs/<хэш файла>/<вариант>/ (вариант = режим + рынок + ручные входы).
Исходный файл не меняется: все расчёты идут на копиях.

    from pipeline import run
    res = run("model.xlsx", mode="quick", progress=lambda frac, msg: print(f"{frac:.0%} {msg}"),
              use_market=False, manual=[{"cell": "Inputs!C4:J4", "pct": 20}])

Запуск из терминала:  python pipeline.py [модель.xlsx] [quick|full] [--force] [--market]
"""

import hashlib
import json
import shutil
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path

import numpy as np

import levers as lv_mod
import montecarlo as mc
from fmt import NA, as_number, fmt_g, fmt_num, fmt_pct
from recalc import recalc_many

HERE = Path(__file__).parent
RUNS = HERE / "runs"
PIPELINE_VERSION = "2.1"       # 2.1: нечисловые NPV/IRR/ставка -> None + value_notes

# доля общего времени на каждый этап — для индикатора выполнения
WEIGHTS = {"audit": 0.15, "levers": 0.02, "scenarios": 0.04, "tornado": 0.25,
           "montecarlo": 0.50, "report": 0.04}      # в порядке выполнения


def file_hash(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()[:16]


class Progress:
    """Пересчитывает «доля этапа» в общую долю 0..1 и не даёт callback уронить расчёт."""

    def __init__(self, cb):
        self.cb = cb

    def __call__(self, stage, frac, msg):
        if not self.cb:
            return
        order = list(WEIGHTS)
        start = sum(WEIGHTS[s] for s in order[:order.index(stage)])
        try:
            self.cb(min(1.0, start + WEIGHTS[stage] * frac), msg)
        except Exception:                                     # noqa: BLE001
            pass


def _jsonable(o):
    if isinstance(o, (np.floating, np.integer)):
        return o.item()
    if isinstance(o, np.ndarray):
        return o.tolist()
    if isinstance(o, (Path, datetime)):
        return str(o)
    if isinstance(o, tuple):
        return list(o)
    raise TypeError(type(o))


def _write_csv(path, rows, fields=None):
    import csv
    rows = list(rows)
    if not rows:
        path.write_text("", encoding="utf-8-sig")
        return
    fields = fields or list(rows[0])
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)


def shock_desc(lever, value):
    if as_number(value) is None:
        return NA
    if lever["kind"] == "discount":
        return f"ставка {fmt_pct(value, 2)}"
    if lever["kind"] == "years":
        return f"{fmt_num(value, 0, signed=True)} год"
    if lever["mode"] == "add":
        return fmt_g(value) if value < 0 else "+" + fmt_g(value)
    return f"×{fmt_num(value, 2)}"


# ---------------------------------------------------------------------------
# Аудит (core.audit — логику не меняем, только кэшируем)
# ---------------------------------------------------------------------------
def audit_module_version():
    """Хэш core/audit.py: новая версия модуля -> старый кэш аудита не используется."""
    return hashlib.sha256((HERE / "core" / "audit.py").read_bytes()).hexdigest()[:12]


def audit_is_cached(path, deep=True):
    jf = RUNS / file_hash(path) / ("audit.json" if deep else "audit_quick.json")
    if not jf.exists():
        return False
    try:
        return json.loads(jf.read_text(encoding="utf-8")).get("_audit_module") == audit_module_version()
    except ValueError:
        return False


def audit_cached(path, deep=True, force=False):
    """
    core.audit.audit_workbook с кэшем runs/<хэш>/audit[_quick].json + .md.
    Аудит не зависит от режима pipeline, поэтому один на файл.
    """
    from core.audit import audit_workbook, to_markdown
    d = RUNS / file_hash(path)
    d.mkdir(parents=True, exist_ok=True)
    stem = "audit" if deep else "audit_quick"
    jf = d / f"{stem}.json"
    if jf.exists() and not force:
        rep = json.loads(jf.read_text(encoding="utf-8"))
        if rep.get("_audit_module") == audit_module_version():
            return rep
    rep = audit_workbook(path, deep=deep)
    rep = json.loads(json.dumps(rep, ensure_ascii=False, default=str))   # в чистый JSON
    rep["_audit_module"] = audit_module_version()
    jf.write_text(json.dumps(rep, ensure_ascii=False, indent=1), encoding="utf-8")
    (d / f"{stem}.md").write_text(to_markdown(rep), encoding="utf-8")
    return rep


def audit_summary(rep, path):
    d = RUNS / file_hash(path)
    return dict(overall=rep["overall"], counts=rep["counts"], top_fixes=rep["top_fixes"],
                n_findings=len(rep["findings"]), key=rep.get("key", {}), notes=rep.get("notes", []),
                json=str(d / "audit.json"), md=str(d / "audit.md"))


# ---------------------------------------------------------------------------
# Структура модели (быстро, без LibreOffice) — для блока «Что найдено»
# ---------------------------------------------------------------------------
def inspect(path):
    """Рычаги + сводка структуры. Секунда-две, без пересчёта."""
    info = lv_mod.discover(path)
    return info, lv_mod.describe(path, info)


# ---------------------------------------------------------------------------
# Этапы
# ---------------------------------------------------------------------------
def base_scenario_name(info):
    sc = info["scenario"]
    if not sc:
        return None
    opts = [sc["options"][k] for k in sorted(sc["options"])]
    return next((o for o in opts if str(o).lower() == "base"), opts[len(opts) // 2])


def _set_scenario(info, name):
    """Значение для ячейки выбора: текст сценария или его номер (числовой переключатель)."""
    sc = info["scenario"]
    if sc["kind"] == "number":
        return next(k for k, v in sc["options"].items() if v == name)
    return name


def stage_scenarios(path, info, out, outputs, prog):
    sc = info["scenario"]
    if sc:
        names = [sc["options"][k] for k in sorted(sc["options"])]
        cases = [{sc["cell"]: _set_scenario(info, n)} for n in names]
    else:
        names, cases = ["Как в файле"], [{}]
    prog("scenarios", 0.1, "Сценарии: пересчёт в LibreOffice…")
    res = recalc_many(cases, path, outputs=outputs, workers=1)
    rows = [dict(scenario=n, npv=r["npv"], irr=r["irr"], payback_years=r["payback_years"],
                 disc_payback_years=r["disc_payback_years"], peak_funding=r["peak_funding"],
                 wacc=r["wacc_used"], model_audit=r["audit"], errors=" ".join(r["errors"]),
                 value_notes=r.get("value_notes", []))
            for n, r in zip(names, res)]
    base_name = base_scenario_name(info) or names[0]
    _write_csv(out / "scenarios.csv", rows)
    return rows, next(r for r in rows if r["scenario"] == base_name)


def _base_case(info, base_label):
    if not info["scenario"]:
        return {}
    return {info["scenario"]["cell"]: _set_scenario(info, base_label)}


def stage_tornado(path, info, levers, base, out, outputs, prog):
    base_case = _base_case(info, base["scenario"])
    items = [(lv, lv["tornado"]) for lv in levers if lv["tornado"]]
    disc = info["discount"]
    if disc and base["wacc"]:
        disc = dict(disc, target=disc["cell"], used=True)
        items.append((disc, (base["wacc"] * 0.8, base["wacc"] * 1.2)))
    cases = [{**base_case, lv["target"]: {"mode": lv["mode"], "value": v}}
             for lv, (lo, hi) in items for v in (lo, hi)]
    prog("tornado", 0.02, f"Торнадо: {len(cases)} пересчётов…")
    res = recalc_many(cases, path, outputs=outputs,
                      on_batch=lambda d, t: prog("tornado", d / t, f"Торнадо: {d} из {t}"))
    rows = []
    for i, (lv, (lo, hi)) in enumerate(items):
        row = dict(id=lv["id"], name=lv["name"], kind=lv["kind"], target=lv.get("target"),
                   mode=lv["mode"], market=lv.get("market"), section=lv.get("section", ""), note="")
        for side, v, r in (("low", lo, res[2 * i]), ("high", hi, res[2 * i + 1])):
            ok = r["npv"] is not None and not r["errors"]
            row[f"{side}_value"], row[f"{side}_desc"] = v, shock_desc(lv, v)
            row[f"{side}_npv"] = r["npv"] if ok else None
            row[f"{side}_delta"] = r["npv"] - base["npv"] if ok else None
            if not ok:
                row["note"] = f"модель не считает {shock_desc(lv, v)}: " + (", ".join(r["errors"]) or "нет NPV")
        ends = [x for x in (row["low_delta"], row["high_delta"]) if x is not None] + [0]
        row["swing"] = max(ends) - min(ends)
        rows.append(row)
    rows.sort(key=lambda r: r["swing"], reverse=True)
    _write_csv(out / "tornado.csv", rows)
    return rows


def stage_montecarlo(path, info, levers, market, tornado_rows, base, out, outputs, cfg, prog):
    rng_all = mc.ranges(dict(info, levers=levers), market)
    if not rng_all:
        return None
    chosen, excluded = mc.select(rng_all, tornado_rows, cfg["top_k"])
    X = mc.design(chosen, cfg["n_runs"])
    base_case = _base_case(info, base["scenario"])
    prog("montecarlo", 0.02, f"Monte Carlo: {cfg['n_runs']} прогонов для обучения метамодели…")
    res = recalc_many([{**base_case, **{r["target"]: {"mode": r["mode"], "value": float(v)}
                                        for v, r in zip(x, chosen)}} for x in X],
                      path, outputs=outputs,
                      on_batch=lambda d, t: prog("montecarlo", 0.9 * d / t, f"Monte Carlo: {d} из {t}"))
    ok = np.array([r["npv"] is not None and not r["errors"] for r in res])
    y = np.array([r["npv"] if o else np.nan for r, o in zip(res, ok)], dtype=float)
    test = np.zeros(len(X), bool)
    test[np.random.default_rng(mc.SEED).permutation(len(X))[:cfg["n_test"]]] = True
    _write_csv(out / "mc_runs.csv",
               [{**{r["id"]: x[j] for j, r in enumerate(chosen)}, "npv": y[i],
                 "set": "test" if test[i] else "train", "errors": " ".join(res[i]["errors"])}
                for i, x in enumerate(X)])
    if ok.sum() < 10:
        raise ValueError(f"Модель не считается в большинстве прогонов Monte Carlo ({int((~ok).sum())} с ошибками)")
    prog("montecarlo", 0.93, "Monte Carlo: обучение метамодели…")
    mm = mc.fit(X[ok], y[ok], test[ok], chosen)
    Xs, npv, npv_err = mc.simulate(mm, chosen, n=cfg["n_mc"])
    np.save(out / "mc_npv.npy", npv)
    np.save(out / "mc_npv_with_error.npy", npv_err)
    names = {lv["id"]: lv["name"] for lv in levers}
    _write_csv(out / "mc_test.csv",
               [{**{r["id"]: mm["Xte"][i, j] for j, r in enumerate(chosen)},
                 "npv_model": mm["yte"][i], "npv_metamodel": mm["pte"][i], "error": mm["res_te"][i]}
                for i in range(len(mm["yte"]))])
    ranges = [dict(id=r["id"], name=names.get(r["id"], r["id"]), in_mc=r in chosen, lo=r["lo"],
                   peak=r["peak"], hi=r["hi"], mode=r["mode"], discrete=r["discrete"],
                   source=r["source"], source_detail=r["source_detail"]) for r in rng_all]
    _write_csv(out / "ranges.csv", ranges)
    # метамодель — для мгновенных «что если» (бот, сайт)
    (out / "mm.json").write_text(json.dumps(dict(
        kind=mm["kind"], coef=mm["coef"], rmse=mm["rmse"], res_te=mm["res_te"],
        ranges=[{k: r[k] for k in ("id", "label", "target", "mode", "neutral", "discrete", "lo", "peak", "hi",
                                   "source")} | {"name": names.get(r["id"], r["id"])} for r in chosen]),
        default=_jsonable, ensure_ascii=False), encoding="utf-8")
    return dict(
        stats=mc.stats(npv), stats_with_error=mc.stats(npv_err),
        metamodel=dict(kind=mm["kind"], r2=mm["r2"], rmse=mm["rmse"], max_err=mm["max_err"],
                       n_train=mm["n_train"], n_test=mm["n_test"], cv=mm["cv"],
                       n_failed_runs=int((~ok).sum())),
        ranges=ranges,
        excluded=[dict(id=r["id"], name=names.get(r["id"], r["id"]), swing=r["swing"]) for r in excluded],
        market_applied=any(r["source"] == "рыночные данные" for r in ranges),
        n_mc=cfg["n_mc"],
    )


# ---------------------------------------------------------------------------
# Отчёт и картинки
# ---------------------------------------------------------------------------
def make_charts(res, out):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import analysis as an
    unit = res["model"].get("currency") or "ед. валюты модели"
    if res.get("tornado"):
        rows = [dict(label=r["name"], low_delta=r["low_delta"], high_delta=r["high_delta"])
                for r in res["tornado"]]
        an.plot_tornado(rows, res["base"]["npv"], path=out / "tornado.png", unit=unit,
                        legend=("рычаг вниз (Down / −% / −1 год)", "рычаг вверх (Up / +% / +1 год)"))
    if res.get("montecarlo"):
        npv = np.load(out / "mc_npv.npy")
        fig = an.hist_figure(npv, res["montecarlo"]["stats"], unit=unit)
        fig.savefig(out / "npv_hist.png", facecolor="white")
        plt.close(fig)


def make_report(res):
    unit = res["model"].get("currency") or ""
    md = res["model"]
    L = [f"# Аудит и анализ рисков: {md['project']}",
         f"Файл: {res['model_name']} · режим **{res['mode']}** · {res['created']}", "",
         "## Что найдено в модели",
         f"- Листов: {md['sheets']}; период: {md['period'][0]}–{md['period'][1]}" if md["period"]
         else f"- Листов: {md['sheets']}; период: не определён",
         f"- Переключатель сценариев: {md['scenario_cell']} ({', '.join(map(str, md['scenarios']))})"
         if md["scenario_cell"] else "- Переключатель сценариев: не найден",
         f"- Сценарных рычагов: {md['levers_used']} действующих"
         + (f", {len(md['dead_levers'])} без влияния" if md["dead_levers"] else "")
         + (f"; ручных входов: {res['manual_count']}" if res["manual_count"] else ""),
         f"- Ключевой результат: NPV в {md['npv_cell']}" if md["npv_cell"] else "- NPV: не найден", ""]
    a, c = res["audit"], res["audit"]["counts"]
    L += ["## Аудит", f"Статус: **{a['overall']}** · PASS {c['PASS']} · WARN {c['WARN']} · "
          f"FAIL {c['FAIL']} · N/A {c['N/A']}. Полный отчёт — файл audit.md.", ""]
    L += [f"> {n}" for n in a.get("notes", [])]
    L += ["", "Топ-3 исправления:"] + [f"{i}. **{x['id']}**: {x['fix']}" for i, x in enumerate(a["top_fixes"], 1)] + [""]
    if res["limits"]:
        L += ["## Что не посчитано и почему"] + [f"- {x}" for x in res["limits"]] + [""]
    if res.get("value_notes"):
        L += ["## Значения, которые не удалось прочитать как числа",
              "Ячейки результатов содержат текст или ошибку вместо числа; в таблицах они показаны как «н/д»."]
        L += [f"- {x}" for x in res["value_notes"]] + [""]
    if res.get("scenarios"):
        L += [f"## Сценарии (NPV, {unit})", "| Сценарий | NPV | IRR | Окупаемость, лет | Дисконт. окуп., лет |",
              "|---|---|---|---|---|"]
        for s in res["scenarios"]:
            L.append(f"| {s['scenario']} | {fmt_num(s['npv'])} | {fmt_pct(s['irr'])} | "
                     f"{fmt_num(s['payback_years'], 2)} | {fmt_num(s['disc_payback_years'], 2)} |")
        if as_number(res["base"].get("wacc")) is not None:
            L += ["", f"Ставка дисконтирования в расчёте: {fmt_pct(res['base']['wacc'], 2)} ({res['discount_cell']})."]
        L.append("")
    if res.get("tornado"):
        L += ["## Торнадо (топ-5)", f"| Рычаг | Вниз | ΔNPV | Вверх | ΔNPV |", "|---|---|---|---|---|"]
        for t in res["tornado"][:5]:
            L.append(f"| {t['name']} | {t['low_desc']} | {fmt_num(t['low_delta'], signed=True)} | "
                     f"{t['high_desc']} | {fmt_num(t['high_delta'], signed=True)} |")
        if res["dead_levers"]:
            L += ["", "Рычаги без зависимых ячеек (не влияют на расчёт): " +
                  ", ".join(f"{d['name']} ({d['select']})" for d in res["dead_levers"]) + "."]
        L.append("")
    m = res.get("montecarlo")
    if m:
        s, q = m["stats"], m["metamodel"]
        L += ["## Monte Carlo",
              f"{fmt_num(m['n_mc'], 0)} розыгрышей на метамодели ({q['kind']}, R² = {fmt_num(q['r2'], 4)}, "
              f"ошибка ≈ ±{fmt_num(q['rmse'])} на {q['n_test']} отложенных прогонах).",
              f"P5 = {fmt_num(s['p5'])} · P50 = {fmt_num(s['p50'])} · P95 = {fmt_num(s['p95'])} {unit} · "
              f"**P(NPV<0) = {fmt_pct(s['prob_npv_neg'])}**", "",
              "### Откуда взяты диапазоны", "| Рычаг | В MC | Мин | Мода | Макс | Источник |", "|---|---|---|---|---|---|"]
        for r in m["ranges"]:
            src = r["source"] + (f": {r['source_detail']}" if r["source"] == "рыночные данные" else "")
            L.append(f"| {r['name']} | {'да' if r['in_mc'] else 'нет (слабое влияние)'} | "
                     f"{fmt_g(r['lo'])} | {fmt_g(r['peak'])} | {fmt_g(r['hi'])} | {src} |")
        L += ["", "## Ограничения анализа",
              "- Диапазоны «из модели» — это Down/Up сценариев автора модели; «ручной» — заданный ±%.",
              "- Рычаги считаются независимыми; в Monte Carlo — самые влиятельные по торнадо, остальные на уровне Base.",
              "- Метамодель приближённа (см. R² и ошибку); за пределами диапазонов ей верить нельзя."]
        if m["market_applied"]:
            L.append("- Рыночные диапазоны: годовые изменения ряда применены как сдвиг всей кривой; "
                     "окна по 12 месяцев перекрываются; P10–P90 — границы треугольного распределения.")
    return "\n".join(L) + "\n"


# ---------------------------------------------------------------------------
# Главная функция
# ---------------------------------------------------------------------------
def variant_key(mode, use_market, manual):
    key = mode + ("_mkt" if use_market else "")
    if manual:
        key += "_m" + hashlib.sha256(json.dumps(manual, sort_keys=True).encode()).hexdigest()[:8]
    return key


def cached_result(path, mode="quick", use_market=False, manual=None):
    """Готовый результат из кэша (или None) — без запуска расчёта."""
    f = RUNS / file_hash(path) / variant_key(mode, use_market, manual) / "result.json"
    if not f.exists():
        return None
    res = json.loads(f.read_text(encoding="utf-8"))
    if res.get("version") != PIPELINE_VERSION or res.get("audit_module") != audit_module_version():
        return None
    res["from_cache"] = True
    return res


def run(path, mode="quick", progress=None, force=False, use_market=False, manual=None):
    """
    manual — список ручных входов [{"cell": "Лист!C5:J5", "pct": 20, "name": "…"}] (необязательно).
    use_market — калибровать диапазоны цены/курса по рыночным данным (если такие рычаги найдены).
    """
    if mode not in mc.MODES:
        raise ValueError(f"mode должен быть одним из {list(mc.MODES)}")
    path = Path(path)
    h = file_hash(path)
    out = RUNS / h / variant_key(mode, use_market, manual)
    prog = Progress(progress)
    cached = out / "result.json"
    if cached.exists() and not force:
        res = json.loads(cached.read_text(encoding="utf-8"))
        if res.get("version") == PIPELINE_VERSION and res.get("audit_module") == audit_module_version():
            prog("report", 1.0, "Готово (из кэша)")
            res["from_cache"] = True
            return res
    out.mkdir(parents=True, exist_ok=True)
    t0, timings, limits = time.time(), {}, []

    def timed(name, fn):
        t = time.time()
        r = fn()
        timings[name] = round(time.time() - t, 1)
        return r

    # 1. аудит — первым шагом (core.audit, deep=True), кэш в runs/<хэш>/audit.json
    prog("audit", 0.05, "Аудит модели (около минуты)…")
    audit_rep = timed("audit", lambda: audit_cached(path, deep=True, force=force))
    prog("audit", 1.0, f"Аудит: {audit_rep['overall']}")

    # 2. структура и рычаги
    prog("levers", 0.1, "Разбор модели: листы, период, сценарии, рычаги, ячейки результатов…")
    info, model = timed("levers", lambda: inspect(path))
    manual_levers = []
    for m in manual or []:
        lv = lv_mod.manual_lever(path, m["cell"], m["pct"], m.get("name"))
        if lv["used"]:
            manual_levers.append(lv)
        else:
            limits.append(f"Ручной вход {lv['target']} ({lv['name']}) ни на что не влияет — "
                          "на эти ячейки не ссылается ни одна формула; исключён из анализа.")
    levers = [lv for lv in info["levers"] if lv["used"]] + manual_levers
    (out / "levers.json").write_text(json.dumps(dict(info, manual=manual_levers), ensure_ascii=False,
                                                indent=1, default=_jsonable), encoding="utf-8")
    outputs = dict(info["outputs"]) | ({"discount": info["discount"]["cell"]} if info["discount"] else {})

    res = dict(version=PIPELINE_VERSION, audit_module=audit_module_version(), model_name=path.name,
               hash=h, mode=mode, created=datetime.now().isoformat(timespec="seconds"), out_dir=str(out),
               audit=audit_summary(audit_rep, path), model=model, use_market=use_market,
               manual_count=len(manual_levers), levers_found=len(info["levers"]),
               discount_cell=outputs.get("discount"), scenario_cell=model["scenario_cell"],
               scenarios=[], base=None, tornado=[], dead_levers=[], montecarlo=None,
               market_status="выключены", limits=limits, value_notes=[], timings=timings, status="full")
    res["dead_levers"] = [dict(id=lv["id"], name=lv["name"], select=lv["select"])
                          for lv in info["levers"] if not lv["used"]]
    if not info["scenario"]:
        limits.append("Переключатель сценариев не найден" +
                      (f" (имя есть в {info['scenario_unused']}, но на него ничего не ссылается)"
                       if info.get("scenario_unused") else "") + ": база — файл как есть.")

    if not outputs.get("npv"):
        limits.append("Ячейка NPV не найдена (ищем подписи «NPV», «Net present value», «ЧДД»): "
                      "сценарии, торнадо и Monte Carlo недоступны — показан только аудит.")
        res["status"] = "audit_only"
        return _finish(res, out, cached, t0, prog)

    # 3. сценарии
    scen_rows, base = timed("scenarios", lambda: stage_scenarios(path, info, out, outputs, prog))
    res["scenarios"], res["base"] = scen_rows, base
    # ячейки результатов с текстом/ошибкой вместо числа — пометка в отчёт (по сценариям)
    notes = {}
    for s in scen_rows:
        for n in s.get("value_notes") or []:
            notes.setdefault(n, []).append(str(s["scenario"]))
    res["value_notes"] = [f"{n} (сценарии: {', '.join(sc)})" for n, sc in notes.items()]
    if base["npv"] is None:
        limits.append(f"Модель не считается в базовом варианте ({base['errors'] or 'нет NPV'}): "
                      "торнадо и Monte Carlo недоступны.")
        res["status"] = "audit_only"
        return _finish(res, out, cached, t0, prog)

    if not levers:
        limits.append("Сценарные рычаги (строки CHOOSE по сценариям) не найдены: торнадо и Monte Carlo "
                      "недоступны. Укажите входные ячейки вручную (диапазон ±%).")
        res["status"] = "no_levers"
        return _finish(res, out, cached, t0, prog)

    # 4. торнадо
    res["tornado"] = timed("tornado", lambda: stage_tornado(path, info, levers, base, out, outputs, prog))

    # 5. Monte Carlo (рынок — только если включён и такие рычаги есть)
    market = None
    if use_market and any(lv.get("market") for lv in levers):
        try:
            import market_data as md
            market = md.load()
            res["market_status"] = f"{market['status']}; кэш от {market['meta'].get('downloaded_at', '?')}"
        except Exception as e:                                # noqa: BLE001
            res["market_status"] = f"недоступны ({e}) — диапазоны из модели"
    elif use_market:
        res["market_status"] = "включены, но рычагов цены/курса в модели нет — диапазоны из модели"
    res["montecarlo"] = timed("montecarlo", lambda: stage_montecarlo(
        path, info, levers, market, res["tornado"], base, out, outputs, mc.MODES[mode], prog))
    if res["montecarlo"] is None:
        limits.append("У рычагов нет разброса между сценариями — Monte Carlo не построен.")
    return _finish(res, out, cached, t0, prog)


def _finish(res, out, cached, t0, prog):
    prog("report", 0.3, "Отчёт и графики…")
    make_charts(res, out)
    (out / "report.md").write_text(make_report(res), encoding="utf-8")
    res["timings"]["total"] = round(time.time() - t0, 1)
    cached.write_text(json.dumps(res, ensure_ascii=False, indent=1, default=_jsonable), encoding="utf-8")
    prog("report", 1.0, "Готово")
    res["from_cache"] = False
    return res


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    path = Path(args[0]) if args else HERE / "Investment_Project_Model_audit_fixed.xlsx"
    mode = args[1] if len(args) > 1 else "quick"
    try:
        res = run(path, mode, progress=lambda f, m: print(f"[{f:4.0%}] {m}", flush=True),
                  force="--force" in sys.argv, use_market="--market" in sys.argv)
    except Exception:                                         # noqa: BLE001
        traceback.print_exc()
        sys.exit(1)
    print(f"\nСтатус: {res['status']}; аудит {res['audit']['overall']}")
    for x in res["limits"]:
        print("  ограничение:", x)
    if res["base"]:
        b = res["base"]
        print(f"База: NPV {b['npv']}, IRR {b['irr']}")
    if res["montecarlo"]:
        print(f"P(NPV<0) = {fmt_pct(res['montecarlo']['stats']['prob_npv_neg'])}; топ-3: "
              f"{', '.join(t['name'] for t in res['tornado'][:3])}")
    print(f"Время: {res['timings']}; результаты: {res['out_dir']}")


if __name__ == "__main__":
    main()
