"""
analysis.py — анализ рисков модели Aksai North.

    1. Таблица сценариев Base / Downside / Upside.
    2. Торнадо: каждый рычаг вниз/вверх на ±20% (задержка ±1 год) -> изменение NPV.
    3. Monte Carlo через метамодель:
         150 настоящих прогонов recalc() -> регрессия NPV по вводным (numpy)
         -> проверка на 30 отложенных прогонах (R²)
         -> 10 000 прогонов на регрессии -> P5 / P50 / P95, P(NPV<0).

Все результаты — в папке results/ (CSV + tornado.png + npv_hist.png).

Запуск:
    python analysis.py            # всё с нуля (~8–10 минут, LibreOffice)
    python analysis.py --reuse    # взять готовые прогоны из results/*.csv, если есть
"""

import csv
import itertools
import sys
import time
from pathlib import Path

import numpy as np
import matplotlib
matplotlib.use("Agg")                      # рисуем в файл, без окна
import matplotlib.pyplot as plt

from recalc import recalc_many, SCENARIOS

OUT = Path(__file__).parent / "results"
SEED = 42

# ---------------------------------------------------------------------------
# Настройки
# ---------------------------------------------------------------------------
# Торнадо: (имя рычага, подпись, значение «вниз», значение «вверх»)
# Для wacc значения ставятся относительно базовой ставки модели (×0.8 / ×1.2).
TORNADO = [
    ("oil_price",       "Brent ±20%",           0.8, 1.2),
    ("capex",           "CAPEX ±20%",           0.8, 1.2),
    ("fx",              "USD/KZT ±20%",         0.8, 1.2),
    ("reserves",        "Запасы 2P ±20%",       0.8, 1.2),
    ("first_oil_delay", "Задержка первой нефти ±1 год", -1, 1),
    ("wacc",            "WACC ±20%",            0.8, 1.2),
]

# Monte Carlo: диапазоны шоков поверх сценария Base.
#   Обучение метамодели — РАВНОМЕРНО по всему диапазону (чтобы покрыть края),
#   розыгрыш 10 000 — по «реалистичному» треугольному распределению с модой 1.0.
MC_CONT = {                      # имя: (min, mode, max)
    "oil_price": (0.70, 1.00, 1.30),
    "capex":     (0.90, 1.00, 1.40),   # перерасход вероятнее экономии
    "fx":        (0.90, 1.00, 1.20),
    "reserves":  (0.80, 1.00, 1.15),
}
MC_DELAY = {0: 0.6, 1: 0.3, 2: 0.1}    # задержка, лет: вероятность
N_RUNS, N_TEST, N_MC = 150, 30, 10_000
MC_VARS = list(MC_CONT) + ["first_oil_delay"]

# Цвета (эталонная палитра: категориальные слоты 1 и 2, чернила, сетка)
C_LOW, C_HIGH = "#257de0", "#f47230"
INK, INK2, GRID, AXIS = "#191919", "#666666", "#e7e7e7", "#c2c2c2"


# ---------------------------------------------------------------------------
# Утилиты
# ---------------------------------------------------------------------------
def write_csv(path, rows, fields=None):
    fields = fields or list(rows[0])
    with open(path, "w", newline="", encoding="utf-8-sig") as f:   # BOM — чтобы Excel понял кириллицу
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    print(f"  -> {path.relative_to(OUT.parent)}")


def read_csv(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def fnum(x):
    return None if x in (None, "", "None") else float(x)


def style_axes(ax):
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color(AXIS)
    ax.tick_params(colors=INK2, labelsize=9)
    ax.grid(axis="x", color=GRID, linewidth=0.8)
    ax.set_axisbelow(True)


def timed_recalc(cases, what):
    t = time.time()
    print(f"  пересчёт {len(cases)} вариантов в LibreOffice ({what})...", flush=True)
    res = recalc_many(cases)
    print(f"  готово за {time.time() - t:.0f} с")
    return res


# ---------------------------------------------------------------------------
# 1. Сценарии
# ---------------------------------------------------------------------------
def scenarios():
    print("\n[1] Сценарии")
    res = timed_recalc([{"scenario": s} for s in SCENARIOS], "сценарии")
    rows = []
    for s, r in zip(SCENARIOS, res):
        rows.append(dict(scenario=s, npv_kzt_bn=r["npv"], irr=r["irr"],
                         payback_years=r["payback_years"],
                         disc_payback_years=r["disc_payback_years"],
                         peak_funding_kzt_bn=r["peak_funding"],
                         total_capex_kzt_bn=r["total_capex"],
                         wacc=r["wacc_used"], decision=r["decision"], audit=r["audit"]))
    write_csv(OUT / "scenarios.csv", rows)
    print(f"  {'Сценарий':<10}{'NPV':>10}{'IRR':>9}{'Окуп.':>8}{'Диск.окуп.':>12}")
    for r in rows:
        f = lambda v, p: "—" if v is None else p.format(v)
        print(f"  {r['scenario']:<10}{f(r['npv_kzt_bn'], '{:,.1f}'):>10}{f(r['irr'], '{:.1%}'):>9}"
              f"{f(r['payback_years'], '{:.2f}'):>8}{f(r['disc_payback_years'], '{:.2f}'):>12}")
    return rows


# ---------------------------------------------------------------------------
# 2. Торнадо
# ---------------------------------------------------------------------------
def tornado(base_row):
    print("\n[2] Торнадо (база — сценарий Base)")
    base_npv, base_wacc = base_row["npv_kzt_bn"], base_row["wacc"]
    cases, meta = [], []
    for lever, label, lo, hi in TORNADO:
        for side, v in (("low", lo), ("high", hi)):
            val = v * base_wacc if lever == "wacc" else v
            cases.append({"scenario": "Base", lever: val})
            meta.append((lever, label, side, val))
    res = timed_recalc(cases, "торнадо")

    table = {}
    for (lever, label, side, val), r in zip(meta, res):
        ok = not r["errors"] and r["npv"] is not None
        d = table.setdefault(lever, dict(lever=lever, label=label))
        d[f"{side}_input"] = val
        d[f"{side}_npv"] = r["npv"] if ok else None
        d[f"{side}_delta"] = (r["npv"] - base_npv) if ok else None
        d[f"{side}_note"] = "" if ok else f"модель не считает: {', '.join(r['errors']) or 'нет NPV'}"
    rows = list(table.values())
    for d in rows:
        # размах = расстояние между концами полос (0 — база, если одной стороны нет)
        ends = [x for x in (d["low_delta"], d["high_delta"]) if x is not None] + [0]
        d["swing"] = max(ends) - min(ends)
    rows.sort(key=lambda d: d["swing"], reverse=True)
    write_csv(OUT / "tornado.csv", rows,
              ["lever", "label", "low_input", "low_npv", "low_delta", "low_note",
               "high_input", "high_npv", "high_delta", "high_note", "swing"])
    for d in rows:
        f = lambda v: "   н/д" if v is None else f"{v:+8.1f}"
        print(f"  {d['label']:<30} вниз {f(d['low_delta'])}   вверх {f(d['high_delta'])}"
              f"   {d['low_note'] or d['high_note']}")
    plot_tornado(rows, base_npv)
    return rows


def plot_tornado(rows, base_npv, path=None, legend=("рычаг вниз (−20% / −1 год)",
                                                    "рычаг вверх (+20% / +1 год)"), unit="млрд KZT"):
    rows = rows[::-1]                                     # самый сильный — сверху
    fig, ax = plt.subplots(figsize=(9, max(4.8, 0.42 * len(rows) + 2.2)), dpi=150)
    y = np.arange(len(rows))
    h = 0.36
    for i, d in enumerate(rows):
        for side, color, off in (("low", C_LOW, +h / 2), ("high", C_HIGH, -h / 2)):
            v = d[f"{side}_delta"]
            if v is None:
                ax.text(0, i + off, "  н/д: модель не считает (ошибка в формулах)", va="center",
                        ha="left", fontsize=8, color=INK2, style="italic")
                continue
            ax.barh(i + off, v, height=h - 0.04, color=color, edgecolor="white", linewidth=1)
            ax.text(v + (6 if v >= 0 else -6), i + off, f"{v:+.0f}", va="center",
                    ha="left" if v >= 0 else "right", fontsize=8, color=INK)
    ax.axvline(0, color=INK2, linewidth=1)
    ax.set_yticks(y, [d["label"] for d in rows], fontsize=9, color=INK)
    lim = max(abs(v) for d in rows for v in (d["low_delta"], d["high_delta"]) if v is not None)
    ax.set_xlim(-lim * 1.25, lim * 1.25)
    ax.set_xlabel(f"Изменение NPV относительно базы ({base_npv:,.1f}), {unit}",
                  fontsize=9, color=INK2)
    style_axes(ax)
    ax.tick_params(axis="y", length=0)
    ax.spines["left"].set_visible(False)
    ax.set_title("Чувствительность NPV: какой рычаг двигает проект сильнее всего",
                 fontsize=11, color=INK, loc="left", pad=22)
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(color=C_LOW, label=legend[0]),
                       Patch(color=C_HIGH, label=legend[1])],
              loc="lower left", bbox_to_anchor=(0, 1.0), ncol=2, frameon=False,
              fontsize=8, labelcolor=INK2, borderaxespad=0.2)
    fig.tight_layout()
    path = path or OUT / "tornado.png"
    fig.savefig(path, facecolor="white")
    plt.close(fig)
    print(f"  -> {path}")


# ---------------------------------------------------------------------------
# 3. Monte Carlo через метамодель
# ---------------------------------------------------------------------------
def design_points(rng, n):
    """
    Точки для обучения: латинский гиперкуб по непрерывным рычагам
    (каждый диапазон поделён на n полос, в каждой ровно одна точка)
    + задержка 0/1/2 поровну, перемешанная.
    """
    pts = {}
    for name, (lo, _, hi) in MC_CONT.items():
        u = (rng.permutation(n) + rng.random(n)) / n
        pts[name] = lo + u * (hi - lo)
    delays = np.resize(sorted(MC_DELAY), n)
    pts["first_oil_delay"] = rng.permutation(delays)
    return [{k: float(pts[k][i]) if k != "first_oil_delay" else int(pts[k][i])
             for k in MC_VARS} for i in range(n)]


def scale(X):
    """Переводим каждый рычаг в шкалу [-1, 1] — так регрессия устойчивее."""
    lo = np.array([MC_CONT[k][0] for k in MC_CONT] + [min(MC_DELAY)])
    hi = np.array([MC_CONT[k][2] for k in MC_CONT] + [max(MC_DELAY)])
    return 2 * (X - lo) / (hi - lo) - 1


def features(X, kind):
    """Столбцы регрессии: 1, x_i (линейная) [+ x_i², x_i·x_j (квадратичная)]."""
    Z = scale(X)
    cols, names = [np.ones(len(Z))], ["const"]
    for i, k in enumerate(MC_VARS):
        cols.append(Z[:, i]); names.append(k)
    if kind == "quadratic":
        for i, k in enumerate(MC_VARS):
            cols.append(Z[:, i] ** 2); names.append(f"{k}^2")
        for i, j in itertools.combinations(range(len(MC_VARS)), 2):
            cols.append(Z[:, i] * Z[:, j]); names.append(f"{MC_VARS[i]}*{MC_VARS[j]}")
    return np.column_stack(cols), names


def fit(X, y, kind):
    A, names = features(X, kind)
    coef, *_ = np.linalg.lstsq(A, y, rcond=None)
    return coef, names


def predict(coef, X, kind):
    return features(X, kind)[0] @ coef


def r2(y, p):
    return 1 - np.sum((y - p) ** 2) / np.sum((y - y.mean()) ** 2)


def cv_rmse(X, y, kind, k=5, seed=SEED):
    """k-кратная кросс-валидация на обучающей выборке — для выбора вида модели."""
    idx = np.random.default_rng(seed).permutation(len(y))
    errs = []
    for fold in np.array_split(idx, k):
        tr = np.setdiff1d(idx, fold)
        coef, _ = fit(X[tr], y[tr], kind)
        errs.append((y[fold] - predict(coef, X[fold], kind)) ** 2)
    return float(np.sqrt(np.mean(np.concatenate(errs))))


def get_runs(rng, reuse):
    path = OUT / "mc_runs.csv"
    if reuse and path.exists():
        rows = runs_from_csv(path)
        if len(rows) == N_RUNS:
            print(f"  беру готовые прогоны из {path.name}")
            return rows
    design = design_points(rng, N_RUNS)
    res = timed_recalc([{"scenario": "Base", **d} for d in design], "Monte Carlo, обучение")
    # отложенная выборка: случайные 30 прогонов, модель их не видит
    test_idx = set(rng.permutation(N_RUNS)[:N_TEST].tolist())
    rows = [{**d, "npv": r["npv"], "irr": r["irr"], "errors": " ".join(r["errors"]),
             "set": "test" if i in test_idx else "train"}
            for i, (d, r) in enumerate(zip(design, res))]
    write_csv(path, rows, MC_VARS + ["npv", "irr", "errors", "set"])
    return rows


def runs_from_csv(path=None):
    """Читает сохранённые прогоны из mc_runs.csv."""
    rows = read_csv(path or OUT / "mc_runs.csv")
    return [{**{k: fnum(r[k]) for k in MC_VARS}, "npv": fnum(r["npv"]),
             "irr": fnum(r["irr"]), "errors": r["errors"], "set": r["set"]}
            for r in rows]


def fit_metamodel(runs):
    """
    Обучает метамодель на прогонах set=train и проверяет на set=test.
    Возвращает словарь со всем нужным: коэффициенты, вид модели, качество.
    """
    good = [r for r in runs if not r["errors"] and r["npv"] is not None]
    X = np.array([[r[k] for k in MC_VARS] for r in good], dtype=float)
    y = np.array([r["npv"] for r in good], dtype=float)
    is_test = np.array([r["set"] == "test" for r in good])
    Xtr, ytr, Xte, yte = X[~is_test], y[~is_test], X[is_test], y[is_test]

    # выбор вида модели — только по обучающей выборке (кросс-валидация)
    cv = {kind: cv_rmse(Xtr, ytr, kind) for kind in ("linear", "quadratic")}
    kind = min(cv, key=cv.get)
    coef, names = fit(Xtr, ytr, kind)

    # честная проверка — на прогонах, которые модель не видела
    pte = predict(coef, Xte, kind)
    res_te = yte - pte
    quality = {k: r2(yte, predict(fit(Xtr, ytr, k)[0], Xte, k))
               for k in ("linear", "quadratic")}
    return dict(kind=kind, coef=coef, names=names, cv=cv, quality=quality,
                r2=quality[kind], rmse=float(np.sqrt(np.mean(res_te ** 2))),
                max_err=float(np.max(np.abs(res_te))),
                Xte=Xte, yte=yte, pte=pte, res_te=res_te,
                n_train=len(ytr), n_test=len(yte), n_bad=len(runs) - len(good))


def simulate(mm, cont=None, delay_probs=None, n=N_MC, seed=(SEED, 1)):
    """
    Розыгрыш Monte Carlo на метамодели.
    cont        — {рычаг: (min, mode, max)}, по умолчанию MC_CONT
    delay_probs — {0: p0, 1: p1, 2: p2}, по умолчанию MC_DELAY
    Возвращает (draws, npv, npv_с_ошибкой_метамодели).
    """
    cont, delay_probs = cont or MC_CONT, delay_probs or MC_DELAY
    p = np.array([delay_probs[k] for k in sorted(MC_DELAY)], dtype=float)
    rng = np.random.default_rng(list(seed))
    draws = np.column_stack(
        [rng.triangular(*cont[k], n) if cont[k][0] < cont[k][2]
         else np.full(n, cont[k][0]) for k in MC_CONT]
        + [rng.choice(sorted(MC_DELAY), n, p=p / p.sum())])
    npv = predict(mm["coef"], draws, mm["kind"])
    # вариант «с учётом ошибки метамодели»: добавляем случайную ошибку из проверки
    return draws, npv, npv + rng.choice(mm["res_te"], n)


def npv_stats(v):
    p5, p50, p95 = np.percentile(v, [5, 50, 95])
    return dict(mean=float(v.mean()), p5=p5, p50=p50, p95=p95,
                prob_npv_neg=float(np.mean(v < 0)))


def monte_carlo(reuse):
    print("\n[3] Monte Carlo через метамодель")
    rng = np.random.default_rng(SEED)
    runs = get_runs(rng, reuse)
    mm = fit_metamodel(runs)
    if mm["n_bad"]:
        print(f"  ВНИМАНИЕ: {mm['n_bad']} прогонов с ошибками модели — исключены")
    kind, cv, quality, rmse = mm["kind"], mm["cv"], mm["quality"], mm["rmse"]
    Xte, yte, pte, res_te = mm["Xte"], mm["yte"], mm["pte"], mm["res_te"]
    print(f"  обучение: {mm['n_train']} прогонов, проверка: {mm['n_test']} прогонов")
    print(f"  CV RMSE: линейная {cv['linear']:.1f}, квадратичная {cv['quadratic']:.1f} "
          f"-> выбрана {kind}")
    print(f"  R² на отложенных: линейная {quality['linear']:.4f}, "
          f"квадратичная {quality['quadratic']:.4f}")
    print(f"  выбранная модель: RMSE {rmse:.1f}, макс. ошибка {mm['max_err']:.1f} "
          f"млрд KZT (разброс NPV в проверке: {yte.min():.0f} … {yte.max():.0f})")

    write_csv(OUT / "metamodel_coefficients.csv",
              [dict(term=n, coef_kzt_bn=c) for n, c in zip(mm["names"], mm["coef"])])
    write_csv(OUT / "metamodel_test.csv",
              [{**{k: Xte[i, j] for j, k in enumerate(MC_VARS)},
                "npv_model": yte[i], "npv_metamodel": pte[i], "error": res_te[i]}
               for i in range(len(yte))])

    # 10 000 розыгрышей по распределениям -> предсказание метамоделью
    draws, npv, npv_noisy = simulate(mm)
    s, sn = npv_stats(npv), npv_stats(npv_noisy)
    ytr_n, yte_n = mm["n_train"], mm["n_test"]
    summary = [
        dict(metric="P5, млрд KZT", value=s["p5"], with_metamodel_error=sn["p5"]),
        dict(metric="P50, млрд KZT", value=s["p50"], with_metamodel_error=sn["p50"]),
        dict(metric="P95, млрд KZT", value=s["p95"], with_metamodel_error=sn["p95"]),
        dict(metric="Среднее, млрд KZT", value=s["mean"], with_metamodel_error=sn["mean"]),
        dict(metric="P(NPV<0)", value=s["prob_npv_neg"], with_metamodel_error=sn["prob_npv_neg"]),
        dict(metric="Метамодель", value=kind, with_metamodel_error=""),
        dict(metric="R² на отложенных", value=quality[kind], with_metamodel_error=""),
        dict(metric="RMSE на отложенных, млрд KZT", value=rmse, with_metamodel_error=""),
        dict(metric="Прогонов LibreOffice (обуч./пров.)", value=f"{ytr_n}/{yte_n}",
             with_metamodel_error=""),
        dict(metric="Розыгрышей Monte Carlo", value=N_MC, with_metamodel_error=""),
        dict(metric="Seed", value=SEED, with_metamodel_error=""),
    ]
    write_csv(OUT / "mc_summary.csv", summary)
    write_csv(OUT / "mc_samples.csv",
              [{**{k: draws[i, j] for j, k in enumerate(MC_VARS)}, "npv_metamodel": npv[i]}
               for i in range(N_MC)])

    print(f"\n  {'':<22}{'метамодель':>12}{'+ её ошибка':>13}")
    for key, lab, f in (("p5", "P5", "{:,.1f}"), ("p50", "P50", "{:,.1f}"),
                        ("p95", "P95", "{:,.1f}"), ("mean", "Среднее", "{:,.1f}"),
                        ("prob_npv_neg", "P(NPV<0)", "{:.1%}")):
        print(f"  {lab:<22}{f.format(s[key]):>12}{f.format(sn[key]):>13}")
    plot_hist(npv, s)
    return s


def plot_hist(npv, s):
    fig = hist_figure(npv, s)
    fig.savefig(OUT / "npv_hist.png", facecolor="white")
    plt.close(fig)
    print("  -> results/npv_hist.png")


def hist_figure(npv, s, unit="млрд KZT"):
    """Гистограмма NPV с линиями P5/P50/P95 и нулём. Возвращает фигуру matplotlib."""
    fig, ax = plt.subplots(figsize=(9, 4.6), dpi=150)
    ax.hist(npv, bins=60, color=C_LOW, edgecolor="white", linewidth=0.6)
    top = ax.get_ylim()[1]
    ax.axvline(0, color=INK, linewidth=1.2)
    ax.text(0, 1.13, f"Сплошная линия — NPV = 0.  P(NPV<0) = {s['prob_npv_neg']:.0%}.  "
            f"Пунктир — P5 / P50 / P95.", transform=ax.transAxes, fontsize=8.5, color=INK2)
    for key, lab in (("p5", "P5"), ("p50", "P50"), ("p95", "P95")):
        ax.axvline(s[key], color=INK2, linewidth=1, linestyle=(0, (4, 3)))
        ax.text(s[key], top * 1.01, f"{lab}\n{s[key]:,.0f}", ha="center", va="bottom",
                fontsize=8, color=INK2)
    ax.set_xlabel(f"NPV, {unit}", fontsize=9, color=INK2)
    ax.set_ylabel("Число розыгрышей", fontsize=9, color=INK2)
    style_axes(ax)
    ax.grid(axis="y", color=GRID, linewidth=0.8)
    ax.grid(axis="x", visible=False)
    ax.set_title(f"Распределение NPV: {len(npv):,} розыгрышей Monte Carlo (метамодель)".replace(",", " "),
                 fontsize=11, color=INK, loc="left", pad=46)
    fig.tight_layout()
    return fig


# ---------------------------------------------------------------------------
def main():
    reuse = "--reuse" in sys.argv
    OUT.mkdir(exist_ok=True)
    t = time.time()

    sc_path = OUT / "scenarios.csv"
    if reuse and sc_path.exists():
        sc = [{k: (fnum(v) if k not in ("scenario", "decision", "audit") else v)
               for k, v in r.items()} for r in read_csv(sc_path)]
        print("\n[1] Сценарии: беру из results/scenarios.csv")
    else:
        sc = scenarios()
    base = next(r for r in sc if r["scenario"] == "Base")

    tor_path = OUT / "tornado.csv"
    if reuse and tor_path.exists():
        rows = [{k: (fnum(v) if k.endswith(("_input", "_npv", "_delta")) or k == "swing" else v)
                 for k, v in r.items()} for r in read_csv(tor_path)]
        print("\n[2] Торнадо: беру из results/tornado.csv")
        plot_tornado(rows, base["npv_kzt_bn"])
    else:
        tornado(base)

    monte_carlo(reuse)
    print(f"\nВсё готово за {time.time() - t:.0f} с. Результаты: {OUT}")


if __name__ == "__main__":
    main()
