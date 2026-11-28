"""
montecarlo.py — Monte Carlo через метамодель для любой модели, разобранной levers.py.

    1. ranges()     — диапазон каждого рычага:
                        рыночный ряд (Brent, USD/KZT) -> P10 / медиана / P90 годовых изменений,
                        остальные                     -> Down / Base / Up из модели.
    2. select()     — какие рычаги разыгрываем (топ по торнадо + все рыночные),
                      остальные фиксируются на Base.
    3. design()     — точки для настоящих прогонов (латинский гиперкуб по диапазонам).
    4. fit()        — регрессия NPV по рычагам; вид выбирается кросс-валидацией.
    5. simulate()   — розыгрыш по треугольным распределениям на метамодели.
"""

import itertools

import numpy as np

SEED = 42
MODES = {   # параметры режимов pipeline
    "quick": dict(n_runs=60, n_test=12, top_k=6, n_mc=10_000),
    "full":  dict(n_runs=200, n_test=40, top_k=10, n_mc=20_000),
}


# ---------------------------------------------------------------------------
# 1. Диапазоны
# ---------------------------------------------------------------------------
def ranges(info, market=None):
    """
    Диапазон (lo, mode, hi) в единицах шока каждого «живого» рычага.
    market — результат market_data.load() или None (тогда всё из модели).
    """
    out = []
    for lv in info["levers"]:
        if not lv["used"]:
            continue
        mr = lv["model_range"]
        r = dict(id=lv["id"], label=lv["label"], section=lv["section"], target=lv["target"],
                 mode=lv["mode"], neutral=lv["neutral"], discrete=lv["discrete"],
                 market=lv["market"], lo=mr["lo"], peak=mr["mode"], hi=mr["hi"],
                 source="из модели", source_detail="Down / Base / Up сценариев модели")
        if lv.get("kind") == "manual":
            r.update(source="ручной выбор", source_detail=f"±{lv['manual_pct']:g}% от значения в файле")
        if lv["market"] and market and lv["mode"] == "mult":
            import market_data as md
            q = md.change_quantiles(market, lv["market"])
            r.update(lo=1 + q["p10"], peak=1 + q["p50"], hi=1 + q["p90"],
                     source="рыночные данные",
                     source_detail=(f"{q['source']}: годовые изменения {q['start'][:7]}…"
                                    f"{q['end'][:7]}, n={q['n']}, P10 {q['p10']:+.1%} / "
                                    f"медиана {q['p50']:+.1%} / P90 {q['p90']:+.1%}"))
        if r["hi"] - r["lo"] < 1e-12:
            continue                      # рычаг одинаков во всех сценариях — разыгрывать нечего
        out.append(r)
    return out


# ---------------------------------------------------------------------------
# 2. Отбор рычагов
# ---------------------------------------------------------------------------
def select(rng_list, tornado_rows, top_k):
    """Топ-k по размаху торнадо + все рыночные. Возвращает (выбранные, исключённые)."""
    swing = {t["id"]: t.get("swing") or 0 for t in tornado_rows}
    ranked = sorted(rng_list, key=lambda r: swing.get(r["id"], 0), reverse=True)
    chosen = [r for i, r in enumerate(ranked) if i < top_k or r["market"]]
    excluded = [dict(r, swing=swing.get(r["id"], 0)) for r in ranked if r not in chosen]
    return chosen, excluded


# ---------------------------------------------------------------------------
# 3. План прогонов
# ---------------------------------------------------------------------------
def _round_discrete(X, rng_list):
    X = X.copy()
    for j, r in enumerate(rng_list):
        if r["discrete"]:
            X[:, j] = np.round(X[:, j])
    return X


def design(rng_list, n, seed=SEED):
    """Латинский гиперкуб: каждый диапазон делится на n полос, в каждой одна точка."""
    g = np.random.default_rng(seed)
    cols = []
    for r in rng_list:
        u = (g.permutation(n) + g.random(n)) / n
        cols.append(r["lo"] + u * (r["hi"] - r["lo"]))
    return _round_discrete(np.column_stack(cols), rng_list)


def changes_for(point, rng_list, scenario_cell, scenario="Base"):
    """Точка плана -> словарь изменений для recalc_many."""
    ch = {scenario_cell: scenario}
    for v, r in zip(point, rng_list):
        ch[r["target"]] = {"mode": r["mode"], "value": float(v)}
    return ch


# ---------------------------------------------------------------------------
# 4. Метамодель
# ---------------------------------------------------------------------------
def _scale(X, rng_list):
    lo = np.array([r["lo"] for r in rng_list])
    hi = np.array([r["hi"] for r in rng_list])
    return 2 * (X - lo) / np.where(hi > lo, hi - lo, 1) - 1


def features(X, rng_list, kind):
    Z = _scale(X, rng_list)
    cols, names = [np.ones(len(Z))], ["const"]
    for j, r in enumerate(rng_list):
        cols.append(Z[:, j]); names.append(r["id"])
    if kind in ("pure_quadratic", "quadratic"):
        for j, r in enumerate(rng_list):
            # x² у рычага с двумя целыми уровнями (0/1) линейно зависим от x — не добавляем.
            # Решение зависит только от диапазона (не от данных), чтобы обучение и прогноз
            # по одной точке давали одинаковый набор столбцов.
            levels = int(np.floor(r["hi"]) - np.ceil(r["lo"])) + 1 if r["discrete"] else 99
            if levels > 2:
                cols.append(Z[:, j] ** 2); names.append(f"{r['id']}^2")
    if kind == "quadratic":
        for i, j in itertools.combinations(range(len(rng_list)), 2):
            cols.append(Z[:, i] * Z[:, j]); names.append(f"{rng_list[i]['id']}*{rng_list[j]['id']}")
    return np.column_stack(cols), names


def _lstsq(A, y):
    return np.linalg.lstsq(A, y, rcond=None)[0]


def _cv_rmse(X, y, rng_list, kind, k=5, seed=SEED):
    idx = np.random.default_rng(seed).permutation(len(y))
    errs = []
    for fold in np.array_split(idx, k):
        tr = np.setdiff1d(idx, fold)
        A, _ = features(X[tr], rng_list, kind)
        coef = _lstsq(A, y[tr])
        B, _ = features(X[fold], rng_list, kind)
        errs.append((y[fold] - B @ coef) ** 2)
    return float(np.sqrt(np.mean(np.concatenate(errs))))


def fit(X, y, is_test, rng_list):
    """
    Обучение на ~is_test, проверка на is_test. Кандидаты: linear, pure_quadratic, quadratic
    (последняя — только если обучающих точек хотя бы в 1,5 раза больше коэффициентов).
    """
    Xtr, ytr, Xte, yte = X[~is_test], y[~is_test], X[is_test], y[is_test]
    kinds = ["linear", "pure_quadratic", "quadratic"]
    kinds = [k for k in kinds if features(Xtr[:1], rng_list, k)[0].shape[1] * 1.5 <= len(ytr)]
    cv = {k: _cv_rmse(Xtr, ytr, rng_list, k) for k in kinds}
    kind = min(cv, key=cv.get)
    A, names = features(Xtr, rng_list, kind)
    coef = _lstsq(A, ytr)
    pte = features(Xte, rng_list, kind)[0] @ coef
    res = yte - pte
    ss = np.sum((yte - yte.mean()) ** 2)
    return dict(kind=kind, coef=coef, names=names, cv=cv,
                r2=float(1 - np.sum(res ** 2) / ss) if ss > 0 else float("nan"),
                rmse=float(np.sqrt(np.mean(res ** 2))), max_err=float(np.max(np.abs(res))),
                n_train=int(len(ytr)), n_test=int(len(yte)),
                Xte=Xte, yte=yte, pte=pte, res_te=res)


def predict(mm, X, rng_list):
    return features(X, rng_list, mm["kind"])[0] @ mm["coef"]


# ---------------------------------------------------------------------------
# 5. Розыгрыш
# ---------------------------------------------------------------------------
def simulate(mm, rng_list, n=10_000, seed=SEED + 1):
    g = np.random.default_rng(seed)
    cols = []
    for r in rng_list:
        lo, pk, hi = r["lo"], min(max(r["peak"], r["lo"]), r["hi"]), r["hi"]
        cols.append(g.triangular(lo, pk, hi, n) if hi > lo else np.full(n, lo))
    X = _round_discrete(np.column_stack(cols), rng_list)
    npv = predict(mm, X, rng_list)
    return X, npv, npv + g.choice(mm["res_te"], n)


def stats(v):
    p5, p50, p95 = np.percentile(v, [5, 50, 95])
    return dict(mean=float(np.mean(v)), p5=float(p5), p50=float(p50), p95=float(p95),
                prob_npv_neg=float(np.mean(v < 0)))
