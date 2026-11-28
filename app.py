"""
app.py — Financial Model Auditor & Risk Simulator (Streamlit).

Загрузите финансовую модель в Excel: инструмент проведёт аудит, найдёт сценарные рычаги,
построит торнадо и Монте-Карло и соберёт отчёт. Всё считается по ЗАГРУЖЕННОЙ модели
(pipeline.py), исходный файл не меняется.

Запуск:
    .\\.venv\\Scripts\\python.exe -m streamlit run app.py
"""

import hashlib
import io
import os
import tempfile
import threading
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st

import charts
import levers as lv_mod
import pipeline
from fmt import fmt_g, fmt_money, fmt_num, fmt_pct, fmt_years

HERE = Path(__file__).parent
# FMA_DEMO_MODEL — подмена демо-файла (для автотестов); по умолчанию — пример из README
DEMO_MODEL = Path(os.environ.get("FMA_DEMO_MODEL") or HERE / "Investment_Project_Model_audit_fixed.xlsx")

st.set_page_config(page_title="Financial Model Auditor", page_icon="📊", layout="wide")

STATUS_ICON = {"PASS": "✅", "WARN": "⚠️", "FAIL": "❌", "N/A": "➖"}
SEV_RU = {"critical": "критично", "high": "высокая", "medium": "средняя", "low": "низкая", "info": "инфо"}
GROUP_RU = {"S": "S · структура", "A": "A · арифметика", "F": "F · финансовая логика",
            "C": "C · change-тесты", "X": "X · служебное"}


# ---------------------------------------------------------------------------
# Кэш и утилиты
# ---------------------------------------------------------------------------
@st.cache_resource
def lo_lock():
    """LibreOffice тяжёлый — расчёты разных пользователей идут по очереди."""
    return threading.Lock()


@st.cache_data(show_spinner=False)
def inspect_model(path_str, sha):
    info, model = pipeline.inspect(path_str)
    return info, model


def fmt(v, kind="num", unit=""):
    """Безопасно: не число (None, NaN, текст из ячейки) -> «н/д»."""
    if kind == "pct":
        return fmt_pct(v)
    if kind == "yr":
        return fmt_years(v)
    return fmt_money(v, unit)


def styler_fmt(spec):
    """Форматтер для pandas Styler: {колонка: 'num'|'num2'|'signed'|'pct'|'pct2'|'g'} -> функции из fmt.py."""
    f = {"num": lambda v: fmt_num(v, 1), "num2": lambda v: fmt_num(v, 2),
         "signed": lambda v: fmt_num(v, 2, signed=True), "pct": lambda v: fmt_pct(v, 1),
         "pct2": lambda v: fmt_pct(v, 2), "g": fmt_g}
    return {col: f[kind] for col, kind in spec.items()}


def save_upload(upload):
    data = upload.getvalue()
    sha = hashlib.sha256(data).hexdigest()[:16]
    # сохраняем во временную папку под исходным именем — работаем только с копией
    d = Path(tempfile.gettempdir()) / f"fma_upload_{sha}"
    d.mkdir(exist_ok=True)
    path = d / Path(upload.name).name
    if not path.exists():
        path.write_bytes(data)
    return path


# ---------------------------------------------------------------------------
# Заголовок
# ---------------------------------------------------------------------------
st.title("Financial Model Auditor & Risk Simulator")
st.markdown("Загрузите финансовую модель в Excel: инструмент проведёт аудит, найдёт сценарные "
            "рычаги, построит торнадо и Монте-Карло и соберёт отчёт.")

# ---------------------------------------------------------------------------
# Боковая панель: модель и настройки
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("1. Модель")
    upload = st.file_uploader("Файл модели (.xlsx)", type=["xlsx"])
    if st.button("Загрузить демо-модель (Aksai North)", width="stretch"):
        st.session_state["demo"] = True
    if upload is not None:
        st.session_state["demo"] = False
        model_path = save_upload(upload)
    elif st.session_state.get("demo"):
        model_path = DEMO_MODEL
    else:
        model_path = None

    st.header("2. Настройки анализа")
    mode = st.radio("Режим", ["quick", "full"], horizontal=True,
                    format_func=lambda m: {"quick": "быстрый (2–4 мин)", "full": "полный (8–15 мин)"}[m],
                    help="Быстрый: 60 прогонов модели для метамодели, топ-6 рычагов. "
                         "Полный: 200 прогонов, топ-10 рычагов, точнее.")
    use_market = st.checkbox(
        "Калибровать цену/курс по рыночным данным", value=False,
        help="Если в модели найдены рычаги цены нефти или курса USD/KZT, их диапазоны для "
             "Монте-Карло берутся из 10 лет рыночной истории (P10/медиана/P90 годовых изменений). "
             "Иначе — Down/Base/Up из самой модели.")

    with st.expander("Ручные входы (если рычаги не найдены или нужны ещё)",
                     expanded=bool(st.session_state.get("no_levers"))):
        st.caption("Ячейки с вводными числами (не формулы) и диапазон шока ±%. "
                   "Пример: Inputs!C5:J5 и 20.")
        manual_df = st.data_editor(
            st.session_state.get("manual_df", pd.DataFrame({"Ячейки": pd.Series(dtype=str),
                                                            "±%": pd.Series(dtype=float)})),
            num_rows="dynamic", width="stretch", key="manual_editor",
            column_config={"Ячейки": st.column_config.TextColumn(help="Лист!C5 или Лист!C5:J5"),
                           "±%": st.column_config.NumberColumn(min_value=1, max_value=90, default=20)})

    run_clicked = st.button("Запустить анализ", type="primary", width="stretch",
                            disabled=model_path is None)

if model_path is None:
    st.info("👈 Загрузите файл модели (.xlsx) или нажмите «Загрузить демо-модель».")
    st.markdown("""
**Что сделает инструмент**

1. **Аудит** — проверит структуру, арифметику, финансовую логику и реакцию модели на изменения
   входов; покажет ячейки с ошибками и как их исправить.
2. **Структура** — найдёт листы, период, переключатель сценариев и сценарные рычаги
   (строки `CHOOSE(Scenario_number, Down, Base, Up)`).
3. **Сценарии и торнадо** — пересчитает модель в LibreOffice по каждому сценарию и рычагу.
4. **Монте-Карло** — обучит метамодель на настоящих пересчётах и разыграет тысячи комбинаций.
5. **Отчёт** — соберёт всё в Markdown для скачивания.

Исходный файл не меняется: все расчёты идут на копиях.
""")
    st.stop()

sha = pipeline.file_hash(model_path)
info, model = inspect_model(str(model_path), sha)
unit = model.get("currency") or ""

# ручные входы: проверяем адреса сразу
manual, manual_errors = [], []
for _, r in manual_df.dropna(subset=["Ячейки"]).iterrows():
    cell = str(r["Ячейки"]).strip()
    if not cell:
        continue
    pct = float(r["±%"]) if pd.notna(r["±%"]) else 20.0
    try:
        lv_mod.manual_lever(model_path, cell, pct)
        manual.append({"cell": cell, "pct": pct})
    except ValueError as e:
        manual_errors.append(str(e))
for e in manual_errors:
    st.sidebar.error(e)

used_levers = [lv for lv in info["levers"] if lv["used"]]
st.session_state["no_levers"] = not used_levers

# ---------------------------------------------------------------------------
# Запуск анализа
# ---------------------------------------------------------------------------
if run_clicked:
    bar = st.progress(0.0, text="Запуск…")
    try:
        with lo_lock():
            res = pipeline.run(model_path, mode, use_market=use_market, manual=manual or None,
                               progress=lambda f, m: bar.progress(min(max(f, 0.0), 1.0), text=m))
        bar.progress(1.0, text="Готово")
    except Exception as e:                                         # noqa: BLE001
        bar.empty()
        st.error(f"Анализ не удался: {e}")
        res = None
else:
    res = pipeline.cached_result(model_path, mode, use_market, manual or None)

# ---------------------------------------------------------------------------
# Что найдено в модели
# ---------------------------------------------------------------------------
st.subheader(f"Что найдено в вашей модели: {model['project']}")
c = st.columns(5)
c[0].metric("Листов", model["sheets"])
c[1].metric("Период", f"{model['period'][0]}–{model['period'][1]}" if model["period"] else "—")
c[2].metric("Сценарии", len(model["scenarios"]) if model["scenarios"] else "нет")
c[3].metric("Сценарных рычагов", f"{model['levers_used']}" +
            (f" (+{len(model['dead_levers'])} без влияния)" if model["dead_levers"] else ""))
base_npv = res["base"]["npv"] if res and res.get("base") else None
if base_npv is not None:
    c[4].metric(f"NPV, база{(', ' + unit) if unit else ''}", charts.nb(base_npv),
                help=f"Пересчитано в LibreOffice ({model['npv_cell']})")
elif model["npv_cached"] is not None:
    c[4].metric(f"NPV в файле{(', ' + unit) if unit else ''}", charts.nb(model["npv_cached"]),
                help="Значение, сохранённое в файле (кэш Excel). Может быть устаревшим — "
                     "после анализа покажем пересчитанное.")
else:
    c[4].metric("NPV", "не найден")
st.caption(" · ".join(x for x in [
    f"Файл: {model['file']}",
    f"проект — из {model['project_from']}",
    f"валюта: {unit}" if unit else "валюта не указана",
    f"начало: {model['start_year']}" if model["start_year"] else "",
    f"переключатель: {model['scenario_cell']} ({', '.join(map(str, model['scenarios']))})"
    if model["scenario_cell"] else "переключатель сценариев не найден",
    f"NPV: {model['npv_cell']}" if model["npv_cell"] else ""] if x))

if not used_levers and not manual:
    st.warning("Сценарные рычаги не найдены: торнадо и Монте-Карло недоступны, можно указать "
               "ячейки вручную (боковая панель → «Ручные входы»).")
if not model["npv_cell"]:
    st.warning("Ячейка NPV не найдена (ищем подписи «NPV», «Net present value», «ЧДД»): "
               "доступен только аудит.")
if used_levers:
    with st.expander(f"Найденные рычаги ({len(info['levers'])})"):
        st.dataframe(pd.DataFrame([{
            "Рычаг": lv["name"], "Раздел": lv["section"], "Тип": lv["kind"], "Шок": lv["mode"],
            "Down / Base / Up": " / ".join(charts.nb(lv["values"][k]["mean"], "{:,.4g}")
                                           for k in ("down", "base", "up")),
            "Цель шока": lv["target"], "Влияет": "да" if lv["used"] else "НЕТ",
            "Рыночный ряд": lv["market"] or ""} for lv in info["levers"]]),
            hide_index=True, width="stretch")
if res is None:
    st.info("Нажмите «Запустить анализ» в боковой панели. Аудит можно запустить и отдельно — "
            "на вкладке «Аудит».")
elif res.get("from_cache"):
    st.caption(f"Результаты из кэша (режим {res['mode']}, {res['created']}).")

t_audit, t_scen, t_mc, t_rep = st.tabs(["Аудит", "Сценарии и торнадо", "Монте-Карло", "Отчёт"])

# ---------------------------------------------------------------------------
# Аудит
# ---------------------------------------------------------------------------
with t_audit:
    st.subheader("Аудит модели")
    st.caption("S — структура, A — арифметика, F — финансовая логика, C — change-тесты "
               "(меняем входы копии модели и смотрим реакцию). Аудит read-only.")
    rep = None
    if pipeline.audit_is_cached(model_path):
        rep = pipeline.audit_cached(model_path, deep=True)
    elif st.button("Запустить только аудит (около минуты)"):
        with st.spinner("Аудит: пересчёт в LibreOffice и change-тесты…"):
            try:
                with lo_lock():
                    rep = pipeline.audit_cached(model_path, deep=True)
            except Exception as e:                               # noqa: BLE001
                st.error(f"Аудит не выполнен: {e}")
    else:
        st.info("Аудита для этого файла ещё нет: он выполнится первым шагом анализа "
                "или по кнопке выше.")
    if rep:
        cnt = rep["counts"]
        {"OK": st.success, "WARNING": st.warning, "ERROR": st.error}[rep["overall"]](
            f"**Статус: {rep['overall']}**  ·  ✅ PASS {cnt['PASS']} · ⚠️ WARN {cnt['WARN']} · "
            f"❌ FAIL {cnt['FAIL']} · ➖ N/A {cnt['N/A']}  ·  допуск {rep['tolerance']}")
        for n in rep.get("notes", []):
            st.info(n)
        st.markdown("#### Топ-3 исправления")
        for i, f in enumerate(rep["top_fixes"], 1):
            refs = f" — `{'`, `'.join(f['refs'])}`" if f["refs"] else ""
            st.markdown(f"{i}. **{f['id']}** ({SEV_RU.get(f['severity'], f['severity'])}): {f['fix']}{refs}")
        st.markdown("#### Все проверки")
        flt = st.pills("Показать", ["FAIL", "WARN", "PASS", "N/A"], selection_mode="multi",
                       default=["FAIL", "WARN", "PASS", "N/A"], key="audit_filter",
                       format_func=lambda s: f"{STATUS_ICON[s]} {s} ({cnt[s]})")
        checks = pd.DataFrame(rep["checks"])
        checks = checks[checks["status"].isin(flt or [])]
        st.dataframe(pd.DataFrame({
            "ID": checks["id"], "Блок": checks["group"].map(lambda g: GROUP_RU.get(g, g)),
            "Проверка": checks["name"], "Результат": checks["status"].map(lambda s: f"{STATUS_ICON[s]} {s}"),
            "Критичность": checks["severity"].map(lambda s: SEV_RU.get(s, s)), "Детали": checks["detail"],
            "Ячейки": checks["refs"].map(lambda r: ", ".join(r[:4]))}),
            hide_index=True, width="stretch", height=420,
            column_config={"Детали": st.column_config.TextColumn(width="large")})
        st.markdown(f"#### Журнал находок по критичности ({len(rep['findings'])})")
        for f in rep["findings"]:
            with st.expander(f"{STATUS_ICON[f['status']]} {f['id']} — {f['name']}  ·  "
                             f"{SEV_RU.get(f['severity'], f['severity'])}"):
                st.write(f["detail"])
                if f["refs"]:
                    st.markdown("**Ячейки:** " + ", ".join(f"`{r}`" for r in f["refs"][:8]))
                if f["fix"]:
                    st.markdown(f"**Как исправить:** {f['fix']}")
        from core.audit import to_markdown
        st.download_button("Скачать отчёт аудита (.md)", to_markdown(rep).encode("utf-8"),
                           f"audit_{Path(model['file']).stem}.md", "text/markdown")

# ---------------------------------------------------------------------------
# Сценарии и торнадо
# ---------------------------------------------------------------------------
with t_scen:
    if not res:
        st.info("Запустите анализ — здесь появятся сценарии и торнадо.")
    else:
        for x in res["limits"]:
            st.warning(x)
        for x in res.get("value_notes") or []:
            st.info(f"Значение не число: {x}")
        if res.get("scenarios"):
            st.subheader("Сценарии")
            b = res["base"]
            m = st.columns(4)
            m[0].metric(f"NPV ({b['scenario']}){(', ' + unit) if unit else ''}", fmt_num(b.get("npv")))
            m[1].metric("IRR", fmt(b.get("irr"), "pct"))
            m[2].metric("Окупаемость", fmt(b.get("payback_years"), "yr"))
            m[3].metric("Дисконт. окупаемость", fmt(b.get("disc_payback_years"), "yr"))
            npv_col = f"NPV{(', ' + unit) if unit else ''}"
            scen_df = pd.DataFrame(res["scenarios"]).drop(columns=["value_notes"], errors="ignore")
            st.dataframe(scen_df.rename(columns={
                "scenario": "Сценарий", "npv": npv_col, "irr": "IRR",
                "payback_years": "Окупаемость, лет", "disc_payback_years": "Дисконт. окуп., лет",
                "peak_funding": "Пик финансирования", "wacc": "Ставка дисконтирования",
                "model_audit": "Встроенная проверка модели", "errors": "Ошибки"}).style.format(styler_fmt(
                {npv_col: "num2", "IRR": "pct", "Окупаемость, лет": "num2", "Дисконт. окуп., лет": "num2",
                 "Пик финансирования": "num", "Ставка дисконтирования": "pct2"})),
                hide_index=True, width="stretch")
            st.caption("Окупаемость считается по накопленному денежному потоку модели (не по формулам "
                       "листа результатов). «н/д» — проект не окупается за горизонт модели "
                       "или значение в модели не число.")
        if res.get("tornado"):
            st.subheader("Торнадо: что сильнее всего двигает NPV")
            st.caption("Каждый рычаг сдвигается отдельно (остальные — как в базе): множители ±20%, "
                       "годы ±1, ставки — до Down/Up модели, ручные входы — на заданный ±%. "
                       "**Кликните по столбцу**, чтобы увидеть подробности.")
            ev = st.plotly_chart(charts.tornado_figure(res["tornado"], res["base"]["npv"], unit),
                                 key="tornado_chart", on_select="rerun", selection_mode="points",
                                 theme="streamlit", config={"displayModeBar": False})
            pts = (ev.selection.points if ev and ev.selection else []) or []
            if pts:
                pt = pts[0]
                lid = (pt.get("customdata") or [None])[0]
                row = next((t for t in res["tornado"] if t["id"] == lid), None) or \
                    next((t for t in res["tornado"] if t["name"] == pt.get("y")), None)
                if row:
                    import json
                    saved = json.loads((Path(res["out_dir"]) / "levers.json").read_text(encoding="utf-8"))
                    lever = next((lv for lv in saved["levers"] + saved.get("manual", [])
                                  if lv["id"] == row["id"]), None)
                    with st.container(border=True):
                        st.markdown(f"#### {row['name']}")
                        k = st.columns(3)
                        k[0].metric("NPV база", charts.nb(res["base"]["npv"]))
                        for col, side, nm in ((k[1], "low", "вниз"), (k[2], "high", "вверх")):
                            if row[f"{side}_npv"] is None:
                                col.metric(f"Рычаг {nm}: {row[f'{side}_desc']}", "н/д", help=row["note"] or None)
                            else:
                                # ASCII-минус в дельте: по нему Streamlit красит её в красный
                                col.metric(f"Рычаг {nm}: {row[f'{side}_desc']}", charts.nb(row[f"{side}_npv"]),
                                           delta=fmt_num(row[f"{side}_delta"], 2, signed=True, typographic=False))
                        st.markdown(charts.lever_details(lever, row, res["base"]))
            else:
                st.caption("👆 Выберите столбец на графике — здесь появятся подробности.")
            st.dataframe(pd.DataFrame([{
                "Рычаг": t["name"], "Вниз": t["low_desc"], "ΔNPV вниз": t["low_delta"],
                "Вверх": t["high_desc"], "ΔNPV вверх": t["high_delta"], "Размах": t["swing"],
                "Примечание": t["note"]} for t in res["tornado"]]).style.format(
                styler_fmt({"ΔNPV вниз": "signed", "ΔNPV вверх": "signed", "Размах": "num2"})),
                hide_index=True, width="stretch")
            if res["dead_levers"]:
                st.warning("Сценарные строки без зависимых ячеек (ни на что не влияют): " +
                           ", ".join(f"{d['name']} (`{d['select']}`)" for d in res["dead_levers"]))

# ---------------------------------------------------------------------------
# Монте-Карло
# ---------------------------------------------------------------------------
with t_mc:
    mcr = res.get("montecarlo") if res else None
    if not mcr:
        st.info("Монте-Карло появится после анализа модели, в которой есть сценарные рычаги "
                "или заданы ручные входы.")
    else:
        out = Path(res["out_dir"])
        import numpy as np
        with_err = st.checkbox("Добавить ошибку метамодели (остатки на отложенных прогонах)")
        vals = np.load(out / ("mc_npv_with_error.npy" if with_err else "mc_npv.npy"))
        s = mcr["stats_with_error"] if with_err else mcr["stats"]
        k = st.columns(5)
        k[0].metric("P5", charts.nb(s["p5"]))
        k[1].metric("P50", charts.nb(s["p50"]))
        k[2].metric("P95", charts.nb(s["p95"]))
        k[3].metric("Среднее", charts.nb(s["mean"]))
        k[4].metric("P(NPV < 0)", fmt_pct(s["prob_npv_neg"]))
        st.plotly_chart(charts.histogram_figure(vals, s, res["base"]["npv"], unit), key="mc_hist",
                        theme="streamlit", config={"displayModeBar": False})
        st.caption("Красная зона — NPV < 0, пунктир — P5/P50/P95, зелёная линия — база по полной модели.")
        st.plotly_chart(charts.cdf_figure(vals, s, res["base"]["npv"], unit), key="mc_cdf",
                        theme="streamlit", config={"displayModeBar": False})

        st.markdown("#### Откуда взяты диапазоны")
        rng = pd.DataFrame(mcr["ranges"])
        rng["Источник"] = [r["source"] + (f" — {r['source_detail']}" if r["source"] == "рыночные данные" else "")
                           for r in mcr["ranges"]]
        st.dataframe(pd.DataFrame({
            "Рычаг": rng["name"], "В Монте-Карло": rng["in_mc"].map({True: "да", False: "нет (слабое влияние)"}),
            "Мин": rng["lo"], "Наиболее вероятное": rng["peak"], "Макс": rng["hi"], "Источник": rng["Источник"]
        }).style.format(styler_fmt({"Мин": "g", "Наиболее вероятное": "g", "Макс": "g"})),
            hide_index=True, width="stretch")
        if mcr["market_applied"]:
            st.caption(f"Рыночные данные: {res['market_status']}.")
        elif res.get("use_market"):
            st.caption(f"Рыночная калибровка не применялась: {res['market_status']}.")

        st.markdown("#### Качество метамодели")
        q = mcr["metamodel"]
        k = st.columns(4)
        k[0].metric("R² на отложенных", fmt_num(q["r2"], 4))
        k[1].metric("Средняя ошибка", charts.nb(q["rmse"], "{:,.2f}"))
        k[2].metric("Макс. ошибка", charts.nb(q["max_err"], "{:,.2f}"))
        k[3].metric("Прогонов: обучение / проверка", f"{q['n_train']} / {q['n_test']}")
        test = pd.read_csv(out / "mc_test.csv", encoding="utf-8-sig")
        names = {r["id"]: r["name"] for r in mcr["ranges"]}
        st.plotly_chart(charts.parity_figure(test, names, unit), key="parity",
                        theme="streamlit", config={"displayModeBar": False})
        st.caption(f"Метамодель: {q['kind']}, вид выбран кросс-валидацией. Разыгрываются самые влиятельные "
                   "рычаги по торнадо; остальные — на уровне базы.")

# ---------------------------------------------------------------------------
# Отчёт
# ---------------------------------------------------------------------------
with t_rep:
    if not res:
        st.info("Отчёт появится после анализа.")
    else:
        out = Path(res["out_dir"])
        report = (out / "report.md").read_text(encoding="utf-8")
        cols = st.columns(3)
        cols[0].download_button("Скачать отчёт (.md)", report.encode("utf-8"),
                                f"report_{Path(model['file']).stem}.md", "text/markdown", width="stretch")
        audit_md = Path(res["audit"]["md"])
        if audit_md.exists():
            cols[1].download_button("Скачать отчёт аудита (.md)", audit_md.read_bytes(),
                                    f"audit_{Path(model['file']).stem}.md", "text/markdown", width="stretch")
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for f in sorted(out.glob("*")):
                if f.suffix in (".csv", ".md", ".png", ".json"):
                    z.write(f, f.name)
            if audit_md.exists():
                z.write(audit_md, "audit.md")
        cols[2].download_button("Скачать все результаты (ZIP)", buf.getvalue(),
                                f"results_{Path(model['file']).stem}.zip", "application/zip", width="stretch")
        st.markdown(report)
