"""
charts.py — интерактивные графики Plotly для app.py (любая модель, единицы — параметром).

Фон, шрифты и сетку здесь НЕ задаём: их подставляет тема Streamlit
(st.plotly_chart(..., theme="streamlit")), поэтому графики сами
подстраиваются под светлую и тёмную тему. Цвет задаём только отметкам.
"""

import numpy as np
import plotly.graph_objects as go

from fmt import NA, as_number, fmt_g, fmt_pct

# Цвета отметок: читаются и на светлом, и на тёмном фоне
C_LOW = "#257de0"            # рычаг вниз / основная серия
C_HIGH = "#f47230"           # рычаг вверх
C_REF = "#8c8c8c"            # нейтральные линии (P5/P50/P95, диагональ)
C_BASE = "#00a888"           # линия базового варианта
C_NEG = "rgba(220, 60, 61, 0.14)"   # зона NPV < 0
C_NEG_LINE = "#dc3c3d"

MARGIN = dict(l=10, r=10, t=80, b=10)      # сверху место под заголовок и легенду


def nb(v, f="{:,.1f}"):
    """Число с узким пробелом-разделителем тысяч и настоящим минусом; не число -> «н/д»."""
    x = as_number(v)
    if x is None:
        return NA
    return f.format(x).replace(",", " ").replace("-", "−")


_nbsp = nb                                  # старое имя


def _u(unit):
    return f", {unit}" if unit else ""


# ---------------------------------------------------------------------------
# Торнадо (строки tornado.csv из pipeline)
# ---------------------------------------------------------------------------
def tornado_figure(rows, base_npv, unit=""):
    """
    rows — список словарей pipeline: id, name, low_desc, low_npv, low_delta, high_…, swing.
    customdata[0] — id рычага (по нему app.py понимает, какой столбец выбрали кликом).
    """
    rows = sorted(rows, key=lambda r: r["swing"])            # самый сильный — сверху
    fig = go.Figure()
    for side, name, color in (("low", "Рычаг вниз", C_LOW), ("high", "Рычаг вверх", C_HIGH)):
        delta = [r[f"{side}_delta"] for r in rows]
        custom = [[r["id"], r["name"], r[f"{side}_desc"], nb(r[f"{side}_npv"]),
                   nb(r[f"{side}_delta"], "{:+,.1f}")] for r in rows]
        fig.add_trace(go.Bar(
            name=name, orientation="h", y=[r["name"] for r in rows],
            x=[d if d is not None else None for d in delta],
            marker=dict(color=color, line=dict(width=0)), customdata=custom,
            text=["" if d is None else nb(d, "{:+,.0f}") for d in delta],
            textposition="outside", cliponaxis=False,
            hovertemplate=("<b>%{customdata[1]}</b><br>"
                           f"{name}: %{{customdata[2]}}<br>"
                           f"NPV: %{{customdata[3]}}{_u(unit)}<br>"
                           f"Изменение NPV: <b>%{{customdata[4]}}</b>{_u(unit)}<extra></extra>"),
        ))
    for r in rows:
        for side, shift in (("low", -0.2), ("high", 0.2)):
            if r[f"{side}_delta"] is None:
                fig.add_annotation(x=0, y=r["name"], yshift=shift * 40, xanchor="left",
                                   text=" н/д: модель не считает этот вариант", showarrow=False,
                                   font=dict(size=11), opacity=0.7)
    vals = [abs(r[k]) for r in rows for k in ("low_delta", "high_delta") if r[k] is not None]
    lim = (max(vals) if vals else 1) * 1.3 or 1
    fig.add_vline(x=0, line=dict(color=C_REF, width=1))
    fig.update_layout(
        barmode="group", bargap=0.35, bargroupgap=0.08, height=max(380, 46 * len(rows) + 140),
        margin=MARGIN, title=dict(text=f"Изменение NPV относительно базы ({nb(base_npv)}{_u(unit)})",
                                  font=dict(size=14)),
        legend=dict(orientation="h", yanchor="bottom", y=1.0, x=0, title=None),
        xaxis=dict(title=f"ΔNPV{_u(unit)}", range=[-lim, lim], zeroline=False),
        yaxis=dict(title=None, automargin=True), clickmode="event+select", dragmode=False,
    )
    return fig


def lever_details(lever, row, base):
    """Markdown с подробностями рычага для блока под торнадо."""
    if lever is None:          # ставка дисконтирования — не рычаг CHOOSE
        return (f"**Какие вводные менялись:** `{row.get('target')}` — ставка дисконтирования "
                f"заменялась значением шока (база {fmt_pct(base.get('wacc'), 2)}). "
                "Все остальные вводные — как в базовом варианте.")
    how = {"mult": "умножаются на коэффициент шока", "add": "к значениям прибавляется сдвиг",
           "set": "заменяются значением шока"}[lever["mode"]]
    src = ("ручной выбор, ±{:g}%".format(lever["manual_pct"]) if lever["kind"] == "manual"
           else "Down / Base / Up сценариев модели")
    parts = [f"**Какие вводные менялись:** `{lever['target']}` — {how}.",
             f"**Строка выбора сценария:** `{lever['select']}`" if lever["kind"] != "manual" else "",
             f"**Раздел:** {lever['section']}" if lever.get("section") else "",
             f"**Источник шока:** {src}. Зависимых формул: {lever['dependents']}.",
             "Все остальные вводные — как в базовом варианте."]
    v = lever.get("values") or {}
    if v:
        parts.insert(1, "**Значения в модели (среднее по годам):** Down {} · Base {} · Up {}".format(
            *(nb(v[k]["mean"], "{:,.4g}") for k in ("down", "base", "up"))))
    return "\n\n".join(p for p in parts if p)


# ---------------------------------------------------------------------------
# Monte Carlo: гистограмма и CDF
# ---------------------------------------------------------------------------
def _ref_lines(fig, s, base_npv):
    items = [(s["p5"], "P5", C_REF, "dash"), (s["p50"], "P50", C_REF, "dash"),
             (s["p95"], "P95", C_REF, "dash")]
    if base_npv is not None:
        items.append((base_npv, "База", C_BASE, "solid"))
    for x, lab, color, dash in items:
        fig.add_vline(x=x, line=dict(color=color, width=1.5, dash=dash))
        fig.add_annotation(x=x, y=1.0, yref="paper", yanchor="bottom", showarrow=False,
                           text=f"{lab}<br>{nb(x, '{:,.0f}')}", font=dict(size=11))


def _neg_zone(fig, xmin):
    fig.add_vrect(x0=min(xmin, 0), x1=0, fillcolor=C_NEG, line_width=0, layer="below")
    fig.add_vline(x=0, line=dict(color=C_NEG_LINE, width=1.5))


def histogram_figure(vals, s, base_npv=None, unit="", bins=60):
    counts, edges = np.histogram(vals, bins=bins)
    centers, width = (edges[:-1] + edges[1:]) / 2, edges[1] - edges[0]
    share = counts / counts.sum()
    # customdata — только строки: numpy всё равно приводит смешанный массив к строкам
    custom = np.column_stack([[nb(a, "{:,.1f}") for a in edges[:-1]],
                              [nb(b, "{:,.1f}") for b in edges[1:]], [f"{x:.1%}" for x in share]])
    fig = go.Figure(go.Bar(
        x=centers, y=counts, width=width * 0.92, marker=dict(color=C_LOW, line=dict(width=0)),
        customdata=custom, showlegend=False,
        hovertemplate=(f"NPV от %{{customdata[0]}} до %{{customdata[1]}}{_u(unit)}<br>"
                       "Розыгрышей: <b>%{y:,}</b> (%{customdata[2]})<extra></extra>")))
    _neg_zone(fig, edges[0])
    _ref_lines(fig, s, base_npv)
    fig.add_annotation(x=0, y=0.92, yref="paper", xanchor="right", showarrow=False,
                       text=f"NPV < 0: {fmt_pct(s['prob_npv_neg'], 0)} розыгрышей ", font=dict(size=12))
    fig.update_layout(height=420, margin=dict(l=10, r=10, t=60, b=10), bargap=0, separators=". ",
                      xaxis=dict(title=f"NPV{_u(unit)}"), yaxis=dict(title="Число розыгрышей"))
    return fig


def cdf_figure(vals, s, base_npv=None, unit="", max_points=600):
    v = np.sort(vals)
    p = np.arange(1, len(v) + 1) / len(v)
    if len(v) > max_points:                       # прореживаем для скорости, форма та же
        idx = np.unique(np.linspace(0, len(v) - 1, max_points).astype(int))
        v, p = v[idx], p[idx]
    fig = go.Figure(go.Scatter(
        x=v, y=p, mode="lines", line=dict(color=C_LOW, width=2), showlegend=False,
        customdata=[nb(x, "{:,.1f}") for x in v],
        hovertemplate="P(NPV < %{customdata}) = <b>%{y:.1%}</b><extra></extra>"))
    _neg_zone(fig, v[0])
    _ref_lines(fig, s, base_npv)
    fig.add_hline(y=s["prob_npv_neg"], line=dict(color=C_NEG_LINE, width=1, dash="dot"))
    fig.add_annotation(x=0, y=s["prob_npv_neg"], xanchor="right", yanchor="bottom", showarrow=False,
                       text=f"P(NPV < 0) = {fmt_pct(s['prob_npv_neg'])} ", font=dict(size=12))
    fig.update_layout(height=380, margin=dict(l=10, r=10, t=60, b=10), hovermode="x",
                      xaxis=dict(title=f"NPV{_u(unit)}"),
                      yaxis=dict(title="Накопленная вероятность", tickformat=".0%", range=[0, 1.02]))
    return fig


# ---------------------------------------------------------------------------
# Модель против метамодели (mc_test.csv)
# ---------------------------------------------------------------------------
def parity_figure(test_df, names, unit=""):
    y, p = test_df["npv_model"].to_numpy(), test_df["npv_metamodel"].to_numpy()
    lo, hi = min(y.min(), p.min()), max(y.max(), p.max())
    pad = (hi - lo) * 0.05 or 1
    lo, hi = lo - pad, hi + pad
    ids = [c for c in test_df.columns if c in names]
    inputs = ["<br>".join(f"{names[k]}: {fmt_g(test_df[k].iloc[i])}" for k in ids) for i in range(len(y))]
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=[lo, hi], y=[lo, hi], mode="lines", name="Полное совпадение",
                             line=dict(color=C_REF, width=1, dash="dash"), hoverinfo="skip"))
    fig.add_trace(go.Scatter(
        x=y, y=p, mode="markers", name="Отложенные прогоны",
        marker=dict(color=C_LOW, size=10, line=dict(width=1.5, color="rgba(255,255,255,0.8)")),
        customdata=np.column_stack([[nb(e, "{:+.2f}") for e in p - y], inputs]),
        hovertemplate=(f"NPV по модели: <b>%{{x:,.2f}}</b><br>NPV по метамодели: <b>%{{y:,.2f}}</b><br>"
                       f"Ошибка: %{{customdata[0]}}{_u(unit)}<br><br>%{{customdata[1]}}<extra></extra>")))
    fig.update_layout(
        height=460, margin=MARGIN, separators=". ",
        title=dict(text="Отложенные прогоны: точки на диагонали — полное совпадение", font=dict(size=14)),
        legend=dict(orientation="h", yanchor="bottom", y=1.0, x=0, title=None),
        xaxis=dict(title=f"NPV по модели (LibreOffice){_u(unit)}", range=[lo, hi]),
        yaxis=dict(title=f"NPV по метамодели{_u(unit)}", range=[lo, hi], scaleanchor="x", scaleratio=1))
    return fig
