"""
market_data.py — рыночные ряды для диапазонов Monte Carlo.

    Brent   — FRED, ряд DCOILBRENTEU (дневные цены, USD/bbl) -> среднее за месяц
    USD/KZT — Национальный банк РК, официальный курс на 1-е число месяца
              (запасной источник — Yahoo Finance, KZT=X, месячные значения)

Ряды кэшируются в data/market_data.csv. Без интернета всё работает из кэша.

Годовое изменение = изменение месячного значения за 12 месяцев (скользящее окно,
поэтому соседние наблюдения перекрываются). Из них берутся P10 / медиана / P90.

Запуск:
    python market_data.py            # из кэша; скачать, если кэша нет или он старше 7 дней
    python market_data.py --refresh  # скачать заново
    python market_data.py --offline  # только кэш, без сети
"""

import csv
import json
import re
import sys
import time
import urllib.request
from datetime import date, datetime, timedelta
from pathlib import Path

import numpy as np

HERE = Path(__file__).parent
CACHE = HERE / "data" / "market_data.csv"
META = HERE / "data" / "market_data_meta.json"
YEARS = 10
MAX_AGE_DAYS = 7
UA = {"User-Agent": "Mozilla/5.0 (market-data-fetcher)"}   # общий, без личных данных

SERIES = {
    "brent":  dict(title="Brent, USD/bbl", source="FRED DCOILBRENTEU (среднее за месяц)"),
    "usdkzt": dict(title="USD/KZT", source="Нацбанк РК, официальный курс на 1-е число"),
}


# ---------------------------------------------------------------------------
# Загрузка из сети
# ---------------------------------------------------------------------------
def _get(url, tries=2, timeout=20):
    err = None
    for i in range(tries):
        try:
            return urllib.request.urlopen(urllib.request.Request(url, headers=UA),
                                          timeout=timeout).read()
        except Exception as e:                    # noqa: BLE001 — повторяем любой сбой сети
            err = e
            time.sleep(1.5 * (i + 1))
    raise err


def _months(start, end):
    d = date(start.year, start.month, 1)
    while d <= end:
        yield d
        d = date(d.year + (d.month == 12), d.month % 12 + 1, 1)


def fetch_brent(start):
    text = _get("https://fred.stlouisfed.org/graph/fredgraph.csv?id=DCOILBRENTEU").decode()
    by_month = {}
    for line in text.strip().splitlines()[1:]:
        d, v = line.split(",")
        if v in ("", "."):                        # праздники в FRED помечены точкой
            continue
        dt = datetime.strptime(d, "%Y-%m-%d").date()
        if dt >= start:
            by_month.setdefault(date(dt.year, dt.month, 1), []).append(float(v))
    today = date.today()
    # текущий неполный месяц не берём
    return [(m, float(np.mean(v))) for m, v in sorted(by_month.items())
            if (m.year, m.month) != (today.year, today.month)]


def fetch_usdkzt_nbk(start, progress=None):
    out, months = [], list(_months(start, date.today()))
    for i, m in enumerate(months):
        xml = _get(f"https://nationalbank.kz/rss/get_rates.cfm?fdate={m:%d.%m.%Y}").decode("utf-8", "replace")
        hit = re.search(r"<title>USD</title>\s*<description>([\d.]+)</description>", xml)
        if hit:
            out.append((m, float(hit.group(1))))
        if progress:
            progress(i + 1, len(months))
        time.sleep(0.15)                          # вежливо к серверу Нацбанка
    return out


def fetch_usdkzt_yahoo(start):
    data = json.loads(_get("https://query1.finance.yahoo.com/v8/finance/chart/KZT=X"
                           f"?range={YEARS + 1}y&interval=1mo"))
    r = data["chart"]["result"][0]
    out = []
    for ts, v in zip(r["timestamp"], r["indicators"]["quote"][0]["close"]):
        dt = datetime.utcfromtimestamp(ts).date()
        if v is not None and dt >= start:
            out.append((date(dt.year, dt.month, 1), float(v)))
    return out


def download(progress=print):
    """Скачивает оба ряда (11 лет — чтобы было 10 лет годовых изменений) и пишет кэш."""
    start = date(date.today().year - YEARS - 1, date.today().month, 1)
    rows, sources = [], {}
    progress("Brent: FRED…")
    for d, v in fetch_brent(start):
        rows.append(("brent", d, v))
    sources["brent"] = SERIES["brent"]["source"]
    progress("USD/KZT: Нацбанк РК (около минуты)…")
    try:
        kzt = fetch_usdkzt_nbk(start)
        if len(kzt) < 12 * YEARS:
            raise ValueError(f"мало точек от Нацбанка: {len(kzt)}")
        sources["usdkzt"] = SERIES["usdkzt"]["source"]
    except Exception as e:                        # noqa: BLE001
        progress(f"Нацбанк недоступен ({type(e).__name__}), беру Yahoo Finance…")
        kzt = fetch_usdkzt_yahoo(start)
        sources["usdkzt"] = "Yahoo Finance KZT=X (месячные значения)"
    rows += [("usdkzt", d, v) for d, v in kzt]

    CACHE.parent.mkdir(exist_ok=True)
    with open(CACHE, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["series", "month", "value"])
        w.writerows((s, d.isoformat(), f"{v:.6g}") for s, d, v in rows)
    META.write_text(json.dumps({"downloaded_at": datetime.now().isoformat(timespec="seconds"),
                                "sources": sources}, ensure_ascii=False, indent=2), encoding="utf-8")
    return rows


# ---------------------------------------------------------------------------
# Работа с кэшем
# ---------------------------------------------------------------------------
def cache_age_days():
    if not META.exists():
        return None
    t = datetime.fromisoformat(json.loads(META.read_text(encoding="utf-8"))["downloaded_at"])
    return (datetime.now() - t).total_seconds() / 86400


def load(refresh=False, offline=False, progress=lambda *_: None):
    """
    Возвращает {"series": {name: [(date, value), ...]}, "meta": {...}, "status": str}.
    Порядок: свежий кэш -> скачать -> старый кэш (если сети нет) -> ошибка.
    """
    age = cache_age_days()
    status = "кэш"
    need_fetch = refresh or age is None or age > MAX_AGE_DAYS
    if need_fetch and not offline:
        try:
            download(progress)
            status = "скачано сейчас"
        except Exception as e:                    # noqa: BLE001
            if not CACHE.exists():
                raise RuntimeError(f"Нет сети и нет кэша рыночных данных: {e}") from e
            status = f"сеть недоступна ({type(e).__name__}) — использую кэш"
    if not CACHE.exists():
        raise RuntimeError("Нет кэша data/market_data.csv — запустите без --offline")

    series = {}
    with open(CACHE, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            series.setdefault(r["series"], []).append(
                (date.fromisoformat(r["month"]), float(r["value"])))
    meta = json.loads(META.read_text(encoding="utf-8")) if META.exists() else {}
    for s in series.values():
        s.sort()
    return {"series": series, "meta": meta, "status": status}


def annual_changes(points, years=YEARS):
    """Изменения за 12 месяцев (доли: 0.10 = +10%) за последние `years` лет."""
    vals = {d: v for d, v in points}
    last = max(vals)
    cutoff = date(last.year - years, last.month, 1)
    out = []
    for d, v in sorted(vals.items()):
        prev = date(d.year - 1, d.month, 1)
        if d > cutoff and prev in vals:
            out.append(v / vals[prev] - 1)
    return np.array(out)


def change_quantiles(data, name):
    """P10 / медиана / P90 годовых изменений ряда + описание источника."""
    pts = data["series"][name]
    ch = annual_changes(pts)
    p10, p50, p90 = np.percentile(ch, [10, 50, 90])
    return dict(series=name, title=SERIES[name]["title"],
                source=data["meta"].get("sources", {}).get(name, SERIES[name]["source"]),
                p10=float(p10), p50=float(p50), p90=float(p90), n=len(ch),
                start=pts[0][0].isoformat(), end=pts[-1][0].isoformat(),
                last_value=pts[-1][1])


def main():
    data = load(refresh="--refresh" in sys.argv, offline="--offline" in sys.argv, progress=print)
    age = cache_age_days()
    print(f"Статус: {data['status']}; кэш от {data['meta'].get('downloaded_at')} "
          f"({age:.1f} дн.)" if age is not None else "")
    for name in SERIES:
        q = change_quantiles(data, name)
        print(f"\n{q['title']} — {q['source']}")
        print(f"  месяцев: {len(data['series'][name])} ({q['start']} … {q['end']}), "
              f"последнее значение {q['last_value']:.2f}")
        print(f"  годовые изменения (n={q['n']}): P10 {q['p10']:+.1%}  "
              f"медиана {q['p50']:+.1%}  P90 {q['p90']:+.1%}")


if __name__ == "__main__":
    main()
