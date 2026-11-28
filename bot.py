"""
bot.py — Telegram-бот: аудит и анализ рисков любой финансовой модели в Excel.

Пользователь присылает .xlsx -> бот проводит аудит (core.audit), считает сценарии, торнадо
и Монте-Карло по этой модели (pipeline.py) и присылает сводку, графики и отчёты .md.
Команды /scenarios /tornado /mc /whatif работают с последней моделью, присланной
этим пользователем.

Настройки в файле .env рядом со скриптом:
    TELEGRAM_TOKEN=123456:ABC...        # токен от @BotFather
    ALLOWED_USERS=111111111,222222222   # числовые Telegram ID через запятую

Запуск:
    .\\.venv\\Scripts\\python.exe bot.py
"""

import asyncio
import html
import json
import logging
import os
import re
import sys
import tempfile
import time
from functools import wraps
from pathlib import Path

import numpy as np
from dotenv import load_dotenv
from telegram import BotCommand, Update
from telegram.constants import ParseMode
from telegram.ext import Application, CommandHandler, ContextTypes, MessageHandler, filters

from fmt import NA, as_number, fmt_num, fmt_pct

HERE = Path(__file__).parent
LAST_FILE = HERE / "runs" / "bot_last.json"        # user_id -> папка результатов последней модели


# ---------------------------------------------------------------------------
# Настройки и логирование (токен никогда не попадает в лог)
# ---------------------------------------------------------------------------
load_dotenv(HERE / ".env")
TOKEN = (os.getenv("TELEGRAM_TOKEN") or "").strip()


def parse_allowed(raw):
    """'111, 222;333' -> {111, 222, 333}. Некорректные куски пропускаем."""
    ids = set()
    for part in re.split(r"[,\s;]+", raw or ""):
        if part.strip().lstrip("-").isdigit():
            ids.add(int(part))
    return ids


ALLOWED = parse_allowed(os.getenv("ALLOWED_USERS"))


class RedactToken(logging.Filter):
    """
    Подстраховка: если токен окажется в тексте лога — заменяем на ***.
    Чистим и сообщение, и traceback (исключения сетевых библиотек
    могут содержать URL запроса вместе с токеном).
    """
    def filter(self, record):
        if not TOKEN:
            return True
        msg = record.getMessage()
        if TOKEN in msg:
            record.msg, record.args = msg.replace(TOKEN, "***"), None
        if record.exc_info:
            text = record.exc_text or logging.Formatter().formatException(record.exc_info)
            record.exc_text = text.replace(TOKEN, "***")
        if record.stack_info:
            record.stack_info = record.stack_info.replace(TOKEN, "***")
        return True


logging.basicConfig(format="%(asctime)s %(levelname)s %(name)s: %(message)s", level=logging.INFO)
for h in logging.getLogger().handlers:
    h.addFilter(RedactToken())
# httpx пишет URL запросов, а в URL Telegram API есть токен — глушим эти сообщения
logging.getLogger("httpx").setLevel(logging.WARNING)
log = logging.getLogger("model_auditor_bot")


# ---------------------------------------------------------------------------
# Последняя модель пользователя
# ---------------------------------------------------------------------------
class NoModel(Exception):
    """Пользователь ещё не присылал модель."""


def nb(v, f="{:,.1f}"):
    """Число: пробел — разделитель тысяч, настоящий минус; не число (None, NaN, текст) -> «н/д»."""
    x = as_number(v)
    if x is None:
        return NA
    return f.format(x).replace(",", " ").replace("-", "−")


def remember(user_id, out_dir):
    data = json.loads(LAST_FILE.read_text(encoding="utf-8")) if LAST_FILE.exists() else {}
    data[str(user_id)] = str(out_dir)
    LAST_FILE.parent.mkdir(parents=True, exist_ok=True)
    LAST_FILE.write_text(json.dumps(data), encoding="utf-8")


def last_result(user_id):
    data = json.loads(LAST_FILE.read_text(encoding="utf-8")) if LAST_FILE.exists() else {}
    out = data.get(str(user_id))
    if not out or not (Path(out) / "result.json").exists():
        raise NoModel()
    return json.loads((Path(out) / "result.json").read_text(encoding="utf-8"))


def unit_of(res):
    u = (res.get("model") or {}).get("currency")
    return f" {html.escape(u)}" if u else ""


# ---------------------------------------------------------------------------
# Тексты ответов (чистые функции — их легко проверить без Telegram)
# ---------------------------------------------------------------------------
GREETING = "Пришлите финансовую модель .xlsx — я проведу аудит и оценю риски."

HELP = f"""<b>{GREETING}</b>

Что я делаю с файлом:
1) аудит: структура, арифметика, финансовая логика, реакция на изменения входов;
2) нахожу сценарные рычаги и считаю сценарии и торнадо (пересчёт копии в LibreOffice);
3) Монте-Карло на метамодели: P5 / P50 / P95 и вероятность NPV &lt; 0;
4) присылаю сводку, графики и отчёты .md. Исходный файл не меняется.

Команды (по последней присланной модели):
/scenarios — сценарии: NPV, IRR, окупаемость
/tornado — главные рычаги риска (график + топ-3)
/mc — Монте-Карло: P5 / P50 / P95, P(NPV&lt;0)
/whatif — «что если» по метамодели, например <code>/whatif 1=-10 2=+20</code>
/help — эта справка"""


def scenarios_text(res):
    if not res.get("scenarios"):
        return "Сценарии не посчитаны: " + "; ".join(res.get("limits") or ["нет ячейки NPV"])
    lines = [f"{'Сценарий':<12}{'NPV':>9}{'IRR':>8}{'Окуп.':>7}{'Диск.':>7}"]
    for s in res["scenarios"]:
        lines.append(f"{str(s['scenario'])[:11]:<12}{fmt_num(s['npv']):>9}{fmt_pct(s['irr']):>8}"
                     f"{fmt_num(s['payback_years']):>7}{fmt_num(s['disc_payback_years']):>7}")
    out = [f"<b>Сценарии: {html.escape(res['model']['project'])}</b> (NPV{unit_of(res)}, окупаемость — лет)",
           f"<pre>{html.escape(chr(10).join(lines))}</pre>"]
    if res["base"] and as_number(res["base"].get("wacc")) is not None:
        out.append(f"Ставка дисконтирования: {fmt_pct(res['base']['wacc'], 2)}.")
    out.append("«н/д» в окупаемости — проект не окупается за горизонт модели "
               "(или значение в модели не число).")
    for n in res.get("value_notes") or []:
        out.append(f"ℹ️ {html.escape(n)}")
    return "\n".join(out)


def tornado_text(res):
    if not res.get("tornado"):
        return "Торнадо не построено: " + "; ".join(res.get("limits") or ["нет рычагов"])
    out = [f"<b>Топ-3 риска</b> (NPV базы = {nb(res['base']['npv'])}{unit_of(res)})"]
    for i, t in enumerate(res["tornado"][:3], 1):
        out.append(f"{i}. <b>{html.escape(t['name'])}</b>: {html.escape(t['low_desc'])} → "
                   f"{nb(t['low_delta'], '{:+,.1f}')}, {html.escape(t['high_desc'])} → "
                   f"{nb(t['high_delta'], '{:+,.1f}')}")
    if res.get("dead_levers"):
        out.append("Без влияния: " + ", ".join(html.escape(d["name"]) for d in res["dead_levers"]))
    return "\n".join(out)


def mc_text(res):
    m = res.get("montecarlo")
    if not m:
        return "Монте-Карло не построен: " + "; ".join(res.get("limits") or ["нет рычагов"])
    s, q = m["stats"], m["metamodel"]
    txt = (f"<b>Монте-Карло</b> ({m['n_mc']:,} розыгрышей)\n".replace(",", " ") +
           f"P5 = {nb(s['p5'])} · P50 = {nb(s['p50'])} · P95 = {nb(s['p95'])}{unit_of(res)}\n"
           f"<b>P(NPV &lt; 0) = {fmt_pct(s['prob_npv_neg'])}</b>\n"
           f"Метамодель: R² {fmt_num(q['r2'], 3)}, ошибка ≈ ±{nb(q['rmse'], '{:,.2f}')}.")
    if m.get("market_applied"):
        mk = [r["name"] for r in m["ranges"] if r["source"] == "рыночные данные"]
        txt += "\nДиапазоны по рыночным данным: " + ", ".join(html.escape(x) for x in mk) + "; остальные — Down/Up модели."
    else:
        txt += "\nДиапазоны: Down/Base/Up из модели" + (" и ручные ±%" if res.get("manual_count") else "") + "."
    return txt


def summary_text(res):
    md = res["model"]
    head = [f"<b>{html.escape(md['project'])}</b> · {html.escape(res['model_name'])}",
            f"Листов {md['sheets']}" + (f", период {md['period'][0]}–{md['period'][1]}" if md["period"] else "")
            + (f", сценарии: {html.escape(', '.join(map(str, md['scenarios'])))}" if md["scenarios"] else "")
            + f", рычагов {md['levers_used']}"]
    if res.get("base"):
        b = res["base"]
        head.append(f"NPV базы: <b>{nb(b.get('npv'))}</b>{unit_of(res)} · IRR {fmt_pct(b.get('irr'))}")
    parts = ["\n".join(head)]
    if res.get("value_notes"):
        parts.append("\n".join(f"ℹ️ {html.escape(n)}" for n in res["value_notes"]))
    if res.get("montecarlo"):
        s = res["montecarlo"]["stats"]
        parts.append(f"<b>P(NPV &lt; 0) = {fmt_pct(s['prob_npv_neg'])}</b> · P5 {nb(s['p5'])} · "
                     f"P50 {nb(s['p50'])} · P95 {nb(s['p95'])}")
    if res.get("tornado"):
        parts.append(tornado_text(res))
    if res.get("limits"):
        parts.append("Ограничения:\n" + "\n".join(f"• {html.escape(x)}" for x in res["limits"]))
    return "\n\n".join(parts)


# --- /whatif по метамодели последней модели ---------------------------------
class WhatIfError(ValueError):
    pass


def load_mm(res):
    f = Path(res["out_dir"]) / "mm.json"
    if not f.exists():
        raise WhatIfError("Для этой модели нет метамодели (Монте-Карло не построен) — «что если» недоступно.")
    return json.loads(f.read_text(encoding="utf-8"))


def whatif_list(mm):
    out = ["Рычаги метамодели (номер=изменение):"]
    for i, r in enumerate(mm["ranges"], 1):
        if r["mode"] == "mult":
            rng = f"{(r['lo'] - 1):+.0%}…{(r['hi'] - 1):+.0%}"
            unit = "в %"
        else:
            rng = f"{r['lo'] - r['neutral']:+g}…{r['hi'] - r['neutral']:+g}"
            unit = "сдвиг"
        # минус — только в числах, не в названии ("Operating-cost multiplier")
        out.append(f"{i}. {html.escape(r['name'])} — {unit}, обучено {rng.replace('-', '−')}")
    out.append("\nПример: <code>/whatif 1=-10 2=+20</code>")
    return "\n".join(out)


def parse_whatif(args, mm):
    changes = {}
    for token in args:
        m = re.fullmatch(r"\s*(\d+)\s*[=:]\s*([+\-−]?\d+(?:[.,]\d+)?)\s*%?\s*", token)
        if not m:
            raise WhatIfError(f"Не понял «{token}». Формат: номер=число, например 1=-10")
        i, v = int(m.group(1)), float(m.group(2).replace("−", "-").replace(",", "."))
        if not 1 <= i <= len(mm["ranges"]):
            raise WhatIfError(f"Нет рычага №{i}. Список: /whatif без параметров")
        if i in changes:
            raise WhatIfError(f"Рычаг №{i} указан дважды")
        r = mm["ranges"][i - 1]
        if r["mode"] == "mult" and v <= -100:
            raise WhatIfError(f"{r['name']}: изменение {v:g}% невозможно (значение станет ≤ 0)")
        changes[i] = v
    return changes


def whatif_eval(mm, changes):
    import montecarlo as mc
    x, warns = [], []
    for i, r in enumerate(mm["ranges"], 1):
        if i in changes:
            v = 1 + changes[i] / 100 if r["mode"] == "mult" else r["neutral"] + changes[i]
        else:
            v = r["neutral"]
        if not (r["lo"] - 1e-9 <= v <= r["hi"] + 1e-9):
            warns.append(f"{r['name']}: значение вне обученного диапазона — метамодель экстраполирует, "
                         "результат ненадёжен.")
        x.append(v)
    mmd = dict(kind=mm["kind"], coef=np.array(mm["coef"]))
    return float(mc.predict(mmd, np.array([x], dtype=float), mm["ranges"])[0]), warns


def whatif_text(res, args):
    mm = load_mm(res)
    if not args:
        return whatif_list(mm)
    changes = parse_whatif(args, mm)
    npv, warns = whatif_eval(mm, changes)
    base = res["base"]["npv"]
    desc = ", ".join(f"{mm['ranges'][i - 1]['name']} {v:+g}{'%' if mm['ranges'][i - 1]['mode'] == 'mult' else ''}"
                     for i, v in changes.items()).replace("-", "−")
    out = [f"<b>Что если:</b> {html.escape(desc)}",
           f"NPV ≈ <b>{nb(npv)}</b>{unit_of(res)} (база {nb(base)}, изменение {nb(npv - base, '{:+,.1f}')})",
           f"Расчёт по метамодели: точность ≈ ±{nb(mm['rmse'], '{:,.2f}')}; остальные входы — как в базе."]
    out += [f"⚠️ {html.escape(w)}" for w in warns]
    return "\n".join(out)


# ---------------------------------------------------------------------------
# Обработчики Telegram
# ---------------------------------------------------------------------------
def restricted(handler):
    """Пускает только пользователей из ALLOWED_USERS, остальным — «нет доступа»."""
    @wraps(handler)
    async def wrapper(update: Update, context: ContextTypes.DEFAULT_TYPE):
        user = update.effective_user
        if user is None or user.id not in ALLOWED:
            log.warning("Отказ в доступе: user_id=%s", user.id if user else None)
            if update.effective_message:
                await update.effective_message.reply_text("нет доступа")
            return
        try:
            return await handler(update, context)
        except NoModel:
            await update.effective_message.reply_text(GREETING)
        except WhatIfError as e:
            await update.effective_message.reply_text(str(e), parse_mode=ParseMode.HTML)
    return wrapper


async def send_png(msg, path, caption):
    if Path(path).exists():
        with open(path, "rb") as f:
            await msg.reply_photo(f, caption=caption[:1000], parse_mode=ParseMode.HTML)
    else:
        await msg.reply_text(caption, parse_mode=ParseMode.HTML)


@restricted
async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text(HELP, parse_mode=ParseMode.HTML)


@restricted
async def cmd_scenarios(update: Update, context: ContextTypes.DEFAULT_TYPE):
    res = last_result(update.effective_user.id)
    await update.effective_message.reply_text(scenarios_text(res), parse_mode=ParseMode.HTML)


@restricted
async def cmd_tornado(update: Update, context: ContextTypes.DEFAULT_TYPE):
    res = last_result(update.effective_user.id)
    await send_png(update.effective_message, Path(res["out_dir"]) / "tornado.png", tornado_text(res))


@restricted
async def cmd_mc(update: Update, context: ContextTypes.DEFAULT_TYPE):
    res = last_result(update.effective_user.id)
    await send_png(update.effective_message, Path(res["out_dir"]) / "npv_hist.png", mc_text(res))


@restricted
async def cmd_whatif(update: Update, context: ContextTypes.DEFAULT_TYPE):
    res = last_result(update.effective_user.id)
    await update.effective_message.reply_text(whatif_text(res, context.args), parse_mode=ParseMode.HTML)


# --- Присланная модель: аудит -> pipeline (quick) -> сводка, графики, отчёты -------------
MAX_XLSX_MB = 20                                  # лимит скачивания файлов для ботов Telegram
ANALYSIS_LOCK = asyncio.Lock()                    # LibreOffice один — анализы по очереди


async def _safe_edit(message, text):
    try:
        await message.edit_text(text)
    except Exception:                             # noqa: BLE001 — «not modified» и т.п.
        pass


@restricted
async def on_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    import pipeline
    from core.audit import to_telegram

    msg = update.effective_message
    doc = msg.document
    if not doc.file_name or not doc.file_name.lower().endswith(".xlsx"):
        await msg.reply_text("Пришлите финансовую модель в формате .xlsx.")
        return
    if (doc.file_size or 0) > MAX_XLSX_MB * 1024 * 1024:
        await msg.reply_text(f"Файл больше {MAX_XLSX_MB} МБ — Telegram не даст боту его скачать.")
        return
    if ANALYSIS_LOCK.locked():
        await msg.reply_text("Сейчас идёт анализ другой модели — ваш файл встанет в очередь.")

    async with ANALYSIS_LOCK:
        status = await msg.reply_text(f"Файл «{doc.file_name}» получен. Аудит модели (около минуты)…")
        loop = asyncio.get_running_loop()
        last = {"t": 0.0, "text": ""}

        def progress(frac, text):                          # вызывается из рабочего потока
            now = time.time()
            line = f"«{doc.file_name}»: {frac:.0%} — {text}"
            if now - last["t"] < 8 or line == last["text"]:
                return
            last.update(t=now, text=line)
            asyncio.run_coroutine_threadsafe(_safe_edit(status, line), loop)

        with tempfile.TemporaryDirectory(prefix="fma_tg_") as tmp:
            path = Path(tmp) / Path(doc.file_name).name
            await (await doc.get_file()).download_to_drive(path)
            try:
                # 1. аудит — первым
                rep = await asyncio.to_thread(pipeline.audit_cached, path, True)
                await msg.reply_text(to_telegram(rep))
                if rep.get("notes"):
                    await msg.reply_text("ℹ️ " + "\n".join(rep["notes"]))
                # 2. сценарии / торнадо / Монте-Карло по этой модели
                await _safe_edit(status, f"«{doc.file_name}»: аудит готов, считаю сценарии, "
                                         "торнадо и Монте-Карло (2–4 минуты)…")
                res = await asyncio.to_thread(pipeline.run, path, "quick", progress)
            except Exception as e:                             # noqa: BLE001
                log.exception("Анализ загруженной модели не удался")
                await _safe_edit(status, f"«{doc.file_name}»: анализ не удался.")
                await msg.reply_text(f"Не удалось проанализировать модель: {str(e)[:500]}")
                return
        remember(update.effective_user.id, res["out_dir"])
        out = Path(res["out_dir"])
        await _safe_edit(status, f"«{doc.file_name}»: готово — " +
                         ("этот файл уже анализировался, результат из кэша." if res.get("from_cache")
                          else f"расчёт занял {res['timings'].get('total', 0):.0f} с."))
        await msg.reply_text(summary_text(res), parse_mode=ParseMode.HTML)
        for name, cap in (("tornado.png", "Торнадо: изменение NPV по рычагам"),
                          ("npv_hist.png", "Монте-Карло: распределение NPV")):
            if (out / name).exists():
                with open(out / name, "rb") as f:
                    await msg.reply_photo(f, caption=cap)
        # 3. полный отчёт аудита и отчёт анализа — файлами .md
        stem = Path(doc.file_name).stem
        for src, fname, cap in ((Path(res["audit"]["md"]), f"audit_{stem}.md", "Полный отчёт аудита"),
                                (out / "report.md", f"report_{stem}.md", "Отчёт: аудит, сценарии, риски")):
            if src.exists():
                with open(src, "rb") as f:
                    await msg.reply_document(f, filename=fname, caption=cap)
        if res.get("montecarlo"):
            await msg.reply_text("Дальше можно: /tornado, /mc, /scenarios или /whatif (список рычагов).")


@restricted
async def cmd_unknown(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text(GREETING + "\nСписок команд: /help")


async def on_error(update: object, context: ContextTypes.DEFAULT_TYPE):
    """Любая непойманная ошибка: пишем в лог, пользователю — короткое сообщение, бот живёт дальше."""
    log.error("Ошибка при обработке обновления", exc_info=context.error)
    message = getattr(update, "effective_message", None)
    if message:
        try:
            await message.reply_text("Что-то пошло не так при обработке запроса. Попробуйте ещё раз или /help.")
        except Exception:                                   # noqa: BLE001
            log.exception("Не удалось отправить сообщение об ошибке")


async def post_init(app: Application):
    await app.bot.set_my_commands([
        BotCommand("help", "Что умеет бот"),
        BotCommand("scenarios", "Сценарии последней модели"),
        BotCommand("tornado", "Главные рычаги риска"),
        BotCommand("mc", "Монте-Карло: P5/P50/P95, P(NPV<0)"),
        BotCommand("whatif", "Что если: /whatif 1=-10 2=+20"),
    ])
    me = await app.bot.get_me()
    log.info("Бот @%s запущен. Разрешённых пользователей: %d", me.username, len(ALLOWED))


def build_app():
    app = Application.builder().token(TOKEN).post_init(post_init).build()
    app.add_handler(CommandHandler(["start", "help"], cmd_help))
    app.add_handler(CommandHandler("scenarios", cmd_scenarios))
    app.add_handler(CommandHandler("tornado", cmd_tornado))
    app.add_handler(CommandHandler("mc", cmd_mc))
    app.add_handler(CommandHandler("whatif", cmd_whatif))
    app.add_handler(MessageHandler(filters.Document.ALL, on_document))
    app.add_handler(MessageHandler(filters.COMMAND | filters.TEXT, cmd_unknown))
    app.add_error_handler(on_error)
    return app


def main():
    if not TOKEN:
        sys.exit("Нет TELEGRAM_TOKEN в .env — создайте бота у @BotFather и добавьте токен.")
    if not ALLOWED:
        log.warning("ALLOWED_USERS пуст: бот будет отвечать «нет доступа» всем.")
    build_app().run_polling(allowed_updates=Update.ALL_TYPES, drop_pending_updates=True)


if __name__ == "__main__":
    main()
