#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Telegram-бот для закупки: кремниевые пластины и корпуса для сборки.

Поиск:
  • Пластины: материал → диаметр → толщина → отчёт с рекомендацией.
  • Корпуса:  материал → форм-фактор → число выводов → отчёт с рекомендацией.
Мониторинг изменений каталогов (EL-CAT, Atomfair) с уведомлениями.

Команды: /search, /packages, /check, /status, /list, /help, /start
Данные: data.json (пластины), packages.json (корпуса).
"""
import json, os, re, sys, time, html, threading, urllib.request, urllib.parse, hashlib, datetime
import smtplib, imaplib
from email.message import EmailMessage
from email import message_from_bytes, message_from_string
from email.utils import make_msgid
import requisition
import kp_replies_doc
import subprocess
import docx_log

# Корень проекта (папка над bot/)
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DATA_DIR = os.path.join(BASE, "data")
STATE_DIR = os.path.join(BASE, "state")
TEMPLATES_DIR = os.path.join(BASE, "templates")
REPORTS_DIR = os.path.join(BASE, "reports")
LOGS_DIR = os.path.join(BASE, "logs")
DB_DIR = os.path.join(BASE, "db")
REPLIES_DIR = os.path.join(BASE, "Ответы поставщиков")

for _d in (DATA_DIR, STATE_DIR, REPORTS_DIR, LOGS_DIR, REPLIES_DIR):
    try:
        os.makedirs(_d, exist_ok=True)
    except Exception:
        pass

CONFIG_PATH = os.path.join(BASE, "config.json")
SNAPSHOT_PATH = os.path.join(DATA_DIR, "snapshot.json")
DATA_PATH = os.path.join(DATA_DIR, "data.json")
PKG_PATH = os.path.join(DATA_DIR, "packages.json")
CHEM_PATH = os.path.join(DATA_DIR, "chemicals.json")
TRANS_PATH = os.path.join(DATA_DIR, "transistors.json")
AUDIT_PATH = os.path.join(DATA_DIR, "audit_checkpoint.json")
CHANGES_LOG_PATH = os.path.join(DATA_DIR, "supplier_changes.json")
JOURNAL_PATH = os.path.join(REPORTS_DIR, "Журнал_изменений_поставщиков.docx")
USERS_PATH = os.path.join(STATE_DIR, "known_users.json")
SESSIONS_PATH = os.path.join(STATE_DIR, "sessions.json")
KP_SEL_PATH = os.path.join(STATE_DIR, "kp_selection.json")
REQ_CTX_PATH = os.path.join(STATE_DIR, "req_context.json")
LASTREQ_PATH = os.path.join(STATE_DIR, "last_requisition.json")
REPORT_CTX_PATH = os.path.join(STATE_DIR, "last_report_ctx.json")
LOG_PATH = os.path.join(LOGS_DIR, "wafer_bot.log")

UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36"
PROXY = None


def _cfg():
    """Чтение config.json (при отсутствии — пустой словарь)."""
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:
        return {}


_CFG0 = _cfg()

# Реквизиты для писем КП: берутся из config.json, значения ниже — только запасные
COMPANY_NAME = _CFG0.get("company_name") or "Ваша компания"
COMPANY_EMAIL = _CFG0.get("company_email") or ""
COMPANY_PHONE = _CFG0.get("company_phone") or ""     # пусто — строка с телефоном не выводится
COMPANY_SIGN = _CFG0.get("company_sign") or ""
KP_REPLY_DAYS = int(_CFG0.get("kp_reply_days") or 5)      # срок ответа на запрос КП, календарных дней
KP_REPLY_POLL_SEC = int(_CFG0.get("kp_reply_poll_sec") or 30)   # как часто проверять ответы в почте
DEFAULT_KP_RECIPIENT = _CFG0.get("kp_recipient") or ""
SESSION_SECONDS = int(_CFG0.get("session_seconds") or 3600)     # 1 час до автосворачивания меню
OWNER_EMAIL = _CFG0.get("owner_email") or ""          # копия КП себе
KP_MAIL_TO = _CFG0.get("kp_mail_to") or COMPANY_EMAIL  # адрес приёма запросов КП из бота
GMAIL_SCRIPT = _CFG0.get("gmail_script") or os.environ.get("GMAIL_SCRIPT") or ""

TEMPLATE_REQUEST = os.path.join(TEMPLATES_DIR, "Шаблон_заявка_на_закупку.docx")
OUTGOING_KP_DIR = os.path.join(REPORTS_DIR, "Исходящие_КП")

SMTP_TXT_PATH = os.path.join(BASE, "smtp.txt")


def _guess_smtp_host(addr):
    """SMTP-сервер по домену почты."""
    dom = (addr or "").split("@")[-1].lower().strip()
    table = {
        "gmail.com": "smtp.gmail.com", "googlemail.com": "smtp.gmail.com",
        "mail.ru": "smtp.mail.ru", "bk.ru": "smtp.mail.ru",
        "inbox.ru": "smtp.mail.ru", "list.ru": "smtp.mail.ru",
        "yandex.ru": "smtp.yandex.ru", "ya.ru": "smtp.yandex.ru", "yandex.com": "smtp.yandex.ru",
        "outlook.com": "smtp.office365.com", "hotmail.com": "smtp.office365.com",
        "live.com": "smtp.office365.com",
        "rambler.ru": "smtp.rambler.ru",
    }
    return table.get(dom) or ("smtp." + dom if dom else "")


def _guess_smtp_port(host):
    return 587 if host == "smtp.office365.com" else 465


def _smtp_password(cfg):
    """Пароль приложения: из config.json, иначе из файла smtp.txt в корне проекта."""
    pwd = (cfg.get("smtp_password") or "").strip()
    if not pwd and os.path.exists(SMTP_TXT_PATH):
        try:
            raw = open(SMTP_TXT_PATH, encoding="utf-8").read().strip()
            if raw.startswith("{"):
                pwd = (json.loads(raw).get("password") or "").strip()
            elif raw:
                pwd = raw.splitlines()[0].strip()
        except Exception:
            pwd = ""
    return pwd


def _smtp_settings():
    """Настройки отправки через SMTP своего ящика или None, если почта не привязана."""
    c = _cfg()
    user = (c.get("company_email") or c.get("smtp_user") or "").strip()
    pwd = _smtp_password(c)
    if not user or not pwd:
        return None
    host = (c.get("smtp_host") or "").strip() or _guess_smtp_host(user)
    try:
        port = int(c.get("smtp_port") or _guess_smtp_port(host) or 465)
    except Exception:
        port = 465
    return {"host": host, "port": port, "user": user, "pwd": pwd}


def _smtp_connect(host, port, user, pwd, timeout=25):
    if int(port) == 465:
        srv = smtplib.SMTP_SSL(host, int(port), timeout=timeout)
    else:
        srv = smtplib.SMTP(host, int(port), timeout=timeout)
        try:
            srv.starttls()
        except Exception:
            pass
    srv.login(user, pwd)
    return srv


def _send_smtp(st, to, subject, body, cc=None):
    try:
        msg = EmailMessage()
        msg["From"] = st["user"]
        msg["To"] = to
        if cc:
            msg["Cc"] = cc
        msg["Subject"] = subject
        mid = make_msgid(domain=(st["user"].split("@")[-1] or "localhost"))
        msg["Message-ID"] = mid
        msg.set_content(body or "")
        srv = _smtp_connect(st["host"], st["port"], st["user"], st["pwd"], timeout=40)
        try:
            srv.send_message(msg)
        finally:
            try:
                srv.quit()
            except Exception:
                pass
        return True, json.dumps({"threadId": mid, "messageId": mid})
    except Exception as e:
        return False, str(e)


def _imap_host(smtp_host):
    h = (smtp_host or "").strip().lower()
    table = {"smtp.gmail.com": "imap.gmail.com", "smtp.mail.ru": "imap.mail.ru",
             "smtp.yandex.ru": "imap.yandex.ru", "smtp.office365.com": "outlook.office365.com",
             "smtp.rambler.ru": "imap.rambler.ru"}
    if h in table:
        return table[h]
    return "imap." + h[5:] if h.startswith("smtp.") else h


def _reload_mail_globals():
    """Перечитывает почтовые настройки из config.json (после смены почты в боте)."""
    global COMPANY_NAME, COMPANY_EMAIL, COMPANY_PHONE, COMPANY_SIGN
    global OWNER_EMAIL, KP_MAIL_TO, KP_REPLY_DAYS, GMAIL_SCRIPT
    c = _cfg()
    COMPANY_NAME = c.get("company_name") or COMPANY_NAME
    COMPANY_EMAIL = (c.get("company_email") or "").strip()
    COMPANY_PHONE = c.get("company_phone") or ""
    COMPANY_SIGN = c.get("company_sign") or ""
    OWNER_EMAIL = (c.get("owner_email") or "").strip()
    KP_MAIL_TO = (c.get("kp_mail_to") or "").strip()
    try:
        KP_REPLY_DAYS = int(c.get("kp_reply_days") or KP_REPLY_DAYS)
    except Exception:
        pass
    GMAIL_SCRIPT = c.get("gmail_script") or os.environ.get("GMAIL_SCRIPT") or ""
    return c


def company_email():
    return (_cfg().get("company_email") or "").strip()


def log(msg):
    line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    try:
        print(line, flush=True)
    except Exception:
        pass          # при работе без консоли (автозапуск) stdout может отсутствовать
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def build_opener():
    if PROXY:
        return urllib.request.build_opener(
            urllib.request.ProxyHandler({"http": PROXY, "https": PROXY}))
    return urllib.request.build_opener()


def fetch(url, timeout=30):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept-Language": "en"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read().decode("utf-8", "ignore")


def strip_tags(s):
    s = re.sub(r"<[^>]+>", "", s)
    return html.unescape(s).strip()


def load_json(path, default):
    if os.path.exists(path):
        try:
            return json.load(open(path, encoding="utf-8"))
        except Exception:
            return default
    return default


def save_json(path, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def esc(s):
    """экранирование под Markdown."""
    return str(s).replace("_", "\\_").replace("*", "\\*").replace("[", "\\[").replace("`", "\\`")


# ==================== ДАННЫЕ ДЛЯ ПОИСКА ====================
def load_data():
    return load_json(DATA_PATH, [])


def load_packages():
    return load_json(PKG_PATH, [])


def parse_price(p):
    if not p:
        return None
    nums = [float(x) for x in re.findall(r'\d+(?:\.\d+)?', str(p).replace(',', ''))]
    nums = [n for n in nums if n > 0]
    return min(nums) if nums else None


def lead_score(text):
    t = (text or "").lower()
    if any(k in t for k in ["1–3", "1-3", "на след", "след. день"]):
        return 1.0
    if any(k in t for k in ["1–2", "1-2", "2–3", "2-3"]):
        return 0.8
    if "коротк" in t:
        return 0.85
    if "дн" in t:
        return 0.65
    if "нед" in t:
        return 0.35
    return 0.4


def quality_score(records):
    if not records:
        return 0.0
    prime = sum(1 for r in records if "prime" in ((r.get("purity") or "") + (r.get("note") or "")).lower())
    fz = any("fz" in ((r.get("purity") or "") + (r.get("note") or "")).lower() for r in records)
    return min(1.0, prime / len(records)) * 0.7 + (0.3 if fz else 0)


COND_LABELS = {
    "p": "P-type (Boron, B)",
    "n": "N-type (Phosphorus, P)",
    "i": "Intrinsic (нелегированный)",
}


def _cond_code(text):
    t = (text or "").lower()
    if t.startswith("p") or "p-type" in t:
        return "p"
    if t.startswith("n") or "n-type" in t:
        return "n"
    if "intrinsic" in t or "undoped" in t:
        return "i"
    return ""


def search_plates(diameter, thickness, cond=None):
    """cond: None (любой) | 'p' | 'n' | 'i'."""
    out = []
    for r in load_data():
        if abs(round(r.get("diam", 0)) - diameter) > 0.01:
            continue
        if thickness is not None and abs(float(r.get("thk", 0)) - thickness) > 0.02:
            continue
        if cond and _cond_code(r.get("cond", "")) != cond:
            continue
        out.append(r)
    return out


def package_forms():
    return sorted({r["form"] for r in load_packages() if r.get("form")})


def package_pins(form):
    return sorted({int(r["leads"]) for r in load_packages()
                   if r.get("form") == form and r.get("leads") not in (None, "")})


def search_packages(form, pin=None):
    out = []
    for r in load_packages():
        if r.get("form") != form:
            continue
        if pin is not None and int(r.get("leads", -1)) != pin:
            continue
        out.append(r)
    return out


# ==================== АГРЕГАЦИЯ И РЕКОМЕНДАЦИЯ ====================
def aggregate_by_supplier(records):
    groups = {}
    for r in records:
        groups.setdefault(r["supplier"], []).append(r)
    result = []
    for sup, items in groups.items():
        prices = [parse_price(i.get("price")) for i in items]
        prices = [p for p in prices if p is not None]
        leads = [int(i["leads"]) for i in items if str(i.get("leads", "")).isdigit()]
        result.append({
            "supplier": sup, "items": items, "n": len(items),
            "price_min": min(prices) if prices else None,
            "price_max": max(prices) if prices else None,
            "price_any": bool(prices),
            "lead": items[0].get("lead", ""),
            "dcost": items[0].get("dcost", ""),
            "link": items[0].get("link", ""),
            "contact": items[0].get("contact", ""),
            "country": items[0].get("country", ""),
            "quality": quality_score(items),
            "pin_min": min(leads) if leads else None,
            "pin_max": max(leads) if leads else None,
        })
    return result


def recommend(groups, quality_weight=0.30, breadth=False):
    if not groups:
        return None, None, []
    priced = [g for g in groups if g["price_any"]]
    pooled = [g["price_min"] for g in priced] or [1]
    lo, hi = min(pooled), max(pooled)
    maxn = max(g["n"] for g in groups) or 1
    scored = []
    for g in groups:
        if g["price_any"] and hi > lo:
            pscore = 1 - (g["price_min"] - lo) / (hi - lo)
        elif g["price_any"]:
            pscore = 0.8
        else:
            pscore = 0.28
        lscore = lead_score(g["lead"])
        if breadth:
            qscore = g["n"] / maxn            # широта ассортимента
            total = round((pscore * 0.25 + lscore * 0.30 + qscore * 0.45) * 100, 1)
        else:
            qscore = g["quality"]
            total = round((pscore * 0.45 + lscore * 0.25 + qscore * 0.30) * 100, 1)
        g2 = dict(g); g2["score"] = total; g2["_p"] = pscore; g2["_l"] = lscore
        scored.append(g2)
    scored.sort(key=lambda x: -x["score"])
    best = scored[0]
    reasons = []
    if best["price_any"] and best["price_min"] == min(pooled):
        reasons.append("лучшая цена")
    if best["_l"] >= 0.8:
        reasons.append("быстрая доставка")
    elif best["_l"] <= 0.4:
        reasons.append("срок дольше")
    if breadth and best["n"] == max(g["n"] for g in groups):
        reasons.append("самый широкий ассортимент")
    if not best["price_any"]:
        reasons = ["цена по запросу, но сильные сроки/ассортимент"] + reasons
    return best["supplier"], (", ".join(reasons) or "лучший баланс"), scored


def _price_text(g):
    if g.get("price_any"):
        if g["price_min"] == g["price_max"]:
            return f"{g['price_min']:.0f} $/шт"
        return f"{g['price_min']:.0f}–{g['price_max']:.0f} $/шт"
    return "по запросу"


def format_plate_report(records, diameter, thickness, cond=None):
    if not records:
        return (f"😕 По запросу *Пластины, ⌀{diameter} мм"
                + (f", {thickness:g} мм" if thickness is not None else "")
                + ((" — " + COND_LABELS.get(cond, "")) if cond else "")
                + "* позиций не найдено.\nПопробуйте другие параметры:\n/search")
    groups = aggregate_by_supplier(records)
    _best, _reason, scored = recommend(groups)
    order = {g["supplier"]: g for g in scored}
    groups.sort(key=lambda g: -order[g["supplier"]]["score"])
    subtitle = f"Диаметр: *⌀{diameter} мм*"
    if thickness is not None:
        subtitle += f" · Толщина: *{thickness:g} мм*"
    if cond:
        subtitle += " · " + COND_LABELS.get(cond, "")
    head = _report_header("Подбор поставщика — Пластины", subtitle, load_data(), records)
    body = []
    for n, g in enumerate(groups, 1):
        ex = (g["items"][0].get("part") or g["items"][0].get("name") or "")[:60]
        body.append("\n".join([
            f"*{n}. {g['supplier']}* ({g['country']})",
            f"   💰 Цена: {_price_text(g)}",
            f"   ⏱ Срок: {g['lead'] or 'по запросу'}",
            f"   🚚 Доставка: {g['dcost'] or 'по запросу'}",
            f"   📦 Позиций: {g['n']}",
            f"   🔧 Пример: {esc(ex)}",
            f"   🌐 {g['link']}",
            f"   📞 {g['contact']}"]))
    return head + "\n" + "\n\n".join(body)


def format_package_report(records, form, pin):
    if not records:
        return (f"😕 По запросу *Корпуса: {form}"
                + (f", {pin} выводов" if pin else "")
                + "* позиций не найдено.\nПопробуйте другой форм-фактор:\n/search")
    groups = aggregate_by_supplier(records)
    _best, _reason, scored = recommend(groups, breadth=True)
    order = {g["supplier"]: g for g in scored}
    groups.sort(key=lambda g: -order[g["supplier"]]["score"])
    subtitle = f"Форм-фактор: *{form}*"
    if pin:
        subtitle += f" · Выводов: *{pin}*"
    head = _report_header("Подбор поставщика — Корпуса", subtitle, load_packages(), records)
    body = []
    for n, g in enumerate(groups, 1):
        pins = (f"{g['pin_min']}–{g['pin_max']}" if g["pin_min"] is not None
                and g["pin_min"] != g["pin_max"] else (str(g["pin_min"]) if g["pin_min"] is not None else "—"))
        bases = sorted({i.get("base", "") for i in g["items"] if i.get("base")})
        ex = g["items"][0].get("name", "")[:60]
        body.append("\n".join([
            f"*{n}. {g['supplier']}* ({g['country']})",
            f"   💰 Цена: {_price_text(g)}",
            f"   ⏱ Срок: {g['lead'] or 'по запросу'}",
            f"   🚚 Доставка: {g['dcost'] or 'по запросу'}",
            f"   📦 Позиций: {g['n']} · Выводов: {pins}",
            f"   🧱 Основа: {esc('; '.join(bases)[:70])}",
            f"   🔧 Пример: {esc(ex)}",
            f"   🌐 {g['link']}",
            f"   📞 {g['contact']}"]))
    return head + "\n" + "\n\n".join(body)


# ==================== ХИМИКАТЫ ====================
PURITY_GROUPS = [
    ("PPB / PPT", ("ppb", "ppt", "ultrapur")),
    ("SEMI Grade", ("semi", "selectipur")),
    ("ULSI", ("ulsi",)),
    ("VLSI / SLSI", ("vlsi", "slsi")),
    ("Electronic grade", ("electronic", "el grade")),
    ("Semiconductor grade", ("semiconductor",)),
    ("Чистые помещения", ("cleanroom", "sporicidal", "usp")),
]


def load_chemicals():
    return load_json(CHEM_PATH, [])


def load_transistors():
    return load_json(TRANS_PATH, [])


def purity_class(raw):
    t = (raw or "").lower()
    for label, keys in PURITY_GROUPS:
        if any(k in t for k in keys):
            return label
    return "Прочее"


def chem_purity_classes():
    have = {purity_class(r.get("purity")) for r in load_chemicals()}
    order = [lbl for lbl, _ in PURITY_GROUPS] + ["Прочее"]
    return [l for l in order if l in have]


def search_chemicals(pclass):
    return [r for r in load_chemicals() if purity_class(r.get("purity")) == pclass]


def trans_materials():
    return sorted({r["material"] for r in load_transistors() if r.get("material")})


def trans_voltages(material):
    def num(v):
        m = re.search(r"\d+", str(v) or "")
        return int(m.group(0)) if m else 0
    vals = {r["v"] for r in load_transistors() if r.get("material") == material and r.get("v")}
    return sorted(vals, key=num)


def trans_tc(material, voltage):
    return sorted({r["tc"] for r in load_transistors()
                   if r.get("material") == material and r.get("v") == voltage and r.get("tc")})


def search_transistors(material, voltage, tc):
    out = []
    for r in load_transistors():
        if r.get("material") != material:
            continue
        if voltage and r.get("v") != voltage:
            continue
        if tc and r.get("tc") != tc:
            continue
        out.append(r)
    return out


# ==================== ОЦЕНКА ПОСТАВЩИКОВ (0–100) ====================
WEIGHTS = [("price", "Цена", 0.30), ("lead", "Срок", 0.20), ("dcost", "Доставка", 0.15),
           ("pos", "Позиции", 0.15), ("var", "Разнообразие", 0.20)]


def _first_num(txt):
    if txt is None:
        return None
    t = str(txt).replace("\u00a0", " ")
    if any(k in t.lower() for k in ["запрос", "расчёт", "расчет"]):
        return None
    m = re.search(r"\d+(?:[.,]\d+)?", t.replace(",", "."))
    return float(m.group(0)) if m else None


def price_usd(txt):
    v = _first_num(txt)
    if v is None:
        return None
    return v


def lead_days(txt):
    t = (txt or "").lower()
    if not t:
        return None
    if "склад" in t or "наличии" in t:
        return 7.0
    if "запрос" in t or "расчёт" in t or "расчет" in t:
        return None
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*[-–]\s*(\d+(?:[.,]\d+)?)\s*(нед|недел)", t)
    if m:
        return (float(m.group(1).replace(",", ".")) + float(m.group(2).replace(",", "."))) / 2 * 7
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*(нед|недел)", t)
    if m:
        return float(m.group(1).replace(",", ".")) * 7
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*[-–]\s*(\d+(?:[.,]\d+)?)\s*(дн|день|дня|сут)", t)
    if m:
        return (float(m.group(1).replace(",", ".")) + float(m.group(2).replace(",", "."))) / 2
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*(дн|день|дня|сут)", t)
    if m:
        return float(m.group(1).replace(",", "."))
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*мес", t)
    if m:
        return float(m.group(1).replace(",", ".")) * 30
    return None


def dcost_points(txt):
    t = (txt or "").lower()
    if "бесплат" in t:
        return 100.0
    if "оплачивает покупатель" in t:
        return 20.0
    if "ddp" in t:
        return 60.0
    if "iso" in t or "цистерн" in t:
        return 40.0
    if "запрос" in t:
        return 45.0
    return 50.0


def _scale(values, lower_better):
    have = [v for v in values if v is not None]
    if len(have) < 2:
        return None
    lo, hi = min(have), max(have)
    if hi == lo:
        return None
    out = []
    for v in values:
        if v is None:
            out.append(50.0)
            continue
        x = (v - lo) / (hi - lo)
        if lower_better:
            x = 1 - x
        out.append(round(x * 100, 1))
    return out


def rank_suppliers(records, char_fields):
    groups = {}
    for r in records:
        groups.setdefault(r["supplier"], []).append(r)
    rows = []
    for sup, items in groups.items():
        prices = [price_usd(i.get("price")) for i in items]
        prices = [p for p in prices if p is not None]
        variety = 0
        for f in char_fields:
            variety += len({(i.get(f) or "").strip() for i in items if (i.get(f) or "").strip()})
        first = items[0]
        rows.append({
            "supplier": sup, "n": len(items), "items": items,
            "price": min(prices) if prices else None,
            "lead": first.get("lead", ""), "dcost": first.get("dcost", ""),
            "link": first.get("link", ""), "contact": first.get("contact", ""),
            "country": first.get("country", ""), "variety": variety,
        })
    if not rows:
        return [], []
    raw = {
        "price": [r["price"] for r in rows],
        "lead": [lead_days(r["lead"]) for r in rows],
        "dcost": [dcost_points(r["dcost"]) for r in rows],
        "pos": [float(r["n"]) for r in rows],
        "var": [float(r["variety"]) for r in rows],
    }
    scored = {"price": _scale(raw["price"], True), "lead": _scale(raw["lead"], True),
              "dcost": None, "pos": _scale(raw["pos"], False), "var": _scale(raw["var"], False)}
    # дcost — баллы уже 0..100: учитываем, только если есть разброс
    dc = raw["dcost"]
    scored["dcost"] = dc if (max(dc) - min(dc)) > 0.01 else None

    used = [(k, lbl, w) for (k, lbl, w) in WEIGHTS if scored[k] is not None]
    wsum = sum(w for _, _, w in used) or 1.0
    for i, r in enumerate(rows):
        if not used:
            r["total"] = None
            r["scores"] = {k: None for k, _, _ in WEIGHTS}
            continue
        total = 0.0
        for k, _, w in used:
            total += scored[k][i] * (w / wsum)
        r["total"] = round(total, 1)
        r["scores"] = {k: (scored[k][i] if scored[k] is not None else None) for k, _, _ in WEIGHTS}
    rows.sort(key=lambda r: (-(r["total"] if r["total"] is not None else -1)))
    meta = {"used": used, "weights": {k: round(w / wsum * 100, 0) for k, _, w in used}}
    return rows, meta


CIS_COUNTRIES = {"Россия", "Беларусь", "Казахстан", "Узбекистан", "Кыргызстан",
                 "Армения", "Таджикистан", "Молдова", "Азербайджан"}


def _report_header(title, subtitle, all_records, found_records):
    sups = {}
    for r in all_records:
        sups.setdefault(r["supplier"], r.get("country", ""))
    cis = sum(1 for c in sups.values() if (c or "").strip() in CIS_COUNTRIES)
    foreign = len(sups) - cis
    return (f"🔎 *{title}*\n{subtitle}\n"
            f"Всего поставщиков: {len(sups)} (зарубежных {foreign}, РФ/СНГ {cis})\n"
            f"Найдено по фильтру: {len({r['supplier'] for r in found_records})} поставщиков, "
            f"{len(found_records)} позиций\n")


def format_chem_report(records, pclass):
    if not records:
        return (f"😕 По химикатам класса *{esc(pclass)}* позиций не найдено.\n"
                "Попробуйте другой класс чистоты: «🔎 Поиск поставщика».")
    rows, meta = rank_suppliers(records, ["chem", "purity"])
    top = rows[:5]
    head = _report_header("Подбор поставщика — Химикаты",
                          f"Класс чистоты: *{esc(pclass)}*", load_chemicals(), records)
    body = []
    for i, r in enumerate(top, 1):
        price = f"{r['price']:.0f} $" if r["price"] is not None else "по запросу"
        chems = len({(it.get('chem') or '') for it in r["items"]})
        body.append("\n".join([
            f"*{i}. {esc(r['supplier'])}* ({esc(r['country'])})",
            f"   💰 Цена: {price}",
            f"   ⏱ Срок: {esc(r['lead'] or 'по запросу')[:40]}",
            f"   🚚 Доставка: {esc(r['dcost'] or 'по запросу')[:40]}",
            f"   📦 Позиций: {r['n']} ({chems} видов)",
            f"   🎯 Разнообразие: {r['variety']}",
            f"   🌐 {esc(r['link'])}"] + ([f"   📞 {esc(r['contact'])}"] if r['contact'] else [])))
    verdict = ""
    if top[0]["total"] is not None:
        verdict = (f"\n\n✅ *Рекомендация: {esc(top[0]['supplier'])}* — "
                   "лучший по совокупности показателей.")
    return head + "\n" + "\n\n".join(body) + verdict


def format_trans_report(records, material, voltage, tc):
    if not records:
        return ("😕 По заданным параметрам транзисторов не найдено.\n"
                "Попробуйте изменить материал, напряжение или теплопроводность: «🔎 Поиск поставщика».")
    rows, meta = rank_suppliers(records, ["part", "v", "tc", "material"])
    top = rows[:5]
    sub = f"Материал: *{esc(material)}*" + (f" · Напряжение: *{esc(voltage)}*" if voltage else "") \
          + (f" · Теплопроводность: *{esc(tc)}*" if tc else "")
    head = _report_header("Подбор поставщика — Транзисторы", sub, load_transistors(), records)
    body = []
    for i, r in enumerate(top, 1):
        price = f"{r['price']:.0f} $" if r["price"] is not None else "по запросу"
        parts = [f"*{i}. {esc(r['supplier'])}* ({esc(r['country'])})",
                 f"   💰 Цена: {price}",
                 f"   ⏱ Срок: {esc(r['lead'] or 'по запросу')[:40]}",
                 f"   🚚 Доставка: {esc(r['dcost'] or 'по запросу')[:40]}",
                 f"   📦 Позиций: {r['n']}",
                 f"   🎯 Разнообразие: {r['variety']}",
                 f"   🔧 Пример: {esc((r['items'][0].get('part') or '')[:40])}",
                 f"   🌐 {esc(r['link'])}"]
        if r['contact']:
            parts.append(f"   📞 {esc(r['contact'])}")
        body.append("\n".join(parts))
    verdict = ""
    if top[0]["total"] is not None:
        verdict = (f"\n\n✅ *Рекомендация: {esc(top[0]['supplier'])}* — "
                   "лучший по совокупности показателей.")
    return head + "\n" + "\n\n".join(body) + verdict


# ==================== ПИСЬМА КП ====================
def build_kp_letter(item, supplier_name):
    """Возвращает (subject, body) — письмо по шаблону «Шаблоны_писем_КП»."""
    short = ""
    p = item.get("parsed", {})
    if p.get("kind") == "plate":
        parts = []
        if p.get("diameter"):
            parts.append(f"{p['diameter']} мм")
        if p.get("thickness"):
            parts.append(f"{p['thickness']:g} мм")
        short = ", ".join(parts) or "пластина"
    elif p.get("kind") == "package":
        parts = []
        if p.get("form"):
            parts.append(p["form"])
        if p.get("pins"):
            parts.append(f"{p['pins']} выводов")
        short = ", ".join(parts) or "корпус"
    elif p.get("kind") == "chemical":
        short = p.get("purity") or "химикат"
    elif p.get("kind") == "transistor":
        parts = [x for x in [p.get("material"), p.get("voltage")] if x]
        short = ", ".join(parts) or "транзистор"

    subject = f"Запрос КП: {item['name']} — {short} — компания «{COMPANY_NAME}»"

    reply_date = (datetime.date.today() + datetime.timedelta(days=KP_REPLY_DAYS)).strftime("%d.%m.%Y")
    tz = (item.get("tz") or "").strip()
    qty = (item.get("qty") or "").strip()
    if qty and not re.search(r"[a-zA-Zа-яА-Я]", qty):
        qty += " шт"

    body = (
        f"Здравствуйте, {supplier_name}!\n\n"
        f"Компания «{COMPANY_NAME}» рассматривает вашу организацию как возможного поставщика "
        f"и просит предоставить коммерческое предложение на следующую позицию:\n\n"
        f"Наименование: {item['name']}\n"
        f"Количество: {qty}\n"
        f"Требуемые характеристики (ТЗ): {tz}\n\n"
        "Просим в коммерческом предложении указать:\n"
        "цену за единицу и общую стоимость на указанное количество;\n"
        "условия и стоимость доставки;\n"
        "срок поставки (или срок изготовления);\n"
        "условия оплаты;\n"
        "наличие на складе либо срок производства;\n"
        "срок действия предложения;\n"
        "при наличии — сертификаты соответствия и паспорт качества (COA).\n\n"
        + (f"Ответ просим направить до {reply_date} на адрес {COMPANY_EMAIL} "
           "или в ответ на это письмо.\n\n" if COMPANY_EMAIL
           else f"Ответ просим направить до {reply_date} в ответ на это письмо.\n\n")
        + "С уважением,\n"
        + (f"{COMPANY_SIGN}\n" if COMPANY_SIGN else "")
        + f"Компания «{COMPANY_NAME}»"
        + (("\n" + " · ".join(x for x in (
            (f"Тел.: {COMPANY_PHONE}" if COMPANY_PHONE else ""),
            (f"Email: {COMPANY_EMAIL}" if COMPANY_EMAIL else "")) if x))
           if (COMPANY_PHONE or COMPANY_EMAIL) else "")
    )
    return subject, body


def known_users():
    return load_json(USERS_PATH, {})


def remember_user(chat_id, username):
    if not username:
        return
    users = known_users()
    users[username.lower()] = chat_id
    save_json(USERS_PATH, users)


def kp_chat_id(state):
    """chat_id получателя КП по username из config."""
    users = known_users()
    return users.get((state.kp_recipient or "").lower())


# ==================== ОБРАБОТКА ЗАЯВКИ ====================
def find_form_key(form):
    """Сопоставляет форм-фактор из ТЗ со списком в базе."""
    if not form:
        return None
    forms = package_forms()
    for f in forms:
        if f.lower() == form.lower():
            return f
    for f in forms:
        if form.lower() in f.lower() or f.lower() in form.lower():
            return f
    return None


def report_for_item(it):
    """Возвращает текст отчёта по одной позиции заявки."""
    parsed = it["parsed"]
    header = f"━━━━━━━━━━━━━━\n📌 *{esc(it['name'])}* — {esc(it['qty'])}\nТЗ: {esc(it['tz'])[:200]}\n"

    if parsed["kind"] == "plate":
        if not parsed["diameter"]:
            return header + "⚠️ Не удалось определить диаметр пластины — укажите диаметр в мм."
        recs = search_plates(parsed["diameter"], parsed["thickness"])
        if not recs and parsed["thickness"] is not None:
            recs = search_plates(parsed["diameter"], None)
        return header + format_plate_report(recs, parsed["diameter"], parsed["thickness"])
    if parsed["kind"] == "package":
        form = find_form_key(parsed["form"])
        if not form:
            avail = ", ".join(package_forms())
            return header + f"⚠️ Форм-фактор не распознан. Доступные в базе: {avail}."
        recs = search_packages(form, parsed["pins"])
        if not recs and parsed["pins"] is not None:
            recs = search_packages(form, None)
        return header + format_package_report(recs, form, parsed["pins"])
    return header + "⚠️ Не удалось определить тип материала (пластина или корпус). Уточните ТЗ."


def _item_groups(it):
    """Возвращает (report_text, sorted_groups) для позиции."""
    parsed = it["parsed"]
    if parsed["kind"] == "plate":
        if not parsed["diameter"]:
            return None, []
        recs = search_plates(parsed["diameter"], parsed["thickness"])
        if not recs and parsed["thickness"] is not None:
            recs = search_plates(parsed["diameter"], None)
        if not recs:
            return format_plate_report([], parsed["diameter"], parsed["thickness"]), []
        groups = aggregate_by_supplier(recs)
        _, _, scored = recommend(groups)
        order = {g["supplier"]: g["score"] for g in scored}
        groups.sort(key=lambda g: -order[g["supplier"]])
        return format_plate_report(recs, parsed["diameter"], parsed["thickness"]), groups
    if parsed["kind"] == "package":
        form = find_form_key(parsed["form"])
        if not form:
            return f"⚠️ Форм-фактор не распознан. Доступные: {', '.join(package_forms())}.", []
        recs = search_packages(form, parsed["pins"])
        if not recs and parsed["pins"] is not None:
            recs = search_packages(form, None)
        if not recs:
            return format_package_report([], form, parsed["pins"]), []
        groups = aggregate_by_supplier(recs)
        _, _, scored = recommend(groups, breadth=True)
        order = {g["supplier"]: g["score"] for g in scored}
        groups.sort(key=lambda g: -order[g["supplier"]])
        return format_package_report(recs, form, parsed["pins"]), groups
    return "⚠️ Не удалось определить тип материала. Уточните ТЗ.", []


MAX_BTN = 8   # сколько поставщиков показывать кнопками


def search_chemicals_by_name(name, purity=None):
    tokens = [w for w in re.split(r"\W+", (name or "").lower()) if len(w) >= 4]
    out = []
    for r in load_chemicals():
        base = (r.get("chem") or "").lower()
        if tokens and not any(t in base for t in tokens):
            continue
        if purity and purity_class(r.get("purity")) != purity:
            continue
        out.append(r)
    return out


def search_transistors_by_tz(p):
    out = []
    for r in load_transistors():
        if p.get("material") and r.get("material") != p["material"]:
            continue
        if p.get("voltage") and r.get("v") != p["voltage"]:
            continue
        if p.get("tc") and r.get("tc") != p["tc"]:
            continue
        out.append(r)
    return out


def items_for_requisition(it):
    """Записи базы под позицию заявки."""
    p = it["parsed"]
    k = p.get("kind")
    if k == "plate":
        recs = search_plates(p["diameter"], p.get("thickness"))
        return recs or search_plates(p["diameter"], None)
    if k == "package":
        form = find_form_key(p.get("form"))
        if not form:
            return []
        recs = search_packages(form, p.get("pins"))
        return recs or search_packages(form, None)
    if k == "chemical":
        return search_chemicals_by_name(it["name"], p.get("purity"))
    if k == "transistor":
        return search_transistors_by_tz(p)
    return []


def validate_item(it):
    """Замечания по ТЗ позиции. Пусто — позиция корректна и можно искать поставщиков."""
    p = it["parsed"]
    k = p.get("kind")
    if k == "plate":
        if not p.get("diameter"):
            return ["не указан диаметр пластины (например: 200 мм)"]
        avail = sorted({round(r["diam"]) for r in load_data()})
        if int(p["diameter"]) not in [int(a) for a in avail]:
            return ["диаметр " + str(p["diameter"]) + " мм отсутствует в базе; доступны: "
                    + ", ".join(str(a) + " мм" for a in avail)]
        if not items_for_requisition(it):
            t = (", толщина " + format(p["thickness"], "g") + " мм") if p.get("thickness") else ""
            return ["в базе нет пластин диаметром " + str(p["diameter"]) + " мм" + t +
                    " — уточните толщину или тип проводимости (P-type / N-type)"]
        return []
    if k == "package":
        if not p.get("form"):
            return ["не указан форм-фактор корпуса (QFN, DFN, BGA, LGA, CERPAK…)"]
        form = find_form_key(p["form"])
        if not form:
            return ["форм-фактор " + str(p["form"]) + " не найден; доступны: " + ", ".join(package_forms())]
        if not items_for_requisition(it):
            return ["в базе нет корпусов " + form + " с указанными параметрами — уточните число выводов"]
        return []
    if k == "chemical":
        if not items_for_requisition(it):
            return ["химикат не найден в базе — уточните название (например: серная кислота, IPA) "
                    "или класс чистоты (PPB, SEMI Grade, ULSI, VLSI, Electronic grade)"]
        return []
    if k == "transistor":
        if not p.get("material"):
            return ["не указан материал транзистора (Si, SiC или GaN)"]
        if not items_for_requisition(it):
            return ["в базе нет транзисторов " + str(p.get("material")) +
                    " с указанными параметрами — уточните электрическую прочность в вольтах"]
        return []
    return ["не удалось определить тип материала — укажите в наименовании или ТЗ: "
            "пластина, корпус, химикат или транзистор"]


def item_report(it):
    """Подробный отчёт по позиции заявки в том же виде, что и поиск.

    Возвращает (текст, группы поставщиков в порядке вывода)."""
    p = it["parsed"]
    k = p.get("kind")
    recs = items_for_requisition(it)

    if k == "plate":
        groups = aggregate_by_supplier(recs)
        _, _, scored = recommend(groups)
        order = {g["supplier"]: g["score"] for g in scored}
        groups.sort(key=lambda g: -order[g["supplier"]])
        text = format_plate_report(recs, p["diameter"], p.get("thickness"))
    elif k == "package":
        form = find_form_key(p.get("form"))
        groups = aggregate_by_supplier(recs)
        _, _, scored = recommend(groups, breadth=True)
        order = {g["supplier"]: g["score"] for g in scored}
        groups.sort(key=lambda g: -order[g["supplier"]])
        text = format_package_report(recs, form, p.get("pins"))
    elif k == "chemical":
        text = format_chem_report(recs, p.get("purity") or "по ТЗ")
        rows, _meta = rank_suppliers(recs, ["chem", "purity"])
        groups = [{
            "supplier": r["supplier"], "n": r["n"], "items": r["items"],
            "lead": r["lead"], "dcost": r["dcost"], "link": r["link"],
            "contact": r["contact"], "country": r["country"],
        } for r in rows]
    elif k == "transistor":
        text = format_trans_report(recs, p.get("material"), p.get("voltage"), p.get("tc"))
        rows, _meta = rank_suppliers(recs, ["part", "v", "tc", "material"])
        groups = [{
            "supplier": r["supplier"], "n": r["n"], "items": r["items"],
            "lead": r["lead"], "dcost": r["dcost"], "link": r["link"],
            "contact": r["contact"], "country": r["country"],
        } for r in rows]
    else:
        return "⚠️ Не удалось определить тип материала — уточните ТЗ.", []

    header = "━━━━━━━━━━━━━━\n📌 *" + esc(it["name"]) + "* — " + esc(it["qty"]) + "\n\n"
    return header + text, groups


def _kp_store():
    return load_json(KP_SEL_PATH, {})


def kp_selection_kb(item_idx, groups, sel, sent=False):
    rows = []
    for si, g in enumerate(groups[:MAX_BTN]):
        mark = "✅" if si in sel else "⬜"
        rows.append([{"text": mark + " " + g["supplier"], "callback_data": "kpsel:" + str(item_idx) + ":" + str(si)}])
    if not sent:
        rows.append([{"text": "📨 Разослать КП (" + str(len(sel)) + ")",
                      "callback_data": "kpsend:" + str(item_idx)}])
    return json.dumps({"inline_keyboard": rows}) if rows else None


REQ_DB_SCRIPT = os.path.join(DB_DIR, "db_requisitions.ps1")


def counts_by_kind(items):
    c = {"plate": 0, "package": 0, "transistor": 0, "chemical": 0}
    for it in items:
        k = (it.get("parsed") or {}).get("kind")
        if k in c:
            c[k] += 1
    return c


def save_requisition_record(file_name, header, counts, status):
    """Добавляет запись о поступившей заявке в таблицу «Заявки» базы Закупки."""
    payload = {
        "name": file_name,
        "dept": (header or {}).get("dept", ""),
        "applicant": (header or {}).get("applicant", ""),
        "date": (header or {}).get("date", ""),
        "due": (header or {}).get("due", ""),
        "contact": (header or {}).get("contact", ""),
        "plates": counts.get("plate", 0),
        "packages": counts.get("package", 0),
        "transistors": counts.get("transistor", 0),
        "chemicals": counts.get("chemical", 0),
        "status": status,
        "file": file_name,
    }
    tmp = os.path.join(STATE_DIR, "_req_tmp.json")
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                            "-File", REQ_DB_SCRIPT, "-JsonPath", tmp],
                           capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=120)
        out = (r.stdout or "").strip()
        ok = "OK number=" in out
        if not ok:
            log("requisition db: " + (out or (r.stderr or ""))[-200:])
        return ok, out
    except Exception as e:
        log("requisition db error: " + str(e))
        return False, str(e)
    finally:
        try:
            os.remove(tmp)
        except Exception:
            pass


KP_DB_SCRIPT = os.path.join(DB_DIR, "db_kp.ps1")


def _thread_id(info):
    if not info:
        return ""
    try:
        return json.loads(info).get("threadId") or ""
    except Exception:
        m = re.search(r'"threadId"\s*:\s*"([^"]+)"', info)
        return m.group(1) if m else ""


def save_kp_record(item, supplier, email, subject, thread_id):
    """Запись в таблицу «ЗапросыКП»: кому отправлен запрос."""
    req = load_json(REQ_CTX_PATH, {}) or {}
    payload = {
        "req_number": int(req.get("number") or 0),
        "file": req.get("file", ""),
        "position": item.get("name", "")[:200],
        "tz": (item.get("tz") or "")[:200],
        "supplier": supplier,
        "email": email or "",
        "subject": subject[:200],
        "thread_id": thread_id or "",
    }
    tmp = os.path.join(STATE_DIR, "_kp_tmp.json")
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                            "-File", KP_DB_SCRIPT, "-JsonPath", tmp, "-Action", "send"],
                           capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=120)
        out = (r.stdout or "").strip()
        if "OK number=" not in out:
            log("kp db: " + (out or (r.stderr or ""))[-200:])
        return "OK number=" in out
    except Exception as e:
        log("kp db error: " + str(e))
        return False
    finally:
        try:
            os.remove(tmp)
        except Exception:
            pass


REQ_DB_SCRIPT = os.path.join(DB_DIR, "db_requisitions.ps1")
CLOSE_CTX_PATH = os.path.join(STATE_DIR, "close_ctx.json")


def _req_rows():
    """Строки таблицы «Заявки»."""
    tmp = os.path.join(STATE_DIR, "_req_list.json")
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            f.write("{}")
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                            "-File", REQ_DB_SCRIPT, "-JsonPath", tmp, "-Action", "listjson"],
                           capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=120)
        if r.returncode == 0 and (r.stdout or "").strip():
            return json.loads(r.stdout)
        return []
    except Exception as e:
        log("req rows error: " + str(e))
        return []
    finally:
        try:
            os.remove(tmp)
        except Exception:
            pass


def close_requisition(file_name):
    """Ставит заявке статус «Закрыта» (новая запись в «Заявки»)."""
    tmp = os.path.join(STATE_DIR, "_req_close.json")
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"file": file_name}, f, ensure_ascii=False)
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                            "-File", REQ_DB_SCRIPT, "-JsonPath", tmp, "-Action", "close"],
                           capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=120)
        out = (r.stdout or "").strip()
        ok = "OK number=" in out
        if not ok:
            log("close requisition: " + (out or (r.stderr or ""))[-200:])
        return ok, out
    except Exception as e:
        log("close requisition error: " + str(e))
        return False, str(e)
    finally:
        try:
            os.remove(tmp)
        except Exception:
            pass


def close_menu(tg, chat_id):
    """Список незакрытых заявок для закрытия."""
    rows = _req_rows()
    if not rows:
        tg.send(chat_id, "📭 Заявок в базе нет.", reply_markup=main_menu())
        return

    orders = {}
    for r in rows:                      # rows идут от новых к старым
        f = r.get("file") or ""
        orders.setdefault(f, r)         # первая встреченная = последняя по номеру

    open_orders = [(f, r) for f, r in orders.items() if r.get("status") != "Закрыта"]
    if not open_orders:
        tg.send(chat_id, "✅ Все заявки закрыты.", reply_markup=main_menu())
        return

    ctx = {}
    kb_rows = []
    for i, (f, r) in enumerate(open_orders):
        ctx[str(i)] = f
        label = f.replace(".docx", "")[:40]
        kb_rows.append([{"text": label[:60], "callback_data": f"krclose:{i}"}])
    save_json(CLOSE_CTX_PATH, {str(chat_id): ctx})

    tg.api("sendMessage", chat_id=chat_id,
           text="Какую заявку закрыть? После закрытия в базе появится запись со статусом «Закрыта».",
           reply_markup=json.dumps({"inline_keyboard": kb_rows}))


def kp_status_menu(tg, chat_id):
    """Список заявок кнопками — какую показать в статусах КП."""
    tg.send(chat_id, "⏳ Проверяю ответы в почте…")
    check_kp_replies()
    rows = _kp_rows()
    if not rows:
        tg.send(chat_id, "📭 Запросов КП ещё не было.", reply_markup=main_menu())
        return

    orders = {}
    for r in rows:
        orders.setdefault(int(r.get("req") or 0), []).append(r)

    kb_rows = []
    for req in sorted(orders, key=lambda x: -x):
        items = orders[req]
        answered = sum(1 for x in items if x.get("status") == "Получен ответ")
        fname = (items[0].get("file") or "").replace(".docx", "")
        kb_rows.append([{
            "text": f"{fname[:30]} · ответили {answered}/{len(items)}",
            "callback_data": f"kpst:{req}",
        }])
    tg.api("sendMessage", chat_id=chat_id,
           text="Выберите заявку — покажу статусы ответов и пришлю файл с перепиской:",
           reply_markup=json.dumps({"inline_keyboard": kb_rows}))


def kp_status_report(tg, chat_id, req_filter=None):
    """Статусы по одной заявке + Word-файл с перепиской."""
    rows = _kp_rows()
    if req_filter is not None:
        rows = [r for r in rows if int(r.get("req") or 0) == int(req_filter)]
    if not rows:
        tg.send(chat_id, "📭 По этой заявке запросов КП нет.", reply_markup=main_menu())
        return

    answered = sum(1 for r in rows if r.get("status") == "Получен ответ")
    fname = rows[0].get("file") or ""
    lines = ["📨 *Статусы запросов КП*", f"📄 {esc(fname)}", ""]

    for r in sorted(rows, key=lambda x: x.get("num") or 0):
        if r.get("status") == "Получен ответ":
            mark = "✅ выслал"
            tail = f" · ответ {esc(str(r.get('replied') or '—'))}"
        else:
            mark = "⏳ не выслал"
            tail = ""
        lines.append(f"   • *{esc(r.get('supplier', ''))}* — {mark}"
                     f" · отправлен {esc(r.get('sent') or '—')}{tail}")
        if r.get("position"):
            lines.append(f"     позиция: {esc(str(r['position'])[:60])}")
    lines.append("")
    lines.append(f"Итого запросов: {len(rows)}, ответили: {answered}, "
                 f"без ответа: {len(rows) - answered}")
    tg.send(chat_id, "\n".join(lines), reply_markup=main_menu())

    # файл с перепиской — только если есть ответы
    if answered and req_filter is not None:
        path = rebuild_kp_doc(int(req_filter))
        if not path:
            created = time.strftime("%d.%m.%Y")
            path = kp_replies_doc.doc_path(BASE, int(req_filter), fname, created)
        if os.path.exists(path):
            tg.send_document(chat_id, path,
                             caption=f"Переписка с поставщиками по заявке «{fname}»")


_KP_REPLY_LOCK = threading.Lock()
BOT_TG = None          # экземпляр Tg, ставится при запуске — для уведомлений вне сессии


def kp_notify_recipients():
    """Кому слать уведомления о новых ответах поставщиков."""
    ids = set()
    try:
        for cid in known_users().values():
            if cid:
                ids.add(int(cid))
    except Exception:
        pass
    try:
        cfg = load_json(CONFIG_PATH, {}) or {}
        for cid in (cfg.get("subscribers") or []):
            if cid:
                ids.add(int(cid))
    except Exception:
        pass
    return sorted(ids)


def send_kp_notification(thread_ids):
    """Сообщение о новых ответах — приходит само, без действий в чате."""
    if not thread_ids or BOT_TG is None:
        return
    if isinstance(thread_ids, list) and thread_ids and isinstance(thread_ids[0], str):
        thread_ids = [(t, "") for t in thread_ids]
    snips = {t: (snip or "") for t, snip in thread_ids}
    rows = [r for r in _kp_rows() if (r.get("thread") or "") in set(snips)]
    if not rows:
        return
    sent_ok = 0
    for cid in kp_notify_recipients():
        for r in rows:
            txt = (f"📬 *Новый ответ на запрос КП*\n"
                   f"Поставщик: *{esc(r.get('supplier') or '—')}*\n"
                   f"Заявка: {esc(r.get('file') or '')}\n"
                   f"Позиция: {esc(str(r.get('position') or '—'))}\n"
                   f"Ответ: {esc(str(r.get('replied') or '—'))} "
                   f"от {esc(str(r.get('from') or '—'))}")
            snip = (snips.get(r.get("thread") or "") or "").strip()
            if snip:
                txt += "\n———\n" + esc(snip[:600])
            try:
                if BOT_TG.send(cid, txt):
                    sent_ok += 1
                else:
                    log(f"kp notify: не доставлено в чат {cid}")
            except Exception as e:
                log(f"kp notify {cid}: " + str(e))
        try:
            BOT_TG.send(cid, "_Полный текст — в файле «Ответы поставщиков». "
                             "Статусы: «📨 Статусы запросов КП»._")
        except Exception:
            pass
    log(f"уведомление о ответах: отправлено сообщений {sent_ok}")


def _iso_dt(raw):
    """Дата письма (RFC 2822) → 'yyyy-MM-dd HH:mm:ss' для записи в Access."""
    try:
        from email.utils import parsedate_to_datetime
        return parsedate_to_datetime(raw).astimezone().strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return ""


def _imap_msg_text(raw_bytes):
    """Текст письма (text/plain) из сырых байтов RFC822."""
    try:
        m = message_from_bytes(raw_bytes)
        parts = []
        if m.is_multipart():
            for part in m.walk():
                ctype = part.get_content_type()
                if ctype in ("text/plain", "text/html"):
                    payload = part.get_payload(decode=True) or b""
                    txt = payload.decode(part.get_content_charset() or "utf-8", "replace")
                    if ctype == "text/html":
                        txt = re.sub(r"<[^>]+>", " ", txt)
                    parts.append(txt)
        else:
            payload = m.get_payload(decode=True) or b""
            txt = payload.decode(m.get_content_charset() or "utf-8", "replace")
            if m.get_content_type() == "text/html":
                txt = re.sub(r"<[^>]+>", " ", txt)
            parts.append(txt)
        return "\n".join(parts).strip()
    except Exception:
        return ""


def _imap_find(st, ids):
    """Ищет в INBOX ответы на наши Message-ID. Возвращает {mid: [письмо, ...]}."""
    out = {}
    try:
        M = imaplib.IMAP4_SSL(_imap_host(st["host"]), 993, timeout=30)
        M.login(st["user"], st["pwd"])
        M.select("INBOX", readonly=True)
    except Exception as e:
        log("imap connect error: " + str(e)[:160])
        return out
    try:
        for mid in ids:
            if not mid:
                continue
            nums = set()
            for field in ("In-Reply-To", "References"):
                try:
                    typ, data = M.search(None, "HEADER", field, mid)
                    if typ == "OK" and data and data[0]:
                        nums.update(data[0].split())
                except Exception:
                    pass
            for num in sorted(nums):
                try:
                    typ, raw = M.fetch(num, "(RFC822)")
                    if typ != "OK" or not raw:
                        continue
                    raw_bytes = None
                    for part in raw:
                        if isinstance(part, tuple) and len(part) > 1:
                            raw_bytes = part[1]
                    if not raw_bytes:
                        continue
                    msg = message_from_bytes(raw_bytes)
                    body = "\n".join(x for x in _imap_msg_text(raw_bytes).split("\n")
                                      if not x.strip().startswith(">")).strip()
                    out.setdefault(mid, []).append({
                        "date_h": _short_dt(msg.get("Date", "")),
                        "date_raw": msg.get("Date", ""),
                        "from": msg.get("From", ""),
                        "subject": msg.get("Subject", ""),
                        "body": body,
                    })
                except Exception as e:
                    log("imap fetch error: " + str(e)[:120])
    finally:
        try:
            M.logout()
        except Exception:
            pass
    for k in out:
        out[k].sort(key=lambda x: x["date_h"])
    return out


def _kp_replies_via_imap():
    """Проверка ответов поставщиков через IMAP привязанного ящика."""
    st = _smtp_settings()
    if not st:
        return 0
    pending = _kp_pending_threads()
    if not pending:
        return 0
    found = _imap_find(st, pending)
    updated = 0
    updated_threads = []
    for tid, msgs in found.items():
        if not msgs:
            continue
        m = msgs[0]
        payload = {"thread_id": tid, "from_addr": (m.get("from") or "")[:240],
                   "date": _iso_dt(m.get("date_raw"))}
        tmp = os.path.join(STATE_DIR, "_kp_reply.json")
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False)
            rr = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                                 "-File", KP_DB_SCRIPT, "-JsonPath", tmp, "-Action", "reply"],
                                capture_output=True, text=True, encoding="utf-8",
                                errors="replace", timeout=120)
            if "REPLY ok" in (rr.stdout or ""):
                updated += 1
                updated_threads.append((tid, (m.get("subject") or "").strip()))
        except Exception as e:
            log("kp reply mark error: " + str(e))
        finally:
            try:
                os.remove(tmp)
            except Exception:
                pass
    if updated:
        log("ответов КП зафиксировано: " + str(updated))
        send_kp_notification(updated_threads)
    all_rows = _kp_rows()
    answered_reqs = {r.get("req") for r in all_rows if r.get("status") == "Получен ответ"}
    for req_num in sorted(x for x in answered_reqs if x):
        rows = [r for r in all_rows if (r.get("req") or 0) == req_num]
        created = time.strftime("%d.%m.%Y")
        path = kp_replies_doc.doc_path(BASE, req_num, (rows[0].get("file") if rows else ""), created)
        if updated or not os.path.exists(path):
            rebuild_kp_doc(req_num)
    return updated


def check_kp_replies():
    """Ищет ответы поставщиков в Gmail, ставит статус «Получен ответ»."""
    if not _KP_REPLY_LOCK.acquire(blocking=False):
        return 0
    try:
        return _check_kp_replies_inner()
    finally:
        _KP_REPLY_LOCK.release()


def _kp_rows():
    """Строки таблицы «ЗапросыКП» (через listjson)."""
    tmp = os.path.join(STATE_DIR, "_kp_list.json")
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            f.write("{}")
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                            "-File", KP_DB_SCRIPT, "-JsonPath", tmp, "-Action", "listjson"],
                           capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=120)
        if r.returncode == 0 and (r.stdout or "").strip():
            return json.loads(r.stdout)
        return []
    except Exception as e:
        log("kp rows error: " + str(e))
        return []
    finally:
        try:
            os.remove(tmp)
        except Exception:
            pass


def _kp_pending_threads():
    return {(r.get("thread") or "") for r in _kp_rows()
            if r.get("status") == "Отправлен" and r.get("thread")}


def _gmail_msg_body(msg_id):
    """Текст письма по id (через google_api)."""
    if not GMAIL_SCRIPT:
        return "", ""
    try:
        r = subprocess.run([sys.executable, GMAIL_SCRIPT, "gmail", "get", msg_id],
                           capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=90)
        if r.returncode == 0 and (r.stdout or "").strip():
            d = json.loads(r.stdout)
            if isinstance(d, list) and d:
                d = d[0]
            return d.get("body") or "", (d.get("date") or "")
    except Exception as e:
        log("gmail get error: " + str(e))
    return "", ""


def _short_date(raw):
    try:
        from email.utils import parsedate_to_datetime
        return parsedate_to_datetime(raw).astimezone().strftime("%d.%m.%Y %H:%M")
    except Exception:
        return raw or ""


def rebuild_kp_doc(req_num):
    """Пересобирает Word-файл с ответами по заявке req_num."""
    rows = [r for r in _kp_rows() if (r.get("req") or 0) == req_num]
    if not rows:
        return None
    threads = {}
    need = {r.get("thread") for r in rows if r.get("thread")}
    if need and _smtp_settings():
        found = _imap_find(_smtp_settings(), need)
        for tid, msgs in found.items():
            threads[tid] = [{"date_h": m["date_h"], "from": m["from"],
                             "subject": m["subject"], "body": m["body"]} for m in msgs]
    elif need and GMAIL_SCRIPT:
        try:
            r = subprocess.run([sys.executable, GMAIL_SCRIPT, "gmail", "search",
                                'subject:"Запрос КП"', "--max", "80"],
                               capture_output=True, text=True, encoding="utf-8",
                               errors="replace", timeout=120)
            msgs = json.loads(r.stdout or "[]") if r.returncode == 0 else []
        except Exception as e:
            log("kp doc search error: " + str(e))
            msgs = []
        for m in msgs:
            tid = m.get("threadId") or ""
            if tid not in need:
                continue
            body, _d = _gmail_msg_body(m.get("id"))
            body = "\n".join(x for x in (body or "").split("\n")
                              if not x.strip().startswith(">")).strip()
            threads.setdefault(tid, []).append({
                "date_h": _short_date(m.get("date")),
                "from": m.get("from") or "",
                "subject": m.get("subject") or "",
                "body": body,
            })
        for tid in threads:
            threads[tid].sort(key=lambda x: x["date_h"])

    file_name = rows[0].get("file") or ""
    created = time.strftime("%d.%m.%Y")
    try:
        path = kp_replies_doc.build(BASE, req_num, file_name, created, rows, threads)
        log("файл ответов поставщиков: " + os.path.basename(path))
        return path
    except Exception as e:
        log("kp doc build error: " + str(e))
        return None


def _check_kp_replies_inner():
    if _smtp_settings():
        return _kp_replies_via_imap()
    if not GMAIL_SCRIPT:
        return 0
    try:
        r = subprocess.run([sys.executable, GMAIL_SCRIPT, "gmail", "search",
                            'subject:"Запрос КП"', "--max", "80"],
                           capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=120)
        if r.returncode != 0:
            log("kp replies: gmail error " + (r.stderr or "")[-120:])
            return 0
        msgs = json.loads(r.stdout or "[]")
    except Exception as e:
        log("kp replies error: " + str(e))
        return 0

    pending = _kp_pending_threads()
    if not pending:
        return 0

    updated = 0
    updated_threads = []
    for m in msgs:
        labels = m.get("labels") or []
        if "INBOX" not in labels:
            continue
        tid = m.get("threadId") or ""
        if not tid or tid not in pending:
            continue
        payload = {"thread_id": tid, "from_addr": (m.get("from") or "")[:240],
                   "date": m.get("date") or ""}
        tmp = os.path.join(STATE_DIR, "_kp_reply.json")
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False)
            rr = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                                 "-File", KP_DB_SCRIPT, "-JsonPath", tmp, "-Action", "reply"],
                                capture_output=True, text=True, encoding="utf-8",
                                errors="replace", timeout=120)
            if "REPLY ok" in (rr.stdout or ""):
                updated += 1
                updated_threads.append((tid, (m.get("snippet") or "").strip()))
        except Exception as e:
            log("kp reply mark error: " + str(e))
        finally:
            try:
                os.remove(tmp)
            except Exception:
                pass
    all_rows = _kp_rows()
    answered_reqs = {r.get("req") for r in all_rows if r.get("status") == "Получен ответ"}
    if updated:
        log("ответов КП зафиксировано: " + str(updated))
        send_kp_notification(updated_threads)
    for req_num in sorted(x for x in answered_reqs if x):
        rows = [r for r in all_rows if (r.get("req") or 0) == req_num]
        created = time.strftime("%d.%m.%Y")
        path = kp_replies_doc.doc_path(BASE, req_num, (rows[0].get("file") if rows else ""), created)
        if updated or not os.path.exists(path):
            rebuild_kp_doc(req_num)
    return updated


def process_requisition(tg, chat_id, path, file_name=""):
    name_for_db = file_name or os.path.basename(path)
    header = {"dept": "", "applicant": "", "date": "", "due": "", "contact": ""}
    items, errors = [], []
    try:
        items, errors, header = requisition.parse_requisition_full(path)
    except Exception as e:
        log("requisition parse error: " + str(e))
        errors = ["не удалось прочитать файл"]

    # --- проверка ТЗ до любого поиска ---
    problems = []
    for idx, it in enumerate(items, 1):
        probs = validate_item(it)
        if probs:
            problems.append((idx, it, probs))

    # --- учёт заявки в базе: запись создаётся при каждом присланном .docx ---
    counts = counts_by_kind(items)
    status = "Принята" if (items and not errors and not problems) else "Отправлена на доработку"
    try:
        save_json(REQ_CTX_PATH, {"file": name_for_db, "header": header, "counts": counts})
    except Exception as e:
        log("req ctx save error: " + str(e))
    ok_db, info_db = save_requisition_record(name_for_db, header, counts, status)
    if ok_db:
        num_line = next((x for x in info_db.splitlines() if "OK number=" in x), info_db.splitlines()[0])
        log("заявка в базе: " + num_line + " | " + status)
        m_num = re.search(r"OK number=(\d+)", info_db)
        if m_num:
            try:
                req = load_json(REQ_CTX_PATH, {}) or {}
                req["number"] = int(m_num.group(1))
                save_json(REQ_CTX_PATH, req)
            except Exception:
                pass

    if errors:
        msg = ("⚠️ *Заявка заполнена с ошибками.* Исправьте и пришлите снова:\n\n"
               + "\n".join("• " + esc(e) for e in errors))
        tg.send(chat_id, msg, reply_markup=main_menu())
        return
    if not items:
        tg.send(chat_id, "⚠️ В заявке нет заполненных позиций. Заполните таблицу и пришлите снова.",
                reply_markup=main_menu())
        return

    if problems:
        lines = ["⚠️ *Заявка требует уточнения*", ""]
        for idx, it, probs in problems:
            lines.append("*Позиция " + str(idx) + ": " + esc(it["name"]) + " — " + esc(it["qty"]) + "*")
            lines.append("ТЗ: " + esc(it["tz"])[:160])
            for pr in probs:
                lines.append("   • " + esc(pr))
            lines.append("")
        lines.append("Поставщики не подбираются, пока ТЗ не уточнено. "
                     "Исправьте эти позиции в заявке и пришлите файл снова.")
        tg.send(chat_id, "\n".join(lines), reply_markup=main_menu())
        return

    save_json(LASTREQ_PATH, items)
    tg.send(chat_id, "✅ Заявка корректна: " + str(len(items)) + " позиций. Ищу поставщиков в базе…")

    ctx = {"items": items, "groups": {}}
    store = _kp_store()
    chat_state = store.setdefault(str(chat_id), {})
    chat_state.update({"sel": {}, "msg": {}, "sent": {}, "total": len(items)})
    for idx, it in enumerate(items):
        try:
            text, groups = item_report(it)
            ctx["groups"][str(idx)] = [{
                "supplier": g["supplier"],
                "email": ((g.get("items") or [{}])[0].get("email") or ""),
                "contact": g.get("contact", ""), "link": g.get("link", ""),
                "country": g.get("country", ""),
            } for g in groups[:MAX_BTN]]
            chat_state["sel"][str(idx)] = []
            tg.send(chat_id, text)
            kbk = kp_selection_kb(idx, groups, [])
            res = tg.api("sendMessage", chat_id=chat_id,
                         text="⬇️ Отметьте поставщиков для запроса КП (можно нескольких):",
                         parse_mode="Markdown", reply_markup=kbk or "",
                         disable_web_page_preview="true")
            try:
                chat_state["msg"][str(idx)] = res["result"]["message_id"]
            except Exception:
                pass
        except Exception as e:
            log("item report error: " + str(e))
            tg.send(chat_id, "⚠️ Ошибка по позиции «" + esc(it["name"]) + "».")
    all_ctx = load_json(REPORT_CTX_PATH, {}) or {}
    all_ctx[str(chat_id)] = ctx
    save_json(REPORT_CTX_PATH, all_ctx)
    store[str(chat_id)] = chat_state
    save_json(KP_SEL_PATH, store)
    tg.send(chat_id, "Выберите поставщиков кнопками под отчётом и нажмите «📨 Разослать КП». "
                     "«Готово» придёт после отправки писем.", reply_markup=main_menu())


def send_email(to, subject, body, cc=None):
    """Отправляет письмо: SMTP привязанного ящика, иначе Gmail API. Возвращает (ok, info)."""
    st = _smtp_settings()
    if st:
        return _send_smtp(st, to, subject, body, cc)
    if not GMAIL_SCRIPT:
        return False, "почта не привязана (и gmail_script не настроен)"
    cmd = [sys.executable, GMAIL_SCRIPT, "gmail", "send",
           "--to", to or "", "--subject", subject or "", "--body", body or ""]
    if cc:
        cmd += ["--cc", cc]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
        out = (r.stdout or "") + (r.stderr or "")
        return (r.returncode == 0), out.strip()[-400:]
    except Exception as e:
        return False, str(e)


def require_email(g, tg, chat_id):
    email = (g.get("email") or "").strip()
    return email


def handle_kp_choice(tg, state, chat_id, item_idx, sup_idx):
    ctx_all = load_json(REPORT_CTX_PATH, {})
    ctx = ctx_all.get(str(chat_id))
    if not ctx or str(item_idx) not in ctx.get("groups", {}):
        tg.send(chat_id, "Контекст заявки устарел. Пришлите заявку заново.", reply_markup=main_menu())
        return
    groups = ctx["groups"][str(item_idx)]
    if sup_idx >= len(groups):
        tg.send(chat_id, "Поставщик не найден в отчёте.", reply_markup=main_menu())
        return
    g = groups[sup_idx]
    item = ctx["items"][item_idx]
    subj, body = build_kp_letter(item, g["supplier"])
    email = (g.get("email") or "").strip()
    if not email:
        # нет email — присылаем письмо в чат для ручной отправки
        tg.send(chat_id,
                f"У «{esc(g['supplier'])}» нет email в базе (только {esc(g['contact'])}).\n"
                f"Вот готовое письмо — отправьте вручную:\n\n*{esc(subj)}*\n\n{esc(body)}")
        return
    tg.send(chat_id, f"✉️ Отправляю КП в «{g['supplier']}» ({email}) с копией вам…")
    ok, info = send_email(email, subj, body, cc=OWNER_EMAIL)
    if ok:
        copy_line = ("\n• Копия: " + OWNER_EMAIL) if OWNER_EMAIL else ""
        tg.send(chat_id, f"✅ Письмо отправлено:\n• Кому: {email}{copy_line}\n"
                         f"• Тема: {esc(subj)}", reply_markup=main_menu())
    else:
        tg.send(chat_id, f"❌ Не удалось отправить почту.\n{esc(info)}\n\n"
                         f"Проверьте доступ к Gmail (нужна авторизация). Письмо ниже для ручной отправки:\n\n"
                         f"*{esc(subj)}*\n\n{esc(body)}")


def send_kp(tg, state, chat_id):
    """Формирует и отправляет письма КП по последней заявке получателю из config."""
    items = load_json(LASTREQ_PATH, [])
    if not items:
        tg.send(chat_id, "Нет заявки для КП. Сначала пришлите заполненную заявку (.docx).", reply_markup=main_menu())
        return
    dest = kp_chat_id(state)
    if not dest:
        tg.send(chat_id,
                f"⚠️ Получатель КП @{state.kp_recipient} ещё не запускал бота.\n"
                f"Попросите его открыть этого бота в Telegram и нажать /start — после этого письма КП "
                f"будут уходить ему автоматически.", reply_markup=main_menu())
        return
    sent = 0
    for it in items:
        subject, body = build_kp_letter(it, "")
        msg = f"📧 *Письмо поставщику*\n*Тема:* {esc(subject)}\n\n{esc(body)}"
        tg.send(dest, msg)
        sent += 1
    tg.send(dest, f"📬 Выше — {sent} запрос(ов) КП по заявке на {len(items)} позиций.", reply_markup=main_menu())
    tg.send(chat_id, f"✅ Отправлено {sent} писем КП получателю @{state.kp_recipient}.", reply_markup=main_menu())


def send_kp_for_item(tg, chat_id, item_idx):
    """Рассылает КП по выбранным поставщикам одной позиции."""
    store = _kp_store()
    ch = store.get(str(chat_id)) or {}
    ctx = load_json(REPORT_CTX_PATH, {}).get(str(chat_id)) or {}
    groups = (ctx.get("groups") or {}).get(item_idx, [])
    items = ctx.get("items") or []
    sel = (ch.get("sel") or {}).get(item_idx, [])
    if not sel:
        tg.send(chat_id, "Не выбран ни один поставщик. Отметьте кнопками и нажмите «📨 Разослать КП».")
        return
    try:
        item = items[int(item_idx)]
    except Exception:
        tg.send(chat_id, "Контекст заявки устарел. Пришлите заявку заново.", reply_markup=main_menu())
        return

    sent_ok = 0
    manual = []
    for si in sorted(sel):
        if si >= len(groups):
            continue
        g = groups[si]
        subj, body = build_kp_letter(item, g["supplier"])
        target = (g.get("email") or "").strip()
        if not target:
            manual.append((g["supplier"], subj, body))
            continue
        ok, info = send_email(target, subj, body)
        if ok:
            sent_ok += 1
            save_kp_record(item, g["supplier"], g.get("email", ""), subj, _thread_id(info))
        else:
            log("kp send failed " + g["supplier"] + ": " + str(info)[:160])
            manual.append((g["supplier"], subj, body))

    if sent_ok:
        ch.setdefault("sent", {})[item_idx] = True
        if not ch.get("kp_recorded"):
            req = load_json(REQ_CTX_PATH, {}) or {}
            ok_db, info_db = save_requisition_record(
                req.get("file", ""), req.get("header", {}), req.get("counts", {}), "КП отправлены")
            if ok_db:
                ch["kp_recorded"] = True
                num_line = next((x for x in info_db.splitlines() if "OK number=" in x), "")
                log("заявка в базе: " + num_line + " | КП отправлены")
        store[str(chat_id)] = ch
        save_json(KP_SEL_PATH, store)
        try:
            kbk = kp_selection_kb(int(item_idx), groups, sel, sent=True)
            mid = (ch.get("msg") or {}).get(item_idx)
            if mid:
                tg.api("editMessageReplyMarkup", chat_id=chat_id, message_id=mid, reply_markup=kbk)
        except Exception as e:
            log("edit markup error: " + str(e))

    # неотправленные письма сохраняем на диск, чтобы ничего не терялось
    saved_paths = []
    if manual:
        try:
            out_dir = OUTGOING_KP_DIR
            os.makedirs(out_dir, exist_ok=True)
            for sup, subj, body in manual:
                safe = re.sub(r"[^\w\dа-яА-ЯёЁ]+", "_", sup)[:40]
                fp = os.path.join(out_dir, time.strftime("%Y-%m-%d_%H%M_") + safe + ".txt")
                with open(fp, "w", encoding="utf-8") as f:
                    f.write("Кому: " + (KP_MAIL_TO or "email поставщика (см. отчёт)") + "\nТема: " + subj + "\n\n" + body)
                saved_paths.append(os.path.basename(fp))
            log("письма сохранены в файлы: " + str(len(saved_paths)))
        except Exception as e:
            log("save letters error: " + str(e))

    lines = ["📨 По позиции «" + esc(item["name"]) + "»:"]
    if sent_ok:
        lines.append("✅ КП отправлено поставщикам: " + str(sent_ok))
    if manual:
        lines.append("⚠️ Не отправлено (нет email или ошибка): " + str(len(manual)))
        for sup, subj, body in manual[:3]:
            lines.append("   • " + esc(sup))
        if saved_paths:
            lines.append("Сохранены в папку «Исходящие_КП»: " + str(len(saved_paths)) + " файл(ов).")
    if sent_ok:
        sender = company_email() or "привязанного ящика"
        lines.append("Отправитель: " + sender + " → письма ушли на email поставщиков (по одному письму).")
    tg.send(chat_id, "\n".join(lines))

    total = int(ch.get("total") or 1)
    if len(ch.get("sent") or {}) >= total:
        tg.send(chat_id, "🏁 Готово: запросы КП отправлены поставщикам по всем позициям заявки.",
                reply_markup=main_menu())


# ==================== ПАРСЕРЫ КАТАЛОГОВ (мониторинг) ====================
def scrape_elcat():
    h = fetch("https://el-cat.com/silicon-wafers-products.htm")
    out = {}
    for rid, body in re.findall(r"<tr id='row(\d+)'>(.*?)</tr>", h, re.S):
        tds = re.findall(r"<td[^>]*>(.*?)</td>", body, re.S)
        if len(tds) < 11:
            continue
        price = strip_tags(tds[3])
        if "$" not in price:
            continue
        item = strip_tags(tds[1])
        out[item] = {"name": f"{strip_tags(tds[4])}, {strip_tags(tds[6])}, {strip_tags(tds[7])} um",
                     "price": price, "qty": strip_tags(tds[2]),
                     "diam": strip_tags(tds[6]), "material": strip_tags(tds[4]),
                     "resistivity": strip_tags(tds[10])}
    return out


def scrape_atomfair():
    h = fetch("https://atomfair.com/shop")
    out = {}
    for m in re.finditer(r'href="(https://atomfair\.com/product/[^"]+)"[^>]*>(.*?)</a>', h, re.S):
        url, inner = m.group(1), strip_tags(m.group(2))
        if not inner or len(inner) < 6:
            continue
        key = url.rstrip("/").split("/")[-1][:80]
        if key in out:
            continue
        out[key] = {"name": inner[:120], "price": "", "url": url}
    return out


SCRAPERS = {"elcat": scrape_elcat, "atomfair": scrape_atomfair}
SUPPLIER_LABEL = {"elcat": "EL-CAT", "atomfair": "Atomfair"}


# ==================== МОНИТОРИНГ ====================
def diff_snapshot(old, new):
    changes = {}
    for sup, items in new.items():
        old_items = old.get(sup, {})
        new_keys = set(items) - set(old_items)
        gone_keys = set(old_items) - set(items)
        price_up, price_dn, qty_chg = [], [], []
        for k in set(items) & set(old_items):
            op, np_ = parse_price(old_items[k].get("price")), parse_price(items[k].get("price"))
            if op is not None and np_ is not None and np_ != op:
                rec = {"item": k, "name": items[k].get("name", k), "old": old_items[k]["price"], "new": items[k]["price"]}
                (price_up if np_ > op else price_dn).append(rec)
            oq, nq = old_items[k].get("qty"), items[k].get("qty")
            if oq and nq and oq != nq:
                qty_chg.append({"item": k, "name": items[k].get("name", k), "old": oq, "new": nq})
        if new_keys or gone_keys or price_up or price_dn or qty_chg:
            changes[sup] = {"new": [{"item": k, **items[k]} for k in sorted(new_keys)],
                            "gone": [{"item": k, **old_items[k]} for k in sorted(gone_keys)],
                            "price_up": price_up, "price_down": price_dn, "qty": qty_chg}
    return changes


def format_change_message(changes):
    if not changes:
        return None
    parts = ["🔔 *Обновление по кремниевым позициям*\n"]
    for sup, c in changes.items():
        lines = [f"*{SUPPLIER_LABEL.get(sup, sup)}*"]
        if c["new"]:
            lines.append(f"➕ Новые: {len(c['new'])}")
            for it in c["new"][:8]:
                lines.append(f"   • {it.get('name','')[:60]} — {it.get('price','')}")
            if len(c["new"]) > 8:
                lines.append(f"   … и ещё {len(c['new'])-8}")
        if c["price_down"]:
            lines.append(f"🔻 Подешевели: {len(c['price_down'])}")
            for it in c["price_down"][:6]:
                lines.append(f"   • {it['name'][:50]}: {it['old']} → {it['new']}")
        if c["price_up"]:
            lines.append(f"🔺 Подорожали: {len(c['price_up'])}")
            for it in c["price_up"][:6]:
                lines.append(f"   • {it['name'][:50]}: {it['old']} → {it['new']}")
        if c["qty"]:
            lines.append(f"📦 Изм. кол-во: {len(c['qty'])}")
            for it in c["qty"][:6]:
                lines.append(f"   • {it['name'][:50]}: {it['old']} → {it['new']}")
        if c["gone"]:
            lines.append(f"➖ Пропали: {len(c['gone'])}")
            for it in c["gone"][:6]:
                lines.append(f"   • {it.get('name','')[:60]}")
        parts.append("\n".join(lines))
    parts.append(f"\n_Время: {time.strftime('%d.%m.%Y %H:%M')}_")
    return "\n\n".join(parts)


STANDARD_DIAMS = [50.8, 76.2, 100.0, 125.0, 150.0, 200.0, 300.0]


def _snap_diam(v):
    """Приводит диаметр к стандартному ряду (8" -> 200, 12" -> 300)."""
    if v is None:
        return None
    for d in STANDARD_DIAMS:
        if abs(v - d) <= 5.0:
            return d
    return round(v, 1)


def _parse_diam(text):
    """'12"' / '300mm' / '200 mm' -> мм (float) или None."""
    t = (text or "").strip().lower()
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*(mm|мм)", t)
    if m:
        return _snap_diam(float(m.group(1).replace(",", ".")))
    m = re.search(r'(\d+(?:[.,]\d+)?)\s*"', t)
    if m:
        return _snap_diam(float(m.group(1).replace(",", ".")) * 25.4)
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*(?:inch|in)\b", t)
    if m:
        return _snap_diam(float(m.group(1).replace(",", ".")) * 25.4)
    return None


def _parse_thk(text):
    """'775 ±5 um' -> 0.775 мм."""
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*(?:±\s*\d+\s*)?(um|µm|мкм)", text or "", re.I)
    if m:
        return round(float(m.group(1).replace(",", ".")) / 1000, 3)
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*(mm|мм)", text or "", re.I)
    if m:
        return float(m.group(1).replace(",", "."))
    return None


def _cond_from_material(material):
    m = (material or "").lower()
    if m.startswith("p-type") or "p-type" in m:
        return "P-type (Boron, B)"
    if m.startswith("n-type") or "n-type" in m:
        return "N-type (Phosphorus, P)"
    if "intrinsic" in m or "undoped" in m:
        return "Intrinsic (нелегированный)"
    return ""


def _elcat_index(records):
    """Индекс записей data.json по номеру позиции EL-CAT."""
    idx = {}
    for i, r in enumerate(records):
        m = re.search(r"поз\.\s*(\d+)", r.get("name", ""))
        if m:
            idx[m.group(1)] = i
    return idx


def sync_database(changes):
    """Переносит изменения каталога EL-CAT в data.json (база пластин).
    Новые позиции добавляются, изменившиеся цены обновляются.
    Возвращает {'added': n, 'updated': n}."""
    if not changes:
        return {"added": 0, "updated": 0}
    records = load_data()
    idx = _elcat_index(records)
    added = updated = 0

    for item in changes.get("elcat", {}).get("new", []):
        key = str(item.get("item", "")).strip()
        if not key or key in idx:
            continue
        diam = _parse_diam(item.get("diam")) or _parse_diam(item.get("name"))
        thk = _parse_thk(item.get("name"))
        material = item.get("material", "")
        records.append({
            "name": f"Si-пластина {diam:g} мм {material}, поз.{key}".replace("  ", " ").strip() if diam
                    else f"Si-пластина {material}, поз.{key}",
            "diam": diam or 0, "thk": thk or 0,
            "purity": f"CZ; ρ={item.get('resistivity', '')}; {material}",
            "cond": _cond_from_material(material),
            "supplier": "EL-CAT Inc.",
            "link": "https://el-cat.com/silicon-wafers-products.htm",
            "contact": "+1 201-444-7343",
            "note": item.get("name", ""),
            "addr": "80 Railroad Ave., Ridgefield Park, NJ 07660, USA",
            "foreign": "Да", "lead": "Склад США; поставка обычно 2–6 нед. (по позиции)",
            "dcost": "Оплачивает покупатель (междунар. доставка)",
            "price": item.get("price", ""),
            "country": "США", "email": "el-cat@el-cat.com",
        })
        idx[key] = len(records) - 1
        added += 1

    for group in ("price_up", "price_down"):
        for chg in changes.get("elcat", {}).get(group, []):
            key = str(chg.get("item", "")).strip()
            i = idx.get(key)
            if i is None:
                continue
            records[i]["price"] = chg.get("new", "")
            updated += 1

    if added or updated:
        save_json(DATA_PATH, records)
        log(f"БД пластин обновлена: добавлено {added}, изменено цен {updated}")
    return {"added": added, "updated": updated}


def _diff_positions(old_items, new_items):
    """Сравнивает позиции каталога. Возвращает (детали для журнала, изменения для базы)."""
    details = []
    changes = {"new": [], "gone": [], "price_up": [], "price_down": [], "qty": []}
    for k in sorted(set(new_items) - set(old_items)):
        it = new_items[k]
        changes["new"].append({"item": k, **it})
        details.append(f"новая позиция: {it.get('name', '')[:70]} — {it.get('price', '')}")
    for k in sorted(set(old_items) - set(new_items)):
        it = old_items[k]
        changes["gone"].append({"item": k, **it})
        details.append(f"позиция снята с каталога: {it.get('name', '')[:70]}")
    for k in sorted(set(new_items) & set(old_items)):
        o, n = old_items[k], new_items[k]
        op, np_ = parse_price(o.get("price")), parse_price(n.get("price"))
        if op is not None and np_ is not None and np_ != op:
            grp = "price_up" if np_ > op else "price_down"
            changes[grp].append({"item": k, "name": n.get("name", k),
                                 "old": o.get("price", ""), "new": n.get("price", "")})
            word = "цена выросла" if np_ > op else "цена снизилась"
            details.append(f"{word}: {n.get('name', '')[:55]} {o.get('price', '')} → {n.get('price', '')}")
        oq, nq = o.get("qty"), n.get("qty")
        if oq and nq and oq != nq:
            changes["qty"].append({"item": k, "name": n.get("name", k), "old": oq, "new": nq})
            details.append(f"изменилось количество: {n.get('name', '')[:55]} {oq} → {nq}")
    return details[:40], changes


def supplier_registry():
    """Все поставщики базы: имя -> {link, kinds}."""
    reg = {}
    sources = ((load_data(), "Пластины"), (load_packages(), "Корпуса"),
               (load_chemicals(), "Химикаты"), (load_transistors(), "Транзисторы"))
    for recs, kind in sources:
        for r in recs:
            name = (r.get("supplier") or "").strip()
            if not name:
                continue
            e = reg.setdefault(name, {"link": "", "kinds": []})
            if kind not in e["kinds"]:
                e["kinds"].append(kind)
            link = (r.get("link") or "").strip()
            if link and not e["link"]:
                e["link"] = link
    return reg


def _page_sig(html_text):
    txt = re.sub(r"\s+", " ", strip_tags(html_text or "")).strip().lower()
    return hashlib.sha1(txt.encode("utf-8", "ignore")).hexdigest(), len(txt)


def audit_suppliers(progress=None):
    """Проверка всех поставщиков базы. Сравнение с последней контрольной точкой."""
    reg = supplier_registry()
    old = load_json(AUDIT_PATH, {})
    new_cp = {}
    checked = unreachable = no_link = 0
    changed = []
    elcat_changes = {"new": [], "gone": [], "price_up": [], "price_down": [], "qty": []}
    names = sorted(reg)

    for i, name in enumerate(names, 1):
        info = reg[name]
        link = info["link"]
        entry = {"kinds": info["kinds"], "link": link}
        if not link:
            entry["status"] = "no_link"
            new_cp[name] = entry
            no_link += 1
            if progress:
                progress(i, len(names))
            continue

        try:
            if "el-cat.com" in link:
                items = scrape_elcat()
                entry.update(status="ok", items=items)
                prev_items = (old.get(name) or {}).get("items") or {}
                if prev_items:
                    details, ch = _diff_positions(prev_items, items)
                    if details:
                        changed.append({"supplier": name, "kinds": info["kinds"], "details": details})
                        for k in ("new", "gone", "price_up", "price_down", "qty"):
                            elcat_changes[k].extend(ch[k])
                checked += 1
            else:
                page = fetch(link, timeout=12)
                sig, ln = _page_sig(page)
                entry.update(status="ok", hash=sig, length=ln)
                prev = old.get(name) or {}
                if prev.get("hash") and prev["hash"] != sig:
                    changed.append({"supplier": name, "kinds": info["kinds"],
                                    "details": ["страница каталога изменилась — "
                                                "требуется сверка характеристик вручную "
                                                "(автоматический разбор полей недоступен)"]})
                checked += 1
        except Exception as e:
            entry["status"] = "unreachable"
            entry["error"] = str(e)[:120]
            unreachable += 1

        new_cp[name] = entry
        if progress:
            progress(i, len(names))

    first_run = not old
    save_json(AUDIT_PATH, new_cp)

    if not first_run and elcat_changes["new"]:
        try:
            sync_database({"elcat": elcat_changes})
        except Exception as e:
            log(f"sync_database error: {e}")

    record = {
        "date": time.strftime("%d.%m.%Y %H:%M"),
        "checked": checked, "unreachable": unreachable, "no_link": no_link,
        "first_run": first_run,
        "changed": changed,
    }
    hist = load_json(CHANGES_LOG_PATH, [])
    hist.insert(0, record)
    hist = hist[:120]
    save_json(CHANGES_LOG_PATH, hist)
    try:
        docx_log.write_journal(JOURNAL_PATH, hist)
        log(f"журнал изменений обновлён: {JOURNAL_PATH}")
    except Exception as e:
        log(f"journal error: {e}")

    return {"record": record, "first_run": first_run,
            "total": len(names), "elcat_changes": elcat_changes}


def last_audit_time():
    hist = load_json(CHANGES_LOG_PATH, [])
    if not hist:
        return None
    return hist[0].get("date")


def run_check(tg, state, force_notify=True):
    old = load_json(SNAPSHOT_PATH, {})
    new = {}
    for sup in state.suppliers:
        fn = SCRAPERS.get(sup)
        if not fn:
            continue
        try:
            new[sup] = fn()
            log(f"{sup}: {len(new[sup])} позиций")
        except Exception as e:
            log(f"{sup}: ОШИБКА {e}")
    if not new:
        return {}
    if not old:
        save_json(SNAPSHOT_PATH, new)
        log("Первый снимок сохранён (уведомлений нет).")
        return {}
    changes = diff_snapshot(old, new)
    save_json(SNAPSHOT_PATH, new)
    try:
        sync_database(changes)
    except Exception as e:
        log(f"sync_database error: {e}")
    if changes and force_notify:
        msg = format_change_message(changes)
        if msg:
            for cid in state.subscribers:
                tg.send(cid, msg)
    return changes


# ==================== TELEGRAM ====================
class Tg:
    def __init__(self, token):
        self.token = token

    def api(self, method, **params):
        url = f"https://api.telegram.org/bot{self.token}/{method}"
        data = urllib.parse.urlencode(params).encode()
        req = urllib.request.Request(url, data=data)
        with build_opener().open(req, timeout=40) as r:
            return json.loads(r.read().decode())

    def send(self, chat_id, text, parse_mode="Markdown", reply_markup=None):
        try:
            chunks = [text[i:i+4000] for i in range(0, len(text), 4000)] or [text]
            for idx, chunk in enumerate(chunks):
                params = dict(chat_id=chat_id, text=chunk, parse_mode=parse_mode,
                              disable_web_page_preview="true")
                if reply_markup and idx == len(chunks) - 1:
                    params["reply_markup"] = reply_markup
                last_err = None
                for attempt in range(3):
                    try:
                        self.api("sendMessage", **params)
                        last_err = None
                        break
                    except Exception as e:
                        last_err = e
                        time.sleep(1.2 * (attempt + 1))
                if last_err:
                    raise last_err
                time.sleep(0.35)
            return True
        except Exception as e:
            log(f"send error: {e}")
            return False

    def answer_cb(self, cb_id, text=""):
        try:
            self.api("answerCallbackQuery", callback_query_id=cb_id, text=text)
        except Exception as e:
            log(f"answer_cb error: {e}")

    def download(self, file_id, dest):
        try:
            info = self.api("getFile", file_id=file_id)
            fp = info["result"]["file_path"]
            url = f"https://api.telegram.org/file/bot{self.token}/{fp}"
            with build_opener().open(url, timeout=60) as r:
                data = r.read()
            with open(dest, "wb") as f:
                f.write(data)
            return True
        except Exception as e:
            log(f"download error: {e}")
            return False

    def send_document(self, chat_id, path, caption="", reply_markup=None):
        """Отправляет файл в чат (multipart/form-data, только stdlib)."""
        CRLF = chr(13) + chr(10)
        try:
            boundary = "----Hermes" + str(int(time.time() * 1000))
            parts = []

            def field(name, value):
                head = ('--' + boundary + CRLF +
                        'Content-Disposition: form-data; name="' + str(name) + '"' + CRLF + CRLF)
                parts.append(head.encode("utf-8"))
                parts.append(str(value).encode("utf-8"))
                parts.append(CRLF.encode("utf-8"))

            field("chat_id", chat_id)
            if caption:
                field("caption", caption)
            if reply_markup:
                field("reply_markup", reply_markup)

            fname = os.path.basename(path)
            with open(path, "rb") as f:
                content = f.read()
            head = ('--' + boundary + CRLF +
                    'Content-Disposition: form-data; name="document"; filename="' +
                    fname + '"' + CRLF +
                    "Content-Type: application/vnd.openxmlformats-officedocument."
                    "wordprocessingml.document" + CRLF + CRLF)
            parts.append(head.encode("utf-8"))
            parts.append(content)
            parts.append((CRLF + "--" + boundary + "--" + CRLF).encode("utf-8"))

            body = b"".join(parts)
            ok = False
            for attempt in range(3):
                try:
                    req = urllib.request.Request(
                        "https://api.telegram.org/bot" + self.token + "/sendDocument",
                        data=body,
                        headers={"Content-Type": "multipart/form-data; boundary=" + boundary})
                    with build_opener().open(req, timeout=120) as r:
                        ok = json.loads(r.read().decode()).get("ok", False)
                    break
                except Exception as e:
                    log("send_document attempt " + str(attempt + 1) + " failed: " + str(e))
                    time.sleep(1.5 * (attempt + 1))
            log("send_document " + fname + ": ok=" + str(ok))
            return ok
        except Exception as e:
            log("send_document error: " + str(e))
            return False

def kb(rows):
    return json.dumps({"inline_keyboard": [
        [{"text": t, "callback_data": d} for (t, d) in row] for row in rows]})


def start_menu():
    """Стартовое меню: только кнопка Запустить."""
    return json.dumps({
        "keyboard": [[{"text": "🚀 Запустить"}]],
        "resize_keyboard": True,
        "is_persistent": True,
        "input_field_placeholder": "Нажмите «Запустить», чтобы начать",
    }, ensure_ascii=False)


def main_menu():
    """Полное меню функций (без кнопки Запустить)."""
    return json.dumps({
        "keyboard": [
            [{"text": "🔎 Поиск поставщика"}, {"text": "📄 Заявка"}],
            [{"text": "📨 Статусы запросов КП"}],
            [{"text": "🔒 Закрытие заявки"}],
            [{"text": "✉️ Моя почта"}, {"text": "🔄 Проверить обновления"}],
            [{"text": "❓ Помощь"}],
        ],
        "resize_keyboard": True,
        "is_persistent": True,
        "input_field_placeholder": "Выберите функцию",
    }, ensure_ascii=False)


def reply_menu(state, chat_id):
    """Меню под текущий статус сессии: активна — полное, иначе только Запустить."""
    until = state.session_until.get(chat_id, 0)
    return main_menu() if time.time() < until else start_menu()


def kb_materials():
    return kb([
        [("🔘 Пластины (кремний)", "m:plate")],
        [("📦 Корпуса для сборки", "m:package")],
        [("🧪 Химикаты", "m:chem")],
        [("⚡ Транзисторы", "m:trans")],
        [("❌ Отмена", "cancel")],
    ])


def kb_chem_purity():
    classes = chem_purity_classes()
    rows, row = [], []
    for i, c in enumerate(classes):
        row.append((c, f"cp:{i}"))
        if len(row) == 2:
            rows.append(row); row = []
    if row:
        rows.append(row)
    rows.append([("⬅️ Назад", "back:mat"), ("❌ Отмена", "cancel")])
    return kb(rows)


def kb_trans_materials():
    mats = trans_materials()
    rows = [[(m, f"tm:{i}")] for i, m in enumerate(mats)]
    rows.append([("⬅️ Назад", "back:mat"), ("❌ Отмена", "cancel")])
    return kb(rows)


def kb_trans_voltages(mat_idx):
    mat = trans_materials()[mat_idx]
    volts = trans_voltages(mat)
    rows, row = [], []
    for j, v in enumerate(volts):
        row.append((v, f"tv:{mat_idx}:{j}"))
        if len(row) == 3:
            rows.append(row); row = []
    if row:
        rows.append(row)
    rows.append([("Любое напряжение", f"tv:{mat_idx}:any")])
    rows.append([("⬅️ Назад", "back:trans"), ("❌ Отмена", "cancel")])
    return kb(rows)


def kb_trans_tc(mat_idx, v_idx):
    mat = trans_materials()[mat_idx]
    volt = None if v_idx == "any" else trans_voltages(mat)[int(v_idx)]
    tcs = trans_tc(mat, volt) if volt else sorted({r["tc"] for r in load_transistors()
                                                   if r.get("material") == mat and r.get("tc")})
    rows = [[(f"{t} Вт/(м·К)", f"tt:{mat_idx}:{v_idx}:{k}")] for k, t in enumerate(tcs)]
    rows.append([("Любая теплопроводность", f"tt:{mat_idx}:{v_idx}:any")])
    rows.append([("⬅️ Назад", f"back:volt:{mat_idx}"), ("❌ Отмена", "cancel")])
    return kb(rows)


def kb_diameters():
    dias = sorted({round(r["diam"]) for r in load_data()})
    rows, row = [], []
    for d in dias:
        row.append((f"{d} мм", f"d:{d}"))
        if len(row) == 3:
            rows.append(row); row = []
    if row:
        rows.append(row)
    rows.append([("⬅️ Назад", "back:mat"), ("❌ Отмена", "cancel")])
    return kb(rows)


def kb_conductivity(diameter, thickness):
    """Выбор типа проводимости после выбора толщины."""
    tpart = "any" if thickness is None else f"{thickness:g}"
    rows = [
        [("P-type (бор)", f"c:{diameter}:{tpart}:p")],
        [("N-type (фосфор)", f"c:{diameter}:{tpart}:n")],
        [("Intrinsic (без легирования)", f"c:{diameter}:{tpart}:i")],
        [("Любой тип", f"c:{diameter}:{tpart}:any")],
        [("⬅️ Назад", "back:dia"), ("❌ Отмена", "cancel")],
    ]
    return kb(rows)


def kb_thickness(diameter):
    thks = sorted({round(r["thk"], 3) for r in load_data() if abs(round(r["diam"]) - diameter) < 0.01})
    rows, row = [], []
    for t in thks:
        row.append((f"{t:g} мм", f"t:{diameter}:{t}"))
        if len(row) == 3:
            rows.append(row); row = []
    if row:
        rows.append(row)
    rows.append([("Любая толщина", f"t:{diameter}:any")])
    rows.append([("⬅️ Назад", "back:dia"), ("❌ Отмена", "cancel")])
    return kb(rows)


def kb_forms():
    forms = package_forms()
    rows, row = [], []
    for idx, f in enumerate(forms):
        row.append((f, f"f:{idx}"))
        if len(row) == 3:
            rows.append(row); row = []
    if row:
        rows.append(row)
    rows.append([("⬅️ Назад", "back:mat"), ("❌ Отмена", "cancel")])
    return kb(rows)


def kb_pins(form_idx):
    forms = package_forms()
    form = forms[form_idx]
    pins = package_pins(form)
    rows, row = [], []
    for p in pins:
        row.append((f"{p}", f"p:{form_idx}:{p}"))
        if len(row) == 4:
            rows.append(row); row = []
    if row:
        rows.append(row)
    rows.append([("Любое число выводов", f"p:{form_idx}:any")])
    rows.append([("⬅️ Назад", "back:form"), ("❌ Отмена", "cancel")])
    return kb(rows)


# ==================== ОБРАБОТКА ====================
WELCOME = ("👋 *Добро пожаловать в подбор материалов!*\n\n"
           "Я помогаю отделу закупок находить поставщиков и готовить запросы КП. "
           "Вот что умеет бот:\n\n"
           "🔎 *Поиск поставщика* — подбор по базе: пластины (диаметр, толщина, проводимость), "
           "корпуса (форм-фактор, выводы), химикаты (класс чистоты), транзисторы (материал, напряжение, теплопроводность).\n"
           "📄 *Заявка* — пришлите файл .docx, бот проверит и запустит поиск, а затем подготовит письма КП.\n"
           "🔄 *Проверить обновления* — статус базы и сверка всех поставщиков базы. "
           "Планово выполняется раз в месяц; изменения фиксируются в Word-журнале.\n"
           "❓ *Помощь* — эта справка.\n\n"
           "Выбирайте нужную кнопку ниже. Через час меню свернётся — "
           "снова нажмите «Запустить», чтобы начать заново.")


AUDIT_STATE = {"running": False}


def status_and_check(tg, state, chat_id):
    """Статус базы + проверка всех поставщиков. Сравнение с последней контрольной точкой."""
    total = len(supplier_registry())
    if AUDIT_STATE["running"]:
        tg.send(chat_id, "⏳ Проверка уже идёт — пришлю отчёт, как закончу.",
                reply_markup=main_menu())
        return

    tg.send(chat_id, f"⏳ Проверяю поставщиков из базы: {total} шт.\n"
                     "Это занимает несколько минут, отчёт придёт автоматически.",
            reply_markup=main_menu())

    def work():
        AUDIT_STATE["running"] = True
        try:
            res = audit_suppliers()
            rec = res["record"]
            replies = check_kp_replies()
            when = last_audit_time() or "только что"
            snap_size = len(load_json(AUDIT_PATH, {}))

            head = (f"📊 *Статус базы*\n"
                    f"🔘 Пластины: {len(load_data())}\n"
                    f"📦 Корпуса: {len(load_packages())}\n"
                    f"🧪 Химикаты: {len(load_chemicals())}\n"
                    f"⚡ Транзисторы: {len(load_transistors())}\n\n"
                    f"👁 Поставщиков в базе: {res['total']} (проверено контрольных точек: {snap_size})\n"
                    f"🕒 Последняя проверка: {when}\n"
                    f"⏱ Плановая проверка: раз в месяц\n"
                    + (f"📨 Новых ответов на запросы КП: {replies}\n" if replies else "")
                    + "\n")

            if res["first_run"]:
                tail = ("📌 Это была первая проверка — она зафиксировала контрольную точку. "
                        "Изменения начнут отслеживаться со следующей.")
            else:
                changed = rec["changed"]
                if not changed:
                    tail = "✅ Изменений нет — база соответствует контрольной точке."
                else:
                    n_new = len(res["elcat_changes"]["new"])
                    bits = [f"поставщиков с изменениями: {len(changed)}"]
                    if n_new:
                        bits.append(f"новых позиций в базе: {n_new}")
                    tail = ("✅ *Изменения зафиксированы:* " + ", ".join(bits) +
                            f".\n📄 Записано в журнал: {os.path.basename(JOURNAL_PATH)}")

            tg.send(chat_id, head + tail, reply_markup=main_menu())

            if not res["first_run"] and rec["changed"]:
                lines = []
                for ch in rec["changed"][:12]:
                    kinds = ", ".join(ch.get("kinds") or [])
                    lines.append(f"*{esc(ch['supplier'])}*" + (f" ({kinds})" if kinds else ""))
                    for d in (ch.get("details") or [])[:4]:
                        lines.append(f"   • {esc(d[:110])}")
                more = len(rec["changed"]) - 12
                if more > 0:
                    lines.append(f"… и ещё {more} поставщик(ов) — см. журнал.")
                tg.send(chat_id, "🔔 *Изменения с прошлой контрольной точки*\n\n" + "\n".join(lines),
                        reply_markup=main_menu())
        except Exception as e:
            log(f"audit error: {e}")
            tg.send(chat_id, "❌ Проверка не удалась. Попробуйте позже.",
                    reply_markup=main_menu())
        finally:
            AUDIT_STATE["running"] = False

    threading.Thread(target=work, daemon=True).start()


EMAIL_FLOW = {}


def email_status_text():
    st = _smtp_settings()
    cur = company_email()
    if cur and st:
        return ("✉️ *Почта для запросов КП*\n\n"
                "Привязанный ящик: *" + esc(cur) + "*\n"
                "Письма-запросы КП уходят поставщикам с этого адреса "
                "(" + esc(st["host"]) + ":" + str(st["port"]) + ").\n"
                "Ответы поставщиков бот читает через IMAP этого же ящика.")
    if cur:
        return ("✉️ *Почта для запросов КП*\n\nАдрес " + esc(cur) + " указан, но пароля нет — "
                "письма не отправляются.\nНажмите «✏️ Указать почту» и пришлите пароль приложения.")
    return ("✉️ *Почта для запросов КП*\n\nПочта не привязана — бот пока только сохраняет письма "
            "в папку reports/Исходящие_КП.\nНажмите «✏️ Указать почту», чтобы письма уходили "
            "поставщикам с вашего адреса.")


def email_menu(tg, chat_id):
    btn = [("✏️ Указать почту", "em:set"), ("🧪 Проверить подключение", "em:test")]
    if company_email():
        btn.append(("🗑 Отвязать почту", "em:unlink"))
    rows = [btn[:2]] + ([btn[2:3]] if len(btn) > 2 else []) + [[("❌ Закрыть", "cancel")]]
    tg.send(chat_id, email_status_text(), reply_markup=kb(rows))


def _save_mail_config(email_addr, password, host, port):
    c = _cfg()
    c.update({"company_email": email_addr, "smtp_user": email_addr, "smtp_password": password,
              "smtp_host": host, "smtp_port": int(port), "kp_mail_to": ""})
    save_json(CONFIG_PATH, c)
    try:
        os.chmod(CONFIG_PATH, 0o600)
    except Exception:
        pass
    _reload_mail_globals()


def handle_email_input(tg, chat_id, text, message_id=None):
    flow = EMAIL_FLOW.get(chat_id) or {}
    t = (text or "").strip()
    if t.lower() in ("отмена", "cancel", "/cancel"):
        EMAIL_FLOW.pop(chat_id, None)
        tg.send(chat_id, "Отменено.", reply_markup=main_menu())
        return
    if flow.get("step") == "email":
        if not re.match(r"^[^@\s]+@[^@\s]+\.[A-Za-zА-Яа-я]{2,}$", t) or len(t) > 120:
            tg.send(chat_id, "⚠️ Не похоже на адрес почты. Пример: zakupki@company.ru\n"
                             "Пришлите адрес ещё раз или «отмена».")
            return
        host = _guess_smtp_host(t)
        port = _guess_smtp_port(host)
        EMAIL_FLOW[chat_id] = {"step": "password", "email": t}
        tg.send(chat_id,
                "Адрес: *" + esc(t) + "*\nСервер: " + esc(host) + ":" + str(port) + "\n\n"
                "Теперь пришлите *пароль приложения* от этого ящика:\n"
                "• Gmail — «Пароли приложений» в настройках аккаунта Google;\n"
                "• Mail.ru — «Пароли для внешних приложений»;\n"
                "• Яндекс — «Пароли приложений» (Безопасность).\n\n"
                "Сообщение с паролем я удалю из чата. Для отмены — «отмена».")
        return
    if flow.get("step") == "password":
        addr = flow.get("email") or ""
        host = _guess_smtp_host(addr)
        port = _guess_smtp_port(host)
        pwd = t.replace(" ", "")
        if not pwd:
            tg.send(chat_id, "Пустой пароль. Пришлите пароль приложения или «отмена».")
            return
        try:
            srv = _smtp_connect(host, port, addr, pwd, timeout=20)
            try:
                srv.quit()
            except Exception:
                pass
        except Exception as e:
            log("smtp link error: " + str(e)[:200])
            tg.send(chat_id, "❌ Не удалось войти в ящик. Проверьте, что это *пароль приложения* "
                             "(не обычный пароль от почты) и что доступ по SMTP разрешён.\n"
                             "Пришлите пароль ещё раз или «отмена».")
            return
        _save_mail_config(addr, pwd, host, port)
        EMAIL_FLOW.pop(chat_id, None)
        if message_id:
            try:
                tg.api("deleteMessage", chat_id=chat_id, message_id=message_id)
            except Exception:
                pass
        tg.send(chat_id, "✅ Почта привязана: *" + esc(addr) + "*\n\n"
                         "Запросы КП теперь уходят поставщикам с этого адреса, "
                         "а ответы бот читает через IMAP этого ящика.", reply_markup=main_menu())
        return
    EMAIL_FLOW.pop(chat_id, None)


def handle_message(tg, state, chat_id, text, message_id=None):
    low = (text or "").strip().lower()

    def has(*kw):
        return any(k in low for k in kw)

    if low.startswith("/start") or has("запустить"):
        state.add_subscriber(chat_id)
        state.start_session(chat_id)
        tg.send(chat_id, WELCOME, reply_markup=main_menu())
        return

    # Любое действие вне активной сессии — просим нажать «Запустить»
    if not state.session_active(chat_id):
        tg.send(chat_id, "▶️ Сначала нажмите «🚀 Запустить», чтобы начать.",
                reply_markup=start_menu())
        return

    # продлеваем сессию при каждом действии
    state.start_session(chat_id)

    if chat_id in EMAIL_FLOW:
        handle_email_input(tg, chat_id, text, message_id)
        return

    if low.startswith(("/search", "/find", "/report")) or has("поиск", "подбор"):
        tg.send(chat_id, "Шаг 1. Что ищем?", reply_markup=kb_materials())
    elif low.startswith(("/chem", "/chemicals")) or has("химикат", "реактив"):
        tg.send(chat_id, "🧪 *Химикаты*. Выберите *класс чистоты*:", reply_markup=kb_chem_purity())
    elif low.startswith(("/trans", "/transistors")) or has("транзистор"):
        tg.send(chat_id, "⚡ *Транзисторы*. Шаг 1. Выберите *материал*:", reply_markup=kb_trans_materials())
    elif low.startswith(("/packages", "/package")) or has("корпус"):
        tg.send(chat_id, "Подбор корпусов. Выберите *форм-фактор*:", reply_markup=kb_forms())
    elif has("пластин", "кремни"):
        tg.send(chat_id, "Пластины. Шаг 2. Выберите *диаметр*:", reply_markup=kb_diameters())
    elif has("закрыт"):
        close_menu(tg, chat_id)
    elif low.startswith(("/email", "/mail")) or has("моя почта", "мой ящик", "привязать почт", "настроить почт"):
        email_menu(tg, chat_id)
    elif low.startswith(("/request", "/заявка", "/apply")) or has("заявк"):
        tg.send(chat_id,
                "📄 *Заявка на закупку*\n\n"
                "Отправляю шаблон заявки отдельным файлом — заполните его и пришлите "
                "обратно в этот чат как документ (*.docx*).\n\n"
                "Я проверю заполнение и, если всё корректно, начну поиск поставщиков "
                "и пришлю отчёт по каждой позиции.",
                reply_markup=main_menu())
        tmpl = TEMPLATE_REQUEST
        if os.path.exists(tmpl):
            tg.send_document(chat_id, tmpl,
                             caption="Шаблон заявки на закупку. Заполните и пришлите обратно.")
        else:
            tg.send(chat_id, "⚠️ Файл шаблона не найден — возьмите «Шаблон_заявка_на_закупку.docx» "
                             "из папки проекта.", reply_markup=main_menu())
    elif has("статус кп", "статусы кп", "статусы запросов", "статус запросов"):
        kp_status_menu(tg, chat_id)
    elif low.startswith(("/kp", "/кп")) or has("кп", "письм", "kp"):
        send_kp(tg, state, chat_id)
    elif low.startswith(("/check", "/status")) or has("проверить", "обновлен", "статус"):
        status_and_check(tg, state, chat_id)
    elif low.startswith("/list"):
        snap = load_json(SNAPSHOT_PATH, {})
        lines = [f"• {SUPPLIER_LABEL.get(s,s)}: {len(v)}" for s, v in snap.items()]
        tg.send(chat_id, "Отслеживается позиций:\n" + ("\n".join(lines) or "пока пусто"),
                reply_markup=main_menu())
    elif low.startswith("/help") or has("помощ"):
        tg.send(chat_id,
                "*Как пользоваться*\n"
                "• 🔎 Поиск поставщика — выбор пластин или корпусов\n"
                "• 🔘 Пластины — диаметр и толщина\n"
                "• 📦 Корпуса — форм-фактор и число выводов\n"
                "• 📄 Заявка — пришлите .docx, проверю и найду поставщиков\n"
                "• ✉️ КП — письма-запросы КП по последней заявке\n"
                "• 🔄 Проверить обновления — статус базы и сверка всех поставщиков "
                "(планово раз в месяц, изменения пишутся в Word-журнал)\n\n"
                "Команды: /search, /chem, /trans, /packages, /request, /check, /status",
                reply_markup=main_menu())
    else:
        tg.send(chat_id, "Выберите действие кнопкой внизу или введите /search.",
                reply_markup=main_menu())


def handle_callback(tg, chat_id, data, cb_id, state=None):
    try:
        # вне активной сессии просим нажать Запустить
        if state is not None and not state.session_active(chat_id):
            tg.answer_cb(cb_id, "Сначала нажмите Запустить")
            tg.send(chat_id, "▶️ Сначала нажмите «🚀 Запустить».", reply_markup=start_menu())
            return
        if state is not None:
            state.start_session(chat_id)
        parts = data.split(":")
        if data == "cancel":
            tg.answer_cb(cb_id, "Отменено")
            tg.send(chat_id, "Отменено. Начните заново: «🔎 Поиск поставщика».", reply_markup=main_menu())
            return
        if data == "em:set":
            tg.answer_cb(cb_id)
            EMAIL_FLOW[chat_id] = {"step": "email"}
            tg.send(chat_id, "Введите адрес почты, с которого будут уходить запросы КП поставщикам "
                             "(например, zakupki@company.ru).\nДля отмены — «отмена».")
            return
        if data == "em:test":
            tg.answer_cb(cb_id, "Проверяю…")
            st = _smtp_settings()
            if not st:
                tg.send(chat_id, "⚠️ Почта ещё не привязана — нажмите «✏️ Указать почту».",
                        reply_markup=kb([[("✏️ Указать почту", "em:set")], [("❌ Закрыть", "cancel")]]))
                return
            try:
                srv = _smtp_connect(st["host"], st["port"], st["user"], st["pwd"], timeout=20)
                try:
                    srv.quit()
                except Exception:
                    pass
                tg.send(chat_id, "✅ Подключение работает: " + esc(st["user"]) + " ("
                                 + esc(st["host"]) + ":" + str(st["port"]) + ").", reply_markup=main_menu())
            except Exception as e:
                tg.send(chat_id, "❌ Ошибка подключения: " + esc(str(e))[:200], reply_markup=main_menu())
            return
        if data == "em:unlink":
            c0 = _cfg()
            for k in ("company_email", "smtp_user", "smtp_password", "smtp_host", "smtp_port", "kp_mail_to"):
                c0[k] = ""
            save_json(CONFIG_PATH, c0)
            _reload_mail_globals()
            EMAIL_FLOW.pop(chat_id, None)
            tg.answer_cb(cb_id, "Отвязано")
            tg.send(chat_id, "Почта отвязана. Письма снова сохраняются в файлы reports/Исходящие_КП.",
                    reply_markup=main_menu())
            return
        if data == "back:mat":
            tg.answer_cb(cb_id)
            tg.send(chat_id, "Шаг 1. Что ищем?", reply_markup=kb_materials())
            return
        if data == "back:dia":
            tg.answer_cb(cb_id)
            tg.send(chat_id, "Выберите *диаметр*:", reply_markup=kb_diameters())
            return
        if data == "back:form":
            tg.answer_cb(cb_id)
            tg.send(chat_id, "Выберите *форм-фактор*:", reply_markup=kb_forms())
            return
        if parts[0] == "krclose":
            tg.answer_cb(cb_id, "Закрываю…")
            ctx = (load_json(CLOSE_CTX_PATH, {}) or {}).get(str(chat_id)) or {}
            fname = ctx.get(parts[1])
            if not fname:
                tg.send(chat_id, "Список устарел — нажмите «🔒 Закрытие заявки» ещё раз.",
                        reply_markup=main_menu())
                return
            ok, out = close_requisition(fname)
            if ok:
                tg.send(chat_id, f"🔒 Заявка «{esc(fname)}» закрыта.\n"
                                 f"В базе добавлена запись со статусом «Закрыта».",
                        reply_markup=main_menu())
            else:
                tg.send(chat_id, "⚠️ Не удалось закрыть заявку. Попробуйте ещё раз.",
                        reply_markup=main_menu())
            return
        if parts[0] == "kpst":
            tg.answer_cb(cb_id, "Готовлю отчёт…")
            kp_status_report(tg, chat_id, int(parts[1]))
            return
        if parts[0] == "kpsel":
            tg.answer_cb(cb_id)
            item_idx = parts[1]
            sup_idx = int(parts[2])
            store = _kp_store()
            ch = store.get(str(chat_id))
            if not ch:
                tg.send(chat_id, "Контекст заявки устарел. Пришлите заявку заново.", reply_markup=main_menu())
                return
            sel = ch.setdefault("sel", {}).setdefault(item_idx, [])
            if sup_idx in sel:
                sel.remove(sup_idx)
            else:
                sel.append(sup_idx)
            store[str(chat_id)] = ch
            save_json(KP_SEL_PATH, store)
            ctx = load_json(REPORT_CTX_PATH, {}).get(str(chat_id)) or {}
            groups = (ctx.get("groups") or {}).get(item_idx, [])
            kbk = kp_selection_kb(int(item_idx), groups, sel,
                                  sent=bool((ch.get("sent") or {}).get(item_idx)))
            mid = (ch.get("msg") or {}).get(item_idx)
            if mid and kbk:
                try:
                    tg.api("editMessageReplyMarkup", chat_id=chat_id, message_id=mid, reply_markup=kbk)
                except Exception as e:
                    log("edit markup error: " + str(e))
            return
        if parts[0] == "kpsend":
            tg.answer_cb(cb_id, "Отправляю…")
            send_kp_for_item(tg, chat_id, parts[1])
            return
        if parts[0] == "kp":
            tg.answer_cb(cb_id, "Готовлю КП…")
            handle_kp_choice(tg, None, chat_id, int(parts[1]), int(parts[2]))
            return
        if parts[0] == "m":
            tg.answer_cb(cb_id)
            if parts[1] == "plate":
                tg.send(chat_id, "Пластины. Шаг 2. Выберите *диаметр*:", reply_markup=kb_diameters())
            elif parts[1] == "chem":
                tg.send(chat_id, "🧪 *Химикаты*. Выберите *класс чистоты*:", reply_markup=kb_chem_purity())
            elif parts[1] == "trans":
                tg.send(chat_id, "⚡ *Транзисторы*. Шаг 1. Выберите *материал*:", reply_markup=kb_trans_materials())
            else:
                tg.send(chat_id, "Корпуса. Шаг 2. Выберите *форм-фактор*:", reply_markup=kb_forms())
            return
        if parts[0] == "back":
            tg.answer_cb(cb_id)
            if parts[1] == "trans":
                tg.send(chat_id, "⚡ *Транзисторы*. Шаг 1. Выберите *материал*:", reply_markup=kb_trans_materials())
            elif parts[1] == "volt":
                idx = int(parts[2])
                tg.send(chat_id, f"Материал: *{trans_materials()[idx]}*. Выберите *напряжение*:",
                        reply_markup=kb_trans_voltages(idx))
            return
        if parts[0] == "cp":
            tg.answer_cb(cb_id, "Ищу…")
            cls = chem_purity_classes()[int(parts[1])]
            recs = search_chemicals(cls)
            tg.send(chat_id, format_chem_report(recs, cls))
            tg.send(chat_id, "Новый поиск: «🔎 Поиск поставщика».", reply_markup=main_menu())
            return
        if parts[0] == "tm":
            tg.answer_cb(cb_id)
            idx = int(parts[1])
            tg.send(chat_id, f"Материал: *{trans_materials()[idx]}*. Шаг 2. Выберите *электрическую прочность*:",
                    reply_markup=kb_trans_voltages(idx))
            return
        if parts[0] == "tv":
            tg.answer_cb(cb_id)
            idx = int(parts[1])
            vidx = parts[2]
            mat = trans_materials()[idx]
            vlabel = "любое" if vidx == "any" else trans_voltages(mat)[int(vidx)]
            tg.send(chat_id, f"Материал: *{mat}*, напряжение: *{vlabel}*.\n"
                             "Шаг 3. Выберите *теплопроводность*:",
                    reply_markup=kb_trans_tc(idx, vidx))
            return
        if parts[0] == "tt":
            tg.answer_cb(cb_id, "Ищу…")
            idx = int(parts[1])
            vidx = parts[2]
            tcidx = parts[3]
            mat = trans_materials()[idx]
            volt = None if vidx == "any" else trans_voltages(mat)[int(vidx)]
            if tcidx == "any":
                tc = None
            else:
                pool = trans_tc(mat, volt) if volt else sorted({r["tc"] for r in load_transistors()
                                                               if r.get("material") == mat and r.get("tc")})
                tc = pool[int(tcidx)]
            recs = search_transistors(mat, volt, tc)
            tg.send(chat_id, format_trans_report(recs, mat, volt, tc))
            tg.send(chat_id, "Новый поиск: «🔎 Поиск поставщика».", reply_markup=main_menu())
            return
        if parts[0] == "d":
            tg.answer_cb(cb_id)
            diam = int(parts[1])
            tg.send(chat_id, f"Шаг 3. Диаметр: *{diam} мм*. Выберите *толщину*:", reply_markup=kb_thickness(diam))
            return
        if parts[0] == "t":
            tg.answer_cb(cb_id)
            diam = int(parts[1])
            thick = None if parts[2] == "any" else float(parts[2])
            tlabel = "любая" if thick is None else f"{thick:g} мм"
            tg.send(chat_id,
                    f"Диаметр: *{diam} мм*, толщина: *{tlabel}*.\nШаг 4. Выберите *тип проводимости*:",
                    reply_markup=kb_conductivity(diam, thick))
            return
        if parts[0] == "c":
            tg.answer_cb(cb_id, "Ищу…")
            diam = int(parts[1])
            thick = None if parts[2] == "any" else float(parts[2])
            cond = None if parts[3] == "any" else parts[3]
            recs = search_plates(diam, thick, cond)
            tg.send(chat_id, format_plate_report(recs, diam, thick, cond))
            tg.send(chat_id, "Новый поиск: «🔎 Поиск поставщика».", reply_markup=main_menu())
            return
        if parts[0] == "f":
            tg.answer_cb(cb_id)
            idx = int(parts[1])
            form = package_forms()[idx]
            pins = package_pins(form)
            if not pins:
                recs = search_packages(form)
                tg.send(chat_id, format_package_report(recs, form, None))
                tg.send(chat_id, "Новый поиск: «🔎 Поиск поставщика».", reply_markup=main_menu())
            else:
                tg.send(chat_id, f"Форм-фактор: *{esc(form)}*. Шаг 3. Выберите *число выводов*:",
                        reply_markup=kb_pins(idx))
            return
        if parts[0] == "p":
            tg.answer_cb(cb_id, "Ищу…")
            idx = int(parts[1])
            form = package_forms()[idx]
            pin = None if parts[2] == "any" else int(parts[2])
            recs = search_packages(form, pin)
            tg.send(chat_id, format_package_report(recs, form, pin))
            tg.send(chat_id, "Новый поиск: «🔎 Поиск поставщика».", reply_markup=main_menu())
            return
    except Exception as e:
        log(f"callback error {data}: {e}")
        tg.answer_cb(cb_id, "Ошибка")
        tg.send(chat_id, "Что-то пошло не так. Попробуйте /search заново.")


class State:
    def __init__(self):
        global PROXY
        cfg = load_json(CONFIG_PATH, {})
        self.token = os.environ.get("TG_BOT_TOKEN") or cfg.get("bot_token", "")
        PROXY = os.environ.get("TG_PROXY") or cfg.get("proxy", "") or None
        cid = os.environ.get("TG_CHAT_ID") or cfg.get("chat_id", "")
        self.chat_id = int(cid) if str(cid).strip().isdigit() else (cid or "")
        self.interval = float(cfg.get("interval_hours", 6))
        self.suppliers = cfg.get("suppliers", ["elcat", "atomfair"])
        self.kp_recipient = cfg.get("kp_recipient", DEFAULT_KP_RECIPIENT)
        self.subscribers = set(cfg.get("subscribers", []))
        raw_sessions = load_json(SESSIONS_PATH, {})
        self.session_until = {}   # chat_id -> timestamp окончания сессии
        for k, v in (raw_sessions or {}).items():
            try:
                if float(v) > time.time():
                    self.session_until[int(k)] = float(v)
            except Exception:
                pass
        self.collapsed = set()    # chat_id, кому уже свернули меню
        if self.chat_id:
            self.subscribers.add(int(self.chat_id) if str(self.chat_id).isdigit() else self.chat_id)

    def start_session(self, cid, seconds=SESSION_SECONDS):
        self.session_until[cid] = time.time() + seconds
        self.collapsed.discard(cid)
        self._save_sessions()

    def _save_sessions(self):
        try:
            save_json(SESSIONS_PATH, {str(k): v for k, v in self.session_until.items()})
        except Exception:
            pass

    def session_active(self, cid):
        return time.time() < self.session_until.get(cid, 0)

    def add_subscriber(self, cid):
        self.subscribers.add(cid)
        cfg = load_json(CONFIG_PATH, {})
        cfg["subscribers"] = list(self.subscribers)
        save_json(CONFIG_PATH, cfg)


LOCK_PATH = os.path.join(STATE_DIR, "bot.lock")
_LOCK_FILE = None


def acquire_single_instance():
    """Не даёт запустить вторую копию: иначе Telegram отвечает 409 Conflict."""
    global _LOCK_FILE
    try:
        import msvcrt
        f = open(LOCK_PATH, "w")
        msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        f.write(str(os.getpid()))
        f.flush()
        _LOCK_FILE = f
        return True
    except Exception:
        return False


def main():
    if not acquire_single_instance():
        log("бот уже запущен — вторая копия не нужна")
        return
    state = State()
    if not state.token:
        log("Нет bot_token в config.json")
        sys.exit(1)
    tg = Tg(state.token)
    global BOT_TG
    BOT_TG = tg
    log(f"Бот запущен. Пластины: {len(load_data())}, корпуса: {len(load_packages())}, "
        f"химикаты: {len(load_chemicals())}, транзисторы: {len(load_transistors())}, "
        f"поставщиков в базе: {len(supplier_registry())}, интервал проверки: {state.interval} ч, прокси: {PROXY}")

    def loop():
        """Плановая проверка всех поставщиков — раз в месяц."""
        while True:
            time.sleep(state.interval * 3600)
            try:
                res = audit_suppliers()
                rec = res["record"]
                if rec["changed"]:
                    lines = []
                    for ch in rec["changed"][:12]:
                        kinds = ", ".join(ch.get("kinds") or [])
                        lines.append(f"*{esc(ch['supplier'])}*" + (f" ({kinds})" if kinds else ""))
                        for d in (ch.get("details") or [])[:3]:
                            lines.append(f"   • {esc(d[:110])}")
                    msg = (f"🔔 *Плановая проверка поставщиков* ({rec['date']})\n"
                           f"Проверено: {rec['checked']}, недоступны: {rec['unreachable']}\n\n"
                           + "\n".join(lines) +
                           f"\n\n📄 Подробно: {os.path.basename(JOURNAL_PATH)}")
                    for cid in state.subscribers:
                        tg.send(cid, msg, reply_markup=main_menu())
                else:
                    log("плановая проверка: изменений нет")
            except Exception as e:
                log(f"loop audit error: {e}")

    threading.Thread(target=loop, daemon=True).start()

    def collapse_loop():
        """Сворачивает меню до «Запустить» через 1 час неактивности."""
        while True:
            time.sleep(20)
            now = time.time()
            for cid, until in list(state.session_until.items()):
                if now >= until and cid not in state.collapsed:
                    state.collapsed.add(cid)
                    try:
                        tg.send(cid, "⏱ Время сессии истекло. Нажмите «🚀 Запустить», чтобы начать заново.",
                                reply_markup=start_menu())
                    except Exception as e:
                        log(f"collapse error: {e}")

    def kp_replies_loop():
        time.sleep(5)
        while True:
            try:
                check_kp_replies()
            except Exception as e:
                log("kp replies loop error: " + str(e))
            time.sleep(KP_REPLY_POLL_SEC)

    threading.Thread(target=kp_replies_loop, daemon=True).start()

    threading.Thread(target=collapse_loop, daemon=True).start()

    offset = None
    while True:
        try:
            params = {"timeout": 30}
            if offset is not None:
                params["offset"] = offset
            url = f"https://api.telegram.org/bot{state.token}/getUpdates?" + urllib.parse.urlencode(params)
            with build_opener().open(url, timeout=45) as r:
                data = json.loads(r.read().decode())
            for upd in data.get("result", []):
                offset = upd["update_id"] + 1
                if "callback_query" in upd:
                    cb = upd["callback_query"]
                    msg = cb.get("message", {})
                    chat_id = (msg.get("chat") or {}).get("id")
                    if chat_id:
                        handle_callback(tg, chat_id, cb.get("data", ""), cb.get("id"), state)
                    continue
                msg = upd.get("message") or {}
                cid = (msg.get("chat") or {}).get("id")
                if not cid:
                    continue
                frm = msg.get("from") or {}
                remember_user(cid, frm.get("username"))
                doc = msg.get("document")
                if doc:
                    state.start_session(cid)
                    fname = (doc.get("file_name") or "").lower()
                    if not fname.endswith(".docx"):
                        tg.send(cid, "📄 Пришлите заявку в формате *.docx* (Word). Файл «"
                                + esc(doc.get("file_name") or "без имени") + "» не подходит.", reply_markup=main_menu())
                        continue
                    tg.send(cid, "📥 Получил файл, проверяю заявку…")
                    dest = os.path.join(STATE_DIR, "upload_" + str(int(time.time())) + ".docx")
                    if tg.download(doc.get("file_id"), dest):
                        process_requisition(tg, cid, dest, doc.get("file_name") or "")
                        try:
                            os.remove(dest)
                        except Exception:
                            pass
                    else:
                        tg.send(cid, "❌ Не удалось скачать файл. Попробуйте ещё раз.")
                    continue
                handle_message(tg, state, cid, msg.get("text") or "", msg.get("message_id"))
        except Exception as e:
            log(f"poll error: {e}")
            time.sleep(5)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as _e:
        log("FATAL: " + repr(_e))
        raise
