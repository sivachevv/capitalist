# -*- coding: utf-8 -*-
"""
Выгрузка оборотов (транзакций) из Капиталиста через Integration API
в Excel-файл в том же формате, что и Tronscan_USDT.xlsx / merge_reestry.py.

Документация: https://docs.capitalist.net/api/integration-api.html
  - обороты: GET /v1/transactions (periodStart, periodEnd, limit, offset)
  - остатки: GET /v1/account/list?currency=...

Как это работает:
1. Период DATE_FROM — DATE_TO задаётся в днях по московскому времени.
2. Скрипт запрашивает транзакции с запасом в 1 день с каждой стороны,
   а потом сам отбирает те, у которых дата создания (createDate) попадает
   в нужные сутки ПО МОСКВЕ. Так результат не зависит от того, как API
   трактует часовой пояс в periodStart/periodEnd, и транзакции на границе
   суток не теряются и не дублируются.
3. Каждую транзакцию превращает в строку:
     - Дата, День    -> дата операции по Москве
     - Документ      -> "Поступление" (docType IN) / "Списание" (OUT)
     - Сумма         -> amount, для списаний со знаком минус
     - Валюта        -> currency с заменой по CURRENCY_MAP
                        (RUR -> RUB, USDT / USDTt -> USD)
     - Информация    -> куда ушла выплата: номер карты / счёта / криптокошелька
                        (из реквизитов платежа, для крипто — dstAddress)
     - Вид операции  -> комментарий к платежу (comment)
     - Организация, Файл -> ORG_NAME
     - Комментарий   -> documentId (+ txId для крипто-переводов)
     Комиссия (fee) выводится отдельной строкой сразу после операции:
       Документ "Списание", Сумма = −fee, Вид операции "Комиссия"
       (даже если сама операция — поступление).
     - Статус        -> state
     - Тип           -> type (например, PAYONEER, RUCARD, USDT ...)
     - Время (МСК)   -> точное время операции
   Выгружаются операции со статусами из CAPITALIST_STATES: исполненные
   (EXECUTED) и находящиеся на исполнении (INPROCESS).
   Конвертации (CONVERSION) на лист "Обороты" не выводятся.
   Если у выплаты не удалось найти номер карты, ответ API по ней
   сохраняется на лист "Нет реквизитов" для разбора.
4. Лист "Остатки" — остаток по каждой валюте на момент BALANCE_AT.
   API отдаёт только текущий баланс, поэтому остаток на прошлую дату
   вычисляется: текущий остаток − обороты после этой даты.
   Лист "Текущие остатки" — балансы счетов на момент запроса.
5. CardsPro (если CARDSPRO = True, документация https://docs.cardspro.com):
   операции по всем картам за тот же период добавляются на лист "Обороты"
   (Организация/Файл = CARDSPRO_ORG):
     - Документ      -> Списание (покупка, обслуживание, pending) /
                        Поступление (возврат, replenishment — пополнение)
     - Сумма         -> transactionValue (без комиссии), комиссия — отдельной строкой
     - Информация    -> продавец (transactionRecipient)
     - Вид операции  -> номер карты (маскированный)
     - Комментарий   -> transactionId (тот же, что в "Extra fee for transaction ..."
                        у Капиталиста — по нему строки можно связать)
     - Тип           -> MCC продавца
   Операции pending (ещё не завершены, но деньги с карты уже списаны)
   выгружаются и учитываются в остатках.
   Холды (authorization) и отклонённые операции не выгружаются.
   Лист "Карты CardsPro" — по каждой карте остаток на момент BALANCE_AT
   и текущий баланс, итоги по валютам, общий счёт CardsPro (текущий).
   Остаток карты на дату = текущий − операции после даты (включая pending)
                           − пополнения после + выводы после
                           + сумма, снятая при блокировке после даты.

Требования:
    pip install requests pandas openpyxl

Запуск:
    python capitalist_fetch.py
"""

import os
import re
import json
import time
import hashlib
from datetime import datetime, timedelta, timezone

from urllib.parse import urlencode

import requests
import pandas as pd

# ====== НАСТРОЙКИ ======

API_KEY = ""
API_SECRET = ""

# Период выгрузки (включительно), формат "дд.мм.гггг", сутки по Москве.
# DATE_TO = "" — по сегодняшний день.
DATE_FROM = "01.11.2026"
DATE_TO = "30.11.2026"

# Название для колонок "Организация" и "Файл"
ORG_NAME = "Капиталист"

# Подтягивать номер карты / кошелька получателя для списаний
# (отдельный запрос к API на каждую выплату — дольше, но с реквизитами)
FETCH_DESTINATION = True

# Типы документов, которые НЕ выводить на лист "Обороты"
# (внутренние конвертации валют). В расчёте остатков они всё равно учитываются.
EXCLUDE_DOC_TYPES = {"CONVERSION"}

# Замена кодов валют в выгрузке: код Капиталиста -> код в отчёте
CURRENCY_MAP = {
    "RUR": "RUB",
    "USDT": "USD",
    "USDTt": "USD",
    "USDTb": "USD",
}

# Какие статусы операций (state) выгружать на лист "Обороты":
#   EXECUTED  — исполнена
#   INPROCESS — на исполнении (статус виден в колонке "Статус")
# Регистр, "_" и пробелы не важны: IN_PROCESS = INPROCESS = in process.
# Пустое множество — выгружать всё.
CAPITALIST_STATES = {"EXECUTED", "INPROCESS"}

# Какие статусы учитывать при расчёте остатка на дату (лист "Остатки").
# Если операции "на исполнении" уже уменьшили текущий баланс в Капиталисте
# (деньги зарезервированы), добавьте сюда "INPROCESS".
# Проверка: посчитайте остаток на дату, для которой знаете точную цифру.
CAPITALIST_BALANCE_STATES = {"EXECUTED"}

# Валюты, по которым снимать остатки на лист "Остатки".
# Пустой список — не снимать остатки.
# Здесь — коды Капиталиста (RUR, USDTt ...), в отчёт они попадут уже
# после замены по CURRENCY_MAP.
BALANCE_CURRENCIES = ["USD", "EUR", "RUR", "USDT", "USDTt", "BTC"]

# На какой момент рассчитать остаток (по Москве):
#   "21.10.2026"        — на конец дня 21.10 (24:00 МСК)
#   "21.10.2026 12:00"  — на конкретное время
#   ""                  — на конец дня DATE_TO
# API не отдаёт баланс на прошлую дату, поэтому он считается так:
#   остаток на дату = текущий остаток − обороты после этой даты.
BALANCE_AT = "30.11.2026"

# Списывается ли комиссия (fee) сверх суммы операции (amount).
# Проверить: поставьте BALANCE_AT на прошлую дату, для которой знаете
# точный остаток (например, из выписки в личном кабинете), и сравните.
FEE_SEPARATE = True

# Куда сохранить результат
OUTPUT_FOLDER = os.path.dirname(os.path.abspath(__file__))
OUTPUT_FILE = os.path.join(OUTPUT_FOLDER, "Capitalist.xlsx")

# Сколько раз пробовать запрос, если Капиталист оборвал соединение
RETRIES = 6

# Пауза между запросами реквизитов (сек), чтобы API не рвал соединение
DETAIL_PAUSE = 0.3

# Печатать диагностику (URL и начало ответа API)
DEBUG = True

# ---------- CardsPro (карты) ----------
# Документация: https://docs.cardspro.com
# Выгружать операции по картам CardsPro в этот же отчёт
CARDSPRO = True

# Ключ и секрет — те же, что у Капиталиста (если CardsPro выдал
# отдельные, впишите их сюда вместо API_KEY / API_SECRET)
CARDSPRO_API_KEY = API_KEY
CARDSPRO_API_SECRET = API_SECRET

# Название для колонок "Организация" и "Файл" у операций по картам
CARDSPRO_ORG = "CardsPro"

# Как статусы операций по карте попадают в обороты:
#   -1 — списание (сумма с минусом), +1 — поступление, None — не выгружать
CARDSPRO_STATUS_SIGN = {
    "expense": -1,             # покупка / расход
    "maintenance_fee": -1,     # плата за обслуживание карты
    "refund": +1,              # возврат от продавца
    "reversal": +1,            # отмена операции (деньги вернулись на карту)
    "pending": -1,             # в обработке, но уже уменьшает баланс карты
    "replenishment": +1,       # пополнение карты — всегда поступление
    "authorization": None,     # ещё в обработке (холд) — не проведено
    "authorization_decline": None,  # отклонено
}

# Пополнения карты видны дважды: как операция replenishment и как
# заявка TOPUP. True — в расчёте остатка на дату пополнение берётся
# только из заявок TOPUP (иначе оно вычтется два раза).
# False — пополнение считается по операциям replenishment, а заявки
# TOPUP не учитываются.
# На лист "Обороты" replenishment попадает в любом случае.
CARDSPRO_TOPUP_FROM_REQUESTS = True
# -------------------------------------

# ========================

BASE_URL = "https://api2.capitalist.net"
MSK = timezone(timedelta(hours=3))
PAGE_SIZE = 100


SESSION = requests.Session()


def api_get(path, params=None):
    """GET-запрос с подписью: SHA-256(timestamp + тело + секрет).
    У GET-запроса тела нет, поэтому подписывается timestamp + секрет.
    При обрыве соединения, таймауте, 429 или 5xx — повторяет запрос
    (до RETRIES раз, с растущей паузой)."""
    last_error = None
    for attempt in range(1, RETRIES + 1):
        ts = str(int(time.time()) * 1000)   # подпись заново на каждую попытку
        headers = {
            "API-Key": API_KEY,
            "X-Request-Timestamp": ts,
            "Signature": hashlib.sha256((ts + API_SECRET).encode("utf-8")).hexdigest(),
        }
        try:
            resp = SESSION.get(BASE_URL + path, params=params, headers=headers, timeout=30)
        except (requests.ConnectionError, requests.Timeout) as e:
            last_error = e
            resp = None
        if resp is not None:
            if DEBUG:
                print(f"  [DEBUG] {resp.status_code} {resp.url}")
                print(f"  [DEBUG] {resp.text[:500]}")
            if resp.status_code == 200:
                return resp.json()
            if resp.status_code != 429 and resp.status_code < 500:
                # 4xx — повтор не поможет
                raise RuntimeError(f"API вернул код {resp.status_code}: {resp.text[:300]}")
            last_error = f"код {resp.status_code}: {resp.text[:200]}"
        if attempt < RETRIES:
            pause = min(2 ** attempt, 30)
            print(f"  повтор {attempt}/{RETRIES - 1} через {pause} с ({path}): {last_error}")
            time.sleep(pause)
            if resp is None:                    # после обрыва — новое соединение
                SESSION.close()
    raise RuntimeError(f"не удалось после {RETRIES} попыток: {last_error}")


def parse_api_date(s):
    """'2026-10-21T18:47:29.452Z' -> datetime в московском времени."""
    if not s:
        return None
    s = s.strip().replace("Z", "+00:00")
    s = re.sub(r"\.\d+", "", s)                  # отбрасываем доли секунды
    if not re.search(r"[+-]\d{2}:?\d{2}$", s):   # без пояса считаем UTC
        s += "+00:00"
    return datetime.fromisoformat(s).astimezone(MSK)


def period_bounds():
    """Начало и конец периода (по Москве), конец — не включая."""
    start = datetime.strptime(DATE_FROM, "%d.%m.%Y").replace(tzinfo=MSK)
    if DATE_TO:
        end_day = datetime.strptime(DATE_TO, "%d.%m.%Y").replace(tzinfo=MSK)
    else:
        now = datetime.now(MSK)
        end_day = datetime(now.year, now.month, now.day, tzinfo=MSK)
    end = end_day + timedelta(days=1)
    if end <= start:
        raise ValueError(f"DATE_TO ({DATE_TO}) раньше DATE_FROM ({DATE_FROM})")
    return start, end


def fetch_transactions(start, end):
    """Все транзакции за период (с запасом 1 день с каждой стороны)."""
    p_start = (start - timedelta(days=1)).isoformat(timespec="seconds")
    p_end = (end + timedelta(days=1)).isoformat(timespec="seconds")
    result, offset = [], 0
    while True:
        data = api_get("/v1/transactions", {
            "limit": PAGE_SIZE, "offset": offset,
            "periodStart": p_start, "periodEnd": p_end,
        })
        if isinstance(data, list):
            page, total = data, None
        else:
            page, total = data.get("transactions") or [], data.get("count")
        result.extend(page)
        offset += PAGE_SIZE
        if not page or len(page) < PAGE_SIZE or (total is not None and offset >= total):
            break
        time.sleep(0.2)
    return result


def cur_map(code):
    return CURRENCY_MAP.get(code or "", code or "")


def norm_state(s):
    """'IN_PROCESS' / 'in process' / 'InProcess' -> 'INPROCESS'."""
    return re.sub(r"[\s_-]", "", str(s or "")).upper()


def state_in(tx, states):
    """Подходит ли статус транзакции под множество states (пустое — любой)."""
    if not states:
        return True
    return norm_state(tx.get("state")) in {norm_state(s) for s in states}


def tx_to_row(tx):
    dt = parse_api_date(tx.get("createDate"))
    amount = float(tx.get("amount") or 0)
    doc_type = (tx.get("docType") or "").upper()
    if doc_type == "OUT":
        document, amount = "Списание", -amount
    elif doc_type == "IN":
        document = "Поступление"
    else:
        document = doc_type or "Операция"

    comment = str(tx.get("documentId") or "")
    if tx.get("txId"):
        comment = f"{comment} {tx['txId']}".strip()

    return {
        "Дата": dt.strftime("%d.%m.%Y"),
        "День": dt.day,
        "Документ": document,
        "Сумма": amount,
        "Валюта": cur_map(tx.get("currency")),
        "Информация": "",                      # заполняется в get_destination()
        "Вид операции": tx.get("comment") or "",
        "Организация": ORG_NAME,
        "Файл": ORG_NAME,
        "Комментарий": comment,
        "Статус": tx.get("state", ""),
        "Тип": tx.get("type", ""),
        "Время (МСК)": dt.strftime("%d.%m.%Y %H:%M:%S"),
        "_dt": dt,
        "_tx": tx,
    }


# Поля, где может лежать номер карты / счёта / кошелька получателя
# (в порядке приоритета, без учёта регистра)
DEST_KEYS = ["account", "accountnumber", "cardnumber", "card", "pan", "cardpan",
             "maskedpan", "wallet", "walletaddress", "address", "dstaddress",
             "phone", "phonenumber", "cbu", "iban", "accountto", "destination"]
# Поля, которые НЕ являются получателем (это наш счёт списания и т.п.)
SKIP_KEYS = {"accountfrom", "srcaccount", "sourceaccount"}
# 13–19 цифр подряд (можно через пробел/дефис), но не кусок ID вида "A2105...":
# слева и справа не должно быть букв/цифр
CARD_RE = re.compile(r"(?<![\w])(?:\d[ -]?){12,18}\d(?![\w])")


def _as_dict(value):
    """payload иногда приходит строкой с JSON — разбираем."""
    if isinstance(value, str) and value.strip().startswith(("{", "[")):
        try:
            return json.loads(value)
        except ValueError:
            return value
    return value


def _walk(obj, path=""):
    """Обходит вложенные dict/list, отдаёт (имя_поля, значение)."""
    obj = _as_dict(obj)
    if isinstance(obj, dict):
        for k, v in obj.items():
            v = _as_dict(v)
            if str(k).lower() in SKIP_KEYS:
                continue
            if isinstance(v, (dict, list)):
                yield from _walk(v, f"{path}.{k}")
            elif v not in (None, ""):
                yield str(k).lower(), str(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from _walk(v, path)


def _clean(v):
    """'2200 1234 5678 9012' -> '2200123456789012' (только для номеров)."""
    return re.sub(r"[ -]", "", v) if re.fullmatch(r"[\d*\s-]+", v) else v


def _find_destination(data):
    return _clean(_find_destination_raw(data))


def _find_destination_raw(data):
    """Ищет в ответе API номер карты / счёта / кошелька получателя."""
    fields = list(_walk(data))
    for key in DEST_KEYS:                       # 1) по известным именам полей
        for k, v in fields:
            if k == key:
                return v
    for k, v in fields:                         # 2) поле с card/pan/wallet в имени
        if any(w in k for w in ("card", "pan", "wallet")) and k not in SKIP_KEYS:
            return v
    for k, v in fields:                         # 3) похоже на номер карты
        if any(w in k for w in ("id", "date", "time", "amount", "sum")):
            continue                            # не путать с ID и датами
        m = CARD_RE.search(v)
        if m:
            return re.sub(r"[ -]", "", m.group(0))
    return ""


DEST_NOT_FOUND = []   # ответы API, где номер не нашёлся (для диагностики)


def get_destination(tx):
    """Куда ушла выплата: номер карты, счёта или криптокошелька.
    Для списаний берётся из реквизитов платежа, иначе — из полей
    транзакции dstAddress / san."""
    dest = ""
    is_out = (tx.get("docType") or "").upper() == "OUT"
    if FETCH_DESTINATION and is_out and tx.get("documentId"):
        answers = []
        requests_to_try = [f"/v1/payment/document/{tx['documentId']}"]
        if tx.get("userRequestId"):
            requests_to_try.append(f"/v1/payment/{tx['userRequestId']}")
        for path in requests_to_try:
            try:
                info = api_get(path)
            except Exception as e:
                answers.append(f"{path}: ошибка {e}")
                continue
            answers.append(f"{path}: {json.dumps(info, ensure_ascii=False)[:2000]}")
            dest = _find_destination(info)
            if dest:
                break
            time.sleep(DETAIL_PAUSE)
        if not dest:
            DEST_NOT_FOUND.append({
                "Документ": tx.get("documentId"),
                "Тип": tx.get("type"),
                "Сумма": tx.get("amount"),
                "Ответ API": "\n".join(answers),
            })
        time.sleep(DETAIL_PAUSE)
    return dest or tx.get("dstAddress") or tx.get("san") or ""


BALANCE_ERRORS = {}   # валюта отчёта -> текст ошибки получения остатка


def fetch_balances():
    rows = []
    for cur in BALANCE_CURRENCIES:
        asked = datetime.now(MSK)
        try:
            accounts = api_get("/v1/account/list", {"currency": cur})
        except Exception as e:
            # не пропускаем молча: строка с ошибкой попадёт в отчёт,
            # а остаток по этой валюте будет помечен как недостоверный
            print(f"  Остатки {cur}: ОШИБКА {e}")
            BALANCE_ERRORS[cur_map(cur)] = f"{cur}: {e}"
            rows.append({
                "Счёт": "ОШИБКА",
                "Название": str(e)[:200],
                "Валюта": cur_map(cur),
                "Код в Капиталисте": cur,
                "Баланс": None,
                "Запрос (МСК)": asked.strftime("%d.%m.%Y %H:%M:%S"),
                "Ответ (МСК)": datetime.now(MSK).strftime("%d.%m.%Y %H:%M:%S"),
            })
            continue
        answered = datetime.now(MSK)
        time.sleep(DETAIL_PAUSE)
        for a in accounts or []:
            rows.append({
                "Счёт": a.get("number"),
                "Название": a.get("name"),
                "Валюта": cur_map(a.get("currency")),
                "Код в Капиталисте": a.get("currency"),
                "Баланс": a.get("balance"),
                "Запрос (МСК)": asked.strftime("%d.%m.%Y %H:%M:%S"),
                "Ответ (МСК)": answered.strftime("%d.%m.%Y %H:%M:%S"),
            })
    return rows


CONV_RE = re.compile(r"conversion\s+([\d.]+)\s+(\w+)\s+to\s+([\d.]+)\s+(\w+)", re.I)


def parse_balance_at(end):
    """Момент, на который считать остаток (по Москве)."""
    if not BALANCE_AT:
        return end
    for fmt in ("%d.%m.%Y %H:%M:%S", "%d.%m.%Y %H:%M"):
        try:
            return datetime.strptime(BALANCE_AT, fmt).replace(tzinfo=MSK)
        except ValueError:
            pass
    day = datetime.strptime(BALANCE_AT, "%d.%m.%Y").replace(tzinfo=MSK)
    return day + timedelta(days=1)          # конец дня = 00:00 следующего


def balances_at(balances, moment):
    """Остаток на момент moment = текущий остаток − обороты после moment.
    Транзакции не содержат номера счёта, поэтому расчёт идёт по валюте
    (сумма по всем счетам этой валюты)."""
    if not balances:
        return []
    now = max(datetime.strptime(b["Ответ (МСК)"], "%d.%m.%Y %H:%M:%S").replace(tzinfo=MSK)
              for b in balances)
    if moment >= now:
        print("  Момент остатка не в прошлом — берётся текущий остаток.")

    raw = fetch_transactions(moment, now) if moment < now else []
    after = {}
    seen = set()
    for tx in raw:
        key = tx.get("documentId") or tx.get("userRequestId") or id(tx)
        if key in seen:
            continue
        seen.add(key)
        if not state_in(tx, CAPITALIST_BALANCE_STATES):
            continue
        dt = parse_api_date(tx.get("createDate"))
        if not (moment <= dt <= now):
            continue
        empty = {"in": 0.0, "out": 0.0, "fee": 0.0, "conv": 0.0}
        doc_type = (tx.get("docType") or "").upper()
        amount = float(tx.get("amount") or 0)

        if doc_type == "CONVERSION":
            # "Currency conversion 10000.00 USD to 831699.00 RUR":
            # минус в первой валюте, плюс во второй
            m = CONV_RE.search(tx.get("comment") or "")
            if not m:
                print(f"  ВНИМАНИЕ: не разобрана конвертация {tx.get('documentId')}: "
                      f"{tx.get('comment')}")
                continue
            a_from = after.setdefault(cur_map(m.group(2)), dict(empty))
            a_to = after.setdefault(cur_map(m.group(4)), dict(empty))
            a_from["conv"] -= float(m.group(1))
            a_to["conv"] += float(m.group(3))
            a_from["fee"] += float(tx.get("fee") or 0)
            continue

        a = after.setdefault(cur_map(tx.get("currency")), dict(empty))
        if doc_type == "OUT":
            a["out"] += amount
        else:
            a["in"] += amount
        a["fee"] += float(tx.get("fee") or 0)

    current = {}
    for b in balances:   # "Валюта" здесь уже после замены (RUR -> RUB и т.д.)
        current.setdefault(b["Валюта"], 0.0)
        if b["Баланс"] is not None:
            current[b["Валюта"]] += float(b["Баланс"])

    rows = []
    for cur in sorted(current):
        a = after.get(cur, {"in": 0.0, "out": 0.0, "fee": 0.0, "conv": 0.0})
        fee = a["fee"] if FEE_SEPARATE else 0.0
        err = BALANCE_ERRORS.get(cur)
        rows.append({
            "Валюта": cur,
            "Остаток на": moment.strftime("%d.%m.%Y %H:%M:%S"),
            "Остаток на дату": ("ОШИБКА — остаток не получен" if err else
                                round(current[cur] - a["in"] + a["out"] + fee - a["conv"], 8)),
            "Текущий остаток": None if err else current[cur],
            "Текущий на (МСК)": now.strftime("%d.%m.%Y %H:%M:%S"),
            "Поступления после": a["in"],
            "Списания после": a["out"],
            "Комиссии после": a["fee"],
            "Конвертации после (±)": round(a["conv"], 8),
        })
    for cur in after:
        if cur not in current:
            print(f"  ВНИМАНИЕ: есть обороты в {cur}, но нет остатка "
                  f"(добавьте {cur} в BALANCE_CURRENCIES)")
    return rows


# ================= CardsPro =================

CARDSPRO_URL = "https://api.cardspro.com/cards/v1"
CARDSPRO_ERRORS = []   # что не удалось получить по картам


def cardspro_request(method, path, params=None, body=None):
    """Запрос к CardsPro с подписью:
       GET:  CAP-SIGN = sha256(CAP-NONCE + query_string + secret)
       POST: CAP-SIGN = sha256(CAP-NONCE + тело + query_string + secret)
    Повторяет при обрывах, таймаутах, 429 и 5xx (как api_get)."""
    query = urlencode(params or {})
    body_str = json.dumps(body, separators=(",", ":")) if body is not None else ""
    url = CARDSPRO_URL + path + (f"?{query}" if query else "")
    last_error = None
    for attempt in range(1, RETRIES + 1):
        nonce = str(int(time.time() * 1000))
        sign = hashlib.sha256(
            (nonce + body_str + query + CARDSPRO_API_SECRET).encode("utf-8")
        ).hexdigest()
        headers = {"CAP-TOKEN": CARDSPRO_API_KEY, "CAP-NONCE": nonce, "CAP-SIGN": sign}
        if body is not None:
            headers["Content-Type"] = "application/json"
        try:
            resp = SESSION.request(method, url, data=body_str.encode("utf-8") or None,
                                   headers=headers, timeout=30)
        except (requests.ConnectionError, requests.Timeout) as e:
            last_error, resp = e, None
        if resp is not None:
            if DEBUG:
                print(f"  [DEBUG] {resp.status_code} {method} {resp.url} {body_str}")
                print(f"  [DEBUG] {resp.text[:500]}")
            if resp.status_code == 200:
                return resp.json()
            if resp.status_code != 429 and resp.status_code < 500:
                raise RuntimeError(f"CardsPro вернул код {resp.status_code}: {resp.text[:300]}")
            last_error = f"код {resp.status_code}: {resp.text[:200]}"
        if attempt < RETRIES:
            pause = min(2 ** attempt, 30)
            print(f"  повтор {attempt}/{RETRIES - 1} через {pause} с ({path}): {last_error}")
            time.sleep(pause)
            if resp is None:
                SESSION.close()
    raise RuntimeError(f"не удалось после {RETRIES} попыток: {last_error}")


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def cardspro_cards():
    """Все карты (включая заблокированные — по ним могли быть операции)."""
    cards, offset = [], 0
    while True:
        data = cardspro_request("GET", "/list", {"limit": 100, "offset": offset})
        page = data.get("cards") or []
        cards.extend(page)
        offset += 100
        if not page or offset >= (data.get("count") or 0):
            break
        time.sleep(DETAIL_PAUSE)
    return cards


def _get(d, *names):
    """Значение поля без учёта регистра (в документации expYear / expyear)."""
    low = {str(k).lower(): v for k, v in (d or {}).items()}
    for n in names:
        if low.get(n.lower()) not in (None, ""):
            return low[n.lower()]
    return None


def cardspro_card_transactions(san, start, end):
    """Операции по одной карте за период (from/to в UTC)."""
    to_utc = lambda d: d.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")
    result, page = [], 0
    while True:
        data = cardspro_request("POST", f"/{san}/transactions", body={
            "page": page, "size": 100,
            "from": to_utc(start - timedelta(days=1)),   # с запасом, отбор — ниже
            "to": to_utc(end + timedelta(days=1)),
        })
        items = data.get("list") or []
        result.extend(items)
        page += 1
        if not items or page * 100 >= (data.get("total") or 0):
            break
        time.sleep(DETAIL_PAUSE)
    return result


def cardspro_tx_to_rows(tx, card):
    """Операция по карте -> строка оборотов (+ строка комиссии)."""
    status = (tx.get("status") or "").lower()
    sign = CARDSPRO_STATUS_SIGN.get(status, "unknown")
    if sign == "unknown":
        print(f"  ВНИМАНИЕ: неизвестный статус операции по карте '{status}' "
              f"({tx.get('transactionId')}) — пропущена, добавьте в CARDSPRO_STATUS_SIGN")
        return []
    if sign is None:
        return []

    dt = parse_api_date(tx.get("date"))
    value = _num(tx.get("transactionValue"))
    if value is None:   # если нет суммы без комиссии — берём полную минус комиссию
        value = (_num(tx.get("transactionSum")) or 0) - (_num(tx.get("transactionCommission")) or 0)
    fee = abs(_num(tx.get("transactionCommission")) or 0)

    pan = _get(card, "pan") or card.get("san", "")
    recipient = tx.get("transactionRecipient") or ""
    if status == "maintenance_fee":
        recipient = recipient or "Обслуживание карты"
    base = {
        "Дата": dt.strftime("%d.%m.%Y"),
        "День": dt.day,
        "Документ": "Поступление" if sign > 0 else "Списание",
        "Сумма": sign * abs(value),
        "Валюта": cur_map(tx.get("cardCurrency") or _get(card, "currency")),
        "Информация": recipient,                # продавец и город
        "Вид операции": pan,                    # номер нашей карты
        "Организация": CARDSPRO_ORG,
        "Файл": CARDSPRO_ORG,
        "Комментарий": tx.get("transactionId") or tx.get("id") or "",
        "Статус": status,
        "Тип": tx.get("merchantCategory") or "CARD",
        "Время (МСК)": dt.strftime("%d.%m.%Y %H:%M:%S"),
        "_dt": dt,
    }
    rows = [base]
    if fee:
        fee_row = dict(base)
        fee_row.update({"Документ": "Списание", "Сумма": -fee, "Вид операции": "Комиссия"})
        rows.append(fee_row)
    return rows


def tx_effect(tx):
    """Как операция по карте изменила баланс карты (со знаком)."""
    status = (tx.get("status") or "").lower()
    sign = CARDSPRO_STATUS_SIGN.get(status)
    if not sign:
        return 0.0
    if status == "replenishment" and CARDSPRO_TOPUP_FROM_REQUESTS:
        return 0.0          # пополнение уже учтено по заявкам TOPUP
    value = _num(tx.get("transactionValue"))
    if value is None:
        value = (_num(tx.get("transactionSum")) or 0) - (_num(tx.get("transactionCommission")) or 0)
    return sign * abs(value) - abs(_num(tx.get("transactionCommission")) or 0)


def cardspro_requests(san):
    """Все заявки по карте: выпуск, пополнения, выводы, блокировка."""
    result, offset = [], 0
    while True:
        data = cardspro_request("GET", f"/{san}/requests", {"limit": 100, "offset": offset})
        page = data.get("requests") or []
        result.extend(page)
        offset += 100
        if not page or offset >= (data.get("count") or 0):
            break
        time.sleep(DETAIL_PAUSE)
    return result


def card_balance_at(card, current, moment, now):
    """Остаток карты на момент moment:
       текущий − операции после moment − пополнения после + выводы после.
    Возвращает словарь с расшифровкой."""
    san = card["san"]
    res = {"ops": 0.0, "pending": 0.0, "topup": 0.0, "withdrawal": 0.0, "block": 0.0}

    created = parse_api_date(_get(card, "created"))
    if created and created > moment:            # карты ещё не было
        res["value"], res["note"] = 0.0, "карта выпущена позже"
        return res

    seen = set()
    for tx in cardspro_card_transactions(san, moment, now):
        key = tx.get("id") or tx.get("transactionId") or id(tx)
        if key in seen:
            continue
        seen.add(key)
        dt = parse_api_date(tx.get("date"))
        if dt and moment <= dt <= now:
            eff = tx_effect(tx)
            res["ops"] += eff
            if (tx.get("status") or "").lower() == "pending":
                res["pending"] += eff

    for r in cardspro_requests(san):
        dt = parse_api_date(r.get("created"))
        if not dt or not (moment <= dt <= now):
            continue
        if (r.get("status") or "").upper() != "EXECUTED":
            continue
        kind = (r.get("type") or "").upper()
        if kind not in ("TOPUP", "WITHDRAWAL", "BLOCK"):
            continue
        if kind == "TOPUP" and not CARDSPRO_TOPUP_FROM_REQUESTS:
            continue        # пополнение учтено по операциям replenishment
        st = cardspro_request("GET", "/request/status", {"docid": r.get("docid")})
        if kind == "TOPUP":
            res["topup"] += abs(_num((st.get("topup") or {}).get("amount")) or 0)
        elif kind == "WITHDRAWAL":
            res["withdrawal"] += abs(_num((st.get("withdrawal") or {}).get("amount")) or 0)
        elif kind == "BLOCK":                   # при блокировке остаток ушёл на счёт
            res["block"] += abs(_num((st.get("block") or {}).get("releasedBalance")) or 0)
        time.sleep(DETAIL_PAUSE)

    res["value"] = round((current or 0) - res["ops"] - res["topup"]
                         + res["withdrawal"] + res["block"], 8)
    res["note"] = ""
    return res


def fetch_cardspro(start, end, moment=None):
    """Возвращает (строки оборотов, строки по картам).
    moment — на какой момент посчитать остаток по каждой карте."""
    print("\nCardsPro: запрашиваю список карт...")
    try:
        cards = cardspro_cards()
    except Exception as e:
        print(f"  CardsPro: ОШИБКА {e}")
        CARDSPRO_ERRORS.append(f"список карт: {e}")
        return [], []
    print(f"  карт: {len(cards)}")

    rows, card_rows, seen = [], [], set()
    for card in cards:
        san = card.get("san")
        if not san:
            continue
        asked = datetime.now(MSK)
        balance, status = None, "ОШИБКА"
        try:
            det = cardspro_request("GET", f"/{san}/details")
            balance = _num(_get(det, "balance", "currentBalance"))
            status = _get(det, "status") or ""
        except Exception as e:
            CARDSPRO_ERRORS.append(f"остаток карты {san}: {e}")
            status = "ОШИБКА"
        row = {
            "Карта": _get(card, "pan"),
            "SAN": san,
            "Название": _get(card, "cardName"),
            "Система": _get(card, "cardSystem"),
            "Валюта": cur_map(_get(card, "currency")),
            "Статус": status,
        }
        if moment is not None:
            row["Остаток на"] = moment.strftime("%d.%m.%Y %H:%M:%S")
            if status == "ОШИБКА":
                row["Остаток на дату"] = "ОШИБКА — текущий остаток не получен"
            else:
                try:
                    # у заблокированной карты баланс null — значит 0
                    b = card_balance_at(card, balance or 0.0, moment, asked)
                    row["Остаток на дату"] = b["value"]
                    row["Операции после (±)"] = round(b["ops"], 8)
                    row["в т.ч. pending после"] = round(b["pending"], 8)
                    row["Пополнения после"] = b["topup"]
                    row["Выводы после"] = b["withdrawal"]
                    row["Снято при блокировке после"] = b["block"]
                    if b["note"]:
                        row["Примечание"] = b["note"]
                except Exception as e:
                    CARDSPRO_ERRORS.append(f"остаток на дату карты {san}: {e}")
                    row["Остаток на дату"] = "ОШИБКА — не удалось посчитать"
        row.update({
            "Текущий баланс": balance,
            "Заблокирована": _get(card, "blocked"),
            "Запрос (МСК)": asked.strftime("%d.%m.%Y %H:%M:%S"),
        })
        card_rows.append(row)
        time.sleep(DETAIL_PAUSE)

        try:
            txs = cardspro_card_transactions(san, start, end)
        except Exception as e:
            print(f"  карта {_get(card, 'pan')}: ОШИБКА {e}")
            CARDSPRO_ERRORS.append(f"операции карты {san}: {e}")
            continue
        n = 0
        for tx in txs:
            key = tx.get("id") or tx.get("transactionId")
            if key in seen:
                continue
            seen.add(key)
            dt = parse_api_date(tx.get("date"))
            if dt is None or not (start <= dt < end):
                continue
            new = cardspro_tx_to_rows(tx, card)
            rows.extend(new)
            n += len(new)
        print(f"  карта {_get(card, 'pan')}: {n} строк")
        time.sleep(DETAIL_PAUSE)

    # общий остаток счёта CardsPro
    try:
        for b in cardspro_request("GET", "/account/balance") or []:
            card_rows.append({
                "Карта": "Счёт CardsPro (текущий)",
                "Валюта": cur_map(b.get("currency")),
                "Текущий баланс": _num(b.get("total")),
                "Запрос (МСК)": datetime.now(MSK).strftime("%d.%m.%Y %H:%M:%S"),
            })
    except Exception as e:
        CARDSPRO_ERRORS.append(f"остаток счёта: {e}")

    # итоги по валютам: сумма остатков всех карт на дату
    if moment is not None:
        totals = {}
        for r in card_rows:
            v = r.get("Остаток на дату")
            if r.get("SAN"):
                t = totals.setdefault(r["Валюта"], 0.0)
                totals[r["Валюта"]] = None if (t is None or not isinstance(v, (int, float))) else t + v
        for cur, total in sorted(totals.items()):
            card_rows.append({
                "Карта": f"ИТОГО карты {cur}",
                "Валюта": cur,
                "Остаток на": moment.strftime("%d.%m.%Y %H:%M:%S"),
                "Остаток на дату": round(total, 8) if total is not None
                                   else "ОШИБКА — есть карты без остатка",
            })

    rows.sort(key=lambda r: r["_dt"])
    for r in rows:
        del r["_dt"]
    return rows, card_rows


def main():
    start, end = period_bounds()
    print(f"Период (МСК): с {start:%d.%m.%Y} по {end - timedelta(days=1):%d.%m.%Y}\n")

    print("Запрашиваю транзакции...")
    raw = fetch_transactions(start, end)
    print(f"  получено от API (с запасом): {len(raw)}")

    rows, seen = [], set()
    for tx in raw:
        key = tx.get("documentId") or tx.get("userRequestId") or id(tx)
        if key in seen:                      # защита от дублей
            continue
        seen.add(key)
        if not state_in(tx, CAPITALIST_STATES):
            continue
        if (tx.get("docType") or "").upper() in EXCLUDE_DOC_TYPES:
            continue
        row = tx_to_row(tx)
        if start <= row["_dt"] < end:        # только нужные сутки по Москве
            rows.append(row)

    rows.sort(key=lambda r: r["_dt"])
    if rows:
        print("  получаю реквизиты получателей...")
    out_rows = []
    for r in rows:
        r["Информация"] = get_destination(r["_tx"])
        fee = abs(float(r["_tx"].get("fee") or 0))
        del r["_dt"], r["_tx"]
        out_rows.append(r)
        # комиссия — отдельной строкой, всегда как списание
        if fee:
            fee_row = dict(r)
            fee_row.update({
                "Документ": "Списание",
                "Сумма": -fee,
                "Вид операции": "Комиссия",
            })
            out_rows.append(fee_row)
    rows = out_rows
    print(f"  в периоде: {len(rows)} строк (включая комиссии)")

    balances, on_date = [], []
    if BALANCE_CURRENCIES:
        print("\nЗапрашиваю остатки...")
        balances = fetch_balances()
        moment = parse_balance_at(end)
        print(f"Считаю остаток на {moment:%d.%m.%Y %H:%M:%S} МСК...")
        on_date = balances_at(balances, moment)

    card_rows = []
    if CARDSPRO:
        cp_rows, card_rows = fetch_cardspro(start, end, parse_balance_at(end))
        rows = rows + cp_rows
        print(f"  CardsPro: {len(cp_rows)} строк оборотов")

    with pd.ExcelWriter(OUTPUT_FILE) as xw:
        pd.DataFrame(rows, columns=[
            "Дата", "День", "Документ", "Сумма", "Валюта", "Информация",
            "Вид операции", "Организация", "Файл", "Комментарий",
            "Статус", "Тип", "Время (МСК)",
        ]).to_excel(xw, sheet_name="Обороты", index=False)
        if on_date:
            pd.DataFrame(on_date).to_excel(xw, sheet_name="Остатки", index=False)
        if balances:
            pd.DataFrame(balances).to_excel(xw, sheet_name="Текущие остатки", index=False)
        if card_rows:
            pd.DataFrame(card_rows).to_excel(xw, sheet_name="Карты CardsPro", index=False)
        if DEST_NOT_FOUND:
            pd.DataFrame(DEST_NOT_FOUND).to_excel(xw, sheet_name="Нет реквизитов", index=False)
        if CARDSPRO_ERRORS:
            pd.DataFrame({"Ошибка CardsPro": CARDSPRO_ERRORS}).to_excel(
                xw, sheet_name="Ошибки CardsPro", index=False)

    if CARDSPRO_ERRORS:
        print(f"\n!!! ВНИМАНИЕ: CardsPro — {len(CARDSPRO_ERRORS)} ошибок "
              f"(лист 'Ошибки CardsPro'). Запустите скрипт ещё раз.")

    if BALANCE_ERRORS:
        print("\n!!! ВНИМАНИЕ: не получены остатки по валютам: "
              + ", ".join(BALANCE_ERRORS)
              + ". Они помечены в отчёте как ОШИБКА — запустите скрипт ещё раз.")
    if DEST_NOT_FOUND:
        print(f"\nВНИМАНИЕ: у {len(DEST_NOT_FOUND)} выплат не найден номер карты/счёта. "
              f"Ответы API — на листе 'Нет реквизитов'.")

    print(f"\nГотово! Оборотов: {len(rows)}, счетов в остатках: {len(balances)}")
    print(OUTPUT_FILE)


if __name__ == "__main__":
    main()
