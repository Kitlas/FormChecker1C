"""
server_1c.py — API для юзерскрипта проверки формы сертификата.

Отдаёт данные сотрудника из Справочник.Сотрудники, чтобы браузерный скрипт
сверил с ними то, что человек набил в форме.

ГЛАВНОЕ ОТЛИЧИЕ ОТ ПРЕДЫДУЩЕЙ ВЕРСИИ
------------------------------------
Раньше каждый запрос заново поднимал COM-коннектор и подключался к 1С —
это ~2.3 секунды на любой запрос, даже на /health. Теперь подключение
одно на весь процесс и живёт в отдельном потоке (COM это требует),
а запросы к нему выстраиваются в очередь. Ответ стал ~0.05 с.

Если 1С перезапустили и подключение протухло — следующий запрос
переподключится сам, повторив операцию один раз.

ЗАПУСК
------
    pip install -r requirements.txt
    python server_1c.py

    python server_1c.py --selftest   проверка логики без 1С и без окна

ЭНДПОИНТЫ
---------
    GET /                страница состояния для браузера
    GET /health          живо ли подключение к 1С
    GET /stats           счётчики: запросы, ошибки, время ответа по эндпоинтам
    GET /find-employee   поиск по ИНН или по ФИО (его и зовёт юзерскрипт)
    GET /find-by-inn     поиск физлица/сотрудника по ИНН
    GET /metadata        справочники, похожие на сотрудников
    GET /all-catalogs    все справочники базы
"""

import datetime
import os
import sys
import threading
import time
import traceback
from html import escape
from unittest.mock import patch
from concurrent.futures import ThreadPoolExecutor

import pythoncom
import pywintypes
import win32com.client
import uvicorn

from fastapi import FastAPI, Query, Response
from fastapi.responses import HTMLResponse

from config_1c import COM_CONNECTOR, connection_target, make_connection_string


PORT = 8765

# Сертификаты сотрудников — для колонки «скоро истекают» в окне мониторинга.
CERT_DOCUMENT = "Документ.Сертификаты"
CERT_END_FIELD = "ДатаОкончанияСертификата"


# =============================================================================
# Подключение к 1С: одно на процесс, в своём потоке
# =============================================================================
#
# COM-объект принадлежит потоку, который его создал, поэтому все обращения
# к 1С идут через пул ровно из одного потока. Побочный эффект — запросы
# выполняются по очереди, для внутреннего инструмента это нормально.

_connection = None
_connect_lock = threading.Lock()


def _init_com_thread():
    pythoncom.CoInitialize()


_com_pool = ThreadPoolExecutor(max_workers=1, thread_name_prefix="1c-com", initializer=_init_com_thread)


def _get_connection():
    global _connection

    if _connection is None:
        connector = win32com.client.Dispatch(COM_CONNECTOR)
        _connection = connector.Connect(make_connection_string())

        STATS["connects"] += 1
        STATS["connected_at"] = time.time()

    return _connection


def _call_with_retry(work):
    global _connection

    try:
        return work(_get_connection())
    except Exception:
        # Подключение могло протухнуть (перезапуск 1С) — рвём и пробуем ещё раз.
        # Все операции здесь только читают, поэтому повтор безопасен.
        _connection = None
        return work(_get_connection())


def com(work):
    """Выполняет work(подключение_к_1С) в единственном COM-потоке."""
    return _com_pool.submit(_call_with_retry, work).result()


def drop_connection():
    """Забыть текущее подключение — следующий запрос создаст новое."""
    global _connection
    _connection = None


# =============================================================================
# Счётчики для окна мониторинга
# =============================================================================

STATS = {
    "started_at": time.time(),
    "connected_at": None,
    "connects": 0,
    "requests": 0,
    "errors": 0,
    "last_error": "",
    "by_path": {},
}


def record(path, seconds, failed):
    STATS["requests"] += 1

    if failed:
        STATS["errors"] += 1

    entry = STATS["by_path"].setdefault(path, {"count": 0, "errors": 0, "total_seconds": 0.0, "max_seconds": 0.0})
    entry["count"] += 1
    entry["errors"] += 1 if failed else 0
    entry["total_seconds"] += seconds
    entry["max_seconds"] = max(entry["max_seconds"], seconds)


def stats_snapshot():
    now = time.time()

    paths = {
        path: {
            "count": entry["count"],
            "errors": entry["errors"],
            "avg_seconds": round(entry["total_seconds"] / entry["count"], 3) if entry["count"] else 0.0,
            "max_seconds": round(entry["max_seconds"], 3),
        }
        for path, entry in STATS["by_path"].items()
    }

    return {
        "ok": True,
        "uptime_seconds": round(now - STATS["started_at"], 1),
        "connected": _connection is not None,
        "connected_seconds": round(now - STATS["connected_at"], 1) if STATS["connected_at"] else None,
        "connects": STATS["connects"],
        "requests": STATS["requests"],
        "errors": STATS["errors"],
        "last_error": STATS["last_error"],
        "by_path": paths,
    }


# =============================================================================
# Приложение
# =============================================================================

app = FastAPI(title="1C Form Checker")


@app.middleware("http")
async def cors_and_stats(request, call_next):
    """CORS для юзерскрипта плюс замер времени ответа.

    CORSMiddleware здесь не используется намеренно: вместе с этим обработчиком
    он дублировал заголовок Access-Control-Allow-Origin, и браузер отклонял ответ.
    """
    started = time.monotonic()
    failed = False

    if request.method == "OPTIONS":
        response = Response(status_code=204)
    else:
        try:
            response = await call_next(request)
            # 404 на несуществующий адрес — не поломка сервера, в ошибки не пишем.
            failed = response.status_code >= 500
        except Exception as e:
            STATS["last_error"] = f"{type(e).__name__}: {e}"
            record(request.url.path, time.monotonic() - started, True)
            raise

    record(request.url.path, time.monotonic() - started, failed)

    origin = request.headers.get("origin")

    allowed_origin = os.getenv("FORMCHECKER_FORM_ORIGIN")
    if origin and origin == allowed_origin:
        response.headers["Access-Control-Allow-Origin"] = origin
        response.headers["Access-Control-Allow-Methods"] = "GET, OPTIONS"
        response.headers["Access-Control-Allow-Headers"] = "Accept"
        response.headers["Access-Control-Allow-Private-Network"] = "true"
        response.headers["Access-Control-Max-Age"] = "86400"
        response.headers["Vary"] = "Origin"

    return response


def fail(error):
    """Единый ответ об ошибке. Заодно кладёт её в статистику."""
    STATS["last_error"] = str(error)

    return {
        "ok": False,
        "error": str(error),
        "trace": traceback.format_exc(),
    }


@app.get("/", response_class=HTMLResponse)
def index():
    """Страница состояния: открывается с любого ПК сети, ничего ставить не надо."""
    try:
        com(lambda connection: connection.NewObject("Запрос"))
        alive, note = True, "подключение к 1С живо"
    except Exception as e:
        drop_connection()
        alive, note = False, str(e)

    return render_index(alive, note, stats_snapshot())


def render_index(alive, note, snapshot):
    server, base = connection_target()
    rows = "".join(
        "<tr><td>{}</td><td>{}</td><td>{}</td><td>{:.3f} с</td><td>{:.3f} с</td></tr>".format(
            escape(path), entry["count"], entry["errors"], entry["avg_seconds"], entry["max_seconds"]
        )
        for path, entry in sorted(snapshot["by_path"].items(), key=lambda item: -item[1]["count"])
    )

    return """<!doctype html>
<html lang="ru"><head><meta charset="utf-8">
<meta http-equiv="refresh" content="10">
<title>1С Form Checker — состояние</title>
<style>
 body {{ font: 14px Arial, sans-serif; margin: 24px; color: #111; }}
 .state {{ font-size: 20px; font-weight: bold; color: {color}; margin-bottom: 4px; }}
 .note {{ color: #555; margin-bottom: 18px; }}
 table {{ border-collapse: collapse; margin-top: 8px; }}
 th, td {{ border: 1px solid #ddd; padding: 5px 10px; text-align: left; }}
 th {{ background: #f5f5f5; }}
 td:nth-child(n+2) {{ text-align: right; }}
 .grey {{ color: #777; font-size: 12px; margin-top: 18px; }}
 a {{ color: #1565c0; }}
</style></head><body>
<div class="state">{dot} {state}</div>
<div class="note">1С {server} / база {base} — {note}</div>
<div>Сервер работает {uptime} с · запросов {requests} · ошибок {errors} ·
 подключений к 1С {connects}{connected}</div>
<table><tr><th>Адрес</th><th>Запросов</th><th>Ошибок</th><th>Средне</th><th>Максимум</th></tr>{rows}</table>
<div class="grey">Страница сама обновляется каждые 10 секунд.
 Ещё есть: <a href="/health">/health</a>, <a href="/stats">/stats</a>,
 <a href="/metadata">/metadata</a>, <a href="/all-catalogs">/all-catalogs</a>.</div>
</body></html>""".format(
        color="#2e7d32" if alive else "#c62828",
        dot="●",
        state="Сервер работает, 1С отвечает" if alive else "Нет связи с 1С",
        server=escape(server),
        base=escape(base),
        note=escape(note),
        uptime=snapshot["uptime_seconds"],
        requests=snapshot["requests"],
        errors=snapshot["errors"],
        connects=snapshot["connects"],
        connected=" (держится {} с)".format(snapshot["connected_seconds"]) if snapshot["connected_seconds"] else "",
        rows=rows or "<tr><td colspan='5'>запросов ещё не было</td></tr>",
    )


@app.get("/favicon.ico")
def favicon():
    # Без этого браузер на каждой странице ловит 404 и засоряет статистику.
    return Response(status_code=204)


@app.get("/health")
def health():
    try:
        # Дешёвый вызов: проверяет, что подключение живое, без запроса к базе.
        com(lambda connection: connection.NewObject("Запрос"))
        server, base = connection_target()
        return {
            "ok": True,
            "message": "Подключение к 1С успешно",
            "server": server,
            "base": base,
            "connected_seconds": round(time.time() - STATS["connected_at"], 1) if STATS["connected_at"] else None,
        }

    except Exception as e:
        drop_connection()
        return fail(e)


@app.get("/stats")
def stats():
    return stats_snapshot()


@app.get("/object-fields")
def object_fields(
    name: str = Query(..., description="имя объекта, например Сертификаты"),
    kind: str = Query("Документ", description="Документ или Справочник"),
):
    """Реквизиты документа или справочника.

    Нужен, чтобы подбирать имена полей для запросов, не угадывая их по формам
    в конфигураторе. Только чтение метаданных, к данным не обращается.
    """
    try:
        collection_name = "Справочники" if kind == "Справочник" else "Документы"

        def work(connection):
            collection = getattr(getattr(connection, "Метаданные"), collection_name)
            count = getattr(collection, "Количество")()

            for i in range(count):
                item = getattr(collection, "Получить")(i)

                if str(getattr(item, "Имя")) != name:
                    continue

                attributes = getattr(item, "Реквизиты")
                result = []

                for j in range(getattr(attributes, "Количество")()):
                    attribute = getattr(attributes, "Получить")(j)
                    result.append({
                        "name": str(getattr(attribute, "Имя")),
                        "synonym": str(getattr(attribute, "Синоним")),
                        "type": str(getattr(attribute, "Тип")),
                    })

                return result

            return None

        fields = com(work)

        if fields is None:
            return {"ok": False, "error": f"{kind} «{name}» не найден"}

        return {"ok": True, "kind": kind, "name": name, "count": len(fields), "fields": fields}

    except Exception as e:
        return fail(e)


# =============================================================================
# Запросы к 1С
# =============================================================================

def value_to_str(value):
    """Переводит значение 1С в строку. Даты — в формате ДД.ММ.ГГГГ."""
    try:
        if hasattr(value, "strftime"):
            return value.strftime("%d.%m.%Y")
    except Exception:
        pass

    try:
        return str(value).strip()
    except Exception:
        return ""


def query_rows(query_text, params, fields):
    """Выполняет запрос 1С и возвращает список словарей по списку полей."""

    def work(connection):
        query = connection.NewObject("Запрос")
        setattr(query, "Текст", query_text)

        for key, value in params.items():
            getattr(query, "УстановитьПараметр")(key, value)

        selection = getattr(getattr(query, "Выполнить")(), "Выбрать")()
        rows = []

        while getattr(selection, "Следующий")():
            row = {}

            for field in fields:
                try:
                    row[field] = value_to_str(getattr(selection, field))
                except Exception:
                    row[field] = ""

            rows.append(row)

        return rows

    return com(work)


def catalog_list(only_people=False):
    """Список справочников базы."""

    def work(connection):
        catalogs = getattr(getattr(connection, "Метаданные"), "Справочники")
        count = getattr(catalogs, "Количество")()
        result = []

        for i in range(count):
            item = getattr(catalogs, "Получить")(i)
            name = str(getattr(item, "Имя"))
            synonym = str(getattr(item, "Синоним"))

            if only_people and not looks_like_people_catalog(name, synonym):
                continue

            result.append({"name": name, "synonym": synonym})

        return result

    return com(work)


def looks_like_people_catalog(name, synonym):
    text = name + " " + synonym
    return any(marker in text for marker in ("Сотруд", "Физ", "Работ"))


@app.get("/metadata")
def metadata():
    """Справочники, похожие на сотрудников и физлиц."""
    try:
        return {"ok": True, "catalogs": catalog_list(only_people=True)}
    except Exception as e:
        return fail(e)


@app.get("/all-catalogs")
def all_catalogs():
    """Все справочники базы."""
    try:
        catalogs = catalog_list()
        return {"ok": True, "count": len(catalogs), "catalogs": catalogs}
    except Exception as e:
        return fail(e)


# =============================================================================
# Сертификаты, у которых подходит срок
# =============================================================================

CERT_FIELDS = ["ПолноеФИО", "ФИО_Сотрудник", "ФИО_СотрПолное", "ДатаОкончания"]
CERT_EXTRA_FIELDS = ["ТипСертификата", "УдостоверяющийЦентр"]

CERT_BASE_SELECT = """
    Сертификаты.ПолноеФИО КАК ПолноеФИО,
    Сертификаты.Сотрудник.Наименование КАК ФИО_Сотрудник,
    Сертификаты.Сотрудник.ПолноеФИО КАК ФИО_СотрПолное,
    Сертификаты.{end} КАК ДатаОкончания
""".format(end=CERT_END_FIELD)

CERT_EXTRA_SELECT = """,
    Сертификаты.ТипСертификата КАК ТипСертификата,
    Сертификаты.УдостоверяющийЦентр КАК УдостоверяющийЦентр
"""

CERT_TAIL = f"""
ИЗ
    {CERT_DOCUMENT} КАК Сертификаты
ГДЕ
    НЕ Сертификаты.ПометкаУдаления
    И Сертификаты.{CERT_END_FIELD} >= &Нач
"""

# Уволен есть у самого документа — берём его, а не Сотрудник.Уволен:
# у части документов сотрудник может быть не заполнен.
CERT_NOT_FIRED = "\n    И НЕ Сертификаты.Уволен\n"

# Признаки этапа. Именно ими в 1С разложены вкладки списка документов
# («Сертификат получен», «Аннулированные» и прочие).
CERT_FLAGS = [
    "НаПодписи",
    "ПоданоЗаявление",
    "ОдобреноЗаявление",
    "ОтказаноЗаявление",
    "ГотовностьСертификата",
    "ПолученСертификат",
    "СертификатПросрочен",
    "ПеревыпускСертификата",
    "ПеревыпускСертификатаПризнак",
    "Уволен",
]


def is_true(value):
    return str(value).strip().lower() in ("true", "истина", "1", "-1", "да")


@app.get("/certificate-stages")
def certificate_stages():
    """Сколько документов приходится на каждое сочетание признаков этапа.

    Диагностика: по ней видно, каким набором флагов в 1С отделены
    «Сертификат получен» и «Аннулированные». Только чтение.
    """
    try:
        select = ",\n    ".join(f"Сертификаты.{flag} КАК {flag}" for flag in CERT_FLAGS)
        text = f"ВЫБРАТЬ\n    {select}\nИЗ\n    {CERT_DOCUMENT} КАК Сертификаты\nГДЕ\n    НЕ Сертификаты.ПометкаУдаления"

        rows = query_rows(text, {}, CERT_FLAGS)
        counts = {}

        for row in rows:
            key = tuple(flag for flag in CERT_FLAGS if is_true(row.get(flag)))
            counts[key] = counts.get(key, 0) + 1

        combinations = sorted(
            ({"count": count, "flags": list(key) or ["— ни одного —"]} for key, count in counts.items()),
            key=lambda item: -item["count"],
        )

        per_flag = {
            flag: sum(1 for row in rows if is_true(row.get(flag)))
            for flag in CERT_FLAGS
        }

        return {"ok": True, "documents": len(rows), "per_flag": per_flag, "combinations": combinations}

    except Exception as e:
        return fail(e)


# Действующий сертификат = «Сертификат получен (6 этап)» в списке документов.
# Сверено по числам: СертификатПросрочен стоит у 237 документов — ровно столько
# на вкладке «Аннулированные», а ПолученСертификат без СертификатПросрочен
# даёт 76 — ровно вкладка «Сертификат получен».
CERT_ACTIVE_STAGE = "\n    И Сертификаты.ПолученСертификат\n    И НЕ Сертификаты.СертификатПросрочен\n"


def cert_queries(include_fired, only_active=True):
    """Варианты запроса от самого полного к самому простому.

    Если какое-то имя реквизита вдруг не совпадёт, запрос упадёт и сервер
    возьмёт следующий вариант: список останется живым, просто без части
    отбора. Что именно сработало, видно в ответе — query_variant.
    """
    optional = ""

    if only_active:
        optional += CERT_ACTIVE_STAGE

    if not include_fired:
        optional += CERT_NOT_FIRED

    variants = []

    if optional:
        variants.append(("full", "ВЫБРАТЬ" + CERT_BASE_SELECT + CERT_EXTRA_SELECT + CERT_TAIL + optional, True, True))
        variants.append(("no_extra", "ВЫБРАТЬ" + CERT_BASE_SELECT + CERT_TAIL + optional, False, True))

    variants.append(("no_filters", "ВЫБРАТЬ" + CERT_BASE_SELECT + CERT_EXTRA_SELECT + CERT_TAIL, True, False))
    variants.append(("base", "ВЫБРАТЬ" + CERT_BASE_SELECT + CERT_TAIL, False, False))

    return variants
# Верхней границы в запросе намеренно нет: чтобы понять, действующий это
# сертификат или уже перевыпущенный, нужно видеть и более поздние документы
# того же сотрудника. Окно дат применяется потом, в shape_certificates.


def parse_ddmmyyyy(text):
    try:
        return datetime.datetime.strptime(str(text).strip(), "%d.%m.%Y").date()
    except Exception:
        return None


def matches_filter(value, wanted):
    """Пустой фильтр пропускает всё; иначе — подстрока без учёта регистра.

    Сравниваем по представлению значения: ТипСертификата и УдостоверяющийЦентр
    могут быть и ссылкой, и перечислением, и строкой — так работает в любом случае.
    """
    wanted = (wanted or "").strip().lower()

    if not wanted:
        return True

    return wanted in str(value or "").strip().lower()


def shape_certificates(rows, today, days, expired_days, cert_type="", center=""):
    """Оставляет по каждому сотруднику ОДИН — самый поздний — сертификат.

    В базе лежат и старые документы: человек перевыпустил сертификат, а
    предыдущий остался со своей датой. Если брать все подряд, в списке
    появляются «истёк N дней назад» у людей, у которых на самом деле всё
    в порядке. Поэтому сначала берём максимум даты по человеку и только
    потом смотрим, попадает ли он в интересующее окно.
    """
    latest = {}

    for row in rows:
        if not matches_filter(row.get("ТипСертификата"), cert_type):
            continue

        if not matches_filter(row.get("УдостоверяющийЦентр"), center):
            continue

        fio = (row.get("ФИО_СотрПолное") or row.get("ФИО_Сотрудник") or row.get("ПолноеФИО") or "").strip()
        end = parse_ddmmyyyy(row.get("ДатаОкончания"))

        if not fio or end is None:
            continue

        key = " ".join(fio.lower().split())
        current = latest.get(key)

        if current is None or end > current["end"]:
            latest[key] = {
                "fio": fio,
                "end": end,
                "type": str(row.get("ТипСертификата") or "").strip(),
                "center": str(row.get("УдостоверяющийЦентр") or "").strip(),
            }

    items = []

    for entry in latest.values():
        days_left = (entry["end"] - today).days

        if days_left > days or days_left < -expired_days:
            continue

        items.append({
            "fio": entry["fio"],
            "end_date": entry["end"].strftime("%d.%m.%Y"),
            "days_left": days_left,
            "type": entry["type"],
            "center": entry["center"],
        })

    items.sort(key=lambda item: item["days_left"])
    return items


@app.get("/expiring-certificates")
def expiring_certificates(
    days: int = Query(60, ge=1, le=365, description="на сколько дней вперёд смотреть"),
    expired_days: int = Query(30, ge=0, le=365, description="сколько дней показывать уже истёкшие"),
    cert_type: str = Query("", description="отбор по типу сертификата, например ФЛ; пусто — все"),
    center: str = Query("", description="отбор по удостоверяющему центру, например УЦФК; пусто — все"),
    include_fired: bool = Query(False, description="показывать сертификаты уволенных сотрудников"),
    only_active: bool = Query(True, description="только действующие: этап «Сертификат получен», без аннулированных"),
):
    """Сертификаты, срок которых подходит к концу.

    Уже истёкшие тоже попадают в выдачу (по умолчанию за последние 30 дней):
    иначе сертификат исчезал бы из списка ровно в тот день, когда им нужно
    заняться в первую очередь. У них days_left отрицательный.
    """
    try:
        today = datetime.date.today()

        params = {"Нач": pywintypes.Time(today - datetime.timedelta(days=expired_days))}

        rows = None
        used = ""
        extra_ok = False
        fired_excluded = False
        errors = []

        for name, text, has_extra, skips_fired in cert_queries(include_fired, only_active):
            fields = CERT_FIELDS + (CERT_EXTRA_FIELDS if has_extra else [])

            try:
                rows = query_rows(text, params, fields)
                used, extra_ok, fired_excluded = name, has_extra, skips_fired
                break
            except Exception as e:
                errors.append("{}: {}".format(name, e))
                drop_connection()

        if rows is None:
            return fail("ни один вариант запроса не выполнился — " + "; ".join(errors))

        items = shape_certificates(rows, today, days, expired_days, cert_type, center)

        return {
            "ok": True,
            "count": len(items),
            "soon": sum(1 for item in items if item["days_left"] <= 30),
            "filters_available": extra_ok,   # false = реквизиты названы иначе, отбор не работает
            "fired_excluded": fired_excluded,
            "only_active": only_active and fired_excluded,
            "query_variant": used,
            "items": items,
        }

    except Exception as e:
        return fail(e)


# =============================================================================
# Поиск по ИНН в физлицах / сотрудниках
# =============================================================================

INN_VARIANTS = [
    {
        "source": "Справочник.ФизическиеЛица",
        "fields": ["ФИО", "ИНН", "СНИЛС"],
        "query": """
        ВЫБРАТЬ ПЕРВЫЕ 1
            ФизЛица.Наименование КАК ФИО,
            ФизЛица.ИНН КАК ИНН,
            ФизЛица.СтраховойНомерПФР КАК СНИЛС
        ИЗ
            Справочник.ФизическиеЛица КАК ФизЛица
        ГДЕ
            ФизЛица.ИНН = &ИНН
        """,
    },
    {
        "source": "Справочник.Сотрудники",
        "fields": ["Сотрудник", "ФИО", "ИНН", "СНИЛС"],
        "query": """
        ВЫБРАТЬ ПЕРВЫЕ 1
            Сотр.Наименование КАК Сотрудник,
            Сотр.ФизическоеЛицо.Наименование КАК ФИО,
            Сотр.ФизическоеЛицо.ИНН КАК ИНН,
            Сотр.ФизическоеЛицо.СтраховойНомерПФР КАК СНИЛС
        ИЗ
            Справочник.Сотрудники КАК Сотр
        ГДЕ
            Сотр.ФизическоеЛицо.ИНН = &ИНН
        """,
    },
]


@app.get("/find-by-inn")
def find_by_inn(inn: str = Query(...)):
    inn = only_digits(inn)

    if len(inn) != 12:
        return {"ok": False, "found": False, "error": "ИНН должен содержать 12 цифр"}

    query_errors = []

    for variant in INN_VARIANTS:
        try:
            rows = query_rows(variant["query"], {"ИНН": inn}, variant["fields"])

            if rows:
                return {"ok": True, "found": True, "source": variant["source"], "data": rows[0]}

        except Exception as e:
            query_errors.append({"source": variant["source"], "error": str(e)})

    return {
        "ok": True,
        "found": False,
        "message": "Сотрудник с таким ИНН не найден",
        "query_errors": query_errors,
    }


# =============================================================================
# Поиск сотрудника — это и зовёт юзерскрипт
# =============================================================================

EMPLOYEE_FIELDS = [
    "Ссылка", "Код", "Наименование", "ФИО", "Фамилия", "Имя", "Отчество",
    "ДатаРождения", "МестоРождения", "ИНН", "СНИЛС",
    "ПаспортСерия", "ПаспортНомер", "ПаспортДата", "ПаспортКод", "ПаспортВыдан",
    "Email", "ДатаПриказа", "НомерПриказа", "Телефон",
    "Должность", "Подразделение", "Врач", "Уволен",
]

EMPLOYEE_SELECT = """
ВЫБРАТЬ ПЕРВЫЕ 5
 Сотр.Ссылка КАК Ссылка,
 Сотр.Код КАК Код,
 Сотр.Наименование КАК Наименование,
 Сотр.ПолноеФИО КАК ФИО,
 Сотр.Фамилия КАК Фамилия,
 Сотр.Имя КАК Имя,
 Сотр.Отчество КАК Отчество,
 Сотр.ДатаРождения КАК ДатаРождения,
 Сотр.МестоРождения КАК МестоРождения,
 Сотр.ИНН КАК ИНН,
 Сотр.Снилс КАК СНИЛС,
 Сотр.ПаспортСерия КАК ПаспортСерия,
 Сотр.ПаспортНомер КАК ПаспортНомер,
 Сотр.ПаспортДата КАК ПаспортДата,
 Сотр.ПаспортКод КАК ПаспортКод,
 Сотр.ПаспортВыдан КАК ПаспортВыдан,
 Сотр.ЕмайлСотрудника КАК Email,
 Сотр.ДатаПриказа КАК ДатаПриказа,
 Сотр.НомерПриказа КАК НомерПриказа,
 Сотр.Телефон КАК Телефон,
 Сотр.Должность.Наименование КАК Должность,
 Сотр.Отделение.Наименование КАК Подразделение,
 Сотр.Врач КАК Врач,
 Сотр.Уволен КАК Уволен
ИЗ
 Справочник.Сотрудники КАК Сотр
"""

WHERE_INN = "ГДЕ Сотр.ИНН = &ИНН"

WHERE_FIO = """
ГДЕ
    (
        Сотр.Фамилия = &Фамилия
        И Сотр.Имя = &Имя
    )
    ИЛИ Сотр.ПолноеФИО ПОДОБНО &ФИОПодобно
    ИЛИ Сотр.Наименование ПОДОБНО &ФИОПодобно
"""


def only_digits(value):
    return "".join(ch for ch in (value or "") if ch.isdigit())


def fio_like(surname, name, patronymic):
    if patronymic:
        return f"{surname}%{name}%{patronymic}%"

    return f"{surname}%{name}%"


def short_row(row):
    """Урезанная строка для списка совпадений: без паспортных данных."""
    return {
        "ФИО": row.get("ФИО") or row.get("Наименование", ""),
        "Код": row.get("Код", ""),
        "Должность": row.get("Должность", ""),
        "Уволен": row.get("Уволен", ""),
    }


@app.get("/find-employee")
def find_employee(
    inn: str = Query(""),
    surname: str = Query(""),
    name: str = Query(""),
    patronymic: str = Query(""),
):
    """Поиск сотрудника: по ИНН, если он передан, иначе по ФИО."""
    inn = only_digits(inn)
    surname = surname.strip()
    name = name.strip()
    patronymic = patronymic.strip()

    try:
        if len(inn) == 12:
            rows = query_rows(EMPLOYEE_SELECT + WHERE_INN, {"ИНН": inn}, EMPLOYEE_FIELDS)
            return employee_answer(rows, "inn", f"Сотрудник с ИНН {inn} не найден")

        if surname and name:
            params = {
                "Фамилия": surname,
                "Имя": name,
                "ФИОПодобно": fio_like(surname, name, patronymic),
            }

            rows = query_rows(EMPLOYEE_SELECT + WHERE_FIO, params, EMPLOYEE_FIELDS)
            fio = " ".join(part for part in (surname, name, patronymic) if part)

            return employee_answer(rows, "fio", f"Сотрудник с ФИО «{fio}» не найден")

        return {"ok": False, "found": False, "error": "Для поиска нужен ИНН или ФИО"}

    except Exception as e:
        answer = fail(e)
        answer["found"] = False
        return answer


def employee_answer(rows, search, not_found_message):
    if not rows:
        return {"ok": True, "found": False, "search": search, "message": not_found_message}

    return {
        "ok": True,
        "found": True,
        "search": search,
        "source": "Справочник.Сотрудники",
        "data": rows[0],
        "matches": len(rows),
        # Полные данные отдаём только по первому совпадению: остальным
        # паспорта в браузере делать нечего.
        "all": [short_row(row) for row in rows],
    }


# =============================================================================
# Самопроверка — гоняет логику на поддельном подключении, 1С не нужна
# =============================================================================

@patch.dict(os.environ, {"FORMCHECKER_1C_SERVER": "1c.example.test", "FORMCHECKER_1C_BASE": "TestBase",
                         "FORMCHECKER_1C_USER": "", "FORMCHECKER_1C_PASSWORD": ""})
def selftest():
    import datetime

    class FakeSelection:
        def __init__(self, rows):
            self.rows = rows
            self.index = -1

        def Следующий(self):
            self.index += 1
            return self.index < len(self.rows)

        def __getattr__(self, field):
            return self.rows[self.index].get(field, "")

    class FakeQuery:
        def __init__(self, connection):
            self.connection = connection
            self.Текст = ""
            self.params = {}

        def УстановитьПараметр(self, key, value):
            self.params[key] = value

        def Выполнить(self):
            self.connection.queries.append((self.Текст, dict(self.params)))
            return self

        def Выбрать(self):
            return FakeSelection(self.connection.rows)

    class FakeConnection:
        def __init__(self, rows):
            self.rows = rows
            self.queries = []
            self.broken = False

        def NewObject(self, kind):
            if self.broken:
                raise RuntimeError("соединение разорвано")

            return FakeQuery(self)

    created = []

    def fake_dispatch(progid):
        assert progid == COM_CONNECTOR, progid

        class Connector:
            def Connect(self, connection_string):
                assert connection_string == 'Srvr="1c.example.test";Ref="TestBase";'
                connection = FakeConnection([
                    {"Фамилия": "Иванов", "Имя": "Пётр", "ДатаРождения": datetime.date(1990, 2, 1), "Код": "007"},
                    {"Фамилия": "Иванов", "Имя": "Павел", "Код": "008"},
                ])
                created.append(connection)
                return connection

        return Connector()

    real_dispatch = win32com.client.Dispatch
    win32com.client.Dispatch = fake_dispatch
    drop_connection()
    STATS["connects"] = 0

    try:
        assert value_to_str(datetime.date(1990, 2, 1)) == "01.02.1990"
        assert value_to_str(None) == "None"
        assert only_digits("12-34 56") == "123456"
        assert fio_like("Иванов", "Пётр", "") == "Иванов%Пётр%"
        assert fio_like("Иванов", "Пётр", "Ильич") == "Иванов%Пётр%Ильич%"

        # Подключение создаётся один раз на много запросов — ради этого всё и затевалось.
        for _ in range(5):
            rows = query_rows(EMPLOYEE_SELECT + WHERE_INN, {"ИНН": "500100732259"}, EMPLOYEE_FIELDS)

        assert len(created) == 1, f"подключений создано {len(created)}, ждали 1"
        assert rows[0]["Фамилия"] == "Иванов", rows[0]
        assert rows[0]["ДатаРождения"] == "01.02.1990", rows[0]
        assert created[0].queries[0][1] == {"ИНН": "500100732259"}

        # Протухшее подключение переустанавливается само, запрос не теряется.
        created[0].broken = True
        rows = query_rows(EMPLOYEE_SELECT + WHERE_INN, {"ИНН": "500100732259"}, EMPLOYEE_FIELDS)

        assert len(created) == 2, f"переподключений {len(created)}, ждали 2"
        assert rows[0]["Фамилия"] == "Иванов"

        # В список совпадений паспортные данные не попадают.
        answer = employee_answer(
            [{"ФИО": "Иванов Пётр", "Код": "007", "ПаспортНомер": "123456", "Должность": "Врач"}],
            "fio",
            "нет",
        )
        assert answer["all"][0] == {"ФИО": "Иванов Пётр", "Код": "007", "Должность": "Врач", "Уволен": ""}
        assert "ПаспортНомер" not in answer["all"][0]
        assert answer["data"]["ПаспортНомер"] == "123456"

        assert employee_answer([], "inn", "не найден")["found"] is False

        # Статистика считает среднее и максимум по эндпоинту.
        STATS["by_path"].clear()
        record("/find-employee", 0.1, False)
        record("/find-employee", 0.3, True)

        snapshot = stats_snapshot()
        assert snapshot["by_path"]["/find-employee"] == {
            "count": 2, "errors": 1, "avg_seconds": 0.2, "max_seconds": 0.3
        }, snapshot["by_path"]

        # Страница состояния: рисуется в обоих состояниях, текст ошибки экранируется.
        page = render_index(True, "подключение к 1С живо", stats_snapshot())
        assert "Сервер работает, 1С отвечает" in page
        assert "/find-employee" in page

        page = render_index(False, "<обрыв связи>", stats_snapshot())
        assert "Нет связи с 1С" in page
        assert "&lt;обрыв связи&gt;" in page, "текст ошибки должен экранироваться"

        # Сертификаты: по человеку берём только действующий (самый поздний).
        today = datetime.date(2026, 9, 3)
        row = lambda fio, date: {"ПолноеФИО": fio, "ФИО_Сотрудник": "", "ФИО_СотрПолное": "", "ДатаОкончания": date}

        certs = shape_certificates([
            row("Петров П.П.", "01.10.2026"),
            row("Иванов И.И.", "10.09.2026"),
            {"ПолноеФИО": "дубль", "ФИО_Сотрудник": "", "ФИО_СотрПолное": "Иванов И.И.", "ДатаОкончания": "10.09.2026"},
            row("Сидоров С.С.", "20.08.2026"),
            row("Без даты", ""),
            # Сидоров перевыпустил сертификат: старый истёк, но новый действует
            # ещё полгода — в списке его быть не должно.
            row("Сидоров Д.С.", "27.08.2026"),
            row("Сидоров Д.С.", "10.03.2027"),
            # А у Катаева нового нет — он остаётся, ему и надо заняться.
            row("Катаев М.А.", "29.08.2026"),
        ], today, days=60, expired_days=30)

        names = [c["fio"] for c in certs]
        assert names == ["Сидоров С.С.", "Катаев М.А.", "Иванов И.И.", "Петров П.П."], names
        assert "Сидоров Д.С." not in names, "перевыпущенный сертификат не должен попадать в список"
        assert certs[0]["days_left"] == -14, certs[0]      # уже истёк
        assert certs[1]["days_left"] == -5, certs[1]
        assert certs[2]["days_left"] == 7, certs[2]
        assert certs[3]["days_left"] == 28, certs[3]

        # Границы окна: то, что дальше days или истекло раньше expired_days, отсекается.
        far = shape_certificates([row("Далёкий", "01.03.2027"), row("Древний", "01.01.2026")],
                                 today, days=60, expired_days=30)
        assert far == [], far

        # Отбор по типу и удостоверяющему центру.
        typed = [
            dict(row("Физик", "18.09.2026"), ТипСертификата="ФЛ", УдостоверяющийЦентр="УЦФК"),
            dict(row("Юрик", "18.09.2026"), ТипСертификата="ЮЛ", УдостоверяющийЦентр="УЦФК"),
            dict(row("Чужой", "18.09.2026"), ТипСертификата="ФЛ", УдостоверяющийЦентр="Другой УЦ"),
        ]

        assert len(shape_certificates(typed, today, 60, 30)) == 3, "пустой фильтр пропускает всё"
        assert [c["fio"] for c in shape_certificates(typed, today, 60, 30, cert_type="ФЛ")] == ["Физик", "Чужой"]
        assert [c["fio"] for c in shape_certificates(typed, today, 60, 30, cert_type="фл", center="уцфк")] == ["Физик"], \
            "фильтр без учёта регистра"
        assert shape_certificates(typed, today, 60, 30, cert_type="ИП") == []
        assert shape_certificates(typed, today, 60, 30)[0]["type"] in ("ФЛ", "ЮЛ")

        assert matches_filter(None, "") is True
        assert matches_filter(None, "ФЛ") is False

        # Варианты запроса: от полного к базовому, чтобы неверное имя реквизита
        # не убивало весь список.
        names = [v[0] for v in cert_queries(include_fired=False)]
        assert names == ["full", "no_extra", "no_filters", "base"], names
        assert [v[0] for v in cert_queries(True, only_active=False)] == ["no_filters", "base"]

        full = cert_queries(False)[0][1]
        assert "НЕ Сертификаты.Уволен" in full
        assert "И Сертификаты.ПолученСертификат" in full
        assert "НЕ Сертификаты.СертификатПросрочен" in full, "аннулированные должны отсекаться"
        assert "Уволен" not in cert_queries(True, only_active=False)[0][1]
        assert "ПолученСертификат" not in cert_queries(False, only_active=False)[0][1]

        assert is_true("True") and is_true("Истина") and is_true("-1")
        assert not is_true("False") and not is_true("") and not is_true(None)
        assert all(text.count("ГДЕ") == 1 for _, text, _, _ in cert_queries(False)), "ГДЕ не должно дублироваться"

        assert parse_ddmmyyyy("31.02.2026") is None
        assert parse_ddmmyyyy("03.09.2026") == datetime.date(2026, 9, 3)

        assert looks_like_people_catalog("Сотрудники", "") is True
        assert looks_like_people_catalog("Кабинеты", "Помещения") is False

        print("server_1c: самопроверка пройдена")

    finally:
        win32com.client.Dispatch = real_dispatch
        drop_connection()


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        selftest()
    else:
        make_connection_string()
        uvicorn.run(app, host=os.getenv("FORMCHECKER_API_HOST", "127.0.0.1"), port=PORT, access_log=False)
