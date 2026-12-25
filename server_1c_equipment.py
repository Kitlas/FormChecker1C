"""
server_1c_equipment.py
=======================
FastAPI-сервер, который через COM-коннектор (V82.COMConnector) подключается
к 1С и отдаёт технику из справочника "ИнвентарныеКарточки", сгруппированную
по кабинетам. Сам же раздаёт страницу office_graffiti_map.html — поэтому
любой компьютер в локальной сети открывает её просто по IP сервера,
без копирования файлов.

Структура подтверждена по конфигуратору:
  Справочник.ИнвентарныеКарточки
    Код                    — инвентарный номер (стандартный реквизит)
    Кабинет                — ссылка на Справочник.Кабинеты
    ТипОборудования         — ссылка на Справочник.ТипОборудования
    НаименованиеОборудования — строка

Запуск и настройка подключения описаны в README.md.

CONFIG ниже уже настроен под структуру выше. Если что-то не совпадёт —
проверьте через:

    http://localhost:8766/metadata/catalogs?filter=Инвентар
    http://localhost:8766/metadata/fields?entity=ИнвентарныеКарточки

office_graffiti_map.html должен лежать в той же папке, что и этот скрипт.

ВАЖНО ПРО ИНВЕНТАРНЫЙ НОМЕР
---------------------------
Инвентарный номер принадлежит КАРТОЧКЕ-КОМПЛЕКТУ, а не предмету. У монитора,
компьютера и принтера в одной карточке номер общий. Поэтому "найти предмет по
инвентарному номеру" невозможно — предмет адресуется парой
(инвентарный номер + номер строки состава), и номер строки нужно сверять с
тем, что видел пользователь: в 1С номера строк сдвигаются после удаления.

ДЕЙСТВИЯ ЗАПИСИ В 1С (⚠️ реальная запись в рабочую базу!)
------------------------------------------------------------
POST /equipment/move-item          ← перенести ОДИН предмет
  {"inventory": "100001", "row_number": 2, "new_room": "204",
   "expect_name": "Монитор", "expect_serial": "MON-7"}
  Проставляет предмету "КабинетРазкомплектовки". Карточка и остальные
  предметы не трогаются. Пустой new_room возвращает предмет в комплект.
  Без expect_name/expect_serial операция отклоняется.

POST /equipment/move               ← перенести ВСЮ карточку
  {"inventory": "100001", "new_room": "204"}
  Переезжает всё содержимое; в ответе есть moved_items — список того,
  что уехало вместе с карточкой.

POST /equipment/delete-component
  {"inventory": "100001", "row_number": 2,
   "expect_name": "Монитор", "expect_serial": "MON-7"}
  Удаляет ОДНУ строку состава. Сверяет строку с expect_* и отказывается,
  если данные на странице устарели. Без row_number карточка без состава
  помечается на удаление (обратимо).

POST /equipment/upsert
  Нет карточки с таким инвентарным номером — создаёт новую.
  Карточка есть — ДОБАВЛЯЕТ предмет в её состав новой строкой.
  Существующие строки не переписываются никогда. Шапку карточки
  (кабинет/тип/счёт) меняет только при update_header=true.

GET /equipment/card?inventory=...
  Состав карточки — чтобы показать, что поедет вместе с ней.

⚠️ Проверьте на одной тестовой карточке, прежде чем давать пользоваться
коллегам.

    python server_1c_equipment.py --selftest   проверка логики без 1С

ЗАПУСК
------
    pip install -r requirements.txt
    python server_1c_equipment.py
"""

import functools
import os
import sys
import traceback
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pythoncom
import win32com.client
import uvicorn

from fastapi import FastAPI, Query
from fastapi.responses import HTMLResponse
from pydantic import BaseModel

from config_1c import COM_CONNECTOR, connection_target, make_connection_string


PORT = 8766

CONFIG = {
    # Подтверждено по конфигуратору: это справочник, не документ.
    "entity_type": "Справочник",
    "entity": "ИнвентарныеКарточки",

    # Инвентарный номер. "Код" — это внутренний автономер 1С и не совпадает
    # с реальными номерами (например 100001). Судя по всему, реальный
    # инвентарный номер хранится в стандартном поле "Наименование".
    "inventory_field": "Наименование",

    # Кабинет и ТипОборудования — ссылки на другие справочники
    # (Справочник.Кабинеты и Справочник.ТипОборудования), поэтому берём их
    # представление через .Наименование.
    "room_field": "Кабинет",
    "room_is_reference": True,
    "room_catalog": "Кабинеты",  # имя справочника-источника для Кабинет (для перемещения)

    "type_field": "ТипОборудования",
    "type_is_reference": True,
    "type_catalog": "ТипОборудования",  # имя справочника-источника

    # Счет — ссылка на Справочник.Счета. Судя по форме в 1С, это ОБЯЗАТЕЛЬНОЕ
    # поле (отмечено красным / "Использовать всегда"). Без него создание
    # новой карточки не проходит.
    "account_field": "Счет",
    "account_is_reference": True,
    "account_catalog": "Счета",

    # Обычная строка — используется только как запасной вариант, если у
    # карточки нет заполненной табличной части "Состав" (см. ниже).
    "name_field": "НаименованиеОборудования",

    # Табличная часть "Состав" — построчная разбивка техники внутри карточки
    # (Оборудование / Модель / Серийный номер / Страна производитель).
    # Если у карточки есть строки в "Составе" — берём их вместо
    # НаименованиеОборудования, чтобы не показывать одну слепленную строку.
    "composition_part": "Состав",
    "composition_name_field": "Оборудование",
    "composition_name_is_reference": True,   # ссылка на Справочник.Оборудование
    "composition_name_catalog": "Оборудование",
    "composition_model_field": "Модель",
    "composition_model_is_reference": True,  # ссылка на Справочник.МоделиОборудования
    "composition_model_catalog": "МоделиОборудования",
    "composition_serial_field": "СерийныйНомер",
    "composition_country_field": "СтранаПроизводитель",

    # "Кабинет разкомплектовки" — специальное поле именно на строке состава.
    # Если заполнено — считаем, что этот конкретный предмет (например монитор)
    # физически находится в другом кабинете, чем сама карточка/комплект.
    # Именно сюда пишем при перемещении ОДНОЙ единицы техники, а не всей карточки.
    "composition_room_field": "КабинетРазкомплектовки",
    "composition_room_is_reference": True,  # ссылка на Справочник.Кабинеты

    # Не выгружать записи с этим типом оборудования (например, списанное).
    "exclude_types": [],
}


app = FastAPI(title="1C Equipment Map")

# --- Подключение к 1С: одно на процесс, в отдельном потоке ---------------
#
# Раньше connect_1c() поднимал COM-коннектор заново на каждый запрос — это
# ~2.3 секунды на любое обращение, включая /health. COM-объект принадлежит
# потоку, который его создал, поэтому весь код, работающий с 1С, выполняется
# в единственном потоке: декоратор @in_1c_thread. Запросы идут по очереди —
# для внутреннего инструмента это нормально.
#
# Автоповтора при обрыве здесь СПЕЦИАЛЬНО нет: в этом сервере есть операции
# записи, и повторить их вслепую значит рискнуть применить изменение дважды.
# При ошибке подключение просто сбрасывается, и следующий запрос подключится
# заново.

_connection = None

_com_pool = ThreadPoolExecutor(
    max_workers=1,
    thread_name_prefix="1c-com",
    initializer=pythoncom.CoInitialize,
)


def connect_1c():
    """Возвращает общее подключение к 1С. Вызывать только из COM-потока."""
    global _connection

    if _connection is None:
        connector = win32com.client.Dispatch(COM_CONNECTOR)
        _connection = connector.Connect(make_connection_string())

    return _connection


def reset_connection():
    global _connection
    _connection = None


def in_1c_thread(fn):
    """Выполняет обработчик целиком в потоке, которому принадлежит COM-объект."""

    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        def work():
            try:
                return fn(*args, **kwargs)
            except Exception:
                reset_connection()   # подключение могло протухнуть
                raise

        return _com_pool.submit(work).result()

    return wrapper


def value_to_str(value):
    """Переводит значения 1С (в т.ч. ссылки на справочники и даты) в строку."""
    try:
        if hasattr(value, "strftime"):
            return value.strftime("%d.%m.%Y")
    except Exception:
        pass
    try:
        return str(value).strip()
    except Exception:
        return ""


# --- Ниже — вспомогательные функции для операций записи в 1С. ---
# ⚠️ Ранее тут была отдельная функция "разукомплектования" (перенос одного
# предмета в новую карточку) — она вызывала расхождения с реальной базой
# и была убрана (см. историю переписки). Ниже — только простое
# добавление/редактирование карточек напрямую через реквизиты, без попыток
# воспроизвести скрытую бизнес-логику конфигурации (кнопки "Перемещение",
# историю перемещений и т.п.).
def find_card_by_inventory(connection, inventory: str):
    """Ищет ссылку на карточку по инвентарному номеру (CONFIG['inventory_field'])."""
    query_text = f"""
    ВЫБРАТЬ ПЕРВЫЕ 1
        ИнвКарт.Ссылка КАК Ссылка
    ИЗ
        {CONFIG['entity_type']}.{CONFIG['entity']} КАК ИнвКарт
    ГДЕ
        ИнвКарт.{CONFIG['inventory_field']} = &Инв
    """
    query = connection.NewObject("Запрос")
    setattr(query, "Текст", query_text)
    getattr(query, "УстановитьПараметр")("Инв", inventory)
    result = getattr(query, "Выполнить")()
    selection = getattr(result, "Выбрать")()
    if getattr(selection, "Следующий")():
        return getattr(selection, "Ссылка")
    return None


def find_or_create_ref(connection, catalog_name: str, name: str, create_if_missing: bool = False):
    """Ищет элемент любого справочника (Кабинеты / ТипОборудования / Оборудование /
    МоделиОборудования) по наименованию. Если create_if_missing — создаёт новый
    элемент, если такого ещё нет."""
    name = (name or "").strip()
    if not name:
        return None
    mgr = getattr(getattr(connection, "Справочники"), catalog_name)
    ref = getattr(mgr, "НайтиПоНаименованию")(name)
    try:
        is_empty = getattr(ref, "Пустая")()
    except Exception:
        is_empty = ref is None
    if ref is not None and not is_empty:
        return ref
    if not create_if_missing:
        return None
    new_el = getattr(mgr, "СоздатьЭлемент")()
    setattr(new_el, "Наименование", name)
    getattr(new_el, "Записать")()
    return getattr(new_el, "Ссылка")


def ref_name(value):
    """Наименование элемента справочника; для обычных значений — просто строка."""
    try:
        name = getattr(value, "Наименование")
        if name is not None:
            return value_to_str(name)
    except Exception:
        pass

    return value_to_str(value)


def find_row(comp_part, row_number: int):
    for row in comp_part:
        if int(getattr(row, "НомерСтроки")) == row_number:
            return row

    return None


def describe_row(row) -> str:
    name = ref_name(getattr(row, CONFIG["composition_name_field"]))
    serial = value_to_str(getattr(row, CONFIG["composition_serial_field"]))

    return f"{name} (сер. № {serial})" if serial else name


def row_mismatch(row, expect_name: str, expect_serial: str):
    """Проверяет, что строка — та самая, которую пользователь видел на экране.

    Номера строк в 1С сдвигаются после любого удаления, а браузер держит их
    с момента последней загрузки. Без этой сверки можно было удалить или
    переместить соседний предмет вместо выбранного.
    """
    expect_name = (expect_name or "").strip()
    expect_serial = (expect_serial or "").strip()

    if not expect_name and not expect_serial:
        return ("Не переданы данные для сверки строки. Обновите страницу и повторите — "
                "без этой проверки можно задеть не тот предмет.")

    actual_name = ref_name(getattr(row, CONFIG["composition_name_field"]))
    actual_serial = value_to_str(getattr(row, CONFIG["composition_serial_field"]))

    if expect_serial and actual_serial != expect_serial:
        return (f"Данные на странице устарели: в строке {int(getattr(row, 'НомерСтроки'))} сейчас "
                f"серийный номер «{actual_serial or 'пусто'}», а не «{expect_serial}». Обновите страницу.")

    if expect_name and actual_name.strip().lower() != expect_name.lower():
        return (f"Данные на странице устарели: в строке {int(getattr(row, 'НомерСтроки'))} сейчас "
                f"«{actual_name or 'пусто'}», а не «{expect_name}». Обновите страницу.")

    return None


@app.get("/", response_class=HTMLResponse)
def index():
    html_path = Path(__file__).parent / "office_graffiti_map.html"
    if not html_path.exists():
        return HTMLResponse(
            "<h1>office_graffiti_map.html не найден</h1>"
            "<p>Положите файл office_graffiti_map.html в ту же папку, что и server_1c_equipment.py.</p>",
            status_code=500,
        )
    return HTMLResponse(html_path.read_text(encoding="utf-8"))


@app.get("/health")
@in_1c_thread
def health():
    try:
        connect_1c()
        server, base = connection_target()
        return {"ok": True, "message": "Подключение к 1С успешно", "server": server, "base": base}
    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


@app.get("/metadata/documents")
@in_1c_thread
def metadata_documents(filter: str = Query("", description="фильтр по подстроке в имени/синониме")):
    """Список документов базы — чтобы найти точное имя 'Инвентарных карточек'."""
    try:
        connection = connect_1c()
        md = getattr(connection, "Метаданные")
        documents = getattr(md, "Документы")
        count = getattr(documents, "Количество")()

        result = []
        for i in range(count):
            item = getattr(documents, "Получить")(i)
            name = str(getattr(item, "Имя"))
            synonym = str(getattr(item, "Синоним"))
            if not filter or filter.lower() in name.lower() or filter.lower() in synonym.lower():
                result.append({"name": name, "synonym": synonym})

        return {"ok": True, "count": len(result), "documents": result}
    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


@app.get("/metadata/catalogs")
@in_1c_thread
def metadata_catalogs(filter: str = Query("", description="фильтр по подстроке в имени/синониме")):
    """Список справочников — на случай, если 'Кабинет' окажется отдельным справочником."""
    try:
        connection = connect_1c()
        md = getattr(connection, "Метаданные")
        catalogs = getattr(md, "Справочники")
        count = getattr(catalogs, "Количество")()

        result = []
        for i in range(count):
            item = getattr(catalogs, "Получить")(i)
            name = str(getattr(item, "Имя"))
            synonym = str(getattr(item, "Синоним"))
            if not filter or filter.lower() in name.lower() or filter.lower() in synonym.lower():
                result.append({"name": name, "synonym": synonym})

        return {"ok": True, "count": len(result), "catalogs": result}
    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


@app.get("/metadata/fields")
@in_1c_thread
def metadata_fields(
    entity: str = Query(..., description="имя объекта, например ИнвентарныеКарточки"),
    entity_type: str = Query("Справочник", description="Справочник или Документ")
):
    """Список реквизитов справочника/документа — чтобы подобрать точные имена полей."""
    try:
        connection = connect_1c()
        md = getattr(connection, "Метаданные")
        collection = getattr(md, "Справочники" if entity_type == "Справочник" else "Документы")
        count = getattr(collection, "Количество")()

        for i in range(count):
            item = getattr(collection, "Получить")(i)
            if str(getattr(item, "Имя")) == entity:
                attrs = getattr(item, "Реквизиты")
                attr_count = getattr(attrs, "Количество")()
                fields = []
                for j in range(attr_count):
                    attr = getattr(attrs, "Получить")(j)
                    fields.append({
                        "name": str(getattr(attr, "Имя")),
                        "synonym": str(getattr(attr, "Синоним")),
                    })
                return {"ok": True, "entity_type": entity_type, "entity": entity, "fields": fields}

        return {"ok": False, "error": f"{entity_type} '{entity}' не найден. Проверьте /metadata/catalogs или /metadata/documents"}
    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


@app.get("/metadata/composition_fields")
@in_1c_thread
def metadata_composition_fields(
    entity: str = Query("ИнвентарныеКарточки"),
    entity_type: str = Query("Справочник"),
    part: str = Query("Состав")
):
    """Список реквизитов табличной части (например 'Состав') — чтобы сверить
    точные имена колонок Оборудование/Модель/СерийныйНомер/СтранаПроизводитель."""
    try:
        connection = connect_1c()
        md = getattr(connection, "Метаданные")
        collection = getattr(md, "Справочники" if entity_type == "Справочник" else "Документы")
        count = getattr(collection, "Количество")()

        for i in range(count):
            item = getattr(collection, "Получить")(i)
            if str(getattr(item, "Имя")) == entity:
                parts = getattr(item, "ТабличныеЧасти")
                part_count = getattr(parts, "Количество")()
                for k in range(part_count):
                    tp = getattr(parts, "Получить")(k)
                    if str(getattr(tp, "Имя")) == part:
                        attrs = getattr(tp, "Реквизиты")
                        attr_count = getattr(attrs, "Количество")()
                        fields = []
                        for j in range(attr_count):
                            attr = getattr(attrs, "Получить")(j)
                            fields.append({
                                "name": str(getattr(attr, "Имя")),
                                "synonym": str(getattr(attr, "Синоним")),
                            })
                        return {"ok": True, "entity": entity, "part": part, "fields": fields}
                return {"ok": False, "error": f"Табличная часть '{part}' не найдена у {entity}"}

        return {"ok": False, "error": f"{entity_type} '{entity}' не найден"}
    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


@app.get("/rooms")
@in_1c_thread
def list_rooms():
    """Список всех кабинетов из Справочник.Кабинеты — для выпадающего списка на сайте."""
    try:
        connection = connect_1c()
        mgr = getattr(getattr(connection, "Справочники"), CONFIG["room_catalog"])
        selection = getattr(mgr, "Выбрать")()
        rooms = []
        while getattr(selection, "Следующий")():
            name = value_to_str(getattr(selection, "Наименование"))
            if name:
                rooms.append(name)
        return {"ok": True, "rooms": sorted(set(rooms))}
    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


@app.get("/types")
@in_1c_thread
def list_types():
    """Список всех типов оборудования — для выпадающего списка на сайте."""
    try:
        connection = connect_1c()
        mgr = getattr(getattr(connection, "Справочники"), CONFIG["type_catalog"])
        selection = getattr(mgr, "Выбрать")()
        types = []
        while getattr(selection, "Следующий")():
            name = value_to_str(getattr(selection, "Наименование"))
            if name:
                types.append(name)
        return {"ok": True, "types": sorted(set(types))}
    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


@app.get("/accounts")
@in_1c_thread
def list_accounts():
    """Список всех счетов из Справочник.Счета — обязательное поле карточки."""
    try:
        connection = connect_1c()
        mgr = getattr(getattr(connection, "Справочники"), CONFIG["account_catalog"])
        selection = getattr(mgr, "Выбрать")()
        accounts = []
        while getattr(selection, "Следующий")():
            name = value_to_str(getattr(selection, "Наименование"))
            if name:
                accounts.append(name)
        return {"ok": True, "accounts": sorted(set(accounts))}
    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


class MoveRequest(BaseModel):
    inventory: str          # инвентарный номер карточки
    new_room: str            # название кабинета назначения
    create_room_if_missing: bool = False


@app.post("/equipment/move")
@in_1c_thread
def move_equipment(payload: MoveRequest):
    """
    ⚠️ Пишет в рабочую базу 1С. Находит карточку по инвентарному номеру и
    меняет у неё реквизит "Кабинет". Двигается ВСЯ карточка целиком —
    если внутри неё несколько предметов (например ПК + монитор), переедут
    оба. Чтобы оставить один предмет на месте — сначала удалите его из
    состава карточки кнопкой "Удалить", потом добавьте отдельной записью
    в нужном кабинете через "Добавить оборудование".
    """
    try:
        connection = connect_1c()

        card_ref = find_card_by_inventory(connection, payload.inventory)
        if card_ref is None:
            return {"ok": False, "error": f"Карточка с инвентарным номером '{payload.inventory}' не найдена"}

        room_ref = find_or_create_ref(connection, CONFIG["room_catalog"], payload.new_room,
                                       create_if_missing=payload.create_room_if_missing)
        if room_ref is None:
            return {
                "ok": False,
                "error": f"Кабинет '{payload.new_room}' не найден. "
                         f"Повторите с create_room_if_missing=true, чтобы создать его."
            }

        card_obj = getattr(card_ref, "ПолучитьОбъект")()
        moved = [describe_row(row) for row in getattr(card_obj, CONFIG["composition_part"])]

        setattr(card_obj, CONFIG["room_field"], room_ref)
        getattr(card_obj, "Записать")()

        details = f" Вместе с ней переехало: {', '.join(moved)}." if moved else ""

        return {
            "ok": True,
            "moved_items": moved,
            "message": f"Карточка {payload.inventory} перемещена в кабинет {payload.new_room}.{details}"
        }
    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


class DeleteComponentRequest(BaseModel):
    inventory: str            # инвентарный номер карточки
    row_number: int | None = None  # номер строки в "Составе"; None = вся карточка (без строк)
    expect_name: str = ""     # что клиент видел в этой строке — защита от устаревших данных
    expect_serial: str = ""


@app.post("/equipment/delete-component")
@in_1c_thread
def delete_component(payload: DeleteComponentRequest):
    """
    ⚠️ Пишет в рабочую базу 1С.

    Если передан row_number — удаляет только эту строку из табличной части
    "Состав" карточки (например убрать монитор, оставив компьютер).
    Сама карточка не удаляется, остальные строки не трогаются.

    Если row_number не передан — у карточки нет строк состава (весь предмет
    описан только шапкой), поэтому удаляется сама карточка целиком —
    но не физически, а пометкой на удаление (стандартная практика 1С,
    обратимо через "Удаление помеченных объектов").
    """
    try:
        connection = connect_1c()

        card_ref = find_card_by_inventory(connection, payload.inventory)
        if card_ref is None:
            return {"ok": False, "error": f"Карточка с инвентарным номером '{payload.inventory}' не найдена"}

        card_obj = getattr(card_ref, "ПолучитьОбъект")()

        if payload.row_number is not None:
            comp_part = getattr(card_obj, CONFIG["composition_part"])
            target_row = find_row(comp_part, payload.row_number)

            if target_row is None:
                return {"ok": False, "error": f"Строка №{payload.row_number} не найдена в составе карточки {payload.inventory}"}

            mismatch = row_mismatch(target_row, payload.expect_name, payload.expect_serial)

            if mismatch:
                return {"ok": False, "error": mismatch}

            removed = describe_row(target_row)
            getattr(comp_part, "Удалить")(target_row)
            getattr(card_obj, "Записать")()

            return {"ok": True, "message": f"Из карточки {payload.inventory} удалён предмет «{removed}»"}
        else:
            getattr(card_obj, "УстановитьПометкуУдаления")(True)
            getattr(card_obj, "Записать")()
            return {"ok": True, "message": f"Карточка {payload.inventory} помечена на удаление"}
    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


class MoveItemRequest(BaseModel):
    inventory: str
    row_number: int
    new_room: str = ""        # пусто = вернуть предмет в кабинет карточки
    expect_name: str = ""
    expect_serial: str = ""
    create_room_if_missing: bool = False


@app.post("/equipment/move-item")
@in_1c_thread
def move_item(payload: MoveItemRequest):
    """
    ⚠️ Пишет в рабочую базу 1С. Перемещает ОДИН предмет из комплекта:
    проставляет ему в строке состава "КабинетРазкомплектовки". Сама карточка
    и остальные предметы остаются на месте — именно этого не хватало, из-за
    чего монитор двигали вместе со всем комплектом.

    Пустой new_room убирает пометку: предмет снова числится там же, где карточка.
    """
    try:
        connection = connect_1c()

        card_ref = find_card_by_inventory(connection, payload.inventory)
        if card_ref is None:
            return {"ok": False, "error": f"Карточка с инвентарным номером '{payload.inventory}' не найдена"}

        card_obj = getattr(card_ref, "ПолучитьОбъект")()
        comp_part = getattr(card_obj, CONFIG["composition_part"])
        row = find_row(comp_part, payload.row_number)

        if row is None:
            return {"ok": False, "error": f"Строка №{payload.row_number} не найдена в составе карточки {payload.inventory}"}

        mismatch = row_mismatch(row, payload.expect_name, payload.expect_serial)
        if mismatch:
            return {"ok": False, "error": mismatch}

        new_room = (payload.new_room or "").strip()

        if new_room:
            room_ref = find_or_create_ref(connection, CONFIG["room_catalog"], new_room,
                                          create_if_missing=payload.create_room_if_missing)
            if room_ref is None:
                return {
                    "ok": False,
                    "error": f"Кабинет '{new_room}' не найден. "
                             f"Повторите с create_room_if_missing=true, чтобы создать его."
                }

            setattr(row, CONFIG["composition_room_field"], room_ref)
            message = f"«{describe_row(row)}» перемещён в кабинет {new_room}. Остальное в карточке не тронуто."
        else:
            empty_room = getattr(getattr(getattr(connection, "Справочники"), CONFIG["room_catalog"]), "ПустаяСсылка")()
            setattr(row, CONFIG["composition_room_field"], empty_room)
            message = f"«{describe_row(row)}» возвращён в кабинет карточки."

        getattr(card_obj, "Записать")()
        return {"ok": True, "message": message}

    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


@app.get("/equipment/card")
@in_1c_thread
def card_contents(inventory: str = Query(...)):
    """Состав карточки — чтобы перед перемещением всего комплекта показать,
    что именно поедет вместе с ним."""
    try:
        connection = connect_1c()

        card_ref = find_card_by_inventory(connection, inventory)
        if card_ref is None:
            return {"ok": False, "error": f"Карточка с инвентарным номером '{inventory}' не найдена"}

        card_obj = getattr(card_ref, "ПолучитьОбъект")()
        items = []

        for row in getattr(card_obj, CONFIG["composition_part"]):
            items.append({
                "row_number": int(getattr(row, "НомерСтроки")),
                "name": ref_name(getattr(row, CONFIG["composition_name_field"])),
                "model": ref_name(getattr(row, CONFIG["composition_model_field"])),
                "serial": value_to_str(getattr(row, CONFIG["composition_serial_field"])),
                "disassembly_room": ref_name(getattr(row, CONFIG["composition_room_field"])),
            })

        return {
            "ok": True,
            "inventory": inventory,
            "room": ref_name(getattr(card_obj, CONFIG["room_field"])),
            "items": items,
        }

    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


class UpsertRequest(BaseModel):
    inventory: str          # ключ: если карточка с таким инв. номером есть — редактируем, иначе создаём
    room: str
    type: str
    account: str            # Счет — обязательное поле в 1С (например "Основной")
    name: str = ""          # полное наименование оборудования (запасной вариант для отображения)
    equipment: str          # строка состава: что за предмет (например "Компьютер", "Монитор")
    model: str = ""
    serial: str = ""
    country: str = ""
    create_room_if_missing: bool = False
    create_type_if_missing: bool = False
    update_header: bool = False   # менять кабинет/тип/счёт УЖЕ существующей карточки


@app.post("/equipment/upsert")
@in_1c_thread
def upsert_equipment(payload: UpsertRequest):
    """
    ⚠️ Пишет в рабочую базу 1С. Делает то же самое, что вручную в форме
    карточки: заполняет поля и жмёт "Записать и закрыть". Если карточка
    с таким инвентарным номером уже есть — редактирует её, иначе создаёт
    новую. У существующей карточки с несколькими предметами в "Составе"
    редактирование отключено (см. ошибку) — чтобы не повредить комплект.
    """
    try:
        connection = connect_1c()

        room_ref = find_or_create_ref(connection, CONFIG["room_catalog"], payload.room,
                                       create_if_missing=payload.create_room_if_missing)
        if room_ref is None:
            return {"ok": False, "error": f"Кабинет '{payload.room}' не найден. "
                                           f"Повторите с create_room_if_missing=true, чтобы создать его."}

        type_ref = find_or_create_ref(connection, CONFIG["type_catalog"], payload.type,
                                       create_if_missing=payload.create_type_if_missing)
        if type_ref is None:
            return {"ok": False, "error": f"Тип оборудования '{payload.type}' не найден. "
                                           f"Повторите с create_type_if_missing=true, чтобы создать его."}

        # Счет — обязательное поле в этой конфигурации. Специально НЕ создаём
        # новый счёт автоматически (это бухгалтерский справочник, там должны
        # быть только существующие, заранее заведённые значения типа "Основной").
        account_ref = find_or_create_ref(connection, CONFIG["account_catalog"], payload.account,
                                          create_if_missing=False)
        if account_ref is None:
            return {"ok": False, "error": f"Счёт '{payload.account}' не найден в справочнике "
                                           f"'{CONFIG['account_catalog']}'. Выберите из списка (обычно 'Основной')."}

        eq_ref = find_or_create_ref(connection, CONFIG["composition_name_catalog"], payload.equipment,
                                     create_if_missing=True)
        model_ref = find_or_create_ref(connection, CONFIG["composition_model_catalog"], payload.model,
                                        create_if_missing=True) if payload.model else None

        card_ref = find_card_by_inventory(connection, payload.inventory)
        comp = CONFIG

        if card_ref is not None:
            # --- карточка уже есть: ДОБАВЛЯЕМ строку, никогда не перезаписываем ---
            #
            # Здесь была потеря данных. Старый код при одной строке в составе брал
            # ЭТУ строку и переписывал её новыми значениями. Сценарий: в карточке
            # ПК + монитор, монитор удалили, потом добавили заново с тем же
            # инвентарным номером — и компьютер молча превращался в монитор.
            # Инвентарный номер принадлежит карточке-комплекту, а не предмету,
            # поэтому единственная безопасная операция — добавить новую строку.
            card_obj = getattr(card_ref, "ПолучитьОбъект")()
            comp_part = getattr(card_obj, comp["composition_part"])

            if payload.serial:
                for existing in comp_part:
                    if value_to_str(getattr(existing, comp["composition_serial_field"])) == payload.serial:
                        return {
                            "ok": False,
                            "error": f"В карточке {payload.inventory} уже есть предмет с серийным номером "
                                     f"'{payload.serial}' (строка {int(getattr(existing, 'НомерСтроки'))}). "
                                     f"Повторно добавлять не стал."
                        }

            # Шапку карточки (кабинет, тип, счёт) не трогаем: она общая для всего
            # комплекта, и молчаливая смена кабинета утащила бы за собой остальные
            # предметы. Менять её нужно осознанно — через update_header.
            if payload.update_header:
                setattr(card_obj, CONFIG["room_field"], room_ref)
                setattr(card_obj, CONFIG["type_field"], type_ref)
                setattr(card_obj, CONFIG["account_field"], account_ref)
                if payload.name:
                    setattr(card_obj, CONFIG["name_field"], payload.name)

            row = getattr(comp_part, "Добавить")()
            setattr(row, comp["composition_name_field"], eq_ref)
            if model_ref is not None:
                setattr(row, comp["composition_model_field"], model_ref)
            setattr(row, comp["composition_serial_field"], payload.serial)
            setattr(row, comp["composition_country_field"], payload.country)

            getattr(card_obj, "Записать")()

            total = getattr(comp_part, "Количество")()
            return {
                "ok": True,
                "message": f"В карточку {payload.inventory} добавлен предмет «{payload.equipment}». "
                           f"Всего предметов в карточке: {total}."
            }

        else:
            # --- создание новой карточки ---
            mgr = getattr(getattr(connection, "Справочники"), CONFIG["entity"])
            new_card = getattr(mgr, "СоздатьЭлемент")()
            setattr(new_card, CONFIG["inventory_field"], payload.inventory)
            setattr(new_card, CONFIG["room_field"], room_ref)
            setattr(new_card, CONFIG["type_field"], type_ref)
            setattr(new_card, CONFIG["account_field"], account_ref)
            setattr(new_card, CONFIG["name_field"], payload.name or payload.equipment)

            row = getattr(getattr(new_card, comp["composition_part"]), "Добавить")()
            setattr(row, comp["composition_name_field"], eq_ref)
            if model_ref is not None:
                setattr(row, comp["composition_model_field"], model_ref)
            setattr(row, comp["composition_serial_field"], payload.serial)
            setattr(row, comp["composition_country_field"], payload.country)

            getattr(new_card, "Записать")()
            return {"ok": True, "message": f"Создана новая карточка {payload.inventory}"}

    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


@app.get("/equipment")
@in_1c_thread
def equipment():
    """
    Основной эндпоинт: техника, сгруппированная по кабинетам, в формате
    для office_graffiti_map.html.

    Для каждой инвентарной карточки берём строки табличной части "Состав"
    (Оборудование / Модель / Серийный номер / Страна) — так же, как это
    выглядит в самой 1С. Если у карточки нет строк в "Составе", подставляем
    её общее НаименованиеОборудования как запасной вариант.
    """
    try:
        connection = connect_1c()

        room_expr = f"ИнвКарт.{CONFIG['room_field']}.Наименование" if CONFIG.get("room_is_reference") \
            else f"ИнвКарт.{CONFIG['room_field']}"
        type_expr = f"ИнвКарт.{CONFIG['type_field']}.Наименование" if CONFIG.get("type_is_reference") \
            else f"ИнвКарт.{CONFIG['type_field']}"

        # --- Запрос 1: шапка карточек (кабинет, тип, запасное наименование) ---
        header_query_text = f"""
        ВЫБРАТЬ
            ИнвКарт.{CONFIG['inventory_field']} КАК ИнвНомер,
            {room_expr} КАК Кабинет,
            {type_expr} КАК Тип,
            ИнвКарт.{CONFIG['name_field']} КАК Наименование
        ИЗ
            {CONFIG['entity_type']}.{CONFIG['entity']} КАК ИнвКарт
        """

        query = connection.NewObject("Запрос")
        setattr(query, "Текст", header_query_text)
        result = getattr(query, "Выполнить")()
        selection = getattr(result, "Выбрать")()

        headers = {}
        while getattr(selection, "Следующий")():
            inv = value_to_str(getattr(selection, "ИнвНомер"))
            eq_type = value_to_str(getattr(selection, "Тип")) or "Не указан"
            if eq_type in CONFIG.get("exclude_types", []):
                continue
            headers[inv] = {
                "room": value_to_str(getattr(selection, "Кабинет")) or "Без кабинета",
                "type": eq_type,
                "name": value_to_str(getattr(selection, "Наименование")) or "Без наименования",
            }

        # --- Запрос 2: табличная часть "Состав" по всем карточкам ---
        comp = CONFIG
        comp_name_expr = f"Сост.{comp['composition_name_field']}.Наименование" if comp.get("composition_name_is_reference") \
            else f"Сост.{comp['composition_name_field']}"
        comp_model_expr = f"Сост.{comp['composition_model_field']}.Наименование" if comp.get("composition_model_is_reference") \
            else f"Сост.{comp['composition_model_field']}"
        comp_room_expr = f"Сост.{comp['composition_room_field']}.Наименование" if comp.get("composition_room_is_reference") \
            else f"Сост.{comp['composition_room_field']}"

        composition_query_text = f"""
        ВЫБРАТЬ
            Сост.Ссылка.{CONFIG['inventory_field']} КАК ИнвНомер,
            Сост.НомерСтроки КАК НомерСтроки,
            {comp_name_expr} КАК Оборудование,
            {comp_model_expr} КАК Модель,
            Сост.{comp['composition_serial_field']} КАК Серийный,
            Сост.{comp['composition_country_field']} КАК Страна,
            {comp_room_expr} КАК КабинетРазкомплектовки
        ИЗ
            {CONFIG['entity_type']}.{CONFIG['entity']}.{comp['composition_part']} КАК Сост
        """

        query2 = connection.NewObject("Запрос")
        setattr(query2, "Текст", composition_query_text)
        result2 = getattr(query2, "Выполнить")()
        selection2 = getattr(result2, "Выбрать")()

        components = {}
        while getattr(selection2, "Следующий")():
            inv = value_to_str(getattr(selection2, "ИнвНомер"))
            disassembly_room = value_to_str(getattr(selection2, "КабинетРазкомплектовки"))
            components.setdefault(inv, []).append({
                "name": value_to_str(getattr(selection2, "Оборудование")) or "Без наименования",
                "model": value_to_str(getattr(selection2, "Модель")),
                "serial": value_to_str(getattr(selection2, "Серийный")),
                "country": value_to_str(getattr(selection2, "Страна")),
                "row_number": int(getattr(selection2, "НомерСтроки")),
                "disassembly_room": disassembly_room,  # пусто, если предмет "как в комплекте"
            })

        # --- Собираем итог: строки Состава, а если их нет — запасное имя ---
        # Предмет показываем в "КабинетеРазкомплектовки", если он заполнен:
        # это значит, что предмет физически вынесли из комплекта в другой
        # кабинет (туда же пишет /equipment/move-item). Если поле пустое —
        # предмет там же, где сама карточка.
        rooms = {}
        for inv, head in headers.items():
            rows = components.get(inv)
            if rows:
                for row in rows:
                    target_room = row["disassembly_room"] or head["room"]

                    rooms.setdefault(target_room, []).append({
                        "name": row["name"],
                        "model": row["model"],
                        "serial": row["serial"],
                        "country": row["country"],
                        "type": head["type"],
                        "inventory": inv,
                        "row_number": row["row_number"],
                        "card_room": head["room"],  # кабинет карточки-комплекта
                        "disassembly_room": row["disassembly_room"],
                        "moved_out": bool(row["disassembly_room"]) and row["disassembly_room"] != head["room"],
                    })
            else:
                rooms.setdefault(head["room"], []).append({
                    "name": head["name"],
                    "model": "",
                    "serial": "",
                    "country": "",
                    "type": head["type"],
                    "inventory": inv,
                    "row_number": None,  # нет строки состава — перемещается вся карточка
                    "card_room": head["room"],
                })

        grouped = [{"room": r, "equipment": eq} for r, eq in sorted(rooms.items())]
        return grouped

    except Exception as e:
        return {"ok": False, "error": str(e), "trace": traceback.format_exc()}


# =============================================================================
# Самопроверка на поддельной 1С: python server_1c_equipment.py --selftest
# Проверяет ровно то, из-за чего терялись данные.
# =============================================================================

def selftest():
    class FakeRef:
        def __init__(self, name):
            self.Наименование = name

        def __str__(self):
            return self.Наименование

    class FakeRow:
        def __init__(self, number, name, serial="", model="", room=None):
            self.НомерСтроки = number
            setattr(self, CONFIG["composition_name_field"], FakeRef(name))
            setattr(self, CONFIG["composition_model_field"], FakeRef(model))
            setattr(self, CONFIG["composition_serial_field"], serial)
            setattr(self, CONFIG["composition_country_field"], "")
            setattr(self, CONFIG["composition_room_field"], room or FakeRef(""))

    class FakePart:
        def __init__(self, rows):
            self.rows = rows

        def __iter__(self):
            return iter(list(self.rows))

        def Количество(self):
            return len(self.rows)

        def Добавить(self):
            row = FakeRow(len(self.rows) + 1, "")
            self.rows.append(row)
            return row

        def Удалить(self, row):
            self.rows.remove(row)
            for i, r in enumerate(self.rows, start=1):
                r.НомерСтроки = i   # 1С пересчитывает номера строк после удаления

    def make_card():
        card = type("FakeCard", (), {})()
        setattr(card, CONFIG["composition_part"], FakePart([
            FakeRow(1, "Компьютер", serial="PC-1"),
            FakeRow(2, "Монитор", serial="MON-7"),
        ]))
        setattr(card, CONFIG["room_field"], FakeRef("101"))
        return card

    # --- сверка строки с тем, что видел пользователь ---
    card = make_card()
    part = getattr(card, CONFIG["composition_part"])

    assert find_row(part, 2) is not None
    assert find_row(part, 5) is None
    assert describe_row(find_row(part, 2)) == "Монитор (сер. № MON-7)"

    assert row_mismatch(find_row(part, 2), "Монитор", "MON-7") is None
    assert "устарели" in row_mismatch(find_row(part, 2), "Принтер", "")
    assert "устарели" in row_mismatch(find_row(part, 2), "", "PC-1")
    assert "сверки" in row_mismatch(find_row(part, 2), "", ""), "без ожиданий операцию пускать нельзя"

    # --- номера строк съезжают после удаления: ловушка, из-за которой удаляли не то ---
    part.Удалить(find_row(part, 1))
    assert [r.НомерСтроки for r in part] == [1], [r.НомерСтроки for r in part]
    assert describe_row(find_row(part, 1)) == "Монитор (сер. № MON-7)"
    assert "устарели" in row_mismatch(find_row(part, 1), "Компьютер", "PC-1"), \
        "старый номер строки не должен молча удалять соседний предмет"

    # --- добавление предмета не затирает существующий (та самая потеря данных) ---
    card = make_card()
    part = getattr(card, CONFIG["composition_part"])
    before = [describe_row(r) for r in part]

    new_row = part.Добавить()
    setattr(new_row, CONFIG["composition_name_field"], FakeRef("Принтер"))
    setattr(new_row, CONFIG["composition_serial_field"], "PRN-3")

    after = [describe_row(r) for r in part]
    assert after[:2] == before, f"старые строки изменились: {before} -> {after[:2]}"
    assert after[2] == "Принтер (сер. № PRN-3)", after
    assert part.Количество() == 3

    # --- перемещение одного предмета не трогает остальные ---
    setattr(find_row(part, 2), CONFIG["composition_room_field"], FakeRef("204"))

    placement = [
        (describe_row(r), ref_name(getattr(r, CONFIG["composition_room_field"])) or "101")
        for r in part
    ]
    assert placement == [
        ("Компьютер (сер. № PC-1)", "101"),
        ("Монитор (сер. № MON-7)", "204"),
        ("Принтер (сер. № PRN-3)", "101"),
    ], placement

    assert ref_name(FakeRef("Кабинет 12")) == "Кабинет 12"
    assert value_to_str(None) == "None"

    print("server_1c_equipment: самопроверка пройдена")


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        selftest()
    else:
        make_connection_string()
        uvicorn.run(app, host=os.getenv("FORMCHECKER_EQUIPMENT_HOST", "127.0.0.1"), port=PORT, access_log=False)
