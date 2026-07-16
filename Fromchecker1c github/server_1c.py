import traceback
import pythoncom
import win32com.client
import uvicorn

from fastapi import FastAPI, Query
from fastapi.middleware.cors import CORSMiddleware


# =========================
# НАСТРОЙКИ ТВОЕЙ 1С
# =========================

SERVER_1C = r"10.30.142.94"
REF_1C = r"1c"

# Если 1С открывается без логина и пароля — оставь пустыми.
# Если есть логин и пароль — впиши их сюда.
USER_1C = r"Сергей"
PASSWORD_1C = r""


app = FastAPI(title="1C Form Checker")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)
@app.middleware("http")
async def add_local_browser_headers(request, call_next):
    if request.method == "OPTIONS":
        from fastapi import Response
        response = Response(status_code=204)
    else:
        response = await call_next(request)

    origin = request.headers.get("origin")

    if origin:
        response.headers["Access-Control-Allow-Origin"] = origin
    else:
        response.headers["Access-Control-Allow-Origin"] = "*"

    response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    response.headers["Access-Control-Allow-Headers"] = "*"
    response.headers["Access-Control-Allow-Private-Network"] = "true"
    response.headers["Access-Control-Max-Age"] = "86400"

    return response

def make_connection_string() -> str:
    if USER_1C:
        return f'Srvr="{SERVER_1C}";Ref="{REF_1C}";Usr="{USER_1C}";Pwd="{PASSWORD_1C}";'

    return f'Srvr="{SERVER_1C}";Ref="{REF_1C}";'


def connect_1c():
    pythoncom.CoInitialize()

    connector = win32com.client.Dispatch("V82.COMConnector")
    connection_string = make_connection_string()

    return connector.Connect(connection_string)


@app.get("/health")
def health():
    try:
        connection = connect_1c()

        return {
            "ok": True,
            "message": "Подключение к 1С успешно",
            "server": SERVER_1C,
            "base": REF_1C
        }

    except Exception as e:
        return {
            "ok": False,
            "error": str(e),
            "trace": traceback.format_exc()
        }


@app.get("/metadata")
def metadata():
    """
    Показывает справочники, чтобы понять,
    где в твоей 1С лежат сотрудники и физические лица.
    """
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

            if (
                "Сотруд" in name
                or "Физ" in name
                or "Сотруд" in synonym
                or "Физ" in synonym
                or "Работ" in name
                or "Работ" in synonym
            ):
                result.append({
                    "name": name,
                    "synonym": synonym
                })

        return {
            "ok": True,
            "catalogs": result
        }

    except Exception as e:
        return {
            "ok": False,
            "error": str(e),
            "trace": traceback.format_exc()
        }


def run_query(query_text: str, params: dict):
    connection = connect_1c()

    query = connection.NewObject("Запрос")
    setattr(query, "Текст", query_text)

    for key, value in params.items():
        getattr(query, "УстановитьПараметр")(key, value)

    result = getattr(query, "Выполнить")()
    selection = getattr(result, "Выбрать")()

    rows = []

    while getattr(selection, "Следующий")():
        row = {}

        for field in [
            "ФИО",
            "ИНН",
            "СНИЛС",
            "Сотрудник",
            "ФизическоеЛицо",
            "Должность",
            "Подразделение",
            "Наименование"
        ]:
            try:
                row[field] = str(getattr(selection, field))
            except Exception:
                pass

        rows.append(row)

    return rows


@app.get("/find-by-inn")
def find_by_inn(inn: str = Query(...)):
    """
    Поиск человека/сотрудника по ИНН.
    """
    inn = "".join(ch for ch in inn if ch.isdigit())

    if len(inn) != 12:
        return {
            "ok": False,
            "found": False,
            "error": "ИНН должен содержать 12 цифр"
        }

    query_variants = [
        {
            "source": "Справочник.ФизическиеЛица",
            "query": """
            ВЫБРАТЬ ПЕРВЫЕ 1
                ФизЛица.Наименование КАК ФИО,
                ФизЛица.ИНН КАК ИНН,
                ФизЛица.СтраховойНомерПФР КАК СНИЛС
            ИЗ
                Справочник.ФизическиеЛица КАК ФизЛица
            ГДЕ
                ФизЛица.ИНН = &ИНН
            """
        },
        {
            "source": "Справочник.Сотрудники",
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
            """
        }
    ]

    query_errors = []

    for variant in query_variants:
        try:
            rows = run_query(variant["query"], {"ИНН": inn})

            if rows:
                return {
                    "ok": True,
                    "found": True,
                    "source": variant["source"],
                    "data": rows[0]
                }

        except Exception as e:
            query_errors.append({
                "source": variant["source"],
                "error": str(e)
            })

    return {
        "ok": True,
        "found": False,
        "message": "Сотрудник с таким ИНН не найден",
        "query_errors": query_errors
    }
@app.get("/all-catalogs")
def all_catalogs():
    """
    Показывает все справочники в базе 1С.
    """
    try:
        connection = connect_1c()

        md = getattr(connection, "Метаданные")
        catalogs = getattr(md, "Справочники")
        count = getattr(catalogs, "Количество")()

        result = []

        for i in range(count):
            item = getattr(catalogs, "Получить")(i)

            result.append({
                "name": str(getattr(item, "Имя")),
                "synonym": str(getattr(item, "Синоним"))
            })

        return {
            "ok": True,
            "count": len(result),
            "catalogs": result
        }

    except Exception as e:
        return {
            "ok": False,
            "error": str(e),
            "trace": traceback.format_exc()
        }


def value_to_str(value):
    """
    Нормально переводит значения 1С в строку.
    Даты делает в формате ДД.ММ.ГГГГ.
    """
    try:
        if hasattr(value, "strftime"):
            return value.strftime("%d.%m.%Y")
    except Exception:
        pass

    try:
        text = str(value)
    except Exception:
        return ""

    return text.strip()


def run_employee_query(query_text: str, params: dict):
    connection = connect_1c()

    query = connection.NewObject("Запрос")
    setattr(query, "Текст", query_text)

    for key, value in params.items():
        getattr(query, "УстановитьПараметр")(key, value)

    result = getattr(query, "Выполнить")()
    selection = getattr(result, "Выбрать")()

    fields = [
        "Ссылка",
        "Код",
        "Наименование",
        "ФИО",
        "Фамилия",
        "Имя",
        "Отчество",
        "ДатаРождения",
        "МестоРождения",
        "ИНН",
        "СНИЛС",
        "ПаспортСерия",
        "ПаспортНомер",
        "ПаспортДата",
        "ПаспортКод",
        "Email",
        "ДатаПриказа",
        "НомерПриказа",
        "Телефон",
        "Должность",
        "Подразделение",
        "Врач",
        "Уволен"
    ]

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


@app.get("/find-employee")
def find_employee(
    inn: str = Query(""),
    surname: str = Query(""),
    name: str = Query(""),
    patronymic: str = Query("")
):
    """
    Универсальный поиск сотрудника:
    1. Если передан ИНН — ищет по ИНН.
    2. Если ИНН нет — ищет по ФИО.
    """

    inn = "".join(ch for ch in inn if ch.isdigit())
    surname = surname.strip()
    name = name.strip()
    patronymic = patronymic.strip()

    select_part = """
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

    try:
        if len(inn) == 12:
            query_text = select_part + """
            ГДЕ
                Сотр.ИНН = &ИНН
            """

            rows = run_employee_query(query_text, {"ИНН": inn})

            if rows:
                return {
                    "ok": True,
                    "found": True,
                    "search": "inn",
                    "source": "Справочник.Сотрудники",
                    "data": rows[0],
                    "all": rows
                }

            return {
                "ok": True,
                "found": False,
                "search": "inn",
                "message": f"Сотрудник с ИНН {inn} не найден"
            }

        if surname and name:
            fio = f"{surname} {name} {patronymic}".strip()

            if patronymic:
                fio_like = f"{surname}%{name}%{patronymic}%"
            else:
                fio_like = f"{surname}%{name}%"

            query_text = select_part + """
            ГДЕ
                (
                    Сотр.Фамилия = &Фамилия
                    И Сотр.Имя = &Имя
                )
                ИЛИ Сотр.ПолноеФИО ПОДОБНО &ФИОПодобно
                ИЛИ Сотр.Наименование ПОДОБНО &ФИОПодобно
            """

            rows = run_employee_query(
                query_text,
                {
                    "Фамилия": surname,
                    "Имя": name,
                    "ФИОПодобно": fio_like
                }
            )

            if rows:
                return {
                    "ok": True,
                    "found": True,
                    "search": "fio",
                    "source": "Справочник.Сотрудники",
                    "data": rows[0],
                    "all": rows
                }

            return {
                "ok": True,
                "found": False,
                "search": "fio",
                "message": f"Сотрудник с ФИО «{fio}» не найден"
            }

        return {
            "ok": False,
            "found": False,
            "error": "Для поиска нужен ИНН или ФИО"
        }

    except Exception as e:
        return {
            "ok": False,
            "found": False,
            "error": str(e),
            "trace": traceback.format_exc()
        }

if __name__ == "__main__":
    uvicorn.run(
        "server_1c:app",
        host="0.0.0.0",
        port=8765,
        reload=False
    )
    