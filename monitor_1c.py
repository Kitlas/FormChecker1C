"""
monitor_1c.py — окно мониторинга сервера проверки формы (1C Form Checker).

Показывает: жив ли сервер, за сколько отвечает, сколько запросов прошло,
процент доступности и график времени ответа. Плюс тестовый поиск сотрудника,
чтобы проверить связку с 1С не открывая браузер.

Только стандартная библиотека — ставить ничего не нужно.

ЗАПУСК
------
    python monitor_1c.py              обычное окно (с консолью)
    pythonw monitor_1c.py             без чёрного окна консоли
    python monitor_1c.py --selftest   самопроверка расчётов, без окна

Адрес сервера меняется прямо в окне, стартовый берётся из API_URL ниже.
"""

import json
import os
import queue
import socket
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request

API_URL = os.getenv("FORMCHECKER_API_URL", "http://127.0.0.1:8765")

POLL_SECONDS = 15        # как часто стучимся в /health
TIMEOUT_SECONDS = 20     # COM-коннект к 1С небыстрый (~2.5 с), но 20 с хватает с запасом
HISTORY_SIZE = 60        # столько последних замеров на графике

CERT_WINDOW_DAYS = 60      # на сколько дней вперёд смотрим сертификаты
CERT_SOON_DAYS = 30        # месяц и меньше — красным
CERT_REFRESH_SECONDS = 300  # список меняется редко, дёргать 1С каждые 15 с незачем

# Отбор сертификатов. Пусто — показывать все. Чтобы список совпал с отчётом
# в 1С, впишите сюда значения из его колонок, например "ФЛ" и "УЦФК".
CERT_TYPE_FILTER = ""
CERT_CENTER_FILTER = ""

SERVER_SCRIPT = "server_1c.py"   # лежит рядом с этим файлом
SERVER_LOG = "server.log"        # туда пишется вывод сервера, если он падает

CREATE_NO_WINDOW = 0x08000000    # запуск без чёрного окна консоли


# =============================================================================
# Логика (без tkinter — её и проверяет --selftest)
# =============================================================================

class Stats:
    """Счётчики опросов сервера."""

    def __init__(self, history_size=HISTORY_SIZE):
        self.history_size = history_size
        self.ok = 0
        self.fail = 0
        self.latencies = []          # секунды, только успешные
        self.last_error = ""
        self.last_ok_at = None
        self.started_at = time.time()

    def add(self, success, seconds, error=""):
        if success:
            self.ok += 1
            self.last_ok_at = time.time()
            self.latencies.append(seconds)
            del self.latencies[:-self.history_size]
        else:
            self.fail += 1
            self.last_error = error

    @property
    def total(self):
        return self.ok + self.fail

    def uptime_percent(self):
        return 100.0 * self.ok / self.total if self.total else 0.0

    def summary(self):
        if not self.latencies:
            return "замеров ещё нет"

        return "мин {:.2f} с · средн {:.2f} с · макс {:.2f} с".format(
            min(self.latencies),
            sum(self.latencies) / len(self.latencies),
            max(self.latencies),
        )


def get_json(url, timeout=TIMEOUT_SECONDS):
    """GET c JSON-ответом. Возвращает (данные, секунды)."""
    started = time.monotonic()
    request = urllib.request.Request(url, headers={"Accept": "application/json"})

    with urllib.request.urlopen(request, timeout=timeout) as response:
        body = response.read().decode("utf-8", "replace")

    return json.loads(body), time.monotonic() - started


def check_health(base_url):
    """Возвращает (жив, секунды, текст для окна)."""
    try:
        data, seconds = get_json(base_url.rstrip("/") + "/health")
    except urllib.error.HTTPError as e:
        return False, 0.0, "HTTP {}".format(e.code)
    except Exception as e:
        return False, 0.0, describe_error(e)

    if not data.get("ok"):
        return False, seconds, data.get("message") or data.get("error") or "сервер ответил ok=false"

    where = data.get("server", "")
    base = data.get("base", "")
    suffix = " (1С {} / {})".format(where, base) if where else ""

    return True, seconds, (data.get("message") or "подключение к 1С успешно") + suffix


def describe_error(error):
    if isinstance(error, TimeoutError):
        return "таймаут: сервер не ответил за {} с".format(TIMEOUT_SECONDS)

    if isinstance(error, urllib.error.URLError):
        reason = getattr(error, "reason", error)

        if isinstance(reason, TimeoutError) or "timed out" in str(reason).lower():
            return "таймаут: сервер не ответил вовремя"

        return "нет связи: {}".format(reason)

    return "{}: {}".format(type(error).__name__, error)


def find_employee(base_url, text):
    """Ищет сотрудника по ИНН (если 12 цифр) или по ФИО одной строкой."""
    text = (text or "").strip()

    if not text:
        raise ValueError("введите ИНН или ФИО")

    digits = "".join(ch for ch in text if ch.isdigit())

    if len(digits) == 12 and len(digits) == len(text.replace(" ", "")):
        params = {"inn": digits}
    else:
        parts = text.split()

        if len(parts) < 2:
            raise ValueError("для поиска по ФИО нужны хотя бы фамилия и имя")

        params = {"surname": parts[0], "name": parts[1], "patronymic": parts[2] if len(parts) > 2 else ""}

    url = base_url.rstrip("/") + "/find-employee?" + urllib.parse.urlencode(params)
    return get_json(url)


def get_stats(base_url):
    """Серверные счётчики. None, если сервер их не отдаёт (старая версия)."""
    try:
        data, _ = get_json(base_url.rstrip("/") + "/stats", timeout=10)
        return data
    except Exception:
        return None


def format_duration(seconds):
    seconds = int(seconds or 0)

    if seconds < 60:
        return "{} с".format(seconds)

    if seconds < 3600:
        return "{} мин".format(seconds // 60)

    return "{} ч {} мин".format(seconds // 3600, (seconds % 3600) // 60)


def format_server_stats(data):
    if not data or not data.get("ok"):
        return "серверная статистика недоступна (обновите server_1c.py)"

    paths = data.get("by_path") or {}
    top = sorted(paths.items(), key=lambda item: -item[1].get("count", 0))[:3]
    busiest = ", ".join(
        "{} ×{} по {:.2f} с".format(path, entry.get("count", 0), entry.get("avg_seconds", 0.0))
        for path, entry in top
    )

    line = "Сервер: работает {} · запросов {} · ошибок {} · подключений к 1С {}".format(
        format_duration(data.get("uptime_seconds")),
        data.get("requests", 0),
        data.get("errors", 0),
        data.get("connects", 0),
    )

    return line + (" · " + busiest if busiest else "")


def get_certificates(base_url):
    """Сертификаты с подходящим сроком. None, если сервер их не отдаёт."""
    url = "{}/expiring-certificates?{}".format(
        base_url.rstrip("/"),
        urllib.parse.urlencode({
            "days": CERT_WINDOW_DAYS,
            "expired_days": CERT_SOON_DAYS,
            "cert_type": CERT_TYPE_FILTER,
            "center": CERT_CENTER_FILTER,
        }),
    )

    try:
        data, _ = get_json(url, timeout=TIMEOUT_SECONDS)
        return data
    except Exception:
        return None


def format_cert_line(item):
    days = item.get("days_left", 0)

    if days < 0:
        tail = "истёк {} дн.".format(-days)
    elif days == 0:
        tail = "истекает сегодня"
    else:
        tail = "осталось {} дн.".format(days)

    return "{} — {} ({})".format(item.get("fio", ""), item.get("end_date", ""), tail)


def cert_color(days_left):
    return "#c62828" if days_left <= CERT_SOON_DAYS else "#222222"


# =============================================================================
# Управление серверным процессом
# =============================================================================

def app_dir():
    return os.path.dirname(os.path.abspath(__file__))


def server_script():
    return os.path.join(app_dir(), SERVER_SCRIPT)


def log_path():
    return os.path.join(app_dir(), SERVER_LOG)


def console_python():
    """python.exe рядом с текущим интерпретатором.

    Окно приложения запускают через pythonw.exe, но сервер поднимаем обычным
    python.exe с флагом CREATE_NO_WINDOW: окна всё равно нет, зато его вывод
    попадает в лог, и видно причину, если он не стартовал.
    """
    folder, name = os.path.split(sys.executable)
    candidate = os.path.join(folder, name.replace("pythonw", "python"))

    return candidate if os.path.exists(candidate) else sys.executable


def server_port(base_url):
    return urllib.parse.urlparse(base_url).port or 80


def is_local_host(host):
    """Крутится ли сервер на этой же машине — только тогда им можно управлять."""
    if host in ("127.0.0.1", "localhost", "::1"):
        return True

    try:
        own = {info[4][0] for info in socket.getaddrinfo(socket.gethostname(), None)}
    except Exception:
        own = set()

    return host in own


def find_listener_pid(port):
    """PID процесса, слушающего порт. None, если порт свободен.

    Два способа: PowerShell и, если он ничего не дал, netstat. На одной из
    машин Get-NetTCPConnection молча возвращал пусто при живом сервере, и
    кнопка «Остановить» отвечала «сервер и так не запущен».
    """
    return _pid_via_powershell(port) or _pid_via_netstat(port)


def _pid_via_powershell(port):
    command = (
        "(Get-NetTCPConnection -LocalPort {} -State Listen -ErrorAction SilentlyContinue"
        " | Select-Object -First 1 -ExpandProperty OwningProcess)".format(int(port))
    )

    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-Command", command],
            capture_output=True, text=True, timeout=20, creationflags=CREATE_NO_WINDOW,
        )
    except Exception:
        return None

    value = result.stdout.strip()

    return int(value) if value.isdigit() else None


def _pid_via_netstat(port):
    """Разбор netstat -ano.

    Слово состояния ("LISTENING" / "ПРОСЛУШИВАНИЕ") зависит от языка Windows,
    поэтому опознаём слушающий сокет по пустому удалённому адресу.
    """
    try:
        result = subprocess.run(
            ["netstat", "-ano", "-p", "TCP"],
            capture_output=True, text=True, errors="replace",
            timeout=20, creationflags=CREATE_NO_WINDOW,
        )
    except Exception:
        return None

    return parse_netstat(result.stdout, port)


def parse_netstat(text, port):
    suffix = ":" + str(int(port))

    for line in (text or "").splitlines():
        parts = line.split()

        if len(parts) < 5 or parts[0].upper() != "TCP":
            continue

        local, foreign, pid = parts[1], parts[2], parts[-1]

        if not local.endswith(suffix):
            continue

        if foreign not in ("0.0.0.0:0", "[::]:0", "*:*"):
            continue

        if pid.isdigit():
            return int(pid)

    return None


def start_server():
    """Поднимает сервер отдельным процессом. Возвращает (процесс, ошибка)."""
    script = server_script()

    if not os.path.exists(script):
        return None, "рядом с окном нет файла {}".format(SERVER_SCRIPT)

    try:
        log = open(log_path(), "a", encoding="utf-8", errors="replace")
        log.write("\n=== запуск {} ===\n".format(time.strftime("%d.%m.%Y %H:%M:%S")))
        log.flush()

        process = subprocess.Popen(
            [console_python(), script],
            cwd=app_dir(),
            stdout=log,
            stderr=subprocess.STDOUT,
            creationflags=CREATE_NO_WINDOW,
        )

        return process, ""

    except Exception as e:
        return None, describe_error(e)


def stop_server(port, process=None):
    """Гасит сервер: свой процесс — напрямую, чужой — по номеру порта."""
    message = ""

    if process is not None and process.poll() is None:
        process.terminate()

        try:
            process.wait(timeout=10)
        except Exception:
            process.kill()

        message = "сервер остановлен"

    # Проверяем, что порт действительно освободился: python.exe бывает обёрткой,
    # и настоящий сервер живёт в дочернем процессе, который terminate не задел.
    pid = find_listener_pid(port)

    if pid is None:
        return message or (
            "Процесс сервера на этом ПК не найден. Если сервер при этом отвечает — "
            "значит он запущен на другой машине, и остановить его отсюда нельзя: "
            "закройте его окно там."
        )

    try:
        subprocess.run(
            ["taskkill", "/PID", str(pid), "/T", "/F"],
            capture_output=True, timeout=15, creationflags=CREATE_NO_WINDOW,
        )
        return (message + ", " if message else "") + "остановлен процесс {}".format(pid)
    except Exception as e:
        return "не удалось остановить процесс {}: {}".format(pid, describe_error(e))


def log_tail(lines=15):
    try:
        with open(log_path(), encoding="utf-8", errors="replace") as f:
            return "".join(f.readlines()[-lines:]).strip()
    except Exception:
        return ""


def format_employee(data, seconds):
    if not data.get("ok"):
        return "Ошибка сервера: {}".format(data.get("error") or data.get("message") or "неизвестно")

    if not data.get("found"):
        return "Не найдено ({:.2f} с). {}".format(seconds, data.get("message") or "")

    fields = data.get("data") or {}
    lines = ["Найдено в {} за {:.2f} с".format(data.get("source") or "1С", seconds), ""]
    lines += ["{}: {}".format(key, value) for key, value in fields.items() if value not in (None, "")]

    return "\n".join(lines)


# =============================================================================
# Окно
# =============================================================================

def run_gui():
    import tkinter as tk
    from tkinter import ttk

    results = queue.Queue()
    stats = Stats()
    # серверный процесс, время последней загрузки сертификатов и сам список
    state = {"process": None, "certs_at": 0.0, "certs_data": None, "certs_shown_at": ""}

    root = tk.Tk()
    root.title("Мониторинг сервера 1С — проверка формы")
    root.geometry("1080x640")
    root.minsize(940, 540)

    url_var = tk.StringVar(value=API_URL)
    status_var = tk.StringVar(value="ожидание первой проверки...")
    detail_var = tk.StringVar(value="")
    counters_var = tk.StringVar(value="")
    latency_var = tk.StringVar(value="")
    server_var = tk.StringVar(value="")

    outer = ttk.Frame(root, padding=12)
    outer.pack(fill="both", expand=True)

    # Правая колонка — сертификаты. Занимает своё место первой, левая забирает остаток.
    certs_box = ttk.Frame(outer, width=420)
    certs_box.pack(side="right", fill="both", padx=(14, 0))
    certs_box.pack_propagate(False)

    frame = ttk.Frame(outer)
    frame.pack(side="left", fill="both", expand=True)

    certs_summary = tk.StringVar(value="загружаю…")

    ttk.Label(certs_box, text="Сертификаты: подходит срок", font=("Segoe UI", 10, "bold")).pack(anchor="w")
    ttk.Label(certs_box, textvariable=certs_summary, foreground="#555", wraplength=400).pack(anchor="w", pady=(2, 6))

    certs_wrap = ttk.Frame(certs_box)
    certs_wrap.pack(fill="both", expand=True)

    certs_scroll = ttk.Scrollbar(certs_wrap, orient="vertical")
    certs_list = tk.Listbox(certs_wrap, activestyle="none", borderwidth=1, relief="solid",
                            highlightthickness=0, yscrollcommand=certs_scroll.set)
    certs_scroll.configure(command=certs_list.yview)
    certs_scroll.pack(side="right", fill="y")
    certs_list.pack(side="left", fill="both", expand=True)

    certs_button = ttk.Button(certs_box, text="Обновить список")
    certs_button.pack(fill="x", pady=(8, 0))

    top = ttk.Frame(frame)
    top.pack(fill="x")
    ttk.Label(top, text="Адрес сервера:").pack(side="left")
    ttk.Entry(top, textvariable=url_var).pack(side="left", fill="x", expand=True, padx=6)

    light = tk.Canvas(frame, width=560, height=42, highlightthickness=0)
    light.pack(fill="x", pady=(12, 4))

    ttk.Label(frame, textvariable=detail_var, foreground="#555", wraplength=560).pack(anchor="w")
    ttk.Label(frame, textvariable=counters_var).pack(anchor="w", pady=(10, 0))
    ttk.Label(frame, textvariable=latency_var, foreground="#555").pack(anchor="w")
    ttk.Label(frame, textvariable=server_var, foreground="#555", wraplength=560).pack(anchor="w")

    ttk.Label(frame, text="Время ответа, последние проверки:").pack(anchor="w", pady=(12, 2))
    chart = tk.Canvas(frame, height=110, background="#fafafa", highlightthickness=1, highlightbackground="#ddd")
    chart.pack(fill="x")

    buttons = ttk.Frame(frame)
    buttons.pack(fill="x", pady=10)
    start_button = ttk.Button(buttons, text="Запустить сервер")
    start_button.pack(side="left")
    stop_button = ttk.Button(buttons, text="Остановить сервер")
    stop_button.pack(side="left", padx=6)
    check_button = ttk.Button(buttons, text="Проверить сейчас")
    check_button.pack(side="left")
    ttk.Button(buttons, text="Сбросить счётчики", command=lambda: reset_stats()).pack(side="left", padx=6)

    ttk.Separator(frame).pack(fill="x", pady=4)
    ttk.Label(frame, text="Тестовый поиск сотрудника (ИНН из 12 цифр или «Фамилия Имя Отчество»):").pack(anchor="w")

    search = ttk.Frame(frame)
    search.pack(fill="x", pady=6)
    search_var = tk.StringVar()
    search_entry = ttk.Entry(search, textvariable=search_var)
    search_entry.pack(side="left", fill="x", expand=True)
    search_button = ttk.Button(search, text="Найти")
    search_button.pack(side="left", padx=6)

    output = tk.Text(frame, height=8, wrap="word")
    output.pack(fill="both", expand=True)

    def draw_light(color, text):
        light.delete("all")
        light.create_oval(6, 10, 28, 32, fill=color, outline=color)
        light.create_text(40, 21, anchor="w", text=text, font=("Segoe UI", 11, "bold"))

    def draw_chart():
        chart.delete("all")

        values = stats.latencies

        if not values:
            chart.create_text(10, 12, anchor="w", text="нет данных", fill="#999")
            return

        width = max(chart.winfo_width(), 100)
        height = 110
        top_value = max(max(values), 0.5)
        step = width / max(len(values), 1)

        for i, value in enumerate(values):
            bar = max(2, (value / top_value) * (height - 20))
            x = i * step
            color = "#2e7d32" if value < 1 else "#ef6c00" if value < 3 else "#c62828"
            chart.create_rectangle(x + 1, height - bar, x + step - 1, height, fill=color, outline=color)

        chart.create_text(6, 10, anchor="w", text="{:.1f} с".format(top_value), fill="#777")

    def refresh():
        if stats.total == 0:
            counters_var.set("проверок ещё не было")
        else:
            counters_var.set(
                "проверок {} · успешных {} · ошибок {} · доступность {:.1f}%".format(
                    stats.total, stats.ok, stats.fail, stats.uptime_percent()
                )
            )

        latency_var.set("Время ответа: " + stats.summary())
        draw_chart()

    def reset_stats():
        nonlocal stats
        stats = Stats()
        refresh()

    def render_certs(data):
        clock = time.strftime("%H:%M:%S")

        if not data or not data.get("ok"):
            # Прежний список не стираем: он всё ещё вернее пустого экрана.
            if state["certs_data"]:
                certs_summary.set("обновить не удалось в {} — показан список от {}".format(
                    clock, state["certs_shown_at"]
                ))
            else:
                certs_summary.set("список недоступен — сервер не отвечает или версия старая")
                certs_list.delete(0, "end")
            return

        state["certs_data"] = data
        state["certs_shown_at"] = clock

        certs_list.delete(0, "end")
        items = data.get("items") or []

        if not items:
            certs_summary.set("на ближайшие {} дней чисто · обновлено в {}".format(CERT_WINDOW_DAYS, clock))
            return

        warning = ""

        if (CERT_TYPE_FILTER or CERT_CENTER_FILTER) and data.get("filters_available") is False:
            warning = " · ОТБОР НЕ ПРИМЕНЁН: в 1С другие имена реквизитов"

        certs_summary.set("всего {} · красным — месяц и меньше ({}) · обновлено в {}{}".format(
            data.get("count", len(items)), data.get("soon", 0), clock, warning
        ))

        for i, item in enumerate(items):
            certs_list.insert("end", format_cert_line(item))
            certs_list.itemconfig(i, foreground=cert_color(item.get("days_left", 0)))

    def fetch_certs(force=False):
        if not force and time.time() - state["certs_at"] < CERT_REFRESH_SECONDS:
            return

        state["certs_at"] = time.time()
        certs_button.state(["disabled"])
        certs_summary.set("обновляю…")   # чтобы нажатие было видно, ответ приходит не мгновенно
        base = url_var.get()

        def work():
            results.put(("certs", True, 0.0, get_certificates(base)))

        threading.Thread(target=work, daemon=True).start()

    def poll_once():
        check_button.state(["disabled"])
        base = url_var.get()

        def work():
            alive, seconds, message = check_health(base)
            results.put(("health", alive, seconds, message))

            if alive:
                results.put(("server", True, 0.0, format_server_stats(get_stats(base))))

        threading.Thread(target=work, daemon=True).start()

    def do_search():
        search_button.state(["disabled"])
        base = url_var.get()
        text = search_var.get()

        def work():
            try:
                data, seconds = find_employee(base, text)
                results.put(("search", True, seconds, format_employee(data, seconds)))
            except ValueError as e:
                results.put(("search", False, 0.0, str(e)))
            except Exception as e:
                results.put(("search", False, 0.0, describe_error(e)))

        threading.Thread(target=work, daemon=True).start()

    def drain():
        while True:
            try:
                kind, success, seconds, message = results.get_nowait()
            except queue.Empty:
                break

            if kind == "health":
                stats.add(success, seconds, "" if success else message)

                if success:
                    draw_light("#2e7d32", "Сервер отвечает — {:.2f} с".format(seconds))
                else:
                    draw_light("#c62828", "Сервер недоступен")

                detail_var.set(message)
                check_button.state(["!disabled"])

                if not success:
                    server_var.set("")

                update_buttons(success)
                refresh()

                if success:
                    fetch_certs()
            elif kind == "server":
                server_var.set(message)
            elif kind == "certs":
                render_certs(message)
                certs_button.state(["!disabled"])
            else:
                output.delete("1.0", "end")
                output.insert("1.0", message)
                search_button.state(["!disabled"])

        root.after(200, drain)

    def auto_poll():
        poll_once()
        root.after(POLL_SECONDS * 1000, auto_poll)

    def update_buttons(alive):
        host = urllib.parse.urlparse(url_var.get()).hostname or ""

        if not is_local_host(host):
            start_button.state(["disabled"])
            stop_button.state(["disabled"])
            return

        start_button.state(["disabled"] if alive else ["!disabled"])
        stop_button.state(["!disabled"] if alive else ["disabled"])

    def do_start():
        start_button.state(["disabled"])
        output.delete("1.0", "end")
        output.insert("1.0", "Запускаю сервер...")

        process, error = start_server()

        if error:
            output.delete("1.0", "end")
            output.insert("1.0", "Не удалось запустить: " + error)
            update_buttons(False)
            return

        state["process"] = process
        root.after(2000, after_start)

    def after_start():
        process = state.get("process")

        if process is not None and process.poll() is not None:
            tail = log_tail()
            output.delete("1.0", "end")
            output.insert("1.0", "Сервер завершился сразу после запуска.\n\n" + (tail or "лог пуст"))

        poll_once()

    def do_stop():
        stop_button.state(["disabled"])
        message = stop_server(server_port(url_var.get()), state.get("process"))
        state["process"] = None

        output.delete("1.0", "end")
        output.insert("1.0", message)

        draw_light("#999", "сервер остановлен")
        detail_var.set("")
        server_var.set("")
        root.after(500, poll_once)

    certs_button.configure(command=lambda: fetch_certs(True))
    start_button.configure(command=do_start)
    stop_button.configure(command=do_stop)
    check_button.configure(command=poll_once)
    search_button.configure(command=do_search)
    search_entry.bind("<Return>", lambda event: do_search())
    chart.bind("<Configure>", lambda event: draw_chart())

    draw_light("#999", "ожидание первой проверки...")
    update_buttons(False)
    refresh()
    root.after(200, drain)
    root.after(100, auto_poll)
    root.mainloop()


# =============================================================================
# Самопроверка
# =============================================================================

def selftest():
    s = Stats(history_size=3)

    assert s.total == 0 and s.uptime_percent() == 0.0
    assert s.summary() == "замеров ещё нет"

    s.add(True, 1.0)
    s.add(True, 2.0)
    s.add(False, 0.0, "нет связи")

    assert (s.ok, s.fail, s.total) == (2, 1, 3), s.total
    assert abs(s.uptime_percent() - 66.6667) < 0.01, s.uptime_percent()
    assert s.last_error == "нет связи"
    assert "средн 1.50 с" in s.summary(), s.summary()

    for value in (3.0, 4.0):
        s.add(True, value)

    assert s.latencies == [2.0, 3.0, 4.0], s.latencies   # история обрезается до history_size

    assert format_employee({"ok": True, "found": False, "message": "нет"}, 1.0).startswith("Не найдено")
    assert "Фамилия: Иванов" in format_employee(
        {"ok": True, "found": True, "source": "1С", "data": {"Фамилия": "Иванов", "Отчество": ""}}, 2.0
    )
    assert "Отчество" not in format_employee(
        {"ok": True, "found": True, "data": {"Фамилия": "Иванов", "Отчество": ""}}, 2.0
    )

    assert format_duration(45) == "45 с"
    assert format_duration(600) == "10 мин"
    assert format_duration(7860) == "2 ч 11 мин"

    assert "недоступна" in format_server_stats(None)
    assert "недоступна" in format_server_stats({"ok": False})

    line = format_server_stats({
        "ok": True, "uptime_seconds": 3600, "requests": 10, "errors": 1, "connects": 1,
        "by_path": {"/health": {"count": 7, "avg_seconds": 0.05},
                    "/find-employee": {"count": 3, "avg_seconds": 0.12}},
    })
    assert "работает 1 ч 0 мин" in line, line
    assert "/health ×7 по 0.05 с" in line, line          # самый частый путь идёт первым
    assert line.index("/health") < line.index("/find-employee"), line

    # Разбор netstat: слушающий сокет опознаём по пустому удалённому адресу,
    # слово состояния на русской Windows выглядит иначе.
    sample_ru = (
        "  TCP    0.0.0.0:8765           0.0.0.0:0              ПРОСЛУШИВАНИЕ   4242\n"
        "  TCP    192.0.2.10:8765      192.0.2.11:54721     УСТАНОВЛЕНО     4242\n"
    )
    sample_en = "  TCP    [::]:8765              [::]:0                 LISTENING       777\n"

    assert parse_netstat(sample_ru, 8765) == 4242, "русская Windows"
    assert parse_netstat(sample_en, 8765) == 777, "английская Windows"
    assert parse_netstat(sample_ru, 8766) is None, "чужой порт"
    assert parse_netstat("", 8765) is None
    assert parse_netstat("  TCP    0.0.0.0:18765   0.0.0.0:0   LISTENING   5\n", 8765) is None, \
        "порт 18765 не должен считаться портом 8765"

    assert format_cert_line({"fio": "Иванов И.И.", "end_date": "10.09.2026", "days_left": 7}) \
        == "Иванов И.И. — 10.09.2026 (осталось 7 дн.)"
    assert "истекает сегодня" in format_cert_line({"fio": "А", "end_date": "03.09.2026", "days_left": 0})
    assert "истёк 14 дн." in format_cert_line({"fio": "Б", "end_date": "20.08.2026", "days_left": -14})

    assert cert_color(-1) == "#c62828"
    assert cert_color(30) == "#c62828", "месяц и меньше — красным"
    assert cert_color(31) != "#c62828"

    assert server_port("http://192.0.2.10:8765") == 8765
    assert server_port("http://192.0.2.10:8765/health") == 8765
    assert server_port("http://example.org") == 80

    assert is_local_host("127.0.0.1") is True
    assert is_local_host("localhost") is True
    assert is_local_host("192.0.2.254") is False

    assert os.path.basename(server_script()) == SERVER_SCRIPT
    assert "python" in os.path.basename(console_python()).lower()
    assert "pythonw" not in os.path.basename(console_python()).lower()

    print("monitor_1c: самопроверка пройдена")


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        selftest()
    else:
        run_gui()
