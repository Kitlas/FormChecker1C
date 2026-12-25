"""Настройки подключения к серверной базе 1С из переменных окружения."""

import os


COM_CONNECTOR = os.getenv("FORMCHECKER_1C_CONNECTOR", "V82.COMConnector")


def connection_target() -> tuple[str, str]:
    return os.getenv("FORMCHECKER_1C_SERVER", ""), os.getenv("FORMCHECKER_1C_BASE", "")


def make_connection_string() -> str:
    server, base = connection_target()
    user = os.getenv("FORMCHECKER_1C_USER", "")
    password = os.getenv("FORMCHECKER_1C_PASSWORD", "")

    if not server or not base:
        raise RuntimeError("Укажите FORMCHECKER_1C_SERVER и FORMCHECKER_1C_BASE.")

    values = {"Srvr": server, "Ref": base}
    if user:
        values.update(Usr=user, Pwd=password)
    if any('"' in value or '\r' in value or '\n' in value for value in values.values()):
        raise RuntimeError("Параметры подключения к 1С содержат кавычки или перенос строки.")

    return "".join(f'{key}="{value}";' for key, value in values.items())
