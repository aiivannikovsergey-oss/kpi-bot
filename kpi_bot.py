#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
KPI Telegram Bot — t.me/KPI_ONO_bot
Заполняет бланк КПЭ (Excel) через Telegram.

Запуск:
    pip install pyTelegramBotAPI openpyxl
    python kpi_bot.py
"""

import json
import os
import shutil
from copy import copy
from datetime import datetime

import telebot
from telebot import types
from openpyxl import load_workbook
from openpyxl.styles import Alignment

# ──────────────────────────────────────────────────────────────────
# НАСТРОЙКИ
# Токен берётся из переменной окружения BOT_TOKEN (для облака),
# или используется значение по умолчанию (для локального запуска).
# ──────────────────────────────────────────────────────────────────
BOT_TOKEN: str = os.environ.get(
    "BOT_TOKEN",
    "8652891102:AAEgEdz2IIBvva964vowobzxY8igmNZOdMY",
)

SCRIPT_DIR: str = os.path.dirname(os.path.abspath(__file__))

# Шаблон: сначала пробуем простое имя kpi_template.xlsx,
# затем — оригинальное имя с кириллицей (для локального запуска на Mac).
_template_simple = os.path.join(SCRIPT_DIR, "kpi_template.xlsx")
_template_cyrillic = os.path.join(
    SCRIPT_DIR,
    "Бланк КПЭ сотрудника Иванников Сергей Сергеевич на 1 квартал 2026\xa0— копия.xlsx",
)
TEMPLATE_PATH: str = _template_simple if os.path.exists(_template_simple) else _template_cyrillic

# JSON-файл для хранения данных между перезапусками
DATA_PATH: str = os.path.join(SCRIPT_DIR, "kpi_data.json")

# ──────────────────────────────────────────────────────────────────
# СТРУКТУРА КПЭ  →  ЯЧЕЙКИ В ШАБЛОНЕ
#
# В шаблоне каждый подпункт (1.1, 2.1 …) имеет одну большую
# объединённую ячейку C:G (Содержание цели / КПЭ):
#   пункт 1 → C5:G6   (начало: строка 5, столбец C=3)
#   пункт 2 → C8:G9   (строка 8)
#   пункт 3 → C11:G12 (строка 11)
#   пункт 4 → C14:G15 (строка 14)
#   пункт 5 → C17:G18 (строка 17)
# Именно в эту ячейку нужно записывать выполненную работу.
# ──────────────────────────────────────────────────────────────────
CATEGORIES: dict = {
    "1": {"name": "Наполнение базы 1С ТОиР схемами",
          "fact_row": 5},
    "2": {"name": "Добавление и редактирование ОР базы 1С ТОиР",
          "fact_row": 8},
    "3": {"name": "Реверсивный инжиниринг",
          "fact_row": 11},
    "4": {"name": "Подбор сложного аналога",
          "fact_row": 14},
    "5": {"name": "Анализ — обработка данных и создание отчёта",
          "fact_row": 17},
}

FACT_COL: int = 3  # Столбец C — начало объединённой ячейки C:G («Содержание цели»)

# ──────────────────────────────────────────────────────────────────
# ПЕРСИСТЕНТНОЕ ХРАНЕНИЕ ДАННЫХ (JSON)
# ──────────────────────────────────────────────────────────────────
def _load() -> dict:
    if os.path.exists(DATA_PATH):
        try:
            with open(DATA_PATH, "r", encoding="utf-8") as fh:
                return json.load(fh)
        except Exception:
            pass
    return {}


def _save(data: dict) -> None:
    with open(DATA_PATH, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)


def _empty_user() -> dict:
    return {
        "1": [], "2": [], "3": [], "4": [], "5": [],
        "custom": [],
        "state": None,
        "_custom_name": None,
    }


def get_user(uid: int) -> dict:
    data = _load()
    key = str(uid)
    if key not in data:
        data[key] = _empty_user()
        _save(data)
    return data[key]


def put_user(uid: int, user: dict) -> None:
    data = _load()
    data[str(uid)] = user
    _save(data)


def reset_user(uid: int) -> None:
    data = _load()
    data[str(uid)] = _empty_user()
    _save(data)


# ──────────────────────────────────────────────────────────────────
# КЛАВИАТУРЫ
# ──────────────────────────────────────────────────────────────────
def main_menu() -> types.ReplyKeyboardMarkup:
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True, row_width=1)
    kb.add(
        types.KeyboardButton("1️⃣  Наполнение базы 1С ТОиР схемами"),
        types.KeyboardButton("2️⃣  Добавление и редактирование ОР базы 1С ТОиР"),
        types.KeyboardButton("3️⃣  Реверсивный инжиниринг"),
        types.KeyboardButton("4️⃣  Подбор сложного аналога"),
        types.KeyboardButton("5️⃣  Анализ — обработка данных и создание отчёта"),
        types.KeyboardButton("➕  Добавить пункт"),
        types.KeyboardButton("✅  Создать Excel"),
    )
    return kb


def cancel_menu() -> types.ReplyKeyboardMarkup:
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True)
    kb.add(types.KeyboardButton("❌  Отмена"))
    return kb


# ──────────────────────────────────────────────────────────────────
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ──────────────────────────────────────────────────────────────────
def detect_category(text: str) -> str | None:
    """Определяет номер пункта (1–5) по тексту кнопки."""
    for n in ("1️⃣", "2️⃣", "3️⃣", "4️⃣", "5️⃣"):
        if text.startswith(n):
            return str(("1️⃣", "2️⃣", "3️⃣", "4️⃣", "5️⃣").index(n) + 1)
    return None


def build_summary(user: dict) -> str:
    """Текстовый итог всех введённых данных."""
    lines = ["📋 *Текущие данные КПЭ:*\n"]
    has_any = False

    for cat_id, cat in CATEGORIES.items():
        entries = user.get(cat_id, [])
        if entries:
            has_any = True
            lines.append(f"*{cat_id}. {cat['name']}*")
            for i, e in enumerate(entries, 1):
                lines.append(f"  {cat_id}.{i}. {e}")
            lines.append("")

    for item in user.get("custom", []):
        has_any = True
        lines.append(f"*+ {item['name']}*")
        lines.append(f"  {item['value']}")
        lines.append("")

    if not has_any:
        return (
            "📋 Данные пока не введены.\n\n"
            "Нажмите нужный пункт меню, чтобы добавить выполненную работу."
        )
    return "\n".join(lines)


def numbered_list(entries: list[str]) -> str:
    """Форматирует список строк как нумерованный список."""
    return "\n".join(f"{i}. {e}" for i, e in enumerate(entries, 1))


# ──────────────────────────────────────────────────────────────────
# ГЕНЕРАЦИЯ EXCEL
# ──────────────────────────────────────────────────────────────────
def _copy_row_style(ws, src_row: int, dst_row: int) -> None:
    """Копирует стили ячеек из строки src_row в строку dst_row."""
    for col in range(1, ws.max_column + 1):
        src = ws.cell(row=src_row, column=col)
        dst = ws.cell(row=dst_row, column=col)
        if src.has_style:
            dst.font = copy(src.font)
            dst.border = copy(src.border)
            dst.fill = copy(src.fill)
            dst.alignment = copy(src.alignment)
            dst.number_format = src.number_format


def _write_fact(ws, row: int, text: str) -> None:
    """Записывает текст в объединённую ячейку C:G «Содержание цели» с переносом строк."""
    cell = ws.cell(row=row, column=FACT_COL)
    cell.value = text
    cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")


def generate_excel(uid: int) -> str:
    """
    Создаёт заполненный Excel-файл на основе шаблона.
    Возвращает путь к готовому файлу.
    """
    user = get_user(uid)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(SCRIPT_DIR, f"КПЭ_Иванников_{timestamp}.xlsx")
    shutil.copy2(TEMPLATE_PATH, out_path)

    wb = load_workbook(out_path)
    ws = wb.active

    # ── Заполняем 5 стандартных пунктов ──────────────────────────
    # Каждый подпункт имеет одну объединённую ячейку C:G (fact_row).
    # Одна запись → просто текст; несколько → нумерованный список.
    for cat_id, cat in CATEGORIES.items():
        entries: list[str] = user.get(cat_id, [])
        if not entries:
            continue

        text = entries[0] if len(entries) == 1 else numbered_list(entries)
        _write_fact(ws, cat["fact_row"], text)

    # ── Дополнительные пункты ────────────────────────────────────
    custom: list[dict] = user.get("custom", [])
    if custom:
        # Ищем строку «ИТОГО» — вставим новые пункты перед ней
        itogo_row: int | None = None
        for row in ws.iter_rows():
            for cell in row:
                if cell.value and "ИТОГО" in str(cell.value):
                    itogo_row = cell.row
                    break
            if itogo_row:
                break

        if itogo_row:
            insert_at = itogo_row
            next_num = len(CATEGORIES) + 1  # 6, 7, …

            for item in custom:
                # Вставляем 3 строки: заголовок пункта + 2 строки подпункта
                # (2 строки нужны чтобы повторить структуру шаблона с объединённой ячейкой)
                ws.insert_rows(insert_at, amount=3)
                _copy_row_style(ws, insert_at + 3, insert_at)      # стиль заголовка
                _copy_row_style(ws, insert_at + 4, insert_at + 1)  # стиль строки подпункта
                _copy_row_style(ws, insert_at + 5, insert_at + 2)  # стиль второй строки

                # Заголовок нового пункта
                ws.cell(row=insert_at, column=2).value = next_num
                ws.cell(row=insert_at, column=3).value = "Дополнительная"
                ws.cell(row=insert_at, column=5).value = item["name"]

                # Подпункт: номер + содержание в ячейку C (объединённая C:G)
                ws.cell(row=insert_at + 1, column=2).value = f"{next_num}.1"
                _write_fact(ws, insert_at + 1, item["value"])

                insert_at += 3
                next_num += 1

    wb.save(out_path)
    return out_path


# ──────────────────────────────────────────────────────────────────
# БОТ
# ──────────────────────────────────────────────────────────────────
bot = telebot.TeleBot(BOT_TOKEN)


# ── Команды ──────────────────────────────────────────────────────
@bot.message_handler(commands=["start"])
def cmd_start(message: types.Message) -> None:
    uid = message.chat.id
    get_user(uid)  # инициализация если нет
    bot.send_message(
        uid,
        "👋 Привет, *Сергей*!\n\n"
        "Я помогу заполнить *Бланк КПЭ* за квартал.\n\n"
        "📌 Нажмите нужный пункт и введите описание выполненной работы.\n"
        "К каждому пункту можно добавить несколько записей.\n\n"
        "Когда всё готово — нажмите *✅ Создать Excel*.\n\n"
        "Команды:\n"
        "/status — посмотреть введённые данные\n"
        "/clear   — очистить данные и начать заново",
        parse_mode="Markdown",
        reply_markup=main_menu(),
    )


@bot.message_handler(commands=["status"])
def cmd_status(message: types.Message) -> None:
    user = get_user(message.chat.id)
    bot.send_message(
        message.chat.id,
        build_summary(user),
        parse_mode="Markdown",
        reply_markup=main_menu(),
    )


@bot.message_handler(commands=["clear"])
def cmd_clear(message: types.Message) -> None:
    uid = message.chat.id
    reset_user(uid)
    bot.send_message(uid, "🗑 Все данные очищены. Начнём заново!", reply_markup=main_menu())


# ── Кнопка «Отмена» ──────────────────────────────────────────────
@bot.message_handler(func=lambda m: (m.text or "").startswith("❌"))
def handle_cancel(message: types.Message) -> None:
    uid = message.chat.id
    user = get_user(uid)
    user["state"] = None
    user["_custom_name"] = None
    put_user(uid, user)
    bot.send_message(uid, "Отменено. Выберите пункт:", reply_markup=main_menu())


# ── Кнопка «Создать Excel» ───────────────────────────────────────
@bot.message_handler(func=lambda m: (m.text or "").startswith("✅"))
def handle_create_excel(message: types.Message) -> None:
    uid = message.chat.id
    user = get_user(uid)

    has_data = (
        any(user.get(k) for k in CATEGORIES)
        or bool(user.get("custom"))
    )
    if not has_data:
        bot.send_message(
            uid,
            "⚠️ Нет данных для создания файла.\n"
            "Нажмите на пункт КПЭ и введите выполненную работу.",
            reply_markup=main_menu(),
        )
        return

    # Показываем итог
    bot.send_message(uid, build_summary(user), parse_mode="Markdown")
    bot.send_message(uid, "⏳ Создаю Excel-файл…")

    try:
        path = generate_excel(uid)
        with open(path, "rb") as fh:
            bot.send_document(
                uid,
                fh,
                caption="✅ *Бланк КПЭ готов!*\nВсе данные внесены в шаблон.",
                parse_mode="Markdown",
            )
        os.remove(path)

        # Предлагаем очистить данные
        kb = types.InlineKeyboardMarkup()
        kb.row(
            types.InlineKeyboardButton("🗑 Очистить данные", callback_data="clear"),
            types.InlineKeyboardButton("📋 Оставить", callback_data="keep"),
        )
        bot.send_message(uid, "Очистить введённые данные?", reply_markup=kb)

    except Exception as exc:
        bot.send_message(
            uid,
            f"❌ Ошибка при создании файла:\n<code>{exc}</code>",
            parse_mode="HTML",
            reply_markup=main_menu(),
        )


@bot.callback_query_handler(func=lambda c: c.data in ("clear", "keep"))
def handle_after_excel(call: types.CallbackQuery) -> None:
    uid = call.message.chat.id
    bot.answer_callback_query(call.id)
    bot.delete_message(uid, call.message.message_id)
    if call.data == "clear":
        reset_user(uid)
        bot.send_message(uid, "🗑 Данные очищены. Готов к следующему периоду!", reply_markup=main_menu())
    else:
        bot.send_message(uid, "Данные сохранены. Можно продолжать добавлять записи.", reply_markup=main_menu())


# ── Кнопка «Добавить пункт» ──────────────────────────────────────
@bot.message_handler(func=lambda m: (m.text or "").startswith("➕"))
def handle_add_custom(message: types.Message) -> None:
    uid = message.chat.id
    user = get_user(uid)
    user["state"] = "wait_custom_name"
    put_user(uid, user)
    bot.send_message(
        uid,
        "Введите *название* нового пункта КПЭ\n"
        "_(например: «Обучение персонала»)_:",
        parse_mode="Markdown",
        reply_markup=cancel_menu(),
    )


# ── Универсальный обработчик текста ──────────────────────────────
@bot.message_handler(func=lambda m: True)
def handle_text(message: types.Message) -> None:
    uid = message.chat.id
    text = message.text or ""
    user = get_user(uid)
    state: str | None = user.get("state")

    # Нажата кнопка пункта 1–5
    cat = detect_category(text)
    if cat:
        user["state"] = f"entry_{cat}"
        put_user(uid, user)

        existing = user.get(cat, [])
        existing_block = ""
        if existing:
            existing_block = (
                "\n\n📌 *Уже добавлено:*\n"
                + "\n".join(f"  {cat}.{i}. {e}" for i, e in enumerate(existing, 1))
            )

        bot.send_message(
            uid,
            f"✍️ *Пункт {cat}: {CATEGORIES[cat]['name']}*{existing_block}\n\n"
            "Введите описание выполненной работы:",
            parse_mode="Markdown",
            reply_markup=cancel_menu(),
        )
        return

    # Ожидаем текст для пункта 1–5
    if state and state.startswith("entry_"):
        cat_id = state[6:]
        if cat_id in CATEGORIES:
            user[cat_id].append(text)
            user["state"] = None
            put_user(uid, user)
            count = len(user[cat_id])
            bot.send_message(
                uid,
                f"✅ Запись добавлена в пункт *{cat_id}*!\n"
                f"_«{text[:80]}{'…' if len(text) > 80 else ''}»_\n\n"
                f"Записей в пункте {cat_id}: *{count}*\n\n"
                "Выберите следующий пункт или нажмите *✅ Создать Excel*.",
                parse_mode="Markdown",
                reply_markup=main_menu(),
            )
        return

    # Ожидаем название нового пункта
    if state == "wait_custom_name":
        user["_custom_name"] = text
        user["state"] = "wait_custom_value"
        put_user(uid, user)
        bot.send_message(
            uid,
            f"Пункт: *{text}*\n\nТеперь введите описание выполненной работы:",
            parse_mode="Markdown",
            reply_markup=cancel_menu(),
        )
        return

    # Ожидаем описание нового пункта
    if state == "wait_custom_value":
        name = user.get("_custom_name") or "Без названия"
        user.setdefault("custom", []).append({"name": name, "value": text})
        user["_custom_name"] = None
        user["state"] = None
        put_user(uid, user)
        bot.send_message(
            uid,
            f"✅ Добавлен пункт *{name}*!",
            parse_mode="Markdown",
            reply_markup=main_menu(),
        )
        return

    # Неизвестное сообщение
    bot.send_message(
        uid,
        "Используйте кнопки меню 👇\n\n/status — текущие данные\n/clear — сбросить всё",
        reply_markup=main_menu(),
    )


# ──────────────────────────────────────────────────────────────────
# ЗАПУСК
# ──────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("🤖  KPI Bot запущен. Ctrl+C для остановки.")
    print(f"    Шаблон : {TEMPLATE_PATH}")
    print(f"    Данные : {DATA_PATH}")
    bot.infinity_polling(timeout=30, long_polling_timeout=20)
