# -*- coding: utf-8 -*-
"""
Скрипт: заполнение файла «Справочник» ценами из файла «Заказы».

Логика работы:
1. Через окна выбора указываем: файл «Справочник», файл «Заказы»
   и куда сохранить результат.
2. Читаем файл «Заказы» (заголовки в 3-м ряду).
3. Для каждой строки определяем город по названию дома.
4. Собираем словарь цен: (Номенклатура (оригинал) + Ед. изм.) -> {город: цена}.
   Если по одной номенклатуре и одному городу встречается несколько цен —
   берём МАКСИМАЛЬНУЮ (чтобы не занизить плановую стоимость).
5. Открываем файл «Справочник» (заголовки в 1-м ряду), ищем точное совпадение 
   наименования и единицы измерения.
   ВАЖНО: если в ячейке уже есть цена, скрипт сравнивает её с новой
   и записывает МАКСИМУМ. То есть при повторном запуске старые цены
   никогда не уменьшатся — они либо останутся, либо вырастут.
6. Сохраняем результат в выбранный файл.

Перед первым запуском установите библиотеки (один раз):
    pip install pandas openpyxl

tkinter (окна выбора) входит в стандартную установку Python,
отдельно его ставить не нужно.
"""

import os
import sys
import tkinter as tk                    # библиотека для окон
from tkinter import filedialog          # окна выбора файлов
from tkinter import messagebox          # окна с сообщениями
import pandas as pd
from openpyxl import load_workbook


# ============================================================
# 1. НАСТРОЙКИ: НАЗВАНИЯ СТОЛБЦОВ
# ============================================================

# Названия столбцов в файле «Заказы»
ORD_COL_NOM    = "Номенклатура (оригинал)"   # наименование позиции
ORD_COL_OBJECT = "Дом"                        # дом (по нему определяем город)
ORD_COL_UNIT   = "Ед. изм."                   # единица измерения
ORD_COL_PRICE  = "Фактическая цена за ед."    # цена

# Названия столбцов в файле «Справочник»
NOM_COL_NAME = "Наименование"     # наименование позиции
NOM_COL_UNIT = "Ед. изм."         # единица измерения

# В каком ряду находятся заголовки в файле «Справочник».
# Обычно это 1-й ряд. Если заголовки во 2-м ряду, поменяйте на 2.
HEADER_ROW = 1

# Столбцы городов в файле «Справочник», которые нужно заполнить.
# Ключ — внутреннее имя города, значение — точное название столбца.
CITY_COLUMNS = {
    "Рязань": "Рязань",
    "Курск":  "Курск",
    "Тула":   "Тула",
    "Самара": "Самара",
}

# Какие файлы показывать в окнах выбора.
# ВАЖНО: старый формат .xls не поддерживается, только .xlsx и .xlsm.
EXCEL_TYPES = [("Файлы Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")]


# ============================================================
# 2. ОКНА ВЫБОРА ФАЙЛОВ
# ============================================================

# Создаём невидимое главное окно tkinter.
# Оно нужно только чтобы диалоги корректно работали,
# само окно мы сразу прячем.
root = tk.Tk()
root.withdraw()

# --- Окно 1. Выбираем файл «Справочник» (который будем заполнять) ---
NOMEN_FILE = filedialog.askopenfilename(
    title="Шаг 1 из 3. Выберите файл СПРАВОЧНИК (его будем заполнять)",
    filetypes=EXCEL_TYPES,
)

# Если нажали «Отмена» или закрыли окно — путь будет пустым.
# В этом случае спокойно выходим из скрипта.
if not NOMEN_FILE:
    print("Файл «Справочник» не выбран. Работа остановлена.")
    sys.exit()

# Папка выбранного файла — её предложим как стартовую для следующих окон,
# чтобы не искать заново.
start_folder = os.path.dirname(NOMEN_FILE)

# --- Окно 2. Выбираем файл «Заказы» (откуда берём цены) ---
ORDERS_FILE = filedialog.askopenfilename(
    title="Шаг 2 из 3. Выберите файл ЗАКАЗЫ (откуда берём цены)",
    initialdir=start_folder,        # открываем ту же папку
    filetypes=EXCEL_TYPES,
)

if not ORDERS_FILE:
    print("Файл «Заказы» не выбран. Работа остановлена.")
    sys.exit()

# --- Окно 3. Куда сохранить готовый файл ---
# Заранее подставляем имя: имя справочника + «_заполненный».
# Например: «Справочник 2026.xlsx» -> «Справочник 2026_заполненный.xlsx»
nomen_base = os.path.basename(NOMEN_FILE)               # имя файла без папки
nomen_name, nomen_ext = os.path.splitext(nomen_base)    # отдельно имя и расширение
default_result_name = nomen_name + "_заполненный" + (nomen_ext or ".xlsx")

RESULT_FILE = filedialog.asksaveasfilename(
    title="Шаг 3 из 3. Куда сохранить ГОТОВЫЙ файл",
    initialdir=start_folder,
    initialfile=default_result_name,   # имя, которое подставится в поле
    defaultextension=".xlsx",          # добавит .xlsx, если забыли указать
    filetypes=EXCEL_TYPES,
)

if not RESULT_FILE:
    print("Путь сохранения не выбран. Работа остановлена.")
    sys.exit()

# --- Защита от случайной порчи исходников ---
# Сравниваем полные пути. Если результат совпадает с одним из исходных
# файлов — останавливаемся, чтобы не перезаписать рабочие данные.
result_norm = os.path.normcase(os.path.abspath(RESULT_FILE))
nomen_norm  = os.path.normcase(os.path.abspath(NOMEN_FILE))
orders_norm = os.path.normcase(os.path.abspath(ORDERS_FILE))

if result_norm in (nomen_norm, orders_norm):
    text = ("Вы выбрали сохранение поверх исходного файла.\n"
            "Так делать нельзя — исходные данные будут потеряны.\n"
            "Запустите скрипт снова и укажите другое имя файла.")
    print(text)
    messagebox.showerror("Опасный выбор", text)
    sys.exit()

# Показываем в консоли, что именно выбрано (для проверки).
print("Справочник:", NOMEN_FILE)
print("Заказы:    ", ORDERS_FILE)
print("Результат: ", RESULT_FILE)
print("-" * 60)


# ============================================================
# 3. ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ============================================================

def to_number(value):
    """
    Аккуратно превращает значение в число.
    Нужно, потому что цена может быть числом, а может быть строкой
    вида '4 370 100,82' или '4 370 100.82'.
    Возвращает float или None, если превратить не удалось.
    """
    # Если уже число — просто возвращаем
    if isinstance(value, (int, float)):
        return float(value)

    # Если пусто — возвращаем None
    if value is None:
        return None

    # Превращаем в строку и чистим
    s = str(value).strip()
    s = s.replace(" ", "").replace("\xa0", "")  # убираем обычные и неразрывные пробелы
    s = s.replace(",", ".")                     # запятую меняем на точку

    try:
        return float(s)
    except ValueError:
        # Если не получилось превратить в число
        return None


def normalize_name(name):
    """
    Приводит наименование к виду, удобному для сравнения.
    Убирает лишние пробелы по краям и двойные пробелы внутри.
    Сам текст НЕ меняет (регистр оставляем как есть, раз нужно точное совпадение).
    """
    if not isinstance(name, str):
        return ""
    s = name.replace("\xa0", " ")       # неразрывный пробел -> обычный
    s = " ".join(s.split())             # убираем лишние пробелы
    return s


def normalize_unit(unit):
    """
    Приводит единицу измерения к единому виду ТОЛЬКО для сравнения.
    Например, 'м²' и 'м2' после этой функции станут одинаковыми.
    Сами данные в файле мы не меняем.
    """
    if unit is None:
        return ""
    s = str(unit).strip().lower()
    s = s.replace("\xa0", " ")
    s = s.replace("²", "2").replace("³", "3")  # м² -> м2, м³ -> м3
    s = " ".join(s.split())
    return s


def detect_city(house_name):
    """
    Определяет город по названию дома из файла «Заказы».
    Возвращает кортеж: (город, способ_определения).

    Логика:
    1. Сначала ищем прямое упоминание города в тексте (например, 'г. Курск').
    2. Потом ищем ключевые слова по известным домам (ЖК, застройщики).
    3. Если ничего не найдено — по умолчанию считаем Рязанью.
       Такие случаи записываются в лог для ручной проверки.
    """
    if not isinstance(house_name, str):
        return "Рязань", "по умолчанию"

    text = house_name.lower()

    # --- Шаг 1. Прямое упоминание города в тексте ---
    if "курск" in text:
        return "Курск", "прямое упоминание"
    if "тула" in text:
        return "Тула", "прямое упоминание"
    if "самар" in text:   # покрывает 'Самара', 'Самаре', 'Самарская'
        return "Самара", "прямое упоминание"
    if "рязан" in text:
        return "Рязань", "прямое упоминание"

    # --- Шаг 2. Ключевые слова по домам ---
    # Курск: ЖК «Чувства», Мармакс на Моковской
    kursk_keywords = ["чувства", "моковской"]
    # Тула: ЖК на Маргелова, ЖК на Болдина
    tula_keywords = ["маргелова", "болдина"]
    # Самара: объекты на Дзержинского, Луначарского, Партизанская, Толстого
    samara_keywords = ["дзержинского", "луначарского", "партизанская", "толстого"]

    for kw in kursk_keywords:
        if kw in text:
            return "Курск", "ключевое слово"
    for kw in tula_keywords:
        if kw in text:
            return "Тула", "ключевое слово"
    for kw in samara_keywords:
        if kw in text:
            return "Самара", "ключевое слово"

    # --- Шаг 3. Ничего не нашли — по умолчанию Рязань ---
    return "Рязань", "по умолчанию"


# ============================================================
# 4. ЧТЕНИЕ ФАЙЛА «ЗАКАЗЫ» И СБОР СЛОВАРЯ ЦЕН
# ============================================================

# Читаем файл «Заказы» целиком в таблицу (DataFrame).
# ВАЖНО: header=2 означает, что заголовки находятся в 3-м ряду 
# (нумерация рядов в pandas начинается с 0).
# Если файл занят другой программой или повреждён — покажем понятную ошибку.
try:
    orders = pd.read_excel(ORDERS_FILE, header=2)
except Exception as err:
    text = f"Не удалось прочитать файл «Заказы»:\n{err}"
    print(text)
    messagebox.showerror("Ошибка чтения", text)
    sys.exit()

# Проверяем, что в файле есть все нужные столбцы
required_cols = [ORD_COL_NOM, ORD_COL_OBJECT, ORD_COL_UNIT, ORD_COL_PRICE]
missing_cols = [c for c in required_cols if c not in orders.columns]
if missing_cols:
    text = f"В файле «Заказы» не найдены столбцы: {missing_cols}"
    print(text)
    messagebox.showerror("Нет нужных столбцов", text)
    sys.exit()

# --- Диагностика: считаем параметры файла заказов, чтобы в итоге
# --- увидеть, тот ли файл реально был обработан. Если файл другой,
# --- эти числа тоже будут другими.
orders_rows = len(orders)                       # сколько строк в файле заказов
# Сколько уникальных домов встречается в столбце «Дом» (пустые не считаем)
orders_houses = (
    orders[ORD_COL_OBJECT]
    .dropna()
    .astype(str)
    .str.strip()
    .replace("", pd.NA)
    .dropna()
    .nunique()
)
# Сколько уникальных наименований номенклатуры в заказах
orders_noms = (
    orders[ORD_COL_NOM]
    .dropna()
    .astype(str)
    .str.strip()
    .replace("", pd.NA)
    .dropna()
    .nunique()
)

# Выводим диагностику в консоль сразу после чтения
print(f"Файл заказов: {os.path.basename(ORDERS_FILE)}")
print(f"  строк: {orders_rows}, уникальных домов: {orders_houses}, "
      f"уникальных номенклатур: {orders_noms}")
print("-" * 60)

# Словарь цен.
# Ключ: (наименование, единица измерения)
# Значение: словарь {город: цена}
price_book = {}

# Списки для лога (чтобы потом проверить спорные случаи)
log_default_city = []   # дома, где город определили как «Рязань» по умолчанию
log_duplicates   = []   # случаи, когда по одной позиции нашлось несколько цен

# Проходим по каждой строке файла «Заказы»
for _, row in orders.iterrows():
    raw_name    = row[ORD_COL_NOM]
    house_name  = row[ORD_COL_OBJECT]
    raw_unit    = row[ORD_COL_UNIT]
    raw_price   = row[ORD_COL_PRICE]

    # Пропускаем строки, где нет наименования
    if pd.isna(raw_name):
        continue

    # Превращаем цену в число. Если не получилось — пропускаем строку.
    price = to_number(raw_price)
    if price is None:
        continue

    # Приводим наименование и единицу измерения к виду для сравнения
    name     = normalize_name(raw_name)
    unit_key = normalize_unit(raw_unit)

    # Определяем город и способ определения
    city, method = detect_city(house_name)

    # Если город определили «по умолчанию» — записываем в лог для проверки
    if method == "по умолчанию":
        log_default_city.append(f"{house_name} -> {city}")

    # Ключ для словаря
    key = (name, unit_key)

    # Создаём запись, если её ещё нет
    if key not in price_book:
        price_book[key] = {}

    # Если для этого города цена уже есть — выбираем МАКСИМАЛЬНУЮ.
    # Максимальная цена не даст занизить бюджет объекта.
    if city in price_book[key]:
        old_price = price_book[key][city]
        if price > old_price:
            log_duplicates.append(
                f"{name} | {city}: было {old_price}, стало {price} (взяли большую)"
            )
            price_book[key][city] = price
        else:
            log_duplicates.append(
                f"{name} | {city}: дубль цены {price}, оставили {old_price}"
            )
    else:
        # Первый раз встречаем эту пару (позиция + город)
        price_book[key][city] = price


# ============================================================
# 5. ЗАПОЛНЕНИЕ ФАЙЛА «СПРАВОЧНИК»
# ============================================================

# Открываем рабочую книгу Excel через openpyxl,
# чтобы точечно записывать значения в нужные ячейки
# и сохранить оформление файла.
try:
    wb = load_workbook(NOMEN_FILE)
except Exception as err:
    text = f"Не удалось открыть файл «Справочник»:\n{err}"
    print(text)
    messagebox.showerror("Ошибка чтения", text)
    sys.exit()

ws = wb.active   # берём активный лист

# --- Шаг 5.1. Ищем номера столбцов по заголовкам ---
# Собираем словарь: название столбца -> его номер (начиная с 1)
header = {}
for col_idx, cell in enumerate(ws[HEADER_ROW], start=1):
    if cell.value is not None:
        title = str(cell.value).strip()
        # Если название повторяется (например, «Источник», «Дата»),
        # словарь сохранит последний номер. Нам нужны только уникальные
        # столбцы: Наименование, Ед. изм. и столбцы городов.
        header[title] = col_idx

# Проверяем, что нашлись обязательные столбцы
for needed in [NOM_COL_NAME, NOM_COL_UNIT] + list(CITY_COLUMNS.values()):
    if needed not in header:
        text = f"В файле «Справочник» не найден столбец «{needed}»"
        print(text)
        messagebox.showerror("Нет нужного столбца", text)
        sys.exit()

col_name = header[NOM_COL_NAME]   # номер столбца с наименованием
col_unit = header[NOM_COL_UNIT]   # номер столбца с единицей измерения

# Номера столбцов для каждого города
city_col_idx = {city: header[title] for city, title in CITY_COLUMNS.items()}

# --- Шаг 5.2. Проходим по строкам «Справочника» и заполняем цены ---
# Счётчики: сколько ячеек заполнено с нуля, обновлено (цена выросла)
# и пропущено (старая цена больше новой — не трогаем).
filled_count  = {city: 0 for city in CITY_COLUMNS}
updated_count = {city: 0 for city in CITY_COLUMNS}
skipped_count = {city: 0 for city in CITY_COLUMNS}

not_found = []   # позиции, для которых нет цены в «Заказах»
log_downgrade = []  # лог: где новая цена оказалась меньше старой

# Идём по строкам, начиная со следующей после заголовка
for row_idx in range(HEADER_ROW + 1, ws.max_row + 1):
    name_cell = ws.cell(row=row_idx, column=col_name).value
    unit_cell = ws.cell(row=row_idx, column=col_unit).value

    # Пропускаем пустые строки
    if name_cell is None:
        continue

    # Приводим к тому же виду, что и в словаре цен
    name     = normalize_name(name_cell)
    unit_key = normalize_unit(unit_cell)

    key = (name, unit_key)

    # Если такая позиция есть в словаре цен — обрабатываем столбцы городов
    if key in price_book:
        for city, col_idx in city_col_idx.items():
            if city in price_book[key]:
                new_price = price_book[key][city]
                cell = ws.cell(row=row_idx, column=col_idx)
                old_value = cell.value

                # Превращаем старое значение в число.
                # Если там пусто или что-то нечисловое — old_price будет None.
                old_price = to_number(old_value)

                if old_price is None:
                    # Ячейка пустая или содержит не число — просто записываем.
                    cell.value = new_price
                    cell.number_format = "#,##0.00"
                    filled_count[city] += 1
                elif new_price > old_price:
                    # Новая цена БОЛЬШЕ старой — обновляем.
                    cell.value = new_price
                    cell.number_format = "#,##0.00"
                    updated_count[city] += 1
                else:
                    # Новая цена МЕНЬШЕ или равна старой — НЕ трогаем.
                    # Это и есть главное правило: цены не могут уменьшаться.
                    skipped_count[city] += 1
                    # Если строго меньше — записываем в лог для проверки.
                    if new_price < old_price:
                        log_downgrade.append(
                            f"{name} | {city}: в справочнике {old_price}, "
                            f"в заказах {new_price} — оставили старую"
                        )
    else:
        # Позиция не найдена в «Заказах» — запоминаем для статистики
        not_found.append(name)


# ============================================================
# 6. СОХРАНЕНИЕ РЕЗУЛЬТАТА И ВЫВОД СТАТИСТИКИ
# ============================================================

try:
    wb.save(RESULT_FILE)
except PermissionError:
    text = ("Не удалось сохранить файл.\n"
            "Скорее всего, он открыт в Excel. Закройте его и запустите скрипт снова.")
    print(text)
    messagebox.showerror("Файл занят", text)
    sys.exit()

# --- Выводим итог в консоль ---
print("=" * 60)
print("ГОТОВО. Результат сохранён в:")
print(RESULT_FILE)
print("=" * 60)

print("\nСтатистика по городам:")
for city in CITY_COLUMNS:
    print(f"  {city}:")
    print(f"    заполнено с нуля: {filled_count[city]}")
    print(f"    обновлено (цена выросла): {updated_count[city]}")
    print(f"    пропущено (старая цена больше): {skipped_count[city]}")

print(f"\nПозиций в «Справочнике» без найденной цены в «Заказах»: {len(not_found)}")

# Логи для ручной проверки
if log_default_city:
    print("\n--- ВНИМАНИЕ: город определён ПО УМОЛЧАНИЮ (Рязань). Проверьте: ---")
    for line in log_default_city:
        print("  " + line)

if log_duplicates:
    print("\n--- Дубли цен ВНУТРИ файла «Заказы» (взята МАКСИМАЛЬНАЯ): ---")
    for line in log_duplicates:
        print("  " + line)

if log_downgrade:
    print("\n--- Цены НЕ ОБНОВЛЕНЫ, потому что в справочнике уже было больше: ---")
    for line in log_downgrade:
        print("  " + line)

# --- Короткое окно с итогом. Теперь в нём видно, КАКИЕ ФАЙЛЫ реально
# --- были обработаны. Если вы дали другой файл заказов — имя и цифры
# --- в этом блоке изменятся. Это и есть главный способ проверить,
# --- что скрипт прочитал именно тот файл, который вы хотели.
summary_parts = []
for city in CITY_COLUMNS:
    summary_parts.append(
        f"{city}: +{filled_count[city]} новых, "
        f"↑{updated_count[city]} обновлено, "
        f"—{skipped_count[city]} пропущено"
    )
summary = (
    "Готово!\n\n"
    f"Справочник: {os.path.basename(NOMEN_FILE)}\n"
    f"Заказы:     {os.path.basename(ORDERS_FILE)}\n"
    f"  строк в заказах: {orders_rows}, "
    f"уникальных домов: {orders_houses}, "
    f"уникальных номенклатур: {orders_noms}\n\n"
    + "\n".join(summary_parts)
    + f"\n\nБез цены осталось позиций: {len(not_found)}"
    + f"\n\nФайл сохранён:\n{RESULT_FILE}"
)
messagebox.showinfo("Заполнение завершено", summary)
