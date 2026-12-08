# -*- coding: utf-8 -*-
"""
Скрипт: заполнение файла «Справочник» ценами и датами из файла «Заказы».

Логика работы:
1. Открывается окно настроек, где выбираем файл «Справочник», файл «Заказы»,
   путь сохранения результата и принцип выбора цены.
2. Читаем файл «Заказы» (заголовки в 3-м ряду).
3. Для каждой строки определяем город по названию дома.
4. Собираем словарь цен и дат по выбранному принципу:
   • Максимальная — берём наибольшую цену по (позиция + город).
   • Минимальная — берём наименьшую цену.
   • Последняя (по дате) — берём цену с самой свежей датой.
5. Открываем файл «Справочник» (заголовки в 1-м ряду), ищем точное совпадение 
   наименования и единицы измерения.
   • В режимах «Максимальная» и «Минимальная» цена и дата всегда перезаписываются.
   • В режиме «Последняя» цена и дата перезаписываются только если дата в заказе
     свежее даты, уже стоящей в справочнике.
6. Сохраняем результат в выбранный файл.

Перед первым запуском установите библиотеки (один раз):
    pip install pandas openpyxl

tkinter (окна выбора) входит в стандартную установку Python,
отдельно его ставить не нужно.
"""

import sys
import os
from datetime import datetime

# ============================================================
# 0. ПРОВЕРКА БИБЛИОТЕК
# ============================================================

def check_dependencies():
    """
    Проверяет, что все нужные библиотеки установлены.
    Если нет — показывает понятное сообщение и останавливает скрипт.
    """
    missing = []
    
    try:
        import tkinter
    except ImportError:
        missing.append("tkinter (обычно идёт с Python)")
    
    try:
        import pandas
    except ImportError:
        missing.append("pandas")
    
    try:
        import openpyxl
    except ImportError:
        missing.append("openpyxl")
    
    if missing:
        error_msg = (
            "Не установлены необходимые библиотеки:\n\n"
            + "\n".join(f"  • {lib}" for lib in missing)
            + "\n\nОткройте командную строку (cmd) и выполните:\n"
            "  pip install pandas openpyxl\n\n"
            "После установки запустите скрипт снова."
        )
        print(error_msg)
        try:
            import tkinter as tk
            from tkinter import messagebox
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Не хватает библиотек", error_msg)
            root.destroy()
        except Exception:
            pass
        input("\nНажмите Enter для выхода...")
        sys.exit(1)

check_dependencies()

import tkinter as tk
from tkinter import filedialog
from tkinter import messagebox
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
ORD_COL_DATE   = "Дата заказа"                # дата заказа

# Названия столбцов в файле «Справочник»
NOM_COL_NAME = "Наименование"     # наименование позиции
NOM_COL_UNIT = "Ед. изм."         # единица измерения

# В каком ряду находятся заголовки в файле «Справочник».
HEADER_ROW = 1

# Столбцы городов в файле «Справочник», которые нужно заполнить ценами.
CITY_COLUMNS = {
    "Рязань": "Рязань",
    "Курск":  "Курск",
    "Тула":   "Тула",
    "Самара": "Самара",
}

# Столбцы дат в файле «Справочник», которые нужно заполнить датами.
DATE_COLUMNS = {
    "Рязань": "Дата_Р",
    "Курск":  "Дата_К",
    "Тула":   "Дата_Т",
    "Самара": "Дата_С",
}

# Какие файлы показывать в окнах выбора.
EXCEL_TYPES = [("Файлы Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")]

# Доступные режимы выбора цены.
PRICE_MODES = {
    "max":  "Максимальная",
    "min":  "Минимальная",
    "last": "Последняя (по дате)",
}


# ============================================================
# 2. ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ============================================================

def to_number(value):
    """
    Аккуратно превращает значение в число.
    Возвращает float или None, если превратить не удалось.
    """
    if isinstance(value, (int, float)):
        return float(value)
    if value is None:
        return None
    s = str(value).strip()
    s = s.replace(" ", "").replace("\xa0", "")
    s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def normalize_name(name):
    """
    Приводит наименование к виду, удобному для сравнения.
    Убирает лишние пробелы, неразрывные пробелы превращает в обычные.
    """
    if not isinstance(name, str):
        return ""
    s = name.replace("\xa0", " ")
    s = " ".join(s.split())
    return s


def normalize_unit(unit):
    """
    Приводит единицу измерения к единому виду ТОЛЬКО для сравнения.
    """
    if unit is None:
        return ""
    s = str(unit).strip().lower()
    s = s.replace("\xa0", " ")
    s = s.replace("²", "2").replace("³", "3")
    s = " ".join(s.split())
    return s


def detect_city(house_name):
    """
    Определяет город по названию дома из файла «Заказы».
    Возвращает кортеж: (город, способ_определения).
    """
    if not isinstance(house_name, str):
        return "Рязань", "по умолчанию"

    text = house_name.lower()

    if "курск" in text:
        return "Курск", "прямое упоминание"
    if "тула" in text:
        return "Тула", "прямое упоминание"
    if "самар" in text:
        return "Самара", "прямое упоминание"
    if "рязан" in text:
        return "Рязань", "прямое упоминание"

    kursk_keywords = ["чувства", "моковской"]
    tula_keywords = ["маргелова", "болдина"]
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

    return "Рязань", "по умолчанию"


def parse_date(value):
    """
    Превращает значение в datetime для сравнения.
    Возвращает None, если превратить не удалось.
    """
    if value is None:
        return None
    # pandas часто возвращает NaN как float
    if isinstance(value, float) and pd.isna(value):
        return None
    # Если уже datetime — возвращаем как есть
    if isinstance(value, datetime):
        return value
    # pandas Timestamp
    if hasattr(value, "to_pydatetime"):
        try:
            return value.to_pydatetime()
        except Exception:
            pass
    # Если строка — пробуем несколько форматов
    if isinstance(value, str):
        s = value.strip()
        if not s:
            return None
        for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%d.%m.%y"):
            try:
                return datetime.strptime(s, fmt)
            except ValueError:
                continue
    return None


def is_date_fresher(new_date, old_date):
    """
    Возвращает True, если new_date строго позже (свежее) old_date.
    Если old_date пустое/невалидное — считаем new_date свежее.
    Если new_date невалидное — считаем его не свежее.
    """
    new_dt = parse_date(new_date)
    old_dt = parse_date(old_date)
    if new_dt is None:
        return False
    if old_dt is None:
        return True
    return new_dt > old_dt


# ============================================================
# 3. ОСНОВНАЯ ЛОГИКА ОБРАБОТКИ
# ============================================================

def run_processing(nomen_file, orders_file, result_file, price_mode):
    """
    Основная логика обработки файлов.
    price_mode: 'max', 'min' или 'last'.
    Возвращает True при успехе, False при ошибке.
    """
    # --- Защита от случайной порчи исходников ---
    result_norm = os.path.normcase(os.path.abspath(result_file))
    nomen_norm = os.path.normcase(os.path.abspath(nomen_file))
    orders_norm = os.path.normcase(os.path.abspath(orders_file))

    if result_norm in (nomen_norm, orders_norm):
        text = ("Выбранный путь сохранения совпадает с исходным файлом.\n"
                "Так делать нельзя — исходные данные будут потеряны.\n"
                "Выберите другое имя или папку для сохранения.")
        print(text)
        messagebox.showerror("Опасный выбор", text)
        return False

    print("Справочник:", nomen_file)
    print("Заказы:    ", orders_file)
    print("Результат: ", result_file)
    print("Режим:     ", PRICE_MODES.get(price_mode, price_mode))
    print("-" * 60)

    # --- Чтение файла «Заказы» ---
    try:
        orders = pd.read_excel(orders_file, header=2)
    except Exception as err:
        text = f"Не удалось прочитать файл «Заказы»:\n{err}"
        print(text)
        messagebox.showerror("Ошибка чтения", text)
        return False

    required_cols = [ORD_COL_NOM, ORD_COL_OBJECT, ORD_COL_UNIT,
                     ORD_COL_PRICE, ORD_COL_DATE]
    missing_cols = [c for c in required_cols if c not in orders.columns]
    if missing_cols:
        text = f"В файле «Заказы» не найдены столбцы: {missing_cols}"
        print(text)
        messagebox.showerror("Нет нужных столбцов", text)
        return False

    # Диагностика
    orders_rows = len(orders)
    orders_houses = (
        orders[ORD_COL_OBJECT]
        .dropna().astype(str).str.strip()
        .replace("", pd.NA).dropna().nunique()
    )
    orders_noms = (
        orders[ORD_COL_NOM]
        .dropna().astype(str).str.strip()
        .replace("", pd.NA).dropna().nunique()
    )

    print(f"Файл заказов: {os.path.basename(orders_file)}")
    print(f"  строк: {orders_rows}, уникальных домов: {orders_houses}, "
          f"уникальных номенклатур: {orders_noms}")
    print("-" * 60)

    # --- Сбор словаря цен и дат по выбранному принципу ---
    price_book = {}  # key -> {city: цена}
    date_book = {}   # key -> {city: дата}

    log_default_city = []
    log_duplicates = []

    for _, row in orders.iterrows():
        raw_name    = row[ORD_COL_NOM]
        house_name  = row[ORD_COL_OBJECT]
        raw_unit    = row[ORD_COL_UNIT]
        raw_price   = row[ORD_COL_PRICE]
        raw_date    = row[ORD_COL_DATE]

        if pd.isna(raw_name):
            continue

        price = to_number(raw_price)
        if price is None:
            continue

        name     = normalize_name(raw_name)
        unit_key = normalize_unit(raw_unit)

        city, method = detect_city(house_name)

        if method == "по умолчанию":
            log_default_city.append(f"{house_name} -> {city}")

        key = (name, unit_key)

        if key not in price_book:
            price_book[key] = {}
            date_book[key] = {}

        if city in price_book[key]:
            old_price = price_book[key][city]
            old_date  = date_book[key][city]

            if price_mode == "max":
                if price > old_price:
                    log_duplicates.append(
                        f"{name} | {city}: было {old_price}, стало {price} (взяли большую)"
                    )
                    price_book[key][city] = price
                    date_book[key][city] = raw_date
                else:
                    log_duplicates.append(
                        f"{name} | {city}: дубль цены {price}, оставили {old_price}"
                    )
            elif price_mode == "min":
                if price < old_price:
                    log_duplicates.append(
                        f"{name} | {city}: было {old_price}, стало {price} (взяли меньшую)"
                    )
                    price_book[key][city] = price
                    date_book[key][city] = raw_date
                else:
                    log_duplicates.append(
                        f"{name} | {city}: дубль цены {price}, оставили {old_price}"
                    )
            elif price_mode == "last":
                if is_date_fresher(raw_date, old_date):
                    log_duplicates.append(
                        f"{name} | {city}: старая дата {old_date}, новая {raw_date} "
                        f"(взяли более свежую)"
                    )
                    price_book[key][city] = price
                    date_book[key][city] = raw_date
                else:
                    log_duplicates.append(
                        f"{name} | {city}: дата {raw_date} не свежее {old_date}, "
                        f"оставили старую"
                    )
        else:
            price_book[key][city] = price
            date_book[key][city] = raw_date

    # --- Открытие файла «Справочник» ---
    try:
        wb = load_workbook(nomen_file)
    except Exception as err:
        text = f"Не удалось открыть файл «Справочник»:\n{err}"
        print(text)
        messagebox.showerror("Ошибка чтения", text)
        return False

    ws = wb.active

    # --- Ищем номера столбцов по заголовкам ---
    header = {}
    for col_idx, cell in enumerate(ws[HEADER_ROW], start=1):
        if cell.value is not None:
            title = str(cell.value).strip()
            header[title] = col_idx

    needed_cols = [NOM_COL_NAME, NOM_COL_UNIT] \
                  + list(CITY_COLUMNS.values()) \
                  + list(DATE_COLUMNS.values())
    for needed in needed_cols:
        if needed not in header:
            text = f"В файле «Справочник» не найден столбец «{needed}»"
            print(text)
            messagebox.showerror("Нет нужного столбца", text)
            return False

    col_name = header[NOM_COL_NAME]
    col_unit = header[NOM_COL_UNIT]

    city_col_idx = {city: header[title] for city, title in CITY_COLUMNS.items()}
    date_col_idx = {city: header[title] for city, title in DATE_COLUMNS.items()}

    # --- Проходим по строкам «Справочника» и заполняем цены и даты ---
    filled_count  = {city: 0 for city in CITY_COLUMNS}
    updated_count = {city: 0 for city in CITY_COLUMNS}
    skipped_count = {city: 0 for city in CITY_COLUMNS}

    not_found = []
    log_downgrade = []

    for row_idx in range(HEADER_ROW + 1, ws.max_row + 1):
        name_cell = ws.cell(row=row_idx, column=col_name).value
        unit_cell = ws.cell(row=row_idx, column=col_unit).value

        if name_cell is None:
            continue

        name     = normalize_name(name_cell)
        unit_key = normalize_unit(unit_cell)

        key = (name, unit_key)

        if key in price_book:
            for city in CITY_COLUMNS:
                if city not in price_book[key]:
                    continue

                new_price = price_book[key][city]
                new_date  = date_book[key][city]

                price_cell = ws.cell(row=row_idx, column=city_col_idx[city])
                date_cell  = ws.cell(row=row_idx, column=date_col_idx[city])

                old_price = to_number(price_cell.value)

                if old_price is None:
                    # Ячейка пустая или не число — записываем цену и дату
                    price_cell.value = new_price
                    price_cell.number_format = "#,##0.00"
                    date_cell.value = new_date
                    filled_count[city] += 1
                else:
                    # В режимах max/min всегда перезаписываем
                    # (правило «цены не могут уменьшаться» убрано).
                    # В режиме last — только если дата свежее.
                    should_update = False
                    if price_mode in ("max", "min"):
                        should_update = True
                    elif price_mode == "last":
                        old_date_in_cell = date_cell.value
                        if is_date_fresher(new_date, old_date_in_cell):
                            should_update = True
                        else:
                            skipped_count[city] += 1

                    if should_update:
                        price_cell.value = new_price
                        price_cell.number_format = "#,##0.00"
                        date_cell.value = new_date
                        updated_count[city] += 1
                    else:
                        # Режим last: дата в справочнике свежее — не трогаем
                        if new_price < old_price:
                            log_downgrade.append(
                                f"{name} | {city}: в справочнике {old_price}, "
                                f"в заказах {new_price} — оставили старую цену и дату"
                            )
        else:
            not_found.append(name)

    # --- Сохранение ---
    try:
        wb.save(result_file)
    except PermissionError:
        text = ("Не удалось сохранить файл.\n"
                "Скорее всего, он открыт в Excel. Закройте его и запустите скрипт снова.")
        print(text)
        messagebox.showerror("Файл занят", text)
        return False

    # --- Вывод итога ---
    print("=" * 60)
    print("ГОТОВО. Результат сохранён в:")
    print(result_file)
    print("=" * 60)

    print("\nСтатистика по городам:")
    for city in CITY_COLUMNS:
        print(f"  {city}:")
        print(f"    заполнено с нуля: {filled_count[city]}")
        print(f"    обновлено: {updated_count[city]}")
        print(f"    пропущено: {skipped_count[city]}")

    print(f"\nПозиций в «Справочнике» без найденной цены в «Заказах»: {len(not_found)}")

    if log_default_city:
        print("\n--- ВНИМАНИЕ: город определён ПО УМОЛЧАНИЮ (Рязань). Проверьте: ---")
        for line in log_default_city:
            print("  " + line)

    if log_duplicates:
        mode_label = PRICE_MODES.get(price_mode, price_mode)
        print(f"\n--- Дубли цен ВНУТРИ файла «Заказы» (режим «{mode_label}»): ---")
        for line in log_duplicates:
            print("  " + line)

    if log_downgrade:
        print("\n--- Цены и даты НЕ ОБНОВЛЕНЫ (дата в справочнике свежее): ---")
        for line in log_downgrade:
            print("  " + line)

    summary_parts = []
    for city in CITY_COLUMNS:
        summary_parts.append(
            f"{city}: +{filled_count[city]} новых, "
            f"↑{updated_count[city]} обновлено, "
            f"—{skipped_count[city]} пропущено"
        )
    summary = (
        "Готово!\n\n"
        f"Справочник: {os.path.basename(nomen_file)}\n"
        f"Заказы:     {os.path.basename(orders_file)}\n"
        f"Режим:      {PRICE_MODES.get(price_mode, price_mode)}\n"
        f"  строк в заказах: {orders_rows}, "
        f"уникальных домов: {orders_houses}, "
        f"уникальных номенклатур: {orders_noms}\n\n"
        + "\n".join(summary_parts)
        + f"\n\nБез цены осталось позиций: {len(not_found)}"
        + f"\n\nФайл сохранён:\n{result_file}"
    )
    messagebox.showinfo("Заполнение завершено", summary)

    return True


# ============================================================
# 4. ОКНО НАСТРОЕК
# ============================================================

def create_settings_window():
    """
    Создаёт и показывает окно настроек с выбором файлов, пути сохранения
    и принципа выбора цены.
    """
    root = tk.Tk()
    root.title("Настройки скрипта")
    root.geometry("720x330")
    root.resizable(False, False)

    nomen_var = tk.StringVar()
    orders_var = tk.StringVar()
    result_var = tk.StringVar()
    price_mode_var = tk.StringVar(value="max")

    result_manual = False

    padx = 10
    pady = 6

    # --- Строка 1: Файл справочника ---
    tk.Label(root, text="Файл справочника:").grid(row=0, column=0, sticky="w", padx=padx, pady=pady)

    nomen_entry = tk.Entry(root, textvariable=nomen_var, width=62)
    nomen_entry.grid(row=0, column=1, padx=padx, pady=pady)

    def select_nomen():
        filepath = filedialog.askopenfilename(
            title="Выберите файл СПРАВОЧНИК",
            filetypes=EXCEL_TYPES,
        )
        if filepath:
            nomen_var.set(filepath)
            if not result_manual:
                nomen_base = os.path.basename(filepath)
                nomen_name, nomen_ext = os.path.splitext(nomen_base)
                default_result = os.path.join(
                    os.path.dirname(filepath),
                    nomen_name + "_заполненный" + (nomen_ext or ".xlsx")
                )
                result_var.set(default_result)

    tk.Button(root, text="Обзор...", command=select_nomen, width=10).grid(
        row=0, column=2, padx=padx, pady=pady
    )

    # --- Строка 2: Файл заказов ---
    tk.Label(root, text="Файл заказов:").grid(row=1, column=0, sticky="w", padx=padx, pady=pady)

    orders_entry = tk.Entry(root, textvariable=orders_var, width=62)
    orders_entry.grid(row=1, column=1, padx=padx, pady=pady)

    def select_orders():
        initial_dir = ""
        if nomen_var.get():
            initial_dir = os.path.dirname(nomen_var.get())

        filepath = filedialog.askopenfilename(
            title="Выберите файл ЗАКАЗЫ",
            initialdir=initial_dir if initial_dir else None,
            filetypes=EXCEL_TYPES,
        )
        if filepath:
            orders_var.set(filepath)

    tk.Button(root, text="Обзор...", command=select_orders, width=10).grid(
        row=1, column=2, padx=padx, pady=pady
    )

    # --- Строка 3: Путь сохранения ---
    tk.Label(root, text="Путь сохранения:").grid(row=2, column=0, sticky="w", padx=padx, pady=pady)

    result_entry = tk.Entry(root, textvariable=result_var, width=62)
    result_entry.grid(row=2, column=1, padx=padx, pady=pady)

    def select_result():
        initial_dir = ""
        if nomen_var.get():
            initial_dir = os.path.dirname(nomen_var.get())

        initial_file = ""
        if nomen_var.get():
            nomen_base = os.path.basename(nomen_var.get())
            nomen_name, nomen_ext = os.path.splitext(nomen_base)
            initial_file = nomen_name + "_заполненный" + (nomen_ext or ".xlsx")

        filepath = filedialog.asksaveasfilename(
            title="Куда сохранить ГОТОВЫЙ файл",
            initialdir=initial_dir if initial_dir else None,
            initialfile=initial_file if initial_file else None,
            defaultextension=".xlsx",
            filetypes=EXCEL_TYPES,
        )
        if filepath:
            result_var.set(filepath)
            nonlocal result_manual
            result_manual = True

    tk.Button(root, text="Обзор...", command=select_result, width=10).grid(
        row=2, column=2, padx=padx, pady=pady
    )

    # --- Строка 4: Принцип выбора цены ---
    tk.Label(root, text="Принцип выбора цены:").grid(row=3, column=0, sticky="nw", padx=padx, pady=pady)

    mode_frame = tk.Frame(root)
    mode_frame.grid(row=3, column=1, sticky="w", padx=padx, pady=pady)

    tk.Radiobutton(
        mode_frame,
        text="Максимальная — берём наибольшую цену по позиции и городу",
        variable=price_mode_var,
        value="max",
    ).pack(anchor="w")

    tk.Radiobutton(
        mode_frame,
        text="Минимальная — берём наименьшую цену по позиции и городу",
        variable=price_mode_var,
        value="min",
    ).pack(anchor="w")

    tk.Radiobutton(
        mode_frame,
        text="Последняя (по дате) — берём цену с самой свежей датой;\n"
             "              в справочнике обновляется только если дата свежее",
        variable=price_mode_var,
        value="last",
        justify="left",
    ).pack(anchor="w")

    # --- Строка 5: Кнопки ---
    button_frame = tk.Frame(root)
    button_frame.grid(row=4, column=0, columnspan=3, pady=15)

    run_btn = tk.Button(button_frame, text="Запустить", width=15)
    run_btn.pack(side="left", padx=5)

    tk.Button(button_frame, text="Отмена", width=15, command=root.destroy).pack(
        side="left", padx=5
    )

    def check_and_enable():
        if nomen_var.get() and orders_var.get() and result_var.get():
            run_btn.config(state="normal")
        else:
            run_btn.config(state="disabled")

    def on_result_change(*args):
        nonlocal result_manual
        result_manual = True
        check_and_enable()

    nomen_var.trace_add("write", lambda *args: check_and_enable())
    orders_var.trace_add("write", lambda *args: check_and_enable())
    result_var.trace_add("write", on_result_change)

    run_btn.config(state="disabled")

    def on_run():
        nomen_file = nomen_var.get()
        orders_file = orders_var.get()
        result_file = result_var.get()
        price_mode = price_mode_var.get()

        if not nomen_file or not orders_file or not result_file:
            messagebox.showwarning("Внимание", "Заполните все три поля!")
            return

        if not os.path.isfile(nomen_file):
            messagebox.showerror("Ошибка", f"Файл справочника не найден:\n{nomen_file}")
            return

        if not os.path.isfile(orders_file):
            messagebox.showerror("Ошибка", f"Файл заказов не найден:\n{orders_file}")
            return

        if price_mode not in PRICE_MODES:
            messagebox.showerror("Ошибка", f"Неизвестный режим выбора цены: {price_mode}")
            return

        root.withdraw()
        success = run_processing(nomen_file, orders_file, result_file, price_mode)

        if success:
            root.destroy()
        else:
            root.deiconify()

    run_btn.config(command=on_run)

    root.mainloop()


# ============================================================
# 5. ТОЧКА ВХОДА
# ============================================================

if __name__ == "__main__":
    try:
        create_settings_window()
    except Exception as err:
        error_text = f"Непредвиденная ошибка:\n\n{err}"
        print(error_text)
        try:
            err_root = tk.Tk()
            err_root.withdraw()
            messagebox.showerror("Ошибка", error_text)
            err_root.destroy()
        except Exception:
            pass
        input("\nНажмите Enter для выхода...")
        sys.exit(1)
