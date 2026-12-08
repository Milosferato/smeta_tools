# -*- coding: utf-8 -*-
"""
Скрипт: заполнение файла «Справочник» ценами из файла «Заказы».

Логика работы:
1. Открывается окно настроек, где выбираем файл «Справочник», файл «Заказы»
   и путь сохранения результата.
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

import sys
import os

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
        # Пытаемся показать окно с ошибкой, если tkinter доступен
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

# Запускаем проверку перед всем остальным
check_dependencies()

# Теперь импортируем всё остальное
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
# 2. ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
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


def run_processing(nomen_file, orders_file, result_file):
    """
    Основная логика обработки файлов.
    Вызывается после того, как пользователь выбрал оба файла и путь сохранения
    в окне настроек.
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

    # Показываем в консоли, что именно выбрано (для проверки).
    print("Справочник:", nomen_file)
    print("Заказы:    ", orders_file)
    print("Результат: ", result_file)
    print("-" * 60)

    # ============================================================
    # 3. ЧТЕНИЕ ФАЙЛА «ЗАКАЗЫ» И СБОР СЛОВАРЯ ЦЕН
    # ============================================================

    # Читаем файл «Заказы» целиком в таблицу (DataFrame).
    # ВАЖНО: header=2 означает, что заголовки находятся в 3-м ряду 
    # (нумерация рядов в pandas начинается с 0).
    # Если файл занят другой программой или повреждён — покажем понятную ошибку.
    try:
        orders = pd.read_excel(orders_file, header=2)
    except Exception as err:
        text = f"Не удалось прочитать файл «Заказы»:\n{err}"
        print(text)
        messagebox.showerror("Ошибка чтения", text)
        return False

    # Проверяем, что в файле есть все нужные столбцы
    required_cols = [ORD_COL_NOM, ORD_COL_OBJECT, ORD_COL_UNIT, ORD_COL_PRICE]
    missing_cols = [c for c in required_cols if c not in orders.columns]
    if missing_cols:
        text = f"В файле «Заказы» не найдены столбцы: {missing_cols}"
        print(text)
        messagebox.showerror("Нет нужных столбцов", text)
        return False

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
    print(f"Файл заказов: {os.path.basename(orders_file)}")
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
    # 4. ЗАПОЛНЕНИЕ ФАЙЛА «СПРАВОЧНИК»
    # ============================================================

    # Открываем рабочую книгу Excel через openpyxl,
    # чтобы точечно записывать значения в нужные ячейки
    # и сохранить оформление файла.
    try:
        wb = load_workbook(nomen_file)
    except Exception as err:
        text = f"Не удалось открыть файл «Справочник»:\n{err}"
        print(text)
        messagebox.showerror("Ошибка чтения", text)
        return False

    ws = wb.active   # берём активный лист

    # --- Шаг 4.1. Ищем номера столбцов по заголовкам ---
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
            return False

    col_name = header[NOM_COL_NAME]   # номер столбца с наименованием
    col_unit = header[NOM_COL_UNIT]   # номер столбца с единицей измерения

    # Номера столбцов для каждого города
    city_col_idx = {city: header[title] for city, title in CITY_COLUMNS.items()}

    # --- Шаг 4.2. Проходим по строкам «Справочника» и заполняем цены ---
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
    # 5. СОХРАНЕНИЕ РЕЗУЛЬТАТА И ВЫВОД СТАТИСТИКИ
    # ============================================================

    try:
        wb.save(result_file)
    except PermissionError:
        text = ("Не удалось сохранить файл.\n"
                "Скорее всего, он открыт в Excel. Закройте его и запустите скрипт снова.")
        print(text)
        messagebox.showerror("Файл занят", text)
        return False

    # --- Выводим итог в консоль ---
    print("=" * 60)
    print("ГОТОВО. Результат сохранён в:")
    print(result_file)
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
        f"Справочник: {os.path.basename(nomen_file)}\n"
        f"Заказы:     {os.path.basename(orders_file)}\n"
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
# 6. ОКНО НАСТРОЕК
# ============================================================

def create_settings_window():
    """
    Создаёт и показывает окно настроек с выбором файлов и пути сохранения.
    """
    # Создаём главное окно
    root = tk.Tk()
    root.title("Настройки скрипта")
    root.geometry("700x250")
    root.resizable(False, False)
    
    # Переменные для хранения путей к файлам
    nomen_var = tk.StringVar()
    orders_var = tk.StringVar()
    result_var = tk.StringVar()
    
    # Флаг: менял ли пользователь путь сохранения вручную.
    # Если нет — при изменении справочника путь обновится автоматически.
    result_manual = False
    
    # Отступы для элементов
    padx = 10
    pady = 8
    
    # --- Строка 1: Выбор файла справочника ---
    tk.Label(root, text="Файл справочника:").grid(row=0, column=0, sticky="w", padx=padx, pady=pady)
    
    nomen_entry = tk.Entry(root, textvariable=nomen_var, width=60)
    nomen_entry.grid(row=0, column=1, padx=padx, pady=pady)
    
    def select_nomen():
        """Открывает диалог выбора файла справочника."""
        filepath = filedialog.askopenfilename(
            title="Выберите файл СПРАВОЧНИК",
            filetypes=EXCEL_TYPES,
        )
        if filepath:
            nomen_var.set(filepath)
            # Если пользователь не менял путь сохранения вручную —
            # обновляем его автоматически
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
    
    # --- Строка 2: Выбор файла заказов ---
    tk.Label(root, text="Файл заказов:").grid(row=1, column=0, sticky="w", padx=padx, pady=pady)
    
    orders_entry = tk.Entry(root, textvariable=orders_var, width=60)
    orders_entry.grid(row=1, column=1, padx=padx, pady=pady)
    
    def select_orders():
        """Открывает диалог выбора файла заказов."""
        # Если справочник уже выбран, открываем диалог в его папке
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
    
    result_entry = tk.Entry(root, textvariable=result_var, width=60)
    result_entry.grid(row=2, column=1, padx=padx, pady=pady)
    
    def select_result():
        """Открывает диалог выбора пути сохранения."""
        # Если справочник уже выбран, открываем диалог в его папке
        initial_dir = ""
        if nomen_var.get():
            initial_dir = os.path.dirname(nomen_var.get())
        
        # Подставляем имя файла по умолчанию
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
            # Пользователь выбрал путь вручную — помечаем флаг
            result_manual = True
    
    tk.Button(root, text="Обзор...", command=select_result, width=10).grid(
        row=2, column=2, padx=padx, pady=pady
    )
    
    # --- Строка 4: Кнопки управления ---
    button_frame = tk.Frame(root)
    button_frame.grid(row=3, column=0, columnspan=3, pady=20)
    
    # Кнопка "Запустить" — изначально неактивна
    run_btn = tk.Button(button_frame, text="Запустить", width=15)
    run_btn.pack(side="left", padx=5)
    
    # Кнопка "Отмена"
    tk.Button(button_frame, text="Отмена", width=15, command=root.destroy).pack(
        side="left", padx=5
    )
    
    def check_and_enable():
        """Проверяет, выбраны ли все три поля, и активирует кнопку запуска."""
        if nomen_var.get() and orders_var.get() and result_var.get():
            run_btn.config(state="normal")
        else:
            run_btn.config(state="disabled")
    
    # Отслеживаем изменения в полях ввода
    nomen_var.trace_add("write", lambda *args: check_and_enable())
    orders_var.trace_add("write", lambda *args: check_and_enable())
    result_var.trace_add("write", lambda *args: (check_and_enable(), set_result_manual()))
    
    def set_result_manual():
        """Если пользователь вручную изменил путь сохранения — помечаем это."""
        nonlocal result_manual
        result_manual = True
    
    # Изначально кнопка неактивна
    run_btn.config(state="disabled")
    
    def on_run():
        """Обработчик кнопки запуска."""
        nomen_file = nomen_var.get()
        orders_file = orders_var.get()
        result_file = result_var.get()
        
        if not nomen_file or not orders_file or not result_file:
            messagebox.showwarning("Внимание", "Заполните все три поля!")
            return
        
        # Проверяем, что файлы существуют
        if not os.path.isfile(nomen_file):
            messagebox.showerror("Ошибка", f"Файл справочника не найден:\n{nomen_file}")
            return
        
        if not os.path.isfile(orders_file):
            messagebox.showerror("Ошибка", f"Файл заказов не найден:\n{orders_file}")
            return
        
        # Скрываем окно настроек
        root.withdraw()
        
        # Запускаем обработку
        success = run_processing(nomen_file, orders_file, result_file)
        
        # Если обработка завершилась успешно, закрываем окно настроек
        if success:
            root.destroy()
        else:
            # Если была ошибка, показываем окно снова
            root.deiconify()
    
    run_btn.config(command=on_run)
    
    # Запускаем главный цикл окна
    root.mainloop()


# ============================================================
# 7. ТОЧКА ВХОДА
# ============================================================

if __name__ == "__main__":
    try:
        create_settings_window()
    except Exception as err:
        # Если произошла непредвиденная ошибка — показываем её и не закрываемся
        error_text = f"Непредвиденная ошибка:\n\n{err}"
        print(error_text)
        try:
            # Пытаемся показать окно с ошибкой
            err_root = tk.Tk()
            err_root.withdraw()
            messagebox.showerror("Ошибка", error_text)
            err_root.destroy()
        except Exception:
            pass
        input("\nНажмите Enter для выхода...")
        sys.exit(1)
