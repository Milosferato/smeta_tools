# -*- coding: utf-8 -*-
"""
Заполнение цен в смете из справочника номенклатуры.
Совпадение ищется строго по трём полям: Обоснование + Наименование + ед. изм.
Цена берётся из столбца выбранного города, пишется в столбец G сметы.
Изменённые ячейки закрашиваются бледно-зелёным. Исходный файл не изменяется.
"""

import os
import re
import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ------------------------- НАСТРОЙКИ ПО УМОЛЧАНИЮ -------------------------

CITIES = ["Рязань", "Курск", "Тула", "Самара"]  # города из справочника
PRICE_COL = 7            # столбец G в смете (7 = G). Если структура сменится — менять здесь
HEADER_SCAN_ROWS = 40    # сколько первых строк просматривать в поисках заголовков
GREEN = PatternFill(fill_type="solid", start_color="FFC6EFCE", end_color="FFC6EFCE")


# ------------------------- НОРМАЛИЗАЦИЯ ТЕКСТА -------------------------
# Задача: чтобы "БП-00028820 " и "БП-00028820", "Труба ПВХ Ø80 мм" и "Труба пвх ø80 мм"
# считались одинаковыми. Никакого "похожего" поиска — только точное совпадение
# после чистки, чтобы не подставить чужую цену.

def clean_basic(value):
    """Превращает значение ячейки в строку и убирает мусор."""
    if value is None:
        return ""
    text = str(value)
    text = text.replace("\xa0", " ")          # неразрывный пробел из Excel
    text = text.replace("\u200b", "")         # невидимый пробел
    text = text.replace("\n", " ").replace("\r", " ").replace("\t", " ")
    text = text.replace("ё", "е").replace("Ё", "Е")
    for dash in ("–", "—", "−", "‒"):         # разные тире -> обычный дефис
        text = text.replace(dash, "-")
    for quote in ("«", "»", "“", "”", "„"):   # разные кавычки -> обычные
        text = text.replace(quote, '"')
    text = re.sub(r"\s+", " ", text)          # несколько пробелов -> один
    return text.strip()


def norm_code(value):
    """Обоснование (код номенклатуры): убираем все пробелы, верхний регистр."""
    text = clean_basic(value).upper()
    return re.sub(r"\s+", "", text)


def norm_name(value):
    """Наименование: нижний регистр, единые пробелы."""
    return clean_basic(value).lower()


def norm_unit(value):
    """Единица измерения: м³ -> м3, 'шт.' -> 'шт', убираем пробелы и точки."""
    text = clean_basic(value).lower()
    text = text.replace("³", "3").replace("²", "2")
    text = text.replace("x", "х")             # латинская x -> русская х
    text = re.sub(r"[\s\.]", "", text)
    return text


def compact_header(value):
    """Заголовок в 'скелет': только буквы и цифры. 'ед изм.' -> 'едизм'."""
    text = clean_basic(value).lower()
    return re.sub(r"[^0-9a-zа-я]", "", text)


def to_number(value):
    """Аккуратно превращает цену в число. Пустое/нечисловое -> None."""
    if value is None:
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    text = clean_basic(value).replace(" ", "").replace("₽", "").replace("руб", "")
    if not text:
        return None
    if "," in text and "." in text:           # 40,004.00 -> 40004.00
        text = text.replace(",", "")
    elif "," in text:
        if re.fullmatch(r"\d{1,3}(,\d{3})+", text):  # 40,004 -> 40004
            text = text.replace(",", "")
        else:
            text = text.replace(",", ".")     # 868,16 -> 868.16
    try:
        return float(text)
    except ValueError:
        return None


def to_date(value):
    """Дата цены: понимает и дату Excel, и текст '05.11.2026'."""
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    text = clean_basic(value)
    for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d"):
        try:
            return datetime.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


# ------------------------- ПОИСК СТРОКИ ЗАГОЛОВКОВ -------------------------

# какие "скелеты" заголовков считаем нужными полями
HEADER_ALIASES = {
    "code": {"обоснование", "код", "шифр", "номенклатурныйкод"},
    "name": {"наименование", "наименованиеработматериалов", "наименованиематериала"},
    "unit": {"едизм", "едизмерения", "единицаизмерения", "ед"},
}


def find_header(ws, need_city=None):
    """
    Ищет строку, где есть сразу все нужные заголовки.
    Возвращает (номер_строки, {'code': колонка, 'name': колонка, 'unit': колонка,
                              'city': колонка, 'date': колонка}) или (None, None).
    need_city — название города (для справочника) или None (для сметы).
    """
    max_row = min(ws.max_row, HEADER_SCAN_ROWS)
    max_col = min(ws.max_column, 60)

    for row in range(1, max_row + 1):
        found = {}
        date_cols = []
        for col in range(1, max_col + 1):
            key = compact_header(ws.cell(row, col).value)
            if not key:
                continue
            for field, variants in HEADER_ALIASES.items():
                if key in variants and field not in found:
                    found[field] = col
            if need_city and key == need_city.lower() and "city" not in found:
                found["city"] = col
            if key.startswith("дата"):
                date_cols.append(col)

        required = ["code", "name", "unit"] + (["city"] if need_city else [])
        if all(f in found for f in required):
            if need_city:
                # дата нужна справа от столбца города (Рязань | Источник_Р | Дата_Р)
                right_dates = [c for c in date_cols if c > found["city"]]
                found["date"] = min(right_dates) if right_dates else None
            return row, found
    return None, None


# ------------------------- ЧТЕНИЕ СПРАВОЧНИКА -------------------------

def load_prices(path, city):
    """
    Собирает цены: {(код, наименование, ед.изм.): [(цена, дата, лист, строка), ...]}
    Просматривает все листы книги, где нашлись нужные заголовки.
    """
    wb = load_workbook(path, data_only=True)   # data_only: берём значения, не формулы
    prices = {}
    sheets_used = []

    for ws in wb.worksheets:
        header_row, cols = find_header(ws, need_city=city)
        if header_row is None:
            continue
        sheets_used.append(ws.title)

        for row in range(header_row + 1, ws.max_row + 1):
            code = norm_code(ws.cell(row, cols["code"]).value)
            name = norm_name(ws.cell(row, cols["name"]).value)
            unit = norm_unit(ws.cell(row, cols["unit"]).value)
            if not code and not name:
                continue                      # пустая строка

            price = to_number(ws.cell(row, cols["city"]).value)
            date = to_date(ws.cell(row, cols["date"]).value) if cols.get("date") else None
            prices.setdefault((code, name, unit), []).append(
                (price, date, ws.title, row)
            )

    wb.close()
    return prices, sheets_used


def pick_price(records):
    """
    Выбирает цену из списка записей по одной позиции.
    Возвращает (цена, пояснение). Пояснение непустое = позиция проблемная.
    """
    filled = [r for r in records if r[0] is not None and r[0] > 0]
    if not filled:
        return None, "в справочнике нет цены по этому городу"

    unique_prices = {round(r[0], 4) for r in filled}
    if len(unique_prices) == 1:
        return filled[0][0], ""

    # несколько разных цен — берём самую свежую дату
    dated = [r for r in filled if r[1] is not None]
    if dated:
        newest = max(r[1] for r in dated)
        same_day = {round(r[0], 4) for r in dated if r[1] == newest}
        if len(same_day) == 1:
            value = next(r[0] for r in dated if r[1] == newest)
            return value, f"несколько цен, взята от {newest.strftime('%d.%m.%Y')}"
    return None, "разные цены без однозначной даты — цена НЕ подставлена"


# ------------------------- ОСНОВНАЯ ОБРАБОТКА -------------------------

def fill_estimate(smeta_path, dict_path, out_path, city, overwrite):
    prices, dict_sheets = load_prices(dict_path, city)
    if not prices:
        raise RuntimeError(
            f"В справочнике не найдены заголовки с городом «{city}». "
            "Проверьте файл и название столбца."
        )

    wb = load_workbook(smeta_path)            # формулы и оформление сохраняем
    filled_rows = 0
    skipped_filled = 0
    not_found_materials = []                  # материалы (литера м/п) без совпадения
    problems = []                             # неоднозначные цены и т.п.
    no_match_other = 0
    sheets_used = []

    for ws in wb.worksheets:
        header_row, cols = find_header(ws)
        if header_row is None:
            continue
        sheets_used.append(ws.title)

        for row in range(header_row + 1, ws.max_row + 1):
            code = norm_code(ws.cell(row, cols["code"]).value)
            name = norm_name(ws.cell(row, cols["name"]).value)
            unit = norm_unit(ws.cell(row, cols["unit"]).value)
            if not code or not name or name == "наименование":
                continue                      # пустые строки, разделы, повторы шапки

            # литера в столбце A: "м" — материал заказчика, "п" — материал подрядчика
            litera = clean_basic(ws.cell(row, 1).value).lower()
            is_material = litera in ("м", "п")

            records = prices.get((code, name, unit))
            if not records:
                if is_material:
                    not_found_materials.append(
                        f"  {ws.title}, строка {row}: {code} | "
                        f"{clean_basic(ws.cell(row, cols['name']).value)} | {unit}"
                    )
                else:
                    no_match_other += 1
                continue

            price, note = pick_price(records)
            if note:
                problems.append(
                    f"  {ws.title}, строка {row}: {code} | "
                    f"{clean_basic(ws.cell(row, cols['name']).value)} — {note}"
                )
            if price is None:
                continue

            cell = ws.cell(row, PRICE_COL)
            old = to_number(cell.value)
            if old is not None and not overwrite:
                skipped_filled += 1
                continue
            if old is not None and abs(old - price) < 0.0001:
                continue                      # цена уже та же — не трогаем

            cell.value = round(price, 2)
            cell.fill = GREEN                 # бледно-зелёная заливка
            if cell.number_format in (None, "General"):
                cell.number_format = "#,##0.00"
            filled_rows += 1

    if not sheets_used:
        wb.close()
        raise RuntimeError("В смете не найдена строка заголовков (Обоснование / Наименование / ед изм.).")

    wb.save(out_path)
    wb.close()

    # ------------------------- отчёт -------------------------
    lines = [
        f"Дата обработки: {datetime.datetime.now().strftime('%d.%m.%Y %H:%M')}",
        f"Смета: {smeta_path}",
        f"Справочник: {dict_path}",
        f"Город: {city}",
        f"Результат: {out_path}",
        f"Листы сметы: {', '.join(sheets_used)}",
        f"Листы справочника: {', '.join(dict_sheets)}",
        f"Режим перезаписи заполненных цен: {'да' if overwrite else 'нет'}",
        "",
        f"Заполнено (изменено) ячеек в столбце G: {filled_rows}",
        f"Пропущено (цена уже была, перезапись выключена): {skipped_filled}",
        f"Строк без совпадения (работы и прочее, это нормально): {no_match_other}",
        "",
        f"МАТЕРИАЛЫ БЕЗ СОВПАДЕНИЯ: {len(not_found_materials)}",
        *not_found_materials,
        "",
        f"ПРОБЛЕМНЫЕ ПОЗИЦИИ СПРАВОЧНИКА: {len(problems)}",
        *problems,
    ]
    report_path = os.path.splitext(out_path)[0] + "_отчёт.txt"
    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    summary = (
        f"Заполнено ячеек: {filled_rows}\n"
        f"Материалы без совпадения: {len(not_found_materials)}\n"
        f"Проблемные позиции справочника: {len(problems)}\n"
        f"Пропущено (уже заполнено): {skipped_filled}\n\n"
        f"Файл: {out_path}\nОтчёт: {report_path}"
    )
    return summary


# ------------------------- ОКНО «НАСТРОЙКИ» -------------------------

class SettingsWindow:
    def __init__(self, root):
        self.root = root
        root.title("Настройки")
        root.resizable(False, False)

        self.smeta = tk.StringVar()
        self.sprav = tk.StringVar()
        self.out = tk.StringVar()
        self.city = tk.StringVar(value=CITIES[0])
        self.overwrite = tk.BooleanVar(value=True)

        pad = {"padx": 8, "pady": 6}
        frm = ttk.Frame(root)
        frm.grid(row=0, column=0, sticky="nsew")

        # Файл сметы
        ttk.Label(frm, text="Файл Смета:").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.smeta, width=72).grid(row=0, column=1, **pad)
        ttk.Button(frm, text="Обзор…", command=self.pick_smeta).grid(row=0, column=2, **pad)

        # Файл справочника
        ttk.Label(frm, text="Файл Справочник:").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.sprav, width=72).grid(row=1, column=1, **pad)
        ttk.Button(frm, text="Обзор…", command=self.pick_sprav).grid(row=1, column=2, **pad)

        # Куда сохранить
        ttk.Label(frm, text="Сохранить как:").grid(row=2, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.out, width=72).grid(row=2, column=1, **pad)
        ttk.Button(frm, text="Обзор…", command=self.pick_out).grid(row=2, column=2, **pad)

        # Город
        ttk.Label(frm, text="Город:").grid(row=3, column=0, sticky="w", **pad)
        ttk.Combobox(frm, textvariable=self.city, values=CITIES,
                     state="readonly", width=20).grid(row=3, column=1, sticky="w", **pad)

        # Перезапись
        ttk.Checkbutton(
            frm,
            text="Обновлять цены, даже если ячейка G уже заполнена",
            variable=self.overwrite
        ).grid(row=4, column=1, sticky="w", **pad)

        # Кнопки
        btns = ttk.Frame(frm)
        btns.grid(row=5, column=1, sticky="e", **pad)
        ttk.Button(btns, text="Заполнить", command=self.run).pack(side="left", padx=4)
        ttk.Button(btns, text="Выход", command=root.destroy).pack(side="left", padx=4)

    def pick_smeta(self):
        path = filedialog.askopenfilename(
            title="Выберите файл сметы",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")]
        )
        if path:
            self.smeta.set(path)
            if not self.out.get():   # сразу предлагаем имя результата
                base, ext = os.path.splitext(path)
                self.out.set(f"{base}_цены{ext or '.xlsx'}")

    def pick_sprav(self):
        path = filedialog.askopenfilename(
            title="Выберите файл справочника",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")]
        )
        if path:
            self.sprav.set(path)

    def pick_out(self):
        path = filedialog.asksaveasfilename(
            title="Куда сохранить результат",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if path:
            self.out.set(path)

    def run(self):
        smeta, sprav, out = self.smeta.get().strip(), self.sprav.get().strip(), self.out.get().strip()

        if not smeta or not os.path.isfile(smeta):
            messagebox.showerror("Ошибка", "Не выбран файл сметы.")
            return
        if not sprav or not os.path.isfile(sprav):
            messagebox.showerror("Ошибка", "Не выбран файл справочника.")
            return
        if not out:
            messagebox.showerror("Ошибка", "Не указано, куда сохранить результат.")
            return
        if os.path.abspath(out) in (os.path.abspath(smeta), os.path.abspath(sprav)):
            messagebox.showerror("Ошибка", "Результат должен быть новым файлом, а не исходным.")
            return

        try:
            self.root.config(cursor="watch")
            self.root.update()
            summary = fill_estimate(smeta, sprav, out, self.city.get(), self.overwrite.get())
        except PermissionError:
            messagebox.showerror("Ошибка", "Файл занят. Закройте его в Excel и повторите.")
            return
        except Exception as exc:
            messagebox.showerror("Ошибка", str(exc))
            return
        finally:
            self.root.config(cursor="")
            self.root.update()

        messagebox.showinfo("Готово", summary)


if __name__ == "__main__":
    root = tk.Tk()
    SettingsWindow(root)
    root.mainloop()
