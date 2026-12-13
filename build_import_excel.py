# -*- coding: utf-8 -*-
import csv
import html
import os
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.cell import WriteOnlyCell
from local_runtime import DATA_DIR

ROOT = os.path.dirname(os.path.abspath(__file__))
CSV_DIR = str(DATA_DIR / "full" / "csv")
OUT_PATH = str(DATA_DIR / "imports" / "catalog_import.xlsx")

# Ordered list of the 101 requested characteristic columns, exactly as given.
TARGET_COLUMNS = [
    "Цена", "Производитель", "Страна производства", "Тип загрузки", "Тип установки",
    "Цвет", "Максимальная загрузка, кг", "Максимальная загрузка при сушке, кг",
    "Максимальная скорость отжима об./мин.", "Список программ", "Функция пара",
    "Защита от протечек", "Прямой привод", "Тип двигателя", "Подсветка барабана",
    "Возможность установки в колонну", "Направление открывания люка", "Дозагрузка белья",
    "Объем барабана, л", "Тип сушки", "Тип посудомоечной машины",
    "Вместимость комплектов посуды", "Корзина для столовых приборов", "Луч на полу",
    "Половинная загрузка", "Программы мойки", "Автооткрывание двери", "Вид",
    "Объем холодильной камеры, л", "Объем морозильной камеры, л",
    "Размораживание морозильной камеры", "Размораживание холодильной камеры",
    "Зона свежести", "Тип зоны свежести", "Тип открывания дверцы",
    "Режим «Суперзаморозка»", "Режим суперохлаждения", "Расположение морозильной камеры",
    "Количество камер", "Количество дверей", "Количество полок в холодильном отделении",
    "Количество ящиков морозильного отделения", "Тип компрессора", "Ледогенератор",
    "Диспенсер для воды", "Возможность перевешивания двери", "Вместимость, бутылок вина",
    "Общий объем винного шкафа, л", "Количество температурных зон",
    "Количество стекол дверцы", "Тип варочной поверхности", "Тип духового шкафа",
    "Количество конфорок", "Материал варочной поверхности", "Тип освещения",
    "Объем духового шкафа, л", "Очистка духовки", "Приготовление с паром", "СВЧ",
    "Термощуп", "Телескопические направляющие", "Уровней телескопических направляющих",
    "Режимы приготовления", "Гриль", "Диапазон температур нагрева, °С",
    "Максимальная мощность микроволн, Вт", "Объем камеры, л",
    "Максимальная производительность, м³/ч", "Интенсивный режим вытяжки",
    "Защита от детей", "Цвет панели управления", "Класс энергопотребления",
    "Годовое энергопотребление, кВт", "Дисплей", "Режим работы", "Тип управления",
    "Высота, см", "Ширина, см", "Глубина, см", "Premium класс", "Скидка",
    "Климатический класс", "Количество скоростей", "Пульт ДУ", "Серия Retro",
    "Встроенная вытяжка", "Тип крепления фасадов", "Объем контейнера для зерен, гр",
    "Используемый кофе", "Капучинатор", "Загрузка (стандартных комплектов)",
    "Рекомендуемая площадь помещения, кв.м", "Мощность, BTU",
    "Макс. наружная температура при охлаждении", "Мин. наружная температура при обогреве",
    "Мин. наружная температура при охлаждении", "Цвет внутреннего блока",
    "Макс. наружная температура при обогреве", "Ширина внутреннего блока, см",
    "Высота внутреннего блока, см", "Глубина внутреннего блока, см",
]

# target column name -> raw scraped characteristic key name (when different)
ALIASES = {
    "Цвет": "Основной цвет",
    "Количество ящиков морозильного отделения": "Количество ящиков морозильного отделения, шт",
    "Уровней телескопических направляющих": "Количество уровней телескопических направляющих",
    "Максимальная производительность, м³/ч": "Максимальная производительность, м3/ч",
    "Интенсивный режим вытяжки": "Интенсивный режим",
    "Макс. наружная температура при охлаждении": "Максимальная наружная температура при охлаждении",
    "Мин. наружная температура при обогреве": "Минимальная наружная температура при обогреве",
    "Мин. наружная температура при охлаждении": "Минимальная наружная температура при охлаждении",
    "Макс. наружная температура при обогреве": "Максимальная наружная температура при обогреве",
}
# these two are not spec-table keys; pulled from core fields instead
SPECIAL_FROM_CORE = {"Цена": "Цена", "Производитель": "Бренд"}
NO_DATA_YET = {"Скидка"}

# raw key -> target column (reverse index, excludes core-derived + no-data columns)
RAW_TO_TARGET = {}
for t in TARGET_COLUMNS:
    if t in SPECIAL_FROM_CORE or t in NO_DATA_YET:
        continue
    raw_key = ALIASES.get(t, t)
    RAW_TO_TARGET[raw_key] = t

CORE_COLUMNS = [
    "Раздел", "Категория", "Подкатегория", "URL", "Название",
    "Модель", "SKU", "Валюта", "Наличие",
    "Изображение", "Детальная", "Галерея",
    "Краткое описание (JSON-LD)", "Описание (полное)",
]

FINAL_HEADERS = CORE_COLUMNS + TARGET_COLUMNS + ["Доп. характеристики (HTML)"]


def parse_spec_lines(spec_text):
    """Return list of (raw_key, value) pairs from the stored 'Группа / Ключ: Значение' blob."""
    pairs = []
    for line in (spec_text or "").split("\n"):
        line = line.strip()
        if not line or ":" not in line:
            continue
        key, value = line.split(":", 1)
        key = key.strip()
        if " / " in key:
            key = key.split(" / ", 1)[1].strip()
        pairs.append((key, value.strip()))
    return pairs


def build_extra_html(extra_pairs):
    blocks = []
    for key, value in extra_pairs:
        if not value:
            continue
        blocks.append(
            '<div class="hr">\n'
            f"    <p>{html.escape(key)}</p>\n"
            f"    <p>{html.escape(value)}</p>\n"
            "</div>"
        )
    return "\n".join(blocks)


def transform_row(row):
    images = [u.strip() for u in (row.get("Фото (URLs)") or "").split("\n") if u.strip()]
    main_image = images[0] if images else ""
    gallery = ";".join(images)

    out = {h: "" for h in FINAL_HEADERS}
    for c in CORE_COLUMNS:
        if c == "Изображение":
            out[c] = main_image
        elif c == "Детальная":
            out[c] = main_image
        elif c == "Галерея":
            out[c] = gallery
        else:
            out[c] = row.get(c, "")

    out["Цена"] = row.get("Цена", "")
    out["Производитель"] = row.get("Бренд", "")

    extra_pairs = []
    for raw_key, value in parse_spec_lines(row.get("Характеристики")):
        target = RAW_TO_TARGET.get(raw_key)
        if target:
            if out.get(target):
                out[target] = out[target] + "; " + value
            else:
                out[target] = value
        else:
            extra_pairs.append((raw_key, value))

    out["Доп. характеристики (HTML)"] = build_extra_html(extra_pairs)
    return out


def main():
    if not os.path.isdir(CSV_DIR) or not any(f.endswith(".csv") for f in os.listdir(CSV_DIR)):
        raise RuntimeError("Сначала запустите полный сбор карточек")
    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    wb = Workbook(write_only=True)

    for fname in sorted(os.listdir(CSV_DIR)):
        if not fname.endswith(".csv"):
            continue
        path = os.path.join(CSV_DIR, fname)
        section_title = None
        ws = None
        count = 0
        with open(path, encoding="utf-8-sig", newline="") as fh:
            reader = csv.DictReader(fh)
            for row in reader:
                if ws is None:
                    section_title = row.get("Раздел") or os.path.splitext(fname)[0]
                    ws = wb.create_sheet(title=section_title[:31])
                    header = [WriteOnlyCell(ws, value=h) for h in FINAL_HEADERS]
                    for cell in header:
                        cell.font = Font(bold=True)
                    ws.append(header)
                out = transform_row(row)
                ws.append([out.get(h, "") for h in FINAL_HEADERS])
                count += 1
        print(f"{fname}: {count} строк -> лист '{section_title}'")

    if not wb.sheetnames:
        ws = wb.create_sheet("Пусто")
        ws.append(FINAL_HEADERS)
    tmp_path = OUT_PATH + ".tmp.xlsx"
    wb.save(tmp_path)
    os.replace(tmp_path, OUT_PATH)
    print(f"\nГотово: {OUT_PATH}")


if __name__ == "__main__":
    main()
