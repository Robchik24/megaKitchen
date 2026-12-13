# -*- coding: utf-8 -*-
"""Сбор полных данных по новым товарам и формирование файла импорта.

Берёт список новых товаров (SKU + URL), обходит их страницы полным разбором
(как full_scrape, но без скачивания фото) и складывает результат в xlsx
в том же формате, что build_import_excel.py — те же 101 характеристика,
те же служебные столбцы, та же логика «Доп. характеристики (HTML)».
"""
import json
import logging
import os
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.cell import WriteOnlyCell
from local_runtime import DATA_DIR, Cancelled, check_cancelled

import build_import_excel as bie
import full_scrape as fs
import price_scrape as ps

ROOT = os.path.dirname(os.path.abspath(__file__))
IMPORTS_DIR = str(DATA_DIR / "imports")

WORKERS = 8

log = logging.getLogger("parser.import")


def _dur(seconds):
    seconds = int(seconds)
    if seconds < 60:
        return f"{seconds} сек"
    if seconds < 3600:
        return f"{seconds // 60} мин {seconds % 60:02d} сек"
    return f"{seconds // 3600} ч {(seconds % 3600) // 60:02d} мин"

# Разделы сайта -> понятное имя (как в full_scrape)
SECTIONS = fs.SECTIONS


def parse_product_full(url):
    """Полный разбор страницы товара. Возвращает dict с ключами fs.CSV_HEADERS."""
    r = ps.get(url)
    if r is None or r is ps.GONE:
        return None
    soup = BeautifulSoup(r.text, "lxml")

    data = {h: "" for h in fs.CSV_HEADERS}
    data["URL"] = url

    # Раздел / Категория / Подкатегория из хлебных крошек.
    # Крошки выглядят как: Главная / <Раздел> / <Категория> / [Подкатегория] / <Товар>
    trail = fs.breadcrumb_trail(soup)
    parts = [t for t in trail if t.lower() not in ("главная", "каталог")]
    if parts:
        parts = parts[:-1]  # последний элемент — сам товар
    data["Раздел"] = parts[0] if len(parts) > 0 else ""
    data["Категория"] = parts[1] if len(parts) > 1 else ""
    data["Подкатегория"] = parts[2] if len(parts) > 2 else ""

    h1 = soup.select_one("h1")
    if h1:
        data["Название"] = h1.get_text(strip=True)

    images = []
    for script in soup.select('script[type="application/ld+json"]'):
        try:
            payload = json.loads(script.string)
        except (TypeError, ValueError):
            continue
        if isinstance(payload, dict) and payload.get("@type") == "Product":
            data["Бренд"] = (payload.get("brand") or {}).get("name") or ""
            data["Модель"] = payload.get("model") or ""
            data["SKU"] = payload.get("sku") or ""
            data["Краткое описание (JSON-LD)"] = payload.get("description") or ""
            images = payload.get("image") or []
            if isinstance(images, str):
                images = [images]
            offers = payload.get("offers") or {}
            data["Цена"] = offers.get("price") or ""
            data["Валюта"] = offers.get("priceCurrency") or ""
            avail = offers.get("availability") or ""
            data["Наличие"] = avail.replace("https://schema.org/", "")
            break

    desc_el = soup.select_one("#description-text")
    if desc_el:
        data["Описание (полное)"] = desc_el.get_text("\n", strip=True)

    spec_el = soup.select_one("#tab-specification")
    spec_lines = []
    if spec_el:
        for group in spec_el.select(".product-data"):
            heading = group.find_previous("h3", class_="heading")
            group_name = heading.get_text(strip=True) if heading else ""
            for item in group.select(".product-data__item"):
                divs = item.select(".product-data__item-div")
                if len(divs) >= 2:
                    key = divs[0].get_text(strip=True)
                    val = divs[1].get_text(strip=True)
                    prefix = f"{group_name} / " if group_name else ""
                    spec_lines.append(f"{prefix}{key}: {val}")
    data["Характеристики"] = "\n".join(spec_lines)

    # Фото — только ссылки, файлы не качаем
    data["Фото (URLs)"] = "\n".join(images)
    data["Фото (локальные файлы)"] = ""

    return data


def scrape_products(urls, progress=None):
    """Параллельно разбирает страницы. progress(done, total, eta_min, stats)."""
    urls = list(urls)
    total = len(urls)
    rows = []
    stats = {"собрано": 0, "без данных": 0, "ошибок": 0}
    start = time.time()
    log.info("Сборка импорта: %d товаров, %d потоков", total, WORKERS)

    with ThreadPoolExecutor(max_workers=WORKERS) as pool:
        futures = {pool.submit(parse_product_full, u): u for u in urls}
        for i, fut in enumerate(as_completed(futures), start=1):
            check_cancelled()
            url = futures[fut]
            failed = False
            try:
                row = fut.result()
            except Cancelled:
                raise
            except Exception as e:
                log.warning("не удалось разобрать %s: %s", url, e)
                stats["ошибок"] += 1
                row = None
                failed = True
            if row and row.get("SKU"):
                rows.append(row)
                stats["собрано"] += 1
            elif row is not None:
                log.warning("страница без SKU: %s", url)
                stats["без данных"] += 1
            elif not failed:
                stats["без данных"] += 1

            if i % 50 == 0 or i == total:
                elapsed = time.time() - start
                rate = i / elapsed if elapsed > 0 else 0
                eta = (total - i) / rate / 60 if rate > 0 else 0
                log.info("импорт: %d/%d · собрано %d · %.0f/мин · осталось ~%.1f мин",
                         i, total, stats["собрано"], rate * 60, eta)
                if progress:
                    progress(i, total, eta, dict(stats))

    log.info("Сборка импорта завершена: собрано %d из %d за %s",
             len(rows), total, _dur(time.time() - start))
    return rows


def build_xlsx(rows, run_date, out_path=None):
    """Формирует xlsx в формате импорта: листы по разделам, столбцы как в build_import_excel."""
    os.makedirs(IMPORTS_DIR, exist_ok=True)
    out_path = out_path or os.path.join(IMPORTS_DIR, f"import_new_{run_date}.xlsx")

    # группируем по разделу, как исходный импорт раскладывал по листам
    by_section = {}
    for row in rows:
        section = row.get("Раздел") or "Без раздела"
        by_section.setdefault(section, []).append(row)

    wb = Workbook(write_only=True)
    for section in sorted(by_section):
        ws = wb.create_sheet(title=section[:31])
        header = [WriteOnlyCell(ws, value=h) for h in bie.FINAL_HEADERS]
        for cell in header:
            cell.font = Font(bold=True)
        ws.append(header)
        for row in by_section[section]:
            out = bie.transform_row(row)
            ws.append([out.get(h, "") for h in bie.FINAL_HEADERS])

    if not wb.sheetnames:  # пустой результат — Workbook без листов не сохранится
        ws = wb.create_sheet(title="Пусто")
        ws.append(bie.FINAL_HEADERS)

    tmp_path = out_path + ".tmp.xlsx"
    wb.save(tmp_path)
    os.replace(tmp_path, out_path)
    log.info("Файл импорта записан: %s (%.1f МБ, листов %d: %s)",
             out_path, os.path.getsize(out_path) / 1024 / 1024,
             len(wb.sheetnames), ", ".join(f"{s} — {len(by_section.get(s, []))}"
                                          for s in wb.sheetnames))
    return out_path


def build_for_new_products(new_rows, run_date, progress=None):
    """Главная точка входа: из списка новых товаров делает файл импорта.

    new_rows — то, что вернул price_db.new_products(): dict с ключами sku/url/name.
    Возвращает (путь_к_xlsx, количество_собранных) или (None, 0), если нечего собирать.
    """
    urls = [r["url"] for r in new_rows if r.get("url")]
    if not urls:
        log.info("Сборка импорта: новых товаров нет")
        return None, 0
    rows = scrape_products(urls, progress=progress)
    if not rows:
        log.warning("Сборка импорта: ни по одному из %d товаров данные не получены", len(urls))
        return None, 0
    path = build_xlsx(rows, run_date)
    return path, len(rows)


if __name__ == "__main__":
    # Ручной запуск: собрать импорт по новым товарам последнего прогона
    import price_db
    from datetime import datetime

    today = datetime.now().strftime("%Y-%m-%d")
    prev = price_db.previous_run_date(today)
    if not prev:
        print("Нет предыдущего прогона для сравнения.")
    else:
        fresh = price_db.new_products(today, prev)
        print(f"Новых товаров: {len(fresh)}")
        path, n = build_for_new_products(fresh, today)
        print(f"Готово: {path} ({n} товаров)" if path else "Нечего собирать.")
