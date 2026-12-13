# -*- coding: utf-8 -*-
import json
import os
import re
import time
import threading
import unicodedata
from urllib.parse import urljoin
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
from requests.adapters import HTTPAdapter
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.cell import WriteOnlyCell

from local_runtime import DATA_DIR, Cancelled, check_cancelled, pause

BASE = "https://mega-kuhnya.ru"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0 Safari/537.36")

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = str(DATA_DIR / "full")
PHOTO_DIR = os.path.join(OUT_DIR, "photos")
STATE_DIR = os.path.join(OUT_DIR, "state")
CSV_DIR = os.path.join(OUT_DIR, "csv")

PRODUCT_INDEX_PATH = os.path.join(STATE_DIR, "product_index.json")
CATEGORY_STATE_PATH = os.path.join(STATE_DIR, "category_state.json")
PROCESSED_PATH = os.path.join(STATE_DIR, "processed.txt")

SECTIONS = {
    "krupno-bitovaya-tekhnika": "Крупная бытовая техника",
    "vstraivaemaya-tehnika": "Встраиваемая техника",
    "klimaticheskoe-oborudovanie": "Климатическое оборудование",
}

WORKERS = 6
DOWNLOAD_PHOTOS = False
REQUEST_DELAY = 0.25  # small politeness delay per request, applied per-thread

_thread_local = threading.local()
log_lock = threading.Lock()
csv_locks = {name: threading.Lock() for name in SECTIONS.values()}
processed_lock = threading.Lock()
index_lock = threading.Lock()

CSV_HEADERS = [
    "Раздел", "Категория", "Подкатегория", "URL", "Название", "Бренд",
    "Модель", "SKU", "Цена", "Валюта", "Наличие",
    "Краткое описание (JSON-LD)", "Описание (полное)", "Характеристики",
    "Фото (URLs)", "Фото (локальные файлы)",
]


def log(msg):
    line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    with log_lock:
        print(line, flush=True)


def get_session():
    if not hasattr(_thread_local, "session"):
        s = requests.Session()
        s.headers.update({"User-Agent": UA})
        adapter = HTTPAdapter(pool_connections=WORKERS + 2, pool_maxsize=WORKERS + 2)
        s.mount("https://", adapter)
        s.mount("http://", adapter)
        _thread_local.session = s
    return _thread_local.session


def get(url, **kwargs):
    session = get_session()
    for attempt in range(4):
        check_cancelled()
        try:
            r = session.get(url, timeout=25, **kwargs)
            pause(REQUEST_DELAY)
            if r.status_code == 200:
                return r
            log(f"  [WARN] {url} -> HTTP {r.status_code}")
        except requests.RequestException as e:
            log(f"  [WARN] {url} -> {e}")
        pause(2 * (attempt + 1))
    return None


def slugify_filename(name):
    name = unicodedata.normalize("NFKD", name)
    name = re.sub(r"[^\w\-. ]", "", name, flags=re.UNICODE).strip()
    name = re.sub(r"\s+", "_", name)
    return name[:120] or "item"


def breadcrumb_trail(soup):
    items = []
    for li in soup.select('li[class*="breadcrumb__item"]'):
        direct = li.find(["a", "span"], recursive=False)
        if direct:
            text = direct.get_text(strip=True)
            if text:
                items.append(text)
    return items


# ---------- PHASE 1: category + product discovery ----------

def fetch_category_paths():
    r = get(f"{BASE}/sitemap/categories.xml")
    paths = []
    if r is None:
        raise RuntimeError("Не удалось загрузить список категорий с сайта")
    soup = BeautifulSoup(r.text, "xml")
    for loc in soup.find_all("loc"):
        url = loc.get_text(strip=True)
        rel = url.replace(f"{BASE}/catalog/", "").strip("/")
        if not rel:
            continue
        top = rel.split("/")[0]
        if top in SECTIONS:
            paths.append(rel)
    # sort deepest first so leaf categories claim products before parents
    paths.sort(key=lambda p: -p.count("/"))
    if not paths:
        raise RuntimeError("На сайте не найдены категории нужных разделов")
    return paths


def load_json(path, default):
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    return default


def save_json(path, data):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def collect_products_for_category(cat_rel_path):
    cat_url = f"{BASE}/catalog/{cat_rel_path}/"
    urls = []
    trail = None
    page = 1
    while True:
        check_cancelled()
        page_url = cat_url if page == 1 else f"{cat_url}?page={page}"
        r = get(page_url)
        if r is None:
            raise RuntimeError(f"Не удалось загрузить категорию: {page_url}")
        soup = BeautifulSoup(r.text, "lxml")
        if trail is None:
            trail = breadcrumb_trail(soup)
        links = soup.select('a[href*="/product/"]')
        page_urls = sorted({urljoin(BASE, a["href"]) for a in links})
        new_urls = [u for u in page_urls if u not in urls]
        if not new_urls and page > 1:
            break
        urls.extend(new_urls)
        text = soup.get_text()
        m = re.search(r"всего\s+(\d+)\s+страниц", text)
        total_pages = int(m.group(1)) if m else 1
        if page >= total_pages:
            break
        page += 1
    return urls, (trail or [])


def phase1_discover(progress=None, limit=0):
    os.makedirs(STATE_DIR, exist_ok=True)
    product_index = load_json(PRODUCT_INDEX_PATH, {})
    processed = load_processed() if limit else set()
    if limit and sum(u not in processed for u in product_index) >= limit:
        return product_index
    category_paths = fetch_category_paths()
    log(f"PHASE 1: категорий к обходу: {len(category_paths)}")

    cat_state = load_json(CATEGORY_STATE_PATH, {"done": []})
    done_set = set(cat_state["done"])

    for i, cat_path in enumerate(category_paths, start=1):
        check_cancelled()
        if cat_path in done_set:
            if progress:
                progress(i, len(category_paths), "Поиск товаров")
            continue
        urls, trail = collect_products_for_category(cat_path)
        section_slug = cat_path.split("/")[0]
        section_name = SECTIONS[section_slug]
        category_name = trail[1] if len(trail) >= 2 else section_name
        subcategory_name = trail[2] if len(trail) >= 3 else ""

        new_count = 0
        with index_lock:
            for u in urls:
                if u not in product_index:
                    product_index[u] = {
                        "section": section_name,
                        "category": category_name,
                        "subcategory": subcategory_name,
                        "category_path": cat_path,
                    }
                    new_count += 1
            done_set.add(cat_path)
            cat_state["done"] = sorted(done_set)
            save_json(CATEGORY_STATE_PATH, cat_state)
            save_json(PRODUCT_INDEX_PATH, product_index)

        log(f"  [{i}/{len(category_paths)}] {cat_path} -> {len(urls)} товаров "
            f"({new_count} новых), всего уникальных: {len(product_index)}")
        if progress:
            progress(i, len(category_paths), "Поиск товаров")
        if limit and sum(u not in processed for u in product_index) >= limit:
            break

    log(f"PHASE 1 завершена. Уникальных товаров найдено: {len(product_index)}")
    return product_index


# ---------- PHASE 2: product detail scraping ----------

def csv_path_for(section_name):
    fname = slugify_filename(section_name) + ".csv"
    return os.path.join(CSV_DIR, fname)


def ensure_csv_headers():
    os.makedirs(CSV_DIR, exist_ok=True)
    for section_name in SECTIONS.values():
        path = csv_path_for(section_name)
        if not os.path.exists(path):
            import csv
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerow(CSV_HEADERS)


def append_csv_row(section_name, row):
    import csv
    path = csv_path_for(section_name)
    with csv_locks[section_name]:
        with open(path, "a", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerow([row.get(h, "") for h in CSV_HEADERS])


def load_processed():
    if os.path.exists(PROCESSED_PATH):
        with open(PROCESSED_PATH, "r", encoding="utf-8") as f:
            return set(line.strip() for line in f if line.strip())
    return set()


def mark_processed(url):
    with processed_lock:
        with open(PROCESSED_PATH, "a", encoding="utf-8") as f:
            f.write(url + "\n")


def parse_and_save_product(url, meta):
    r = get(url)
    if r is None:
        return False
    soup = BeautifulSoup(r.text, "lxml")

    section_name = meta["section"]
    category_name = meta["category"]
    subcategory_name = meta["subcategory"]

    data = {h: "" for h in CSV_HEADERS}
    data["Раздел"] = section_name
    data["Категория"] = category_name
    data["Подкатегория"] = subcategory_name
    data["URL"] = url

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

    if not data["SKU"]:
        log(f"  [WARN] Страница без SKU, пропускаем: {url}")
        return False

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
    data["Фото (URLs)"] = "\n".join(images)

    local_files = []
    if images and DOWNLOAD_PHOTOS:
        product_slug = slugify_filename(data["Название"] or url.rstrip("/").split("/")[-1])
        section_slug = slugify_filename(section_name)
        subcat_slug = slugify_filename(subcategory_name or category_name)
        folder = os.path.join(PHOTO_DIR, section_slug, subcat_slug, product_slug)
        os.makedirs(folder, exist_ok=True)
        for i, img_url in enumerate(images, start=1):
            ext = os.path.splitext(img_url.split("?")[0])[1] or ".jpg"
            fname = f"{i:02d}{ext}"
            fpath = os.path.join(folder, fname)
            if not os.path.exists(fpath):
                ir = get(img_url)
                if ir is not None:
                    with open(fpath, "wb") as f:
                        f.write(ir.content)
            if os.path.exists(fpath):
                local_files.append(os.path.relpath(fpath, OUT_DIR))
    data["Фото (локальные файлы)"] = "\n".join(local_files)

    append_csv_row(section_name, data)
    mark_processed(url)
    return True


def phase2_scrape(product_index, progress=None):
    ensure_csv_headers()
    processed = load_processed()
    todo = [(url, meta) for url, meta in product_index.items() if url not in processed]
    total = len(product_index)
    log(f"PHASE 2: всего товаров {total}, уже обработано {len(processed)}, "
        f"осталось {len(todo)}")

    done_count = len(processed)
    failed = 0
    start = time.time()
    with ThreadPoolExecutor(max_workers=WORKERS) as pool:
        futures = {pool.submit(parse_and_save_product, url, meta): url for url, meta in todo}
        for i, fut in enumerate(as_completed(futures), start=1):
            check_cancelled()
            url = futures[fut]
            try:
                ok = fut.result()
            except Cancelled:
                raise
            except Exception as e:
                log(f"  [ERROR] {url} -> {e}")
                ok = False
            if ok:
                done_count += 1
            else:
                failed += 1
            if progress:
                progress(i, len(todo), f"Сбор карточек · ошибок: {failed}")
            if i % 25 == 0 or i == len(todo):
                elapsed = time.time() - start
                rate = i / elapsed if elapsed > 0 else 0
                remaining = (len(todo) - i) / rate if rate > 0 else 0
                log(f"  прогресс: {done_count}/{total} "
                    f"(эта сессия {i}/{len(todo)}, ~{remaining/60:.1f} мин осталось)")
    log("PHASE 2 завершена.")
    return failed


def build_excel():
    import csv
    wb = Workbook(write_only=True)
    for section_name in SECTIONS.values():
        path = csv_path_for(section_name)
        ws = wb.create_sheet(title=section_name[:31])
        header = [WriteOnlyCell(ws, value=h) for h in CSV_HEADERS]
        for cell in header:
            cell.font = Font(bold=True)
        ws.append(header)
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8-sig", newline="") as f:
                reader = csv.reader(f)
                next(reader, None)
                for row in reader:
                    ws.append(row)
    out_path = os.path.join(OUT_DIR, "mega_kuhnya_full.xlsx")
    tmp_path = out_path + ".tmp.xlsx"
    wb.save(tmp_path)
    os.replace(tmp_path, out_path)
    log(f"  Excel обновлён: {out_path}")


def set_output_dir(path):
    global OUT_DIR, PHOTO_DIR, STATE_DIR, CSV_DIR
    global PRODUCT_INDEX_PATH, CATEGORY_STATE_PATH, PROCESSED_PATH
    OUT_DIR = str(path)
    PHOTO_DIR = os.path.join(OUT_DIR, "photos")
    STATE_DIR = os.path.join(OUT_DIR, "state")
    CSV_DIR = os.path.join(OUT_DIR, "csv")
    PRODUCT_INDEX_PATH = os.path.join(STATE_DIR, "product_index.json")
    CATEGORY_STATE_PATH = os.path.join(STATE_DIR, "category_state.json")
    PROCESSED_PATH = os.path.join(STATE_DIR, "processed.txt")


def main(limit=0, progress=None):
    os.makedirs(OUT_DIR, exist_ok=True)
    os.makedirs(STATE_DIR, exist_ok=True)
    log("=== Запуск полного сбора: 3 раздела mega-kuhnya.ru ===")
    product_index = phase1_discover(progress, limit)
    if not product_index:
        raise RuntimeError("Товары не найдены; проверьте доступность сайта")
    if limit:
        # Limit the work in this run, including when resuming an existing collection.
        processed = load_processed()
        product_index = dict(list((u, m) for u, m in product_index.items() if u not in processed)[:limit])
    failed = phase2_scrape(product_index, progress)
    build_excel()
    log("=== ГОТОВО ===")
    return failed


if __name__ == "__main__":
    main()
