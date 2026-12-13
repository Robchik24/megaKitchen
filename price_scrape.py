# -*- coding: utf-8 -*-
"""Lightweight price-only scraper.

Takes the product URL list from price_history.db and visits each product page
to read price/SKU/availability from the JSON-LD block — no photos, no
descriptions, no specification tables.
"""
import json
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
from requests.adapters import HTTPAdapter
from bs4 import BeautifulSoup

import full_scrape as fs  # reuse BASE, UA, sitemap/category discovery
import price_db
from local_runtime import Cancelled, check_cancelled, pause

WORKERS = 8
REQUEST_DELAY = 0.2

_thread_local = threading.local()
log_lock = threading.Lock()


def log(msg):
    line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    with log_lock:
        print(line, flush=True)


def get_session():
    if not hasattr(_thread_local, "session"):
        s = requests.Session()
        s.headers.update({"User-Agent": fs.UA})
        adapter = HTTPAdapter(pool_connections=WORKERS + 2, pool_maxsize=WORKERS + 2)
        s.mount("https://", adapter)
        s.mount("http://", adapter)
        _thread_local.session = s
    return _thread_local.session


GONE = object()  # sentinel: page is permanently absent (404), do not retry


def get(url):
    session = get_session()
    for attempt in range(4):
        check_cancelled()
        try:
            r = session.get(url, timeout=25)
            pause(REQUEST_DELAY)
            if r.status_code == 200:
                return r
            if r.status_code == 404:
                return GONE
            log(f"  [WARN] {url} -> HTTP {r.status_code}")
        except requests.RequestException as e:
            log(f"  [WARN] {url} -> {e}")
        pause(2 * (attempt + 1))
    return None


def refresh_catalog(progress=None):
    """Walk the site's category pages and add any newly found product URLs to the DB."""
    category_paths = fs.fetch_category_paths()
    found = set()
    for i, cat_path in enumerate(category_paths, start=1):
        check_cancelled()
        urls, _ = fs.collect_products_for_category(cat_path)
        found.update(urls)
        if progress:
            progress(i, len(category_paths), len(found))
    if not found:
        raise RuntimeError("В каталоге не найдены товары; проверьте доступность сайта")
    added, revived = price_db.add_products([{"url": u} for u in found])
    return added, revived, len(found)


def scrape_price(url):
    r = get(url)
    if r is None or r is GONE:
        return r
    soup = BeautifulSoup(r.text, "lxml")

    row = {"url": url, "sku": "", "name": "", "price": None, "currency": "", "availability": ""}

    h1 = soup.select_one("h1")
    if h1:
        row["name"] = h1.get_text(strip=True)

    for script in soup.select('script[type="application/ld+json"]'):
        try:
            payload = json.loads(script.string)
        except (TypeError, ValueError):
            continue
        if isinstance(payload, dict) and payload.get("@type") == "Product":
            row["sku"] = str(payload.get("sku") or "")
            offers = payload.get("offers") or {}
            price = offers.get("price")
            try:
                row["price"] = float(price) if price not in (None, "") else None
            except (TypeError, ValueError):
                row["price"] = None
            row["currency"] = offers.get("priceCurrency") or ""
            avail = offers.get("availability") or ""
            row["availability"] = avail.replace("https://schema.org/", "")
            break

    return row


def scrape_all_prices(urls, progress=None):
    """progress(done, total, eta_minutes) is called periodically if given."""
    urls = list(urls)
    total = len(urls)
    log(f"Мониторинг цен: товаров к проверке {total}")
    results = []
    gone = []
    start = time.time()
    with ThreadPoolExecutor(max_workers=WORKERS) as pool:
        futures = {pool.submit(scrape_price, url): url for url in urls}
        for i, fut in enumerate(as_completed(futures), start=1):
            check_cancelled()
            url = futures[fut]
            try:
                row = fut.result()
            except Cancelled:
                raise
            except Exception as e:
                log(f"  [ERROR] {url} -> {e}")
                row = None
            if row is GONE:
                gone.append(url)
            elif row and row["sku"] and row["price"] is not None:
                results.append(row)
            if i % 10 == 0 or i == total:
                elapsed = time.time() - start
                rate = i / elapsed if elapsed > 0 else 0
                eta = (total - i) / rate / 60 if rate > 0 else 0
                log(f"  прогресс: {i}/{total}, ~{eta:.1f} мин осталось")
                if progress:
                    progress(i, total, eta)
    if gone:
        price_db.mark_gone(gone)
        log(f"Помечено как удалённые (404): {len(gone)}")
    log(f"Готово. Успешно получены цены для {len(results)}/{total} товаров.")
    return results


def main(progress=None):
    urls = price_db.product_urls()
    log(f"Загружено {len(urls)} товаров из базы")
    return scrape_all_prices(urls, progress=progress)


if __name__ == "__main__":
    main()
