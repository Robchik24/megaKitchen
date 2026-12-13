# -*- coding: utf-8 -*-
"""SQLite storage: product catalog + price history."""
import csv
import os
import sqlite3
from datetime import datetime
from local_runtime import DATA_DIR

ROOT = os.path.dirname(os.path.abspath(__file__))
DB_PATH = str(DATA_DIR / "price_history.db")
CHANGES_DIR = str(DATA_DIR / "reports")

SCHEMA = """
CREATE TABLE IF NOT EXISTS products (
    url TEXT PRIMARY KEY,
    sku TEXT,
    name TEXT,
    added_at TEXT,
    gone_at TEXT
);
CREATE TABLE IF NOT EXISTS price_snapshots (
    sku TEXT NOT NULL,
    url TEXT NOT NULL,
    name TEXT,
    price REAL,
    currency TEXT,
    availability TEXT,
    run_date TEXT NOT NULL,
    PRIMARY KEY (sku, run_date)
);
CREATE INDEX IF NOT EXISTS idx_price_snapshots_sku ON price_snapshots(sku);
"""


def get_conn():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.executescript(SCHEMA)
    cols = {r[1] for r in conn.execute("PRAGMA table_info(products)")}
    if "gone_at" not in cols:
        conn.execute("ALTER TABLE products ADD COLUMN gone_at TEXT")
        conn.commit()
    return conn


# ---------- product catalog ----------

def add_products(items):
    """Insert new product urls; a url seen again clears its gone_at flag.

    Returns (added, revived).
    """
    now = datetime.now().isoformat(timespec="seconds")
    rows = [(i["url"], i.get("sku") or "", i.get("name") or "", now) for i in items]
    urls = [r[0] for r in rows]
    conn = get_conn()
    with conn:
        before = conn.execute("SELECT COUNT(*) FROM products").fetchone()[0]
        conn.executemany(
            "INSERT OR IGNORE INTO products (url, sku, name, added_at) VALUES (?, ?, ?, ?)",
            rows,
        )
        added = conn.execute("SELECT COUNT(*) FROM products").fetchone()[0] - before
        revived = 0
        for chunk_start in range(0, len(urls), 500):
            chunk = urls[chunk_start:chunk_start + 500]
            placeholders = ",".join("?" * len(chunk))
            cur = conn.execute(
                f"UPDATE products SET gone_at = NULL "
                f"WHERE gone_at IS NOT NULL AND url IN ({placeholders})",
                chunk,
            )
            revived += cur.rowcount
    conn.close()
    return added, revived


def product_urls():
    conn = get_conn()
    urls = [r[0] for r in conn.execute("SELECT url FROM products WHERE gone_at IS NULL")]
    conn.close()
    return urls


def product_count():
    conn = get_conn()
    n = conn.execute("SELECT COUNT(*) FROM products WHERE gone_at IS NULL").fetchone()[0]
    conn.close()
    return n


def mark_gone(urls):
    """Flag product URLs that returned 404 so later runs skip them."""
    if not urls:
        return 0
    now = datetime.now().isoformat(timespec="seconds")
    conn = get_conn()
    with conn:
        cur = conn.executemany(
            "UPDATE products SET gone_at = ? WHERE url = ? AND gone_at IS NULL",
            [(now, u) for u in urls],
        )
        n = cur.rowcount
    conn.close()
    return n


def import_products_from_xlsx(xlsx_path):
    """One-time migration: seed the catalog from the existing import workbook."""
    from openpyxl import load_workbook

    wb = load_workbook(xlsx_path, read_only=True)
    items = {}
    for ws in wb.worksheets:
        header = next(ws.iter_rows(max_row=1, values_only=True))
        cols = {name: idx for idx, name in enumerate(header) if name}
        if "URL" not in cols:
            continue
        for row in ws.iter_rows(min_row=2, values_only=True):
            url = row[cols["URL"]]
            if not url:
                continue
            url = str(url).strip()
            items[url] = {
                "url": url,
                "sku": str(row[cols["SKU"]] or "") if "SKU" in cols else "",
                "name": str(row[cols["Название"]] or "") if "Название" in cols else "",
            }
    wb.close()
    added, _ = add_products(items.values())
    return added


# ---------- price snapshots ----------

def rows_from_price_scrape(scraped_rows):
    rows = []
    for row in scraped_rows:
        # price 0 means "цена по запросу" on this site, not an actual price
        if not row.get("sku") or not row.get("url") or not row.get("price"):
            continue
        rows.append({
            "sku": row["sku"],
            "url": row["url"],
            "name": row.get("name", ""),
            "price": row["price"],
            "currency": row.get("currency", ""),
            "availability": row.get("availability", ""),
        })
    return rows


def store_snapshot(rows, run_date=None):
    run_date = run_date or datetime.now().strftime("%Y-%m-%d")
    conn = get_conn()
    with conn:
        conn.executemany(
            """INSERT OR REPLACE INTO price_snapshots
               (sku, url, name, price, currency, availability, run_date)
               VALUES (?, ?, ?, ?, ?, ?, ?)""",
            [(r["sku"], r["url"], r["name"], r["price"], r["currency"],
              r["availability"], run_date) for r in rows],
        )
    conn.close()
    return run_date


def previous_run_date(before_date):
    conn = get_conn()
    row = conn.execute(
        "SELECT DISTINCT run_date FROM price_snapshots WHERE run_date < ? ORDER BY run_date DESC LIMIT 1",
        (before_date,),
    ).fetchone()
    conn.close()
    return row[0] if row else None


def diff_prices(run_date, prev_date):
    conn = get_conn()
    cur = conn.execute(
        """
        SELECT cur.sku, cur.url, cur.name, prev.price AS old_price,
               cur.price AS new_price, cur.currency
        FROM price_snapshots cur
        JOIN price_snapshots prev
          ON cur.sku = prev.sku
          AND prev.run_date = (
              SELECT MAX(last.run_date) FROM price_snapshots last
              WHERE last.sku = cur.sku AND last.run_date <= ?
          )
        WHERE cur.run_date = ?
          AND cur.price IS NOT NULL
          AND prev.price IS NOT NULL
          AND cur.price != prev.price
        ORDER BY cur.name
        """,
        (prev_date, run_date),
    )
    changes = [dict(zip([c[0] for c in cur.description], row)) for row in cur.fetchall()]
    conn.close()
    return changes


def new_products(run_date, prev_date):
    """SKUs not previously seen, including when earlier runs were partial."""
    conn = get_conn()
    cur = conn.execute(
        """
        SELECT cur.sku, cur.url, cur.name, cur.price, cur.currency
        FROM price_snapshots cur
        WHERE cur.run_date = ?
          AND cur.sku NOT IN (SELECT sku FROM price_snapshots WHERE run_date <= ?)
        ORDER BY cur.name
        """,
        (run_date, prev_date),
    )
    rows = [dict(zip([c[0] for c in cur.description], row)) for row in cur.fetchall()]
    conn.close()
    return rows


def write_new_products_csv(rows, run_date):
    os.makedirs(CHANGES_DIR, exist_ok=True)
    path = os.path.join(CHANGES_DIR, f"new_products_{run_date}.csv")
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["SKU", "Название", "Цена", "Валюта", "URL"])
        for r in rows:
            writer.writerow([r["sku"], r["name"], f"{r['price']:.2f}", r["currency"], r["url"]])
    return path


def write_changes_csv(changes, run_date):
    os.makedirs(CHANGES_DIR, exist_ok=True)
    path = os.path.join(CHANGES_DIR, f"price_changes_{run_date}.csv")
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["SKU", "Название", "Старая цена", "Новая цена", "Разница", "Валюта", "URL"])
        for c in changes:
            writer.writerow([
                c["sku"], c["name"],
                f"{c['old_price']:.2f}", f"{c['new_price']:.2f}",
                f"{c['new_price'] - c['old_price']:+.2f}",
                c["currency"], c["url"],
            ])
    return path
