"""Offline integration checks; all generated data stays in a temporary directory."""
import csv
import http.client
import json
from pathlib import Path
import tempfile
import threading
import unittest
from unittest.mock import patch

from openpyxl import load_workbook

import app
import build_import_excel as bie
import full_scrape as fs
import import_builder
import local_runtime
import pilot_scrape
import price_db
import price_scrape

PRODUCT_URL = fs.BASE + "/product/test-fridge/"
CATEGORY = "krupno-bitovaya-tekhnika/holodilniki"
PRODUCT_HTML = """<h1>Тестовый холодильник</h1>
<li class="breadcrumb__item"><a>Главная</a></li>
<li class="breadcrumb__item"><a>Крупная бытовая техника</a></li>
<li class="breadcrumb__item"><a>Холодильники</a></li>
<li class="breadcrumb__item"><span>Тестовый холодильник</span></li>
<script type="application/ld+json">{"@type":"Product","sku":"TEST-1","model":"T1",
"brand":{"name":"Тест"},"image":"https://mega-kuhnya.ru/img.jpg",
"offers":{"price":"12000","priceCurrency":"RUB","availability":"https://schema.org/InStock"}}</script>
<div id="description-text">Описание холодильника</div>
<div id="tab-specification"><h3 class="heading">Основные</h3><div class="product-data">
<div class="product-data__item"><div class="product-data__item-div">Основной цвет</div>
<div class="product-data__item-div">Белый</div></div></div></div>"""


class Response:
    def __init__(self, text):
        self.text = text


class LocalAppTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.data = Path(self.temp.name)
        self.patches = [
            patch.object(app, "DATA_DIR", self.data),
            patch.object(app, "STATE_PATH", self.data / "last_job.json"),
            patch.object(fs, "DATA_DIR", self.data),
            patch.object(pilot_scrape, "DATA_DIR", self.data),
            patch.object(price_db, "DB_PATH", str(self.data / "prices.db")),
            patch.object(price_db, "CHANGES_DIR", str(self.data / "reports")),
            patch.object(import_builder, "IMPORTS_DIR", str(self.data / "imports")),
            patch.object(bie, "CSV_DIR", str(self.data / "full" / "csv")),
            patch.object(bie, "OUT_PATH", str(self.data / "imports" / "catalog_import.xlsx")),
        ]
        for item in self.patches:
            item.start()
        fs.set_output_dir(self.data / "full")
        fs.DOWNLOAD_PHOTOS = False
        local_runtime.cancel_event.clear()
        self.server = app.make_server(0)
        self.server_thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.server_thread.start()

    def tearDown(self):
        self.server.manager.stop()
        if self.server.manager.worker:
            self.server.manager.worker.join(timeout=5)
        self.server.shutdown()
        self.server.server_close()
        self.server_thread.join()
        local_runtime.cancel_event.clear()
        for item in reversed(self.patches):
            item.stop()
        fs.set_output_dir(local_runtime.DATA_DIR / "full")
        self.temp.cleanup()

    def request(self, method, path, payload=None, headers=None):
        connection = http.client.HTTPConnection("127.0.0.1", self.server.server_port, timeout=5)
        request_headers = {"Content-Type": "application/json", "X-Local-Parser": "1"}
        request_headers.update(headers or {})
        body = json.dumps(payload) if payload is not None else None
        connection.request(method, path, body=body, headers=request_headers)
        response = connection.getresponse()
        status, response_headers, content = response.status, dict(response.getheaders()), response.read()
        connection.close()
        return status, response_headers, content

    def run_job(self, action, **options):
        status, _, body = self.request("POST", "/api/start", {"action": action, **options})
        self.assertEqual(status, 200, body)
        self.server.manager.worker.join(timeout=10)
        self.assertFalse(self.server.manager.worker.is_alive())
        job = self.server.manager.snapshot()["job"]
        self.assertEqual(job["status"], "done", job)
        return job

    @staticmethod
    def fake_get(url, **_):
        if url.endswith("categories.xml"):
            return Response(f"<urlset><url><loc>{fs.BASE}/catalog/{CATEGORY}/</loc></url></urlset>")
        if "/catalog/" in url:
            return Response('<a href="/product/test-fridge/">Товар</a> всего 1 страниц')
        if url == PRODUCT_URL:
            return Response(PRODUCT_HTML)
        raise AssertionError(f"Unexpected network request: {url}")

    def test_complete_local_workflow_without_downloading_photos(self):
        with patch.object(fs, "get", side_effect=self.fake_get), patch.object(price_scrape, "get", side_effect=self.fake_get):
            self.run_job("refresh")
            self.assertEqual(price_db.product_count(), 1)
            self.assertEqual(price_db.product_urls(), [PRODUCT_URL])
            self.run_job("prices")
            self.run_job("full", limit=1)
            self.assertEqual(fs.load_processed(), {PRODUCT_URL})
            self.run_job("full", limit=1)  # resuming must not append duplicate rows
            with open(fs.csv_path_for(next(iter(fs.SECTIONS.values()))), encoding="utf-8-sig", newline="") as source:
                rows = list(csv.DictReader(source))
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["Фото (URLs)"], "https://mega-kuhnya.ru/img.jpg")
            self.assertEqual(rows[0]["Фото (локальные файлы)"], "")
            self.assertFalse((self.data / "full" / "photos").exists())
            self.run_job("export")
            workbook = load_workbook(bie.OUT_PATH, read_only=True)
            try:
                rows = list(workbook.worksheets[0].values)
                self.assertEqual(list(rows[0]), bie.FINAL_HEADERS)
                self.assertEqual(rows[1][rows[0].index("Цвет")], "Белый")
                self.assertEqual(rows[1][rows[0].index("SKU")], "TEST-1")
            finally:
                workbook.close()
            self.run_job("pilot", limit=1)
            self.assertTrue((self.data / "pilot" / "mega_kuhnya_full.xlsx").exists())
        status, _, body = self.request("GET", "/api/status")
        self.assertEqual(status, 200)
        files = json.loads(body)["files"]
        excel = next(item for item in files if item["name"] == "imports/catalog_import.xlsx")
        status, headers, body = self.request("GET", excel["url"])
        self.assertEqual(status, 200)
        self.assertTrue(body.startswith(b"PK"))
        self.assertIn("attachment", headers["Content-Disposition"])

    def test_partial_runs_compare_with_latest_known_price(self):
        def row(sku, price):
            return {"sku": sku, "url": PRODUCT_URL + sku, "name": sku,
                    "price": price, "currency": "RUB", "availability": "InStock"}
        price_db.store_snapshot([row("A", 100), row("B", 200)], "2026-12-13T10:00:00")
        price_db.store_snapshot([row("A", 110)], "2026-12-13T11:00:00")
        price_db.store_snapshot([row("A", 110), row("B", 220), row("C", 300)], "2026-12-13T12:00:00")
        previous = price_db.previous_run_date("2026-12-13T12:00:00")
        changes = price_db.diff_prices("2026-12-13T12:00:00", previous)
        self.assertEqual([(r["sku"], r["old_price"], r["new_price"]) for r in changes], [("B", 200, 220)])
        self.assertEqual([r["sku"] for r in price_db.new_products("2026-12-13T12:00:00", previous)], ["C"])

    def test_import_builder_preserves_template_and_normalizes_single_image(self):
        with patch.object(price_scrape, "get", return_value=Response(PRODUCT_HTML)):
            row = import_builder.parse_product_full(PRODUCT_URL)
        self.assertEqual(row["Фото (URLs)"], "https://mega-kuhnya.ru/img.jpg")
        path = import_builder.build_xlsx([row], "test")
        workbook = load_workbook(path, read_only=True)
        try:
            rows = list(workbook.worksheets[0].values)
            self.assertEqual(list(rows[0]), bie.FINAL_HEADERS)
            self.assertEqual(rows[1][rows[0].index("Изображение")], "https://mega-kuhnya.ru/img.jpg")
            self.assertEqual(rows[1][rows[0].index("Цвет")], "Белый")
        finally:
            workbook.close()

    def test_failed_product_page_remains_available_for_retry(self):
        (self.data / "full" / "state").mkdir(parents=True)
        fs.ensure_csv_headers()
        section = next(iter(fs.SECTIONS.values()))
        with patch.object(fs, "get", return_value=Response("<h1>Проверка браузера</h1>")):
            self.assertFalse(fs.parse_and_save_product(PRODUCT_URL, {
                "section": section, "category": "Холодильники", "subcategory": ""}))
        self.assertEqual(fs.load_processed(), set())
        with open(fs.csv_path_for(section), encoding="utf-8-sig", newline="") as source:
            self.assertEqual(len(list(csv.reader(source))), 1)

    def test_stop_and_reject_concurrent_job(self):
        started = threading.Event()
        def slow_job(*_):
            started.set()
            local_runtime.cancel_event.wait(5)
            local_runtime.check_cancelled()
        with patch.object(self.server.manager, "execute", side_effect=slow_job):
            status, _, _ = self.request("POST", "/api/start", {"action": "full"})
            self.assertEqual(status, 200)
            self.assertTrue(started.wait(2))
            status, _, _ = self.request("POST", "/api/start", {"action": "prices"})
            self.assertEqual(status, 409)
            status, _, _ = self.request("POST", "/api/stop", {})
            self.assertEqual(status, 200)
            self.server.manager.worker.join(timeout=3)
        self.assertEqual(self.server.manager.snapshot()["job"]["status"], "cancelled")

    def test_empty_failed_and_invalid_tasks_are_visible(self):
        status, _, _ = self.request("POST", "/api/start", {"action": "prices", "workers": 99})
        self.assertEqual(status, 400)
        with self.assertLogs(level="ERROR"):
            status, _, _ = self.request("POST", "/api/start", {"action": "prices"})
            self.assertEqual(status, 200)
            self.server.manager.worker.join(timeout=3)
        job = self.server.manager.snapshot()["job"]
        self.assertEqual(job["status"], "error")
        self.assertIn("Каталог пуст", job["stage"])
        self.assertTrue((self.data / "last_job.json").exists())
        self.assertEqual(app.JobManager().job["status"], "error")
        with patch.object(fs, "get", return_value=None):
            with self.assertRaises(RuntimeError):
                price_scrape.refresh_catalog()
        self.assertEqual(price_db.product_count(), 0)

    def test_http_assets_and_local_access_boundaries(self):
        for route in ("/", "/style.css", "/app.js"):
            status, headers, body = self.request("GET", route)
            self.assertEqual(status, 200)
            self.assertGreater(len(body), 100)
            self.assertIn("Content-Security-Policy", headers)
        for route in ("/download/../app.py", "/download/%2e%2e/app.py", "/download/prices.db", "/.env"):
            self.assertEqual(self.request("GET", route)[0], 404)
        self.assertEqual(self.request("GET", "/api/status", headers={"Host": "evil.example"})[0], 403)
        self.assertEqual(self.request("POST", "/api/start", {"action": "refresh"}, {"Origin": "https://evil.example"})[0], 403)


if __name__ == "__main__":
    unittest.main()
