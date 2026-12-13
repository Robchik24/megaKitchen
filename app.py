"""Local parser dashboard, using Python's standard-library HTTP server."""
import argparse
from collections import deque
from contextlib import redirect_stdout
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import logging
from logging.handlers import RotatingFileHandler
import mimetypes
import shutil
import threading
import time
from urllib.parse import quote, unquote, urlsplit
import webbrowser

import build_import_excel
import full_scrape
import import_builder
import pilot_scrape
import price_db
import price_scrape
from local_runtime import ROOT, DATA_DIR, Cancelled, cancel_event, check_cancelled

TITLES = {"refresh": "Обновление каталога", "prices": "Проверка цен",
          "full": "Полный сбор карточек", "pilot": "Пробный сбор",
          "export": "Подготовка Excel для импорта"}
STATE_PATH = DATA_DIR / "last_job.json"


def result_files():
    # Avoid scanning large photo and state directories on every status request.
    files = []
    for folder in ("reports", "imports", "full", "full/csv", "pilot", "pilot/csv"):
        directory = DATA_DIR / folder
        if not directory.exists():
            continue
        for path in directory.iterdir():
            if path.is_file() and path.suffix in {".csv", ".xlsx", ".log"} and ".tmp." not in path.name:
                stat = path.stat()
                relative = path.relative_to(DATA_DIR).as_posix()
                files.append({"name": relative, "size": stat.st_size, "modified": stat.st_mtime,
                              "url": "/download/" + quote(relative)})
    return sorted(files, key=lambda item: item["modified"], reverse=True)


class JobManager(logging.Handler):
    def __init__(self):
        super().__init__()
        self.lock_state = threading.RLock()
        self.lines = deque(maxlen=200)
        self.worker = None
        self.job = {"status": "idle", "title": "Готов к работе", "done": 0, "total": 0,
                    "stage": "Выберите задачу", "started": None, "finished": None}
        if STATE_PATH.exists():
            try:
                self.job.update(json.loads(STATE_PATH.read_text(encoding="utf-8")))
                if self.job["status"] in {"running", "stopping"}:
                    self.job.update(status="cancelled", stage="Приложение было закрыто. Задачу можно запустить снова.")
            except (OSError, ValueError):
                pass

    def emit(self, record):
        with self.lock_state:
            self.lines.append(self.format(record))

    def progress(self, done, total, stage):
        with self.lock_state:
            if self.job["status"] != "stopping":
                self.job.update(done=done, total=total, stage=stage)

    def start(self, action, options):
        if not isinstance(action, str) or action not in TITLES:
            raise ValueError("Неизвестная задача")
        workers, limit = options.get("workers", 4), options.get("limit", 0)
        if type(workers) is not int or not 1 <= workers <= 8:
            raise ValueError("Число потоков должно быть от 1 до 8")
        if type(limit) is not int or not 0 <= limit <= 100000:
            raise ValueError("Лимит должен быть целым числом от 0 до 100000")
        for name in ("photos", "new_import"):
            if name in options and type(options[name]) is not bool:
                raise ValueError("Неверное значение настройки")
        with self.lock_state:
            if self.worker and self.worker.is_alive():
                raise RuntimeError("Уже выполняется задача. Дождитесь завершения или остановите её.")
            cancel_event.clear()
            self.lines.clear()
            self.job = {"status": "running", "title": TITLES[action], "done": 0, "total": 0,
                        "stage": "Подготовка…", "started": time.time(), "finished": None}
            self.save()
            self.worker = threading.Thread(target=self.run, args=(action, options), daemon=True)
            self.worker.start()

    def save(self):
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        temp = STATE_PATH.with_suffix(".tmp")
        temp.write_text(json.dumps(self.job, ensure_ascii=False), encoding="utf-8")
        temp.replace(STATE_PATH)

    def stop(self):
        with self.lock_state:
            if self.worker and self.worker.is_alive():
                cancel_event.set()
                self.job.update(status="stopping", stage="Останавливаемся. Ожидаем текущие запросы к сайту…")

    def run(self, action, options):
        sink = LogStream()
        try:
            logging.info("Запуск: %s", TITLES[action])
            full_scrape.WORKERS = price_scrape.WORKERS = import_builder.WORKERS = options.get("workers", 4)
            full_scrape.DOWNLOAD_PHOTOS = options.get("photos", False)
            with redirect_stdout(sink):
                summary = self.execute(action, options)
            check_cancelled()
            with self.lock_state:
                self.job.update(status="done", stage=summary)
            logging.info(summary)
        except Cancelled:
            with self.lock_state:
                self.job.update(status="cancelled", stage="Остановлено. Сохранённые результаты доступны ниже.")
            logging.info("Задача остановлена")
        except Exception as error:
            with self.lock_state:
                self.job.update(status="error", stage=str(error))
            logging.exception("Ошибка выполнения")
        finally:
            sink.flush()
            with self.lock_state:
                self.job["finished"] = time.time()
                self.save()

    def execute(self, action, options):
        limit = options.get("limit", 0)
        if action == "refresh":
            added, revived, found = price_scrape.refresh_catalog(
                lambda done, total, found: self.progress(done, total, f"Обход категорий · найдено {found} товаров"))
            return f"Найдено {found} товаров. Добавлено: {added}, вернулось в продажу: {revived}."
        if action == "prices":
            urls = price_db.product_urls()
            if not urls:
                raise ValueError("Каталог пуст. Сначала обновите каталог.")
            if limit:
                urls = urls[:limit]
            scraped = price_scrape.scrape_all_prices(
                urls, lambda done, total, eta: self.progress(done, total, f"Проверка цен · осталось около {eta:.1f} мин"))
            check_cancelled()
            rows = price_db.rows_from_price_scrape(scraped)
            if not rows:
                raise RuntimeError("Не получено ни одной цены. Подробности в журнале.")
            # Separate snapshots allow comparisons between several runs on the same day.
            run_date = datetime.now().isoformat(timespec="microseconds")
            previous = price_db.previous_run_date(run_date)
            price_db.store_snapshot(rows, run_date)
            name = run_date.replace(":", "-")
            changes = price_db.diff_prices(run_date, previous) if previous else []
            fresh = price_db.new_products(run_date, previous) if previous else []
            price_db.write_changes_csv(changes, name)
            price_db.write_new_products_csv(fresh, name)
            import_summary = ""
            if fresh and options.get("new_import", False):
                self.progress(0, len(fresh), "Сбор карточек новых товаров")
                _, count = import_builder.build_for_new_products(
                    fresh, name, lambda done, total, eta, stats: self.progress(done, total, "Сбор карточек новых товаров"))
                import_summary = f" Карточек в импорте: {count} из {len(fresh)}."
            baseline = " Первый снимок сохранён." if not previous else f" Изменений: {len(changes)}, новых SKU: {len(fresh)}."
            return f"Получено цен: {len(rows)} из {len(urls)}.{baseline}{import_summary}"
        if action in {"full", "pilot"}:
            full_scrape.set_output_dir(DATA_DIR / "full")
            runner = pilot_scrape.main if action == "pilot" else full_scrape.main
            failed = runner(limit=limit or (10 if action == "pilot" else 0), progress=self.progress)
            return f"Сбор завершён. CSV и Excel доступны ниже. Не удалось собрать: {failed}."
        if action == "export":
            self.progress(0, 0, "Преобразование собранных CSV в формат импорта")
            build_import_excel.main()
            return "Excel для импорта готов. Скачайте imports/catalog_import.xlsx ниже."

    def snapshot(self):
        with self.lock_state:
            return {"job": dict(self.job), "logs": list(self.lines)}


class LogStream:
    def __init__(self):
        self.buffer = ""
        self.lock = threading.Lock()

    def write(self, text):
        with self.lock:
            self.buffer += text
            while "\n" in self.buffer:
                line, self.buffer = self.buffer.split("\n", 1)
                if line.strip():
                    logging.info(line)
        return len(text)

    def flush(self):
        with self.lock:
            if self.buffer.strip():
                logging.info(self.buffer)
            self.buffer = ""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *_):
        pass

    def local_request(self):
        if self.headers.get("Host") != f"127.0.0.1:{self.server.server_port}":
            self.send_error(403)
            return False
        return True

    def send_json(self, value, status=200):
        body = json.dumps(value, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if not self.local_request():
            return
        route = urlsplit(self.path).path
        if route == "/api/status":
            try:
                value = self.server.manager.snapshot()
                value.update(products=price_db.product_count(), files=result_files())
                self.send_json(value)
            except Exception as error:
                self.send_json({"error": str(error)}, 500)
            return
        assets = {"/": "index.html", "/app.js": "app.js", "/style.css": "style.css"}
        attachment = False
        if route in assets:
            path = ROOT / "web" / assets[route]
        elif route.startswith("/download/"):
            path = (DATA_DIR / unquote(route[len("/download/"):])).resolve()
            allowed = {item["name"] for item in result_files()}
            if not path.is_relative_to(DATA_DIR.resolve()) or path.relative_to(DATA_DIR.resolve()).as_posix() not in allowed:
                self.send_error(404)
                return
            attachment = True
        else:
            self.send_error(404)
            return
        try:
            with path.open("rb") as source:
                self.send_response(200)
                content_type = mimetypes.guess_type(str(path))[0] or "application/octet-stream"
                self.send_header("Content-Type", content_type + ("; charset=utf-8" if content_type.startswith("text/") else ""))
                self.send_header("Content-Length", str(path.stat().st_size))
                self.send_header("X-Content-Type-Options", "nosniff")
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Security-Policy", "default-src 'self'; base-uri 'none'; frame-ancestors 'none'")
                if attachment:
                    self.send_header("Content-Disposition", "attachment; filename*=UTF-8''" + quote(path.name))
                self.end_headers()
                shutil.copyfileobj(source, self.wfile)
        except (FileNotFoundError, IsADirectoryError):
            self.send_error(404)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def do_POST(self):
        if not self.local_request():
            return
        expected_origin = f"http://127.0.0.1:{self.server.server_port}"
        if self.headers.get("X-Local-Parser") != "1" or self.headers.get("Origin", expected_origin) != expected_origin:
            self.send_json({"error": "Запрос разрешён только из локального интерфейса"}, 403)
            return
        try:
            length = int(self.headers.get("Content-Length", "0"))
            if not 0 < length <= 4096:
                raise ValueError("Неверный размер запроса")
            payload = json.loads(self.rfile.read(length))
            if not isinstance(payload, dict):
                raise ValueError("Ожидается объект JSON")
            if self.path == "/api/start":
                self.server.manager.start(payload.get("action"), payload)
            elif self.path == "/api/stop":
                self.server.manager.stop()
            else:
                self.send_json({"error": "Неизвестный адрес"}, 404)
                return
            self.send_json({"ok": True})
        except (ValueError, TypeError) as error:
            self.send_json({"error": str(error)}, 400)
        except RuntimeError as error:
            self.send_json({"error": str(error)}, 409)


def make_server(port=8765):
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    server.manager = JobManager()
    return server


def main():
    parser = argparse.ArgumentParser(description="Локальный запуск парсеров mega-kuhnya.ru")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--no-browser", action="store_true")
    args = parser.parse_args()
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    server = make_server(args.port)
    file_log = RotatingFileHandler(DATA_DIR / "app.log", maxBytes=1024 * 1024, backupCount=2, encoding="utf-8")
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                        handlers=[file_log, server.manager])
    url = f"http://127.0.0.1:{server.server_port}"
    print(f"Local parser: {url}\nStop: Ctrl+C", flush=True)
    if not args.no_browser:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping…", flush=True)
    finally:
        server.manager.stop()
        if server.manager.worker:
            server.manager.worker.join()
        server.server_close()


if __name__ == "__main__":
    main()
