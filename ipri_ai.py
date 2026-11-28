"""Run IPRI AI on the loopback interface and open it in the default browser."""

import argparse
import base64
import binascii
import copy
import json
import os
import re
import secrets
import socket
import subprocess
import threading
import webbrowser
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path, PurePosixPath
from urllib.parse import quote, urlsplit

from analysis_engine import ACCEPTED, OPENAI_MODEL_LABEL, SourceIndex, check_document, extract_document
from evidence import report_statistics
from repositories import read_repository
from reports import make_pdf, make_png


ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "Звіти"
WEB = ROOT / "web"
BAZA = ROOT / "baza"
LIMIT = 150 * 1024 * 1024
FILE_LIMIT = 30 * 1024 * 1024
BUILTIN_FILE_LIMIT = 5000
BUILTIN_TOTAL_LIMIT = 1024 * 1024 * 1024
STATIC = {"/": ("index.html", "text/html; charset=utf-8"),
          "/style.css": ("style.css", "text/css; charset=utf-8"),
          "/app.js": ("app.js", "text/javascript; charset=utf-8")}


class Job:
    def __init__(self):
        self.id = secrets.token_hex(12)
        self.public = {"id": self.id, "state": "running", "stage": "Підготовка матеріалів",
                       "index": 0, "total": 0}
        self.files = {}
        self.stop = threading.Event()
        self.lock = threading.Lock()
        self.review_lock = threading.Lock()

    def update(self, **changes):
        with self.lock:
            self.public.update(changes)

    def snapshot(self):
        with self.lock:
            return dict(self.public)


def upload_entries(data):
    if not isinstance(data, list) or len(data) > 1200:
        raise ValueError("За один запуск можна додати до 1200 файлів у кожному списку.")
    for record in data:
        if not isinstance(record, dict) or not isinstance(record.get("name"), str):
            raise ValueError("Некоректний формат списку файлів.")
        name = record["name"].replace("\\", "/").strip()[:512]
        path = PurePosixPath(name)
        if path.suffix.lower() not in ACCEPTED or not path.name or path.name.startswith("~$"):
            continue
        try:
            raw = base64.b64decode(record.get("data", ""), validate=True)
        except (binascii.Error, TypeError, ValueError):
            yield name, None, "Пошкоджені дані файлу."
            continue
        if len(raw) > FILE_LIMIT:
            yield name, None, "Окремий файл перевищує 30 МіБ."
        else:
            yield name, raw, ""


def load_uploads(data, settings, job, stage):
    errors, documents = [], []
    for name, raw, issue in upload_entries(data):
        if job.stop.is_set():
            break
        job.update(stage=stage, current=name)
        if issue:
            errors.append((name, issue))
            continue
        try:
            document = extract_document(name, raw, settings["ocr"], settings)
        except (ValueError, OSError, ImportError) as error:
            message = str(error)
            errors.append((name, message if any("А" <= c <= "я" for c in message) else "Не вдалося відкрити або прочитати файл."))
        except Exception:
            errors.append((name, "Формат пошкоджено або текст недоступний."))
        else:
            documents.append(document)
    return documents, errors


def load_builtin_sources(settings, job):
    documents, errors, total_bytes, count = [], [], 0, 0
    if not BAZA.is_dir():
        return documents, [(str(BAZA), "Вбудовану папку база не знайдено.")]
    for current, directories, filenames in os.walk(BAZA, followlinks=False):
        directories[:] = [
            name for name in directories
            if not name.startswith(".") and not (Path(current) / name).is_symlink()
        ]
        for filename in filenames:
            path = Path(current) / filename
            if filename.startswith(("~$", ".")) or path.suffix.lower() not in ACCEPTED:
                continue
            count += 1
            if count > BUILTIN_FILE_LIMIT:
                errors.append((str(BAZA), f"База містить понад {BUILTIN_FILE_LIMIT} документів."))
                return documents, errors
            if job.stop.is_set():
                return documents, errors
            try:
                size = path.stat().st_size
                if size > FILE_LIMIT:
                    errors.append((path.relative_to(BAZA).as_posix(), "Файл перевищує 30 МіБ."))
                    continue
                total_bytes += size
                if total_bytes > BUILTIN_TOTAL_LIMIT:
                    errors.append((str(BAZA), "Розмір вбудованої бази перевищує 1 ГіБ."))
                    return documents, errors
                raw = path.read_bytes()
                job.update(stage="Індексування вбудованої бази",
                           current=path.relative_to(BAZA).as_posix())
                documents.append(extract_document(path.relative_to(BAZA).as_posix(), raw, settings["ocr"], settings))
            except (ValueError, OSError, ImportError) as error:
                message = str(error)
                errors.append((
                    path.relative_to(BAZA).as_posix(),
                    message if any("А" <= char <= "я" for char in message)
                    else "Не вдалося відкрити або прочитати файл."
                ))
            except Exception:
                errors.append((path.relative_to(BAZA).as_posix(),
                               "Формат пошкоджено або текст недоступний."))
    return documents, errors


def run_job(job, payload):
    results, errors, repositories = [], [], []
    settings = payload.pop("settings")
    try:
        manuscripts, failed = load_uploads(payload.pop("documents"), settings, job, "Читання рукописів")
        errors.extend(failed)
        library, failed = load_uploads(payload.pop("sources"), settings, job, "Індексування джерел")
        errors.extend((f"Джерело · {name}", problem) for name, problem in failed)
        templates, failed = load_uploads(payload.get("templates", []), settings, job, "Читання еталонних шаблонів")
        errors.extend((f"Шаблон · {name}", problem) for name, problem in failed)
        for document in templates:
            document.metadata["template"] = True
        if settings["built_in"]:
            builtin, failed = load_builtin_sources(settings, job)
            library.extend(builtin)
            errors.extend((f"Вбудована база · {name}", problem) for name, problem in failed)
        for repository in settings["repositories"]:
            if job.stop.is_set():
                break
            url = repository["url"]
            job.update(stage="Читання наукового репозитарію", current=url)
            imported, report = read_repository(
                url, repository["mode"], settings["repository_limit"], settings, job.stop,
                lambda number: job.update(current=f"{url} · запис {number}"),
            )
            repositories.append(report)
            library.extend(imported)
        for source in library:
            source.reference_source = True
        candidates = library + templates
        if settings["batch_peers"]:
            candidates += manuscripts
        unique_sources = {}
        for source in candidates:
            identity = source.name, source.digest, source.url, bool(source.metadata.get("template"))
            unique_sources.setdefault(identity, source)
        index = SourceIndex(unique_sources.values(), settings)
        cache = {}
        job.update(total=len(manuscripts))
        for number, doc in enumerate(manuscripts, 1):
            if job.stop.is_set():
                break
            job.update(index=number, current=doc.name, stage="Порівняння з локальною базою")
            try:
                results.append(check_document(
                    doc, index, settings, job.stop, lambda stage: job.update(stage=stage), cache,
                ))
            except Exception as error:
                print(f"IPRI AI: {type(error).__name__} during analysis", flush=True)
                errors.append((doc.name, "Не вдалося завершити перевірку цього файла."))

        cancelled = job.stop.is_set()
        job.update(stage="Створення звіту", current="")
        pdf_url, export_error = "", ""
        if results or errors:
            folder = OUTPUT / f"{datetime.now():%Y%m%d-%H%M%S}-{job.id[:6]}"
            folder.mkdir(parents=True)
            images = []
            try:
                for i, doc in enumerate(results, 1):
                    png = folder / f"{i:03d}-огляд.png"
                    make_png(doc, png)
                    handle = f"overview-{i}.png"
                    job.files[handle] = png
                    doc["image"] = f"/download/{job.id}/{handle}"
                    images.append(png)
                pdf = folder / "Звіт IPRI AI.pdf"
                temp = folder / "report.tmp"
                make_pdf(temp, results, errors, images, OPENAI_MODEL_LABEL, cancelled, repositories)
                temp.replace(pdf)
                job.files["report.pdf"] = pdf
                pdf_url = f"/download/{job.id}/report.pdf"
            except Exception as error:
                print(f"IPRI AI: {type(error).__name__} during export", flush=True)
                export_error = "Не вдалося створити PDF або всі зображення. Результати доступні на екрані."
                (folder / "report.tmp").unlink(missing_ok=True)
        job.update(state="cancelled" if cancelled else "done", stage="Перевірку завершено",
                   results=results, errors=errors, pdf=pdf_url, export_error=export_error,
                   model=OPENAI_MODEL_LABEL, folder=str(folder) if results or errors else "",
                   repositories=repositories, original_pdf=pdf_url)
    except Exception as error:
        print(f"IPRI AI: {type(error).__name__} during run", flush=True)
        job.update(state="failed", stage="Не вдалося завершити запуск",
                   problem="Перевірте, чи доступна папка програми для запису та чи коректні файли.")
    finally:
        settings["key"] = ""


def update_review(job, request):
    """Save one reviewer decision and regenerate the displayed export."""
    with job.review_lock:
        status = job.snapshot()
        number, action, target = request["document"], request["action"], request["target"]
        reason = request["reason"].strip()
        if status["state"] not in {"done", "cancelled"} or type(number) is not int or not 0 <= number < len(status["results"]):
            raise ValueError
        if action not in {"match", "source"} or not isinstance(target, str) or len(reason) > 250:
            raise ValueError
        results = list(status["results"])
        doc = copy.deepcopy(results[number])
        field = "id" if action == "match" else "source_key"
        if not any(match[field] == target for match in doc["matches"]):
            raise ValueError
        doc["review"].setdefault(action, {})
        if reason:
            doc["review"][action][target] = reason
        else:
            doc["review"][action].pop(target, None)
        for match in doc["matches"]:
            match["review_reason"] = (doc["review"].get("match", {}).get(match["id"])
                                      or doc["review"].get("source", {}).get(match["source_key"]) or "")
            match["excluded"] = match["review_reason"] or match["auto_excluded"]
        doc.update(report_statistics(doc["words"], doc["sections"], doc["matches"], doc["eligible"]))
        results[number] = doc

        version = secrets.token_hex(5)
        folder = Path(status["folder"])
        image_name = f"{number + 1:03d}-огляд-{version}.png"
        png = folder / image_name
        pdf = folder / f"Звіт IPRI AI · перегляд {version}.pdf"
        temp = folder / f"{version}.tmp"
        try:
            make_png(doc, png)
            images = [png if index == number else job.files.get(result.get("image", "").rsplit("/", 1)[-1])
                      for index, result in enumerate(results)]
            make_pdf(temp, results, status["errors"], images, status["model"],
                     status["state"] == "cancelled", status["repositories"])
            temp.replace(pdf)
        except Exception:
            temp.unlink(missing_ok=True)
            png.unlink(missing_ok=True)
            raise
        image_handle, pdf_handle = f"overview-{version}.png", f"report-{version}.pdf"
        job.files[image_handle] = png
        job.files[pdf_handle] = pdf
        doc["image"] = f"/download/{job.id}/{image_handle}"
        job.update(results=results, pdf=f"/download/{job.id}/{pdf_handle}", export_error="")
        return job.snapshot()


class IPRIServer(ThreadingHTTPServer):
    allow_reuse_address = False

    def server_bind(self):
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()

    def __init__(self, port):
        super().__init__(("127.0.0.1", port), Handler)
        self.origin = f"http://127.0.0.1:{self.server_port}"
        self.jobs = {}
        self.jobs_lock = threading.Lock()


class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass

    def local_request(self):
        return self.headers.get("Host") == self.server.origin.removeprefix("http://")

    def send_data(self, status, data, media_type, filename=None):
        self.send_response(status)
        self.send_header("Content-Type", media_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Content-Security-Policy",
                         "default-src 'self'; script-src 'self'; style-src 'self'; "
                         "connect-src 'self'; img-src 'self' data:; object-src 'none'; frame-ancestors 'none'; base-uri 'none'")
        if filename:
            self.send_header("Content-Disposition", "attachment; filename*=UTF-8''" + quote(filename))
        self.end_headers()
        try:
            self.wfile.write(data)
        except (ConnectionError, OSError):
            pass

    def send_json(self, status, payload):
        self.send_data(status, json.dumps(payload, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def do_GET(self):
        if not self.local_request():
            self.send_json(HTTPStatus.FORBIDDEN, {"problem": "Локальний доступ обмежено."})
            return
        path = urlsplit(self.path).path
        if path in STATIC:
            filename, mime = STATIC[path]
            self.send_data(200, (WEB / filename).read_bytes(), mime)
            return
        if path == "/api/config":
            builtin_count = sum(
                filename.lower().endswith((".docx", ".pdf")) and not filename.startswith(("~$", "."))
                for current, directories, filenames in os.walk(BAZA, followlinks=False)
                for filename in filenames
            ) if BAZA.is_dir() else 0
            self.send_json(200, {"model": OPENAI_MODEL_LABEL, "ai_scoring": "unclear_as_marked",
                                 "publication_lookup": True,
                                 "env_key": bool(os.getenv("OPENAI_API_KEY")),
                                 "builtin_count": builtin_count})
            return
        parts = path.strip("/").split("/")
        if len(parts) == 3 and parts[0] in {"api", "download"}:
            if parts[0] == "api" and parts[1] == "jobs":
                job = self.server.jobs.get(parts[2])
                if job:
                    self.send_json(200, job.snapshot())
                    return
            elif parts[0] == "download":
                job = self.server.jobs.get(parts[1])
                file = job.files.get(parts[2]) if job else None
                if file and file.is_file():
                    png = file.suffix == ".png"
                    inline = png and urlsplit(self.path).query == "inline=1"
                    self.send_data(200, file.read_bytes(), "image/png" if png else "application/pdf",
                                   None if inline else file.name)
                    return
        self.send_json(404, {"problem": "Ресурс не знайдено."})

    def do_POST(self):
        if not self.local_request() or self.headers.get("Origin") != self.server.origin:
            self.send_json(403, {"problem": "Локальний доступ обмежено."})
            return
        path = urlsplit(self.path).path
        review = re.fullmatch("/api/jobs/([0-9a-f]{24})/review", path)
        if review:
            job = self.server.jobs.get(review.group(1))
            if not job:
                self.send_json(404, {"problem": "Перевірку не знайдено."})
                return
            try:
                size = int(self.headers.get("Content-Length", "0"))
                if not 0 < size <= 8192:
                    raise ValueError
                result = update_review(job, json.loads(self.rfile.read(size)))
            except (ValueError, AttributeError, IndexError, KeyError, TypeError):
                self.send_json(400, {"problem": "Некоректні параметри перегляду."})
            except Exception:
                self.send_json(500, {"problem": "Не вдалося зберегти оновлений звіт."})
            else:
                self.send_json(200, result)
            return
        cancel = re.fullmatch("/api/jobs/([0-9a-f]{24})/cancel", path)
        if cancel:
            job = self.server.jobs.get(cancel.group(1))
            if job:
                job.stop.set()
                self.send_json(200, {"ok": True})
                return
        if path != "/api/jobs":
            self.send_json(404, {"problem": "Ресурс не знайдено."})
            return
        try:
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 < size <= LIMIT:
                self.send_json(413, {"problem": "Завеликий набір файлів. Спробуйте меншу папку або кілька запусків."})
                return
            data = json.loads(self.rfile.read(size))
            config = data["settings"]
            documents, sources, templates = data["documents"], data["sources"], data.get("templates", [])
            if not documents or not all(isinstance(items, list) for items in (documents, sources, templates)):
                raise ValueError
            if not isinstance(config, dict):
                raise ValueError
            key = config.get("key", "")
            if not isinstance(key, str) or len(key) > 1000 or not key.isascii() or any(c.isspace() for c in key):
                raise ValueError
            settings = {name: config.get(name) is True for name in
                        ("web", "style", "paraphrase", "ocr", "batch_peers", "built_in",
                         "symbols", "near", "semantic", "visuals", "recycling", "exclude_templates")}
            settings.update({name: config.get(name, True) is True
                             for name in ("citations", "exclude_quotes", "exclude_bibliography")})
            limits = {"min_words": (10, 5, 100), "web_limit": (8, 0, 128),
                      "semantic_limit": (1500, 100, 12000), "repository_limit": (50, 1, 300)}
            for name, (default, minimum, maximum) in limits.items():
                value = config.get(name, default)
                if type(value) is not int or not minimum <= value <= maximum:
                    raise ValueError
                settings[name] = value
            repositories = config.get("repositories", [])
            if not isinstance(repositories, list) or len(repositories) > 12:
                raise ValueError
            for repository in repositories:
                address, mode = repository["url"], repository["mode"]
                if not isinstance(address, str) or len(address) > 1000 or mode not in {"oai", "collection"}:
                    raise ValueError
                parsed = urlsplit(address)
                if parsed.scheme != "https" or not parsed.hostname or parsed.username or parsed.password or parsed.port not in (None, 443):
                    raise ValueError
            settings["repositories"] = repositories
            settings["key"] = key or os.getenv("OPENAI_API_KEY", "").strip()
            if len(documents) > 1200 or len(sources) > 1200 or len(templates) > 120:
                raise ValueError
        except (ValueError, KeyError, TypeError, UnicodeError):
            self.send_json(400, {"problem": "Перевірте параметри, API-ключ і перелік файлів."})
            return
        with self.server.jobs_lock:
            if any(job.snapshot()["state"] == "running" for job in self.server.jobs.values()):
                self.send_json(409, {"problem": "Попередня перевірка ще триває."})
                return
            job = Job()
            self.server.jobs[job.id] = job
        threading.Thread(target=run_job, args=(job, {
            "settings": settings, "documents": documents, "sources": sources, "templates": templates,
        }), daemon=True).start()
        self.send_json(202, job.snapshot())


def main():
    parser = argparse.ArgumentParser(description="IPRI AI · локальна перевірка рукописів")
    parser.add_argument("--port", type=int, default=8766)
    parser.add_argument("--no-browser", action="store_true")
    options = parser.parse_args()
    try:
        server = IPRIServer(options.port)
    except OSError:
        server = IPRIServer(0)
    with server:
        print(f"IPRI AI · {server.origin}", flush=True)
        if not options.no_browser:
            opener = threading.Timer(0.8, open_browser, args=(server.origin,))
            opener.daemon = True
            opener.start()
            print("Якщо браузер не відкрився автоматично, скопіюйте адресу вище та вставте її в браузер.", flush=True)
        try:
            server.serve_forever(poll_interval=0.25)
        except KeyboardInterrupt:
            pass


def open_browser(url):
    try:
        if webbrowser.open_new_tab(url):
            return
    except Exception:
        pass
    try:
        subprocess.Popen(
            ["cmd", "/c", "start", "", url],
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except OSError as error:
        print(f"Не вдалося автоматично відкрити браузер: {error}", flush=True)


if __name__ == "__main__":
    main()
