# -*- coding: utf-8 -*-
"""
Окно программы: локальный веб-сервер и его защита.

Сервер запускается прямо в процессе тестов на свободном порту, без браузера.
Модель защиты: сервер слушает только 127.0.0.1; заголовок Host должен быть 127.0.0.1/localhost
(защита от DNS rebinding); у POST проверяется Origin; всё, кроме главной страницы и /static,
требует токен (X-NTD-Token или ?t=). Токен вписывается в главную страницу при отдаче.
"""
import http.client
import http.server
import json
import shutil
import threading
import time
from pathlib import Path
from urllib.parse import quote

import pytest
from conftest import INDEXED, MAIN_PDF

import ntd_web
from ntd_common import load_settings


def start_server(cfg: Path):
    app = ntd_web.App(load_settings(cfg), str(cfg))
    ntd_web.Handler.app = app
    srv = ntd_web.LocalServer(("127.0.0.1", 0), ntd_web.Handler)
    app.server, app.port = srv, srv.server_address[1]
    threading.Thread(target=srv.serve_forever, kwargs={"poll_interval": 0.1}, daemon=True).start()
    return app


def stop_server(app) -> None:
    app.server.shutdown()
    app.server.server_close()
    app.clear_caches()


@pytest.fixture
def app(ws):
    a = start_server(ws["cfg"])
    yield a
    stop_server(a)


def call(app, method, path, body=None, token=True, host=None, origin=None):
    """Запрос к серверу. Возвращает (код, заголовки, тело)."""
    headers = {"Host": host or f"127.0.0.1:{app.port}"}
    if token:
        headers["X-NTD-Token"] = app.token
    if origin:
        headers["Origin"] = origin
    data = None
    if body is not None:
        data = json.dumps(body).encode("utf-8")
        headers["Content-Type"] = "application/json"
    con = http.client.HTTPConnection("127.0.0.1", app.port, timeout=120)
    try:
        con.request(method, path, body=data, headers=headers)
        r = con.getresponse()
        return r.status, {k.lower(): v for k, v in r.getheaders()}, r.read()
    finally:
        con.close()


def jcall(app, method, path, body=None, **kw):
    code, _, raw = call(app, method, path, body, **kw)
    return code, json.loads(raw.decode("utf-8"))


def doc_id(app, relpath):
    _, d = jcall(app, "GET", "/api/docs")
    return next(x["id"] for x in d["docs"] if x["relpath"] == relpath)


# --- защита -----------------------------------------------------------------
def test_main_page_carries_token_and_strict_csp(app):
    code, h, body = call(app, "GET", "/", token=False)
    assert code == 200
    assert app.token in body.decode("utf-8") and "__NTD_TOKEN__" not in body.decode("utf-8")
    assert "script-src 'self'" in h["content-security-policy"]


def test_foreign_host_is_rejected(app):
    assert call(app, "GET", "/", token=False, host="evil.example")[0] == 403
    assert call(app, "GET", "/api/state", host=f"evil.example:{app.port}")[0] == 403


def test_api_requires_token(app):
    assert call(app, "GET", "/api/state", token=False)[0] == 403
    assert call(app, "GET", "/api/state?t=wrong", token=False)[0] == 403
    assert call(app, "POST", "/api/search", {"q": "склад"}, token=False)[0] == 403
    assert call(app, "GET", f"/api/state?t={app.token}", token=False)[0] == 200


def test_every_api_address_requires_token_and_origin(app):
    """Каждый адрес из таблиц адресов (и новый тоже) закрыт токеном, POST — ещё и проверкой Origin."""
    from ntd_window.server import GET_ROUTES, POST_ROUTES
    assert GET_ROUTES and POST_ROUTES
    for path in [*GET_ROUTES, "/file/1", "/results/x.html"]:
        assert call(app, "GET", path, token=False)[0] == 403, path
    for path in [*POST_ROUTES, "/api/bye"]:
        assert call(app, "POST", path, {}, token=False)[0] == 403, path
        assert call(app, "POST", path, {}, origin="http://evil.example")[0] == 403, path


def test_foreign_origin_is_rejected_for_post(app):
    assert call(app, "POST", "/api/search", {"q": "склад"}, origin="http://evil.example")[0] == 403
    assert call(app, "POST", "/api/search", {"q": "склад"}, origin=f"http://127.0.0.1:{app.port}")[0] == 200


@pytest.mark.parametrize("path", ["/static/../ntd_web.py", "/static/%2e%2e/config.example.ini",
                                  "/static/..%2F..%2Fetc%2Fpasswd", "/results/..%2Fconfig.ini",
                                  "/results/%2e%2e%2fntd_index.sqlite", "/file/abc"])
def test_path_traversal_is_blocked(app, path):
    assert call(app, "GET", path)[0] == 404


def test_static_files(app):
    code, h, body = call(app, "GET", "/static/js/main.js", token=False)
    assert code == 200 and h["content-type"].startswith("text/javascript") and body


def test_ping_without_token(app):
    assert jcall(app, "GET", "/api/ping", token=False) == (200, {"app": "ntd", "ok": True, "closing": False})


def test_ping_tells_that_the_program_is_about_to_close(app):
    def closing():
        return jcall(app, "GET", "/api/ping", token=False)[1]["closing"]
    app.bye_at = time.time()                                    # окно закрыли
    assert closing() is True
    jcall(app, "GET", "/api/ping")                              # нет — страницу обновили, окно на связи
    assert closing() is False
    app.bye_at, app.job.running = time.time(), True             # во время индексации программа не закрывается
    try:
        assert closing() is False
    finally:
        app.job.running, app.bye_at = False, None


def test_start_right_after_the_window_was_closed_waits_for_the_old_copy(ws, tmp_path):
    """Ярлык сразу после закрытия окна: новое окно не открывается к копии, которая вот-вот завершится,
    а программа дожидается её конца и запускается заново (иначе окно остаётся без сервера)."""
    a = start_server(ws["cfg"])
    lock = tmp_path / ".ntd_web.json"
    lock.write_text(json.dumps({"port": a.port, "pid": 1}), encoding="utf-8")
    stopped = threading.Event()

    def stop():
        if not stopped.is_set():
            stopped.set()
            stop_server(a)
    try:
        assert ntd_web.running_instance(lock) == a.port          # работает — окно откроется к ней
        a.bye_at = time.time()                                    # окно только что закрыли
        assert ntd_web.running_instance(lock, wait=0.5) is None   # долго не завершается — не ждём бесконечно
        threading.Timer(1.0, stop).start()                        # через секунду её сервер остановился,
        threading.Timer(2.0, lambda: lock.unlink(missing_ok=True)).start()   # ещё через секунду убрала свой файл
        t0 = time.monotonic()
        assert ntd_web.running_instance(lock) is None              # не «уже запущена»: дождались её конца
        assert time.monotonic() - t0 >= 1.9 and not lock.exists()
    finally:
        stop()


def test_program_ends_only_when_the_last_window_is_closed(app):
    """Ярлык при открытой программе открывает к ней второе окно: закрыли одно — второе не остаётся без сервера."""
    def closing():
        return jcall(app, "GET", "/api/ping", token=False)[1]["closing"]
    jcall(app, "GET", "/api/ping?w=first")
    jcall(app, "GET", "/api/ping?w=second")
    app.windows["lost"] = time.time() - ntd_web.WINDOW_SEEN - 1   # окно, закрытое без прощания, давно молчит
    assert jcall(app, "POST", "/api/bye?w=first", {})[0] == 200
    assert closing() is False and app.bye_at is None
    assert jcall(app, "POST", "/api/bye?w=second", {})[0] == 200
    assert closing() is True and app.why_stop(time.time() + ntd_web.BYE_DELAY + 1) == "окно закрыто"


def test_window_closed_during_indexing_the_program_waits_a_little_after_it(app):
    """Окно закрыли во время индексации: по её окончании программа завершается не сразу — вдруг к ней
    как раз открыли новое окно, которое ещё не успело подать сигнал."""
    now = time.time()
    app.bye_at = now - 600                          # окно закрыли 10 минут назад, шла индексация
    app.job.running = True
    try:
        assert app.why_stop(now) is None
    finally:
        app.job.running = False
    app.job.finished = now - 1                      # индексация закончилась секунду назад
    assert app.why_stop(now) is None
    assert app.why_stop(now + ntd_web.BYE_DELAY + 1) == "окно закрыто"


def test_port_taken_by_another_program_is_not_taken_for_our_copy(tmp_path):
    class Other(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            body = b"[1, 2]"                        # отвечает JSON, но не нашим
            self.send_response(200)
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, *args):
            pass
    srv = http.server.HTTPServer(("127.0.0.1", 0), Other)
    threading.Thread(target=srv.serve_forever, kwargs={"poll_interval": 0.1}, daemon=True).start()
    try:
        lock = tmp_path / ".ntd_web.json"
        lock.write_text(json.dumps({"port": srv.server_address[1], "pid": 1}), encoding="utf-8")
        assert ntd_web.running_instance(lock, wait=0) is None
    finally:
        srv.shutdown()
        srv.server_close()


# --- данные -----------------------------------------------------------------
def test_state_and_documents(app):
    code, s = jcall(app, "GET", "/api/state")
    assert code == 200 and s["docs"] == len(INDEXED) and s["index_exists"]
    _, d = jcall(app, "GET", "/api/docs")
    main = next(x for x in d["docs"] if x["relpath"] == MAIN_PDF)
    assert main["label"] == "ТЕСТ 9.99-999-2026"                     # главное имя — имя файла
    assert "авто, проверить" in main["sub"]                          # обозначение из текста — с пометкой
    assert main["status"]["label"] == "статус не проверен"


def test_search_result_has_location_source_and_check_reminder(app):
    code, r = jcall(app, "POST", "/api/search", {"q": '"противопожарные расстояния"'})
    assert code == 200 and not r.get("errors")
    hit = next(h for h in r["hits"] if h["relpath"] == MAIN_PDF and h["clause"] == "4.2.3")
    assert hit["loc"] == "стр. 3, п. 4.2.3"
    assert hit["source"] == "текстовый слой PDF"
    assert "Сверить с оригиналом" in hit["cite"]
    assert "<mark>" in hit["snippet"]


def test_search_errors_are_explained(app):
    assert jcall(app, "POST", "/api/search", {"q": "-склад"})[1]["errors"]
    assert jcall(app, "POST", "/api/search", {"q": "(", "mode": "re"})[1]["errors"]
    assert jcall(app, "POST", "/api/search", {"q": ""})[1]["errors"]


def test_search_marks_recognized_text(app):
    _, r = jcall(app, "POST", "/api/search", {"q": "топлива", "kind": "ocr"})
    assert r["hits"] and all("OCR" in h["source"] for h in r["hits"])
    assert {h["scan"] for h in r["hits"]} == {"ocr"}             # окно ставит метку по полю, не по словам пометки


def test_original_pdf_and_page_picture(app):
    code, h, body = call(app, "GET", f"/file/{doc_id(app, MAIN_PDF)}")
    assert code == 200 and h["content-type"] == "application/pdf" and body.startswith(b"%PDF")
    _, r = jcall(app, "POST", "/api/search", {"q": "сварочный", "kind": "table"})
    pdf_hit = next(x for x in r["hits"] if x["ext"] == ".pdf")
    code, h, png = call(app, "GET", f"/api/snapshot?chunk={pdf_hit['id']}&i=0&q={quote('сварочный')}")
    assert code == 200 and h["content-type"] == "image/png" and png.startswith(b"\x89PNG")
    docx_hit = next(x for x in r["hits"] if x["ext"] == ".docx")
    assert call(app, "GET", f"/api/snapshot?chunk={docx_hit['id']}&i=0")[0] == 404   # у DOCX картинок страниц нет


def test_document_report_is_served(app):
    code, r = jcall(app, "POST", "/api/report", {"doc_id": doc_id(app, MAIN_PDF)})
    assert code == 200 and r["url"].startswith("/results/")
    code, h, body = call(app, "GET", r["url"])
    assert code == 200 and h["content-type"].startswith("text/html") and "Отчёт по документу" in body.decode()


def test_references_and_comparison(app, ws):
    code, r = jcall(app, "POST", "/api/refs", {})
    assert code == 200 and r["name"].endswith(".xlsx")
    assert call(app, "GET", r["url"])[0] == 200
    code, r = jcall(app, "POST", "/api/diff", {"old": str(ws["old"]), "new": str(ws["new"])})
    assert code == 200 and r["summary"].startswith("Изменено: 1, новых: 1, исключено: 1")
    assert jcall(app, "POST", "/api/diff", {"old": "", "new": ""})[0] == 409


def test_search_quality_check_creates_template_then_reports(app, tmp_path):
    from etalon_synthetic import write_etalon
    app.st.etalon = tmp_path / "эталон_поиска.xlsx"
    assert jcall(app, "POST", "/api/eval", {}, token=False)[0] == 403
    code, r = jcall(app, "POST", "/api/eval", {})
    assert code == 200 and r["created"] is True and app.st.etalon.exists()
    code, r = jcall(app, "POST", "/api/eval", {})
    assert code == 409 and "нет ни одного заполненного вопроса" in r["error"]
    app.st.etalon.unlink()
    write_etalon(app.st.etalon)
    code, r = jcall(app, "POST", "/api/eval", {})
    assert code == 200 and r["created"] is False
    assert r["lines"][0].startswith("Эталон: эталон_поиска.xlsx — 10 вопросов")
    assert any("recall@10" in x for x in r["lines"]) and r["name"].endswith(".xlsx")
    assert call(app, "GET", r["url"])[0] == 200


def test_registry_backups_folder_opens_from_the_window(app, tmp_path, monkeypatch):
    import ntd_window.api_settings as api_settings
    opened = []
    monkeypatch.setattr(api_settings, "open_with_system", opened.append)
    app.st.registry = tmp_path / "реестр_НТД.xlsx"
    assert jcall(app, "POST", "/api/open", {"what": "backups"}, token=False)[0] == 403
    code, r = jcall(app, "POST", "/api/open", {"what": "backups"})
    assert code == 409 and "Копий реестра ещё нет" in r["error"] and not opened
    (tmp_path / "копии_реестра").mkdir()
    assert jcall(app, "POST", "/api/open", {"what": "backups"})[0] == 200
    assert opened == [tmp_path / "копии_реестра"]


def test_index_update_runs_in_background_with_clean_log(app):
    assert jcall(app, "POST", "/api/index/start", {"force": False})[0] == 200
    assert jcall(app, "POST", "/api/index/start", {"force": False})[0] == 409        # второй раз — нельзя
    assert jcall(app, "POST", "/api/quit", {})[0] == 409                              # закрыть во время индексации — нельзя
    deadline = time.time() + 300
    while time.time() < deadline:
        s = jcall(app, "GET", "/api/index/status?from=0")[1]
        if not s["running"]:
            break
        time.sleep(0.3)
    text = "\n".join(x["t"] for x in s["lines"])
    assert s["exit_code"] == 0, text
    assert "к индексации: 0" in text
    assert "Image too small" not in text and "Line cannot be recognized" not in text


def test_window_closed_signal(app):
    assert jcall(app, "POST", "/api/bye", {})[0] == 200
    assert app.bye_at is not None


def test_settings_are_saved_to_config(ws, tmp_path):
    cfg = tmp_path / "config.ini"
    shutil.copy(ws["cfg"], cfg)
    other = start_server(cfg)
    try:
        code, r = jcall(other, "POST", "/api/settings", {"library": str(tmp_path / "нет такой")})
        assert code == 409 and "не найдена" in r["error"]
        new_lib = tmp_path / "Новая библиотека"
        new_lib.mkdir()
        code, r = jcall(other, "POST", "/api/settings", {"library": str(new_lib)})
        assert code == 200 and r["library"] == [str(new_lib)]
        assert f"library = {new_lib}" in cfg.read_text(encoding="utf-8")
        assert jcall(other, "GET", "/api/state")[1]["library"] == [str(new_lib)]
    finally:
        stop_server(other)
