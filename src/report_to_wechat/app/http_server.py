"""Thin loopback HTTP server exposing the workbench & auto-update API.

Security invariants:
- Enforces `Host: 127.0.0.1:<port>`, optional `Origin: http://127.0.0.1:<port>`,
  and constant-time session token validation (path prefix, query, header, or cookie).
- Sets `Cache-Control: no-store` on EVERY response including `GET /result/<job>/<idx>`
  (Opus 5.6 Decision 5 A-9), `X-Content-Type-Options: nosniff`, `Referrer-Policy`,
  and strict CSP headers.
- Never logs URLs or tokens (`log_message` is silent).
"""

from __future__ import annotations

import hmac
import json
import os
import shutil
import threading
import time
from collections.abc import Callable
from http.cookies import CookieError, SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import BinaryIO, override
from urllib.parse import parse_qs, unquote, urlsplit

from report_to_wechat import APP_VERSION
from report_to_wechat.app.ports import UpdateError
from report_to_wechat.app.updater_service import UpdateBusyError, UpdaterService
from report_to_wechat.app.workbench import (
    Workbench,
    WorkbenchBusyError,
    resolve_resource_file,
)

CSP_HEADER = (
    "default-src 'self'; script-src 'self' 'unsafe-inline'; "
    "style-src 'self' 'unsafe-inline'; img-src 'self' data:; "
    "frame-src 'self'; frame-ancestors 'self'; object-src 'none'; "
    "base-uri 'self'; "
    "connect-src 'self' ipc://localhost http://ipc.localhost https://ipc.localhost"
)
TOKEN_COOKIE_NAME = "r2wx_token"
MAX_JSON_BODY_BYTES = 65536
UPLOAD_SOCKET_TIMEOUT_S = 60.0


def _escape_html_attr(value: str) -> str:
    return value.replace("&", "&amp;").replace("<", "&lt;").replace('"', "&quot;")


def _render_index_html(workbench: Workbench) -> bytes:
    page = resolve_resource_file(workbench.engine_root, "web/index.html").read_text(
        encoding="utf-8"
    )
    settings = workbench.load_settings()
    page = page.replace("{{APP_VERSION}}", APP_VERSION)
    page = page.replace(
        "{{FORECAST_TABLES}}", "checked" if settings.forecast_tables else ""
    )
    page = page.replace(
        "{{TITLE_INCLUDE_SUBTITLE}}",
        "checked" if settings.title_include_subtitle else "",
    )
    page = page.replace(
        "{{TITLE_SUBTITLE_SEP}}", _escape_html_attr(settings.title_subtitle_sep)
    )
    page = page.replace(
        "{{TITLE_INCLUDE_TYPE}}",
        "checked" if settings.title_include_type else "",
    )
    page = page.replace(
        "{{TITLE_TYPE_SEP}}", _escape_html_attr(settings.title_type_sep)
    )
    # Inject user prefix last so braces inside it cannot alter earlier placeholders.
    page = page.replace("{{TITLE_PREFIX}}", _escape_html_attr(settings.title_prefix))
    return page.encode("utf-8")


def _render_result_html(
    workbench: Workbench, job_id: str, *, path_prefixed: bool
) -> bytes:
    base = f"/{workbench.token}/" if path_prefixed else "/"
    page = resolve_resource_file(workbench.engine_root, "web/result.html").read_text(
        encoding="utf-8"
    )
    rendered = (
        page.replace("__BASE__", base)
        .replace("__JOB__", job_id)
        .replace("{{APP_VERSION}}", APP_VERSION)
    )
    return rendered.encode("utf-8")


def _extract_cookie_token(cookie_header: str | None) -> str | None:
    if not cookie_header:
        return None
    jar = SimpleCookie()
    try:
        jar.load(cookie_header)
    except CookieError:
        return None
    morsel = jar.get(TOKEN_COOKIE_NAME)
    return morsel.value if morsel is not None else None


def _tokens_match(provided: str, expected: str) -> bool:
    if not provided or not provided.isascii() or not expected.isascii():
        return False
    return hmac.compare_digest(provided.encode("ascii"), expected.encode("ascii"))


def _is_truthy_param(query: dict[str, list[str]], key: str) -> bool:
    values = query.get(key)
    if not values:
        return False
    return values[0].lower() in ("1", "true", "yes")


class WorkbenchHTTPServer(ThreadingHTTPServer):
    """Loopback `ThreadingHTTPServer` holding typed `Workbench` and `UpdaterService`."""

    daemon_threads = True

    def __init__(
        self,
        server_address: tuple[str, int],
        workbench: Workbench,
        *,
        updater: UpdaterService | None = None,
        close_window: Callable[[], None] | None = None,
    ) -> None:
        self.workbench = workbench
        self.updater = updater
        self.close_window = close_window
        super().__init__(server_address, WorkbenchRequestHandler)


class WorkbenchRequestHandler(BaseHTTPRequestHandler):
    """Humble HTTP request handler delegating all business logic to `Workbench`/`UpdaterService`."""

    server_version = "WechatWorkbench"

    def _app_server(self) -> WorkbenchHTTPServer:
        if not isinstance(self.server, WorkbenchHTTPServer):
            raise RuntimeError("WorkbenchRequestHandler requires WorkbenchHTTPServer")
        return self.server

    @override
    def log_message(self, format: str, *args: object) -> None:
        _ = (format, args)

    @override
    def end_headers(self) -> None:
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Content-Security-Policy", CSP_HEADER)
        super().end_headers()

    def _send(
        self,
        code: int,
        content: bytes | str | dict[str, object] | list[object],
        *,
        mime: str = "application/json; charset=utf-8",
        extra_headers: tuple[tuple[str, str], ...] = (),
    ) -> None:
        if isinstance(content, (dict, list)):
            payload = json.dumps(content, ensure_ascii=False).encode("utf-8")
        elif isinstance(content, str):
            payload = content.encode("utf-8")
        else:
            payload = content
        self.send_response(code)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(payload)))
        for name, value in extra_headers:
            self.send_header(name, value)
        self.end_headers()
        try:
            self.wfile.write(payload)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
            return

    def _verify_host_and_origin(self, port: int) -> None:
        expected_host = f"127.0.0.1:{port}"
        if self.headers.get("Host") != expected_host:
            raise PermissionError("无效主机。")
        origins = self.headers.get_all("Origin")
        if origins is not None and origins != [f"http://{expected_host}"]:
            raise PermissionError("不允许跨站请求。")

    def _authenticate(self) -> tuple[str, dict[str, list[str]], bool, bool]:
        srv = self._app_server()
        self._verify_host_and_origin(srv.server_port)
        parsed = urlsplit(self.path)
        query = parse_qs(parsed.query)
        token = srv.workbench.token
        prefix = f"/{token}/"
        if parsed.path.startswith(prefix):
            return parsed.path[len(prefix) :], query, True, False
        query_tok = (query.get("token") or [""])[0]
        if _tokens_match(query_tok, token):
            return parsed.path.lstrip("/"), query, False, True
        if self._has_header_or_cookie_token(token):
            return parsed.path.lstrip("/"), query, False, False
        raise PermissionError("访问链接无效，请重新打开工作台。")

    def _has_header_or_cookie_token(self, token: str) -> bool:
        header_tok = self.headers.get("X-Auth-Token") or ""
        if _tokens_match(header_tok, token):
            return True
        cookie_tok = _extract_cookie_token(self.headers.get("Cookie")) or ""
        return _tokens_match(cookie_tok, token)

    def _read_json_body(self) -> dict[str, object]:
        raw_len = self.headers.get("Content-Length", "0")
        size = int(raw_len)
        if not 0 <= size <= MAX_JSON_BODY_BYTES:
            raise ValueError("请求或文件过大。")
        self.connection.settimeout(UPLOAD_SOCKET_TIMEOUT_S)
        data = self.rfile.read(size)
        if len(data) != size:
            raise ValueError("文件未完整传输，请重新添加。")
        parsed: object = json.loads(data or b"{}")
        if not isinstance(parsed, dict):
            raise ValueError("请求格式不正确。")
        return {str(k): v for k, v in parsed.items()}

    def do_GET(self) -> None:
        """Dispatch authenticated GET routes."""
        try:
            route, query, prefixed, set_cookie = self._authenticate()
            cookie_headers = (
                (
                    (
                        "Set-Cookie",
                        f"{TOKEN_COOKIE_NAME}={self._app_server().workbench.token}; "
                        "HttpOnly; SameSite=Strict; Path=/",
                    ),
                )
                if set_cookie
                else ()
            )
            self._dispatch_get(route, query, prefixed=prefixed, cookies=cookie_headers)
        except PermissionError as exc:
            self._send(403, {"error": str(exc)})
        except (ValueError, KeyError, IndexError) as exc:
            self._send(400, {"error": str(exc)})
        except OSError as exc:
            self._send(500, {"error": str(exc)})

    def _dispatch_get(
        self,
        route: str,
        query: dict[str, list[str]],
        *,
        prefixed: bool,
        cookies: tuple[tuple[str, str], ...],
    ) -> None:
        srv = self._app_server()
        if route == "":
            self._send(
                200,
                _render_index_html(srv.workbench),
                mime="text/html; charset=utf-8",
                extra_headers=cookies,
            )
            return
        if route == "app-icon.ico":
            icon = resolve_resource_file(
                srv.workbench.engine_root, "assets/app-icon.ico"
            ).read_bytes()
            self._send(200, icon, mime="image/x-icon")
            return
        if route == "api/status":
            if _is_truthy_param(query, "busy_only"):
                self._send(200, {"busy": srv.workbench.is_busy()})
                return
            payload = srv.workbench.get_status_payload(
                force=_is_truthy_param(query, "force")
            )
            self._send(200, payload)
            return
        if route == "api/update":
            data: dict[str, object] = (
                dict(srv.updater.get_status().to_dict())
                if srv.updater is not None
                else {}
            )
            self._send(200, data)
            return
        self._dispatch_get_dynamic(route, query, prefixed=prefixed, cookies=cookies)

    def _dispatch_get_dynamic(
        self,
        route: str,
        query: dict[str, list[str]],
        *,
        prefixed: bool,
        cookies: tuple[tuple[str, str], ...],
    ) -> None:
        if route == "result":
            job_id = (query.get("job") or [""])[0]
            self._handle_job_page(job_id, prefixed=prefixed, cookies=cookies)
            return
        parts = route.split("/")
        if self._try_dispatch_api_job_get(parts):
            return
        if len(parts) == 2 and parts[0] == "job":
            self._handle_job_page(parts[1], prefixed=prefixed, cookies=cookies)
        elif len(parts) == 3 and parts[0] == "result":
            self._handle_result_html(parts[1], int(parts[2]))
        elif len(parts) == 3 and parts[0] == "report":
            self._handle_error_report(parts[1], int(parts[2]))
        else:
            self._send(404, {"error": "页面不存在。"})

    def _try_dispatch_api_job_get(self, parts: list[str]) -> bool:
        if parts[:2] != ["api", "jobs"]:
            return False
        if len(parts) == 3:
            self._handle_get_job(parts[2])
            return True
        if len(parts) == 5 and parts[3] == "error-report":
            self._handle_error_report(parts[2], int(parts[4]))
            return True
        return False

    def _handle_get_job(self, job_id: str) -> None:
        payload = self._app_server().workbench.get_job_payload(job_id)
        if payload is None:
            self._send(404, {"error": "结果已清理，请重新转换。"})
            return
        self._send(200, payload)

    def _handle_job_page(
        self,
        job_id: str,
        *,
        prefixed: bool,
        cookies: tuple[tuple[str, str], ...],
    ) -> None:
        wb = self._app_server().workbench
        if not job_id or not wb.has_job(job_id):
            self._send(
                404,
                "结果已清理，请返回工作台重新转换。",
                mime="text/plain; charset=utf-8",
            )
            return
        self._send(
            200,
            _render_result_html(wb, job_id, path_prefixed=prefixed),
            mime="text/html; charset=utf-8",
            extra_headers=cookies,
        )

    def _stream_handle(self, handle: BinaryIO, *, mime: str) -> None:
        try:
            size = os.fstat(handle.fileno()).st_size
            self.send_response(200)
            self.send_header("Content-Type", mime)
            self.send_header("Content-Length", str(size))
            self.end_headers()
            shutil.copyfileobj(handle, self.wfile, length=256 * 1024)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
            return

    def _handle_result_html(self, job_id: str, index: int) -> None:
        status, source = self._app_server().workbench.get_result_html_source(
            job_id, index
        )
        try:
            if status == "missing":
                self._send(404, "结果已清理。", mime="text/plain; charset=utf-8")
                return
            if source is None:
                self._send(404, {"error": "结果尚未生成。"})
                return
            if source.data is not None:
                self._send(200, source.data, mime="text/html; charset=utf-8")
                return
            if source.spill_file is not None:
                self._stream_handle(source.spill_file, mime="text/html; charset=utf-8")
                return
            self._send(404, {"error": "结果尚未生成。"})
        finally:
            if source is not None:
                source.close()

    def _handle_error_report(self, job_id: str, index: int) -> None:
        status, report = self._app_server().workbench.build_item_error_report(
            job_id, index
        )
        if status == "missing":
            self._send(404, "结果已清理。", mime="text/plain; charset=utf-8")
            return
        if status == "not_error":
            self._send(404, {"error": "该报告没有错误信息。"})
            return
        self._send(200, report, mime="text/plain; charset=utf-8")

    def do_POST(self) -> None:
        """Dispatch authenticated POST routes."""
        try:
            route, query, _prefixed, _set_cookie = self._authenticate()
            if route == "api/upload":
                self._handle_upload()
                return
            data = self._read_json_body()
            self._dispatch_post(route, data, query)
        except PermissionError as exc:
            self._send(403, {"error": str(exc)})
        except UpdateBusyError as exc:
            self._send(409, {"error": str(exc)})
        except (ValueError, KeyError, TypeError, OSError, UpdateError) as exc:
            self._send(400, {"error": str(exc)})

    def _handle_upload(self) -> None:
        wb = self._app_server().workbench
        name = unquote(self.headers.get("X-Filename", ""))
        size = int(self.headers.get("Content-Length", "0"))
        self.connection.settimeout(UPLOAD_SOCKET_TIMEOUT_S)
        staged = wb.upload_store.stage_stream(name, self.rfile, size)
        with wb.lock:
            wb.last_activity = time.monotonic()
        self._send(200, {"id": staged.upload_id, "name": staged.name})

    def _dispatch_post(
        self, route: str, data: dict[str, object], query: dict[str, list[str]]
    ) -> None:
        if route.startswith("api/update/"):
            self._dispatch_post_update(route, data)
            return
        parts = route.split("/")
        if len(parts) == 4 and parts[:2] == ["api", "jobs"] and parts[3] == "cancel":
            self._app_server().workbench.cancel_job(parts[2])
            self._send(200, {})
            return
        if route == "api/shutdown":
            self._handle_shutdown(data, query)
            return
        self._dispatch_post_workbench(route, data)

    def _dispatch_post_workbench(self, route: str, data: dict[str, object]) -> None:
        wb = self._app_server().workbench
        if route == "api/jobs":
            self._send(200, {"id": wb.create_job(data)})
        elif route == "api/install":
            wb.start_install()
            self._send(200, {})
        elif route == "api/discard":
            wb.discard_uploads(data.get("uploads"))
            self._send(200, {})
        elif route == "api/cancel":
            raw_job = data.get("job")
            wb.cancel_job(raw_job if isinstance(raw_job, str) else None)
            self._send(200, {})
        elif route in (
            "api/heartbeat",
            "api/client-release",
            "api/result-heartbeat",
            "api/release",
        ):
            self._handle_presence_route(route, data)
        else:
            self._send(404, {"error": "接口不存在。"})

    def _handle_presence_route(self, route: str, data: dict[str, object]) -> None:
        wb = self._app_server().workbench
        if route == "api/heartbeat":
            wb.record_heartbeat(str(data.get("client", "main")))
        elif route == "api/client-release":
            wb.release_client(str(data.get("client", "main")))
        else:
            raw_job = data.get("job")
            job_id = raw_job if isinstance(raw_job, str) else None
            viewer = str(data.get("viewer", "default"))
            if route == "api/release":
                wb.release_result_viewer(job_id, viewer)
            else:
                alive = wb.record_result_heartbeat(job_id, viewer)
                self._send(200, {"alive": alive})
                return
        self._send(200, {})

    def _dispatch_post_update(self, route: str, data: dict[str, object]) -> None:
        updater = self._app_server().updater
        if updater is None:
            self._send(404, {"error": "更新服务未启用。"})
            return
        if route == "api/update/check":
            self._send(200, dict(updater.check_now().to_dict()))
            return
        if route == "api/update/skip":
            raw_ver = data.get("version")
            if not isinstance(raw_ver, str):
                raise ValueError("请提供要跳过的版本号。")
            self._send(200, dict(updater.skip_version(raw_ver).to_dict()))
            return
        if route == "api/update/download":
            self._send(200, dict(updater.start_download().to_dict()))
            return
        self._send(404, {"error": "接口不存在。"})

    def _handle_shutdown(
        self, data: dict[str, object], query: dict[str, list[str]]
    ) -> None:
        srv = self._app_server()
        idle_only = data.get("idle_only") is True or _is_truthy_param(
            query, "idle_only"
        )
        try:
            srv.workbench.begin_shutdown()
        except WorkbenchBusyError as exc:
            self._send(409 if idle_only else 400, {"error": str(exc)})
            return
        srv.workbench.wait_office_cleanup(timeout_s=15.0)
        try:
            threading.Thread(target=srv.shutdown, daemon=True).start()
        except RuntimeError:
            srv.workbench.rollback_shutdown()
            raise
        if srv.close_window is not None:
            try:
                srv.close_window()
            except OSError:
                return
        self._send(200, {})
