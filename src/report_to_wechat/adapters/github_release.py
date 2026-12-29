"""GitHub release manifest & asset fetcher implementing `UpdateFetcher`.

Enforces the frozen V4.0 URL & redirect allowlist:
- Start URLs strictly `https://api.github.com/repos/wiwiwiwiwii/dwss-official-account/releases/latest`
  or `https://github.com/wiwiwiwiwii/dwss-official-account/releases/download/<tag>/<file>`.
- Redirects strictly HTTPS targeting `*.githubusercontent.com` (no HTTP, no other hosts).
- Finite timeouts, strict byte caps, streaming chunked downloads, and SHA-256 verification helpers.
"""

from __future__ import annotations

import hashlib
import http.client
import json
import os
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from typing import IO, Protocol, override

from report_to_wechat.app.ports import FetchedManifest, ProgressCallback, UpdateError
from report_to_wechat.domain.job_policy import (
    UPDATE_REPO,
    is_allowed_redirect_url,
    is_allowed_release_download_url,
    sanitize_release_page_url,
)

LATEST_RELEASE_API_URL = f"https://api.github.com/repos/{UPDATE_REPO}/releases/latest"
MANIFEST_FILENAME = "update-manifest.json"
SIGNATURE_FILENAME = "update-manifest.json.minisig"
USER_AGENT = "dwss-official-account"
MAX_METADATA_BYTES = 1 * 1024 * 1024
MAX_ASSET_BYTES = 256 * 1024 * 1024
DOWNLOAD_CHUNK_BYTES = 64 * 1024
MAX_REDIRECTS = 5


@dataclass(frozen=True, slots=True)
class LatestReleaseInfo:
    """Parsed metadata from GitHub's `releases/latest` endpoint."""

    tag: str
    release_url: str
    notes: str
    manifest_url: str | None
    signature_url: str | None


class ManifestUnavailableError(UpdateError):
    """Raised when a GitHub release exists but lacks a signed `update-manifest.json`."""

    def __init__(self, message: str, *, release: LatestReleaseInfo) -> None:
        super().__init__(message)
        self.release = release


class ResponseReader(Protocol):
    """Minimal readable HTTP response stream returned by an opener."""

    def read(self, _amt: int = -1, /) -> bytes:
        """Read up to `_amt` bytes from the response body."""
        ...

    def __enter__(self) -> ResponseReader: ...

    def __exit__(
        self, _exc_type: object, _exc_val: object, _exc_tb: object
    ) -> object: ...


class UrlOpener(Protocol):
    """Minimal opener protocol matching `urllib.request.OpenerDirector.open`."""

    def open(self, fullurl: urllib.request.Request, timeout: float) -> ResponseReader:
        """Open `fullurl` with a finite `timeout` in seconds."""
        ...


class AllowlistedRedirectHandler(urllib.request.HTTPRedirectHandler):
    """HTTP redirect handler enforcing HTTPS `*.githubusercontent.com` targets only."""

    max_redirections = MAX_REDIRECTS

    @override
    def redirect_request(
        self,
        req: urllib.request.Request,
        fp: IO[bytes],
        code: int,
        msg: str,
        headers: http.client.HTTPMessage,
        newurl: str,
    ) -> urllib.request.Request | None:
        """Reject any redirect outside HTTPS `*.githubusercontent.com`."""
        resolved = urllib.parse.urljoin(req.full_url, newurl)
        if not is_allowed_redirect_url(resolved):
            raise UpdateError(f"已拒绝不在白名单内的更新重定向地址：{resolved}")
        return super().redirect_request(req, fp, code, msg, headers, resolved)


class _UrllibOpener:
    """Typed wrapper adapting `urllib.request.OpenerDirector` to `UrlOpener`."""

    def __init__(self, director: urllib.request.OpenerDirector) -> None:
        self._director = director

    def open(self, fullurl: urllib.request.Request, timeout: float) -> ResponseReader:
        response: ResponseReader = self._director.open(fullurl, timeout=timeout)
        return response


def build_allowlisted_opener() -> UrlOpener:
    """Create a `UrlOpener` backed by `AllowlistedRedirectHandler`."""
    return _UrllibOpener(urllib.request.build_opener(AllowlistedRedirectHandler()))


def _validate_start_url(url: str) -> None:
    if url == LATEST_RELEASE_API_URL:
        return
    if is_allowed_release_download_url(url):
        return
    raise UpdateError(f"已拒绝不在白名单内的更新请求地址：{url}")


def _build_request(url: str, *, accept: str) -> urllib.request.Request:
    _validate_start_url(url)
    return urllib.request.Request(
        url,
        headers={
            "Accept": accept,
            "User-Agent": USER_AGENT,
        },
    )


def _read_bounded_bytes(
    opener: UrlOpener,
    request: urllib.request.Request,
    *,
    max_bytes: int,
    timeout_s: float,
) -> bytes:
    try:
        with opener.open(request, timeout=timeout_s) as response:
            data = response.read(max_bytes + 1)
    except UpdateError:
        raise
    except (
        urllib.error.URLError,
        http.client.HTTPException,
        OSError,
        ValueError,
    ) as exc:
        raise UpdateError(f"拉取更新信息失败：{exc}") from exc
    if len(data) > max_bytes:
        raise UpdateError("更新元数据体积超过安全上限。")
    return data


def _extract_asset_url(assets: object, filename: str) -> str | None:
    if not isinstance(assets, list):
        return None
    for entry in assets:
        if not isinstance(entry, dict):
            continue
        if entry.get("name") != filename:
            continue
        raw_url = entry.get("browser_download_url")
        if isinstance(raw_url, str) and is_allowed_release_download_url(raw_url):
            return raw_url
    return None


def _parse_latest_release_json(raw: bytes) -> LatestReleaseInfo:
    try:
        payload: object = json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, ValueError) as exc:
        raise UpdateError(f"GitHub Release 响应格式无效：{exc}") from exc
    if not isinstance(payload, dict):
        raise UpdateError("GitHub Release 响应不是 JSON 对象。")
    raw_tag = payload.get("tag_name")
    tag = raw_tag.strip() if isinstance(raw_tag, str) else ""
    if not tag:
        raise UpdateError("GitHub Release 缺少 tag_name。")
    raw_html_url = payload.get("html_url")
    release_url = sanitize_release_page_url(
        raw_html_url if isinstance(raw_html_url, str) else ""
    )
    raw_body = payload.get("body")
    notes = raw_body if isinstance(raw_body, str) else ""
    assets = payload.get("assets")
    return LatestReleaseInfo(
        tag=tag,
        release_url=release_url,
        notes=notes,
        manifest_url=_extract_asset_url(assets, MANIFEST_FILENAME),
        signature_url=_extract_asset_url(assets, SIGNATURE_FILENAME),
    )


def compute_file_sha256(path: Path) -> str:
    """Compute lowercase hexadecimal SHA-256 digest of a local file in chunks."""
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        while True:
            chunk = handle.read(DOWNLOAD_CHUNK_BYTES)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


class GitHubReleaseFetcher:
    """`UpdateFetcher` backed by stdlib `urllib.request` with strict redirect allowlisting."""

    def __init__(self, *, opener: UrlOpener | None = None) -> None:
        self._opener: UrlOpener = (
            build_allowlisted_opener() if opener is None else opener
        )

    def fetch_latest_release_info(self, *, timeout_s: float) -> LatestReleaseInfo:
        """Query `releases/latest` and return sanitized release metadata."""
        request = _build_request(
            LATEST_RELEASE_API_URL, accept="application/vnd.github+json"
        )
        raw = _read_bounded_bytes(
            self._opener,
            request,
            max_bytes=MAX_METADATA_BYTES,
            timeout_s=timeout_s,
        )
        return _parse_latest_release_json(raw)

    def fetch_manifest(self, *, timeout_s: float) -> FetchedManifest:
        """Fetch signed manifest payload and independent release tag from `releases/latest`."""
        info = self.fetch_latest_release_info(timeout_s=timeout_s)
        if info.manifest_url is None or info.signature_url is None:
            raise ManifestUnavailableError(
                "最新 Release 未附带签名更新清单，请前往发布页下载。",
                release=info,
            )
        manifest_raw = _read_bounded_bytes(
            self._opener,
            _build_request(info.manifest_url, accept="application/json"),
            max_bytes=MAX_METADATA_BYTES,
            timeout_s=timeout_s,
        )
        sig_raw = _read_bounded_bytes(
            self._opener,
            _build_request(info.signature_url, accept="text/plain"),
            max_bytes=MAX_METADATA_BYTES,
            timeout_s=timeout_s,
        )
        try:
            manifest_text = manifest_raw.decode("utf-8")
            sig_text = sig_raw.decode("utf-8")
        except UnicodeDecodeError as exc:
            raise UpdateError(f"更新清单不是有效 UTF-8 文本：{exc}") from exc
        return FetchedManifest(
            manifest_json=manifest_text,
            signature_text=sig_text,
            release_tag=info.tag,
            release_url=info.release_url,
        )

    def download_asset(
        self,
        url: str,
        dest: Path,
        *,
        expected_size_bytes: int,
        on_progress: ProgressCallback,
        timeout_s: float,
    ) -> Path:
        """Stream an allowlisted release asset to `dest` with size cap and progress callbacks."""
        if not 0 < expected_size_bytes <= MAX_ASSET_BYTES:
            raise UpdateError(f"安装包大小超出允许范围：{expected_size_bytes}")
        request = _build_request(url, accept="application/octet-stream")
        dest.parent.mkdir(parents=True, exist_ok=True)
        temp_path = dest.with_name(f"{dest.name}.part")
        try:
            downloaded = self._stream_to_file(
                request,
                temp_path,
                expected_size_bytes=expected_size_bytes,
                on_progress=on_progress,
                timeout_s=timeout_s,
            )
            if downloaded != expected_size_bytes:
                raise UpdateError(
                    f"下载大小不匹配：期望 {expected_size_bytes} 字节，实际 {downloaded} 字节。"
                )
            os.replace(temp_path, dest)
            return dest
        except Exception:
            temp_path.unlink(missing_ok=True)
            raise

    def _stream_to_file(
        self,
        request: urllib.request.Request,
        temp_path: Path,
        *,
        expected_size_bytes: int,
        on_progress: ProgressCallback,
        timeout_s: float,
    ) -> int:
        downloaded = 0
        try:
            with (
                self._opener.open(request, timeout=timeout_s) as response,
                temp_path.open("wb") as handle,
            ):
                while True:
                    chunk = response.read(DOWNLOAD_CHUNK_BYTES)
                    if not chunk:
                        break
                    downloaded += len(chunk)
                    if downloaded > expected_size_bytes:
                        raise UpdateError("下载体积超过清单声明的大小上限。")
                    handle.write(chunk)
                    on_progress(downloaded, expected_size_bytes)
        except UpdateError:
            raise
        except (
            urllib.error.URLError,
            http.client.HTTPException,
            OSError,
            ValueError,
        ) as exc:
            raise UpdateError(f"下载更新包失败：{exc}") from exc
        return downloaded
