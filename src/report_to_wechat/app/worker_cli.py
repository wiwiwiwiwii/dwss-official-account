"""Isolated `--worker` CLI entrypoint dispatching slides and Word conversions lazily.

Implements W6 startup optimization: `.pdf`/`.ppt`/`.pptx` jobs import only the
slide pipeline without eagerly loading BeautifulSoup, `html_cleaner`, or Word
COM modules. Also supports batch-persistent JSONL slide/Word execution.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import traceback
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import TextIO

from report_to_wechat.app.composition import (
    create_slide_exporter,
    create_word_host_factory,
)
from report_to_wechat.app.metadata_io import write_metadata_fail_soft
from report_to_wechat.app.ports import (
    ConversionRequest,
    SlideExporter,
    WordHostFactory,
)
from report_to_wechat.domain.job_policy import (
    AUTO_MODE,
    SLIDES_MODE,
    WORD_MODES,
    is_ppt_source,
    is_slide_source,
    is_supported_source,
)


@dataclass(frozen=True, slots=True)
class _ValidatedItem:
    source: Path
    modes: tuple[str, ...]
    output: Path
    metadata: Path | None
    include_toc: bool
    forecast_tables: bool


class _CliProgress:
    """Minimal `[STEP i/n]` stdout progress reporter (zero Word/bs4 imports)."""

    def __init__(self, stream: TextIO | None = None) -> None:
        self._stream = stream
        self.total = 0
        self.done = 0

    def plan(self, total: int) -> None:
        self.total = total

    def step(self, text: str) -> None:
        self.done += 1
        self.note(f"[STEP {self.done}/{max(self.total, self.done)}] {text}")

    def add_step(self, text: str, kind: str, **work: float | int | str) -> None:
        self.total += 1
        payload = json.dumps(
            dict(work, step=self.done + 1, kind=kind), ensure_ascii=False
        )
        self.note(f"[budget] {payload}")
        self.step(text)

    def note(self, text: str) -> None:
        if self._stream is not None:
            self._stream.write(text + "\n")
            self._stream.flush()
        else:
            print(text, flush=True)


def _configure_utf8_streams() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            reconfigure(encoding="utf-8", errors="replace")


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="report-to-wechat-worker")
    parser.add_argument(
        "--root",
        "--engine-root",
        dest="root",
        type=Path,
        default=Path(__file__).resolve().parents[1],
    )
    parser.add_argument("--source", type=Path)
    parser.add_argument("--modes", default="")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--metadata", "--meta", dest="metadata", type=Path)
    parser.add_argument("--toc", action="store_true")
    parser.add_argument("--forecast-tables", action="store_true")
    parser.add_argument("--log", type=Path)
    parser.add_argument(
        "--batch-manifest",
        type=Path,
        help="Optional JSONL manifest for persistent multi-item slide/PPT batch runs.",
    )
    return parser


def _same_path(first: Path, second: Path) -> bool:
    if first == second:
        return True
    try:
        return first.exists() and second.exists() and os.path.samefile(first, second)
    except OSError:
        return False


def _collides_any(target: Path, others: Sequence[Path]) -> bool:
    return any(_same_path(target, other) for other in others)


def _validate_output_and_metadata(
    parser: argparse.ArgumentParser,
    source: Path,
    output: Path,
    metadata: Path | None,
) -> None:
    if (
        _same_path(output, source)
        or output.is_dir()
        or output.suffix.lower() != ".html"
    ):
        parser.error("--output 必须是独立的 .html 文件")
    if metadata is not None and (
        _collides_any(metadata, (source, output))
        or metadata.is_dir()
        or metadata.suffix.lower() != ".json"
    ):
        parser.error("--metadata 必须是独立的 .json 文件")


def _validate_log_path(
    parser: argparse.ArgumentParser,
    log_path: Path | None,
    forbidden: Sequence[Path],
) -> Path | None:
    if log_path is None:
        return None
    resolved = log_path.resolve()
    if resolved.is_dir() or _collides_any(resolved, forbidden):
        parser.error("--log 必须是独立的日志文件路径，不能与输入或输出文件冲突")
    return resolved


def _validate_modes_for_source(
    parser: argparse.ArgumentParser,
    source: Path,
    modes: list[str],
) -> None:
    if is_slide_source(source.name):
        if modes not in ([AUTO_MODE], [SLIDES_MODE]):
            parser.error("PDF/PPT 只能用 --modes slides 或 auto")
        return
    if modes == [AUTO_MODE]:
        return
    invalid = not modes or not set(modes).issubset(WORD_MODES)
    if invalid or len(set(modes)) != len(modes):
        parser.error(
            "--modes 必须是 auto、slides，或 summary、body、weekly 的非重复组合"
        )
    if {"body", "weekly"}.issubset(modes):
        parser.error("body 与 weekly 不能同时选择")


def _validate_single_args(
    parser: argparse.ArgumentParser,
    args: argparse.Namespace,
) -> tuple[_ValidatedItem, Path | None]:
    if args.source is None or args.output is None or not args.modes:
        parser.error("--source、--modes、--output 均为必填参数")
    source = args.source.resolve()
    output = args.output.resolve()
    modes = [item.strip() for item in str(args.modes).split(",") if item.strip()]
    if not source.is_file() or not is_supported_source(source.name):
        parser.error("--source 必须是现有 .doc、.docx、.pdf、.ppt 或 .pptx 文件")
    _validate_modes_for_source(parser, source, modes)
    metadata = args.metadata.resolve() if args.metadata else None
    _validate_output_and_metadata(parser, source, output, metadata)
    forbidden = [source, output, *([metadata] if metadata is not None else [])]
    log_path = _validate_log_path(parser, args.log, forbidden)
    item = _ValidatedItem(
        source=source,
        modes=tuple(modes),
        output=output,
        metadata=metadata,
        include_toc=bool(args.toc),
        forecast_tables=bool(args.forecast_tables),
    )
    return item, log_path


def _parse_manifest_modes(parser: argparse.ArgumentParser, raw: object) -> list[str]:
    if raw is None:
        return [AUTO_MODE]
    items: Sequence[object] = (
        raw.split(",")
        if isinstance(raw, str)
        else (raw if isinstance(raw, list) else ())
    )
    if not items:
        parser.error("批处理清单项的 modes 必须是非空字符串或字符串列表")
    parsed: list[str] = []
    for entry in items:
        if not isinstance(entry, str) or not entry.strip():
            parser.error("批处理清单项的 modes 包含无效或空项")
        parsed.append(entry.strip())
    return parsed


def _parse_manifest_item(
    parser: argparse.ArgumentParser,
    raw_line: str,
    line_no: int,
) -> _ValidatedItem:
    try:
        loaded: object = json.loads(raw_line)
    except json.JSONDecodeError as exc:
        parser.error(f"批处理清单第 {line_no} 行 JSON 无效：{exc}")
    if not isinstance(loaded, dict):
        parser.error(f"批处理清单第 {line_no} 行必须是 JSON 对象")
    raw_source, raw_output = loaded.get("source"), loaded.get("output")
    if not isinstance(raw_source, str) or not isinstance(raw_output, str):
        parser.error(f"批处理清单第 {line_no} 行缺少有效的 source 或 output")
    source = Path(raw_source).resolve()
    output = Path(raw_output).resolve()
    if not source.is_file() or not is_supported_source(source.name):
        parser.error(f"批处理清单第 {line_no} 行 source 不是受支持的现有报告文件")
    modes = _parse_manifest_modes(parser, loaded.get("modes"))
    _validate_modes_for_source(parser, source, modes)
    meta_raw = loaded.get("metadata")
    if meta_raw is not None and not isinstance(meta_raw, str):
        parser.error(f"批处理清单第 {line_no} 行 metadata 必须是文件路径字符串")
    metadata = Path(meta_raw).resolve() if meta_raw else None
    _validate_output_and_metadata(parser, source, output, metadata)
    return _ValidatedItem(
        source=source,
        modes=tuple(modes),
        output=output,
        metadata=metadata,
        include_toc=bool(loaded.get("toc", False)),
        forecast_tables=bool(loaded.get("forecast_tables", False)),
    )


def _validate_batch_collisions(
    parser: argparse.ArgumentParser,
    manifest_path: Path,
    items: Sequence[_ValidatedItem],
    log_path: Path | None,
) -> Path | None:
    protected: list[Path] = [manifest_path, *(item.source for item in items)]
    destinations: list[Path] = []
    for item in items:
        item_dests = [
            item.output,
            *([item.metadata] if item.metadata is not None else []),
        ]
        for dest in item_dests:
            if _collides_any(dest, protected):
                parser.error("批处理输出路径不能覆盖任何输入报告或清单文件")
            if _collides_any(dest, destinations):
                parser.error("批处理各项的输出或元数据文件路径存在冲突")
            destinations.append(dest)
    return _validate_log_path(parser, log_path, [*protected, *destinations])


def _validate_batch_manifest(
    parser: argparse.ArgumentParser,
    manifest_path: Path,
    log_path: Path | None,
) -> tuple[list[_ValidatedItem], Path | None]:
    if not manifest_path.is_file():
        parser.error("--batch-manifest 必须是现有文件")
    try:
        raw_lines = manifest_path.read_text(encoding="utf-8").splitlines()
    except OSError as exc:
        parser.error(f"无法读取批处理清单：{exc}")
    items = [
        _parse_manifest_item(parser, line.strip(), line_no)
        for line_no, line in enumerate(raw_lines, start=1)
        if line.strip()
    ]
    validated_log = _validate_batch_collisions(parser, manifest_path, items, log_path)
    return items, validated_log


def _create_slide_exporter(*, batch: bool = False) -> SlideExporter:
    return create_slide_exporter(batch=batch)


def _create_word_host_factory() -> WordHostFactory:
    return create_word_host_factory()


def _finalize_slide_exporter(
    exporter: SlideExporter | None,
    progress: _CliProgress,
) -> None:
    if exporter is None:
        return
    close_batch = getattr(exporter, "close_batch_session", None)
    if callable(close_batch):
        close_batch(on_log=progress.note)
    wait_cleanup = getattr(exporter, "wait_pending_cleanup", None)
    if callable(wait_cleanup):
        wait_cleanup()


def _run_single_slide(
    source: Path,
    output: Path,
    metadata: Path | None,
    progress: _CliProgress,
    *,
    exporter: SlideExporter | None = None,
) -> None:
    from report_to_wechat.app.slide_pipeline import convert_slides

    output.parent.mkdir(parents=True, exist_ok=True)
    owns_exporter = exporter is None and is_ppt_source(source.name)
    active_exporter = _create_slide_exporter(batch=False) if owns_exporter else exporter
    try:
        result = convert_slides(source, output, progress, exporter=active_exporter)
    finally:
        if owns_exporter:
            _finalize_slide_exporter(active_exporter, progress)
    write_metadata_fail_soft(metadata, result.to_metadata_dict(), progress.note)
    progress.note(f"HTML：{output}")


def _run_single_word(
    request: ConversionRequest,
    progress: _CliProgress,
    *,
    host_factory: WordHostFactory,
) -> None:
    from report_to_wechat.app.word_pipeline import run_word_conversion

    marker = os.environ.get("WECHAT_WORKBENCH_MARKER", "")
    run_word_conversion(
        request,
        marker,
        progress.note,
        host_factory=host_factory,
    )
    progress.note(f"HTML：{request.output_path}")


def _dispatch_validated_item(
    item: _ValidatedItem,
    root: Path,
    progress: _CliProgress,
    exporter: SlideExporter | None,
    word_host_factory: WordHostFactory | None = None,
) -> None:
    if is_slide_source(item.source.name):
        _run_single_slide(
            item.source, item.output, item.metadata, progress, exporter=exporter
        )
        return
    req = ConversionRequest(
        source_path=item.source,
        output_path=item.output,
        metadata_path=item.metadata,
        modes=item.modes,
        include_toc=item.include_toc,
        forecast_tables=item.forecast_tables,
        engine_root=root,
    )
    factory = (
        _create_word_host_factory() if word_host_factory is None else word_host_factory
    )
    _run_single_word(req, progress, host_factory=factory)


def _run_batch_items(
    items: Sequence[_ValidatedItem],
    root: Path,
    log_handle: TextIO | None,
) -> int:
    exporter: SlideExporter | None = None
    word_host_factory: WordHostFactory | None = None
    batch_progress = _CliProgress(log_handle)
    exit_code = 0
    try:
        for item in items:
            if exporter is None and is_ppt_source(item.source.name):
                exporter = _create_slide_exporter(batch=True)
            if word_host_factory is None and not is_slide_source(item.source.name):
                word_host_factory = _create_word_host_factory()
            _dispatch_validated_item(
                item, root, _CliProgress(log_handle), exporter, word_host_factory
            )
    except Exception:  # noqa: BLE001 - CLI top-level traceback boundary
        traceback.print_exc(file=log_handle or sys.stderr)
        exit_code = 1
    finally:
        _finalize_slide_exporter(exporter, batch_progress)
    return exit_code


def main(argv: Sequence[str] | None = None) -> int:
    """Run the conversion worker CLI; returns 0 on success, 1 on conversion error."""
    _configure_utf8_streams()
    parser = _build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)
    root = args.root.resolve()
    if args.batch_manifest is not None:
        batch_items, validated_log = _validate_batch_manifest(
            parser, args.batch_manifest.resolve(), args.log
        )
        single_item: _ValidatedItem | None = None
    else:
        single_item, validated_log = _validate_single_args(parser, args)
        batch_items = []
    log_handle = (
        validated_log.open("w", encoding="utf-8", buffering=1)
        if validated_log is not None
        else None
    )
    try:
        if single_item is None:
            return _run_batch_items(batch_items, root, log_handle)
        _dispatch_validated_item(single_item, root, _CliProgress(log_handle), None)
        return 0
    except Exception:  # noqa: BLE001 - CLI top-level traceback boundary
        traceback.print_exc(file=log_handle or sys.stderr)
        return 1
    finally:
        if log_handle is not None:
            log_handle.close()


if __name__ == "__main__":
    raise SystemExit(main())
