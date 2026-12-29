"""Fail-soft worker metadata JSON persistence shared by Word and slide pipelines."""

from __future__ import annotations

import json
from collections.abc import Mapping
from pathlib import Path

from report_to_wechat.app.ports import LogCallback


def write_metadata_fail_soft(
    metadata: Path | None,
    payload: Mapping[str, str | int | bool],
    on_log: LogCallback,
) -> str | None:
    """Write worker metadata JSON fail-softly; log and return warning text on `OSError`."""
    if metadata is None:
        return None
    try:
        metadata.parent.mkdir(parents=True, exist_ok=True)
        metadata.write_text(
            json.dumps(dict(payload), ensure_ascii=False), encoding="utf-8"
        )
    except OSError as exc:
        warning = (
            "  [warn] 标题等信息未能写出：标题请手动填写，"
            f"自检与文末三表的处理情况无法显示（{exc}）"
        )
        on_log(warning)
        return warning
    return None
