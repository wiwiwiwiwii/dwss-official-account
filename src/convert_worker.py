"""Thin worker CLI entrypoint delegating to `report_to_wechat.app.worker_cli`."""

from __future__ import annotations

import sys
from pathlib import Path

_SRC_DIR = str(Path(__file__).resolve().parent)
if _SRC_DIR not in sys.path:
    sys.path.insert(0, _SRC_DIR)

from report_to_wechat.app.worker_cli import main  # noqa: E402

if __name__ == "__main__":
    raise SystemExit(main())
