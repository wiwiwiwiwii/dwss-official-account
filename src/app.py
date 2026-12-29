"""Thin CLI entrypoint forwarding `--worker` early (W6) and all other calls to `app.cli`."""

from __future__ import annotations

import sys
from pathlib import Path

_SRC_DIR = str(Path(__file__).resolve().parent)
if _SRC_DIR not in sys.path:
    sys.path.insert(0, _SRC_DIR)


def _run_entry() -> int:
    if "--worker" in sys.argv[1:]:
        from report_to_wechat.app.worker_cli import main as worker_main

        worker_args = [arg for arg in sys.argv[1:] if arg != "--worker"]
        return worker_main(worker_args)
    from report_to_wechat.app.cli import main as cli_main

    return cli_main()


if __name__ == "__main__":
    raise SystemExit(_run_entry())
