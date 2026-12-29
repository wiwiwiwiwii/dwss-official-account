#!/bin/bash
set -euo pipefail

script_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
project_dir="$(cd -- "$script_dir/../.." && pwd)"
export PATH="$HOME/.cargo/bin:$HOME/.local/bin:$PATH"
export PYTHONDONTWRITEBYTECODE=1

if ! xcrun --find codesign >/dev/null 2>&1; then
    echo '缺少 Xcode Command Line Tools。请先运行：xcode-select --install' >&2
    exit 1
fi
if ! command -v cargo >/dev/null 2>&1; then
    echo '缺少 Rust 工具链（cargo）。请安装 rustup（https://rustup.rs）后重试。' >&2
    exit 1
fi
if ! command -v uv >/dev/null 2>&1; then
    echo '缺少 uv。请先安装 uv 后再打包。' >&2
    exit 1
fi

build_root="${R2WX_BUILD_ROOT:-$HOME/.local/state/r2wx-v4-build}"
mkdir -p "$build_root"
exec uv run --no-project --python 3.12 python -B "$project_dir/packaging/macos/package.py" \
    --build-root "$build_root" "$@"
