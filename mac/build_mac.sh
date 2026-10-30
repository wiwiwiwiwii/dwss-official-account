#!/bin/bash
set -euo pipefail

install_dependencies=false
case "${1:-}" in
  --install-dependencies)
    install_dependencies=true
    shift
    ;;
  --help|-h)
    printf 'Usage: %s [--install-dependencies]\n' "$0"
    exit 0
    ;;
  "") ;;
  *)
    printf 'Unknown option: %s\nUsage: %s [--install-dependencies]\n' "$1" "$0" >&2
    exit 2
    ;;
esac
if [ "$#" -ne 0 ]; then
  printf 'Usage: %s [--install-dependencies]\n' "$0" >&2
  exit 2
fi

mac_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
workspace_dir="$(cd -- "$mac_dir/.." && pwd)"
build_dir="$mac_dir/.build-output"
build_python="$mac_dir/.build-venv/bin/python"
mkdir -p "$build_dir/tmp"
export PYTHONDONTWRITEBYTECODE=1
export PIP_CACHE_DIR="$build_dir/pip-cache"
export XDG_CACHE_HOME="$build_dir/cache"
export PYINSTALLER_CONFIG_DIR="$build_dir/pyinstaller-config"
export TMPDIR="$build_dir/tmp"

if [ "$install_dependencies" = true ]; then
  if [ ! -x "$build_python" ]; then
    python3.12 -m venv "$mac_dir/.build-venv"
  fi
  "$build_python" "$mac_dir/build_support.py" requirements \
    "$workspace_dir/src/requirements-build.txt" "$build_dir/requirements-mac.txt"
  if ! "$build_python" -m pip install --index-url https://pypi.org/simple \
    -r "$build_dir/requirements-mac.txt"; then
    "$build_python" -m pip install --index-url https://pypi.tuna.tsinghua.edu.cn/simple \
      -r "$build_dir/requirements-mac.txt"
  fi
fi

if [ ! -x "$build_python" ]; then
  printf 'Run build_mac.sh --install-dependencies first.\n' >&2
  exit 1
fi

WORKBENCH_APP_NAME="$("$build_python" "$mac_dir/build_support.py" app-name "$workspace_dir/src/app.py")"
export WORKBENCH_APP_NAME
unset WORKBENCH_ICNS
icon_source="$workspace_dir/src/assets/app-icon.png"
if [ -f "$icon_source" ]; then
  iconset_dir="$build_dir/app-icon.iconset"
  mkdir -p "$iconset_dir"
  for size in 16 32 128 256 512; do
    sips -z "$size" "$size" "$icon_source" --out "$iconset_dir/icon_${size}x${size}.png" >/dev/null
    retina_size=$((size * 2))
    sips -z "$retina_size" "$retina_size" "$icon_source" \
      --out "$iconset_dir/icon_${size}x${size}@2x.png" >/dev/null
  done
  if iconutil -c icns "$iconset_dir" -o "$build_dir/app-icon.icns"; then
    export WORKBENCH_ICNS="$build_dir/app-icon.icns"
  else
    printf 'Warning: iconutil failed; building without a custom icon.\n' >&2
  fi
fi

"$build_python" -m PyInstaller --noconfirm \
  --distpath "$mac_dir/release" --workpath "$build_dir/pyi" \
  "$mac_dir/workbench-mac.spec"

app_path="$mac_dir/release/$WORKBENCH_APP_NAME.app"
# COLLECT 的 onedir 中间目录已整体收进 .app，不留在 release/
rm -rf "$mac_dir/release/$WORKBENCH_APP_NAME"
zip_path="$mac_dir/release/$WORKBENCH_APP_NAME.zip"
codesign --force --deep --sign - "$app_path"
codesign --verify --deep "$app_path"
ditto -c -k --keepParent "$app_path" "$zip_path"
executable_name="$(/usr/libexec/PlistBuddy -c 'Print :CFBundleExecutable' "$app_path/Contents/Info.plist")"
printf '\nMain executable SHA256 (not the .app directory):\n'
shasum -a 256 "$app_path/Contents/MacOS/$executable_name"
printf '\nZIP SHA256:\n'
shasum -a 256 "$zip_path"
