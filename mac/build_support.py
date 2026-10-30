import argparse
import ast
from pathlib import Path
import re

# 只在 Windows 用到的包：Word/PowerPoint COM（pywin32）与独立窗口（pywebview 及其 WinForms 后端 pythonnet、clr_loader）；
# Mac 版用默认浏览器，不导入 webview
WINDOWS_ONLY = re.compile(r"(?i)^(?:pywin32|pywebview|pythonnet|clr[_-]loader)(?:\s|[<>=!~;\[]|$)")


def app_name(source):
    tree = ast.parse(source.read_text(encoding="utf-8"))
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(
            isinstance(target, ast.Name) and target.id == "APP_VERSION"
            for target in node.targets
        ):
            version = ast.literal_eval(node.value)
            break
    else:
        raise ValueError("APP_VERSION not found in app.py")
    match = re.fullmatch(r"v(\d+)\.(\d+)\.(\d+)(?: beta (\d+))?", version)
    if not match:
        raise ValueError(f"Unsupported APP_VERSION: {version!r}")
    major, minor, patch, beta = match.groups()
    tag = f"v{major}_{minor}"
    if patch != "0":
        tag += f"_{patch}"
    if beta:
        tag += f"_beta{beta}"
    return f"报告转公众号{tag}"


def requirements(source, parents=()):
    source = source.resolve()
    if source in parents:
        raise ValueError(f"Recursive requirements include: {source}")
    for raw_line in source.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        include = re.fullmatch(r"(?:-r\s*|--requirement(?:\s+|=))(.+)", line)
        if include:
            target = include.group(1).split(" #", 1)[0].strip().strip("\"'")
            yield from requirements(source.parent / target, (*parents, source))
        elif not WINDOWS_ONLY.match(line):
            yield raw_line


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("command", choices=("app-name", "requirements"))
    parser.add_argument("source", type=Path)
    parser.add_argument("output", nargs="?", type=Path)
    args = parser.parse_args()
    if args.command == "app-name":
        print(app_name(args.source))
    else:
        if args.output is None:
            parser.error("requirements needs an output path")
        args.output.write_text("\n".join(requirements(args.source)) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
