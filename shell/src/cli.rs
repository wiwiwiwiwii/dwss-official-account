//! 命令行参数解析：保留 v3 全部参数并新增 `--update-handoff`。

use std::path::{Path, PathBuf};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Platform {
    Mac,
    Windows,
    Other,
}

impl Platform {
    pub const fn current() -> Self {
        if cfg!(target_os = "macos") {
            Self::Mac
        } else if cfg!(windows) {
            Self::Windows
        } else {
            Self::Other
        }
    }
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct HandoffArgs {
    pub ready_signal: PathBuf,
    pub old_path: PathBuf,
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ShellOptions {
    pub port: Option<u16>,
    pub ready_file: Option<PathBuf>,
    pub engine_root: Option<PathBuf>,
    pub no_update_check: bool,
    pub remote_debugging_port: Option<u16>,
    pub project: Option<PathBuf>,
    pub python: Option<PathBuf>,
    pub handoff: Option<HandoffArgs>,
    pub sources: Vec<PathBuf>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum CliAction {
    /// `--help`/`--version`/`--export-maintenance`/`--worker`：直接附着控制台转发给 Python。
    ForwardCli(Vec<String>),
    /// `--browser` 或 `--no-browser`：跳过桌面窗口，按原浏览器/无界面模式运行 Python。
    RunBrowser(Vec<String>, ShellOptions),
    /// 默认桌面模式：启动 Tauri 窗口并托管 `--shell-mode` 后端。
    RunShell(ShellOptions),
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct CliError {
    pub message: String,
    pub exit_code: i32,
}

impl CliError {
    fn usage(message: impl Into<String>) -> Self {
        Self { message: message.into(), exit_code: 2 }
    }
}

fn is_forward_only_flag(arg: &str) -> bool {
    matches!(arg, "--help" | "-h" | "/?" | "--version" | "-V" | "--worker")
        || arg == "--export-maintenance"
        || arg.starts_with("--export-maintenance=")
}

fn is_forward_path_flag(flag: &str) -> bool {
    matches!(
        flag,
        "--export-maintenance"
            | "--ready-file"
            | "--engine-root"
            | "--root"
            | "--log"
            | "--source"
            | "--output"
            | "--metadata"
            | "--meta"
            | "--batch-manifest"
    )
}

fn is_forward_value_flag(flag: &str) -> bool {
    matches!(flag, "--port" | "--remote-debugging-port" | "--modes")
}

fn normalize_forward_args(args: &[String], cwd: &Path) -> Vec<String> {
    let mut out = Vec::with_capacity(args.len());
    let mut iter = args.iter();
    let mut after_double_dash = false;
    while let Some(arg) = iter.next() {
        if after_double_dash {
            out.push(resolve_path(arg, cwd).to_string_lossy().into_owned());
            continue;
        }
        if arg == "--" {
            after_double_dash = true;
            out.push(arg.clone());
            continue;
        }
        if arg == "/?" {
            out.push("--help".to_string());
            continue;
        }
        if is_forward_path_flag(arg) {
            out.push(arg.clone());
            if let Some(val) = iter.next() {
                out.push(resolve_path(val, cwd).to_string_lossy().into_owned());
            }
            continue;
        }
        if let Some((flag, val)) = arg.split_once('=') {
            if is_forward_path_flag(flag) {
                let resolved = resolve_path(val, cwd);
                out.push(format!("{flag}={}", resolved.to_string_lossy()));
                continue;
            }
        }
        if is_forward_value_flag(arg) {
            out.push(arg.clone());
            if let Some(val) = iter.next() {
                out.push(val.clone());
            }
            continue;
        }
        if arg.starts_with('-') {
            out.push(arg.clone());
        } else {
            out.push(resolve_path(arg, cwd).to_string_lossy().into_owned());
        }
    }
    out
}

fn resolve_path(raw: &str, cwd: &Path) -> PathBuf {
    let path = PathBuf::from(raw);
    if path.is_absolute() { path } else { cwd.join(path) }
}

fn take_value<'a>(
    flag: &str,
    inline: Option<&'a str>,
    iter: &mut std::slice::Iter<'a, String>,
) -> Result<&'a str, CliError> {
    if let Some(value) = inline {
        return Ok(value);
    }
    iter.next()
        .map(String::as_str)
        .ok_or_else(|| CliError::usage(format!("参数 {flag} 缺少取值。")))
}

fn parse_u16_flag(flag: &str, raw: &str) -> Result<u16, CliError> {
    raw.parse::<u16>()
        .map_err(|_| CliError::usage(format!("参数 {flag} 需要 0–65535 的端口整数：{raw}")))
}

fn is_recognized_shell_option(flag: &str) -> bool {
    matches!(
        flag,
        "--browser"
            | "--no-browser"
            | "--no-update-check"
            | "--port"
            | "--remote-debugging-port"
            | "--ready-file"
            | "--engine-root"
            | "--project"
            | "--python"
            | "--update-handoff"
    )
}

fn split_flag(arg: &str) -> (&str, Option<&str>) {
    if let Some((flag, value)) = arg.split_once('=') {
        if is_recognized_shell_option(flag) {
            return (flag, Some(value));
        }
    }
    (arg, None)
}

struct ParseState {
    options: ShellOptions,
    browser: bool,
    no_browser: bool,
    raw_passthrough: Vec<String>,
}

pub fn parse(args: &[String], cwd: &Path) -> Result<CliAction, CliError> {
    if args.iter().any(|arg| is_forward_only_flag(arg)) {
        return Ok(CliAction::ForwardCli(normalize_forward_args(args, cwd)));
    }
    let mut state = ParseState {
        options: ShellOptions::default(),
        browser: false,
        no_browser: false,
        raw_passthrough: Vec::new(),
    };
    let mut iter = args.iter();
    while let Some(arg) = iter.next() {
        apply_arg(arg, &mut iter, cwd, &mut state)?;
    }
    validate_options(&state.options, state.browser, state.no_browser)?;
    if state.browser || state.no_browser {
        let mut forward = Vec::with_capacity(state.raw_passthrough.len() + 1);
        forward.push(if state.browser { "--browser".into() } else { "--no-browser".into() });
        forward.extend(state.raw_passthrough);
        return Ok(CliAction::RunBrowser(forward, state.options));
    }
    Ok(CliAction::RunShell(state.options))
}

fn apply_arg<'a>(
    arg: &'a str,
    iter: &mut std::slice::Iter<'a, String>,
    cwd: &Path,
    state: &mut ParseState,
) -> Result<(), CliError> {
    let (flag, inline) = split_flag(arg);
    match flag {
        "--browser" => {
            if inline.is_some() {
                return Err(CliError::usage("参数 --browser 不接受赋值。"));
            }
            state.browser = true;
        }
        "--no-browser" => {
            if inline.is_some() {
                return Err(CliError::usage("参数 --no-browser 不接受赋值。"));
            }
            state.no_browser = true;
        }
        "--no-update-check" => {
            if inline.is_some() {
                return Err(CliError::usage("参数 --no-update-check 不接受赋值。"));
            }
            state.options.no_update_check = true;
            state.raw_passthrough.push("--no-update-check".to_string());
        }
        "--port" | "--remote-debugging-port" => apply_port_flag(flag, inline, iter, state)?,
        "--ready-file" | "--engine-root" | "--project" | "--python" => apply_path_flag(flag, inline, iter, cwd, state)?,
        "--update-handoff" => {
            let ready = take_value("--update-handoff", inline, iter)?;
            let old = take_value("--update-handoff", None, iter)?;
            state.options.handoff = Some(HandoffArgs {
                ready_signal: resolve_path(ready, cwd),
                old_path: resolve_path(old, cwd),
            });
        }
        other if other.starts_with('-') => {
            return Err(CliError::usage(format!("未知参数：{other}（使用 --help 查看说明）")));
        }
        source => {
            let path = resolve_path(source, cwd);
            state.raw_passthrough.push(path.to_string_lossy().into_owned());
            state.options.sources.push(path);
        }
    }
    Ok(())
}

fn apply_port_flag<'a>(
    flag: &str,
    inline: Option<&'a str>,
    iter: &mut std::slice::Iter<'a, String>,
    state: &mut ParseState,
) -> Result<(), CliError> {
    let port = parse_u16_flag(flag, take_value(flag, inline, iter)?)?;
    if flag == "--port" {
        state.options.port = Some(port);
        state.raw_passthrough.extend(["--port".into(), port.to_string()]);
    } else {
        state.options.remote_debugging_port = Some(port);
    }
    Ok(())
}

fn apply_path_flag<'a>(
    flag: &str,
    inline: Option<&'a str>,
    iter: &mut std::slice::Iter<'a, String>,
    cwd: &Path,
    state: &mut ParseState,
) -> Result<(), CliError> {
    let path = resolve_path(take_value(flag, inline, iter)?, cwd);
    match flag {
        "--ready-file" => {
            state.raw_passthrough.extend(["--ready-file".into(), path.to_string_lossy().into_owned()]);
            state.options.ready_file = Some(path);
        }
        "--engine-root" => {
            state.raw_passthrough.extend(["--engine-root".into(), path.to_string_lossy().into_owned()]);
            state.options.engine_root = Some(path);
        }
        "--project" => state.options.project = Some(path),
        "--python" => state.options.python = Some(path),
        _ => {}
    }
    Ok(())
}

fn validate_options(options: &ShellOptions, browser: bool, no_browser: bool) -> Result<(), CliError> {
    if browser && no_browser {
        return Err(CliError::usage("--browser 与 --no-browser 不能同时使用。"));
    }
    if options.project.is_some() != options.python.is_some() {
        return Err(CliError::usage("--project 与 --python 必须成对提供。"));
    }
    Ok(())
}

/// 生成 Windows 缺失 WebView2 回退至默认浏览器时的后端参数列表。
pub fn browser_fallback_args(options: &ShellOptions) -> Vec<String> {
    let mut args = vec!["--browser".to_string()];
    if let Some(port) = options.port {
        args.extend(["--port".into(), port.to_string()]);
    }
    if let Some(ready) = &options.ready_file {
        args.extend(["--ready-file".into(), ready.to_string_lossy().into_owned()]);
    }
    if let Some(root) = &options.engine_root {
        args.extend(["--engine-root".into(), root.to_string_lossy().into_owned()]);
    }
    if options.no_update_check {
        args.push("--no-update-check".into());
    }
    for src in &options.sources {
        args.push(src.to_string_lossy().into_owned());
    }
    args
}

/// 生成传给受管 Python 后端（`--shell-mode`）的参数列表。
pub fn backend_args(options: &ShellOptions, shell_ready_file: &Path) -> Vec<String> {
    let mut args = vec![
        "--shell-mode".to_string(),
        "--no-browser".to_string(),
        "--ready-file".to_string(),
        shell_ready_file.to_string_lossy().into_owned(),
    ];
    if let Some(port) = options.port {
        args.extend(["--port".into(), port.to_string()]);
    }
    if let Some(root) = &options.engine_root {
        args.extend(["--engine-root".into(), root.to_string_lossy().into_owned()]);
    }
    if options.no_update_check {
        args.push("--no-update-check".into());
    }
    for source in &options.sources {
        args.push(source.to_string_lossy().into_owned());
    }
    args
}

#[cfg(test)]
mod tests {
    use super::*;

    fn s(items: &[&str]) -> Vec<String> {
        items.iter().map(|v| (*v).to_string()).collect()
    }

    fn joined(base: &Path, rel: &str) -> String {
        base.join(rel).to_string_lossy().into_owned()
    }

    #[test]
    fn forwards_cli_only_flags_to_python() {
        let cwd = Path::new("/work");
        let out = joined(cwd, "out");
        let out_dir = format!("--export-maintenance={}", joined(cwd, "out/dir"));
        let w_log = joined(cwd, "w.log");
        let doc = joined(cwd, "a=1.docx");
        assert_eq!(parse(&s(&["/?"]), cwd).unwrap(), CliAction::ForwardCli(s(&["--help"])));
        assert_eq!(parse(&s(&["-V"]), cwd).unwrap(), CliAction::ForwardCli(s(&["-V"])));
        assert_eq!(
            parse(&s(&["--export-maintenance", "out"]), cwd).unwrap(),
            CliAction::ForwardCli(s(&["--export-maintenance", &out]))
        );
        assert_eq!(
            parse(&s(&["--export-maintenance=out/dir"]), cwd).unwrap(),
            CliAction::ForwardCli(s(&[&out_dir]))
        );
        assert_eq!(
            parse(&s(&["--worker", "--log", "w.log", "--modes", "auto", "a=1.docx"]), cwd).unwrap(),
            CliAction::ForwardCli(s(&["--worker", "--log", &w_log, "--modes", "auto", &doc]))
        );
    }

    #[test]
    fn preserves_positional_filenames_containing_equals() {
        let cwd = Path::new("/work");
        let CliAction::RunShell(opts) = parse(&s(&["report=final.pdf", "--port=8765"]), cwd).unwrap() else {
            panic!("expected RunShell");
        };
        assert_eq!(opts.port, Some(8765));
        assert_eq!(opts.sources, vec![cwd.join("report=final.pdf")]);
        assert!(parse(&s(&["--browser=true"]), cwd).is_err());
    }

    #[test]
    fn parses_browser_and_no_browser_modes() {
        let cwd = Path::new("/work");
        let a_pdf = joined(cwd, "a.pdf");
        let CliAction::RunBrowser(fwd, opts) = parse(&s(&["--browser", "--port", "8765", "a.pdf"]), cwd).unwrap() else {
            panic!("expected RunBrowser");
        };
        assert_eq!(fwd, s(&["--browser", "--port", "8765", &a_pdf]));
        assert_eq!(opts.port, Some(8765));
        assert_eq!(opts.sources, vec![cwd.join("a.pdf")]);
        assert!(parse(&s(&["--browser", "--no-browser"]), cwd).is_err());
    }

    #[test]
    fn parses_update_handoff_and_backend_args() {
        let cwd = Path::new("/work");
        let doc = joined(cwd, "doc.docx");
        let CliAction::RunShell(opts) = parse(
            &s(&["--update-handoff", "sig.ready", "/Applications/Old.app", "--no-update-check", "doc.docx"]),
            cwd,
        )
        .unwrap() else {
            panic!("expected RunShell");
        };
        assert_eq!(
            opts.handoff,
            Some(HandoffArgs {
                ready_signal: cwd.join("sig.ready"),
                old_path: PathBuf::from("/Applications/Old.app"),
            })
        );
        let ready = PathBuf::from("/tmp").join("r.json");
        let ready_str = ready.to_string_lossy().into_owned();
        let args = backend_args(&opts, &ready);
        assert_eq!(
            args,
            s(&["--shell-mode", "--no-browser", "--ready-file", &ready_str, "--no-update-check", &doc])
        );
    }

    #[test]
    fn rejects_unknown_flags_and_unpaired_dev_flags() {
        let cwd = Path::new("/work");
        assert!(parse(&s(&["--unknown"]), cwd).is_err());
        assert!(parse(&s(&["--project", "/repo"]), cwd).is_err());
        assert!(parse(&s(&["--port", "abc"]), cwd).is_err());
    }

    #[test]
    fn browser_fallback_args_preserves_port_ready_engine_and_sources() {
        let cwd = Path::new("/work");
        let r_json = joined(cwd, "r.json");
        let eng = joined(cwd, "eng");
        let a_pdf = joined(cwd, "a.pdf");
        let CliAction::RunShell(opts) = parse(
            &s(&["--port", "9090", "--ready-file", "r.json", "--engine-root", "eng", "--no-update-check", "a.pdf"]),
            cwd,
        )
        .unwrap() else {
            panic!("expected RunShell");
        };
        assert_eq!(
            browser_fallback_args(&opts),
            s(&["--browser", "--port", "9090", "--ready-file", &r_json, "--engine-root", &eng, "--no-update-check", &a_pdf])
        );
    }
}
