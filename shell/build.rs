use std::{env, fs, path::Path};

const COMMANDS: &[&str] = &[
    "retry_connection",
    "copy_rich_html",
    "open_external",
    "apply_update",
];

const DEFAULT_UPDATER_PUBKEY: &str = "RWRSMldYAAAAAWVwXYUMb3v6ByCic04JH+NBKRHeTEcGmHWzpwF3RXBW";

fn parse_app_version(source: &str) -> Option<String> {
    source.lines().find_map(|line| {
        let trimmed = line.trim();
        let rest = trimmed.strip_prefix("APP_VERSION")?.trim_start();
        let rest = rest.strip_prefix('=')?.trim_start();
        let quote = rest.chars().next().filter(|&c| c == '"' || c == '\'')?;
        let inner = &rest[1..];
        let end = inner.find(quote)?;
        let value = inner[..end].trim();
        (!value.is_empty()).then(|| value.to_string())
    })
}

fn read_repository_version(manifest_dir: &Path) -> (String, &'static str) {
    let candidates = [
        (manifest_dir.join("../src/report_to_wechat/__init__.py"), "report_to_wechat/__init__.py"),
        (manifest_dir.join("../src/app.py"), "src/app.py"),
    ];
    for (path, _label) in &candidates {
        println!("cargo:rerun-if-changed={}", path.display());
    }
    for (path, label) in candidates {
        if let Ok(source) = fs::read_to_string(&path) {
            if let Some(version) = parse_app_version(&source) {
                return (version, label);
            }
        }
    }
    panic!("could not find APP_VERSION in ../src/report_to_wechat/__init__.py or ../src/app.py");
}

fn valid_version(version: &str) -> bool {
    let stripped = version.strip_prefix('v').or_else(|| version.strip_prefix('V')).unwrap_or(version);
    let digits = |s: &str| !s.is_empty() && s.bytes().all(|b| b.is_ascii_digit());
    let (core, beta) = if let Some((c, b)) = stripped.split_once(" beta ") {
        (c, Some(b))
    } else if let Some((c, b)) = stripped.split_once("-beta") {
        (c, Some(b))
    } else {
        (stripped, None)
    };
    let parts: Vec<&str> = core.split('.').collect();
    match beta {
        Some(b) => parts.len() == 3 && parts.iter().all(|p| digits(p)) && digits(b),
        None => (parts.len() == 3 || parts.len() == 4) && parts.iter().all(|p| digits(p)),
    }
}

fn manifest_resource(path: &Path) -> String {
    let quoted = path.to_string_lossy().replace('\\', "\\\\").replace('"', "\"\"");
    format!("1 24 \"{quoted}\"")
}

fn resolve_updater_pubkey() -> String {
    let custom_protocol = env::var_os("CARGO_FEATURE_CUSTOM_PROTOCOL").is_some();
    let allow_dev = env::var("R2WX_ALLOW_DEV_PUBKEY").as_deref() == Ok("1");
    let explicit = env::var("R2WX_UPDATER_PUBKEY")
        .ok()
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty());

    let pubkey = match explicit {
        Some(key) => {
            if custom_protocol && key == DEFAULT_UPDATER_PUBKEY && !allow_dev {
                panic!(
                    "custom-protocol build refuses the development updater key without R2WX_ALLOW_DEV_PUBKEY=1"
                );
            }
            key
        }
        None if custom_protocol && !allow_dev => {
            panic!(
                "custom-protocol build requires R2WX_UPDATER_PUBKEY (set R2WX_ALLOW_DEV_PUBKEY=1 for local dev testing)"
            );
        }
        None => {
            if custom_protocol {
                println!("cargo:warning=Using development updater public key (R2WX_ALLOW_DEV_PUBKEY=1)");
            }
            DEFAULT_UPDATER_PUBKEY.to_string()
        }
    };
    assert!(
        pubkey.starts_with("RW") && pubkey.len() >= 50 && pubkey.is_ascii(),
        "invalid minisign updater public key"
    );
    pubkey
}

fn main() {
    let manifest_dir = Path::new(&env::var("CARGO_MANIFEST_DIR").unwrap()).to_path_buf();
    println!("cargo:rerun-if-env-changed=R2WX_BUILD_VERSION");
    println!("cargo:rerun-if-env-changed=R2WX_UPDATER_PUBKEY");
    println!("cargo:rerun-if-env-changed=R2WX_ALLOW_DEV_PUBKEY");

    let (repo_version, repo_source) = read_repository_version(&manifest_dir);
    let (version, source) = match env::var("R2WX_BUILD_VERSION") {
        Ok(value) if !value.trim().is_empty() => {
            let v = value.trim().to_string();
            assert!(valid_version(&v), "invalid R2WX_BUILD_VERSION: {v}");
            (v, "override")
        }
        _ => (repo_version, repo_source),
    };
    let display = if version.starts_with('v') || version.starts_with('V') {
        version.clone()
    } else {
        format!("v{}", version.replace('-', " "))
    };
    let pubkey = resolve_updater_pubkey();

    println!("cargo:rustc-env=R2WX_VERSION={version}");
    println!("cargo:rustc-env=R2WX_VERSION_DISPLAY={display}");
    println!("cargo:rustc-env=R2WX_VERSION_SOURCE={source}");
    println!("cargo:rustc-env=R2WX_EMBEDDED_UPDATER_PUBKEY={pubkey}");

    let windows_manifest = manifest_dir.join("windows/ReportToWeChat.manifest");
    assert!(windows_manifest.is_file(), "missing {}", windows_manifest.display());
    println!("cargo:rerun-if-changed={}", windows_manifest.display());

    let windows = tauri_build::WindowsAttributes::new_without_app_manifest()
        .append_rc_content(manifest_resource(&windows_manifest));
    let attributes = tauri_build::Attributes::new()
        .windows_attributes(windows)
        .app_manifest(tauri_build::AppManifest::new().commands(COMMANDS));
    tauri_build::try_build(attributes).expect("tauri-build");
}
