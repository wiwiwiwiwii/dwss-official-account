//! Python 运行时定位：开发模式（`--project` + `--python`）、macOS `.app` 包与 Windows 自解压单 EXE。

use std::path::PathBuf;

use crate::{cli::ShellOptions, layout::Layout, process::RuntimePaths};

pub fn locate_runtime(
    options: &ShellOptions,
    layout: &Layout,
    repair: bool,
    on_progress: &dyn Fn(&str, Option<f64>),
) -> Result<RuntimePaths, String> {
    if let (Some(project), Some(python)) = (&options.project, &options.python) {
        let gui_python = if cfg!(windows) {
            let pyw = python.with_file_name("pythonw.exe");
            if pyw.is_file() { pyw } else { python.clone() }
        } else {
            python.clone()
        };
        let app_dir = if project.join("src").join("report_to_wechat").is_dir()
            || project.join("src").join("app.py").is_file()
        {
            project.join("src")
        } else {
            project.clone()
        };
        return Ok(RuntimePaths {
            python: python.clone(),
            gui_python,
            app_dir,
            resources_dir: None,
            bundled: false,
        });
    }
    #[cfg(target_os = "macos")]
    {
        let _ = (layout, repair, on_progress);
        locate_mac_runtime()
    }
    #[cfg(windows)]
    {
        locate_windows_runtime(layout, repair, on_progress)
    }
    #[cfg(not(any(target_os = "macos", windows)))]
    {
        let _ = (layout, repair, on_progress);
        Err("开发运行请提供 --project <目录> --python <解释器>。".into())
    }
}

#[cfg(target_os = "macos")]
fn locate_mac_runtime() -> Result<RuntimePaths, String> {
    let Some(app_root) = crate::platform::bundle_root() else {
        return Err("开发运行请提供 --project <项目目录> --python <Python 解释器>。".into());
    };
    let resources = app_root.join("Contents").join("Resources");
    if resources.join("bundled.json").is_file() {
        let python = resources.join("python").join("bin").join("python3");
        return Ok(RuntimePaths {
            gui_python: python.clone(),
            python,
            app_dir: resources.join("app"),
            resources_dir: Some(resources),
            bundled: true,
        });
    }
    if let Some(dev_dir) = crate::platform::info_string("R2WXProjectDir") {
        let root = PathBuf::from(dev_dir);
        let python = PathBuf::from(
            crate::platform::info_string("R2WXPython").unwrap_or_else(|| "python3".into()),
        );
        return Ok(RuntimePaths {
            gui_python: python.clone(),
            python,
            app_dir: root.join("src"),
            resources_dir: None,
            bundled: false,
        });
    }
    Err("无法定位应用内的 Python 运行时。".into())
}

#[cfg(windows)]
fn locate_windows_runtime(
    layout: &Layout,
    repair: bool,
    on_progress: &dyn Fn(&str, Option<f64>),
) -> Result<RuntimePaths, String> {
    use std::sync::Mutex;
    use crate::{payload, platform};

    let exe = std::env::current_exe().map_err(|e| e.to_string())?;
    let mut file = std::fs::File::open(&exe).map_err(|e| e.to_string())?;
    let footer = payload::read_footer(&mut file).map_err(|e| e.to_string())?;
    let runtime_root = layout.runtime.clone();
    let throttle = Mutex::new(payload::ProgressThrottle::default());
    let progress = |label: &str, done: u64, total: u64| {
        if throttle.lock().unwrap().admit(std::time::Instant::now(), label, done, total) {
            on_progress(label, payload::progress_fraction(done, total));
        }
    };
    let schedule_cleanup = |current: PathBuf| {
        let root = runtime_root.clone();
        std::thread::spawn(move || payload::cleanup(&root, &current, &platform::PayloadHost));
    };
    let dest = payload::obtain_runtime(
        &exe,
        &footer,
        &layout.runtime,
        repair,
        &platform::PayloadHost,
        &progress,
        &schedule_cleanup,
    )
    .map_err(|e| e.to_string())?;
    Ok(RuntimePaths {
        python: dest.join("python").join("python.exe"),
        gui_python: dest.join("python").join("pythonw.exe"),
        app_dir: dest.join("resources").join("app"),
        resources_dir: Some(dest.join("resources")),
        bundled: true,
    })
}
