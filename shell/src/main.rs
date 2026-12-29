#![cfg_attr(windows, windows_subsystem = "windows")]

fn main() {
    std::hint::black_box(report_to_wechat_shell::identity::VERSION_MARKER.as_ptr());
    std::hint::black_box(report_to_wechat_shell::identity::UPDATER_PUBKEY_MARKER.as_ptr());
    std::process::exit(report_to_wechat_shell::lifecycle::main());
}
