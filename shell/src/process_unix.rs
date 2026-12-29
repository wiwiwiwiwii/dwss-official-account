//! Unix/macOS 后端进程隔离与进程树终止。

use std::{
    io,
    os::unix::process::CommandExt,
    process::{Child, Command},
};

#[derive(Default)]
pub struct Tree {
    group: Option<u32>,
}

pub fn spawn(mut command: Command) -> io::Result<(Child, Tree)> {
    let limit = open_file_limit();
    // SAFETY: pre_exec 仅调用 async-signal-safe 的 setsid / fcntl / close。
    unsafe {
        command.pre_exec(move || {
            if libc::setsid() < 0 {
                return Err(io::Error::last_os_error());
            }
            for fd in 3..limit {
                let flags = libc::fcntl(fd, libc::F_GETFD);
                if flags >= 0 && (flags & libc::FD_CLOEXEC) == 0 {
                    libc::close(fd);
                }
            }
            Ok(())
        });
    }
    let child = command.spawn()?;
    let group = Some(child.id());
    Ok((child, Tree { group }))
}

fn open_file_limit() -> i32 {
    let mut limit = libc::rlimit { rlim_cur: 0, rlim_max: 0 };
    // SAFETY: 有效 rlimit 指针。
    let ok = unsafe { libc::getrlimit(libc::RLIMIT_NOFILE, &mut limit) } == 0;
    if ok && limit.rlim_cur != libc::RLIM_INFINITY {
        (limit.rlim_cur as i64).clamp(256, 65536) as i32
    } else {
        65536
    }
}

pub fn terminate(tree: &mut Tree, root: u32, force: bool) {
    let signal = if force { libc::SIGKILL } else { libc::SIGTERM };
    // SAFETY: 向外壳拉起的进程组与根进程发送信号。
    unsafe {
        if let Some(group) = tree.group {
            libc::kill(-(group as i32), signal);
        }
        libc::kill(root as i32, signal);
    }
}

pub fn alive(pid: u32) -> bool {
    // SAFETY: 信号 0 仅检查进程存在性。
    let ok = unsafe { libc::kill(pid as i32, 0) == 0 };
    ok || io::Error::last_os_error().raw_os_error() == Some(libc::EPERM)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn spawns_and_terminates_child_in_own_session() {
        let mut cmd = Command::new("/bin/sleep");
        cmd.arg("30");
        let (mut child, mut tree) = spawn(cmd).unwrap();
        let pid = child.id();
        assert!(alive(pid));
        terminate(&mut tree, pid, true);
        let _ = child.wait();
    }
}
