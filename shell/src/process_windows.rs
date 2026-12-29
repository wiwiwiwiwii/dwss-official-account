//! Windows 后端进程作业管理与回环 TCP 监听查表。
//! 作业对象设置 `JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`，并在正常退出时等待 `/api/shutdown`
//! 完成 Word/PowerPoint 收尾后才释放 `Tree`（关闭作业句柄）。

use std::{
    io,
    os::windows::{io::AsRawHandle, process::CommandExt},
    process::{Child, Command},
};

use windows::Win32::{
    Foundation::{CloseHandle, HANDLE, WAIT_TIMEOUT},
    NetworkManagement::IpHelper::{GetExtendedTcpTable, MIB_TCPTABLE_OWNER_PID, TCP_TABLE_OWNER_PID_LISTENER},
    Networking::WinSock::AF_INET,
    System::{
        Diagnostics::ToolHelp::{CreateToolhelp32Snapshot, Thread32First, Thread32Next, TH32CS_SNAPTHREAD, THREADENTRY32},
        JobObjects::{
            AssignProcessToJobObject, CreateJobObjectW, JobObjectExtendedLimitInformation, SetInformationJobObject,
            TerminateJobObject, JOBOBJECT_EXTENDED_LIMIT_INFORMATION, JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE,
        },
        Threading::{
            OpenProcess, OpenThread, ResumeThread, TerminateProcess, WaitForSingleObject,
            PROCESS_SYNCHRONIZE, PROCESS_TERMINATE, THREAD_SUSPEND_RESUME,
        },
    },
};

const CREATE_SUSPENDED: u32 = 0x0000_0004;
const CREATE_NEW_PROCESS_GROUP: u32 = 0x0000_0200;
const CREATE_BREAKAWAY_FROM_JOB: u32 = 0x0100_0000;
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

struct Owned(HANDLE);
unsafe impl Send for Owned {}
impl Drop for Owned {
    fn drop(&mut self) {
        if !self.0.is_invalid() {
            // SAFETY: 由本模块创建的句柄。
            unsafe {
                let _ = CloseHandle(self.0);
            }
        }
    }
}

#[derive(Default)]
pub struct Tree {
    job: Option<Owned>,
}

fn create_kill_on_close_job() -> io::Result<Owned> {
    // SAFETY: 创建匿名作业并设置 KILL_ON_JOB_CLOSE。
    unsafe {
        let handle = CreateJobObjectW(None, None).map_err(io::Error::other)?;
        let owned = Owned(handle);
        let mut info = JOBOBJECT_EXTENDED_LIMIT_INFORMATION::default();
        info.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
        SetInformationJobObject(
            owned.0,
            JobObjectExtendedLimitInformation,
            (&info as *const JOBOBJECT_EXTENDED_LIMIT_INFORMATION).cast(),
            std::mem::size_of::<JOBOBJECT_EXTENDED_LIMIT_INFORMATION>() as u32,
        )
        .map_err(io::Error::other)?;
        Ok(owned)
    }
}

pub fn spawn(mut command: Command) -> io::Result<(Child, Tree)> {
    let job = create_kill_on_close_job()?;
    let base_flags = CREATE_SUSPENDED | CREATE_NO_WINDOW | CREATE_NEW_PROCESS_GROUP;
    command.creation_flags(base_flags | CREATE_BREAKAWAY_FROM_JOB);
    let mut child = match command.spawn() {
        Ok(child) => child,
        Err(err) if err.raw_os_error() == Some(5) => {
            command.creation_flags(base_flags);
            command.spawn()?
        }
        Err(err) => return Err(err),
    };
    let process = HANDLE(child.as_raw_handle());
    // SAFETY: 句柄有效；挂起状态下加入作业后再恢复主线程。
    let attached = unsafe { AssignProcessToJobObject(job.0, process) }
        .map_err(io::Error::other)
        .and_then(|_| resume_threads(child.id()));
    if let Err(err) = attached {
        let _ = child.kill();
        let _ = child.wait();
        return Err(err);
    }
    Ok((child, Tree { job: Some(job) }))
}

fn resume_threads(pid: u32) -> io::Result<()> {
    // SAFETY: 枚举并恢复属于 pid 的挂起线程。
    unsafe {
        let snapshot = Owned(CreateToolhelp32Snapshot(TH32CS_SNAPTHREAD, 0).map_err(io::Error::other)?);
        let mut entry = THREADENTRY32 {
            dwSize: std::mem::size_of::<THREADENTRY32>() as u32,
            ..Default::default()
        };
        let mut more = Thread32First(snapshot.0, &mut entry).is_ok();
        let mut resumed = 0usize;
        while more {
            if entry.th32OwnerProcessID == pid {
                let thread = Owned(
                    OpenThread(THREAD_SUSPEND_RESUME, false, entry.th32ThreadID).map_err(io::Error::other)?,
                );
                if ResumeThread(thread.0) == u32::MAX {
                    return Err(io::Error::last_os_error());
                }
                resumed += 1;
            }
            more = Thread32Next(snapshot.0, &mut entry).is_ok();
        }
        if resumed == 0 {
            return Err(io::Error::other("无法恢复后端主线程"));
        }
    }
    Ok(())
}

pub fn terminate(tree: &mut Tree, root: u32, _force: bool) {
    if let Some(job) = tree.job.as_ref() {
        // SAFETY: 有效作业句柄。
        let _ = unsafe { TerminateJobObject(job.0, 1) };
        return;
    }
    // SAFETY: 无作业句柄时兜底终止根进程。
    unsafe {
        if let Ok(proc) = OpenProcess(PROCESS_TERMINATE, false, root) {
            let owned = Owned(proc);
            let _ = TerminateProcess(owned.0, 1);
        }
    }
}

pub fn alive(pid: u32) -> bool {
    // SAFETY: 非阻塞查询进程状态。
    unsafe {
        let Ok(proc) = OpenProcess(PROCESS_SYNCHRONIZE, false, pid) else {
            return false;
        };
        let owned = Owned(proc);
        WaitForSingleObject(owned.0, 0) == WAIT_TIMEOUT
    }
}

const LOOPBACK: u32 = 0x0100_007f;
const ANY: u32 = 0;

pub fn port_listened(port: u16) -> Result<bool, u32> {
    let rows = listeners()?;
    Ok(rows.iter().any(|&(addr, local)| local == port && (addr == LOOPBACK || addr == ANY)))
}

fn listeners() -> Result<Vec<(u32, u16)>, u32> {
    const INSUFFICIENT_BUFFER: u32 = 122;
    let mut size = 0u32;
    // SAFETY: 先查表长。
    let res = unsafe {
        GetExtendedTcpTable(None, &mut size, false, AF_INET.0 as u32, TCP_TABLE_OWNER_PID_LISTENER, 0)
    };
    if res != 0 && res != INSUFFICIENT_BUFFER {
        return Err(res);
    }
    for _ in 0..3 {
        let mut buffer = vec![0u8; size as usize + 1024];
        // SAFETY: 缓冲区尺寸与 size 匹配。
        let res = unsafe {
            GetExtendedTcpTable(
                Some(buffer.as_mut_ptr().cast()),
                &mut size,
                false,
                AF_INET.0 as u32,
                TCP_TABLE_OWNER_PID_LISTENER,
                0,
            )
        };
        if res == INSUFFICIENT_BUFFER {
            continue;
        }
        if res != 0 {
            return Err(res);
        }
        // SAFETY: 系统填写的表头与行数组。
        let table = unsafe { &*(buffer.as_ptr() as *const MIB_TCPTABLE_OWNER_PID) };
        let rows = unsafe { std::slice::from_raw_parts(table.table.as_ptr(), table.dwNumEntries as usize) };
        return Ok(rows.iter().map(|row| (row.dwLocalAddr, u16::from_be(row.dwLocalPort as u16))).collect());
    }
    Err(INSUFFICIENT_BUFFER)
}
