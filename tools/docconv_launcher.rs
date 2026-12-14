//! docconv 轻量启动器（ADR-019）。
//!
//! 双击无黑框：本程序是 Windows GUI 子系统，自身不创建控制台；
//! 无参数时拉起 runtime/pythonw.exe -m docconv.gui。
//! 带参数时拉起 runtime/python.exe -m docconv.cli 并透传退出码，
//! 子进程继承本进程的 stdio，所以从 cmd 调用时输出/重定向都正常。
//!
//! 不用 PyInstaller：自解压 100+ MB 且 Defender 误报（ADR-013）。
//! 不用 cargo / 外部 crate：只用两个 Win32 API，rustc 直接编译，
//! 避开本机沙箱删除拦截与 msvc 工具链缺失（见工作区记忆）。
//!
//! 编译（GNU 工具链 + 静态 CRT，产物不依赖运行时 DLL）：
//!   rustc +stable-x86_64-pc-windows-gnu -O -C target-feature=+crt-static \
//!         tools/docconv_launcher.rs -o dist/docconv/docconv.exe

// GUI 子系统：双击时不创建控制台（否则会闪一个黑框）。
// 代价是带参数走 CLI 时本进程没有自己的 stdout，但子进程继承父级 stdio，
// 从 cmd 调用时输出照常显示（实测见 notes/m6）。
#![windows_subsystem = "windows"]

use std::env;
use std::ffi::{c_void, OsString};
use std::os::windows::ffi::{OsStrExt, OsStringExt};
use std::path::PathBuf;
use std::process::Command;

#[link(name = "kernel32")]
extern "system" {
    fn GetModuleFileNameW(h_module: *mut c_void, buffer: *mut u16, size: u32) -> u32;
}

#[link(name = "user32")]
extern "system" {
    fn MessageBoxW(h_wnd: *mut c_void, text: *const u16, caption: *const u16, kind: u32) -> i32;
}

/// 本 exe 所在目录。GetModuleFileNameW 用 NULL 句柄拿到当前进程 exe 路径。
fn exe_dir() -> PathBuf {
    let mut buf = vec![0u16; 32_768];
    let n = unsafe { GetModuleFileNameW(std::ptr::null_mut(), buf.as_mut_ptr(), buf.len() as u32) };
    if n == 0 || n as usize > buf.len() {
        return PathBuf::from(".");
    }
    let wide = OsString::from_wide(&buf[..n as usize]);
    PathBuf::from(wide)
        .parent()
        .map(PathBuf::from)
        .unwrap_or_else(|| PathBuf::from("."))
}

/// 无控制台时唯一的报错手段：弹一个系统消息框。
fn alert(msg: &str) {
    let text: Vec<u16> = OsString::from(msg).encode_wide().chain(std::iter::once(0)).collect();
    let cap: Vec<u16> = OsString::from("docconv")
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();
    unsafe {
        MessageBoxW(std::ptr::null_mut(), text.as_ptr(), cap.as_ptr(), 0x10);
    }
}

fn main() {
    let args: Vec<OsString> = env::args_os().skip(1).collect();
    let dir = exe_dir();
    let runtime = dir.join("runtime");

    let (python, module): (PathBuf, &str) = if args.is_empty() {
        (runtime.join("pythonw.exe"), "docconv.gui")
    } else {
        (runtime.join("python.exe"), "docconv.cli")
    };

    if !python.is_file() {
        let msg = format!(
            "找不到 {}\n\n目录不完整，请重新解压完整的 docconv 文件夹。",
            python.display()
        );
        alert(&msg);
        std::process::exit(2);
    }

    // GUI 无路径参数，切到安装目录；CLI 必须保留调用者 cwd ——
    // 否则 `docconv.exe to-pdf a.docx` 的相对路径会按安装目录解析成 not_found
    // （实测：安装后从项目目录传相对路径直接 SKIP）。
    // 包导入不受影响：runtime/python313._pth 里的相对项以该文件所在目录为基准，与 cwd 无关。
    let mut cmd = Command::new(&python);
    cmd.arg("-m").arg(module).args(&args);
    if args.is_empty() {
        cmd.current_dir(&dir);
    }
    let status = cmd.status();

    match status {
        Ok(st) => std::process::exit(st.code().unwrap_or(0)),
        Err(e) => {
            alert(&format!("启动失败：{}", e));
            std::process::exit(3);
        }
    }
}
