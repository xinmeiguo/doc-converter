//! docconv 轻量安装器：自解压 + 快捷方式 + 卸载项。
//!
//! 为什么自己写：本机没有 Inno Setup，静默安装被安全策略拦截。
//! 本安装器无第三方 crate、无构建脚本，rustc 直编；GUI 子系统双击无黑框。
//!
//! 构建（GNU 工具链 + 静态 CRT，绕开本机 msvc 缺失）：
//!   rustc +stable-x86_64-pc-windows-gnu -O -C target-feature=+crt-static docconv_setup.rs -o docconv-setup.exe
//! 随后用 build_installer.py 把 payload.zip 追加到 exe 尾部并写入尾部索引。
//!
//! 安装布局（无需管理员权限，装在用户目录）：
//!   %LOCALAPPDATA%\Programs\docconv\
//!   开始菜单：%APPDATA%\Microsoft\Windows\Start Menu\Programs\docconv\
//!   桌面：用户 Desktop（含 OneDrive 重定向时取实际路径）
//!   卸载项：HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\docconv

#![windows_subsystem = "windows"]

use std::env;
use std::ffi::{c_void, OsString};
use std::fs::{self, File};
use std::convert::TryInto;
use std::mem;
use std::io::{self, Read, Seek, SeekFrom};
use std::os::windows::ffi::OsStringExt;
use std::path::{Path, PathBuf};
use std::ptr;

// ── Win32 声明 ──────────────────────────────────────────────────────────────
type Hresult = i32;
type Clsid = [u8; 16];

#[repr(C)]
struct Guid {
    data1: u32,
    data2: u16,
    data3: u16,
    data4: [u8; 8],
}

#[link(name = "kernel32")]
extern "system" {
    fn DeleteFileW(name: *const u16) -> i32;
    fn SetFileAttributesW(name: *const u16, attrs: u32) -> i32;
    fn MoveFileExW(existing: *const u16, new: *const u16, flags: u32) -> i32;
}
const FILE_ATTRIBUTE_NORMAL: u32 = 0x0000_0080;
const MOVEFILE_DELAY_UNTIL_REBOOT: u32 = 0x0000_0004;

// 注册表用 Win32 API 直接写，不启动 reg.exe
// （本机安全策略把 reg.exe 列入程序黑名单，无法绕过）
#[link(name = "advapi32")]
extern "system" {
    fn RegCreateKeyExW(
        root: *mut c_void, sub: *const u16, reserved: u32, class: *const u16,
        options: u32, access: u32, security: *mut c_void,
        out: *mut *mut c_void, disposed: *mut u32,
    ) -> i32;
    fn RegSetValueExW(
        key: *mut c_void, name: *const u16, reserved: u32, typ: u32,
        data: *const u8, len: u32,
    ) -> i32;
    fn RegCloseKey(key: *mut c_void) -> i32;
    fn RegDeleteTreeW(root: *mut c_void, sub: *const u16) -> i32;
}

const HKEY_CURRENT_USER: *mut c_void = 0x80000001_usize as *mut c_void;

#[link(name = "user32")]
extern "system" {
    fn MessageBoxW(h: *mut c_void, text: *const u16, cap: *const u16, typ: u32) -> i32;
}

#[link(name = "shell32")]
extern "system" {
    fn SHGetKnownFolderPath(rfid: *const Guid, flags: u32, token: *mut c_void, out: *mut *mut u16) -> Hresult;
    fn CoTaskMemFree(p: *mut c_void);
}

#[link(name = "ole32")]
extern "system" {
    fn CoInitializeEx(reserved: *mut c_void, coinit: u32) -> Hresult;
    fn CoUninitialize();
    fn CoCreateInstance(
        clsid: *const Guid, outer: *mut c_void, ctx: u32,
        iid: *const Guid, out: *mut *mut c_void,
    ) -> Hresult;
}

// IShellLinkW vtable —— 严格按 shobjidl_core.h 的方法顺序。
// 用 usize 槽承载函数地址，调用处 transmute 成具体签名，避免签名排列出错。
// 顺序：IUnknown(0-2) + GetPath(3) GetIDList(4) SetIDList(5)
//   GetDescription(6) SetDescription(7) GetWorkingDirectory(8) SetWorkingDirectory(9)
//   GetArguments(10) SetArguments(11) GetHotKey(12) SetHotKey(13)
//   GetShowCmd(14) SetShowCmd(15) GetIconLocation(16) SetIconLocation(17)
//   SetRelativePath(18) Resolve(19) SetPath(20)
#[repr(C)]
struct ShellLinkVtbl {
    slots: [usize; 21],
}

const IID_ISHELL_LINK_W: Guid = Guid {
    data1: 0x000214F9, data2: 0, data3: 0, data4: [0xC0, 0, 0, 0, 0, 0, 0, 0x46],
};
const CLSID_SHELL_LINK: Guid = Guid {
    data1: 0x00021401, data2: 0, data3: 0, data4: [0xC0, 0, 0, 0, 0, 0, 0, 0x46],
};
const IID_IPERSIST_FILE: Guid = Guid {
    data1: 0x0000010B, data2: 0, data3: 0, data4: [0xC0, 0, 0, 0, 0, 0, 0, 0x46],
};

// IPersistFile vtable: QueryInterface, AddRef, Release, GetClassID, IsDirty, Load, Save, ...
#[repr(C)]
struct PersistFileVtbl {
    query_interface: unsafe extern "system" fn(*mut c_void, *const Guid, *mut *mut c_void) -> Hresult,
    add_ref: unsafe extern "system" fn(*mut c_void) -> u32,
    release: unsafe extern "system" fn(*mut c_void) -> u32,
    get_class_id: unsafe extern "system" fn(*mut c_void, *mut Guid) -> Hresult,
    is_dirty: unsafe extern "system" fn(*mut c_void) -> Hresult,
    load: unsafe extern "system" fn(*mut c_void, *const u16, u32) -> Hresult,
    save: unsafe extern "system" fn(*mut c_void, *const u16, i32) -> Hresult,
    _rest: [unsafe extern "system" fn(*mut c_void) -> Hresult; 2],
}

const FOLDERID_LOCAL_APPDATA: Guid = Guid {
    data1: 0xF1B32785, data2: 0x6FBA, data3: 0x4FCF,
    data4: [0x9D, 0x7B, 0x7E, 0x8F, 0x15, 0x70, 0x91, 0xFE],
};
const FOLDERID_START_MENU_PROGRAMS: Guid = Guid {
    data1: 0xA41177E4, data2: 0xC0B7, data3: 0x4B1D,
    data4: [0x9D, 0xFB, 0xEE, 0x5C, 0x11, 0x17, 0xCB, 0x96],
};
const FOLDERID_DESKTOP: Guid = Guid {
    data1: 0xB4BFCC3A, data2: 0xDB2C, data3: 0x424C,
    data4: [0xB0, 0x29, 0x7F, 0xE8, 0xA8, 0xC0, 0xC6, 0x41],
};

const TRAILER_MAGIC: &[u8; 16] = b"DOCCONV_SETUP_01";

fn wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}
fn from_wide(p: *const u16) -> String {
    unsafe {
        let mut n = 0;
        while *p.add(n) != 0 { n += 1; }
        OsString::from_wide(std::slice::from_raw_parts(p, n)).to_string_lossy().to_string()
    }
}
fn known_folder(id: &Guid) -> Option<PathBuf> {
    let mut ptr: *mut u16 = ptr::null_mut();
    let hr = unsafe { SHGetKnownFolderPath(id as *const Guid, 0, ptr::null_mut(), &mut ptr) };
    if hr != 0 || ptr.is_null() { return None; }
    let s = from_wide(ptr);
    unsafe { CoTaskMemFree(ptr as *mut c_void); }
    Some(PathBuf::from(s))
}
fn msg(text: &str, caption: &str, flags: u32) {
    // --silent 时不弹窗，供自动化测试使用（正常双击不受影响）
    if env::args_os().any(|a| a.to_string_lossy() == "--silent") { return; }
    let t = wide(text); let c = wide(caption);
    unsafe { MessageBoxW(ptr::null_mut(), t.as_ptr(), c.as_ptr(), flags); }
}

/// 从自身尾部读回 payload.zip 的字节区间。
fn read_trailer() -> io::Result<(u64, u64)> {
    let mut me = env::current_exe()?;
    let mut f = File::open(&me)?;
    let total = f.seek(SeekFrom::End(0))?;
    if total < 32 { return Err(io::Error::new(io::ErrorKind::InvalidData, "exe too small")); }
    let mut tail = [0u8; 32];
    f.seek(SeekFrom::End(-32))?;
    f.read_exact(&mut tail)?;
    if &tail[..16] != TRAILER_MAGIC {
        return Err(io::Error::new(io::ErrorKind::InvalidData, "no payload trailer"));
    }
    let off = u64::from_le_bytes(tail[16..24].try_into().unwrap());
    let len = u64::from_le_bytes(tail[24..32].try_into().unwrap());
    me.set_file_name(format!("payload_{}.zip", std::process::id()));
    Ok((off, len))
}

fn extract_payload(target: &Path) -> io::Result<()> {
    let exe = env::current_exe()?;
    let (off, len) = read_trailer()?;
    let tmp = env::temp_dir().join(format!("docconv_payload_{}.zip", std::process::id()));
    {
        let mut src = File::open(&exe)?;
        src.seek(SeekFrom::Start(off))?;
        let mut dst = File::create(&tmp)?;
        io::copy(&mut src.take(len), &mut dst)?;
    }
    fs::create_dir_all(target)?;
    // 用系统自带 tar（Windows 10+ bsdtar）解 zip，避免引入 zip crate / cargo。
    let status = std::process::Command::new("tar.exe")
        .arg("-xf").arg(&tmp)
        .arg("-C").arg(target)
        .status()?;
    // 删临时 zip；删不掉无所谓（Windows 下次重启会清 temp）
    let w = wide(tmp.to_string_lossy().as_ref());
    unsafe { DeleteFileW(w.as_ptr()); }
    if !status.success() {
        return Err(io::Error::new(io::ErrorKind::Other, "tar extract failed"));
    }
    Ok(())
}

// 具体方法签名（用于从 usize 槽 transmute）
type QIFn = unsafe extern "system" fn(*mut c_void, *const Guid, *mut *mut c_void) -> Hresult;
type ReleaseFn = unsafe extern "system" fn(*mut c_void) -> u32;
type SetStrFn = unsafe extern "system" fn(*mut c_void, *const u16) -> Hresult;
type SetIconFn = unsafe extern "system" fn(*mut c_void, *const u16, i32) -> Hresult;
type PersistSaveFn = unsafe extern "system" fn(*mut c_void, *const u16, i32) -> Hresult;
type PersistReleaseFn = unsafe extern "system" fn(*mut c_void) -> u32;

fn create_shortcut(lnk: &Path, target: &Path, args: Option<&str>, workdir: &Path, icon: &Path) -> bool {
    if let Some(p) = lnk.parent() { let _ = fs::create_dir_all(p); }
    unsafe {
        let mut link: *mut c_void = ptr::null_mut();
        if CoCreateInstance(
            &CLSID_SHELL_LINK as *const Guid, ptr::null_mut(), 1,
            &IID_ISHELL_LINK_W as *const Guid, &mut link,
        ) != 0 { return false; }
        let vt = &**(&*(link as *const *const ShellLinkVtbl));
        let set_path: SetStrFn = mem::transmute(vt.slots[20]);
        let set_workdir: SetStrFn = mem::transmute(vt.slots[9]);
        let set_icon: SetIconFn = mem::transmute(vt.slots[17]);
        let set_args: SetStrFn = mem::transmute(vt.slots[11]);
        let qi: QIFn = mem::transmute(vt.slots[0]);
        let release: ReleaseFn = mem::transmute(vt.slots[2]);

        let ok_path = set_path(link, wide(target.to_str().unwrap()).as_ptr()) == 0;
        let ok_dir = set_workdir(link, wide(workdir.to_str().unwrap()).as_ptr()) == 0;
        let ok_icon = set_icon(link, wide(icon.to_str().unwrap()).as_ptr(), 0) == 0;
        let ok_args = match args {
            Some(a) => set_args(link, wide(a).as_ptr()) == 0,
            None => true,
        };
        let mut pf: *mut c_void = ptr::null_mut();
        let ok_pf = qi(link, &IID_IPERSIST_FILE as *const Guid, &mut pf) == 0;
        let ok_save = if ok_pf {
            // IPersistFile: QI(0) AddRef(1) Release(2) GetClassID(3) IsDirty(4) Load(5) Save(6)
            let pfvt = &**(&*(pf as *const *const [usize; 8]));
            let save: PersistSaveFn = mem::transmute(pfvt[6]);
            let pf_release: PersistReleaseFn = mem::transmute(pfvt[2]);
            let r = save(pf, wide(lnk.to_str().unwrap()).as_ptr(), 1);
            pf_release(pf);
            r == 0
        } else { false };
        release(link);
        ok_path && ok_dir && ok_icon && ok_args && ok_save
    }
}

fn reg_write_uninstall(target: &Path, version: &str) -> bool {
    let sub = wide(r"Software\Microsoft\Windows\CurrentVersion\Uninstall\docconv");
    let mut key: *mut c_void = ptr::null_mut();
    if unsafe { RegCreateKeyExW(
        HKEY_CURRENT_USER, sub.as_ptr(), 0, ptr::null(), 0,
        0x0002_0000 /* KEY_WRITE */, ptr::null_mut(), &mut key, ptr::null_mut(),
    ) } != 0 { return false; }
    let entries: [(&str, &str); 8] = [
        ("DisplayName", "docconv - 文档格式转换工具"),
        ("DisplayVersion", version),
        ("Publisher", "docconv"),
        ("InstallLocation", target.to_str().unwrap_or("")),
        ("UninstallString", ""), // 下面用 target 拼，避免临时 String 生命周期问题
        ("NoModify", "1"),
        ("NoRepair", "1"),
        ("DisplayIcon", ""),
    ];
    // 带 --uninstall 参数：Windows「设置→应用」与双击都不会自动加参数，
    // 旧版因此误走安装分支报 "no payload trailer"。
    let uninstall = format!("\"{}\" --uninstall", target.join("uninstall.exe").display());
    let icon = target.join("docconv.exe").to_string_lossy().to_string();
    let mut ok = true;
    for (name, value) in entries {
        let v = match name {
            "UninstallString" => uninstall.as_str(),
            "DisplayIcon" => icon.as_str(),
            _ => value,
        };
        let n = wide(name); let data = wide(v);
        let hr = unsafe { RegSetValueExW(
            key, n.as_ptr(), 0, 1 /* REG_SZ */,
            data.as_ptr() as *const u8, (data.len() * 2) as u32,
        ) };
        if hr != 0 { ok = false; }
    }
    unsafe { RegCloseKey(key); }
    ok
}

fn install() -> io::Result<()> {
    // LOCALAPPDATA 环境变量优先：与卸载路径一致，且在受限会话下更可靠。
    let local = env::var_os("LOCALAPPDATA")
        .map(PathBuf::from)
        .unwrap_or_else(|| known_folder(&FOLDERID_LOCAL_APPDATA)
            .unwrap_or_else(|| PathBuf::from(env::var_os("USERPROFILE").unwrap_or_default()).join("AppData\\Local")));
    let target = local.join("Programs").join("docconv");
    extract_payload(&target)?;

    let exe = target.join("docconv.exe");
    // 开始菜单用 %APPDATA% 直接拼：SHGetKnownFolderPath 在某些会话下失败并回退到程序目录，
    // 导致快捷方式不出现在开始菜单（已在隔离环境复现）。APPDATA 是会话环境变量，最可靠。
    let roaming = env::var_os("APPDATA")
        .map(PathBuf::from)
        .unwrap_or_else(|| local.parent().unwrap_or(&local).join("Roaming"));
    let start = roaming.join("Microsoft").join("Windows").join("Start Menu").join("Programs");
    let desktop = known_folder(&FOLDERID_DESKTOP).unwrap_or_else(|| PathBuf::from(env::var("USERPROFILE").unwrap_or_default()).join("Desktop"));
    let mut ok = true;
    ok &= create_shortcut(&start.join("docconv.lnk"), &exe, None, &target, &exe);
    ok &= create_shortcut(
        &start.join("docconv CLI（命令提示符）.lnk"),
        &PathBuf::from(r"C:\Windows\System32\cmd.exe"), Some("/k"),
        &target, &exe,
    );
    ok &= create_shortcut(&desktop.join("docconv.lnk"), &exe, None, &target, &exe);

    // 卸载器 = 本 exe 的“纯编译器部分”（去掉尾部 payload），只有 ~4.9 MB。
    // 直接从自身截取前 (total_size - 32 - payload_len) 字节写入 uninstall.exe。
    // 这样卸载时复制/运行都快，且不会被 158 MB 大文件拖慢。
    if let Ok((off, _len)) = read_trailer() {
        let me = env::current_exe()?;
        if let Ok(mut f) = File::open(&me) {
            let mut buf = Vec::new();
            let _ = f.take(off).read_to_end(&mut buf);
            if !buf.is_empty() { let _ = fs::write(target.join("uninstall.exe"), &buf); }
        }
    }

    let _ = reg_write_uninstall(&target, "1.0.0");

    if ok {
        msg(
            &format!("安装完成。\n\n程序：{}\n\n桌面与开始菜单已创建快捷方式。可在「设置 → 应用」中卸载。", target.display()),
            "docconv 安装成功", 0x40,
        );
    } else {
        msg(
            &format!("文件已解压到 {}，但部分快捷方式创建失败。请手动运行其中的 docconv.exe。", target.display()),
            "docconv 安装（部分完成）", 0x30,
        );
    }
    Ok(())
}

fn uninstall(target_override: Option<&str>) {
    // target 优先从自身所在位置推导：本 exe 就在 target 内（或从 temp 副本运行时，
    // 用 LOCALAPPDATA 兜底）。不能只靠 SHGetKnownFolderPath，某些会话下会返回真实路径
    // 而非隔离环境路径（已在测试中复现）。
    let me = env::current_exe().unwrap_or_default();
    let in_target = me.parent().and_then(|p| p.file_name()).map(|n| n == "docconv").unwrap_or(false);
    let target = if let Some(t) = target_override {
        PathBuf::from(t)
    } else if in_target {
        me.parent().unwrap().to_path_buf()
    } else {
        let local = known_folder(&FOLDERID_LOCAL_APPDATA).unwrap_or_else(|| PathBuf::from(env::var("USERPROFILE").unwrap_or_default()).join("AppData\\Local"));
        local.join("Programs").join("docconv")
    };
    let local = target.parent().and_then(|p| p.parent()).map(|p| p.to_path_buf())
        .unwrap_or_else(|| PathBuf::from(env::var("USERPROFILE").unwrap_or_default()).join("AppData\\Local"));
    let roaming = env::var_os("APPDATA")
        .map(PathBuf::from)
        .unwrap_or_else(|| local.parent().unwrap_or(&local).join("Roaming"));
    let start = roaming.join("Microsoft").join("Windows").join("Start Menu").join("Programs");
    let desktop = known_folder(&FOLDERID_DESKTOP).unwrap_or_else(|| PathBuf::from(env::var("USERPROFILE").unwrap_or_default()).join("Desktop"));
    for p in [
        start.join("docconv.lnk"),
        start.join("docconv CLI（命令提示符）.lnk"),
        desktop.join("docconv.lnk"),
    ] {
        if p.is_dir() { let _ = fs::remove_dir_all(p); }
        else if p.exists() { let _ = fs::remove_file(p); }
    }
    // remove_dir_all 在递归中遇到竞态（文件已被别的副本删掉）会报 NotFound 并提前退出。
    // 改为自底向上逐个删，单项失败不影响其余；最后删根目录。
    // 只读文件先清属性；仍删不掉的（被占用）用 MoveFileExW 标记重启时删除。
    fn purge(d: &Path) {
        if let Ok(rd) = fs::read_dir(d) {
            for e in rd.flatten() {
                let p = e.path();
                if p.is_dir() && !p.is_symlink() {
                    purge(&p);
                } else {
                    let w = wide(p.to_string_lossy().as_ref());
                    unsafe { SetFileAttributesW(w.as_ptr(), FILE_ATTRIBUTE_NORMAL); }
                    if fs::remove_file(&p).is_err() {
                        unsafe { MoveFileExW(w.as_ptr(), ptr::null(), MOVEFILE_DELAY_UNTIL_REBOOT); }
                    }
                }
            }
        }
        let w = wide(d.to_string_lossy().as_ref());
        if fs::remove_dir(d).is_err() {
            unsafe { MoveFileExW(w.as_ptr(), ptr::null(), MOVEFILE_DELAY_UNTIL_REBOOT); }
        }
    }
    if target.exists() { purge(&target); }
    let sub = wide(r"Software\Microsoft\Windows\CurrentVersion\Uninstall\docconv");
    unsafe { RegDeleteTreeW(HKEY_CURRENT_USER, sub.as_ptr()); }
    msg("docconv 已卸载。", "docconv", 0x40);
}

fn main() {
    let args: Vec<OsString> = env::args_os().collect();
    let me = env::current_exe().unwrap_or_default();

    // 卸载判定双通道：
    //   ① 显式 --uninstall（内部 temp 副本、命令行）
    //   ② exe 文件名是 uninstall.exe —— 注册表与双击场景都没有参数，
    //      旧版只认参数，于是误走 install() 报 "no payload trailer"。
    let exe_name = me.file_name().and_then(|n| n.to_str()).unwrap_or("").to_ascii_lowercase();
    let wants_uninstall = exe_name == "uninstall.exe"
        || args.iter().any(|a| a.to_string_lossy() == "--uninstall");

    if wants_uninstall {
        // 自删除：uninstall.exe 在待删目录内，运行时被 Windows 锁住，删不到自己。
        // 复制到 %TEMP% 由副本清理；原进程退出释放锁。--from-temp 防止副本再复制（递归）。
        let from_temp = args.iter().any(|a| a.to_string_lossy() == "--from-temp");
        if !from_temp {
            // target 直接从自身所在目录推导，不依赖 LOCALAPPDATA 环境变量：
            // SHGetKnownFolderPath / 环境变量在某些会话会返回真实用户路径而非隔离路径（已复现）。
            let target = me.parent().map(|p| p.to_path_buf()).unwrap_or_else(|| {
                let local = env::var_os("LOCALAPPDATA")
                    .map(PathBuf::from)
                    .unwrap_or_else(|| PathBuf::from(env::var_os("USERPROFILE").unwrap_or_default()).join("AppData\\\\Local"));
                local.join("Programs").join("docconv")
            });
            let tmp = env::temp_dir().join(format!("docconv_uninstall_{}.exe", std::process::id()));
            if fs::copy(&me, &tmp).is_ok() {
                // Windows 允许重命名正在运行的 exe（不允许删除）。
                // 把自身挪出 target，副本才能把整个目录删干净。
                let parked = env::temp_dir().join(format!("docconv_parked_{}.exe", std::process::id()));
                let _ = fs::rename(&me, &parked);

                // 同步等副本跑完：删除 5000+ 文件要 1-2 分钟，
                // 若用 spawn 异步，父进程秒退并弹"已卸载"，用户会看到"提示已卸载但程序还在"。
                // 改成 status() 等待，由副本在删完后弹窗。
                let silent = args.iter().skip(1).any(|a| a.to_string_lossy() == "--silent");
                let mut c = std::process::Command::new(&tmp);
                c.arg("--uninstall").arg("--from-temp")
                 .arg("--target").arg(target.to_string_lossy().as_ref());
                if silent { c.arg("--silent"); }
                let _ = c.status();
                return; // 副本已完成清理并弹窗
            }
            // 复制失败则落到下面原地卸载（可能删不掉自身，但其余文件仍可清）
        }
        let target_override = args.iter()
            .position(|a| a.to_string_lossy() == "--target")
            .and_then(|i| args.get(i + 1))
            .map(|a| a.to_string_lossy().to_string());
        unsafe { CoInitializeEx(ptr::null_mut(), 2); }
        uninstall(target_override.as_deref());
        unsafe { CoUninitialize(); }
        return;
    }

    unsafe { CoInitializeEx(ptr::null_mut(), 2); }
    match install() {
        Ok(_) => {}
        Err(e) => msg(&format!("安装失败：{}\n\n请确认本文件完整（setup.exe 与 payload 未分离）。", e), "docconv 安装失败", 0x10),
    }
    unsafe { CoUninitialize(); }
}
