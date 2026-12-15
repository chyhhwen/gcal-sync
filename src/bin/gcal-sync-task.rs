//! gcal-sync-task：給工作排程器用的啟動程式。
//!
//! 用法和 gcal-sync 一樣（例如 `gcal-sync-task sync primary 資料夾`），
//! 它在背景跑同一個資料夾裡的 gcal-sync.exe，不開黑色視窗，結束代碼原樣傳回。
//! 結果看記錄檔；gcal-sync 自己沒機會寫記錄時（找不到 exe、當掉），這裡補一筆。

#![cfg_attr(windows, windows_subsystem = "windows")]

#[cfg(not(windows))]
fn main() {
    eprintln!("gcal-sync-task 只能在 Windows 上跑。");
    std::process::exit(2);
}

#[cfg(windows)]
fn main() {
    use std::os::windows::process::CommandExt;
    use std::process::{Command, Stdio};

    use gcal_sync::{google, runlog};

    /// 子程式不建主控台視窗
    const CREATE_NO_WINDOW: u32 = 0x0800_0000;

    let args: Vec<String> = std::env::args().skip(1).collect();
    let started = std::time::Instant::now();
    let outcome: Result<i32, String> = std::env::current_exe()
        .map_err(|e| format!("找不到自己的位置：{e}"))
        .map(|me| me.with_file_name("gcal-sync.exe"))
        .and_then(|exe| {
            Command::new(&exe)
                .args(&args)
                .stdin(Stdio::null())
                .stdout(Stdio::null())
                .stderr(Stdio::null())
                .creation_flags(CREATE_NO_WINDOW)
                .status()
                .map_err(|e| format!("執行不了 {}：{e}", exe.display()))
        })
        .map(|st| st.code().unwrap_or(-1));

    // 0、1、2 是 gcal-sync 自己會回的代碼，它已經寫過記錄（sync 才寫）；其他的補一筆
    let code = match &outcome {
        Ok(c @ (0..=2)) => *c,
        _ => {
            let mut rec = runlog::Record::default();
            rec.field("啟動程式", "gcal-sync-task");
            rec.field("秒", format!("{:.1}", started.elapsed().as_secs_f64()));
            let hide: Vec<&str> = args.iter().skip(1).take(1).map(String::as_str).collect();
            let text = rec.render(google::now_utc(), &outcome, &hide);
            let _ = runlog::default_dir()
                .and_then(|dir| runlog::append(&dir, google::now_utc(), &text));
            outcome.unwrap_or(2)
        }
    };
    std::process::exit(code);
}
