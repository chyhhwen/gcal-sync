//! 階段 1 探測程式：Rust 能不能穩定讀寫傳統版 Outlook 2024 的行事曆。
//!
//!   stage1 check         只讀：Outlook 版本、預設行事曆位置
//!   stage1 crud          新增→讀回→修改→刪除，一般行程和全天行程各一筆
//!   stage1 bulk [N]      塞 N 筆（預設 500），再量讀回全部標記的時間
//!   stage1 read          只量讀回時間，可重跑幾次
//!   stage1 cleanup       刪掉測試資料夾（移到「刪除的郵件」）
//!
//! 全部只動預設行事曆底下的 `gcal-sync-test` 資料夾。

#[cfg(not(windows))]
fn main() {
    eprintln!("stage1 只能在 Windows 上跑（要連傳統版 Outlook）。");
    std::process::exit(2);
}

#[cfg(windows)]
fn main() {
    std::process::exit(win::run());
}

#[cfg(windows)]
mod win {
    use std::time::Instant;

    use gcal_sync::com::{ComError, Dispatch};
    use gcal_sync::oledate::{hours_between, same_second, DateTime};
    use gcal_sync::outlook::{self, ConnectError, NewAppt, Outlook, When};

    const TEST_FOLDER: &str = "gcal-sync-test";
    const TEST_PREFIX: &str = "test-";
    const READ_LIMIT_SECS: f64 = 30.0;

    pub fn run() -> i32 {
        let args: Vec<String> = std::env::args().skip(1).collect();
        let cmd = args.first().map(String::as_str).unwrap_or("");
        if !matches!(cmd, "check" | "crud" | "bulk" | "read" | "cleanup") {
            eprintln!("用法：stage1 check | crud | bulk [N] | read | cleanup");
            return 2;
        }
        let ol = match Outlook::connect() {
            Ok(ol) => ol,
            Err(ConnectError::NotRunning) => {
                eprintln!("連不到 Outlook。可能原因：");
                eprintln!("  1. Outlook 沒開：先開 Outlook 再跑。");
                eprintln!("  2. 權限層級不同：這個終端機用「以系統管理員身分執行」，");
                eprintln!("     Outlook 是一般權限開的（或反過來）。兩邊要一樣。");
                return 2;
            }
            Err(ConnectError::Com(e)) => {
                eprintln!("連線失敗：{e}");
                return 2;
            }
        };
        let result = match cmd {
            "check" => check(&ol),
            "crud" => crud(&ol),
            "bulk" => {
                let n = match args.get(1).map(|s| s.parse::<usize>()) {
                    None => 500,
                    Some(Ok(n)) if n > 0 => n,
                    _ => {
                        eprintln!("N 要是正整數");
                        return 2;
                    }
                };
                bulk(&ol, n)
            }
            "read" => read_only(&ol).map(|(_, ok)| ok),
            "cleanup" => cleanup(&ol),
            _ => unreachable!(),
        };
        match result {
            Ok(true) => 0,
            Ok(false) => 1,
            Err(e) => {
                eprintln!("錯誤：{e}");
                2
            }
        }
    }

    /// 印一行檢查結果，回傳是否通過。
    struct Report {
        failed: u32,
    }

    impl Report {
        fn new() -> Self {
            Self { failed: 0 }
        }

        fn check(&mut self, label: &str, ok: bool, detail: impl std::fmt::Display) {
            let mark = if ok { "通過" } else { "失敗" };
            println!("  [{mark}] {label}：{detail}");
            if !ok {
                self.failed += 1;
            }
        }

        fn done(&self) -> bool {
            if self.failed == 0 {
                println!("全部通過");
            } else {
                println!("{} 項失敗", self.failed);
            }
            self.failed == 0
        }
    }

    fn dt(v: f64) -> String {
        DateTime::from_ole(v).to_string()
    }

    fn check(ol: &Outlook) -> Result<bool, ComError> {
        println!("Outlook 版本：{}", ol.version()?);
        let cal = ol.default_calendar()?;
        println!("預設行事曆：{}", cal.get_str("FolderPath")?);
        let store = cal.get_obj("Store")?;
        println!("所在資料檔：{}", store.get_str("DisplayName")?);
        let exists = ol.calendar_subfolder(TEST_FOLDER, false)?.is_some();
        println!(
            "測試資料夾 {TEST_FOLDER}：{}",
            if exists { "已存在" } else { "還沒建立" }
        );
        Ok(true)
    }

    fn test_folder(ol: &Outlook) -> Result<Dispatch, ComError> {
        let f = ol.calendar_subfolder(TEST_FOLDER, true)?;
        let f = f.expect("create=true 一定有資料夾");
        println!("測試資料夾：{}", f.get_str("FolderPath")?);
        Ok(f)
    }

    fn crud(ol: &Outlook) -> Result<bool, ComError> {
        let folder = test_folder(ol)?;
        let mut r = Report::new();

        println!("\n1. 新增一般行程（寫 StartUTC／EndUTC）");
        let timed = NewAppt {
            sync_id: "test-crud-timed".into(),
            hash: "hash-v1".into(),
            subject: "測試：早餐會議（中文標題）".into(),
            location: "台北 12F 會議室".into(),
            when: When::Timed {
                start_utc: DateTime::new(2026, 12, 20, 2, 0, 0).to_ole(),
                end_utc: DateTime::new(2026, 12, 20, 3, 0, 0).to_ole(),
            },
        };
        outlook::create(&folder, &timed)?;
        verify(&folder, &timed, &mut r)?;

        println!("\n2. 修改：標題、時間往後一天、雜湊");
        let mut changed = timed.clone();
        changed.subject.push_str("（已修改）");
        changed.hash = "hash-v2".into();
        changed.when = When::Timed {
            start_utc: DateTime::new(2026, 12, 21, 2, 0, 0).to_ole(),
            end_utc: DateTime::new(2026, 12, 21, 3, 30, 0).to_ole(),
        };
        match outlook::find(&folder, &changed.sync_id)? {
            Some((item, _)) => outlook::update(&item, &changed)?,
            None => r.check("找到要修改的那筆", false, "沒找到"),
        }
        verify(&folder, &changed, &mut r)?;

        println!("\n3. 新增全天行程（寫 Start／End，不轉 UTC）");
        let all_day = NewAppt {
            sync_id: "test-crud-allday".into(),
            hash: "hash-allday".into(),
            subject: "測試：全天｜員工旅遊".into(),
            location: String::new(),
            when: When::AllDay {
                start: DateTime::new(2026, 12, 25, 0, 0, 0).to_ole(),
                end: DateTime::new(2026, 12, 26, 0, 0, 0).to_ole(),
            },
        };
        outlook::create(&folder, &all_day)?;
        verify(&folder, &all_day, &mut r)?;

        println!("\n4. 刪除兩筆");
        for id in [&changed.sync_id, &all_day.sync_id] {
            if let Some((item, _)) = outlook::find(&folder, id)? {
                outlook::delete(&item)?;
            }
        }
        let mut left = 0;
        outlook::scan(&folder, |_, a| {
            if a.sync_id
                .as_deref()
                .is_some_and(|s| s.starts_with("test-crud-"))
            {
                left += 1;
            }
        })?;
        r.check("刪除後讀不到", left == 0, format!("剩 {left} 筆"));

        println!();
        Ok(r.done())
    }

    /// 用標記重新找出那筆，逐欄比對。
    fn verify(folder: &Dispatch, want: &NewAppt, r: &mut Report) -> Result<(), ComError> {
        let Some((_, got)) = outlook::find(folder, &want.sync_id)? else {
            r.check("用標記找回", false, format!("找不到 {}", want.sync_id));
            return Ok(());
        };
        r.check("用標記找回", true, &want.sync_id);
        r.check("標題", got.subject == want.subject, &got.subject);
        r.check("地點", got.location == want.location, &got.location);
        r.check(
            "雜湊",
            got.hash.as_deref() == Some(want.hash.as_str()),
            format!("{:?}", got.hash),
        );
        match want.when {
            When::Timed { start_utc, end_utc } => {
                r.check("不是全天", !got.all_day, got.all_day);
                r.check(
                    "StartUTC",
                    same_second(got.start_utc, start_utc),
                    dt(got.start_utc),
                );
                r.check("EndUTC", same_second(got.end_utc, end_utc), dt(got.end_utc));
                let offset = hours_between(got.start, got.start_utc);
                r.check(
                    "本地時間比 UTC 多 8 小時（電腦時區是台北）",
                    (offset - 8.0).abs() < 1e-6,
                    format!("Start {}，差 {offset:.2} 小時", dt(got.start)),
                );
            }
            When::AllDay { start, end } => {
                r.check("是全天", got.all_day, got.all_day);
                r.check("Start", same_second(got.start, start), dt(got.start));
                r.check("End（不含當天）", same_second(got.end, end), dt(got.end));
                println!("        參考：StartUTC 讀回 {}", dt(got.start_utc));
            }
        }
        Ok(())
    }

    fn bulk(ol: &Outlook, n: usize) -> Result<bool, ComError> {
        let folder = test_folder(ol)?;
        let mut existing = 0;
        outlook::scan(&folder, |_, a| {
            if a.sync_id
                .as_deref()
                .is_some_and(|s| s.starts_with("test-bulk-"))
            {
                existing += 1;
            }
        })?;
        if existing > 0 {
            println!("測試資料夾已經有 {existing} 筆大量測試資料，先跑 stage1 cleanup。");
            return Ok(false);
        }

        println!("寫入 {n} 筆…");
        let base = DateTime::new(2027, 1, 1, 1, 0, 0).to_ole();
        let t = Instant::now();
        for i in 0..n {
            let start_utc = base + i as f64 * 0.25;
            let appt = NewAppt {
                sync_id: format!("test-bulk-{i:04}"),
                hash: format!("{i:016x}"),
                subject: format!("大量測試 #{i:04} 中文標題"),
                location: "測試地點".into(),
                when: When::Timed {
                    start_utc,
                    end_utc: start_utc + 1.0 / 24.0,
                },
            };
            outlook::create(&folder, &appt)?;
            if (i + 1) % 100 == 0 {
                println!("  {} 筆，{:.1} 秒", i + 1, t.elapsed().as_secs_f64());
            }
        }
        println!("寫入完成：{n} 筆，{:.1} 秒", t.elapsed().as_secs_f64());

        let (count, ok) = read_only(ol)?;
        let mut r = Report::new();
        r.check("讀回筆數", count == n, format!("{count}／{n}"));
        Ok(ok && r.done())
    }

    /// 讀回測試資料夾所有帶標記的行程，量時間。
    fn read_only(ol: &Outlook) -> Result<(usize, bool), ComError> {
        let Some(folder) = ol.calendar_subfolder(TEST_FOLDER, false)? else {
            println!("還沒有測試資料夾，先跑 stage1 bulk。");
            return Ok((0, false));
        };
        let t = Instant::now();
        let mut marked = 0;
        let total = outlook::scan(&folder, |_, a| {
            if a.sync_id
                .as_deref()
                .is_some_and(|s| s.starts_with(TEST_PREFIX))
            {
                marked += 1;
            }
        })?;
        let secs = t.elapsed().as_secs_f64();
        let mut r = Report::new();
        r.check(
            &format!("讀回全部標記在 {READ_LIMIT_SECS:.0} 秒內"),
            secs < READ_LIMIT_SECS,
            format!("{total} 筆（{marked} 筆有標記），{secs:.1} 秒"),
        );
        Ok((marked, r.done()))
    }

    fn cleanup(ol: &Outlook) -> Result<bool, ComError> {
        let Some(folder) = ol.calendar_subfolder(TEST_FOLDER, false)? else {
            println!("沒有測試資料夾，不用清。");
            return Ok(true);
        };
        // 只刪自己建的：裡面每一筆都要有測試標記，也不能有子資料夾
        let mut foreign = 0;
        let total = outlook::scan(&folder, |_, a| {
            if !a
                .sync_id
                .as_deref()
                .is_some_and(|s| s.starts_with(TEST_PREFIX))
            {
                foreign += 1;
            }
        })?;
        let subfolders = folder.get_obj("Folders")?.get_i32("Count")?;
        if foreign > 0 || subfolders > 0 {
            println!(
                "不刪：{TEST_FOLDER} 裡有 {foreign} 筆沒有測試標記、{subfolders} 個子資料夾。\
                 請自己看過再手動處理。"
            );
            return Ok(false);
        }
        folder.call("Delete", &[])?;
        println!("已把 {TEST_FOLDER}（{total} 筆）移到「刪除的郵件」。");
        println!("要徹底刪除，請到「刪除的郵件」自己清。");
        Ok(true)
    }
}
