//! gcal-sync：Google 日曆 → 傳統版 Outlook 單向同步。
//!
//!   gcal-sync login            開瀏覽器授權，refresh token 存進 Windows 認證管理員
//!   gcal-sync logout           刪掉本機存的 token
//!   gcal-sync calendars        列出你看得到的日曆和 ID
//!   gcal-sync fetch <日曆ID>   抓整個同步範圍，只印筆數（階段 2 核對用）
//!   gcal-sync plan <日曆ID> <資料夾>
//!                              比對 Google 和 Outlook 預設行事曆底下的資料夾，
//!                              只印打算做什麼，不寫入（階段 3）
//!   gcal-sync sync <日曆ID> <資料夾>
//!                              同上，然後實際寫入那個資料夾（階段 4），
//!                              並在 %LOCALAPPDATA%\gcal-sync\logs 留一筆記錄（階段 5）
//!
//! 用戶端設定檔放在 %APPDATA%\gcal-sync\client_secret.json。
//! 輸出不印行程標題和地點（日曆清單的名稱除外）。

#[cfg(not(windows))]
fn main() {
    eprintln!("gcal-sync 只能在 Windows 上跑。");
    std::process::exit(2);
}

#[cfg(windows)]
fn main() {
    std::process::exit(win::run());
}

#[cfg(windows)]
mod win {
    use std::path::PathBuf;
    use std::time::Instant;

    use gcal_sync::google::{self, Client, Range};
    use gcal_sync::google_http::{self as gh, Http};
    use gcal_sync::{runlog, secret};

    const USAGE: &str = "用法：gcal-sync login | logout | calendars | fetch <日曆ID>\n\
                         \x20     gcal-sync plan|sync <日曆ID> <Outlook 資料夾名稱>";
    /// plan 每一類最多列幾筆明細
    const DETAIL_LIMIT: usize = 20;
    const PER_DAY_DAYS: i64 = 14;

    pub fn run() -> i32 {
        let args: Vec<String> = std::env::args().skip(1).collect();
        let result = match args.first().map(String::as_str) {
            Some("login") => login(),
            Some("logout") => logout(),
            Some("calendars") => calendars(),
            Some("fetch") => match args.get(1) {
                Some(id) => fetch(id),
                None => Err(format!("{USAGE}\n日曆 ID 先用 gcal-sync calendars 查")),
            },
            Some("plan") => match (args.get(1), args.get(2)) {
                (Some(id), Some(folder)) => {
                    plan_or_sync(id, folder, false, &mut runlog::Record::default())
                }
                _ => Err(USAGE.to_string()),
            },
            Some("sync") => match (args.get(1), args.get(2)) {
                (Some(id), Some(folder)) => sync_logged(id, folder),
                _ => Err(USAGE.to_string()),
            },
            _ => Err(USAGE.to_string()),
        };
        match result {
            Ok(code) => code,
            Err(msg) => {
                eprintln!("{msg}");
                2
            }
        }
    }

    fn config_dir() -> Result<PathBuf, String> {
        let appdata = std::env::var_os("APPDATA").ok_or("找不到 %APPDATA%")?;
        Ok(PathBuf::from(appdata).join("gcal-sync"))
    }

    fn load_client() -> Result<Client, String> {
        let path = config_dir()?.join("client_secret.json");
        let text = std::fs::read_to_string(&path).map_err(|_| {
            format!(
                "讀不到用戶端設定檔：{}\n\
                 把 Google Cloud 下載的 JSON 改名成 client_secret.json 放到這裡。",
                path.display()
            )
        })?;
        google::parse_client_secret(&text)
    }

    fn refresh_token() -> Result<String, String> {
        secret::load()?.ok_or_else(|| "還沒授權，先跑 gcal-sync login".to_string())
    }

    fn login() -> Result<i32, String> {
        let client = load_client()?;
        let http = Http::new();
        let token = gh::login(&http, &client, |url| {
            let _ = std::process::Command::new("rundll32")
                .args(["url.dll,FileProtocolHandler", url])
                .spawn();
        })?;
        secret::save(&token)?;
        // 立刻換一次 access token，確認存進去的能用
        gh::access_token(&http, &client, &refresh_token()?)?;
        println!(
            "授權完成，token 已存進 Windows 認證管理員（{}）。",
            secret::TARGET
        );
        Ok(0)
    }

    fn logout() -> Result<i32, String> {
        if secret::delete()? {
            println!("已刪除本機的 token（{}）。", secret::TARGET);
        } else {
            println!("本機本來就沒有 token。");
        }
        println!("要連 Google 那邊的授權一起撤銷，到 Google 帳戶的「第三方應用程式和服務」移除。");
        Ok(0)
    }

    fn calendars() -> Result<i32, String> {
        let client = load_client()?;
        let http = Http::new();
        let access = gh::access_token(&http, &client, &refresh_token()?)?;
        let list = gh::list_calendars(&http, &access)?;
        println!("{} 個日曆（權限、ID、名稱）：", list.len());
        for c in &list {
            let mark = if c.primary { "  ← 主要日曆" } else { "" };
            println!();
            println!("  {}  {}", c.access_role, c.id);
            println!("      {}{mark}", c.summary);
        }
        Ok(0)
    }

    fn fetch(calendar_id: &str) -> Result<i32, String> {
        let client = load_client()?;
        let http = Http::new();
        let started = Instant::now();
        let access = gh::access_token(&http, &client, &refresh_token()?)?;
        let range = Range::around(google::now_utc());
        let got = gh::fetch_events(&http, &access, calendar_id, &range)?;
        let secs = started.elapsed().as_secs_f64();
        let s = google::summarize(&got.events, range.today, PER_DAY_DAYS);

        println!("日曆：{calendar_id}");
        println!(
            "範圍：{} 00:00 到 {} 00:00（台北時間，不含結束那天）",
            ymd(range.first_day),
            ymd(range.end_day)
        );
        println!("分頁：{} 頁，全部成功（{secs:.1} 秒）", got.pages);
        println!(
            "行程：共 {} 筆（一般 {}、全天 {}；跨日 {}；你已拒絕 {}）",
            s.total, s.timed, s.all_day, s.multi_day, s.declined
        );
        println!(
            "略過：{} 筆（已取消，或生日、工作地點等非一般行程）",
            got.skipped
        );
        println!("重複 ID：{}", s.duplicate_ids);
        println!();
        println!("今天起 {PER_DAY_DAYS} 天，每天碰到幾筆（跨日行程每天都算）：");
        for (day, n, declined) in &s.per_day {
            let note = if *declined > 0 {
                format!("（其中 {declined} 筆你已拒絕）")
            } else {
                String::new()
            };
            println!(
                "  {:02}-{:02}（{}）{n:>4}{note}",
                day.month,
                day.day,
                google::weekday_zh(*day)
            );
        }
        if s.duplicate_ids > 0 {
            eprintln!("有重複的 Google ID，先不要往下做，把這段輸出貼給我。");
            return Ok(1);
        }
        Ok(0)
    }

    /// sync，不管結果如何都在記錄檔留一筆。記錄檔寫不進去只提醒，不改結束代碼。
    fn sync_logged(calendar_id: &str, folder_name: &str) -> Result<i32, String> {
        let started = Instant::now();
        let mut rec = runlog::Record::default();
        let outcome = plan_or_sync(calendar_id, folder_name, true, &mut rec);
        rec.field("秒", format!("{:.1}", started.elapsed().as_secs_f64()));
        let text = rec.render(google::now_utc(), &outcome, &[calendar_id]);
        if let Err(e) =
            runlog::default_dir().and_then(|dir| runlog::append(&dir, google::now_utc(), &text))
        {
            eprintln!("（記錄檔沒寫成：{e}）");
        }
        outcome
    }

    /// `write` 為 false 是 plan（只讀），true 是 sync（照比對結果寫入）。
    /// `rec` 收集要寫進記錄檔的筆數和 Google ID（只有 sync 會真的寫出去）。
    fn plan_or_sync(
        calendar_id: &str,
        folder_name: &str,
        write: bool,
        rec: &mut runlog::Record,
    ) -> Result<i32, String> {
        use gcal_sync::com::Dispatch;
        use gcal_sync::diff::{self, DeleteReason, Existing};
        use gcal_sync::google::{Event, Timing};
        use gcal_sync::oledate::DateTime;
        use gcal_sync::outlook::{self, ConnectError, NewAppt, Outlook, When};

        // 先連 Outlook：沒開就不必去抓 Google
        let ol = match Outlook::connect() {
            Ok(o) => o,
            Err(ConnectError::NotRunning) => {
                rec.skipped = true;
                return Err(
                    "Outlook 沒開，或權限層級和這個終端機不同（不要用系統管理員執行）".into(),
                );
            }
            Err(ConnectError::Com(e)) => return Err(format!("連 Outlook 失敗：{e}")),
        };
        let com = |e: gcal_sync::com::ComError| format!("讀 Outlook 失敗：{e}");

        let client = load_client()?;
        let http = Http::new();
        let access = gh::access_token(&http, &client, &refresh_token()?)?;
        let range = Range::around(google::now_utc());
        let got = gh::fetch_events(&http, &access, calendar_id, &range)?;

        // 先只開不建；sync 有東西要新增時才建立
        let mut existing: Vec<Existing> = Vec::new();
        let mut handles: Vec<Dispatch> = Vec::new();
        let mut unmarked = 0usize;
        let folder = ol.calendar_subfolder(folder_name, false).map_err(com)?;
        if let Some(f) = &folder {
            outlook::scan(f, |item, a| match a.sync_id.filter(|s| !s.is_empty()) {
                None => unmarked += 1,
                Some(id) => {
                    handles.push(item.clone());
                    existing.push(Existing {
                        sync_id: id,
                        hash: a.hash.unwrap_or_default(),
                        title: a.subject,
                        location: a.location,
                        timing: if a.all_day {
                            Timing::AllDay {
                                start: DateTime::from_ole(a.start),
                                end: DateTime::from_ole(a.end),
                            }
                        } else {
                            Timing::Timed {
                                start_utc: DateTime::from_ole(a.start_utc),
                                end_utc: DateTime::from_ole(a.end_utc),
                            }
                        },
                    })
                }
            })
            .map_err(com)?;
        }

        let p = diff::plan(&got.events, &existing, &range)?;
        rec.field("google", got.events.len());
        rec.field("outlook範圍內", p.outlook_in_range);
        rec.field("新增", p.create.len());
        rec.field("更新", p.update.len());
        rec.field("刪除", p.delete.len());
        rec.field("不動", p.unchanged);
        let dup = p
            .delete
            .iter()
            .filter(|(_, r)| *r == DeleteReason::Duplicate)
            .count();

        println!(
            "範圍：{} 00:00 到 {} 00:00（台北時間）",
            ymd(range.first_day),
            ymd(range.end_day)
        );
        println!(
            "Google：{} 筆（{} 頁，全部成功）",
            got.events.len(),
            got.pages
        );
        match &folder {
            None => println!("Outlook「{folder_name}」：資料夾不存在，當成空的"),
            Some(_) => println!(
                "Outlook「{folder_name}」：帶標記 {} 筆（範圍內 {}），沒標記 {unmarked} 筆（不會碰）",
                existing.len(),
                p.outlook_in_range
            ),
        }
        println!();
        println!(
            "打算：新增 {}、更新 {}、刪除 {}（其中重複 {dup}）、不動 {}、範圍外保留 {}",
            p.create.len(),
            p.update.len(),
            p.delete.len(),
            p.unchanged,
            p.kept_out_of_range
        );

        let mut create = p.create.clone();
        create.sort_by_key(|e| google::local_span(e.timing).0);
        let mut update = p.update.clone();
        update.sort_by_key(|(_, e)| google::local_span(e.timing).0);

        let more = |n: usize| {
            if n > DETAIL_LIMIT {
                println!("  …還有 {} 筆", n - DETAIL_LIMIT);
            }
        };
        if !create.is_empty() {
            println!();
            println!("新增：");
            for e in create.iter().take(DETAIL_LIMIT) {
                println!("  {}  {}", diff::describe(e.timing), e.id);
            }
            more(create.len());
        }
        if !update.is_empty() {
            println!();
            println!("更新（改了哪些欄位）：");
            for (i, e) in update.iter().take(DETAIL_LIMIT) {
                let fields = diff::changed_fields(e, &existing[*i]);
                let what = if fields.is_empty() {
                    "只有雜湊不同".to_string()
                } else {
                    fields.join("、")
                };
                println!("  {}  {}  {what}", diff::describe(e.timing), e.id);
            }
            more(update.len());
        }
        if !p.delete.is_empty() {
            println!();
            println!("刪除：");
            for (i, why) in p.delete.iter().take(DETAIL_LIMIT) {
                let x = &existing[*i];
                let why = match why {
                    DeleteReason::GoneFromGoogle => "Google 上已沒有",
                    DeleteReason::Duplicate => "重複的副本",
                };
                println!("  {}  {}  {why}", diff::describe(x.timing), x.sync_id);
            }
            more(p.delete.len());
        }
        println!();
        if let Some(msg) = &p.blocked {
            println!("刪除保護：{msg}");
            println!("沒有寫入任何東西。");
            return Ok(1);
        }
        if !write {
            println!("沒有寫入任何東西（plan 只讀）。");
            return Ok(0);
        }
        if p.create.is_empty() && p.update.is_empty() && p.delete.is_empty() {
            println!("沒有要寫入的。");
            return Ok(0);
        }

        // ── 寫入（sync）。順序：更新、新增、刪除。
        // 中途失敗就停：已寫的都帶標記和雜湊，下次 sync 重新比對會從斷掉的地方接著做。
        let to_new = |e: &Event| {
            let (all_day, start, end) = diff::ole_times(e.timing);
            NewAppt {
                sync_id: e.id.clone(),
                hash: diff::content_hash(e),
                subject: e.title.clone(),
                location: e.location.clone(),
                when: if all_day {
                    When::AllDay { start, end }
                } else {
                    When::Timed {
                        start_utc: start,
                        end_utc: end,
                    }
                },
            }
        };
        let started = Instant::now();
        let (mut created, mut updated, mut deleted) = (0usize, 0usize, 0usize);
        let stop =
            |what: &str, id: &str, e: gcal_sync::com::ComError, c: usize, u: usize, d: usize| {
                format!(
                    "{what} {id} 失敗：{e}\n\
                 已完成：新增 {c}、更新 {u}、刪除 {d}。修好原因後再跑一次 sync，會從這裡接著做。"
                )
            };

        for (i, e) in &p.update {
            outlook::update(&handles[*i], &to_new(e))
                .map_err(|err| stop("更新", &e.id, err, created, updated, deleted))?;
            updated += 1;
            rec.item("更新", &e.id);
        }
        if !p.create.is_empty() {
            let target = match &folder {
                Some(f) => f.clone(),
                None => ol
                    .calendar_subfolder(folder_name, true)
                    .map_err(|e| format!("建立資料夾「{folder_name}」失敗：{e}"))?
                    .ok_or_else(|| format!("建立資料夾「{folder_name}」失敗"))?,
            };
            for e in &p.create {
                outlook::create(&target, &to_new(e))
                    .map_err(|err| stop("新增", &e.id, err, created, updated, deleted))?;
                created += 1;
                rec.item("新增", &e.id);
            }
        }
        for (i, why) in &p.delete {
            let id = &existing[*i].sync_id;
            outlook::delete(&handles[*i])
                .map_err(|err| stop("刪除", id, err, created, updated, deleted))?;
            deleted += 1;
            match why {
                DeleteReason::GoneFromGoogle => rec.item("刪除", id),
                DeleteReason::Duplicate => rec.item("刪除（重複）", id),
            }
        }
        println!(
            "已寫入：新增 {created}、更新 {updated}、刪除 {deleted}（{:.1} 秒）。\
             刪掉的副本在「刪除的郵件」。",
            started.elapsed().as_secs_f64()
        );
        Ok(0)
    }

    fn ymd(d: gcal_sync::oledate::DateTime) -> String {
        format!("{:04}-{:02}-{:02}", d.year, d.month, d.day)
    }
}
