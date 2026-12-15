//! gcal-sync：Google 日曆 → 傳統版 Outlook 單向同步。
//!
//!   gcal-sync                  （雙擊）設定精靈：放 json、授權、選日曆、設排程
//!   gcal-sync uninstall        刪排程、token、用戶端設定檔
//!   gcal-sync plan-all | sync-all
//!                              Google 網頁版有勾的日曆全部，一個日曆一個資料夾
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
    use std::io::{self, Write};
    use std::path::{Path, PathBuf};
    use std::process::{Command, Stdio};
    use std::time::Instant;

    use gcal_sync::google::{self, Client, Range};
    use gcal_sync::google_http::{self as gh, Http};
    use gcal_sync::setup as su;
    use gcal_sync::targets;
    use gcal_sync::{runlog, secret};

    const USAGE: &str = "用法：gcal-sync            （不帶參數）設定精靈\n\
                         \x20     gcal-sync uninstall  刪排程、token、設定檔\n\
                         \x20     gcal-sync login | logout | calendars | fetch <日曆ID>\n\
                         \x20     gcal-sync plan|sync <日曆ID> <Outlook 資料夾名稱>\n\
                         \x20     gcal-sync plan-all|sync-all（網頁上有勾的日曆，一個日曆一個資料夾）";
    /// plan 每一類最多列幾筆明細
    const DETAIL_LIMIT: usize = 20;
    const PER_DAY_DAYS: i64 = 14;

    pub fn run() -> i32 {
        let args: Vec<String> = std::env::args().skip(1).collect();
        // 雙擊 exe：跑設定精靈，結束前停住，視窗才不會一閃就關掉
        if args.is_empty() {
            let code = match setup() {
                Ok(c) => c,
                Err(msg) => {
                    eprintln!();
                    eprintln!("{msg}");
                    2
                }
            };
            pause();
            return code;
        }
        let result = match args.first().map(String::as_str) {
            Some("setup") => setup(),
            Some("uninstall") => uninstall(),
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
            Some("plan-all") => plan_or_sync_all(false, &mut runlog::Record::default()),
            Some("sync-all") => logged(&[], |rec| plan_or_sync_all(true, rec)),
            Some("sync") => match (args.get(1), args.get(2)) {
                (Some(id), Some(folder)) => {
                    logged(&[id], |rec| plan_or_sync(id, folder, true, rec))
                }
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
            let mut mark = String::new();
            if c.primary {
                mark.push_str("  ← 主要日曆");
            }
            if !targets::readable(c) {
                mark.push_str("  （只有忙碌／空閒，讀不到內容）");
            } else if !c.selected {
                mark.push_str("  （網頁上沒勾，sync-all 不含）");
            }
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

    /// 跑 sync／sync-all，不管結果如何都在記錄檔留一筆。
    /// 記錄檔寫不進去只提醒，不改結束代碼。
    fn logged(
        hide: &[&str],
        f: impl FnOnce(&mut runlog::Record) -> Result<i32, String>,
    ) -> Result<i32, String> {
        let started = Instant::now();
        let mut rec = runlog::Record::default();
        let outcome = f(&mut rec);
        rec.field("秒", format!("{:.1}", started.elapsed().as_secs_f64()));
        let text = rec.render(google::now_utc(), &outcome, hide);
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
        let ctx = connect(rec)?;
        // 先只開不建；sync 有東西要新增時才建立
        let folder = ctx
            .ol
            .calendar_subfolder(folder_name, false)
            .map_err(|e| format!("讀 Outlook 失敗：{e}"))?;
        let create = || {
            ctx.ol
                .calendar_subfolder(folder_name, true)
                .map_err(|e| format!("建立資料夾「{folder_name}」失敗：{e}"))?
                .ok_or_else(|| format!("建立資料夾「{folder_name}」失敗"))
        };
        sync_folder(&ctx, calendar_id, folder, folder_name, &create, write, rec)
    }

    /// 連好的 Outlook 和 Google
    struct Ctx {
        ol: gcal_sync::outlook::Outlook,
        http: Http,
        access: String,
    }

    /// 先連 Outlook（沒開就不必去抓 Google），再換 Google 的 access token
    fn connect(rec: &mut runlog::Record) -> Result<Ctx, String> {
        use gcal_sync::outlook::{ConnectError, Outlook};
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
        let client = load_client()?;
        let http = Http::new();
        let access = gh::access_token(&http, &client, &refresh_token()?)?;
        Ok(Ctx { ol, http, access })
    }

    /// 全部日曆（Google 網頁版有勾、讀得到的），一個日曆一個資料夾。
    /// 一個日曆出錯不影響其他的；有錯回 Err，有擋下回 1。
    fn plan_or_sync_all(write: bool, rec: &mut runlog::Record) -> Result<i32, String> {
        use gcal_sync::targets::{self, FolderInfo, Placement};

        let ctx = connect(rec)?;
        let list = gh::list_calendars(&ctx.http, &ctx.access)?;
        let chosen = targets::sync_targets(&list);
        if chosen.is_empty() {
            return Err("Google 網頁版沒有勾任何讀得到內容的日曆。".into());
        }
        let subs = ctx
            .ol
            .calendar_subfolders()
            .map_err(|e| format!("讀 Outlook 失敗：{e}"))?;
        let infos: Vec<FolderInfo> = subs
            .iter()
            .map(|(_, n, d)| FolderInfo {
                name: n.clone(),
                description: d.clone(),
            })
            .collect();
        let pairs: Vec<(String, String)> = chosen
            .iter()
            .map(|c| (c.id.clone(), targets::folder_name_for(c)))
            .collect();
        let places = targets::place(&pairs, &infos);
        let orphans = targets::orphan_count(&pairs, &infos);
        // 日曆 ID 和名稱都不進記錄檔
        for (id, _) in &pairs {
            rec.hide(id);
        }
        for f in &infos {
            rec.hide(&f.name);
        }
        for p in &places {
            if let Placement::New(n) = p {
                rec.hide(n);
            }
        }
        rec.field("日曆", pairs.len());

        let (mut done, mut blocked, mut failed) = (0usize, 0usize, 0usize);
        for (n, ((id, _), place)) in pairs.iter().zip(&places).enumerate() {
            let (folder, name) = match place {
                Placement::Existing(i) => (Some(subs[*i].0.clone()), subs[*i].1.clone()),
                Placement::New(name) => (None, name.clone()),
            };
            let tag = targets::short_id(id);
            println!(
                "════ 日曆 {}/{}（代號 {tag}）→ Outlook「{name}」",
                n + 1,
                pairs.len()
            );
            println!();
            let create = || {
                ctx.ol
                    .add_calendar_subfolder(&name, &targets::folder_mark(id))
                    .map_err(|e| format!("建立資料夾失敗：{e}"))
            };
            let mut one = runlog::Record::default();
            let outcome = sync_folder(&ctx, id, folder, &name, &create, write, &mut one);
            match &outcome {
                Ok(0) => done += 1,
                Ok(_) => blocked += 1,
                Err(e) => {
                    failed += 1;
                    println!("{e}");
                }
            }
            for line in one.nested(&format!("日曆 {tag}"), &outcome) {
                rec.raw_item(line);
            }
            println!();
        }
        rec.field("完成", done);
        rec.field("擋下", blocked);
        rec.field("錯誤", failed);
        println!(
            "總計：{} 個日曆，完成 {done}、擋下 {blocked}、出錯 {failed}。",
            pairs.len()
        );
        if orphans > 0 {
            rec.field("清單外資料夾", orphans);
            println!(
                "另有 {orphans} 個資料夾對應的日曆已不在清單裡（網頁上取消勾選或被移除），留著沒動。"
            );
        }
        if failed > 0 {
            return Err(format!("{failed} 個日曆出錯，其他照常處理。"));
        }
        Ok(if blocked > 0 { 1 } else { 0 })
    }

    /// 比對一個日曆和一個資料夾；`write` 時照結果寫入。
    /// `folder` 是 None 表示還沒有，要新增時才呼叫 `make_folder` 建立。
    fn sync_folder(
        ctx: &Ctx,
        calendar_id: &str,
        folder: Option<gcal_sync::com::Dispatch>,
        folder_name: &str,
        make_folder: &dyn Fn() -> Result<gcal_sync::com::Dispatch, String>,
        write: bool,
        rec: &mut runlog::Record,
    ) -> Result<i32, String> {
        use gcal_sync::com::Dispatch;
        use gcal_sync::diff::{self, DeleteReason, Existing};
        use gcal_sync::google::{Event, Timing};
        use gcal_sync::oledate::DateTime;
        use gcal_sync::outlook::{self, NewAppt, When};

        let com = |e: gcal_sync::com::ComError| format!("讀 Outlook 失敗：{e}");
        let range = Range::around(google::now_utc());
        let got = gh::fetch_events(&ctx.http, &ctx.access, calendar_id, &range)?;

        let mut existing: Vec<Existing> = Vec::new();
        let mut handles: Vec<Dispatch> = Vec::new();
        let mut unmarked = 0usize;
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
                None => make_folder()?,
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

    fn pause() {
        print!("\n按 Enter 關閉視窗…");
        let _ = io::stdout().flush();
        let mut s = String::new();
        let _ = io::stdin().read_line(&mut s);
    }

    /// 印出提示、讀一行。輸入結束（例如按 Ctrl+Z）就停止。
    fn ask(prompt: &str) -> Result<String, String> {
        print!("{prompt}");
        let _ = io::stdout().flush();
        let mut s = String::new();
        match io::stdin().read_line(&mut s) {
            Ok(0) => Err("沒有輸入，停止設定。".into()),
            Ok(_) => Ok(s.trim().to_string()),
            Err(e) => Err(format!("讀不到輸入：{e}")),
        }
    }

    /// 設定精靈：放 json → 授權 → 選日曆 → 選資料夾並先比對 → 寫入並設排程。
    /// 做過的步驟再跑會跳過，所以中途關掉重開沒關係。
    fn setup() -> Result<i32, String> {
        println!("gcal-sync 設定：Google 日曆 → 傳統版 Outlook 單向同步");
        println!("隨時可以關掉視窗中止；做過的步驟，下次會跳過。");
        println!();

        println!("【1/5】Google 用戶端設定檔（client_secret.json）");
        let dir = config_dir()?;
        let path = dir.join("client_secret.json");
        let need = match load_client() {
            Ok(_) => {
                println!("已經有了。");
                su::is_yes(&ask("要換成另一個嗎？輸入 y 換，直接按 Enter 沿用：")?)
            }
            Err(_) => true,
        };
        if need {
            loop {
                let line = ask("把從 Google Cloud 下載的 JSON 檔拖進這個視窗，再按 Enter：")?;
                let p = su::clean_dropped_path(&line);
                if p.is_empty() {
                    return Err("沒有給檔案，停止設定。".into());
                }
                let text = match std::fs::read_to_string(&p) {
                    Ok(t) => t,
                    Err(e) => {
                        println!("讀不到這個檔案：{e}");
                        continue;
                    }
                };
                if let Err(e) = google::parse_client_secret(&text) {
                    println!("{e}");
                    continue;
                }
                std::fs::create_dir_all(&dir)
                    .map_err(|e| format!("建不了 {}：{e}", dir.display()))?;
                std::fs::write(&path, text)
                    .map_err(|e| format!("寫不進 {}：{e}", path.display()))?;
                // 換了用戶端，舊的 token 就不能用了
                secret::delete()?;
                println!("已存到 {}", path.display());
                break;
            }
        }
        println!();

        println!("【2/5】Google 授權（只要「查看日曆」的權限）");
        let client = load_client()?;
        let http = Http::new();
        let authorized = refresh_token()
            .ok()
            .is_some_and(|t| gh::access_token(&http, &client, &t).is_ok());
        if authorized {
            println!("已經授權過了。");
        } else {
            println!("等一下會開瀏覽器，用你的 Google 帳號同意。");
            login()?;
        }
        let access = gh::access_token(&http, &client, &refresh_token()?)?;
        println!();

        println!("【3/5】要同步哪些 Google 日曆");
        let list = gh::list_calendars(&http, &access)?;
        // 只給忙碌／空閒的日曆讀不到內容，不列
        let readable: Vec<&google::CalendarEntry> =
            list.iter().filter(|c| targets::readable(c)).collect();
        if readable.is_empty() {
            return Err("這個帳號看不到任何讀得到內容的日曆。".into());
        }
        for (i, c) in readable.iter().enumerate() {
            let mut mark = String::new();
            if c.primary {
                mark.push_str("（主要日曆）");
            }
            if !c.selected {
                mark.push_str("（網頁上沒勾，「全部」不含）");
            }
            println!("  {}. {}{mark}", i + 1, c.summary);
        }
        let all_count = readable.iter().filter(|c| c.selected).count();
        // None = 全部；Some(i) = 只同步第 i 個
        let choice: Option<usize> = loop {
            let hint = if all_count > 0 {
                format!("直接按 Enter 同步全部 {all_count} 個有勾的日曆，或輸入編號只同步一個：")
            } else {
                "輸入編號：".to_string()
            };
            let input = ask(&hint)?;
            if input.is_empty() && all_count > 0 {
                break None;
            }
            match su::pick_index(&input, readable.len(), None) {
                Some(i) => break Some(i),
                None => println!("沒有這個編號。"),
            }
        };
        println!();

        // None = 全部；Some((日曆, 資料夾)) = 單一日曆
        let single: Option<(String, String)> = match choice {
            None => {
                println!(
                    "【4/5】每個日曆在 Outlook 預設行事曆底下各一個資料夾（「Google - 日曆名稱」）"
                );
                println!("先比對一次，這一步不會寫入：");
                println!();
                let code = plan_or_sync_all(false, &mut runlog::Record::default())?;
                if code != 0 {
                    println!("有日曆被刪除保護擋下，先看上面的原因，處理好再重新執行。");
                    return Ok(code);
                }
                None
            }
            Some(i) => {
                let c = readable[i];
                // 主要日曆用 primary，排程參數裡就不會有電子郵件
                let cal = if c.primary {
                    "primary".to_string()
                } else {
                    c.id.clone()
                };
                println!("【4/5】Outlook 裡放副本的資料夾（建在預設行事曆底下）");
                let folder = loop {
                    let s = ask(&format!(
                        "資料夾名稱，直接按 Enter 用「{}」：",
                        su::DEFAULT_FOLDER
                    ))?;
                    let s = if s.is_empty() {
                        su::DEFAULT_FOLDER.to_string()
                    } else {
                        s
                    };
                    match su::check_folder_name(&s) {
                        Ok(()) => break s,
                        Err(e) => println!("{e}"),
                    }
                };
                println!();
                println!("先比對一次，這一步不會寫入：");
                println!();
                let code = plan_or_sync(&cal, &folder, false, &mut runlog::Record::default())?;
                if code != 0 {
                    return Ok(code);
                }
                Some((cal, folder))
            }
        };
        let task_args = match &single {
            None => "sync-all".to_string(),
            Some((cal, folder)) => {
                format!("sync {} {}", su::quote_arg(cal), su::quote_arg(folder))
            }
        };
        println!();
        let go = ask("要照上面寫入 Outlook，並設定每 10 分鐘自動同步嗎？輸入 y 確定：")?;
        if !su::is_yes(&go) {
            println!("沒有寫入，也沒有設定排程。");
            return Ok(0);
        }
        println!();

        println!("【5/5】安裝、第一次同步、設定排程");
        let bin = install_exes()?;
        println!();
        // 第一次同步，和排程之後跑的一樣
        let code = match &single {
            None => logged(&[], |rec| plan_or_sync_all(true, rec))?,
            Some((cal, folder)) => logged(&[cal], |rec| plan_or_sync(cal, folder, true, rec))?,
        };
        if code != 0 {
            return Ok(code);
        }
        println!();
        register_task(&bin.join("gcal-sync-task.exe"), &task_args)?;
        println!();
        println!("完成。之後只要你登入、Outlook 開著，每 10 分鐘會自動同步一次。");
        println!("記錄檔：{}", runlog::default_dir()?.display());
        println!("要移除：{} uninstall", bin.join("gcal-sync.exe").display());
        Ok(0)
    }

    /// 兩個 exe 複製到 %LOCALAPPDATA%\gcal-sync\bin（已經在那裡就不動）
    fn install_exes() -> Result<PathBuf, String> {
        let base = std::env::var_os("LOCALAPPDATA").ok_or("找不到 %LOCALAPPDATA%")?;
        let bin = PathBuf::from(base).join("gcal-sync").join("bin");
        let me = std::env::current_exe().map_err(|e| format!("找不到自己的位置：{e}"))?;
        let here = me.parent().ok_or("找不到自己所在的資料夾")?;
        let task_src = here.join("gcal-sync-task.exe");
        if !task_src.exists() {
            return Err(format!(
                "{} 裡找不到 gcal-sync-task.exe。zip 裡的兩個 exe 要放在同一個資料夾。",
                here.display()
            ));
        }
        let same = match (here.canonicalize(), bin.canonicalize()) {
            (Ok(a), Ok(b)) => a == b,
            _ => false,
        };
        if same {
            println!("程式已經在 {}", bin.display());
            return Ok(bin);
        }
        std::fs::create_dir_all(&bin).map_err(|e| format!("建不了 {}：{e}", bin.display()))?;
        let copy = |from: &Path, name: &str| {
            std::fs::copy(from, bin.join(name)).map_err(|e| {
                format!("複製 {name} 失敗：{e}\n排程可能正好在跑，等幾秒再重新執行一次。")
            })
        };
        copy(&me, "gcal-sync.exe")?;
        copy(&task_src, "gcal-sync-task.exe")?;
        println!("程式已複製到 {}", bin.display());
        Ok(bin)
    }

    /// 用 schtasks 匯入排程 XML（同名的會被取代）
    fn register_task(exe: &Path, args: &str) -> Result<(), String> {
        let name = std::env::var("USERNAME").map_err(|_| "找不到 %USERNAME%")?;
        let user = match std::env::var("USERDOMAIN") {
            Ok(d) if !d.is_empty() => format!("{d}\\{name}"),
            _ => name,
        };
        let xml = su::task_xml(&exe.to_string_lossy(), args, &user);
        let tmp = std::env::temp_dir().join("gcal-sync-task.xml");
        std::fs::write(&tmp, su::utf16le_with_bom(&xml))
            .map_err(|e| format!("寫不進 {}：{e}", tmp.display()))?;
        let st = Command::new("schtasks")
            .args(["/Create", "/TN", su::TASK_NAME, "/XML"])
            .arg(&tmp)
            .arg("/F")
            .stdout(Stdio::null())
            .status();
        let _ = std::fs::remove_file(&tmp);
        match st {
            Ok(s) if s.success() => {
                println!(
                    "已建立排程「{}」：每 10 分鐘、只在你登入時、一般權限。",
                    su::TASK_NAME
                );
                Ok(())
            }
            Ok(s) => Err(format!("建立排程失敗（schtasks 結束代碼 {:?}）", s.code())),
            Err(e) => Err(format!("執行不了 schtasks：{e}")),
        }
    }

    /// 刪排程、token、用戶端設定檔；其餘印出來讓使用者手動做
    fn uninstall() -> Result<i32, String> {
        let st = Command::new("schtasks")
            .args(["/Delete", "/TN", su::TASK_NAME, "/F"])
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .status();
        match st {
            Ok(s) if s.success() => println!("已刪除排程「{}」。", su::TASK_NAME),
            _ => println!(
                "沒有刪到排程「{}」（本來就沒有，或要到工作排程器手動刪）。",
                su::TASK_NAME
            ),
        }
        if secret::delete()? {
            println!("已刪除本機的 token（{}）。", secret::TARGET);
        }
        let dir = config_dir()?;
        let path = dir.join("client_secret.json");
        if path.exists() {
            std::fs::remove_file(&path).map_err(|e| format!("刪不掉 {}：{e}", path.display()))?;
            let _ = std::fs::remove_dir(&dir); // 空了才會刪掉
            println!("已刪除 {}", path.display());
        }
        let base = std::env::var_os("LOCALAPPDATA").map(PathBuf::from);
        println!();
        println!("還要手動做：");
        println!("  1. Outlook：行事曆清單裡，對同步用的資料夾按右鍵刪除。");
        println!("  2. Google 帳戶 →「安全性」→「第三方應用程式和服務」，移除這個程式。");
        if let Some(b) = base {
            println!(
                "  3. 關掉這個視窗後，刪除 {}（程式和記錄檔）。",
                b.join("gcal-sync").display()
            );
        }
        Ok(0)
    }

    fn ymd(d: gcal_sync::oledate::DateTime) -> String {
        format!("{:04}-{:02}-{:02}", d.year, d.month, d.day)
    }
}
