//! gcal-sync：Google 日曆 → 傳統版 Outlook 單向同步。
//!
//!   gcal-sync login            開瀏覽器授權，refresh token 存進 Windows 認證管理員
//!   gcal-sync logout           刪掉本機存的 token
//!   gcal-sync calendars        列出你看得到的日曆和 ID
//!   gcal-sync fetch <日曆ID>   抓整個同步範圍，只印筆數（階段 2 核對用）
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
    use gcal_sync::secret;

    const USAGE: &str = "用法：gcal-sync login | logout | calendars | fetch <日曆ID>";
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

    fn ymd(d: gcal_sync::oledate::DateTime) -> String {
        format!("{:04}-{:02}-{:02}", d.year, d.month, d.day)
    }
}
