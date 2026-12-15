//! 實際連 Google 的部分。只在 Windows 編譯（TLS 用系統內建的 Schannel 和憑證存放區）。
//!
//! 錯誤訊息只帶 HTTP 狀態碼和 Google 的原因代碼，不帶 token 和行程內容。

use std::net::TcpListener;
use std::time::Duration;

use ureq::tls::{RootCerts, TlsConfig, TlsProvider};
use ureq::Agent;

use crate::google::{
    self, api_error, normalize, CalendarEntry, CalendarListPage, Client, Event, EventsPage, Range,
    Result, TokenResponse,
};

const BODY_LIMIT: u64 = 50 * 1024 * 1024;
/// 安全上限：正常一頁就抓完，超過多半是分頁迴圈出錯。
const MAX_PAGES: usize = 100;

pub struct Http {
    agent: Agent,
}

impl Http {
    pub fn new() -> Self {
        let tls = TlsConfig::builder()
            .provider(TlsProvider::NativeTls)
            .root_certs(RootCerts::PlatformVerifier)
            .build();
        let config = Agent::config_builder()
            .tls_config(tls)
            .http_status_as_error(false)
            .timeout_global(Some(Duration::from_secs(60)))
            .build();
        Self {
            agent: Agent::new_with_config(config),
        }
    }

    fn post_form(&self, url: &str, body: &str) -> Result<(u16, String)> {
        let resp = self
            .agent
            .post(url)
            .header("Content-Type", "application/x-www-form-urlencoded")
            .send(body)
            .map_err(|e| format!("連不上 Google：{e}"))?;
        read(resp)
    }

    fn get(&self, url: &str, access_token: &str) -> Result<(u16, String)> {
        let resp = self
            .agent
            .get(url)
            .header("Authorization", format!("Bearer {access_token}"))
            .call()
            .map_err(|e| format!("連不上 Google：{e}"))?;
        read(resp)
    }
}

impl Default for Http {
    fn default() -> Self {
        Self::new()
    }
}

fn read(mut resp: ureq::http::Response<ureq::Body>) -> Result<(u16, String)> {
    let status = resp.status().as_u16();
    let body = resp
        .body_mut()
        .with_config()
        .limit(BODY_LIMIT)
        .read_to_string()
        .map_err(|e| format!("讀 Google 回應時中斷：{e}"))?;
    Ok((status, body))
}

/// 授權碼流程：開瀏覽器、等導回本機、換 token。傳回 refresh token。
///
/// `open_browser` 收到授權網址；開不了也沒關係，網址會另外印出來。
pub fn login(http: &Http, client: &Client, open_browser: impl Fn(&str)) -> Result<String> {
    let listener =
        TcpListener::bind("127.0.0.1:0").map_err(|e| format!("開不了本機接收埠：{e}"))?;
    let port = listener
        .local_addr()
        .map_err(|e| format!("讀不到本機接收埠：{e}"))?
        .port();
    let redirect = format!("http://127.0.0.1:{port}");
    let verifier = google::random_urlsafe(32)?;
    let state = google::random_urlsafe(16)?;
    let challenge = google::pkce_challenge(&verifier);
    let url = google::auth_url(client, &redirect, &challenge, &state);

    println!("正在開瀏覽器。沒自動開的話，把下面整串網址貼到瀏覽器：");
    println!();
    println!("{url}");
    println!();
    println!("用公司帳號登入、按「允許」，完成後回到這裡（5 分鐘內）。");
    open_browser(&url);

    let code = google::wait_for_code(&listener, &state, Duration::from_secs(300))?;
    let form = google::code_exchange_form(client, &code, &verifier, &redirect);
    let (status, body) = http.post_form(google::TOKEN_ENDPOINT, &form)?;
    let token: TokenResponse = google::parse_token(status, &body)?;
    if !google::scope_granted(token.scope.as_deref()) {
        return Err("同意畫面沒有勾「查看日曆」的權限，重跑 login 並勾選".into());
    }
    token
        .refresh_token
        .ok_or_else(|| "Google 沒有給 refresh token，重跑 login".into())
}

/// 用 refresh token 換一個短效的 access token。
pub fn access_token(http: &Http, client: &Client, refresh_token: &str) -> Result<String> {
    let form = google::refresh_form(client, refresh_token);
    let (status, body) = http.post_form(google::TOKEN_ENDPOINT, &form)?;
    Ok(google::parse_token(status, &body)?.access_token)
}

pub fn list_calendars(http: &Http, access_token: &str) -> Result<Vec<CalendarEntry>> {
    let mut all = Vec::new();
    let mut page_token: Option<String> = None;
    for _ in 0..MAX_PAGES {
        let url = google::calendar_list_url(page_token.as_deref());
        let (status, body) = http.get(&url, access_token)?;
        if status != 200 {
            return Err(api_error(status, &body));
        }
        let page: CalendarListPage =
            serde_json::from_str(&body).map_err(|e| format!("日曆清單看不懂：{e}"))?;
        all.extend(page.items);
        match page.next_page_token {
            Some(t) if !t.is_empty() => page_token = Some(t),
            _ => return Ok(all),
        }
    }
    Err(format!("日曆清單超過 {MAX_PAGES} 頁，停止"))
}

pub struct Fetched {
    pub events: Vec<Event>,
    pub pages: usize,
    /// 已取消、或不是一般行程（生日、工作地點等）而略過的筆數
    pub skipped: usize,
}

/// 抓整個範圍。任何一頁失敗就整個失敗，不回傳抓到一半的結果：
/// 只抓到一半就拿去比對，沒抓到的會被當成已刪除。
pub fn fetch_events(
    http: &Http,
    access_token: &str,
    calendar_id: &str,
    range: &Range,
) -> Result<Fetched> {
    let mut out = Fetched {
        events: Vec::new(),
        pages: 0,
        skipped: 0,
    };
    let mut page_token: Option<String> = None;
    loop {
        if out.pages >= MAX_PAGES {
            return Err(format!("超過 {MAX_PAGES} 頁還沒抓完，停止"));
        }
        let n = out.pages + 1;
        let url = google::events_url(calendar_id, range, page_token.as_deref());
        let (status, body) = http.get(&url, access_token)?;
        if status != 200 {
            return Err(format!("第 {n} 頁失敗：{}", api_error(status, &body)));
        }
        let page: EventsPage =
            serde_json::from_str(&body).map_err(|e| format!("第 {n} 頁看不懂：{e}"))?;
        out.pages = n;
        for raw in page.items {
            match normalize(raw)? {
                Some(e) => out.events.push(e),
                None => out.skipped += 1,
            }
        }
        match page.next_page_token {
            Some(t) if !t.is_empty() => page_token = Some(t),
            _ => return Ok(out),
        }
    }
}
