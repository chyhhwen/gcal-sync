//! Google 日曆端：授權（桌面應用程式 OAuth＋PKCE）和行程資料的解析。
//!
//! 這個檔案不連網路，全部可以在任何平台跑單元測試。
//! 真正送出 HTTP 的部分在 `google_http.rs`（只在 Windows 編譯）。

use std::io::{Read, Write};
use std::net::TcpListener;
use std::time::{Duration, Instant};

use serde::Deserialize;
use sha2::{Digest, Sha256};

use crate::oledate::DateTime;

pub const AUTH_ENDPOINT: &str = "https://accounts.google.com/o/oauth2/v2/auth";
pub const TOKEN_ENDPOINT: &str = "https://oauth2.googleapis.com/token";
pub const API_BASE: &str = "https://www.googleapis.com/calendar/v3";
/// 只讀。日曆清單和行程都讀得到，改不了 Google 上的任何東西。
pub const SCOPE: &str = "https://www.googleapis.com/auth/calendar.readonly";

/// 同步範圍：過去 30 天到未來 180 天，用台北時間的 00:00 切。
pub const PAST_DAYS: i64 = 30;
pub const FUTURE_DAYS: i64 = 180;
pub const TAIPEI_OFFSET_SECS: i64 = 8 * 3600;
/// Google 一頁最多 2500 筆。
pub const PAGE_SIZE: u32 = 2500;

pub type Result<T> = std::result::Result<T, String>;

// ───────────── 用戶端設定檔（從 Google Cloud 下載的 JSON） ─────────────

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Client {
    pub client_id: String,
    /// 桌面應用程式的 secret 不算真正的祕密，Google 說可省略，有就帶上。
    pub client_secret: Option<String>,
}

pub fn parse_client_secret(json: &str) -> Result<Client> {
    #[derive(Deserialize)]
    struct File {
        installed: Option<Installed>,
        web: Option<serde_json::Value>,
    }
    #[derive(Deserialize)]
    struct Installed {
        client_id: String,
        client_secret: Option<String>,
    }

    let json = json.trim_start_matches('\u{feff}');
    let file: File =
        serde_json::from_str(json).map_err(|e| format!("用戶端設定檔不是 Google 的格式：{e}"))?;
    match (file.installed, file.web) {
        (Some(i), _) if !i.client_id.is_empty() => Ok(Client {
            client_id: i.client_id,
            client_secret: i.client_secret.filter(|s| !s.is_empty()),
        }),
        (None, Some(_)) => {
            Err("這是「網頁應用程式」的設定檔，建立 OAuth 用戶端時要選「電腦版應用程式」".into())
        }
        _ => Err("用戶端設定檔裡沒有 client_id".into()),
    }
}

// ───────────── PKCE 和網址編碼 ─────────────

const B64URL: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";

/// Base64url，不補等號（RFC 7636 要的格式）。
pub fn base64url(bytes: &[u8]) -> String {
    let mut out = String::with_capacity(bytes.len().div_ceil(3) * 4);
    for chunk in bytes.chunks(3) {
        let b = [
            chunk[0],
            *chunk.get(1).unwrap_or(&0),
            *chunk.get(2).unwrap_or(&0),
        ];
        let n = (u32::from(b[0]) << 16) | (u32::from(b[1]) << 8) | u32::from(b[2]);
        let chars = chunk.len() + 1;
        for i in 0..chars {
            out.push(B64URL[(n >> (18 - 6 * i) & 63) as usize] as char);
        }
    }
    out
}

/// 隨機字串：`n` 個隨機位元組轉 base64url。32 位元組得到 43 字元，剛好是 PKCE 的下限。
pub fn random_urlsafe(n: usize) -> Result<String> {
    let mut buf = vec![0u8; n];
    getrandom::fill(&mut buf).map_err(|e| format!("取不到亂數：{e}"))?;
    Ok(base64url(&buf))
}

/// code_challenge = BASE64URL(SHA256(code_verifier))
pub fn pkce_challenge(verifier: &str) -> String {
    base64url(&Sha256::digest(verifier.as_bytes()))
}

/// 百分比編碼：只留 RFC 3986 的 unreserved 字元。
pub fn percent_encode(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for &b in s.as_bytes() {
        if b.is_ascii_alphanumeric() || matches!(b, b'-' | b'.' | b'_' | b'~') {
            out.push(b as char);
        } else {
            out.push_str(&format!("%{b:02X}"));
        }
    }
    out
}

/// 解百分比編碼，`+` 當空白（表單格式）。壞掉的 `%` 原樣保留。
pub fn percent_decode(s: &str) -> String {
    let bytes = s.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        match bytes[i] {
            b'+' => out.push(b' '),
            b'%' if i + 2 < bytes.len() => {
                let hex = std::str::from_utf8(&bytes[i + 1..i + 3]).ok();
                match hex.and_then(|h| u8::from_str_radix(h, 16).ok()) {
                    Some(v) => {
                        out.push(v);
                        i += 2;
                    }
                    None => out.push(b'%'),
                }
            }
            b => out.push(b),
        }
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// `a=1&b=2` → [("a","1"),("b","2")]
pub fn parse_query(q: &str) -> Vec<(String, String)> {
    q.split('&')
        .filter(|p| !p.is_empty())
        .map(|p| match p.split_once('=') {
            Some((k, v)) => (percent_decode(k), percent_decode(v)),
            None => (percent_decode(p), String::new()),
        })
        .collect()
}

pub fn form_encode(pairs: &[(&str, &str)]) -> String {
    pairs
        .iter()
        .map(|(k, v)| format!("{}={}", percent_encode(k), percent_encode(v)))
        .collect::<Vec<_>>()
        .join("&")
}

// ───────────── 授權流程 ─────────────

pub fn auth_url(client: &Client, redirect_uri: &str, challenge: &str, state: &str) -> String {
    format!(
        "{AUTH_ENDPOINT}?{}",
        form_encode(&[
            ("client_id", &client.client_id),
            ("redirect_uri", redirect_uri),
            ("response_type", "code"),
            ("scope", SCOPE),
            ("code_challenge", challenge),
            ("code_challenge_method", "S256"),
            ("state", state),
            ("access_type", "offline"),
            // 每次都顯示同意畫面，確保拿得到新的 refresh token
            ("prompt", "consent"),
        ])
    )
}

pub fn code_exchange_form(client: &Client, code: &str, verifier: &str, redirect: &str) -> String {
    let mut pairs = vec![
        ("client_id", client.client_id.as_str()),
        ("code", code),
        ("code_verifier", verifier),
        ("grant_type", "authorization_code"),
        ("redirect_uri", redirect),
    ];
    if let Some(s) = &client.client_secret {
        pairs.push(("client_secret", s));
    }
    form_encode(&pairs)
}

pub fn refresh_form(client: &Client, refresh_token: &str) -> String {
    let mut pairs = vec![
        ("client_id", client.client_id.as_str()),
        ("grant_type", "refresh_token"),
        ("refresh_token", refresh_token),
    ];
    if let Some(s) = &client.client_secret {
        pairs.push(("client_secret", s));
    }
    form_encode(&pairs)
}

#[derive(Debug, Deserialize)]
pub struct TokenResponse {
    pub access_token: String,
    pub refresh_token: Option<String>,
    pub expires_in: Option<i64>,
    pub scope: Option<String>,
}

/// 解析 token 端點的回應。錯誤訊息只帶 Google 的錯誤碼，不帶任何 token。
pub fn parse_token(status: u16, body: &str) -> Result<TokenResponse> {
    #[derive(Deserialize)]
    struct OAuthError {
        error: String,
        error_description: Option<String>,
    }
    if (200..300).contains(&status) {
        return serde_json::from_str(body).map_err(|e| format!("token 回應看不懂：{e}"));
    }
    match serde_json::from_str::<OAuthError>(body) {
        Ok(e) if e.error == "invalid_grant" => Err(format!(
            "授權已失效（invalid_grant），重跑 gcal-sync login。Google 說明：{}",
            e.error_description.unwrap_or_default()
        )),
        Ok(e) => Err(format!(
            "Google 拒絕（HTTP {status}，{}）：{}",
            e.error,
            e.error_description.unwrap_or_default()
        )),
        Err(_) => Err(format!("Google 回 HTTP {status}")),
    }
}

/// 使用者在同意畫面可能取消勾選日曆權限，換到的 token 就讀不了日曆。
pub fn scope_granted(granted: Option<&str>) -> bool {
    granted.is_some_and(|s| s.split(' ').any(|x| x == SCOPE))
}

/// 等瀏覽器被導回 `http://127.0.0.1:埠號/?code=…&state=…`，傳回授權碼。
///
/// 其他請求（例如 favicon）回 404 後繼續等。state 不符就整個放棄。
pub fn wait_for_code(listener: &TcpListener, state: &str, timeout: Duration) -> Result<String> {
    listener
        .set_nonblocking(true)
        .map_err(|e| format!("本機接收埠設定失敗：{e}"))?;
    let deadline = Instant::now() + timeout;
    loop {
        let (mut stream, _) = match listener.accept() {
            Ok(conn) => conn,
            Err(e) if e.kind() == std::io::ErrorKind::WouldBlock => {
                if Instant::now() > deadline {
                    return Err(format!(
                        "{} 分鐘內沒有完成授權，重跑 gcal-sync login",
                        timeout.as_secs() / 60
                    ));
                }
                std::thread::sleep(Duration::from_millis(100));
                continue;
            }
            Err(e) => return Err(format!("本機接收埠出錯：{e}")),
        };
        let _ = stream.set_nonblocking(false);
        let _ = stream.set_read_timeout(Some(Duration::from_secs(5)));
        let target = match read_request_target(&mut stream) {
            Some(t) => t,
            None => continue,
        };
        let (path, query) = target.split_once('?').unwrap_or((&target, ""));
        let params = parse_query(query);
        let get = |k: &str| params.iter().find(|(n, _)| n == k).map(|(_, v)| v.as_str());

        if path != "/" || (get("code").is_none() && get("error").is_none()) {
            respond(&mut stream, "404 Not Found", "這裡沒有東西。");
            continue;
        }
        if get("state") != Some(state) {
            respond(
                &mut stream,
                "400 Bad Request",
                "驗證碼不符，已停止。請回到終端機。",
            );
            return Err("回傳的 state 和送出的不同，已停止（可能不是這次發出的授權）".into());
        }
        if let Some(err) = get("error") {
            respond(&mut stream, "200 OK", "沒有完成授權。請回到終端機。");
            return Err(format!("Google 回傳錯誤：{err}"));
        }
        let code = get("code").unwrap_or_default().to_string();
        respond(
            &mut stream,
            "200 OK",
            "授權完成，可以關掉這個分頁，回到終端機。",
        );
        return Ok(code);
    }
}

/// 讀 HTTP 請求的第一行，取出 `GET <target> HTTP/1.1` 的 target。
fn read_request_target(stream: &mut impl Read) -> Option<String> {
    let mut buf = Vec::new();
    let mut chunk = [0u8; 1024];
    while !buf.windows(2).any(|w| w == b"\r\n") && buf.len() < 16 * 1024 {
        let n = stream.read(&mut chunk).ok()?;
        if n == 0 {
            break;
        }
        buf.extend_from_slice(&chunk[..n]);
    }
    let text = String::from_utf8_lossy(&buf);
    let line = text.lines().next()?;
    let mut parts = line.split(' ');
    let method = parts.next()?;
    let target = parts.next()?;
    (method == "GET").then(|| target.to_string())
}

fn respond(stream: &mut impl Write, status: &str, message: &str) {
    let body = format!(
        "<!DOCTYPE html><html lang=\"zh-Hant\"><meta charset=\"utf-8\">\
         <title>gcal-sync</title><p style=\"font:16px sans-serif\">{message}</p></html>"
    );
    let _ = write!(
        stream,
        "HTTP/1.1 {status}\r\nContent-Type: text/html; charset=utf-8\r\n\
         Content-Length: {}\r\nConnection: close\r\n\r\n{body}",
        body.len()
    );
    let _ = stream.flush();
}

// ───────────── 範圍 ─────────────

/// 台北時間的日期區間，`[first_day, end_day)`，兩端都是 00:00。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Range {
    pub today: DateTime,
    pub first_day: DateTime,
    pub end_day: DateTime,
}

impl Range {
    pub fn around(now_utc: DateTime) -> Self {
        let today = now_utc.add_seconds(TAIPEI_OFFSET_SECS).midnight();
        Self {
            today,
            first_day: today.add_days(-PAST_DAYS),
            end_day: today.add_days(FUTURE_DAYS),
        }
    }

    pub fn time_min(&self) -> String {
        taipei_rfc3339(self.first_day)
    }

    pub fn time_max(&self) -> String {
        taipei_rfc3339(self.end_day)
    }
}

fn taipei_rfc3339(d: DateTime) -> String {
    format!(
        "{:04}-{:02}-{:02}T{:02}:{:02}:{:02}+08:00",
        d.year, d.month, d.day, d.hour, d.minute, d.second
    )
}

pub fn now_utc() -> DateTime {
    let secs = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs() as i64)
        .unwrap_or(0);
    DateTime::from_unix(secs)
}

// ───────────── API 網址 ─────────────

/// 只要同步用得到的欄位。`maxAttendees=1` 讓 Google 只回你自己的回覆狀態，
/// 不帶其他與會者名單。
const EVENT_FIELDS: &str = "nextPageToken,items(id,status,summary,location,start,end,\
                            eventType,attendees(self,responseStatus))";

pub fn events_url(calendar_id: &str, range: &Range, page_token: Option<&str>) -> String {
    let size = PAGE_SIZE.to_string();
    let min = range.time_min();
    let max = range.time_max();
    let mut pairs = vec![
        ("singleEvents", "true"),
        ("eventTypes", "default"),
        ("timeMin", min.as_str()),
        ("timeMax", max.as_str()),
        ("maxResults", size.as_str()),
        ("maxAttendees", "1"),
        ("fields", EVENT_FIELDS),
    ];
    if let Some(t) = page_token {
        pairs.push(("pageToken", t));
    }
    format!(
        "{API_BASE}/calendars/{}/events?{}",
        percent_encode(calendar_id),
        form_encode(&pairs)
    )
}

pub fn calendar_list_url(page_token: Option<&str>) -> String {
    let mut pairs = vec![
        ("maxResults", "250"),
        (
            "fields",
            "nextPageToken,items(id,summary,accessRole,primary,selected)",
        ),
    ];
    if let Some(t) = page_token {
        pairs.push(("pageToken", t));
    }
    format!("{API_BASE}/users/me/calendarList?{}", form_encode(&pairs))
}

/// Calendar API 的錯誤回應只取狀態碼和原因代碼。
pub fn api_error(status: u16, body: &str) -> String {
    let reason = serde_json::from_str::<serde_json::Value>(body)
        .ok()
        .and_then(|v| {
            let e = v.get("error")?;
            let reason = e
                .pointer("/errors/0/reason")
                .and_then(|r| r.as_str())
                .or_else(|| e.get("status").and_then(|s| s.as_str()))?;
            Some(reason.to_string())
        })
        .unwrap_or_default();
    let hint = match status {
        401 => "：授權失效，重跑 gcal-sync login",
        403 if reason.contains("accessNotConfigured") || reason.contains("PERMISSION_DENIED") => {
            "：Google Cloud 專案還沒啟用 Google Calendar API"
        }
        404 => "：找不到這個日曆，用 gcal-sync calendars 確認 ID",
        _ => "",
    };
    format!("Google 日曆 API 回 HTTP {status} {reason}{hint}")
}

// ───────────── 回應解析 ─────────────

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CalendarListPage {
    #[serde(default)]
    pub items: Vec<CalendarEntry>,
    pub next_page_token: Option<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CalendarEntry {
    pub id: String,
    #[serde(default)]
    pub summary: String,
    #[serde(default)]
    pub access_role: String,
    #[serde(default)]
    pub primary: bool,
    /// 網頁版左邊有勾起來（顯示中）
    #[serde(default)]
    pub selected: bool,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct EventsPage {
    #[serde(default)]
    pub items: Vec<RawEvent>,
    pub next_page_token: Option<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RawEvent {
    pub id: String,
    #[serde(default)]
    pub status: String,
    pub summary: Option<String>,
    pub location: Option<String>,
    pub start: Option<RawTime>,
    pub end: Option<RawTime>,
    pub event_type: Option<String>,
    #[serde(default)]
    pub attendees: Vec<RawAttendee>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RawTime {
    pub date: Option<String>,
    pub date_time: Option<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RawAttendee {
    #[serde(rename = "self", default)]
    pub is_self: bool,
    pub response_status: Option<String>,
}

/// 一般行程存 UTC，全天行程存日期（00:00、不帶時區，結束日不含當天）。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Timing {
    Timed {
        start_utc: DateTime,
        end_utc: DateTime,
    },
    AllDay {
        start: DateTime,
        end: DateTime,
    },
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Event {
    pub id: String,
    pub title: String,
    pub location: String,
    pub timing: Timing,
    /// 你在這個行程的回覆是「不參加」。網頁版可能設定成不顯示。
    pub declined: bool,
}

/// 轉成同步用的形式。已取消或不是一般行程就傳回 `None`。
/// 錯誤訊息只帶 Google ID，不帶標題。
pub fn normalize(raw: RawEvent) -> Result<Option<Event>> {
    if raw.status == "cancelled" || raw.event_type.as_deref().is_some_and(|t| t != "default") {
        return Ok(None);
    }
    let id = raw.id;
    let (start, end) = match (raw.start, raw.end) {
        (Some(s), Some(e)) => (s, e),
        _ => return Err(format!("行程 {id} 沒有開始或結束時間")),
    };
    let timing = match (start.date, start.date_time, end.date, end.date_time) {
        (Some(s), None, Some(e), None) => Timing::AllDay {
            start: parse_date(&s).map_err(|m| format!("行程 {id}：{m}"))?,
            end: parse_date(&e).map_err(|m| format!("行程 {id}：{m}"))?,
        },
        (None, Some(s), None, Some(e)) => Timing::Timed {
            start_utc: parse_rfc3339(&s).map_err(|m| format!("行程 {id}：{m}"))?,
            end_utc: parse_rfc3339(&e).map_err(|m| format!("行程 {id}：{m}"))?,
        },
        _ => return Err(format!("行程 {id} 的開始和結束格式不一致")),
    };
    let declined = raw
        .attendees
        .iter()
        .any(|a| a.is_self && a.response_status.as_deref() == Some("declined"));
    Ok(Some(Event {
        id,
        title: raw.summary.unwrap_or_default(),
        location: raw.location.unwrap_or_default(),
        timing,
        declined,
    }))
}

/// `2026-12-25` → 2026-12-25 00:00
pub fn parse_date(s: &str) -> Result<DateTime> {
    let b = s.as_bytes();
    if b.len() != 10 || b[4] != b'-' || b[7] != b'-' {
        return Err(format!("日期格式不對：{s}"));
    }
    let year = num(&s[0..4])? as i32;
    let month = num(&s[5..7])?;
    let day = num(&s[8..10])?;
    check_date(year, month, day, s)?;
    Ok(DateTime::new(year, month, day, 0, 0, 0))
}

/// `2026-12-15T10:00:00+08:00`、`…Z`、`…10:00:00.123-05:30` → UTC
pub fn parse_rfc3339(s: &str) -> Result<DateTime> {
    let bad = || format!("時間格式不對：{s}");
    if s.len() < 20 || !matches!(s.as_bytes()[10], b'T' | b't') {
        return Err(bad());
    }
    let date = parse_date(&s[..10])?;
    let b = s.as_bytes();
    if b[13] != b':' || b[16] != b':' {
        return Err(bad());
    }
    let hour = num(&s[11..13])?;
    let minute = num(&s[14..16])?;
    let second = num(&s[17..19])?;
    if hour > 23 || minute > 59 || second > 60 {
        return Err(bad());
    }
    let mut rest = &s[19..];
    if let Some(frac) = rest.strip_prefix('.') {
        let digits = frac.bytes().take_while(u8::is_ascii_digit).count();
        if digits == 0 {
            return Err(bad());
        }
        rest = &frac[digits..]; // 毫秒以下不需要
    }
    let offset_secs = match rest {
        "Z" | "z" => 0,
        _ if rest.len() == 6 && rest.as_bytes()[3] == b':' => {
            let sign = match rest.as_bytes()[0] {
                b'+' => 1,
                b'-' => -1,
                _ => return Err(bad()),
            };
            let h = num(&rest[1..3])?;
            let m = num(&rest[4..6])?;
            if h > 23 || m > 59 {
                return Err(bad());
            }
            sign * i64::from(h * 3600 + m * 60)
        }
        _ => return Err(bad()),
    };
    let local = DateTime::new(
        date.year,
        date.month,
        date.day,
        hour,
        minute,
        second.min(59),
    );
    Ok(local.add_seconds(-offset_secs))
}

fn num(s: &str) -> Result<u32> {
    if s.is_empty() || !s.bytes().all(|c| c.is_ascii_digit()) {
        return Err(format!("不是數字：{s}"));
    }
    s.parse().map_err(|_| format!("不是數字：{s}"))
}

fn check_date(year: i32, month: u32, day: u32, s: &str) -> Result<()> {
    let leap = (year % 4 == 0 && year % 100 != 0) || year % 400 == 0;
    let days = match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 if leap => 29,
        2 => 28,
        _ => return Err(format!("月份不對：{s}")),
    };
    if day == 0 || day > days {
        return Err(format!("日期不對：{s}"));
    }
    Ok(())
}

// ───────────── 分頁 ─────────────

/// 安全上限：正常一頁就抓完，超過多半是分頁迴圈出錯。
pub const MAX_PAGES: usize = 100;

pub struct Fetched {
    pub events: Vec<Event>,
    pub pages: usize,
    /// 已取消、或不是一般行程（生日、工作地點等）而略過的筆數
    pub skipped: usize,
}

/// 一頁一頁抓到沒有 `nextPageToken` 為止。`get_page` 收到上一頁給的 token。
///
/// 任何一頁失敗就整個失敗，不回傳抓到一半的結果：
/// 只抓到一半就拿去比對，沒抓到的會被當成已刪除（plan.md「不能違反的」）。
pub fn collect_pages(
    mut get_page: impl FnMut(Option<&str>) -> Result<EventsPage>,
) -> Result<Fetched> {
    let mut out = Fetched {
        events: Vec::new(),
        pages: 0,
        skipped: 0,
    };
    let mut token: Option<String> = None;
    loop {
        if out.pages >= MAX_PAGES {
            return Err(format!("超過 {MAX_PAGES} 頁還沒抓完，停止"));
        }
        let n = out.pages + 1;
        let page = get_page(token.as_deref()).map_err(|e| format!("第 {n} 頁失敗：{e}"))?;
        out.pages = n;
        for raw in page.items {
            match normalize(raw)? {
                Some(e) => out.events.push(e),
                None => out.skipped += 1,
            }
        }
        match page.next_page_token {
            Some(t) if !t.is_empty() => token = Some(t),
            _ => return Ok(out),
        }
    }
}

// ───────────── 筆數統計（階段 2 人工核對用，不印標題） ─────────────

#[derive(Debug, Default, PartialEq, Eq)]
pub struct Summary {
    pub total: usize,
    pub timed: usize,
    pub all_day: usize,
    /// 跨過台北時間午夜的一般行程，或超過一天的全天行程
    pub multi_day: usize,
    pub declined: usize,
    /// 同一個 Google ID 出現不只一次（正常應為 0）
    pub duplicate_ids: usize,
    /// 每天（台北時間）有幾筆行程碰到那天，(日期, 筆數, 其中已拒絕)
    pub per_day: Vec<(DateTime, usize, usize)>,
}

pub fn summarize(events: &[Event], from_day: DateTime, days: i64) -> Summary {
    let mut s = Summary {
        total: events.len(),
        ..Summary::default()
    };
    let mut ids: Vec<&str> = events.iter().map(|e| e.id.as_str()).collect();
    ids.sort_unstable();
    s.duplicate_ids = ids.windows(2).filter(|w| w[0] == w[1]).count();

    // 每筆行程換成台北時間的 [開始, 結束) 秒數
    let spans: Vec<(i64, i64, bool)> = events
        .iter()
        .map(|e| {
            let (a, b) = local_span(e.timing);
            (a, b, e.declined)
        })
        .collect();
    for e in events {
        match e.timing {
            Timing::Timed { .. } => s.timed += 1,
            Timing::AllDay { .. } => s.all_day += 1,
        }
        let (a, b) = local_span(e.timing);
        if DateTime::from_unix(a).midnight() != DateTime::from_unix((b - 1).max(a)).midnight() {
            s.multi_day += 1;
        }
        if e.declined {
            s.declined += 1;
        }
    }
    for i in 0..days {
        let day = from_day.add_days(i);
        let (d0, d1) = (day.to_unix(), day.add_days(1).to_unix());
        let mut n = 0;
        let mut declined = 0;
        for &(a, b, dec) in &spans {
            // 碰到這天：和 [d0, d1) 有重疊；長度 0 的行程看開始時間
            let touches = if a == b {
                d0 <= a && a < d1
            } else {
                a < d1 && b > d0
            };
            if touches {
                n += 1;
                if dec {
                    declined += 1;
                }
            }
        }
        s.per_day.push((day, n, declined));
    }
    s
}

/// 台北時間的 [開始, 結束)，以「把台北時間當 UTC」的秒數表示。
pub fn local_span(t: Timing) -> (i64, i64) {
    match t {
        Timing::Timed { start_utc, end_utc } => (
            start_utc.to_unix() + TAIPEI_OFFSET_SECS,
            end_utc.to_unix() + TAIPEI_OFFSET_SECS,
        ),
        Timing::AllDay { start, end } => (start.to_unix(), end.to_unix()),
    }
}

pub fn weekday_zh(d: DateTime) -> &'static str {
    ["日", "一", "二", "三", "四", "五", "六"][d.weekday() as usize]
}

#[cfg(test)]
mod tests {
    use super::*;

    fn dt(y: i32, mo: u32, d: u32, h: u32, mi: u32) -> DateTime {
        DateTime::new(y, mo, d, h, mi, 0)
    }

    #[test]
    fn base64url_matches_rfc4648_vectors() {
        // RFC 4648 第 10 節，去掉補位的等號
        let cases = [
            ("", ""),
            ("f", "Zg"),
            ("fo", "Zm8"),
            ("foo", "Zm9v"),
            ("foob", "Zm9vYg"),
            ("fooba", "Zm9vYmE"),
            ("foobar", "Zm9vYmFy"),
        ];
        for (input, want) in cases {
            assert_eq!(base64url(input.as_bytes()), want);
        }
        assert_eq!(base64url(&[0xfb, 0xff]), "-_8");
    }

    #[test]
    fn pkce_matches_rfc7636_appendix_b() {
        let verifier = "dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk";
        assert_eq!(
            pkce_challenge(verifier),
            "E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM"
        );
    }

    #[test]
    fn random_is_43_chars_and_differs() {
        let a = random_urlsafe(32).unwrap();
        let b = random_urlsafe(32).unwrap();
        assert_eq!(a.len(), 43);
        assert_ne!(a, b);
        assert!(a.bytes().all(|c| B64URL.contains(&c)));
    }

    #[test]
    fn percent_round_trip() {
        let s = "a b/c?d=e&f+g~h.i_j-k@中文%";
        let enc = percent_encode(s);
        assert!(enc
            .bytes()
            .all(|c| c.is_ascii_alphanumeric() || b"%-._~".contains(&c)));
        assert_eq!(percent_decode(&enc), s);
        assert_eq!(percent_decode("a+b%20c"), "a b c");
        assert_eq!(percent_decode("100%"), "100%");
        assert_eq!(percent_decode("%zz%4"), "%zz%4");
    }

    #[test]
    fn query_parsing() {
        let q = parse_query("state=abc&code=4%2F0Ab_x&scope=https%3A%2F%2Fx+y&flag");
        assert_eq!(
            q,
            vec![
                ("state".into(), "abc".into()),
                ("code".into(), "4/0Ab_x".into()),
                ("scope".into(), "https://x y".into()),
                ("flag".into(), String::new()),
            ]
        );
    }

    #[test]
    fn client_secret_file() {
        let ok = r#"{"installed":{"client_id":"123.apps.googleusercontent.com",
            "client_secret":"s","redirect_uris":["http://localhost"]}}"#;
        assert_eq!(
            parse_client_secret(ok).unwrap(),
            Client {
                client_id: "123.apps.googleusercontent.com".into(),
                client_secret: Some("s".into())
            }
        );
        let bom = format!("\u{feff}{ok}");
        assert!(parse_client_secret(&bom).is_ok());
        let no_secret = r#"{"installed":{"client_id":"x"}}"#;
        assert_eq!(parse_client_secret(no_secret).unwrap().client_secret, None);
        let web = r#"{"web":{"client_id":"x"}}"#;
        assert!(parse_client_secret(web).unwrap_err().contains("電腦版"));
        assert!(parse_client_secret("not json").is_err());
    }

    #[test]
    fn auth_url_has_required_params() {
        let c = Client {
            client_id: "id.apps".into(),
            client_secret: None,
        };
        let url = auth_url(&c, "http://127.0.0.1:5555", "chal", "st");
        let (base, q) = url.split_once('?').unwrap();
        assert_eq!(base, AUTH_ENDPOINT);
        let q = parse_query(q);
        let get = |k: &str| q.iter().find(|(n, _)| n == k).map(|(_, v)| v.clone());
        assert_eq!(
            get("redirect_uri").as_deref(),
            Some("http://127.0.0.1:5555")
        );
        assert_eq!(get("scope").as_deref(), Some(SCOPE));
        assert_eq!(get("code_challenge_method").as_deref(), Some("S256"));
        assert_eq!(get("state").as_deref(), Some("st"));
        assert_eq!(get("response_type").as_deref(), Some("code"));
    }

    #[test]
    fn token_forms_include_secret_only_when_present() {
        let mut c = Client {
            client_id: "id".into(),
            client_secret: None,
        };
        assert!(!refresh_form(&c, "r").contains("client_secret"));
        c.client_secret = Some("s".into());
        let f = refresh_form(&c, "1//r t");
        assert!(f.contains("client_secret=s"));
        assert!(f.contains("refresh_token=1%2F%2Fr%20t"));
        let f = code_exchange_form(&c, "4/c", "ver", "http://127.0.0.1:1");
        assert!(f.contains("grant_type=authorization_code"));
        assert!(f.contains("code_verifier=ver"));
    }

    #[test]
    fn token_parsing_and_errors() {
        let t = parse_token(200, r#"{"access_token":"a","refresh_token":"r","expires_in":3599,"scope":"https://www.googleapis.com/auth/calendar.readonly","token_type":"Bearer"}"#).unwrap();
        assert_eq!(t.refresh_token.as_deref(), Some("r"));
        assert!(scope_granted(t.scope.as_deref()));
        assert!(!scope_granted(Some("openid email")));
        assert!(!scope_granted(None));
        let e = parse_token(
            400,
            r#"{"error":"invalid_grant","error_description":"Token has been expired or revoked."}"#,
        )
        .unwrap_err();
        assert!(e.contains("login"));
        let e = parse_token(401, r#"{"error":"invalid_client"}"#).unwrap_err();
        assert!(e.contains("invalid_client"));
        assert!(parse_token(502, "<html>").unwrap_err().contains("502"));
    }

    #[test]
    fn rfc3339_to_utc() {
        assert_eq!(
            parse_rfc3339("2026-12-15T10:00:00+08:00").unwrap(),
            dt(2026, 12, 15, 2, 0)
        );
        assert_eq!(
            parse_rfc3339("2026-12-15T10:00:00Z").unwrap(),
            dt(2026, 12, 15, 10, 0)
        );
        // 跨日、跨年、半小時時差、毫秒
        assert_eq!(
            parse_rfc3339("2027-01-01T05:00:00+08:00").unwrap(),
            dt(2026, 12, 31, 21, 0)
        );
        assert_eq!(
            parse_rfc3339("2026-12-31T20:30:00.250-05:30").unwrap(),
            DateTime::new(2027, 1, 1, 2, 0, 0)
        );
        for bad in [
            "2026-12-15",
            "2026-12-15 10:00:00+08:00",
            "2026-12-15T10:00:00",
            "2026-12-15T10:00:00+0800",
            "2026-13-15T10:00:00Z",
            "2026-02-29T10:00:00Z",
            "2026-12-15T24:00:00Z",
            "2026-12-15T10:00:00.Z",
        ] {
            assert!(parse_rfc3339(bad).is_err(), "{bad}");
        }
    }

    #[test]
    fn dates() {
        assert_eq!(parse_date("2028-02-29").unwrap(), dt(2028, 2, 29, 0, 0));
        assert!(parse_date("2027-02-29").is_err());
        assert!(parse_date("2026-1-05").is_err());
        assert!(parse_date("2026-12-32").is_err());
    }

    #[test]
    fn range_uses_taipei_midnight() {
        // UTC 12-14 17:00 已經是台北 12-15 01:00
        let r = Range::around(dt(2026, 12, 14, 17, 0));
        assert_eq!(r.today, dt(2026, 12, 15, 0, 0));
        assert_eq!(r.time_min(), "2026-11-15T00:00:00+08:00");
        assert_eq!(r.time_max(), "2027-06-13T00:00:00+08:00");
        // UTC 12-14 15:59 還是台北 12-14
        assert_eq!(
            Range::around(dt(2026, 12, 14, 15, 59)).today,
            dt(2026, 12, 14, 0, 0)
        );
    }

    #[test]
    fn events_url_params() {
        let r = Range::around(dt(2026, 12, 15, 2, 0));
        let url = events_url("c_abc@group.calendar.google.com", &r, Some("tok/1"));
        let (base, q) = url.split_once('?').unwrap();
        assert_eq!(
            base,
            format!("{API_BASE}/calendars/c_abc%40group.calendar.google.com/events")
        );
        let q = parse_query(q);
        let get = |k: &str| q.iter().find(|(n, _)| n == k).map(|(_, v)| v.clone());
        assert_eq!(get("singleEvents").as_deref(), Some("true"));
        assert_eq!(get("eventTypes").as_deref(), Some("default"));
        assert_eq!(get("timeMin").as_deref(), Some("2026-11-15T00:00:00+08:00"));
        assert_eq!(get("maxResults").as_deref(), Some("2500"));
        assert_eq!(get("pageToken").as_deref(), Some("tok/1"));
        assert!(!events_url("primary", &r, None).contains("pageToken"));
    }

    #[test]
    fn api_errors_are_short() {
        let body = r#"{"error":{"code":403,"message":"Google Calendar API has not been used","errors":[{"reason":"accessNotConfigured"}],"status":"PERMISSION_DENIED"}}"#;
        let m = api_error(403, body);
        assert!(m.contains("accessNotConfigured") && m.contains("啟用"));
        assert!(!m.contains("has not been used"));
        assert!(api_error(404, "{}").contains("calendars"));
    }

    fn raw(json: &str) -> RawEvent {
        serde_json::from_str(json).unwrap()
    }

    #[test]
    fn normalize_events() {
        let timed = raw(
            r#"{"id":"a","status":"confirmed","summary":"週會","location":"3F",
            "start":{"dateTime":"2026-12-15T10:00:00+08:00","timeZone":"Asia/Taipei"},
            "end":{"dateTime":"2026-12-15T11:00:00+08:00"},"eventType":"default",
            "attendees":[{"self":true,"responseStatus":"declined"}]}"#,
        );
        let e = normalize(timed).unwrap().unwrap();
        assert_eq!(e.title, "週會");
        assert!(e.declined);
        assert_eq!(
            e.timing,
            Timing::Timed {
                start_utc: dt(2026, 12, 15, 2, 0),
                end_utc: dt(2026, 12, 15, 3, 0)
            }
        );

        let all_day = raw(r#"{"id":"b","status":"confirmed",
            "start":{"date":"2026-12-25"},"end":{"date":"2026-12-26"}}"#);
        let e = normalize(all_day).unwrap().unwrap();
        assert_eq!(e.title, "");
        assert!(!e.declined);
        assert_eq!(
            e.timing,
            Timing::AllDay {
                start: dt(2026, 12, 25, 0, 0),
                end: dt(2026, 12, 26, 0, 0)
            }
        );

        let cancelled = raw(r#"{"id":"c","status":"cancelled"}"#);
        assert_eq!(normalize(cancelled).unwrap(), None);
        let wl = raw(
            r#"{"id":"d","status":"confirmed","eventType":"workingLocation",
            "start":{"date":"2026-12-15"},"end":{"date":"2026-12-16"}}"#,
        );
        assert_eq!(normalize(wl).unwrap(), None);

        let mixed = raw(r#"{"id":"e","start":{"date":"2026-12-15"},
            "end":{"dateTime":"2026-12-15T11:00:00+08:00"}}"#);
        let err = normalize(mixed).unwrap_err();
        assert!(err.contains('e'));
        let missing = raw(r#"{"id":"f","summary":"祕密"}"#);
        let err = normalize(missing).unwrap_err();
        assert!(!err.contains("祕密"));
    }

    #[test]
    fn events_page_parses_without_items() {
        let p: EventsPage = serde_json::from_str("{}").unwrap();
        assert!(p.items.is_empty() && p.next_page_token.is_none());
        let p: EventsPage = serde_json::from_str(r#"{"items":[],"nextPageToken":"n"}"#).unwrap();
        assert_eq!(p.next_page_token.as_deref(), Some("n"));
    }

    fn ev(id: &str, timing: Timing, declined: bool) -> Event {
        Event {
            id: id.into(),
            title: String::new(),
            location: String::new(),
            timing,
            declined,
        }
    }

    #[test]
    fn summary_counts_days_like_the_week_view() {
        let day = dt(2026, 12, 15, 0, 0);
        let events = vec![
            // 台北 12-15 10:00–11:00
            ev(
                "a",
                Timing::Timed {
                    start_utc: dt(2026, 12, 15, 2, 0),
                    end_utc: dt(2026, 12, 15, 3, 0),
                },
                false,
            ),
            // 台北 12-15 23:00 到 12-16 01:00，跨日
            ev(
                "b",
                Timing::Timed {
                    start_utc: dt(2026, 12, 15, 15, 0),
                    end_utc: dt(2026, 12, 15, 17, 0),
                },
                true,
            ),
            // 全天 12-16、12-17 兩天
            ev(
                "c",
                Timing::AllDay {
                    start: dt(2026, 12, 16, 0, 0),
                    end: dt(2026, 12, 18, 0, 0),
                },
                false,
            ),
            // 全天只有 12-15
            ev(
                "d",
                Timing::AllDay {
                    start: dt(2026, 12, 15, 0, 0),
                    end: dt(2026, 12, 16, 0, 0),
                },
                false,
            ),
            // 台北 12-16 00:00 結束的行程不算到 12-16
            ev(
                "e",
                Timing::Timed {
                    start_utc: dt(2026, 12, 15, 14, 0),
                    end_utc: dt(2026, 12, 15, 16, 0),
                },
                false,
            ),
            // 長度 0，台北 12-17 09:00
            ev(
                "f",
                Timing::Timed {
                    start_utc: dt(2026, 12, 17, 1, 0),
                    end_utc: dt(2026, 12, 17, 1, 0),
                },
                false,
            ),
            ev(
                "a",
                Timing::Timed {
                    start_utc: dt(2026, 12, 20, 1, 0),
                    end_utc: dt(2026, 12, 20, 2, 0),
                },
                false,
            ),
        ];
        let s = summarize(&events, day, 3);
        assert_eq!(s.total, 7);
        assert_eq!((s.timed, s.all_day), (5, 2));
        assert_eq!(s.multi_day, 2); // b、c
        assert_eq!(s.declined, 1);
        assert_eq!(s.duplicate_ids, 1);
        assert_eq!(
            s.per_day,
            vec![
                (day, 4, 1),             // a、b、d、e
                (day.add_days(1), 2, 1), // b、c
                (day.add_days(2), 2, 0), // c、f
            ]
        );
        assert_eq!(weekday_zh(day), "二");
    }

    fn page(json: &str) -> Result<EventsPage> {
        Ok(serde_json::from_str(json).unwrap())
    }

    const ONE: &str = r#"{"id":"ID","status":"confirmed",
        "start":{"date":"2026-12-25"},"end":{"date":"2026-12-26"}}"#;

    #[test]
    fn pages_are_followed_until_no_token() {
        let mut seen = Vec::new();
        let got = collect_pages(|tok| {
            seen.push(tok.map(str::to_string));
            match tok {
                None => page(&format!(
                    r#"{{"items":[{}],"nextPageToken":"p2"}}"#,
                    ONE.replace("ID", "a")
                )),
                Some("p2") => page(&format!(
                    r#"{{"items":[{},{{"id":"x","status":"cancelled"}}],"nextPageToken":""}}"#,
                    ONE.replace("ID", "b")
                )),
                Some(other) => panic!("{other}"),
            }
        })
        .unwrap();
        assert_eq!(seen, vec![None, Some("p2".to_string())]);
        assert_eq!(got.pages, 2);
        assert_eq!(got.skipped, 1);
        let ids: Vec<_> = got.events.iter().map(|e| e.id.as_str()).collect();
        assert_eq!(ids, ["a", "b"]);
    }

    #[test]
    fn a_failed_page_fails_everything() {
        // 第 2 頁失敗：不能拿第 1 頁的結果去比對
        let err = collect_pages(|tok| match tok {
            None => page(&format!(
                r#"{{"items":[{}],"nextPageToken":"p2"}}"#,
                ONE.replace("ID", "a")
            )),
            Some(_) => Err("Google 日曆 API 回 HTTP 503".into()),
        })
        .err()
        .unwrap();
        assert!(err.starts_with("第 2 頁失敗"), "{err}");
        // 某一筆看不懂也一樣整個失敗
        let err = collect_pages(|_| page(r#"{"items":[{"id":"z"}]}"#))
            .err()
            .unwrap();
        assert!(err.contains('z'));
        // 分頁迴圈停不下來
        let err = collect_pages(|_| page(r#"{"items":[],"nextPageToken":"again"}"#))
            .err()
            .unwrap();
        assert!(err.contains("頁還沒抓完"));
    }

    #[test]
    fn loopback_receives_code_and_ignores_other_paths() {
        use std::net::TcpStream;
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let port = listener.local_addr().unwrap().port();
        let client = std::thread::spawn(move || {
            let send = |target: &str| {
                let mut s = TcpStream::connect(("127.0.0.1", port)).unwrap();
                write!(s, "GET {target} HTTP/1.1\r\nHost: x\r\n\r\n").unwrap();
                let mut resp = String::new();
                s.read_to_string(&mut resp).unwrap();
                resp
            };
            let r1 = send("/favicon.ico");
            let r2 = send("/?state=st&code=4%2Fabc&scope=x");
            (r1, r2)
        });
        let code = wait_for_code(&listener, "st", Duration::from_secs(10)).unwrap();
        let (r1, r2) = client.join().unwrap();
        assert_eq!(code, "4/abc");
        assert!(r1.starts_with("HTTP/1.1 404"));
        assert!(r2.starts_with("HTTP/1.1 200") && r2.contains("授權完成"));
    }

    #[test]
    fn loopback_rejects_wrong_state_and_errors() {
        use std::net::TcpStream;
        for (target, want) in [
            ("/?state=other&code=x", "state"),
            ("/?state=st&error=access_denied", "access_denied"),
        ] {
            let listener = TcpListener::bind("127.0.0.1:0").unwrap();
            let port = listener.local_addr().unwrap().port();
            let t = target.to_string();
            let client = std::thread::spawn(move || {
                let mut s = TcpStream::connect(("127.0.0.1", port)).unwrap();
                write!(s, "GET {t} HTTP/1.1\r\n\r\n").unwrap();
                let mut resp = String::new();
                let _ = s.read_to_string(&mut resp);
            });
            let err = wait_for_code(&listener, "st", Duration::from_secs(10)).unwrap_err();
            client.join().unwrap();
            assert!(err.contains(want), "{err}");
        }
    }

    #[test]
    fn loopback_times_out() {
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let err = wait_for_code(&listener, "st", Duration::from_millis(300)).unwrap_err();
        assert!(err.contains("login"));
    }
}
