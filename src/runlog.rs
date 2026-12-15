//! sync 的記錄檔：每次 sync 一筆，只記結果、筆數、Google ID、錯誤訊息。
//!
//! 不記行程標題、地點，也不記日曆 ID（primary 以外的 ID 可能是電子郵件）。
//! 檔案放 %LOCALAPPDATA%\gcal-sync\logs\YYYY-MM.log，UTF-8，只往後加，一個月一個檔。

use std::io::Write;
use std::path::{Path, PathBuf};

use crate::google::TAIPEI_OFFSET_SECS;
use crate::oledate::DateTime;

/// 一次 sync 要寫的內容。欄位照加入順序印出。
#[derive(Debug, Default)]
pub struct Record {
    fields: Vec<(String, String)>,
    items: Vec<String>,
    /// Outlook 沒開這類「本來就會發生」的情況，結果寫「略過」不寫「錯誤」
    pub skipped: bool,
    /// 寫出前要換成「<日曆>」的字串（日曆 ID、名稱）
    hidden: Vec<String>,
}

impl Record {
    pub fn field(&mut self, key: &str, value: impl ToString) {
        self.fields.push((key.to_string(), value.to_string()));
    }

    /// 一筆明細，例如 `item("新增", id)`
    pub fn item(&mut self, action: &str, id: &str) {
        self.items.push(format!("{action} {id}"));
    }

    /// 這個字串不能出現在記錄檔
    pub fn hide(&mut self, s: &str) {
        if !s.is_empty() {
            self.hidden.push(s.to_string());
        }
    }

    /// 原樣加一行明細（sync-all 用來放每個日曆的結果）
    pub fn raw_item(&mut self, line: String) {
        self.items.push(line);
    }

    /// sync-all 裡一個日曆的結果：第一行「標籤 結果=… 欄位…」，其餘是縮排的明細。
    pub fn nested(&self, label: &str, outcome: &Result<i32, String>) -> Vec<String> {
        let mut first = format!("{label} 結果={}", self.result_word(outcome));
        for (k, v) in &self.fields {
            first.push_str(&format!(" {k}={v}"));
        }
        let mut out = vec![one_line(&first)];
        for it in &self.items {
            out.push(format!("  {}", one_line(it)));
        }
        if let Err(msg) = outcome {
            out.push(format!("  原因：{}", one_line(msg)));
        }
        out
    }

    fn result_word(&self, outcome: &Result<i32, String>) -> String {
        match outcome {
            Ok(0) => "完成".to_string(),
            Ok(1) => "擋下".to_string(),
            Ok(n) => format!("結束代碼{n}"),
            Err(_) if self.skipped => "略過".to_string(),
            Err(_) => "錯誤".to_string(),
        }
    }

    /// 組成要寫進檔案的文字（含結尾換行）。
    ///
    /// `outcome`：Ok(0) 完成、Ok(1) 擋下、其他 Ok 是「結束代碼=n」、Err 是錯誤或略過。
    /// `hide` 裡的字串（日曆 ID）出現在任何地方都換成「<日曆>」。
    pub fn render(
        &self,
        now_utc: DateTime,
        outcome: &Result<i32, String>,
        hide: &[&str],
    ) -> String {
        let local = now_utc.add_seconds(TAIPEI_OFFSET_SECS);
        let result = self.result_word(outcome);
        let mut line = format!("{} 結果={result}", stamp(local));
        for (k, v) in &self.fields {
            line.push_str(&format!(" {k}={v}"));
        }
        let mut out = one_line(&line);
        out.push('\n');
        for it in &self.items {
            out.push_str("  ");
            // 保留開頭縮排（sync-all 的日曆明細多縮兩格）
            let lead = it.len() - it.trim_start().len();
            out.push_str(&it[..lead]);
            out.push_str(&one_line(it));
            out.push('\n');
        }
        if let Err(msg) = outcome {
            out.push_str("  原因：");
            out.push_str(&one_line(msg));
            out.push('\n');
        }
        let mut all: Vec<&str> = hide.to_vec();
        all.extend(self.hidden.iter().map(String::as_str));
        // 長的先換，免得短的先換掉長字串的一部分
        all.sort_by_key(|h| std::cmp::Reverse(h.len()));
        scrub(&out, &all)
    }
}

/// 把整段文字加到 `dir` 底下當月的檔案（台北時間的年月）。資料夾不在就建。
pub fn append(dir: &Path, now_utc: DateTime, text: &str) -> Result<PathBuf, String> {
    let local = now_utc.add_seconds(TAIPEI_OFFSET_SECS);
    std::fs::create_dir_all(dir)
        .map_err(|e| format!("建不了記錄檔資料夾 {}：{e}", dir.display()))?;
    let path = dir.join(format!("{:04}-{:02}.log", local.year, local.month));
    let mut f = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(&path)
        .map_err(|e| format!("開不了記錄檔 {}：{e}", path.display()))?;
    f.write_all(text.as_bytes())
        .map_err(|e| format!("寫不進記錄檔 {}：{e}", path.display()))?;
    Ok(path)
}

/// %LOCALAPPDATA%\gcal-sync\logs
pub fn default_dir() -> Result<PathBuf, String> {
    let base = std::env::var_os("LOCALAPPDATA").ok_or("找不到 %LOCALAPPDATA%")?;
    Ok(PathBuf::from(base).join("gcal-sync").join("logs"))
}

fn stamp(t: DateTime) -> String {
    format!(
        "{:04}-{:02}-{:02} {:02}:{:02}:{:02}",
        t.year, t.month, t.day, t.hour, t.minute, t.second
    )
}

/// 多行訊息併成一行，用「 / 」隔開
fn one_line(s: &str) -> String {
    s.lines()
        .map(str::trim)
        .filter(|l| !l.is_empty())
        .collect::<Vec<_>>()
        .join(" / ")
}

/// 原字串和網址編碼過的樣子都換掉
fn scrub(text: &str, hide: &[&str]) -> String {
    let mut out = text.to_string();
    for h in hide.iter().filter(|h| !h.is_empty()) {
        out = out.replace(h, "<日曆>");
        let enc = crate::google::percent_encode(h);
        if enc != *h {
            out = out.replace(&enc, "<日曆>");
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn utc() -> DateTime {
        // 台北 2026-12-15 12:30:05
        DateTime::new(2026, 12, 15, 4, 30, 5)
    }

    #[test]
    fn done_line_with_items() {
        let mut r = Record::default();
        r.field("google", 12);
        r.field("新增", 1);
        r.field("秒", "1.2");
        r.item("新增", "abc123");
        let s = r.render(utc(), &Ok(0), &[]);
        assert_eq!(
            s,
            "2026-12-15 12:30:05 結果=完成 google=12 新增=1 秒=1.2\n  新增 abc123\n"
        );
    }

    #[test]
    fn blocked_and_other_codes() {
        let r = Record::default();
        assert!(r.render(utc(), &Ok(1), &[]).contains("結果=擋下"));
        assert!(r.render(utc(), &Ok(7), &[]).contains("結果=結束代碼7"));
    }

    #[test]
    fn error_is_one_line_and_skipped_is_labelled() {
        let mut r = Record::default();
        let err: Result<i32, String> = Err("新增 x 失敗：壞了\n  已完成：新增 3。\n".into());
        let s = r.render(utc(), &err, &[]);
        assert_eq!(
            s,
            "2026-12-15 12:30:05 結果=錯誤\n  原因：新增 x 失敗：壞了 / 已完成：新增 3。\n"
        );
        r.skipped = true;
        assert!(r.render(utc(), &err, &[]).contains("結果=略過"));
    }

    #[test]
    fn calendar_id_never_written() {
        let id = "someone@example.com";
        let r = Record::default();
        let err: Result<i32, String> = Err(format!(
            "壞了 {id} 和 {}",
            crate::google::percent_encode(id)
        ));
        let s = r.render(utc(), &err, &[id]);
        assert!(!s.contains("someone"), "{s}");
        assert_eq!(s.matches("<日曆>").count(), 2);
        // 空字串不能把整段換掉
        assert!(r.render(utc(), &err, &[""]).contains("someone"));
    }

    #[test]
    fn nested_calendar_lines() {
        let mut one = Record::default();
        one.field("google", 3);
        one.item("新增", "e1");
        let mut all = Record::default();
        all.field("日曆", 2);
        for line in one.nested("日曆 ab12cd34", &Ok(0)) {
            all.raw_item(line);
        }
        let two = Record::default();
        for line in two.nested("日曆 99999999", &Err("壞了 cal@x.com".into())) {
            all.raw_item(line);
        }
        all.hide("cal@x.com");
        let s = all.render(utc(), &Err("1 個日曆出錯".into()), &[]);
        assert_eq!(
            s,
            "2026-12-15 12:30:05 結果=錯誤 日曆=2\n\
             \x20 日曆 ab12cd34 結果=完成 google=3\n\
             \x20   新增 e1\n\
             \x20 日曆 99999999 結果=錯誤\n\
             \x20   原因：壞了 <日曆>\n\
             \x20 原因：1 個日曆出錯\n"
        );
    }

    #[test]
    fn appends_to_monthly_file_in_taipei_time() {
        let dir = std::env::temp_dir().join(format!("gcal-runlog-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&dir);
        // UTC 11-30 17:00 = 台北 12-01 01:00，要進 12 月的檔
        let t = DateTime::new(2026, 11, 30, 17, 0, 0);
        let p1 = append(&dir, t, "a\n").unwrap();
        let p2 = append(&dir, t, "b\n").unwrap();
        assert_eq!(p1, p2);
        assert!(p1.ends_with("2026-12.log"));
        assert_eq!(std::fs::read_to_string(&p1).unwrap(), "a\nb\n");
        std::fs::remove_dir_all(&dir).unwrap();
    }
}
