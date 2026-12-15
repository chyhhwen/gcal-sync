//! 比對 Google 和 Outlook 專用資料夾，算出要新增、修改、刪除哪些。
//!
//! 純邏輯，不碰網路也不碰 Outlook，五種情況和刪除保護都有單元測試。
//! 規則見 plan.md「同步規則」「不能違反的」。

use std::collections::HashMap;

use sha2::{Digest, Sha256};

use crate::google::{local_span, Event, Range, Timing};

/// 單次要刪超過這個數，而且超過範圍內的一半，就整個停下來。
pub const MASS_DELETE_MIN: usize = 10;

/// Outlook 專用資料夾裡一筆帶 Google ID 標記的行程。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Existing {
    pub sync_id: String,
    /// 上次寫入時算的雜湊；沒有就是空字串
    pub hash: String,
    pub title: String,
    pub location: String,
    pub timing: Timing,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DeleteReason {
    /// Google 上已經沒有，而且在同步範圍內
    GoneFromGoogle,
    /// 同一個 Google ID 有第二筆（例如上次同步到一半中斷），留第一筆
    Duplicate,
}

#[derive(Debug)]
pub struct Plan<'a> {
    pub create: Vec<&'a Event>,
    /// (Outlook 那筆的索引, Google 的新內容)
    pub update: Vec<(usize, &'a Event)>,
    pub delete: Vec<(usize, DeleteReason)>,
    pub unchanged: usize,
    /// Google 沒有、但在範圍外，不動
    pub kept_out_of_range: usize,
    /// Outlook 帶標記、在範圍內的筆數（刪除保護的分母）
    pub outlook_in_range: usize,
    /// 有值就代表觸發刪除保護，這次整個不准寫入
    pub blocked: Option<String>,
}

/// 只用標題、地點、全天與否、開始、結束算雜湊（plan.md「同步欄位」）。
/// 用 JSON 陣列串起來再算，欄位之間不會因為內容含分隔符號而混淆。
pub fn content_hash(e: &Event) -> String {
    let (kind, a, b) = match e.timing {
        Timing::Timed { start_utc, end_utc } => ("timed", start_utc, end_utc),
        Timing::AllDay { start, end } => ("allday", start, end),
    };
    let canon = serde_json::to_string(&(
        "v1",
        &e.title,
        &e.location,
        kind,
        a.to_string(),
        b.to_string(),
    ))
    .expect("字串陣列一定能轉 JSON");
    Sha256::digest(canon.as_bytes())
        .iter()
        .map(|b| format!("{b:02x}"))
        .collect()
}

/// 和 Google 抓行程的條件一樣：結束晚於範圍起點、開始早於範圍終點。
pub fn in_range(t: Timing, range: &Range) -> bool {
    let (a, b) = local_span(t);
    b > range.first_day.to_unix() && a < range.end_day.to_unix()
}

pub fn plan<'a>(
    google: &'a [Event],
    outlook: &[Existing],
    range: &Range,
) -> Result<Plan<'a>, String> {
    let mut seen: HashMap<&str, ()> = HashMap::new();
    for e in google {
        if seen.insert(e.id.as_str(), ()).is_some() {
            return Err(format!("Google 回傳的 ID 重複：{}，停止比對", e.id));
        }
    }

    let mut plan = Plan {
        create: Vec::new(),
        update: Vec::new(),
        delete: Vec::new(),
        unchanged: 0,
        kept_out_of_range: 0,
        outlook_in_range: 0,
        blocked: None,
    };

    // Outlook：同一個 ID 只認第一筆，之後的當重複刪掉
    let mut by_id: HashMap<&str, usize> = HashMap::new();
    for (i, x) in outlook.iter().enumerate() {
        if in_range(x.timing, range) {
            plan.outlook_in_range += 1;
        }
        if by_id.contains_key(x.sync_id.as_str()) {
            plan.delete.push((i, DeleteReason::Duplicate));
        } else {
            by_id.insert(x.sync_id.as_str(), i);
        }
    }

    let mut matched = vec![false; outlook.len()];
    for e in google {
        match by_id.get(e.id.as_str()) {
            None => plan.create.push(e),
            Some(&i) => {
                matched[i] = true;
                if outlook[i].hash == content_hash(e) {
                    plan.unchanged += 1;
                } else {
                    plan.update.push((i, e));
                }
            }
        }
    }

    let mut firsts: Vec<usize> = by_id.into_values().collect();
    firsts.sort_unstable();
    for i in firsts {
        if matched[i] {
            continue;
        }
        if in_range(outlook[i].timing, range) {
            plan.delete.push((i, DeleteReason::GoneFromGoogle));
        } else {
            plan.kept_out_of_range += 1;
        }
    }
    plan.delete.sort_by_key(|&(i, _)| i);

    let n = plan.delete.len();
    if n > MASS_DELETE_MIN && n * 2 > plan.outlook_in_range {
        plan.blocked = Some(format!(
            "要刪 {n} 筆，超過 {MASS_DELETE_MIN} 筆，也超過範圍內 {} 筆的一半。\
             多半是抓錯日曆或授權異常，這次不寫入。",
            plan.outlook_in_range
        ));
    }
    Ok(plan)
}

/// 顯示用：Google 新內容和 Outlook 現況哪些欄位不同。
pub fn changed_fields(e: &Event, x: &Existing) -> Vec<&'static str> {
    let mut out = Vec::new();
    if e.title != x.title {
        out.push("標題");
    }
    if e.location != x.location {
        out.push("地點");
    }
    let all_day = |t: Timing| matches!(t, Timing::AllDay { .. });
    if all_day(e.timing) != all_day(x.timing) {
        out.push("全天");
    } else if e.timing != x.timing {
        out.push("時間");
    }
    out
}

/// 寫進 Outlook 用的 OLE 日期：(全天與否, 開始, 結束)。
/// 一般行程是 UTC（寫 `StartUTC`／`EndUTC`）；全天是日期 00:00、不轉時區（寫 `Start`／`End`），
/// 結束日不含當天，和 Google 一樣。
pub fn ole_times(t: Timing) -> (bool, f64, f64) {
    match t {
        Timing::Timed { start_utc, end_utc } => (false, start_utc.to_ole(), end_utc.to_ole()),
        Timing::AllDay { start, end } => (true, start.to_ole(), end.to_ole()),
    }
}

/// 顯示用：台北時間的日期和時段，不帶標題。
/// 例：`12-16（三）09:00–10:00`、`12-16（三）23:00–12-17 01:00`、`12-25（五）全天`、
/// `12-25（五）–12-27 全天`。
pub fn describe(t: Timing) -> String {
    use crate::google::weekday_zh;
    use crate::oledate::DateTime;
    let md = |d: DateTime| format!("{:02}-{:02}", d.month, d.day);
    let hm = |d: DateTime| format!("{:02}:{:02}", d.hour, d.minute);
    let (a, b) = local_span(t);
    let (a, b) = (DateTime::from_unix(a), DateTime::from_unix(b));
    let head = format!("{}（{}）", md(a), weekday_zh(a));
    match t {
        Timing::Timed { .. } if a.midnight() == b.midnight() => {
            format!("{head}{}–{}", hm(a), hm(b))
        }
        Timing::Timed { .. } => format!("{head}{}–{} {}", hm(a), md(b), hm(b)),
        Timing::AllDay { .. } => {
            let last = b.add_days(-1);
            if last.midnight().to_unix() <= a.midnight().to_unix() {
                format!("{head}全天")
            } else {
                format!("{head}–{} 全天", md(last))
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::oledate::DateTime;

    fn range() -> Range {
        // 台北 2026-12-15；範圍 11-15 00:00 到 2027-06-13 00:00
        Range::around(DateTime::new(2026, 12, 15, 2, 0, 0))
    }

    /// 台北時間 12 月 `day` 日 `hour` 點起一小時
    fn timed(day: u32, hour: u32) -> Timing {
        let s = DateTime::new(2026, 12, day, hour, 0, 0).add_seconds(-8 * 3600);
        Timing::Timed {
            start_utc: s,
            end_utc: s.add_seconds(3600),
        }
    }

    fn ev(id: &str, title: &str, timing: Timing) -> Event {
        Event {
            id: id.into(),
            title: title.into(),
            location: String::new(),
            timing,
            declined: false,
        }
    }

    fn copy_of(e: &Event) -> Existing {
        Existing {
            sync_id: e.id.clone(),
            hash: content_hash(e),
            title: e.title.clone(),
            location: e.location.clone(),
            timing: e.timing,
        }
    }

    fn ids<'a>(v: impl IntoIterator<Item = &'a Event>) -> Vec<&'a str> {
        v.into_iter().map(|e| e.id.as_str()).collect()
    }

    #[test]
    fn the_five_cases() {
        let g = vec![
            ev("new", "新增", timed(16, 9)),
            ev("same", "不動", timed(16, 10)),
            ev("changed", "改了標題", timed(16, 11)),
        ];
        let old_changed = ev("changed", "原標題", timed(16, 11));
        // 範圍外：2026-10-01，早於 11-15
        let far = ev(
            "far",
            "很久以前",
            Timing::Timed {
                start_utc: DateTime::new(2026, 10, 1, 1, 0, 0),
                end_utc: DateTime::new(2026, 10, 1, 2, 0, 0),
            },
        );
        let o = vec![
            copy_of(&g[1]),
            copy_of(&old_changed),
            copy_of(&ev("gone", "Google 刪了", timed(17, 9))),
            copy_of(&far),
        ];
        let p = plan(&g, &o, &range()).unwrap();
        assert_eq!(ids(p.create.iter().copied()), ["new"]); // 有／沒有 → 新增
        assert_eq!(p.unchanged, 1); // 雜湊相同 → 不動
        assert_eq!(p.update.len(), 1); // 雜湊不同 → 更新
        assert_eq!(p.update[0].0, 1);
        assert_eq!(p.update[0].1.id, "changed");
        assert_eq!(p.delete, vec![(2, DeleteReason::GoneFromGoogle)]); // 範圍內 → 刪
        assert_eq!(p.kept_out_of_range, 1); // 範圍外 → 不動
        assert_eq!(p.outlook_in_range, 3);
        assert!(p.blocked.is_none());
        assert_eq!(changed_fields(&g[2], &o[1]), ["標題"]);
    }

    #[test]
    fn second_run_changes_nothing() {
        let g: Vec<Event> = (0..50)
            .map(|i| ev(&format!("e{i}"), "x", timed(20, i % 20)))
            .collect();
        let o: Vec<Existing> = g.iter().map(copy_of).collect();
        let p = plan(&g, &o, &range()).unwrap();
        assert!(p.create.is_empty() && p.update.is_empty() && p.delete.is_empty());
        assert_eq!(p.unchanged, 50);
    }

    #[test]
    fn hash_covers_every_synced_field() {
        let base = ev("a", "週會", timed(15, 10));
        let h = content_hash(&base);
        assert_eq!(h.len(), 64);
        assert_eq!(h, content_hash(&base.clone()));

        let mut x = base.clone();
        x.title = "週會 ".into();
        assert_ne!(content_hash(&x), h);
        let mut x = base.clone();
        x.location = "3F".into();
        assert_ne!(content_hash(&x), h);
        let mut x = base.clone();
        x.timing = timed(15, 11);
        assert_ne!(content_hash(&x), h);
        // 全天和同一時段的一般行程不能撞
        let mut x = base.clone();
        x.timing = Timing::AllDay {
            start: DateTime::new(2026, 12, 15, 0, 0, 0),
            end: DateTime::new(2026, 12, 16, 0, 0, 0),
        };
        let mut y = base.clone();
        y.timing = Timing::Timed {
            start_utc: DateTime::new(2026, 12, 15, 0, 0, 0),
            end_utc: DateTime::new(2026, 12, 16, 0, 0, 0),
        };
        assert_ne!(content_hash(&x), content_hash(&y));
        // 標題和地點的界線不會混淆
        let mut a = base.clone();
        a.title = "a\",\"b".into();
        let mut b = base.clone();
        b.title = "a".into();
        b.location = "b".into();
        assert_ne!(content_hash(&a), content_hash(&b));
        // 不在同步欄位的資訊（例如已拒絕）不影響
        let mut x = base.clone();
        x.declined = true;
        assert_eq!(content_hash(&x), h);
        // ID 不在雜湊裡
        let mut x = base;
        x.id = "b".into();
        assert_eq!(content_hash(&x), h);
    }

    #[test]
    fn outlook_duplicates_are_removed_and_google_duplicates_stop() {
        let g = vec![ev("a", "x", timed(16, 9))];
        let o = vec![copy_of(&g[0]), copy_of(&g[0])];
        let p = plan(&g, &o, &range()).unwrap();
        assert_eq!(p.unchanged, 1);
        assert_eq!(p.delete, vec![(1, DeleteReason::Duplicate)]);

        let g = vec![ev("a", "x", timed(16, 9)), ev("a", "y", timed(17, 9))];
        assert!(plan(&g, &[], &range()).unwrap_err().contains("重複"));
    }

    #[test]
    fn mass_delete_is_blocked() {
        let make = |n: usize| -> Vec<Existing> {
            (0..n)
                .map(|i| copy_of(&ev(&format!("o{i}"), "x", timed(20, (i % 20) as u32))))
                .collect()
        };
        let keep = |o: &[Existing], n: usize| -> Vec<Event> {
            o[..n]
                .iter()
                .map(|x| ev(&x.sync_id, "x", x.timing))
                .collect()
        };

        // 20 筆刪 11 筆：超過 10 也超過一半 → 擋
        let o = make(20);
        let g = keep(&o, 9);
        let p = plan(&g, &o, &range()).unwrap();
        assert_eq!(p.delete.len(), 11);
        assert!(p.blocked.is_some());

        // 22 筆刪 11 筆：剛好一半，沒超過 → 放行
        let o = make(22);
        let g = keep(&o, 11);
        assert!(plan(&g, &o, &range()).unwrap().blocked.is_none());

        // 10 筆全刪：沒超過 10 筆 → 放行
        let o = make(10);
        assert!(plan(&[], &o, &range()).unwrap().blocked.is_none());

        // Google 整本空的（抓錯日曆）、Outlook 有 200 筆 → 擋
        let o = make(200);
        let p = plan(&[], &o, &range()).unwrap();
        assert_eq!(p.delete.len(), 200);
        assert!(p.blocked.unwrap().contains("抓錯日曆"));
    }

    #[test]
    fn range_edges_match_google_query() {
        let r = range();
        // 範圍起點是台北 11-15 00:00
        let ends_at_start = Timing::Timed {
            start_utc: DateTime::new(2026, 11, 14, 15, 0, 0),
            end_utc: DateTime::new(2026, 11, 14, 16, 0, 0),
        };
        assert!(!in_range(ends_at_start, &r));
        let crosses_start = Timing::Timed {
            start_utc: DateTime::new(2026, 11, 14, 15, 0, 0),
            end_utc: DateTime::new(2026, 11, 14, 16, 0, 1),
        };
        assert!(in_range(crosses_start, &r));
        // 範圍終點是台北 2027-06-13 00:00
        let starts_at_end = Timing::AllDay {
            start: DateTime::new(2027, 6, 13, 0, 0, 0),
            end: DateTime::new(2027, 6, 14, 0, 0, 0),
        };
        assert!(!in_range(starts_at_end, &r));
        let last_day = Timing::AllDay {
            start: DateTime::new(2027, 6, 12, 0, 0, 0),
            end: DateTime::new(2027, 6, 13, 0, 0, 0),
        };
        assert!(in_range(last_day, &r));
    }

    #[test]
    fn ole_times_keep_utc_and_dates_apart() {
        use crate::oledate::DateTime as D;
        // 台北 12-16 09:00 → UTC 01:00，寫進 StartUTC
        let (all_day, s, e) = ole_times(timed(16, 9));
        assert!(!all_day);
        assert_eq!(D::from_ole(s), D::new(2026, 12, 16, 1, 0, 0));
        assert_eq!(D::from_ole(e), D::new(2026, 12, 16, 2, 0, 0));
        // 全天 12-25：寫 Start 12-25 00:00、End 12-26 00:00，不減 8 小時
        let (all_day, s, e) = ole_times(Timing::AllDay {
            start: D::new(2026, 12, 25, 0, 0, 0),
            end: D::new(2026, 12, 26, 0, 0, 0),
        });
        assert!(all_day);
        assert_eq!(D::from_ole(s), D::new(2026, 12, 25, 0, 0, 0));
        assert_eq!(e - s, 1.0);
    }

    #[test]
    fn describe_in_taipei_time() {
        assert_eq!(describe(timed(16, 9)), "12-16（三）09:00–10:00");
        assert_eq!(describe(timed(16, 23)), "12-16（三）23:00–12-17 00:00");
        let one = Timing::AllDay {
            start: DateTime::new(2026, 12, 25, 0, 0, 0),
            end: DateTime::new(2026, 12, 26, 0, 0, 0),
        };
        assert_eq!(describe(one), "12-25（五）全天");
        let three = Timing::AllDay {
            start: DateTime::new(2026, 12, 25, 0, 0, 0),
            end: DateTime::new(2026, 12, 28, 0, 0, 0),
        };
        assert_eq!(describe(three), "12-25（五）–12-27 全天");
    }

    #[test]
    fn changed_fields_for_display() {
        let a = ev("a", "x", timed(15, 10));
        let mut b = copy_of(&a);
        assert!(changed_fields(&a, &b).is_empty());
        b.location = "3F".into();
        b.timing = timed(15, 11);
        assert_eq!(changed_fields(&a, &b), ["地點", "時間"]);
        b.timing = Timing::AllDay {
            start: DateTime::new(2026, 12, 15, 0, 0, 0),
            end: DateTime::new(2026, 12, 16, 0, 0, 0),
        };
        assert_eq!(changed_fields(&a, &b), ["地點", "全天"]);
    }
}
