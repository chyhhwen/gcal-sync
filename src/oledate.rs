//! OLE Automation 日期（COM 的 VT_DATE）和年月日時分秒互轉。
//!
//! OLE 日期是 1899-12-30 00:00 起算的天數，小數是一天內的時間。
//! 不帶時區：Outlook 的 `Start` 是電腦本地時間，`StartUTC` 是 UTC，
//! 兩個欄位都是這種數字，意思由欄位決定。
//! 只處理 1899-12-30 之後的日期（之前的負數有另一套規則，用不到）。

/// 年、月、日、時、分、秒。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DateTime {
    pub year: i32,
    pub month: u32,
    pub day: u32,
    pub hour: u32,
    pub minute: u32,
    pub second: u32,
}

impl DateTime {
    pub fn new(year: i32, month: u32, day: u32, hour: u32, minute: u32, second: u32) -> Self {
        Self {
            year,
            month,
            day,
            hour,
            minute,
            second,
        }
    }

    pub fn to_ole(self) -> f64 {
        let days = days_from_civil(self.year, self.month, self.day) - EPOCH_DAYS;
        let secs = self.hour * 3600 + self.minute * 60 + self.second;
        days as f64 + secs as f64 / 86400.0
    }

    /// COM 傳回的數字常帶浮點誤差（例如 10:00 讀回 09:59:59.9999），四捨五入到秒。
    pub fn from_ole(value: f64) -> Self {
        let total = (value * 86400.0).round() as i64;
        let days = total.div_euclid(86400);
        let secs = total.rem_euclid(86400) as u32;
        let (year, month, day) = civil_from_days(days + EPOCH_DAYS);
        Self::new(year, month, day, secs / 3600, secs / 60 % 60, secs % 60)
    }

    /// 1970-01-01 00:00 起算的秒數（整數運算，沒有浮點誤差）。
    pub fn to_unix(self) -> i64 {
        days_from_civil(self.year, self.month, self.day) * 86400
            + i64::from(self.hour * 3600 + self.minute * 60 + self.second)
    }

    pub fn from_unix(secs: i64) -> Self {
        let days = secs.div_euclid(86400);
        let rest = secs.rem_euclid(86400) as u32;
        let (year, month, day) = civil_from_days(days);
        Self::new(year, month, day, rest / 3600, rest / 60 % 60, rest % 60)
    }

    pub fn add_seconds(self, secs: i64) -> Self {
        Self::from_unix(self.to_unix() + secs)
    }

    pub fn add_days(self, days: i64) -> Self {
        self.add_seconds(days * 86400)
    }

    /// 同一天的 00:00。
    pub fn midnight(self) -> Self {
        Self::new(self.year, self.month, self.day, 0, 0, 0)
    }

    /// 星期幾，0 是星期日。
    pub fn weekday(self) -> u32 {
        // 1970-01-01 是星期四
        (days_from_civil(self.year, self.month, self.day) + 4).rem_euclid(7) as u32
    }
}

impl std::fmt::Display for DateTime {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(
            f,
            "{:04}-{:02}-{:02} {:02}:{:02}:{:02}",
            self.year, self.month, self.day, self.hour, self.minute, self.second
        )
    }
}

/// 兩個 OLE 日期差不到半秒就當成同一時間。
pub fn same_second(a: f64, b: f64) -> bool {
    ((a - b) * 86400.0).abs() < 0.5
}

/// 兩個 OLE 日期相差幾小時（a - b）。
pub fn hours_between(a: f64, b: f64) -> f64 {
    (a - b) * 24.0
}

const EPOCH_DAYS: i64 = -25569; // days_from_civil(1899, 12, 30)

// Howard Hinnant 的演算法：公曆日期 ↔ 1970-01-01 起算的天數。
fn days_from_civil(y: i32, m: u32, d: u32) -> i64 {
    let y = i64::from(y) - i64::from(m <= 2);
    let era = y.div_euclid(400);
    let yoe = y - era * 400;
    let m = i64::from(m);
    let doy = (153 * (if m > 2 { m - 3 } else { m + 9 }) + 2) / 5 + i64::from(d) - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146097 + doe - 719468
}

fn civil_from_days(z: i64) -> (i32, u32, u32) {
    let z = z + 719468;
    let era = z.div_euclid(146097);
    let doe = z - era * 146097;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = (doy - (153 * mp + 2) / 5 + 1) as u32;
    let m = if mp < 10 { mp + 3 } else { mp - 9 } as u32;
    let y = yoe + era * 400 + i64::from(m <= 2);
    (y as i32, m, d)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn epoch_constant_matches() {
        assert_eq!(days_from_civil(1899, 12, 30), EPOCH_DAYS);
        assert_eq!(days_from_civil(1970, 1, 1), 0);
    }

    #[test]
    fn known_values() {
        // Excel／OLE 序號：1899-12-30 = 0、2000-01-01 = 36526、2025-01-01 = 45658
        assert_eq!(DateTime::new(1899, 12, 30, 0, 0, 0).to_ole(), 0.0);
        assert_eq!(DateTime::new(2000, 1, 1, 0, 0, 0).to_ole(), 36526.0);
        assert_eq!(DateTime::new(2025, 1, 1, 0, 0, 0).to_ole(), 45658.0);
        assert_eq!(DateTime::new(2000, 1, 1, 12, 0, 0).to_ole(), 36526.5);
    }

    #[test]
    fn round_trip_every_day_and_some_times() {
        // 2000-01-01 到 2040-12-31 每一天，搭配幾個時間點
        let start = days_from_civil(2000, 1, 1);
        let end = days_from_civil(2040, 12, 31);
        let mut checked = 0;
        for z in start..=end {
            let (y, m, d) = civil_from_days(z);
            for (h, mi, s) in [(0, 0, 0), (8, 0, 0), (23, 59, 59), (12, 34, 56)] {
                let dt = DateTime::new(y, m, d, h, mi, s);
                assert_eq!(DateTime::from_ole(dt.to_ole()), dt);
                checked += 1;
            }
        }
        assert_eq!(checked, (end - start + 1) * 4);
    }

    #[test]
    fn float_noise_rounds_to_nearest_second() {
        let ten = DateTime::new(2026, 12, 20, 10, 0, 0).to_ole();
        assert_eq!(
            DateTime::from_ole(ten - 1e-9),
            DateTime::new(2026, 12, 20, 10, 0, 0)
        );
        let midnight = DateTime::new(2026, 12, 21, 0, 0, 0).to_ole();
        assert_eq!(
            DateTime::from_ole(midnight - 1e-9),
            DateTime::new(2026, 12, 21, 0, 0, 0)
        );
    }

    #[test]
    fn leap_day() {
        let dt = DateTime::new(2028, 2, 29, 9, 30, 0);
        assert_eq!(DateTime::from_ole(dt.to_ole()), dt);
        let next = DateTime::from_ole(dt.to_ole() + 1.0);
        assert_eq!((next.month, next.day), (3, 1));
    }

    #[test]
    fn unix_seconds_and_days() {
        assert_eq!(DateTime::new(1970, 1, 1, 0, 0, 0).to_unix(), 0);
        let t = DateTime::new(2026, 12, 15, 10, 30, 5);
        assert_eq!(DateTime::from_unix(t.to_unix()), t);
        // 2026-12-15 10:30:05 UTC
        assert_eq!(t.to_unix(), 1_797_330_605);
        assert_eq!(
            t.add_seconds(-11 * 3600),
            DateTime::new(2026, 12, 14, 23, 30, 5)
        );
        assert_eq!(
            DateTime::new(2026, 12, 31, 0, 0, 0).add_days(1),
            DateTime::new(2027, 1, 1, 0, 0, 0)
        );
        assert_eq!(t.midnight(), DateTime::new(2026, 12, 15, 0, 0, 0));
        // 2026-12-15 是星期二，1970-01-01 是星期四
        assert_eq!(t.weekday(), 2);
        assert_eq!(DateTime::new(1970, 1, 1, 0, 0, 0).weekday(), 4);
    }

    #[test]
    fn helpers() {
        let utc = DateTime::new(2026, 12, 20, 2, 0, 0).to_ole();
        let local = DateTime::new(2026, 12, 20, 10, 0, 0).to_ole();
        assert!((hours_between(local, utc) - 8.0).abs() < 1e-6);
        assert!(same_second(local, local + 0.4 / 86400.0));
        assert!(!same_second(local, local + 1.0 / 86400.0));
        assert_eq!(DateTime::from_ole(local).to_string(), "2026-12-20 10:00:00");
    }
}
