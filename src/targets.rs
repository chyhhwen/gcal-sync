//! 同步全部日曆（`sync-all`）：選哪些日曆、各對應到哪個 Outlook 資料夾。
//!
//! 規則：
//! - 「全部」是 Google 網頁版左邊有勾的日曆，而且讀得到內容
//!   （reader 以上；只給忙碌／空閒的同事日曆讀不到，排除）。
//! - 一個日曆一個資料夾，建在預設行事曆底下。資料夾的「描述」寫
//!   `gcal-sync:<日曆ID>`，靠它對應；改日曆名稱或資料夾名稱都還對得上。
//! - 已經不在清單上的資料夾留著不刪，只回報數量。

use sha2::{Digest, Sha256};

use crate::google::CalendarEntry;

pub const FOLDER_MARK_PREFIX: &str = "gcal-sync:";
const NAME_PREFIX: &str = "Google - ";
const NAME_MAX_CHARS: usize = 40;

/// 讀得到行程內容的權限
pub fn readable(c: &CalendarEntry) -> bool {
    matches!(c.access_role.as_str(), "reader" | "writer" | "owner")
}

/// 「全部」包含的日曆，順序照 Google 的清單
pub fn sync_targets(list: &[CalendarEntry]) -> Vec<&CalendarEntry> {
    list.iter().filter(|c| c.selected && readable(c)).collect()
}

/// 寫在資料夾描述裡的標記
pub fn folder_mark(calendar_id: &str) -> String {
    format!("{FOLDER_MARK_PREFIX}{calendar_id}")
}

/// 從資料夾描述讀出日曆 ID；不是本程式建的回傳 None
pub fn calendar_of(description: &str) -> Option<&str> {
    description
        .trim()
        .strip_prefix(FOLDER_MARK_PREFIX)
        .filter(|s| !s.is_empty())
}

/// 新資料夾的名稱。主要日曆的名稱通常是電子郵件，固定叫「主要日曆」。
pub fn folder_name_for(c: &CalendarEntry) -> String {
    if c.primary {
        return format!("{NAME_PREFIX}主要日曆");
    }
    let cleaned: String = c
        .summary
        .chars()
        .map(|ch| {
            if matches!(ch, '\\' | '/' | '"') || ch.is_control() {
                '_'
            } else {
                ch
            }
        })
        .collect();
    let cleaned = cleaned.trim();
    if cleaned.is_empty() {
        return format!("{NAME_PREFIX}日曆");
    }
    let short: String = cleaned.chars().take(NAME_MAX_CHARS).collect();
    format!("{NAME_PREFIX}{}", short.trim_end())
}

/// 記錄檔用的代號：日曆 ID 雜湊的前 8 碼。固定、不洩漏 ID。
pub fn short_id(calendar_id: &str) -> String {
    let digest = Sha256::digest(calendar_id.as_bytes());
    digest.iter().take(4).map(|b| format!("{b:02x}")).collect()
}

/// Outlook 預設行事曆底下現有的一個子資料夾
#[derive(Debug, Clone)]
pub struct FolderInfo {
    pub name: String,
    pub description: String,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Placement {
    /// 用第 n 個現有資料夾（描述標記對得上）
    Existing(usize),
    /// 還沒有，有東西要新增時用這個名稱建立
    New(String),
}

/// 每個目標日曆對應到哪個資料夾。`targets` 是 (日曆ID, 想用的名稱)。
/// 新名稱和現有資料夾、彼此都不重複，重複就加「 (2)」「 (3)」…
pub fn place(targets: &[(String, String)], folders: &[FolderInfo]) -> Vec<Placement> {
    let mut taken: Vec<String> = folders.iter().map(|f| f.name.clone()).collect();
    targets
        .iter()
        .map(|(id, want)| {
            let hit = folders
                .iter()
                .position(|f| calendar_of(&f.description) == Some(id.as_str()));
            if let Some(i) = hit {
                return Placement::Existing(i);
            }
            let mut name = want.clone();
            let mut n = 2;
            while taken.iter().any(|t| t == &name) {
                name = format!("{want} ({n})");
                n += 1;
            }
            taken.push(name.clone());
            Placement::New(name)
        })
        .collect()
}

/// 本程式建的、但對應的日曆已不在「全部」裡的資料夾數
pub fn orphan_count(targets: &[(String, String)], folders: &[FolderInfo]) -> usize {
    folders
        .iter()
        .filter_map(|f| calendar_of(&f.description))
        .filter(|id| !targets.iter().any(|(t, _)| t == id))
        .count()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn cal(id: &str, summary: &str, role: &str, primary: bool, selected: bool) -> CalendarEntry {
        CalendarEntry {
            id: id.into(),
            summary: summary.into(),
            access_role: role.into(),
            primary,
            selected,
        }
    }

    fn folder(name: &str, desc: &str) -> FolderInfo {
        FolderInfo {
            name: name.into(),
            description: desc.into(),
        }
    }

    #[test]
    fn targets_are_selected_and_readable() {
        let list = vec![
            cal("me", "me@x", "owner", true, true),
            cal("hol", "節日", "reader", false, true),
            cal("off", "沒勾", "owner", false, false),
            cal("fb", "同事", "freeBusyReader", false, true),
            cal("w", "共用", "writer", false, true),
        ];
        let ids: Vec<&str> = sync_targets(&list).iter().map(|c| c.id.as_str()).collect();
        assert_eq!(ids, ["me", "hol", "w"]);
    }

    #[test]
    fn names() {
        assert_eq!(
            folder_name_for(&cal("me", "me@x", "owner", true, true)),
            "Google - 主要日曆"
        );
        assert_eq!(
            folder_name_for(&cal("a", " 工作/專案\"A\" ", "owner", false, true)),
            "Google - 工作_專案_A_"
        );
        assert_eq!(
            folder_name_for(&cal("a", "  ", "owner", false, true)),
            "Google - 日曆"
        );
        let long = folder_name_for(&cal("a", &"字".repeat(80), "owner", false, true));
        assert_eq!(
            long.chars().count(),
            NAME_PREFIX.chars().count() + NAME_MAX_CHARS
        );
        // 產生的名稱一定過得了資料夾名稱檢查
        assert!(crate::setup::check_folder_name(&long).is_ok());
    }

    #[test]
    fn marks() {
        assert_eq!(folder_mark("a@b"), "gcal-sync:a@b");
        assert_eq!(calendar_of(" gcal-sync:a@b "), Some("a@b"));
        assert_eq!(calendar_of("gcal-sync:"), None);
        assert_eq!(calendar_of("別的說明"), None);
        assert_eq!(calendar_of(""), None);
    }

    #[test]
    fn short_id_is_stable_and_hides_id() {
        let a = short_id("someone@example.com");
        assert_eq!(a.len(), 8);
        assert_eq!(a, short_id("someone@example.com"));
        assert_ne!(a, short_id("other@example.com"));
        assert!(!a.contains("someone"));
    }

    #[test]
    fn placement_by_mark_then_free_name() {
        let folders = vec![
            folder("改過名字", "gcal-sync:me"),
            folder("Google - 節日", ""),
            folder("Google - 舊的", "gcal-sync:gone"),
        ];
        let targets = vec![
            ("me".to_string(), "Google - 主要日曆".to_string()),
            ("hol".to_string(), "Google - 節日".to_string()),
            ("hol2".to_string(), "Google - 節日".to_string()),
        ];
        assert_eq!(
            place(&targets, &folders),
            vec![
                Placement::Existing(0),
                Placement::New("Google - 節日 (2)".into()),
                Placement::New("Google - 節日 (3)".into()),
            ]
        );
        assert_eq!(orphan_count(&targets, &folders), 1);
    }
}
