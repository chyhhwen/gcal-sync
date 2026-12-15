//! 雙擊 exe 時的設定精靈用到的純邏輯（不碰 Windows API，Linux 上也能測）。

/// 排程名稱
pub const TASK_NAME: &str = "gcal-sync";
/// 預設的 Outlook 資料夾名稱
pub const DEFAULT_FOLDER: &str = "Google 日曆";

/// 把檔案拖進主控台得到的字串整理成路徑：去頭尾空白、引號，以及 PowerShell 的 `& '…'`。
pub fn clean_dropped_path(s: &str) -> String {
    let mut t = s.trim();
    if let Some(rest) = t.strip_prefix("& ") {
        t = rest.trim();
    }
    for q in ['"', '\''] {
        if t.len() >= 2 && t.starts_with(q) && t.ends_with(q) {
            t = &t[1..t.len() - 1];
        }
    }
    t.to_string()
}

/// y、yes、是 都算是；其他（含直接按 Enter）都算否
pub fn is_yes(s: &str) -> bool {
    matches!(s.trim().to_lowercase().as_str(), "y" | "yes" | "是")
}

/// 使用者輸入的編號（1 起算）轉成索引；空白回傳 `default`
pub fn pick_index(input: &str, count: usize, default: Option<usize>) -> Option<usize> {
    let t = input.trim();
    if t.is_empty() {
        return default;
    }
    match t.parse::<usize>() {
        Ok(n) if (1..=count).contains(&n) => Some(n - 1),
        _ => None,
    }
}

/// 資料夾名稱檢查：空白、太長、含 Outlook 或命令列會出問題的字元都不收
pub fn check_folder_name(name: &str) -> Result<(), String> {
    let n = name.trim();
    if n.is_empty() {
        return Err("資料夾名稱不能是空的".into());
    }
    if n.chars().count() > 60 {
        return Err("資料夾名稱太長（60 字以內）".into());
    }
    if let Some(c) = n
        .chars()
        .find(|c| matches!(c, '\\' | '/' | '"') || c.is_control())
    {
        return Err(format!("資料夾名稱不能有「{c}」"));
    }
    Ok(())
}

/// Windows 命令列的一個參數：有空白才加引號（名稱已擋掉引號和反斜線）
pub fn quote_arg(s: &str) -> String {
    if s.is_empty() || s.contains([' ', '\t']) {
        format!("\"{s}\"")
    } else {
        s.to_string()
    }
}

pub fn xml_escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            _ => out.push(c),
        }
    }
    out
}

/// 工作排程器的 XML：每 10 分鐘、只在使用者登入時、一般權限、
/// 同時只跑一個、5 分鐘上限、用電池也照跑。
///
/// 起始時間固定在過去，排程器會從下一個 10 分鐘的整點接著跑，不受時區影響。
pub fn task_xml(command: &str, arguments: &str, user_id: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo>
    <Description>Google 日曆單向同步到 Outlook（gcal-sync）</Description>
  </RegistrationInfo>
  <Triggers>
    <TimeTrigger>
      <Repetition>
        <Interval>PT10M</Interval>
        <StopAtDurationEnd>false</StopAtDurationEnd>
      </Repetition>
      <StartBoundary>2025-01-01T00:00:00</StartBoundary>
      <Enabled>true</Enabled>
    </TimeTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <UserId>{user}</UserId>
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>LeastPrivilege</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <ExecutionTimeLimit>PT5M</ExecutionTimeLimit>
    <Enabled>true</Enabled>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>{cmd}</Command>
      <Arguments>{args}</Arguments>
    </Exec>
  </Actions>
</Task>
"#,
        user = xml_escape(user_id),
        cmd = xml_escape(command),
        args = xml_escape(arguments),
    )
}

/// schtasks 吃的 XML 檔要 UTF-16 LE 加 BOM
pub fn utf16le_with_bom(s: &str) -> Vec<u8> {
    let mut out = vec![0xFF, 0xFE];
    for u in s.encode_utf16() {
        out.extend_from_slice(&u.to_le_bytes());
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dropped_paths() {
        assert_eq!(clean_dropped_path("  C:\\a\\b.json \r\n"), "C:\\a\\b.json");
        assert_eq!(
            clean_dropped_path("\"C:\\有 空白\\b.json\""),
            "C:\\有 空白\\b.json"
        );
        assert_eq!(clean_dropped_path("& 'C:\\x y\\b.json'"), "C:\\x y\\b.json");
        assert_eq!(clean_dropped_path("\""), "\"");
        assert_eq!(clean_dropped_path(""), "");
    }

    #[test]
    fn yes_and_pick() {
        assert!(is_yes(" Y "));
        assert!(is_yes("是"));
        assert!(!is_yes(""));
        assert!(!is_yes("n"));
        assert_eq!(pick_index("", 3, Some(1)), Some(1));
        assert_eq!(pick_index("3", 3, None), Some(2));
        assert_eq!(pick_index("0", 3, None), None);
        assert_eq!(pick_index("4", 3, None), None);
        assert_eq!(pick_index("a", 3, None), None);
    }

    #[test]
    fn folder_names() {
        assert!(check_folder_name("Google 日曆").is_ok());
        assert!(check_folder_name("  ").is_err());
        assert!(check_folder_name("a/b").is_err());
        assert!(check_folder_name("a\"b").is_err());
        assert!(check_folder_name(&"字".repeat(61)).is_err());
    }

    #[test]
    fn args_and_xml() {
        assert_eq!(quote_arg("primary"), "primary");
        assert_eq!(quote_arg("Google 日曆"), "\"Google 日曆\"");
        let x = task_xml(
            "C:\\Users\\me\\AppData\\Local\\gcal-sync\\bin\\gcal-sync-task.exe",
            "sync primary \"A & B\"",
            "PC\\me",
        );
        assert!(x.contains("<Arguments>sync primary &quot;A &amp; B&quot;</Arguments>"));
        assert!(x.contains("<UserId>PC\\me</UserId>"));
        assert!(x.contains("<Interval>PT10M</Interval>"));
        assert!(x.contains("<LogonType>InteractiveToken</LogonType>"));
        assert!(x.contains("<RunLevel>LeastPrivilege</RunLevel>"));
        assert!(!x.contains("<Duration>"));
    }

    #[test]
    fn utf16_bom() {
        assert_eq!(
            utf16le_with_bom("A字"),
            vec![0xFF, 0xFE, 0x41, 0x00, 0x57, 0x5B]
        );
    }
}
