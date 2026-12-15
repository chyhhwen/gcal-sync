//! Google 日曆 → 傳統版 Outlook 單向同步。階段 1 到 5：接 Outlook、抓 Google、比對、寫入、記錄檔。

pub mod diff;
pub mod google;
#[cfg(windows)]
pub mod google_http;
pub mod oledate;
pub mod runlog;
#[cfg(windows)]
pub mod secret;
pub mod setup;
pub mod targets;

#[cfg(windows)]
pub mod com;
#[cfg(windows)]
pub mod outlook;
