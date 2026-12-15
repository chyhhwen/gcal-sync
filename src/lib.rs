//! Google 日曆 → 傳統版 Outlook 單向同步。目前到階段 2：接 Outlook、抓 Google。

pub mod diff;
pub mod google;
#[cfg(windows)]
pub mod google_http;
pub mod oledate;
#[cfg(windows)]
pub mod secret;

#[cfg(windows)]
pub mod com;
#[cfg(windows)]
pub mod outlook;
