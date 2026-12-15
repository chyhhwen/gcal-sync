//! Google 日曆 → 傳統版 Outlook 單向同步。目前只有階段 1：接 Outlook。

pub mod oledate;

#[cfg(windows)]
pub mod com;
#[cfg(windows)]
pub mod outlook;
