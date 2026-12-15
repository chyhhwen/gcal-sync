# Google 日曆 → Outlook 同步程式（Rust）計畫

狀態：規劃中，尚未寫程式。標「待驗證」的是還沒在 Outlook 2024 上實測的判斷。

## 目標

把一本 Google 日曆的行程，定時寫進傳統版 Outlook 2024 的一個專用行事曆資料夾。

- 只做單向：Google 是源頭，Outlook 是副本。
- 在 Outlook 改副本不會回寫 Google。

## 先決定要不要做

Outlook 內建的「網址訂閱」已經能單向顯示 Google 行程，不用寫程式。

| 做法 | 多出來要維護的 | 換到什麼 |
|---|---|---|
| 不做，用網址訂閱 | 無 | 能看，但更新時間不能控制 |
| 裝 CalDav Synchronizer | 每台一個外掛 | 雙向 |
| 裝 Google Workspace Sync（GWSMO） | 每台一個外掛、另一個 Outlook 設定檔 | 雙向，信和日曆一起 |
| 自己寫（本計畫） | 一支程式、Google 授權、每台排程 | 自訂更新頻率、欄位、規則 |

網址訂閱的延遲可以接受，就停在階段 0。

網址訂閱的更新可能超過 24 小時，也有人回報傳統版訂閱停住、
要刪掉重加才會好（微軟論壇 2026-07，未解）。

已排除：
- **把 Google 帳號加進 Outlook：** 傳統版走 IMAP 只帶信，日曆不會過來。
- **兩個外掛：** GWSMO 的系統需求列到 Outlook 2021；CalDav Synchronizer
  列到 2021 和 Office 365 桌面版。兩個都沒列 2024。
  本計畫只依賴 Google Calendar API 和 Outlook 自己的 COM。

## 已確認

1. 信箱：IMAP（Workspace 的信）。走 COM，每台電腦各跑一支。
   行事曆在本機「僅限此電腦」，IMAP 不會把它傳回 Google，
   專用資料夾開在同一個資料檔。
2. Google 帳號：公司 Workspace。OAuth 專案設「內部」（見「地雷」）。
3. 給誰用：放到 GitHub，給下載 exe 的人自己用（12-15）。
   每個人自己建 Google 用戶端（json），雙擊 exe 的設定精靈完成其餘設定。
   只在 IMAP 的 Outlook 上實測過；Exchange、POP 沒試。
4. 預設同步全部日曆（12-15）：Google 網頁版有勾、讀得到內容的，
   一個日曆一個資料夾，資料夾描述寫日曆 ID 來對應；取消勾選的資料夾留著不刪。

## 待確認

1. 給幾個人用？已確認，見上面第 3 點。
2. 行程的「說明」要不要帶過去？裡面可能有會議連結或客人資料。
   確認前預設不帶。

## 架構

工作排程器每 10 分鐘啟動一次，跑完就結束，不常駐。

```
Google Calendar API ──讀──> 比對 ──寫──> Outlook 專用資料夾
                              ^                 │
                              └── 讀回標記 ─────┘
```

| 模組 | 職責 | 套件 |
|---|---|---|
| `google` | 授權、抓行程 | `ureq`（系統 TLS）、`serde`、`sha2`、`getrandom` |
| `outlook` | 讀寫專用資料夾 | `windows`（COM） |
| `diff` | 算出新增／修改／刪除 | 無，純邏輯 |
| `secret` | 存 refresh token | `windows`（直接呼叫 Windows 認證管理員） |

`diff` 不碰網路也不碰 Outlook，才能用單元測試蓋到所有情況。
`outlook` 包成一個 trait，日後換成 Graph 只換這一塊。

### 刻意不用的兩樣東西

- **不用 SQLite 對照表。** Google ID 和內容雜湊直接記在 Outlook 行程的自訂欄位。
  少一份資料來源，也不會有「資料庫和 Outlook 對不起來」的問題。
  自訂欄位用 `UserProperties`，不用 `PropertyAccessor`（見「地雷」）。
- **不用 `syncToken`。** 每次抓完整時間範圍重新比對。範圍會隨日期往前移，
  `syncToken` 只回報有變動的行程，新進入範圍的舊行程會漏掉。
  Google 也說 sync token 和大部分篩選條件不相容。

要做雙向時，這兩項都得重新評估。

### 指令

| 指令 | 作用 |
|---|---|
| `gcal-sync`（雙擊） | 設定精靈 |
| `gcal-sync uninstall` | 刪排程、token、設定檔 |
| `gcal-sync login` | 開瀏覽器授權，存 token |
| `gcal-sync calendars` | 列出日曆和 ID |
| `gcal-sync fetch <ID>` | 抓整個範圍，只印筆數（階段 2 核對用） |
| `gcal-sync plan <ID> <資料夾>` | 只印出打算做什麼，不寫入 |
| `gcal-sync sync <ID> <資料夾>` | 實際同步 |
| `gcal-sync plan-all`／`sync-all` | 網頁上有勾的日曆全部，一個日曆一個資料夾 |

## 同步規則

範圍：過去 30 天到未來 180 天。重複行程用 `singleEvents=true` 展開成單次，
這樣不用轉換兩邊不同的重複規則。

| Google | Outlook | 動作 |
|---|---|---|
| 有 | 沒有 | 新增 |
| 有，雜湊相同 | 有 | 不動 |
| 有，雜湊不同 | 有 | 更新 |
| 沒有 | 有，且在範圍內 | 刪除 |
| 沒有 | 有，但在範圍外 | 不動 |

同步欄位：標題、開始、結束、全天、地點。雜湊只用這些欄位計算。

### 不能違反的

- **只動專用資料夾裡、帶有 Google ID 標記的行程。** 預設行事曆一律不碰，
  避免刪到真的行程。
- **所有分頁都抓成功才准刪除。** 只抓到一半就比對，沒抓到的會被當成已刪除。
- **單次要刪超過 10 筆，且超過範圍內的一半，就停止並記錄。**
  多半是抓錯日曆或授權異常，不是真的刪了這麼多。
- **不寫入與會者。** 避免 Outlook 把副本當會議寄出邀請。
- **副本的提醒一律關閉。** 否則手機和 Outlook 會各響一次。
- **記錄檔只寫筆數、Google ID 和錯誤碼。** 標題和地點可能含人名或客人資料。

## 階段

每個階段通過才進下一個。全程用測試日曆，到階段 5 才換正式的。

### 階段 0：確認值得做

- [ ] 用網址訂閱試幾天，記下「Google 改了」到「Outlook 看得到」的時間
- [x] 回答「待確認」1、2（見「已確認」）

通過條件：量到的延遲確實不能接受，才往下做。

### 階段 1：Rust 接 Outlook（風險最高，先做）

- [ ] 連到已開啟的 Outlook；沒開就直接結束
- [x] 建立測試用行事曆資料夾
- [x] 新增一筆帶 Google ID 標記的行程，讀回、修改、刪除（12-15 `stage1 crud` 全過）
- [x] 塞 500 筆，量讀回全部標記要多久（12-15：寫入 3.9 秒，讀回 1.7／1.8 秒）

通過條件：中文標題、時間、全天行程讀回都正確，500 筆讀取在 30 秒內。
過不了就改用 C# 寫 Outlook 端，或改走 Graph。

### 階段 2：抓 Google

- [x] `login` 授權並存 token（12-15）
- [x] 抓完整範圍，處理分頁（12-15 實機 1 頁；多頁和失敗由單元測試涵蓋）
- [x] 印出筆數，和網頁版人工核對一週（12-15：測試日曆 2 筆全天，對得上）

### 階段 3：比對

- [x] 實作 `diff` 和上面五種情況的單元測試（12-15）
- [x] 測試刪除保護：分頁失敗、大量刪除（12-15 單元測試；實機見 README）
- [x] `plan` 印出結果，確認沒有寫入（12-15：30 筆假資料被刪除保護擋下，結束代碼 1，讀回仍 30 筆）

### 階段 4：寫入測試資料夾

- [x] 連跑兩次 `sync`，第二次必須是 0 筆變動（12-15）
- [x] 逐項測：改時間、改標題、刪除、重複行程只改一次、跨日、全天（12-15）
- [x] 同步到一半關掉 Outlook，再跑一次能自行恢復（12-15 以手動刪副本模擬，重跑補齊；中途真的關 Outlook 未實測）

### 階段 5：上線

- [ ] 工作排程器設「只在使用者登入時執行」，不以系統管理員執行
- [ ] 換正式日曆，先跑 `plan` 看過再 `sync`
- [ ] 連續一週核對記錄檔
- [x] 寫移除步驟：刪排程、刪專用資料夾、撤銷 Google 授權（12-15，見 README）

雙擊 `gcal-sync.exe`（不帶參數）是設定精靈，會放 json、授權、選日曆、先比對、再設排程；
`gcal-sync uninstall` 移除。給下載 exe 的人自己用，各自建 Google 用戶端。
排程用 `gcal-sync-task.exe` 啟動（不跳視窗）；`sync` 的記錄檔在
`%LOCALAPPDATA%\gcal-sync\logs`，一個月一個檔。

## 地雷

- **Google 授權 7 天過期。** OAuth 專案是「外部」又停在「測試中」時會這樣。
  本計畫用公司 Workspace，設「內部」就不會碰到，也不用送 Google 審核。
- **內部應用程式可能被擋。** 管理控制台有限制 API 存取時，去
  「安全性 → 存取權和資料控管 → API 控制項 → 設定 → 內部應用程式」
  確認「信任內部應用程式」有勾。Google 沒寫預設值，待驗證。
- **Outlook 安全提示。** `PropertyAccessor`、`Body`、與會者欄位是受保護成員。
  防毒狀態不是「良好」時，外部程式一碰就跳「有程式嘗試存取」，
  排程沒人看會卡住。只用 `UserProperties` 和標題、時間、地點。
- **全天行程差一天。** Google 用日期、沒有時區，不要先轉 UTC。
  結束日是「不含當天」。
- **一般行程的時區。** 依 Google 回傳的時差轉成 UTC，寫 Outlook 的 `StartUTC`、
  `EndUTC`。範圍的起訖用 `Asia/Taipei` 算。
- **權限層級不同會連不上。** Outlook 用一般權限開、程式用系統管理員跑，
  COM 可能抓不到已開啟的 Outlook。待驗證。
- **新版 Outlook 不支援 COM。** 同事切到新版，這支程式就失效。
- **Google 的特殊行程。** 生日、工作地點也可能被抓回來，只取一般行程。

## 不做

- 雙向同步
- 多本日曆
- 設定畫面（用設定檔）
- 自動更新

## 參考

- Google 授權與 token 過期：
  https://developers.google.com/identity/protocols/oauth2
- Google 增量同步：
  https://developers.google.com/workspace/calendar/api/guides/sync
- CalDav Synchronizer：
  https://github.com/aluxnimm/outlookcaldavsynchronizer
- GWSMO 系統需求：
  https://knowledge.workspace.google.com/admin/sync/system-requirements
- Outlook 受保護的屬性與方法：
  https://learn.microsoft.com/en-us/office/vba/outlook/How-to/Security/protected-properties-and-methods
- Workspace 內部應用程式的 API 存取：
  https://knowledge.workspace.google.com/admin/apps/control-which-third-party-and-internal-apps-access-google-workspace-data
- 傳統版 Outlook 加 Gmail 不帶日曆（微軟論壇版主）：
  https://learn.microsoft.com/en-us/answers/questions/5820290/sync-outlook-classic-calendar-with-google-calendar
