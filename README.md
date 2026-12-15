# gcal-sync

Google 日曆 → 傳統版 Outlook 2024 單向同步。計畫見 `plan.md`。
目前做到階段 3：能讀寫 Outlook 行事曆（stage1）、授權並抓 Google 行程、比對出打算做什麼（gcal-sync）。

## 建置

需要 Rust 1.85 以上，以及 Visual Studio Build Tools 的「使用 C++ 的桌面開發」。

```
cargo build --release
```

建出兩個程式：`target\release\stage1.exe`、`target\release\gcal-sync.exe`。

## 階段 1 指令

先開 Outlook。Outlook 和終端機都用一般權限，不要「以系統管理員身分執行」。

| 指令 | 作用 | 會寫入嗎 |
|---|---|---|
| `stage1 check` | 印 Outlook 版本、預設行事曆位置 | 不會 |
| `stage1 crud` | 一般、全天行程各一筆：新增→讀回→修改→刪除 | 測試資料夾 |
| `stage1 bulk 500` | 塞 500 筆，量讀回時間 | 測試資料夾 |
| `stage1 read` | 只量讀回時間 | 不會 |
| `stage1 cleanup` | 測試資料夾移到「刪除的郵件」 | 測試資料夾 |

測試資料夾是預設行事曆底下的 `gcal-sync-test`，程式只動這個資料夾。
`cleanup` 發現裡面有沒帶測試標記的行程或子資料夾，就不刪。

結束代碼：0 全部通過、1 有檢查失敗、2 連不上或出錯。

## 通過條件（plan.md 階段 1）

- `crud` 全部「通過」：中文標題、地點、時間、全天行程讀回都對。
- `bulk 500` 的讀回在 30 秒內。

## 地雷

- **自訂欄位只用 `UserProperties`。** `PropertyAccessor`、`Body`、與會者是受保護成員，
  防毒狀態不是「良好」時會跳安全提示，排程會卡住。
- **全天行程寫 `Start`／`End`，不轉 UTC。** 先設 `AllDayEvent` 再設日期。
- **COM 傳回的日期有浮點誤差。** 比對一律四捨五入到秒（`oledate::same_second`）。

## 階段 2：Google 端

### 一次性設定（Google Cloud 主控台，用公司帳號）

1. 建一個專案。
2. 「API 和服務 → 程式庫」搜尋 Google Calendar API，按「啟用」。
3. 「Google Auth Platform → 品牌宣傳」填應用程式名稱和支援信箱；
   「目標對象」選「內部」。內部不用加測試使用者，token 也不會 7 天過期。
4. 「Google Auth Platform → 用戶端 → 建立用戶端」，類型選「電腦版應用程式」。
   建立後的視窗直接按「下載 JSON」，之後可能看不到 secret。
5. 下載的檔案改名成 `client_secret.json`，放到 `%APPDATA%\gcal-sync\`。

### 指令

| 指令 | 作用 | 會寫入嗎 |
|---|---|---|
| `gcal-sync login` | 開瀏覽器授權，token 存進 Windows 認證管理員 | 認證管理員 |
| `gcal-sync calendars` | 列出日曆的權限、ID、名稱 | 不會 |
| `gcal-sync fetch <日曆ID>` | 抓整個同步範圍，只印筆數 | 不會 |
| `gcal-sync plan <日曆ID> <資料夾>` | 比對後印出打算做什麼（階段 3） | 不會 |
| `gcal-sync logout` | 刪掉本機的 token | 認證管理員 |

權限只要「查看日曆」（`calendar.readonly`），改不了 Google 上的任何東西。
token 存在認證管理員的 `gcal-sync/google`，`cmdkey /list:gcal-sync*` 看得到有沒有存。

`fetch` 範圍是台北時間「今天往前 30 天 00:00」到「往後 180 天 00:00」，
`singleEvents=true` 展開重複行程，只要一般行程（`eventTypes=default`）。
任何一頁失敗就整個失敗，不印抓到一半的結果。
輸出只有筆數：總數、一般／全天、跨日、已拒絕、略過、重複 ID，
以及今天起 14 天每天碰到幾筆（跨日行程每天都算，和網頁版週檢視的格數一樣）。

結束代碼：0 正常、1 有重複 ID、2 出錯。

### 通過條件（plan.md 階段 2）

- `fetch` 印的每天筆數，和 Google 日曆網頁版同一週逐日對得上。
  網頁版若設定成「不顯示已拒絕的活動」，要扣掉括號裡已拒絕的筆數。
- 重複 ID 是 0。

### 地雷

- **建立用戶端時選錯類型。** 選「網頁應用程式」會讀到 `web` 設定，程式會直接說要改選電腦版。
- **同意畫面取消勾選日曆權限。** `login` 會報錯，不會存一個沒用的 token。
- **授權被撤銷或管理員擋下內部應用程式。** `fetch` 會說 `invalid_grant`，
  重跑 `login`；被擋就是 plan.md「內部應用程式可能被擋」那條。

## 階段 3：比對（`plan`）

`plan` 抓 Google、讀 Outlook 預設行事曆底下的指定資料夾，印出打算新增、更新、刪除哪些。
只讀：資料夾不存在也不建立。明細只印日期時段和 Google ID，不印標題地點，每類最多 20 筆。

| Google | Outlook | 動作 |
|---|---|---|
| 有 | 沒有 | 新增 |
| 有，雜湊相同 | 有 | 不動 |
| 有，雜湊不同 | 有 | 更新 |
| 沒有 | 有，且在範圍內 | 刪除 |
| 沒有 | 有，但在範圍外 | 不動 |

另外兩條：Outlook 同一個 Google ID 有兩筆，刪掉後面那筆；Google 回傳重複 ID，整個停止。

刪除保護：要刪超過 10 筆、且超過範圍內一半，就印出原因、結束代碼 1，不寫入。
任何一頁沒抓成功，整次失敗（結束代碼 2），不會拿抓到一半的結果比對。

結束代碼：0 正常、1 刪除保護擋下、2 出錯。

### 實機驗證

用 stage1 的測試資料夾 `gcal-sync-test`：

1. 資料夾不存在時跑 `plan`：「新增」要等於 `fetch` 的總數，資料夾仍不存在。
2. `stage1 bulk 30` 塞 30 筆假資料，再跑 `plan`：30 筆都是「Google 上已沒有」，
   要被刪除保護擋下，`$LASTEXITCODE` 是 1。
3. 跑 `stage1 read`，筆數仍是 30（`plan` 沒刪）。最後 `stage1 cleanup`。

### 雜湊

只用標題、地點、全天與否、開始、結束算 SHA-256，存在 Outlook 的 `GcalSyncHash`。
比的是上次寫入時存的雜湊，不是 Outlook 現在的內容：在 Outlook 手動改副本，
Google 沒變就不會被蓋回去；Google 一改就整筆覆寫。
