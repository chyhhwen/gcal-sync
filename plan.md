# 設計說明

把 Google 日曆單向寫進傳統版 Outlook 的專用資料夾。Google 是源頭，Outlook 是副本。

## 為什麼自己寫

Outlook 的網址訂閱更新可能超過 24 小時，還會停住；GWSMO、CalDav Synchronizer
沒列支援 Outlook 2024；傳統版 Outlook 加 Google 帳號（IMAP）不帶日曆。

## 架構

工作排程器每 10 分鐘跑一次，跑完就結束。

```
Google Calendar API ──讀──> 比對 ──寫──> Outlook 資料夾
                              ^              │
                              └── 讀回標記 ──┘
```

| 模組 | 職責 |
|---|---|
| `google` / `google_http` | 授權、抓行程（`calendar.readonly`） |
| `outlook` / `com` | 透過 COM 讀寫資料夾 |
| `diff` | 算出新增／更新／刪除（純邏輯） |
| `targets` | 「全部」選哪些日曆、對應哪個資料夾 |
| `secret` | refresh token 存 Windows 認證管理員 |
| `runlog` | 記錄檔 |
| `setup` | 設定精靈、排程 XML |

## 關鍵決定

- **不用資料庫。** Google ID 和內容雜湊存在 Outlook 行程的 `UserProperties`。
- **不用 `syncToken`。** 每次抓完整範圍比對，範圍往前移時才不會漏掉舊行程。
- **重複行程用 `singleEvents=true` 展開**，不轉換重複規則。
- **雜湊只算標題、地點、全天、開始、結束。** 雜湊不同才覆寫。
- **一個日曆一個資料夾**，靠資料夾描述 `gcal-sync:<日曆ID>` 對應。

## 同步規則

| Google | Outlook | 動作 |
|---|---|---|
| 有 | 沒有 | 新增 |
| 有，雜湊相同 | 有 | 不動 |
| 有，雜湊不同 | 有 | 更新 |
| 沒有 | 有，在範圍內 | 刪除 |
| 沒有 | 有，在範圍外 | 不動 |

## 不能違反的

- 只動帶 Google ID 標記的副本。
- 所有分頁都抓成功才比對。
- 一次刪超過 10 筆且超過一半就擋下（每個日曆各自算）。
- 不寫與會者、不寫說明、提醒關閉。
- 記錄檔不記標題、地點、日曆 ID。

## 地雷

- `PropertyAccessor`、`Body`、與會者是受保護成員，會跳安全提示讓排程卡住。
- 全天行程用日期、不轉 UTC；結束日不含當天。COM 日期比對要四捨五入到秒。
- Outlook 和程式的權限層級不同時，COM 連不上。
- 新版 Outlook 不支援 COM。
- OAuth 專案「外部」停在「測試中」，授權 7 天過期。

## 不做

雙向同步、圖形介面、自動更新、自動刪除取消勾選的資料夾。
