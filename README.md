# gcal-sync

Google 日曆 → 傳統版 Outlook 單向同步（Windows）。設計說明見 `plan.md`。

## 安裝

需要：Windows、傳統版 Outlook、Google 帳號。

**1. 建 Google 用戶端（只做一次）**

1. Google Cloud 主控台建專案，啟用 Google Calendar API。
2. 「Google Auth Platform → 品牌宣傳」填名稱和信箱。
3. 「目標對象」：公司 Workspace 選「內部」；個人 Gmail 選「外部」並按「發布應用程式」
   （停在「測試中」授權 7 天就過期）。授權時看到「尚未驗證」，按「進階」→「前往…」。
4. 「用戶端 → 建立用戶端」選「電腦版應用程式」，按「下載 JSON」。

**2. 執行**

1. 從 Releases 下載 `gcal-sync-windows.zip` 解壓縮（兩個 exe 放同一個資料夾）。
2. 先開 Outlook，再雙擊 `gcal-sync.exe`（被擋就按「其他資訊」→「仍要執行」）。
3. 照提示：拖入 JSON → 瀏覽器授權 → 選日曆（Enter = 全部有勾的）→ 看比對 → 輸入 `y`。

精靈會存好 JSON 和 token、每個日曆建一個「Google - 日曆名稱」資料夾、
把 exe 裝到 `%LOCALAPPDATA%\gcal-sync\bin`、同步一次，並建立每 10 分鐘的排程。
中途關掉或要換日曆，再雙擊一次就好。

## 行為

- 只讀 Google；只動自己建的資料夾和副本，手動加的行程不碰。
- 範圍：今天往前 30 天到往後 180 天（台北時間）。只帶標題、地點、時間。
- 跟著 Google 網頁版的勾選：新勾的自動加資料夾；取消勾選的停止同步，資料夾留著。
  只有忙碌／空閒的日曆不同步。
- 資料夾靠描述 `gcal-sync:<日曆ID>` 對應，可以改名，描述別刪。
- 一個日曆要刪超過 10 筆且超過一半時，那個日曆這次不寫（「擋下」），其他照常。
- 在 Outlook 改副本，Google 那筆一變動就會被蓋回去。

## 記錄檔

`%LOCALAPPDATA%\gcal-sync\logs\YYYY-MM.log`，只記結果、筆數、Google ID；
不記標題、地點、日曆名稱（日曆用 8 碼代號）。

| 結果 | 意思 | 結束代碼 |
|---|---|---|
| 完成 | 正常 | 0 |
| 擋下 | 刪除保護，該日曆沒寫 | 1 |
| 略過 | Outlook 沒開（正常） | 2 |
| 錯誤 | 看「原因」 | 2 |

## 移除

```powershell
& "$env:LOCALAPPDATA\gcal-sync\bin\gcal-sync.exe" uninstall
```

會刪排程、token、JSON。之後手動：刪 Outlook 資料夾、到 Google 帳戶「安全性 →
第三方應用程式」撤銷授權、刪 `%LOCALAPPDATA%\gcal-sync`。

## 指令

| 指令 | 作用 |
|---|---|
| `gcal-sync` | 設定精靈 |
| `gcal-sync login` / `logout` | 授權／刪本機 token |
| `gcal-sync calendars` | 列出日曆 |
| `gcal-sync fetch <ID>` | 只印筆數 |
| `gcal-sync plan <ID> <資料夾>` | 比對，不寫入 |
| `gcal-sync sync <ID> <資料夾>` | 比對並寫入 |
| `gcal-sync plan-all` / `sync-all` | 全部有勾的日曆 |
| `gcal-sync uninstall` | 移除 |

主要日曆的 ID 用 `primary`。`gcal-sync-task.exe` 參數相同，給排程用（不跳視窗）。

## 建置與發布

需要 Rust 1.85+ 和 VS Build Tools（C++ 桌面開發）：`cargo build --release`、`cargo test`。

發布：改 `Cargo.toml` 版本，推 `v` 開頭的 tag，GitHub Actions 會打包 zip 到 Release。
