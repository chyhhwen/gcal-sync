# gcal-sync

Google 日曆 → 傳統版 Outlook 單向同步（Windows）。開發計畫見 `plan.md`。

## 使用（下載 exe 的人）

需要：Windows、傳統版 Outlook、Google 帳號，以及一組你自己建的 Google 用戶端（免費，第 1 步）。

### 1. 建 Google 用戶端（只做一次）

1. 到 Google Cloud 主控台建一個專案。
2. 「API 和服務 → 程式庫」搜尋 Google Calendar API，按「啟用」。
3. 「Google Auth Platform → 品牌宣傳」填應用程式名稱和支援信箱。
4. 「目標對象」：
   - **公司 Workspace 帳號：** 選「內部」。
   - **個人 Gmail：** 只能選「外部」，接著按「發布應用程式」改成正式版。
     停在「測試中」的話，授權 7 天就過期，要重新授權。
     正式版沒送 Google 審核，授權時會看到「Google 尚未驗證這個應用程式」，
     按「進階」→「前往…」繼續。這只是沒送審，自己用沒影響（上限 100 人）。
5. 「用戶端 → 建立用戶端」，類型選「電腦版應用程式」，建立後按「下載 JSON」。

### 2. 下載、執行

1. 到 GitHub 的 Releases 下載 `gcal-sync-windows.zip`，解壓縮。兩個 exe 要在同一個資料夾。
2. 先開 Outlook，再雙擊 `gcal-sync.exe`。
   出現「Windows 已保護您的電腦」時，按「其他資訊」→「仍要執行」（程式沒有數位簽章）。
3. 照畫面提示：把第 1 步的 JSON 拖進視窗 → 瀏覽器授權 → 選日曆
   → 看比對結果 → 輸入 `y`。
   選日曆時直接按 Enter，就是同步 Google 網頁版左邊有勾的全部日曆；
   輸入編號則只同步那一個（會再問資料夾名稱）。

設定精靈會：

- 把 JSON 存到 `%APPDATA%\gcal-sync`，授權 token 存進 Windows 認證管理員
- 每個日曆在 Outlook 預設行事曆底下各建一個資料夾，叫「Google - 日曆名稱」
  （主要日曆叫「Google - 主要日曆」）
- 把兩個 exe 複製到 `%LOCALAPPDATA%\gcal-sync\bin`，馬上同步一次
- 建立排程 `gcal-sync`：每 10 分鐘、只在你登入時、一般權限，筆電用電池也照跑

中途關掉沒關係，再雙擊一次，做過的步驟會跳過。要換日曆或資料夾，也是再雙擊一次。

### 會做什麼、不會做什麼

- 只讀 Google（權限只有「查看日曆」），改不了 Google 上的任何東西。
- 只寫它建的那些資料夾，只動它自己建的副本；你手動加的行程不會碰。
- 「全部」跟著 Google 網頁版的勾選走：新勾的日曆下一輪自動多一個資料夾；
  取消勾選的日曆停止同步，資料夾留著不刪（要刪自己刪）。
  同事只分享「忙碌／空閒」的日曆讀不到內容，不會同步。
- 資料夾靠「內容」裡的描述（`gcal-sync:…`）對應日曆，改資料夾名稱沒關係，
  描述別清掉，清掉會被當成別的資料夾，另外再建一個。
- 一個日曆出錯不影響其他日曆。
- 範圍是今天往前 30 天到往後 180 天，只帶標題、地點、時間，不帶說明和與會者。
- 同一個日曆一次要刪超過 10 筆、而且超過一半時，那個日曆這次不寫入，記錄「擋下」。
- 在 Outlook 改副本，等 Google 那筆有變動時會被蓋回去。
- 日期範圍和記錄檔用台北時間（UTC+8）。

### 記錄檔

在 `%LOCALAPPDATA%\gcal-sync\logs`，一個月一個檔，只有結果、筆數、Google ID。
「結果」的意思見下面「階段 5」的表。

### 移除

```powershell
& "$env:LOCALAPPDATA\gcal-sync\bin\gcal-sync.exe" uninstall
```

它會刪排程、token、JSON，再列出三件要手動做的事（刪 Outlook 資料夾、
到 Google 帳戶撤銷授權、刪 `%LOCALAPPDATA%\gcal-sync`）。

### 發布新版（維護者）

推 `v` 開頭的 tag，GitHub Actions 會在 Windows 上測試、建置，打包成 zip 掛到 Release：

```
git tag v0.1.0
git push origin v0.1.0
```

## 建置

需要 Rust 1.85 以上，以及 Visual Studio Build Tools 的「使用 C++ 的桌面開發」。

```
cargo build --release
```

建出三個程式：`stage1.exe`（階段 1 測試用）、`gcal-sync.exe`、`gcal-sync-task.exe`，
都在 `target\release`。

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
| `gcal-sync sync <日曆ID> <資料夾>` | 比對後實際寫入那個資料夾（階段 4） | 該資料夾 |
| `gcal-sync plan-all` | 網頁上有勾的日曆全部比對，一個日曆一個資料夾 | 不會 |
| `gcal-sync sync-all` | 同上，然後寫入；每個日曆各自比對、各自刪除保護 | 那些資料夾 |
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

## 階段 4：寫入（`sync`）

`sync` 先做和 `plan` 一樣的比對、印出一樣的內容，再照順序寫入：更新、新增、刪除。

- 刪除保護擋下就整個不寫（結束代碼 1）。
- 資料夾不存在時，有東西要新增才建立（建在預設行事曆底下）。
- 只動帶 Google ID 標記的行程；沒標記的一律不碰。
- 刪除是 Outlook 的「刪除」，副本會到「刪除的郵件」。
- 中途出錯就停，印出已完成幾筆。已寫的都帶標記和雜湊，再跑一次會從斷掉的地方接著做。

結束代碼：0 正常（含沒有要寫的）、1 刪除保護擋下、2 出錯。

### 準備測試資料（Google 測試日曆）

原本的兩筆全天行程之外，再加：

- 一般行程一筆（例如 12-17 10:00–11:00）
- 跨午夜一筆（例如 12-18 23:00 到 12-19 01:00）
- 每週重複一筆，重複 4 次

### 逐項測（每一步都先 `plan` 看過再 `sync`）

| 步驟 | `plan` 應該顯示 | 到 Outlook 看 |
|---|---|---|
| 第一次 `sync` | 新增 = Google 總數 | 時間、全天日期、跨日都對 |
| 馬上再 `sync` | 全部 0，印「沒有要寫入的」 | 沒變 |
| 改一般行程的時間 | 更新 1，欄位「時間」 | 新時間 |
| 改標題 | 更新 1，欄位「標題」 | 新標題 |
| 重複行程只改其中一次 | 更新 1 | 只有那一次變 |
| 全天改成兩天 | 更新 1，欄位「時間」 | 橫跨兩天 |
| Google 刪一筆 | 刪除 1 | 那筆不見了 |
| 在 Outlook 手動刪一筆副本 | 新增 1 | 補回來 |

最後一項是模擬「同步到一半中斷」：中斷後留下的狀態就是有幾筆沒寫到，
再跑一次要能補齊。想實際中途關 Outlook，可以加一筆「每天重複」的行程
（範圍內約 210 次），按下 `sync` 後馬上關 Outlook，應該印出「已完成…」並結束代碼 2，
重開 Outlook 再跑一次要補齊。

結束後 `stage1 cleanup` 會把整個 `gcal-sync-test` 移到「刪除的郵件」。

## 階段 5：上線（記錄檔、排程）

### 這個階段加了什麼

- `sync` 每次都在記錄檔留一筆，`plan` 不寫。
  檔案在 `%LOCALAPPDATA%\gcal-sync\logs\YYYY-MM.log`（台北時間，一個月一個檔，只往後加）。
- 記錄只有結果、筆數、Google ID、錯誤訊息。不記標題、地點，也不記日曆 ID
  （錯誤訊息裡出現日曆 ID 會換成 `<日曆>`）。
- 新增 `gcal-sync-task.exe`：給工作排程器用。參數和 `gcal-sync` 一樣，
  它在背景跑同一個資料夾裡的 `gcal-sync.exe`，不跳黑色視窗，結束代碼原樣傳回。
  `gcal-sync.exe` 找不到或當掉時，由它補寫一筆記錄。

記錄長這樣：

```
2026-12-15 12:30:05 結果=完成 google=12 outlook範圍內=11 新增=1 更新=0 刪除=0 不動=11 秒=1.2
  新增 abc123…
2026-12-15 12:40:03 結果=略過 秒=0.0
  原因：Outlook 沒開，或權限層級和這個終端機不同（不要用系統管理員執行）
```

| 結果 | 意思 | 結束代碼 |
|---|---|---|
| 完成 | 正常，含沒有要寫的 | 0 |
| 擋下 | 刪除保護，什麼都沒寫 | 1 |
| 略過 | Outlook 沒開 | 2 |
| 錯誤 | 其他錯誤，看「原因」 | 2 |

Outlook 沒開時每次排程都會留一筆「略過」，這是正常的。

### 1. 放到固定位置

在專案資料夾 `cargo build --release` 之後：

```powershell
$bin = "$env:LOCALAPPDATA\gcal-sync\bin"
New-Item -ItemType Directory -Force $bin | Out-Null
Copy-Item .\target\release\gcal-sync.exe $bin
Copy-Item .\target\release\gcal-sync-task.exe $bin
Get-ChildItem $bin
```

`Get-ChildItem` 要看到兩個 exe。之後改了程式，重新 build 再跑這兩行 `Copy-Item`
（排程正在跑的那幾秒會複製失敗，再跑一次就好）。

### 2. 先用測試資料夾試背景執行

`gcal-sync-task.exe` 沒有視窗，PowerShell 的 `&` 不會等它，要用 `Start-Process -Wait`：

```powershell
$cal = "<測試日曆 ID>"
$a = "sync", $cal, "gcal-sync-test"
$t = "$bin\gcal-sync-task.exe"
$p = Start-Process $t -ArgumentList $a -Wait -PassThru
$p.ExitCode
$log = "$env:LOCALAPPDATA\gcal-sync\logs"
Get-Content "$log\*.log" -Encoding UTF8 -Tail 5
```

通過：沒跳出黑色視窗、`ExitCode` 是 0、記錄最後一行是「結果=完成」。
再關掉 Outlook 跑一次 `Start-Process` 那兩行：`ExitCode` 是 2、記錄是「結果=略過」。
（這也順便驗了階段 1 的「沒開就直接結束」。）

### 3. 換正式日曆

自己的主日曆 ID 用 `primary` 就好，Google 認得，排程參數和記錄裡就不會出現電子郵件。
資料夾名稱自己取（下面用「Google 日曆」當例子），`sync` 第一次有東西要新增時才建立。

```powershell
$exe = "$bin\gcal-sync.exe"
$cal = "primary"
$folder = "Google 日曆"
& $exe plan $cal $folder
```

`plan` 應該是：Google 筆數合理、資料夾不存在、新增 = Google 筆數、刪除 0。
看過沒問題再 `& $exe sync $cal $folder`，到 Outlook 對幾筆（一般、全天、跨日、重複）。

### 4. 註冊排程

每 10 分鐘一次（plan.md 的架構），只在你登入時跑，一般權限。
先組好、看過，再註冊。開了新的 PowerShell 視窗的話，先把變數設回來：

```powershell
$bin = "$env:LOCALAPPDATA\gcal-sync\bin"
$log = "$env:LOCALAPPDATA\gcal-sync\logs"
$cal = "primary"
$folder = "Google 日曆"
```

```powershell
$t = "$bin\gcal-sync-task.exe"
$arg = "sync $cal `"$folder`""
$act = New-ScheduledTaskAction -Execute $t -Argument $arg
$int = New-TimeSpan -Minutes 10
$trg = New-ScheduledTaskTrigger -Once -At (Get-Date) -RepetitionInterval $int
$me = "$env:USERDOMAIN\$env:USERNAME"
$who = New-ScheduledTaskPrincipal -UserId $me -LogonType Interactive
$set = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew
$set.ExecutionTimeLimit = "PT5M"
$set.DisallowStartIfOnBatteries = $false
$set.StopIfGoingOnBatteries = $false
$task = New-ScheduledTask -Action $act -Trigger $trg -Settings $set
$task.Principal = $who
```

註冊前核對（還沒生效）：

```powershell
$task.Actions | Format-List Execute, Arguments
$task.Triggers.Repetition | Format-List Interval, Duration
$task.Principal | Format-List UserId, LogonType, RunLevel
$task.Settings | Format-List ExecutionTimeLimit, MultipleInstances
```

應該看到：

| 欄位 | 值 |
|---|---|
| Arguments | `sync primary "Google 日曆"`（引號要在） |
| Interval | `PT10M` |
| Duration | 空白（= 一直重複；有值代表時間到就停） |
| LogonType | `Interactive`（只在登入時跑） |
| RunLevel | `Limited`（不以系統管理員執行） |
| ExecutionTimeLimit | `PT5M` |
| MultipleInstances | `IgnoreNew` |

Duration 有值的話（舊版 Windows 可能是 `P1D`，一天後就停），
跑 `$task.Triggers[0].Repetition.Duration = ""` 再核對一次。

都對再註冊、馬上跑一次：

```powershell
Register-ScheduledTask -TaskName gcal-sync -InputObject $task
Start-ScheduledTask gcal-sync
Get-ScheduledTaskInfo gcal-sync | Format-List LastRunTime, LastTaskResult
Get-Content "$log\*.log" -Encoding UTF8 -Tail 3
```

`LastTaskResult` 0 是完成、1 是擋下、2 是略過或錯誤，267009 是還在跑（等幾秒再查）。

兩個設定是我選的，不要可以拿掉：

- 電池那兩行：筆電拔電源也照跑。預設是拔電源就不跑。
- `ExecutionTimeLimit` 5 分鐘：正常一次幾秒，卡住超過 5 分鐘就由排程器結束。

### 5. 連續一週看記錄

```powershell
Get-Content "$log\*.log" -Encoding UTF8 -Tail 20
Select-String "結果=(錯誤|擋下)" "$log\*.log" -Encoding UTF8
```

第二行沒有輸出就是這段期間沒出錯也沒被擋。每天在 Google 改一筆，
10 分鐘內 Outlook 要跟上，記錄裡要有那筆的 ID。

### 移除

照順序做（`logout` 要用到 exe，所以先登出再刪檔案）：

```powershell
$bin = "$env:LOCALAPPDATA\gcal-sync\bin"
Unregister-ScheduledTask -TaskName gcal-sync -Confirm:$false
& "$bin\gcal-sync.exe" logout
cmdkey /list | Select-String gcal-sync
```

`cmdkey` 那行沒輸出，代表本機的 token 已刪。再刪檔案，刪前先看裡面是什麼：

```powershell
Get-ChildItem -Recurse "$env:LOCALAPPDATA\gcal-sync" | Select FullName
Get-ChildItem "$env:APPDATA\gcal-sync" | Select FullName
Remove-Item -Recurse "$env:LOCALAPPDATA\gcal-sync"
Remove-Item -Recurse "$env:APPDATA\gcal-sync"
```

最後三件手動做：

1. Outlook：在行事曆清單對專用資料夾按右鍵刪除（會進「刪除的郵件」）。
2. Google：到 Google 帳戶的「安全性」→「第三方應用程式和服務」，移除這個程式的存取權。
   `logout` 只刪本機的 token，Google 那邊的授權要在這裡撤銷。
3. 要連 Google Cloud 專案一起收掉：到主控台刪掉 OAuth 用戶端，或關閉整個專案。

## 同步全部日曆（`sync-all`）

- 「全部」= `calendars` 清單裡沒標「網頁上沒勾」也沒標「只有忙碌／空閒」的那些。
- 每個日曆對應一個預設行事曆底下的資料夾，資料夾的描述寫 `gcal-sync:<日曆ID>`。
  建立資料夾時會寫入描述再讀回來確認，讀不回來就停，不會每次都多建一個。
- 記錄檔一個日曆一行，用代號（日曆 ID 雜湊前 8 碼）表示，不寫日曆名稱和 ID：

```
2026-12-15 13:40:02 結果=完成 日曆=3 完成=3 擋下=0 錯誤=0 秒=4.1
  日曆 1a2b3c4d 結果=完成 google=12 outlook範圍內=12 新增=0 更新=0 刪除=0 不動=12
  日曆 5e6f7a8b 結果=完成 google=40 outlook範圍內=39 新增=1 更新=0 刪除=0 不動=39
    新增 abc123…
```

結束代碼：0 全部完成、1 有日曆被擋下（其他照寫）、2 有日曆出錯（其他照寫）或 Outlook 沒開。

### 實機驗證

1. `gcal-sync calendars`，記下哪些日曆會被算進「全部」。
2. `gcal-sync plan-all`：每個日曆一段，資料夾都顯示「不存在，當成空的」。
3. `gcal-sync sync-all`，到 Outlook 看資料夾數和名稱；再跑一次 `plan-all` 要全部 0。
4. 在 Outlook 把其中一個資料夾改名，再 `plan-all`：仍然對得上，沒有要新增。
5. Google 網頁版取消勾選一個日曆，`plan-all`：少一段，最後印「另有 1 個資料夾…留著沒動」。
