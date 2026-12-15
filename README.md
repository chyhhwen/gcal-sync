# gcal-sync

Google 日曆 → 傳統版 Outlook 2024 單向同步。計畫見 `plan.md`。
目前只有階段 1：確認 Rust 能讀寫 Outlook 行事曆。

## 建置

需要 Rust 1.85 以上，以及 Visual Studio Build Tools 的「使用 C++ 的桌面開發」。

```
cargo build --release
```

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
