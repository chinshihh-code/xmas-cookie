# 聖誕節糖霜餅乾罐｜團購訂購網頁

- 網頁：`index.html`（GitHub Pages）
- 後端：`apps-script/Code.gs`（貼到 Google 試算表的 Apps Script）

## 設定步驟

1. 開一個新的 Google 試算表 → **擴充功能 → Apps Script**，把 `apps-script/Code.gs` 全部貼上並儲存。
2. 上方函式選 **setup** → 執行（第一次要授權）。會自動建立「訂單」「設定」分頁。
3. 到「設定」分頁填：銀行名稱、銀行代碼、帳號、戶名、官方 LINE 連結。總量（限量罐數）、開放訂購（是／否）也在這裡改。
4. LINE 通知：Apps Script 左側 **專案設定 → 指令碼屬性**，新增
   - `LINE_TOKEN`：LINE Developers 的 Channel access token
   - `LINE_USER_ID`：LINE Developers「Basic settings」裡的 Your user ID
   然後執行 **testLine** 測試。
5. **部署 → 新增部署作業 → 網頁應用程式**：執行身分「我」、存取權「所有人」→ 部署，複製網址。
6. 把網址貼到 `index.html` 的 `const API_URL = '';`。

## 管理訂單

在「訂單」分頁用下拉選單改：
- 付款狀態：未付款／已回報匯款／已確認收款
- 訂單狀態：備貨中／已出貨／已取貨／已取消（已取消不計入已售罐數）
