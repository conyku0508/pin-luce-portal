# Antigravity 自動部署任務說明書 (DEPLOYMENT_GUIDE.md)

本專案為「屏仕建設 × 冉光 PIN LUCE｜前後台客戶核對進度管理平台」，採純靜態單頁應用 (`index.html`) 搭配 Google Apps Script (`Code.gs`) 作為雲端 Google Sheet JSON 資料庫。

## 架構重點
1. `index.html`：前後台合一頁面。
   - 前台預設通行密碼：`jsadways888`
   - 後台管理員密碼：`admin888`
   - 支援在後台動態新增／編輯／刪除無限筆 Google 雲端檔案連結、待確認事項、素材預覽圖與關鍵字。
   - 內建常數 `DEFAULT_CLOUD_GAS_URL`（位於 `<script>` 開頭處）。只要將部署好的 GAS Web App URL 填入 `DEFAULT_CLOUD_GAS_URL`，任何客戶打開 GitHub Pages 網址登入後就會自動讀寫同一份 Google Sheet 資料庫。
2. `Code.gs`：貼入一份新建立的 Google Sheet 的 Apps Script 中，部署為 Web App（執行身分：Me，存取權限：Anyone）。

## 請 Antigravity 執行的標準步驟
1. **建立並部署 Google Apps Script 後端**：
   - 透過內建瀏覽器或逐步引導使用者建立一份空白 Google Sheet（命名為「屏仕建設_冉光核對平台資料庫」），開啟「擴充功能 -> Apps Script」，貼上 `Code.gs` 並部署為「網頁應用程式（執行身分：我，誰可以存取：任何人）」，取得 `https://script.google.com/macros/s/.../exec` 網址。
2. **將 GAS 網址寫入 `index.html` 並初始化資料**：
   - 將取得的 `/exec` 網址填入 `index.html` 中的 `const DEFAULT_CLOUD_GAS_URL = 'https://script.google.com/macros/s/.../exec';`。
   - 開啟本地 `index.html` 並推送初始預設資料至該 GAS 網址，確認 Google Sheet 自動產生 `APP_STATE_DB` 與 5 張報表分頁。
3. **部署至 GitHub Pages**：
   - 檢查本機 `git` 與 GitHub CLI (`gh auth status`) 狀態（若未安裝或未登入，請自動安裝並引導使用者完成 GitHub 登入）。
   - 初始化 Git repository，建立新的公開 GitHub repo（例如 `pin-luce-portal`），將 `index.html` commit 並 push 上去。
   - 啟用該 repo 的 GitHub Pages（從 `main` 分支根目錄發佈），確認網址可正常開啟後回報正式公開網址給使用者。
