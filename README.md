# 元宇宙期末・商業計畫書網站（Firebase + GitHub Pages）

學生分組線上撰寫商業計畫書（13 章＋封面），可隨時預覽完整計畫書並匯出有封面的專業版 PPT。

## 檔案

| 檔案 | 用途 |
|---|---|
| `index.html` / `style.css` | 網頁外觀 |
| `app.js` | 登入、組別、編輯、教師後台 |
| `pptx.js` | 匯出 PPT（封面、目錄、各章節、圖片、結尾頁） |
| `content.js` | 13 個章節名稱與撰寫提示（要改章節或提示改這裡） |
| `firebase-config.js` | **要填**：Firebase 設定、老師 Email、課程名稱 |
| `firestore.rules` | **要貼到 Firebase**：資料庫權限規則 |

## 設定步驟

### 1. Firebase 專案
建議新建一個專案。如果沿用 BOM 的專案，要注意 Firestore 規則是整個專案共用的，必須把兩份規則合併，不能直接覆蓋，否則 BOM 會失效。

1. **Authentication → 登入方式**：啟用 **Google** 與 **電子郵件/密碼**。
2. **Authentication → 設定 → 授權網域**：新增 `你的帳號.github.io`。
3. **Firestore Database → 建立資料庫**（正式版模式，選 `asia-east1` 台灣）。
4. **Firestore → 規則**：貼上 `firestore.rules` 的內容，把 `teacher@example.com` 改成你的 Email（小寫），然後發布。
5. **專案設定 → 一般 → 新增網頁應用程式**：把產生的 `firebaseConfig` 貼到 `firebase-config.js`。
6. `firebase-config.js` 的 `ADMIN_EMAILS` 也要填你的 Email，與規則裡的名單一致。

> 圖片會壓縮後存在 Firestore 裡，不使用 Cloud Storage，所以免費的 Spark 方案就夠用。

### 2. GitHub Pages
1. 新建 repo，把所有檔案上傳到根目錄。
2. **Settings → Pages → Build and deployment**：Source 選 `Deploy from a branch`，Branch 選 `main` / `/ (root)`。
3. 約 1 分鐘後網址為 `https://你的帳號.github.io/repo名稱/`。

### 3. 第一次使用
1. 用老師 Email 登入（Google 或 Email 註冊後驗證）→ 按「建立預設組別」。
2. 到「教師後台」設定**全部完成的截止日**，需要的話勾選「截止後鎖定」。
3. 把網址給學生：學生用 Google 或 Email 註冊（要點擊驗證信）→ 填姓名、學號 → 選組別。

## 功能
- **學生**：依章節貼上文字（「-」開頭的行會變成條列；從 Excel 或 Google 試算表複製的表格會自動排成表格），截圖後按 Ctrl+V 貼圖，可以加圖說、調整順序。內容會自動儲存，同組可以一起編輯。
- **完整計畫書**：在網頁上預覽，可以「列印／存成 PDF」或「匯出 PPT」。PPT 裡沒填的章節會自動略過。
- **老師**：新增、改名、刪除組別（數量不限），設定截止日與鎖定，查看各組進度，調整學生組別，對每一章給評語與分數。
- **權限**（由 Firestore 規則強制執行）：只有驗證過 Email 的人能登入，學生只能改自己組的內容，截止並鎖定後就不能再改。
