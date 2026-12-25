# work-manager
工作管理系統（手機＋電腦版）

- `index.html`：頁面骨架，依序載入下面的檔案（順序不能換）
- `css/app.css`：全部樣式
- `js/base.js` 甘特圖底層、`js/data.js` 資料與儲存、`js/flow.js` 日曆排程、`js/gantt-drag.js` 拖曳改日期、`js/planner.js` 週期任務與 AI 交辦、`js/templates.js` 範本
- `js/home.js` 首頁、`js/overview.js` 專案總覽、`js/weekly.js` 週報、`js/cloud.js` 登入與暫存、`js/mobile.js` 手機版、`js/entrance.js` 過場、`js/subscribe.js` 主管訂閱
- `js/flow-edit.js` 新增專案循環（改流程的步驟和順序）
- `js/library.js` 資料庫、`js/gantt-view.js` 甘特圖顯示、`js/agent.js` Agent 協作
- `assets/`：圖片，和用到才載的外部套件（xlsx.js、msgreader.js）
- `apps-script/Code.gs`：後台程式
- `apps-script/Flow.gs`：後台程式（新增專案循環、分工標籤、跨專案任務包），在 Apps Script 裡要排在 Code.gs 後面

改了 js 或 css，要把 index.html 裡該檔的 `?v=` 換一個值，瀏覽器才會抓新版。
