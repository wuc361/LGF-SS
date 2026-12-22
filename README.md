# LGF Schedule Viewer

LGF 警衛組 Excel 班表瀏覽與個人班表查詢網站。

網站：https://wuc361.github.io/LGF-SS/

## 系統架構

- GitHub Pages：提供公開網站介面。
- Cloudflare Worker：`lgf-schedule-admin`，處理 Excel 檔案清單、檔案讀取、管理員登入、上傳／刪除及假日資料。
- GitHub Repository：`wuc361/LGF-SS`。

## Excel 班表

- 班表檔案放在 `schedules/`，檔名使用 `PP26.xlsx` 或 `PP26.xls` 格式。
- 網站讀取 Excel 第一個工作表的 `B1:S63`，保留儲存格格式、合併儲存格與原始底色。
- 支援 PP 期別選擇及跨期個人姓名查詢。
- 手機版支援表格橫向與縱向捲動，並固定表頭與姓名欄。
- 星期日、假日標題及 XA／XH 班別使用指定底色標示。

## 檔案管理

管理員登入網站的「管理」分頁後，可上傳或刪除 Excel 班表。支援單檔或多檔上傳，檔名需使用 PP 期別格式。刪除操作只處理所選 Excel 檔案。

## 假日管理

假日資料儲存在 `data/holidays.json`。管理員可新增、編輯及刪除假日，也可設定多日假期區間。公開網站會依假日資料標示班表日期。

## 部署

網站由 GitHub Pages 從 `main` 分支根目錄發佈。更新 `index.html`、`style.css` 或 JavaScript 後，GitHub Pages 會自動重新部署。

本專案目前只使用 Excel 班表流程，不提供 PDF 瀏覽、上傳或刪除功能。
