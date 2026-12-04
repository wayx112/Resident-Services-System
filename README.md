# 住民服務系統

長照機構「個別化住民服務計畫」（第一部，十五項）與每日紀錄表 A／表 B 的線上填表系統。

- **填表**：打開網址、從住民名冊（依房間分組）選名字即可填寫，表單會從住民基本資料預填，不需登入；可存草稿、送出。
- **住民名冊**：管理員上傳住民 Excel，填表時自動帶入基本資料。
- **管理**：只有擁有者可看全部住民資料，匯出 Excel（含統計工作表）與每份計畫的 Word 檔（直接套用原紙本第一部範本，版面與原檔相同）。

## 檔案

| 路徑 | 說明 |
|---|---|
| `artifact/index.html` | 頁面原始碼（同時是 Claude 成品版本） |
| `site/` | Google Apps Script 網站版：`Code.gs` 後端、`shim.js` 介面轉接、`build.py` 產生 `Index.html` |
| `site/設定步驟.md` | 部署到 Google Apps Script 的步驟 |

修改頁面後執行 `python3 site/build.py` 重新產生 `site/Index.html`。

## 資料與隱私

程式庫不含任何真實住民資料，範例皆為虛構。實際資料存在擁有者自己的 Google 試算表中。

## Word 範本

`word-template/第一部_套印範本.docx` 是從機構原紙本產生的空白套印範本（已移除所有住民資料），網頁匯出 Word 時把資料填進 `{{標記}}`。
原紙本改版時，執行 `python3 word-template/make_tpl.py <新範本.docx> word-template/第一部_套印範本.docx artifact/index.html`，會重新產生範本並更新頁面裡的 `WORD_TPL`（每段 500 字分行，斜線寫成 `\/`：Apps Script 輸出網頁時會把每行「//」之後當註解刪掉，`build.py` 會檢查 script 裡不能有字面「//」）。
