# Expensio

網頁版費用報銷助手：上傳憑證截圖、填寫明細，一鍵產出 Excel 報表與 PDF、Word 憑證冊。

這是純靜態網頁。Excel、PDF、Word 都在瀏覽器裡產生，沒有 Python 後端，也沒有把報銷資料存到伺服器。

## 功能

- 拖曳或選擇上傳多張憑證圖片
- 每張圖片填寫：日期、內容 (event)、Invoice Number、種類 (category)、金額
- 匯出 Excel（格式對應 Precitec 月報表範本）
- 匯出 PDF 憑證冊（每張圖片標示 #index，與 Excel 的 # 欄一致）
- 匯出 Word 憑證冊
- 在個別憑證圖上按右鍵，可儲存為 PNG 或 JPG

## 開啟方式

雙擊 `Expensio.vbs`。瀏覽器會開啟 http://127.0.0.1:8000，不會另外出現程式視窗。

再雙擊一次時，若伺服器已經在跑，會先關掉再重新開啟。關掉這個網頁分頁後，伺服器會跟著停止。

網頁檔在 `static/`。改完直接再雙擊即可，不用重新打包。這台電腦使用 Windows 自帶的 PowerShell，不用另外安裝 Python。

請用這個網址開啟。直接雙擊 `index.html` 時，瀏覽器會擋掉部分腳本。

若要在終端機預覽，也可以在專案目錄執行 `python serve.py`。

## 辦公室共用

把 `static/` 放到公司內網能用瀏覽器打開的位置。同事開的是網址，不是共用同一份報銷檔；每個人的明細只留在自己的瀏覽器。

## 匯出格式說明

### Excel

- 工作表名稱：`Form`
- 標題：`MONTHLY EXPENSES - {月份} {年份} - {員工姓名}`
- 欄位：`#` / `date` / `event` / `invoice number` / `category` / `amount (in local currency 1)` / `amount (in EUR currency 2)`
- `#` 欄使用 `=ROW()-2` 公式，與 PDF 憑證編號對應

### PDF

- 每張憑證獨立一頁
- 每張憑證左上角顯示對應 #index
- 圖片縮放以適配版面，放在頁面內容區中央

### Word

- 每張憑證獨立一頁，左上角為編號，下方為憑證圖

### 個別憑證圖檔

- 在卡片縮圖或放大預覽圖上按右鍵
- 選單可選擇「儲存為 PNG」或「儲存為 JPG」

## 技術棧

- 網頁：HTML / CSS / JavaScript
- 匯出：ExcelJS、pdf-lib、JSZip（放在 `static/vendor/`，不需連外網）
- 拖曳排序與文字辨識仍使用 jsDelivr 上的 SortableJS、Tesseract.js
