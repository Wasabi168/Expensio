# Expensio

網頁版費用報銷助手：上傳憑證截圖、填寫明細，一鍵產出 Excel 報表與 PDF 憑證冊。

## 功能

- 拖曳或選擇上傳多張憑證圖片
- 每張圖片填寫：日期、內容 (event)、Invoice Number、種類 (category)、金額
- 匯出 Excel（格式對應 Precitec 月報表範本）
- 匯出 PDF 憑證冊（每張圖片標示 #index，與 Excel 的 # 欄一致）
- 一次匯出 Excel + PDF（ZIP 壓縮檔）

## 安裝與啟動

```bash
cd c:\Alex\python\Expensio
python -m pip install -r requirements.txt
python run.py
```

瀏覽器開啟：http://127.0.0.1:8000

## 匯出格式說明

### Excel

- 工作表名稱：`Form`
- 標題：`MONTHLY EXPENSES - {月份} {年份} - {員工姓名}`
- 欄位：`#` / `date` / `event` / `invoice number` / `category` / `amount (in local currency 1)` / `amount (in EUR currency 2)`
- `#` 欄使用 `=ROW()-2` 公式，與 PDF 憑證編號對應

### PDF

- 每張憑證獨立一頁，大圖清晰顯示（200 DPI）
- 每張憑證左上角顯示對應 #index
- 圖片自動縮放以適配版面

## 技術棧

- 後端：FastAPI + openpyxl + PyMuPDF + Pillow
- 前端：HTML / CSS / JavaScript
