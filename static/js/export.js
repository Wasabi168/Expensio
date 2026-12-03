const MONTHS_FULL = [
  "January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December",
];
const MONTHS_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

const PDF_PAGE_WIDTH = 612;
const PDF_PAGE_HEIGHT = 792;
const PDF_MARGIN = 72;
const PDF_BADGE_WIDTH = 52;
const PDF_BADGE_HEIGHT = 44;
const PDF_INDEX_FONT_SIZE = 24;
const PDF_HELV_ASCENDER = 1.075;
const PDF_TARGET_DPI = 200;
const JPEG_QUALITY = 0.95;

const WORD_PAGE_WIDTH_IN = 8.5;
const WORD_PAGE_HEIGHT_IN = 11;
const WORD_MARGIN_IN = 1;
const WORD_BADGE_RESERVED_IN = 0.55;
const WORD_CONTENT_WIDTH_IN = WORD_PAGE_WIDTH_IN - WORD_MARGIN_IN * 2;
const WORD_CONTENT_HEIGHT_IN = WORD_PAGE_HEIGHT_IN - WORD_MARGIN_IN * 2;
const WORD_MAX_IMAGE_HEIGHT_IN = WORD_CONTENT_HEIGHT_IN - WORD_BADGE_RESERVED_IN;

function requireExportLibraries() {
  if (typeof ExcelJS === "undefined" || typeof PDFLib === "undefined" || typeof JSZip === "undefined") {
    throw new Error("匯出元件載入失敗。請用網址開啟此頁面，不要直接雙擊 HTML 檔。");
  }
}

function parseReportDate(value) {
  const match = String(value || "").match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) throw new Error("日期格式不正確");
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(year, month - 1, day);
  if (date.getFullYear() !== year || date.getMonth() !== month - 1 || date.getDate() !== day) {
    throw new Error("日期格式不正確");
  }
  return { year, month, day, date };
}

function reportMonthTitle(dateStr, employeeName) {
  const { year, month } = parseReportDate(dateStr);
  const label = `${MONTHS_FULL[month - 1]} ${year}`;
  const name = String(employeeName || "").trim();
  if (name) return `MONTHLY EXPENSES - ${label} - ${name}`;
  return `MONTHLY EXPENSES - ${label}`;
}

function buildReportFilename(dateStr, employeeName, extension) {
  const { year, month } = parseReportDate(dateStr);
  const safeName = String(employeeName || "").replace(/[\\/:*?"<>|]/g, "_").trim();
  const base = extension === "xlsx"
    ? `${MONTHS_ABBR[month - 1]} ${year} - Expense Report`
    : `${MONTHS_ABBR[month - 1]} ${year} - Expense Document`;
  if (safeName) return `${base} - ${safeName}.${extension}`;
  return `${base}.${extension}`;
}

function assertExpenses(expenses) {
  if (!expenses?.length) throw new Error("至少需要一筆費用");
}

function assertExpenseImages(expenses) {
  assertExpenses(expenses);
  const missing = [];
  expenses.forEach((item, index) => {
    if (!item.image) missing.push(index + 1);
  });
  if (missing.length) throw new Error(`第 ${missing.join("、")} 筆缺少憑證圖片`);
}

function expenseAmountValue(amount) {
  if (typeof amount === "string" && amount.startsWith("=")) {
    // Keep this local: app.js also uses AMOUNT_FORMULA_PATTERN in shared classic-script scope.
    const amountFormulaPattern = /^=\d+(?:\.\d+)?\*\d+(?:\.\d+)?$/;
    if (!amountFormulaPattern.test(amount)) {
      throw new Error("公式格式須為 =數字*數字（例如 =34.1*9）");
    }
    const formula = amount.slice(1);
    const [left, right] = formula.split("*");
    return {
      formula,
      result: Number(left) * Number(right),
    };
  }
  const numeric = Number(amount);
  if (Number.isNaN(numeric)) throw new Error("金額格式不正確");
  return numeric;
}

function loadImageElement(src) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.onload = () => resolve(image);
    image.onerror = () => reject(new Error("無法讀取圖片格式，請改用 JPG 或 PNG"));
    image.src = src;
  });
}

function canvasToBlob(canvas, mimeType, quality) {
  return new Promise((resolve, reject) => {
    const callback = (blob) => {
      if (!blob) {
        reject(new Error("無法產生圖片檔案"));
        return;
      }
      resolve(blob);
    };
    if (mimeType === "image/jpeg") {
      canvas.toBlob(callback, mimeType, quality ?? JPEG_QUALITY);
    } else {
      canvas.toBlob(callback, mimeType);
    }
  });
}

function canvasToJpegBytes(canvas) {
  return canvasToBlob(canvas, "image/jpeg", JPEG_QUALITY).then(async (blob) => (
    new Uint8Array(await blob.arrayBuffer())
  ));
}

function drawImageToJpeg(image, width, height) {
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d");
  context.fillStyle = "#ffffff";
  context.fillRect(0, 0, width, height);
  context.drawImage(image, 0, 0, width, height);
  return canvasToJpegBytes(canvas);
}

async function generateExpenseWorkbook(payload) {
  requireExportLibraries();
  const expenses = payload?.expenses || [];
  assertExpenses(expenses);

  const report = parseReportDate(expenses[0].date);
  const workbook = new ExcelJS.Workbook();
  workbook.calcProperties.fullCalcOnLoad = true;
  const sheet = workbook.addWorksheet("Form");

  const thin = { style: "thin" };
  const allBorders = { top: thin, left: thin, bottom: thin, right: thin };
  const grayFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9D9D9" } };
  const headerFont = { name: "Arial", size: 10 };
  const dataFont = { name: "Arial", size: 10 };
  const sumFont = { name: "Arial", size: 10, bold: true };
  const center = { horizontal: "center", vertical: "top", wrapText: true };
  const leftWrap = { horizontal: "left", vertical: "top", wrapText: true };
  const ntdFormat = '[$NT$-404]#,##0';
  const eurFormat = '[$€-407]#,##0';

  sheet.mergeCells("A1:G1");
  const titleCell = sheet.getCell("A1");
  titleCell.value = reportMonthTitle(expenses[0].date, payload.employee_name);
  titleCell.font = { name: "Arial", size: 12, bold: true };
  titleCell.alignment = { horizontal: "center", vertical: "center" };

  const headers = [
    "#",
    "date",
    "event",
    "invoice number",
    "category",
    "amount\n(in local currency 1)",
    "amount\n(in EUR currency 2)",
  ];
  headers.forEach((header, index) => {
    const cell = sheet.getCell(2, index + 1);
    cell.value = header;
    cell.font = headerFont;
    cell.alignment = center;
    cell.border = allBorders;
    cell.fill = grayFill;
  });

  const dataStartRow = 3;
  expenses.forEach((expense, index) => {
    const rowNumber = dataStartRow + index;
    const parsed = parseReportDate(expense.date);
    const amount = expenseAmountValue(expense.amount);
    const isEur = expense.amount_currency === "EUR";
    const values = [
      { formula: "ROW()-2" },
      parsed.date,
      expense.content || "",
      expense.invoice_number || "NA",
      expense.category || "Meal",
      isEur ? null : amount,
      isEur ? amount : null,
    ];

    values.forEach((value, columnIndex) => {
      const column = columnIndex + 1;
      const cell = sheet.getCell(rowNumber, column);
      cell.value = value;
      cell.font = dataFont;
      cell.border = allBorders;
      cell.alignment = column === 3 ? leftWrap : center;
      if (column === 2) cell.numFmt = "mm-dd-yy";
      if (column === 6 && value != null) cell.numFmt = ntdFormat;
      if (column === 7 && value != null) cell.numFmt = eurFormat;
    });
  });

  const dataEndRow = dataStartRow + expenses.length - 1;
  const sumRow = dataEndRow + 1;
  const ntdSum = sheet.getCell(sumRow, 6);
  ntdSum.value = { formula: `SUM(F${dataStartRow}:F${dataEndRow})` };
  ntdSum.font = sumFont;
  ntdSum.border = allBorders;
  ntdSum.fill = grayFill;
  ntdSum.numFmt = ntdFormat;

  const eurSum = sheet.getCell(sumRow, 7);
  eurSum.value = { formula: `SUM(G${dataStartRow}:G${dataEndRow})` };
  eurSum.font = sumFont;
  eurSum.border = allBorders;
  eurSum.fill = grayFill;
  eurSum.numFmt = eurFormat;

  const legendRow = sumRow + 2;
  sheet.getCell(legendRow, 3).value = "\\";
  sheet.getCell(legendRow + 1, 3).value = "category: Transportation, office, Meal, exhibition, postage, hotel";

  [3, 11.42578125, 74.42578125, 14.7109375, 18, 13.28515625, 14.7109375].forEach((width, index) => {
    sheet.getColumn(index + 1).width = width;
  });
  sheet.getRow(1).height = 15.75;
  sheet.getRow(2).height = 38.25;

  const buffer = await workbook.xlsx.writeBuffer();
  return new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}

function ptsToPx(points) {
  return Math.max(1, Math.floor(points * PDF_TARGET_DPI / 72));
}

async function preparePdfImage(dataUrl, maxWidthPts, maxHeightPts) {
  const image = await loadImageElement(dataUrl);
  const maxPxW = ptsToPx(maxWidthPts);
  const maxPxH = ptsToPx(maxHeightPts);
  const scale = Math.min(maxPxW / image.width, maxPxH / image.height, 1);
  const width = scale < 1 ? Math.max(1, Math.floor(image.width * scale)) : image.width;
  const height = scale < 1 ? Math.max(1, Math.floor(image.height * scale)) : image.height;
  const bytes = await drawImageToJpeg(image, width, height);
  return { bytes, width, height };
}

function fitRect(imageWidth, imageHeight, areaWidth, areaHeight) {
  const imageRatio = imageWidth / imageHeight;
  const areaRatio = areaWidth / areaHeight;
  let width = areaWidth;
  let height = areaHeight;
  if (imageRatio > areaRatio) {
    height = areaWidth / imageRatio;
  } else {
    width = areaHeight * imageRatio;
  }
  return { width, height };
}

async function generateExpensePdf(expenses) {
  requireExportLibraries();
  assertExpenseImages(expenses);

  const { PDFDocument, StandardFonts, rgb } = PDFLib;
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const imageWidthPts = PDF_PAGE_WIDTH - PDF_MARGIN * 2;
  const imageTop = PDF_MARGIN + PDF_BADGE_HEIGHT + 10;
  const imageHeightPts = PDF_PAGE_HEIGHT - PDF_MARGIN - imageTop;

  for (let index = 0; index < expenses.length; index += 1) {
    const page = pdf.addPage([PDF_PAGE_WIDTH, PDF_PAGE_HEIGHT]);
    const badgeBottom = PDF_PAGE_HEIGHT - PDF_MARGIN - PDF_BADGE_HEIGHT;
    page.drawRectangle({
      x: PDF_MARGIN,
      y: badgeBottom,
      width: PDF_BADGE_WIDTH,
      height: PDF_BADGE_HEIGHT,
      borderColor: rgb(0.85, 0.85, 0.85),
      borderWidth: 0.5,
      color: rgb(0.95, 0.95, 0.95),
    });

    const label = String(index + 1);
    const textWidth = font.widthOfTextAtSize(label, PDF_INDEX_FONT_SIZE);
    page.drawText(label, {
      x: PDF_MARGIN + (PDF_BADGE_WIDTH - textWidth) / 2,
      y: PDF_PAGE_HEIGHT - PDF_MARGIN - PDF_INDEX_FONT_SIZE * PDF_HELV_ASCENDER,
      size: PDF_INDEX_FONT_SIZE,
      font,
      color: rgb(0, 0, 0),
    });

    const prepared = await preparePdfImage(expenses[index].image, imageWidthPts, imageHeightPts);
    const embedded = await pdf.embedJpg(prepared.bytes);
    const fitted = fitRect(prepared.width, prepared.height, imageWidthPts, imageHeightPts);
    const imageX = PDF_MARGIN + (imageWidthPts - fitted.width) / 2;
    const imageTopY = PDF_PAGE_HEIGHT - imageTop;
    page.drawImage(embedded, {
      x: imageX,
      y: imageTopY - fitted.height - (imageHeightPts - fitted.height) / 2,
      width: fitted.width,
      height: fitted.height,
    });
  }

  const bytes = await pdf.save();
  return new Blob([bytes], { type: "application/pdf" });
}

async function prepareWordImage(dataUrl) {
  const image = await loadImageElement(dataUrl);
  let widthIn = image.width / 96;
  let heightIn = image.height / 96;
  const scale = Math.min(WORD_CONTENT_WIDTH_IN / widthIn, WORD_MAX_IMAGE_HEIGHT_IN / heightIn, 1);
  let width = image.width;
  let height = image.height;
  if (scale < 1) {
    width = Math.max(1, Math.floor(image.width * scale));
    height = Math.max(1, Math.floor(image.height * scale));
    widthIn *= scale;
    heightIn *= scale;
  }
  const bytes = await drawImageToJpeg(image, width, height);
  return { bytes, widthIn, heightIn };
}

function inchesToEmu(inches) {
  return Math.round(inches * 914400);
}

function wordDrawingXml(relationId, docId, widthIn, heightIn) {
  const cx = inchesToEmu(widthIn);
  const cy = inchesToEmu(heightIn);
  return `
<w:drawing>
  <wp:inline distT="0" distB="0" distL="0" distR="0">
    <wp:extent cx="${cx}" cy="${cy}"/>
    <wp:effectExtent l="0" t="0" r="0" b="0"/>
    <wp:docPr id="${docId}" name="Picture ${docId}"/>
    <wp:cNvGraphicFramePr>
      <a:graphicFrameLocks noChangeAspect="1"/>
    </wp:cNvGraphicFramePr>
    <a:graphic>
      <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:pic>
          <pic:nvPicPr>
            <pic:cNvPr id="${docId}" name="Picture ${docId}"/>
            <pic:cNvPicPr/>
          </pic:nvPicPr>
          <pic:blipFill>
            <a:blip r:embed="${relationId}"/>
            <a:stretch><a:fillRect/></a:stretch>
          </pic:blipFill>
          <pic:spPr>
            <a:xfrm>
              <a:off x="0" y="0"/>
              <a:ext cx="${cx}" cy="${cy}"/>
            </a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          </pic:spPr>
        </pic:pic>
      </a:graphicData>
    </a:graphic>
  </wp:inline>
</w:drawing>`.trim();
}

async function generateExpenseWord(expenses) {
  requireExportLibraries();
  assertExpenseImages(expenses);

  const zip = new JSZip();
  const media = [];
  const paragraphs = [];

  for (let index = 0; index < expenses.length; index += 1) {
    const prepared = await prepareWordImage(expenses[index].image);
    const relationId = `rId${index + 1}`;
    media.push({ relationId, bytes: prepared.bytes });
    const pageBreak = index > 0 ? "<w:pageBreakBefore/>" : "";
    paragraphs.push(`
<w:p>
  <w:pPr><w:keepLines/>${pageBreak}</w:pPr>
  <w:r>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
      <w:b/>
      <w:sz w:val="48"/>
      <w:szCs w:val="48"/>
    </w:rPr>
    <w:t>${index + 1}</w:t>
  </w:r>
  <w:r><w:br/></w:r>
  <w:r>${wordDrawingXml(relationId, index + 1, prepared.widthIn, prepared.heightIn)}</w:r>
</w:p>`.trim());
  }

  const pageWidth = Math.round(WORD_PAGE_WIDTH_IN * 1440);
  const pageHeight = Math.round(WORD_PAGE_HEIGHT_IN * 1440);
  const margin = Math.round(WORD_MARGIN_IN * 1440);
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    ${paragraphs.join("")}
    <w:sectPr>
      <w:pgSz w:w="${pageWidth}" w:h="${pageHeight}"/>
      <w:pgMar w:top="${margin}" w:right="${margin}" w:bottom="${margin}" w:left="${margin}" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const imageRels = media.map((item) => (
    `<Relationship Id="${item.relationId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${item.relationId}.jpeg"/>`
  )).join("");
  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${imageRels}
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`);
  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);
  zip.file("word/document.xml", documentXml);
  zip.file("word/_rels/document.xml.rels", relsXml);
  zip.file("word/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
</w:styles>`);
  media.forEach((item) => {
    zip.file(`word/media/${item.relationId}.jpeg`, item.bytes);
  });

  return zip.generateAsync({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
  });
}
