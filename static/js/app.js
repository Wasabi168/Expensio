const expenses = [];
let idCounter = 0;
let pdfPreviewBlobUrl = null;
let comparePdfDoc = null;
let comparePdfRenderId = 0;
let comparePdfRenderTask = null;
let comparePreviewRequestId = 0;

const uploadSection = document.getElementById("uploadSection");
const dropzone = document.getElementById("dropzone");
const fileInput = document.getElementById("fileInput");
const pasteImageBtn = document.getElementById("pasteImageBtn");
const pasteImageFloatBtn = document.getElementById("pasteImageFloatBtn");
const expensesSection = document.querySelector(".expenses-section");
const expenseList = document.getElementById("expenseList");
const emptyState = document.getElementById("emptyState");
const expenseCount = document.getElementById("expenseCount");
const footerInfo = document.getElementById("footerInfo");
const employeeName = document.getElementById("employeeName");
const previewExcelBtn = document.getElementById("previewExcel");
const previewPdfBtn = document.getElementById("previewPdf");
const previewCompareBtn = document.getElementById("previewCompare");
const exportExcel = document.getElementById("exportExcel");
const exportPdf = document.getElementById("exportPdf");
const exportWord = document.getElementById("exportWord");
const imageSaveMenu = document.getElementById("imageSaveMenu");
const excelPreview = document.getElementById("excelPreview");
const excelPreviewBody = document.getElementById("excelPreviewBody");
const excelPreviewClose = document.getElementById("excelPreviewClose");
const excelPreviewBackdrop = document.getElementById("excelPreviewBackdrop");
const pdfPreview = document.getElementById("pdfPreview");
const pdfPreviewFrame = document.getElementById("pdfPreviewFrame");
const pdfPreviewLoading = document.getElementById("pdfPreviewLoading");
const pdfPreviewClose = document.getElementById("pdfPreviewClose");
const pdfPreviewBackdrop = document.getElementById("pdfPreviewBackdrop");
const comparePreview = document.getElementById("comparePreview");
const comparePreviewExcel = document.getElementById("comparePreviewExcel");
const comparePreviewPdf = document.getElementById("comparePreviewPdf");
const comparePdfPages = document.getElementById("comparePdfPages");
const comparePreviewLoading = document.getElementById("comparePreviewLoading");
const comparePreviewPanels = document.getElementById("comparePreviewPanels");
const comparePreviewClose = document.getElementById("comparePreviewClose");
const comparePreviewBackdrop = document.getElementById("comparePreviewBackdrop");
const saveDraftBtn = document.getElementById("saveDraft");
const saveDraftToFileBtn = document.getElementById("saveDraftToFile");
const loadDraftBtn = document.getElementById("loadDraft");
const clearDraftBtn = document.getElementById("clearDraft");
const layoutToggleGroup = document.getElementById("layoutToggleGroup");
const sectionDesc = document.getElementById("sectionDesc");
const sortByDateBtn = document.getElementById("sortByDate");
const sortByAmountBtn = document.getElementById("sortByAmount");
const expenseSearchWrap = document.getElementById("expenseSearchWrap");
const expenseSearchBtn = document.getElementById("expenseSearchBtn");
const expenseSearchInput = document.getElementById("expenseSearchInput");
const searchEmptyState = document.getElementById("searchEmptyState");
const searchEmptyQuery = document.getElementById("searchEmptyQuery");
const draftInput = document.getElementById("draftInput");
const imagePreview = document.getElementById("imagePreview");
const imagePreviewStageWrap = document.getElementById("imagePreviewStageWrap");
const imagePreviewStage = document.getElementById("imagePreviewStage");
const imagePreviewImg = document.getElementById("imagePreviewImg");
const imagePreviewCaption = document.getElementById("imagePreviewCaption");
const imagePreviewClose = document.getElementById("imagePreviewClose");
const imagePreviewBackdrop = document.getElementById("imagePreviewBackdrop");
const ocrOverlay = document.getElementById("ocrOverlay");
const runOcrBtn = document.getElementById("runOcrBtn");
const clearOcrBtn = document.getElementById("clearOcrBtn");
const ocrStatus = document.getElementById("ocrStatus");
const imagePreviewSidebar = document.getElementById("imagePreviewSidebar");
const previewFieldDate = document.getElementById("previewFieldDate");
const previewFieldCategory = document.getElementById("previewFieldCategory");
const previewFieldInvoice = document.getElementById("previewFieldInvoice");
const previewFieldAmount = document.getElementById("previewFieldAmount");
const previewFieldContent = document.getElementById("previewFieldContent");
const toast = document.getElementById("toast");
const floatingActions = document.getElementById("floatingActions");
const backToTopBtn = document.getElementById("backToTop");
const template = document.getElementById("expenseCardTemplate");

const DRAFT_VERSION = 1;
const supportsFileSystemAccess =
  typeof window.showOpenFilePicker === "function" && typeof window.showSaveFilePicker === "function";
const DRAFT_PICKER_TYPES = [
  { description: "Expensio 草稿", accept: { "application/json": [".json"] } },
];
let draftFileHandle = null;

const CATEGORY_KEYWORDS = [
  { category: "Transportation", keywords: ["計程車", "高鐵", "台鐵", "捷運", "停車", "taxi", "uber", "交通", "加油", "油資", "客運", "巴士", "mrt", "台灣高鐵", "停車費", "e tag", "etag"] },
  {
    category: "Meal",
    keywords: [
      "餐", "飯", "食", "咖啡", "便當", "lunch", "dinner", "restaurant", "餐廳", "小吃", "早餐", "午餐", "晚餐",
      "麥當勞", "星巴克", "飲料", "飲品", "茶飲", "手搖", "紅茶", "綠茶", "烏龍", "青茶", "拿鐵", "奶茶", "珍奶",
      "波霸", "珍珠", "椰果", "四季春", "金桔", "檸檬", "多多", "梅子", "百香", "芒果", "葡萄", "抹茶", "鮮奶",
      "黑糖", "冰沙", "冰品", "冰淇淋", "火鍋", "麵", "堡", "pizza", "披薩", "炸", "滷", "湯", "粥", "點心", "甜品",
      "美食", "外送", "foodpanda", "uber eats", "肯德基", "kfc", "摩斯", "subway", "提袋",
    ],
  },
  { category: "hotel", keywords: ["旅館", "飯店", "住宿", "hotel", "inn", "motel", "民宿", "房費"] },
  {
    category: "postage",
    keywords: [
      "郵局", "郵資", "宅配", "post", "快遞", "郵寄", "運費", "順豐", "速運", "物流", "托運", "包裹",
      "燃油附加費", "黑貓", "宅急便", "交貨便", "dhl", "fedex", "ups", "國際快遞", "裝運", "快遞費",
    ],
  },
  {
    category: "office",
    keywords: [
      "文具", "列印", "影印", "office", "耗材", "紙張", "用品", "商品", "購物", "材料", "設備", "器材",
      "雜費", "事務用品", "办公", "百貨", "賣場", "3c", "電器", "五金", "清潔用品",
    ],
  },
  { category: "exhibition", keywords: ["展覽", "exhibition", "會展", "展位"] },
  { category: "Telecommunication", keywords: ["電信", "門號", "通話", "telecom", "電話費", "網路", "中華電信", "台灣大哥大", "遠傳"] },
];

const SMART_FIELD_LABELS = {
  date: "日期",
  category: "種類",
  invoice_number: "Invoice Number",
  amount: "金額",
};

const CONTENT_SUGGESTIONS = {
  Meal: "visit customer, dinner",
  Transportation: "visit customer, parking",
  office: "xxx for office",
  exhibition: "xxx for exhibition",
  postage: "send xxx to customer",
  hotel: "hotel stay for visit customer",
  Telecommunication: "Mobile phone expense from xxx to xxx.",
};

const GOOGLE_MAPS_KM_RATE = 9;
const AMOUNT_FORMULA_PATTERN = /^=\d+(?:\.\d+)?\*\d+(?:\.\d+)?$/;
const AMOUNT_NUMBER_PATTERN = /^\d+(?:\.\d+)?$/;
const AMOUNT_CURRENCY_LABELS = {
  NTD: "金額 (NT$)",
  EUR: "金額 (EUR€)",
};

let ocrRunId = 0;
let previewExpense = null;
let previewZoom = 1;
let previewBaseWidth = 0;
let previewPanning = false;
let previewPanLastX = 0;
let previewPanLastY = 0;
const PREVIEW_ZOOM_MIN = 0.5;
const PREVIEW_ZOOM_MAX = 5;
const PREVIEW_ZOOM_FACTOR = 1.1;
let dropzoneHovered = false;
const deletedExpenses = [];
const MAX_UNDO_DELETE = 30;
const recognizeRunIds = new Map();
let autoRecognizeBatch = null;
const LAYOUT_STORAGE_KEY = "expensio-layout-cols";
const THEME_STORAGE_KEY = "expensio-theme";
const themeToggle = document.getElementById("themeToggle");
let currentLayoutCols = 1;
let currentViewMode = "cards";
let expenseListSortable = null;
let activeSortColumn = null;
let sortAsc = true;
let searchQuery = "";

function isTableViewMode() {
  return currentViewMode === "table";
}

function serializeOcrItems(items) {
  return items.map((item) => ({
    text: item.text,
    bbox: {
      x0: item.bbox.x0,
      y0: item.bbox.y0,
      x1: item.bbox.x1,
      y1: item.bbox.y1,
    },
  }));
}

function todayISO() {
  return new Date().toISOString().slice(0, 10);
}

const TOAST_FADE_MS = 350;
const CLIPBOARD_OFFER_MIN_AWAY_MS = 400;
const CLIPBOARD_OFFER_MAX_AWAY_MS = 120000;
const CLIPBOARD_OFFER_DURATION_MS = 8000;

let clipboardPasteOfferActive = false;
let clipboardPasteOfferTimer = null;
let pageLostFocusAt = 0;
let clipboardOfferCheckId = 0;

function clearClipboardPasteOfferTimer() {
  if (clipboardPasteOfferTimer) {
    clearTimeout(clipboardPasteOfferTimer);
    clipboardPasteOfferTimer = null;
  }
}

function hideToast() {
  if (toast.classList.contains("hidden")) return;

  toast.classList.add("is-hiding");
  clearTimeout(showToast.hideTimer);
  showToast.hideTimer = setTimeout(() => {
    toast.classList.add("hidden");
    toast.classList.remove("is-hiding", "offer");
  }, TOAST_FADE_MS);
}

function showToast(message, isError = false, isWarning = false) {
  clearTimeout(showToast.timer);
  clearTimeout(showToast.hideTimer);
  clearClipboardPasteOfferTimer();
  clipboardPasteOfferActive = false;
  clearClipboardPasteOfferAttrs();

  toast.textContent = message;
  toast.classList.toggle("error", isError);
  toast.classList.toggle("warning", isWarning && !isError);
  toast.classList.remove("hidden", "is-hiding", "offer");

  const duration = isError ? 6000 : isWarning ? 5000 : 3500;
  showToast.timer = setTimeout(hideToast, duration);
}

function readFileAsDataURL(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

function compressImage(file, maxWidth = 2400, quality = 0.93) {
  return readFileAsDataURL(file).then(
    (dataUrl) =>
      new Promise((resolve, reject) => {
        const img = new Image();
        img.onload = () => {
          let { width, height } = img;
          if (width > maxWidth) {
            height = Math.round((height * maxWidth) / width);
            width = maxWidth;
          }
          const canvas = document.createElement("canvas");
          canvas.width = width;
          canvas.height = height;
          const ctx = canvas.getContext("2d");
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, width, height);
          ctx.drawImage(img, 0, 0, width, height);
          resolve(canvas.toDataURL("image/jpeg", quality));
        };
        img.onerror = () => reject(new Error("無法讀取圖片，請改用 JPG 或 PNG"));
        img.src = dataUrl;
      })
  );
}

function checkExportLibraries() {
  if (typeof ExcelJS === "undefined" || typeof PDFLib === "undefined" || typeof JSZip === "undefined") {
    showToast("匯出元件載入失敗。請用網址開啟此頁面，不要直接雙擊 HTML 檔。", true);
  }
}

function resolveExpenseAmount(amount) {
  if (typeof amount === "string" && amount.startsWith("=")) {
    const match = amount.match(AMOUNT_FORMULA_PATTERN);
    if (match) {
      const parts = amount.slice(1).split("*");
      return Number(parts[0]) * Number(parts[1]);
    }
    return 0;
  }
  return Number(amount) || 0;
}

function isValidExpenseAmount(amount) {
  if (amount === "" || amount === null || amount === undefined) return false;
  const raw = String(amount).trim();
  if (raw.startsWith("=")) {
    return AMOUNT_FORMULA_PATTERN.test(raw);
  }
  return AMOUNT_NUMBER_PATTERN.test(raw) && !Number.isNaN(Number(raw));
}

function getAmountInputDisplay(expense) {
  if (!expense) return "";
  if (expense.amount_formula) return expense.amount_formula;
  return expense.amount ?? "";
}

/** 輸入時過濾：= 只能在開頭且一次、* 只能一次，其餘僅數字與小數點 */
function sanitizeAmountInput(value) {
  const raw = String(value ?? "");
  let result = "";
  let hasEquals = false;
  let hasStar = false;
  let hasDotInSegment = false;

  for (const ch of raw) {
    if (ch === "=") {
      if (!hasEquals && result.length === 0) {
        result += "=";
        hasEquals = true;
      }
      continue;
    }
    if (ch === "*") {
      if (hasEquals && !hasStar && AMOUNT_NUMBER_PATTERN.test(result.slice(1))) {
        result += "*";
        hasStar = true;
        hasDotInSegment = false;
      }
      continue;
    }
    if (ch === ".") {
      if (hasDotInSegment) continue;
      const segment = hasStar ? result.split("*")[1] || "" : hasEquals ? result.slice(1) : result;
      if (!segment || !/\d$/.test(segment)) continue;
      result += ".";
      hasDotInSegment = true;
      continue;
    }
    if (/\d/.test(ch)) {
      result += ch;
    }
  }
  return result;
}

function getAmountValidationMessage(amount) {
  const raw = String(amount ?? "").trim();
  if (!raw) return "金額不可空白";
  if (raw.startsWith("=")) {
    if (!AMOUNT_FORMULA_PATTERN.test(raw)) {
      return "公式格式須為 =數字*數字（例如 =34.1*9）";
    }
    return "";
  }
  if (!isValidExpenseAmount(raw)) return "金額格式不正確";
  return "";
}

function bindAmountFieldInput(amountInput, getExpense, options = {}) {
  if (!amountInput || amountInput.dataset.amountBound === "1") return;
  amountInput.dataset.amountBound = "1";
  const { afterChange } = options;

  amountInput.addEventListener("input", (e) => {
    const expense = getExpense?.();
    if (!expense) return;
    const sanitized = sanitizeAmountInput(e.target.value);
    if (sanitized !== e.target.value) {
      e.target.value = sanitized;
    }
    expense.amount = sanitized;
    delete expense.amount_formula;
    afterChange?.(expense);
  });

  amountInput.addEventListener("blur", (e) => {
    const expense = getExpense?.();
    if (!expense) return;
    const value = String(e.target.value ?? "").trim();
    if (value !== e.target.value) {
      e.target.value = value;
      expense.amount = value;
    }
    if (!value.startsWith("=")) return;
    const error = getAmountValidationMessage(value);
    if (error) showToast(error, true);
  });
}

function getExpenseAmountCurrency(expense) {
  return expense?.amount_currency === "EUR" ? "EUR" : "NTD";
}

function getExpenseTotalsByCurrency(items) {
  let totalNtd = 0;
  let totalEur = 0;
  for (const item of items) {
    const amount = resolveExpenseAmount(item.amount_formula || item.amount);
    if (getExpenseAmountCurrency(item) === "EUR") {
      totalEur += amount;
    } else {
      totalNtd += amount;
    }
  }
  return { totalNtd, totalEur };
}

function formatFooterTotalsText(count, items) {
  const { totalNtd, totalEur } = getExpenseTotalsByCurrency(items);
  const hasEur = items.some((item) => getExpenseAmountCurrency(item) === "EUR");
  if (!hasEur) {
    return `共 ${count} 筆，合計 NT$ ${totalNtd.toLocaleString()}`;
  }
  const hasNtd = items.some((item) => getExpenseAmountCurrency(item) !== "EUR");
  if (hasNtd) {
    return `共 ${count} 筆，合計 NT$ ${totalNtd.toLocaleString()}、EUR€ ${totalEur.toLocaleString()}`;
  }
  return `共 ${count} 筆，合計 EUR€ ${totalEur.toLocaleString()}`;
}

function getAmountCurrencyLabel(currency) {
  return AMOUNT_CURRENCY_LABELS[currency === "EUR" ? "EUR" : "NTD"];
}

function toggleExpenseAmountCurrency(expense) {
  expense.amount_currency = getExpenseAmountCurrency(expense) === "EUR" ? "NTD" : "EUR";
  return expense.amount_currency;
}

function updateAmountCurrencyLabelInContainer(container, currency) {
  const label = container?.querySelector(".field-amount-label");
  if (!label) return;
  label.textContent = getAmountCurrencyLabel(currency);
  label.dataset.currency = currency;
}

function syncAmountCurrencyForExpense(expense) {
  const currency = getExpenseAmountCurrency(expense);
  updateAmountCurrencyLabelInContainer(getExpenseCard(expense), currency);
  if (previewExpense?.id === expense.id) {
    updateAmountCurrencyLabelInContainer(imagePreviewSidebar, currency);
  }
}

function bindAmountCurrencyToggle(container, getExpense) {
  const label = container?.querySelector(".field-amount-label");
  if (!label || label.dataset.currencyToggleBound === "1") return;
  label.dataset.currencyToggleBound = "1";
  label.classList.add("field-amount-label-toggle");
  label.title = "雙擊切換幣別";
  label.addEventListener("dblclick", (e) => {
    e.preventDefault();
    const expense = getExpense();
    if (!expense) return;
    const currency = toggleExpenseAmountCurrency(expense);
    syncAmountCurrencyForExpense(expense);
    showToast(currency === "EUR" ? "已切換為 EUR€" : "已切換為 NT$");
    updateUI();
  });
}

function updateUI() {
  const count = expenses.length;
  updateExpenseCountBadge();
  updateSearchEmptyState();
  emptyState.classList.toggle("hidden", count > 0);
  if (uploadSection) {
    uploadSection.hidden = count > 0;
    uploadSection.classList.toggle("hidden", count > 0);
  }

  footerInfo.textContent = formatFooterTotalsText(count, expenses);

  const hasItems = count > 0;
  const allHaveImages = hasItems && expenses.every((item) => item.image);
  previewExcelBtn.disabled = !hasItems;
  previewPdfBtn.disabled = !allHaveImages;
  previewCompareBtn.disabled = !allHaveImages;
  exportExcel.disabled = !hasItems;
  exportPdf.disabled = !hasItems;
  exportWord.disabled = !hasItems;
  saveDraftBtn.disabled = !hasItems;
  clearDraftBtn.disabled = !hasItems;
  updateDraftFileUI();
  sortByDateBtn.disabled = count < 2 || isTableViewMode();
  sortByAmountBtn.disabled = count < 2 || isTableViewMode();
  sortByDateBtn.classList.toggle("hidden", isTableViewMode());
  sortByAmountBtn.classList.toggle("hidden", isTableViewMode());
  expenseSearchBtn.disabled = !hasItems;
  expenseSearchInput.disabled = !hasItems;
  applyExpenseSearchFilter();
}

function getNormalizedSearchQuery() {
  return searchQuery.trim().toLowerCase();
}

function isSearchActive() {
  return getNormalizedSearchQuery().length > 0;
}

function getExpenseSearchText(expense, index) {
  const parts = [
    String(index + 1),
    expense.date || "",
    formatExcelPreviewDate(expense.date),
    expense.category || "",
    expense.invoice_number || "",
    expense.content || "",
    String(expense.amount ?? ""),
    expense.amount_formula || "",
    getExcelAmountDisplay(expense),
  ];
  return parts.join(" ").toLowerCase();
}

function expenseMatchesSearch(expense, index) {
  const query = getNormalizedSearchQuery();
  if (!query) return true;
  return getExpenseSearchText(expense, index).includes(query);
}

function getSearchFilteredExpenses() {
  if (!isSearchActive()) return expenses;
  return expenses.filter((expense, index) => expenseMatchesSearch(expense, index));
}

function updateExpenseCountBadge() {
  const total = expenses.length;
  if (!total || !isSearchActive()) {
    expenseCount.textContent = String(total);
    return;
  }
  const visible = getSearchFilteredExpenses().length;
  expenseCount.textContent = visible === total ? String(total) : `${visible} / ${total}`;
}

function updateSearchEmptyState() {
  if (!searchEmptyState) return;
  const total = expenses.length;
  const query = getNormalizedSearchQuery();
  const show = total > 0 && query && getSearchFilteredExpenses().length === 0;
  searchEmptyState.classList.toggle("hidden", !show);
  if (searchEmptyQuery) {
    searchEmptyQuery.textContent = searchQuery.trim();
  }
}

function applyExpenseSearchFilter() {
  expenseSearchWrap?.classList.toggle("has-value", isSearchActive());

  if (isTableViewMode()) {
    if (expenses.length) {
      renderExpenseListTable();
    }
  } else {
    expenses.forEach((expense, index) => {
      const card = getExpenseCard(expense);
      if (!card) return;
      card.classList.toggle("is-search-hidden", !expenseMatchesSearch(expense, index));
    });
  }

  updateExpenseCountBadge();
  updateSearchEmptyState();
}

function resetExpenseSearch() {
  searchQuery = "";
  if (expenseSearchInput) expenseSearchInput.value = "";
}

function initExpenseSearch() {
  expenseSearchBtn?.addEventListener("click", () => {
    if (expenseSearchInput?.disabled) return;
    expenseSearchInput.focus();
  });

  expenseSearchInput?.addEventListener("input", () => {
    searchQuery = expenseSearchInput.value;
    applyExpenseSearchFilter();
  });

  expenseSearchInput?.addEventListener("keydown", (event) => {
    if (event.key !== "Escape") return;
    if (!searchQuery) return;
    event.preventDefault();
    searchQuery = "";
    expenseSearchInput.value = "";
    applyExpenseSearchFilter();
    expenseSearchInput.blur();
  });
}

function applyCardLayoutClasses(cols) {
  const layoutClass = `layout-cols-${cols}`;
  expenseList.classList.remove("layout-cols-1", "layout-cols-2", "layout-cols-3", "layout-cols-4");
  expenseList.classList.add(layoutClass);
  document.body.classList.remove("layout-cols-1", "layout-cols-2", "layout-cols-3", "layout-cols-4");
  document.body.classList.add(layoutClass);
}

function updateViewToggleUI() {
  layoutToggleGroup?.querySelectorAll(".toggle-btn").forEach((btn) => {
    const isTableBtn = btn.dataset.view === "table";
    const isActive = isTableBtn
      ? isTableViewMode()
      : !isTableViewMode() && Number(btn.dataset.cols) === currentLayoutCols;
    btn.classList.toggle("active", isActive);
    btn.setAttribute("aria-pressed", String(isActive));
  });
}

function updateSectionDesc() {
  if (!sectionDesc) return;
  sectionDesc.textContent = isTableViewMode()
    ? "版面與匯出報表相同；雙擊 event 欄可編輯，點擊欄位標題可排序。其他欄位請切回卡片檢視"
    : "每筆的 #index 會與 Excel 及 PDF 憑證編號一致；可將圖片或草稿檔拖曳到頁面任意處，放於兩筆明細之間即可插入該位置";
}

function saveViewPreference() {
  try {
    localStorage.setItem(
      LAYOUT_STORAGE_KEY,
      isTableViewMode() ? "table" : String(currentLayoutCols)
    );
  } catch {
    // ignore storage errors
  }
}

function renderAllExpenseCards() {
  expenseList.innerHTML = "";
  for (const expense of expenses) {
    createExpenseCard(expense);
  }
}

function setViewMode(mode, { silent = false, cols = currentLayoutCols } = {}) {
  const nextMode = mode === "table" ? "table" : "cards";
  if (nextMode === currentViewMode && (nextMode === "table" || cols === currentLayoutCols)) {
    return;
  }

  if (nextMode === "table") {
    if (!isTableViewMode()) {
      syncExpensesFromDom();
    }
    currentViewMode = "table";
    destroyExpenseListSortable();
    expenseList.classList.remove("layout-cols-1", "layout-cols-2", "layout-cols-3", "layout-cols-4");
    expenseList.classList.add("view-mode-table");
    document.body.classList.remove("layout-cols-1", "layout-cols-2", "layout-cols-3", "layout-cols-4");
    renderExpenseListTable();
  } else {
    currentViewMode = "cards";
    currentLayoutCols = [1, 2, 3, 4].includes(cols) ? cols : 1;
    expenseList.classList.remove("view-mode-table");
    renderAllExpenseCards();
    applyCardLayoutClasses(currentLayoutCols);
    destroyExpenseListSortable();
    initExpenseListSortable();
  }

  updateViewToggleUI();
  updateSectionDesc();
  saveViewPreference();
  updateSortButtonsUI();
  updateUI();

  if (!silent) {
    showToast(isTableViewMode() ? "已切換為表格檢視" : `已切換為 ${currentLayoutCols} 欄顯示`);
  }
}

function setLayoutCols(cols, { silent = false } = {}) {
  const n = Number(cols);
  if (![1, 2, 3, 4].includes(n)) return;

  if (isTableViewMode()) {
    setViewMode("cards", { silent, cols: n });
    return;
  }

  if (n === currentLayoutCols) return;

  currentLayoutCols = n;
  applyCardLayoutClasses(n);
  updateViewToggleUI();
  saveViewPreference();

  if (!silent) {
    showToast(`已切換為 ${n} 欄顯示`);
  }
}

function loadLayoutPreference() {
  try {
    const saved = localStorage.getItem(LAYOUT_STORAGE_KEY);
    if (saved === "table") {
      setViewMode("table", { silent: true });
      return;
    }
    if (saved && [1, 2, 3, 4].includes(Number(saved))) {
      setLayoutCols(Number(saved), { silent: true });
      return;
    }
  } catch {
    // ignore storage errors
  }
  setLayoutCols(1, { silent: true });
}

function getPreferredTheme() {
  try {
    const saved = localStorage.getItem(THEME_STORAGE_KEY);
    if (saved === "light" || saved === "dark") return saved;
  } catch {
    // ignore storage errors
  }
  return window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
}

function updateThemeToggleUi(theme) {
  const isDark = theme === "dark";
  const nextLabel = isDark ? "切換為淺色主題" : "切換為深色主題";
  themeToggle?.setAttribute("aria-label", nextLabel);
  themeToggle?.setAttribute("title", nextLabel);
  themeToggle?.querySelector(".theme-icon-light")?.classList.toggle("hidden", isDark);
  themeToggle?.querySelector(".theme-icon-dark")?.classList.toggle("hidden", !isDark);
}

function setTheme(theme) {
  const normalized = theme === "dark" ? "dark" : "light";
  document.documentElement.setAttribute("data-theme", normalized);
  updateThemeToggleUi(normalized);
  try {
    localStorage.setItem(THEME_STORAGE_KEY, normalized);
  } catch {
    // ignore storage errors
  }
}

function initTheme() {
  setTheme(document.documentElement.getAttribute("data-theme") || getPreferredTheme());
  themeToggle?.addEventListener("click", () => {
    const current = document.documentElement.getAttribute("data-theme") === "dark" ? "dark" : "light";
    setTheme(current === "dark" ? "light" : "dark");
  });
}

function compareStrings(a, b, asc = true) {
  const strA = String(a ?? "");
  const strB = String(b ?? "");
  if (!strA && !strB) return 0;
  if (!strA) return 1;
  if (!strB) return -1;
  const cmp = strA.localeCompare(strB, undefined, { sensitivity: "base" });
  return asc ? cmp : -cmp;
}

function compareExpensesByDate(a, b, asc = true) {
  const dateA = a.date || "";
  const dateB = b.date || "";
  if (!dateA && !dateB) return a.id - b.id;
  if (!dateA) return 1;
  if (!dateB) return -1;
  const cmp = dateA.localeCompare(dateB);
  if (cmp !== 0) return asc ? cmp : -cmp;
  return a.id - b.id;
}

function compareExpensesByAmount(a, b, asc = true) {
  const amountA = resolveExpenseAmount(a.amount);
  const amountB = resolveExpenseAmount(b.amount);
  const validA = isValidExpenseAmount(a.amount);
  const validB = isValidExpenseAmount(b.amount);
  if (!validA && !validB) return a.id - b.id;
  if (!validA) return 1;
  if (!validB) return -1;
  if (amountA !== amountB) return asc ? amountA - amountB : amountB - amountA;
  return a.id - b.id;
}

function compareExpensesByAmountNtd(a, b, asc = true) {
  const aIsEur = getExpenseAmountCurrency(a) === "EUR";
  const bIsEur = getExpenseAmountCurrency(b) === "EUR";
  if (aIsEur && bIsEur) return a.id - b.id;
  if (aIsEur) return 1;
  if (bIsEur) return -1;
  return compareExpensesByAmount(a, b, asc);
}

function compareExpensesByAmountEur(a, b, asc = true) {
  const aIsEur = getExpenseAmountCurrency(a) === "EUR";
  const bIsEur = getExpenseAmountCurrency(b) === "EUR";
  if (!aIsEur && !bIsEur) return a.id - b.id;
  if (!aIsEur) return 1;
  if (!bIsEur) return -1;
  return compareExpensesByAmount(a, b, asc);
}

function compareExpensesByIndex(a, b, asc = true) {
  return asc ? a.id - b.id : b.id - a.id;
}

const SORT_COLUMN_LABELS = {
  index: "#",
  date: "日期",
  event: "內容",
  invoice: "Invoice Number",
  category: "種類",
  amountNtd: "台幣金額",
  amountEur: "歐元金額",
};

function getExpenseCompareFn(column, asc) {
  switch (column) {
    case "index":
      return (a, b) => compareExpensesByIndex(a, b, asc);
    case "date":
      return (a, b) => compareExpensesByDate(a, b, asc);
    case "event":
      return (a, b) => {
        const cmp = compareStrings(a.content, b.content, asc);
        return cmp !== 0 ? cmp : a.id - b.id;
      };
    case "invoice":
      return (a, b) => {
        const cmp = compareStrings(a.invoice_number, b.invoice_number, asc);
        return cmp !== 0 ? cmp : a.id - b.id;
      };
    case "category":
      return (a, b) => {
        const cmp = compareStrings(a.category, b.category, asc);
        return cmp !== 0 ? cmp : a.id - b.id;
      };
    case "amountNtd":
      return (a, b) => compareExpensesByAmountNtd(a, b, asc);
    case "amountEur":
      return (a, b) => compareExpensesByAmountEur(a, b, asc);
    default:
      return (a, b) => a.id - b.id;
  }
}

function applyExpenseOrder(compareFn) {
  if (!isTableViewMode()) {
    syncExpensesFromDom();
  }
  expenses.sort(compareFn);

  if (isTableViewMode()) {
    renderExpenseListTable();
  } else {
    for (const expense of expenses) {
      const card = getExpenseCard(expense);
      if (card) expenseList.appendChild(card);
    }
    reindexCards();
  }
}

function updateSortButtonUI(btn, active, asc, { inactiveTitle, ascTitle, descTitle }) {
  const iconWrap = btn.querySelector(".sort-dir-icon");
  const ascIcon = btn.querySelector(".sort-dir-asc");
  const descIcon = btn.querySelector(".sort-dir-desc");
  if (!iconWrap || !ascIcon || !descIcon) return;

  iconWrap.classList.toggle("hidden", !active);
  ascIcon.classList.toggle("hidden", !active || !asc);
  descIcon.classList.toggle("hidden", !active || asc);
  btn.title = active ? (asc ? ascTitle : descTitle) : inactiveTitle;
}

function updateSortButtonsUI() {
  updateSortButtonUI(sortByDateBtn, activeSortColumn === "date", sortAsc, {
    inactiveTitle: "依日期排序（點擊：舊→新）",
    ascTitle: "依日期由舊到新排序",
    descTitle: "依日期由新到舊排序",
  });
  updateSortButtonUI(sortByAmountBtn, activeSortColumn === "amountNtd", sortAsc, {
    inactiveTitle: "依金額排序（點擊：低→高）",
    ascTitle: "依金額由低到高排序",
    descTitle: "依金額由高到低排序",
  });
}

function sortExpensesByColumn(column) {
  if (expenses.length < 2) return;

  if (activeSortColumn !== column) {
    activeSortColumn = column;
    sortAsc = true;
  } else {
    sortAsc = !sortAsc;
  }

  applyExpenseOrder(getExpenseCompareFn(column, sortAsc));
  updateSortButtonsUI();

  const label = SORT_COLUMN_LABELS[column] || column;
  showToast(`已按${label}排序（${sortAsc ? "升序" : "降序"}）`);
}

function sortExpensesByDate() {
  sortExpensesByColumn("date");
}

function sortExpensesByAmount() {
  sortExpensesByColumn("amountNtd");
}

function getSortHeaderIndicator(column) {
  if (activeSortColumn !== column) return "";
  return `<span class="sort-indicator" aria-hidden="true">${sortAsc ? "▲" : "▼"}</span>`;
}

function renderExpenseListTable() {
  if (!expenses.length) {
    expenseList.innerHTML = "";
    return;
  }

  const displayExpenses = getSearchFilteredExpenses();
  const title = buildExcelPreviewTitle(expenses[0]?.date || "", employeeName.value);
  const { totalNtd, totalEur } = getExpenseTotalsByCurrency(displayExpenses);

  const sortableHeaders = [
    { key: "index", label: "#" },
    { key: "date", label: "date" },
    { key: "event", label: "event" },
    { key: "invoice", label: "invoice number" },
    { key: "category", label: "category" },
    { key: "amountNtd", label: "amount<br>(in local currency 1)" },
    { key: "amountEur", label: "amount<br>(in EUR currency 2)" },
  ];

  const headerRow = sortableHeaders
    .map(({ key, label }) => {
      const activeClass = activeSortColumn === key ? " sort-active" : "";
      return `<th scope="col" class="sortable-th${activeClass}" data-sort="${key}">${label}${getSortHeaderIndicator(key)}</th>`;
    })
    .join("");

  const dataRows = displayExpenses
    .map((item) => {
      const originalIndex = expenses.indexOf(item);
      const invoice = (item.invoice_number || "NA").trim() || "NA";
      const amountDisplay = escapeHtml(getExcelAmountDisplay(item));
      const isEur = getExpenseAmountCurrency(item) === "EUR";
      return `
        <tr data-expense-id="${item.id}">
          <td class="col-index">${originalIndex + 1}</td>
          <td class="col-date">${escapeHtml(formatExcelPreviewDate(item.date))}</td>
          <td class="col-event" title="雙擊以編輯">${escapeHtml(item.content || "")}</td>
          <td class="col-invoice">${escapeHtml(invoice)}</td>
          <td class="col-category">${escapeHtml(item.category || "Meal")}</td>
          <td class="col-amount">${isEur ? "" : amountDisplay}</td>
          <td class="col-eur">${isEur ? amountDisplay : ""}</td>
        </tr>
      `;
    })
    .join("");

  expenseList.innerHTML = `
    <div class="excel-preview-sheet">
      <table class="excel-preview-table">
        <colgroup>
          <col class="col-index">
          <col class="col-date">
          <col class="col-event">
          <col class="col-invoice">
          <col class="col-category">
          <col class="col-amount">
          <col class="col-eur">
        </colgroup>
        <tbody>
          <tr>
            <td class="excel-preview-title" colspan="7">${escapeHtml(title)}</td>
          </tr>
          <tr>${headerRow}</tr>
          ${dataRows}
          <tr>
            <td colspan="5"></td>
            <td class="col-amount sum-cell">${escapeHtml(totalNtd.toLocaleString("en-US"))}</td>
            <td class="col-eur sum-cell">${totalEur ? escapeHtml(totalEur.toLocaleString("en-US")) : ""}</td>
          </tr>
        </tbody>
      </table>
    </div>
  `;

  expenseList.querySelectorAll(".sortable-th").forEach((th) => {
    th.addEventListener("click", () => {
      const column = th.dataset.sort;
      if (column) sortExpensesByColumn(column);
    });
  });

  bindTableEventEditors();
  updateSearchEmptyState();
}

function autoResizeTableEventInput(textarea) {
  if (!textarea) return;
  textarea.style.height = "auto";
  textarea.style.height = `${Math.max(textarea.scrollHeight, 18)}px`;
}

function exitTableEventEdit(cell, expense, { value, refreshSearch = true } = {}) {
  if (!cell) return;
  if (expense && value !== undefined) {
    expense.content = value ?? "";
  }
  cell.classList.remove("is-editing");
  cell.textContent = expense?.content || "";
  cell.title = "雙擊以編輯";
  if (refreshSearch && isSearchActive()) {
    applyExpenseSearchFilter();
  }
}

function startTableEventEdit(cell) {
  if (!cell || cell.classList.contains("is-editing")) return;

  const row = cell.closest("tr[data-expense-id]");
  const expenseId = Number(row?.dataset.expenseId);
  const expense = expenses.find((item) => item.id === expenseId);
  if (!expense) return;

  const originalValue = expense.content || "";
  cell.classList.add("is-editing");
  cell.title = "";
  cell.innerHTML = "";

  const textarea = document.createElement("textarea");
  textarea.className = "table-event-input";
  textarea.rows = 1;
  textarea.setAttribute("aria-label", "event");
  textarea.placeholder = getContentSuggestion(expense.category || "Meal");
  textarea.value = originalValue;
  cell.appendChild(textarea);

  autoResizeTableEventInput(textarea);
  textarea.focus();
  textarea.setSelectionRange(textarea.value.length, textarea.value.length);

  let finished = false;
  const finish = (nextValue) => {
    if (finished) return;
    finished = true;
    exitTableEventEdit(cell, expense, { value: nextValue });
  };

  textarea.addEventListener("input", () => {
    autoResizeTableEventInput(textarea);
  });

  textarea.addEventListener("blur", () => {
    finish(textarea.value);
  });

  textarea.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      e.preventDefault();
      finish(originalValue);
      return;
    }
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      finish(textarea.value);
      return;
    }
    if (e.key === "Tab" && !e.shiftKey) {
      // 僅填入輸入框，等確認後才寫回 expense
      if (isContentEmpty(textarea.value)) {
        textarea.value = getContentSuggestion(expense.category || "Meal");
      }
      requestAnimationFrame(() => autoResizeTableEventInput(textarea));
    }
  });
}

function bindTableEventEditors() {
  expenseList.querySelectorAll("tr[data-expense-id] td.col-event").forEach((cell) => {
    cell.addEventListener("dblclick", (e) => {
      e.preventDefault();
      e.stopPropagation();
      startTableEventEdit(cell);
    });
  });
}

function reindexCards() {
  const cards = expenseList.querySelectorAll(".expense-card");
  cards.forEach((card, idx) => {
    card.querySelector(".index-num").textContent = idx + 1;
  });
}

function syncExpensesFromDom() {
  const orderedIds = [...expenseList.querySelectorAll(".expense-card")].map((card) =>
    Number(card.dataset.id)
  );
  expenses.sort((a, b) => orderedIds.indexOf(a.id) - orderedIds.indexOf(b.id));
}

let dragPointerY = null;
let stopDragAutoScroll = null;

function enableDragAutoScroll() {
  const edgeSize = 110;
  const topInset = 68;
  const maxSpeed = 30;
  const bottomInset = 92;
  let rafId = null;

  const onPointerMove = (event) => {
    if (typeof event.clientY === "number") {
      dragPointerY = event.clientY;
    }
  };

  const step = () => {
    if (dragPointerY !== null) {
      const viewportHeight = window.innerHeight;
      const scrollEl = document.scrollingElement || document.documentElement;
      let deltaY = 0;

      if (dragPointerY <= topInset + edgeSize) {
        const distance = topInset + edgeSize - dragPointerY;
        deltaY = -maxSpeed * Math.min(1, distance / edgeSize);
      } else if (dragPointerY >= viewportHeight - bottomInset) {
        const over = dragPointerY - (viewportHeight - bottomInset);
        deltaY = maxSpeed * Math.min(1, over / edgeSize);
      }

      if (deltaY !== 0) {
        scrollEl.scrollTop += deltaY;
      }
    }
    rafId = requestAnimationFrame(step);
  };

  document.addEventListener("mousemove", onPointerMove, true);
  document.addEventListener("dragover", onPointerMove, true);
  document.addEventListener("touchmove", onPointerMove, { passive: true, capture: true });
  rafId = requestAnimationFrame(step);

  return () => {
    document.removeEventListener("mousemove", onPointerMove, true);
    document.removeEventListener("dragover", onPointerMove, true);
    document.removeEventListener("touchmove", onPointerMove, true);
    cancelAnimationFrame(rafId);
    dragPointerY = null;
  };
}

function getSortableDragGhost() {
  return document.querySelector("body > .expense-card.sortable-fallback");
}

function applyMultiColumnDragGhostLayout() {
  if (currentLayoutCols <= 1) return;
  const ghost = getSortableDragGhost();
  if (!ghost) return;
  ghost.style.gridTemplateColumns = "1fr";
  const cardIndex = ghost.querySelector(".card-index");
  const cardImage = ghost.querySelector(".card-image");
  const formGrid = ghost.querySelector(".form-grid");
  if (cardIndex) {
    cardIndex.style.flexDirection = "row";
    cardIndex.style.justifyContent = "space-between";
    cardIndex.style.width = "100%";
  }
  if (cardImage) {
    cardImage.style.width = "100%";
    cardImage.style.height = "160px";
  }
  if (formGrid && currentLayoutCols >= 3) {
    formGrid.style.gridTemplateColumns = "1fr";
  }
}

function destroyExpenseListSortable() {
  if (expenseListSortable) {
    expenseListSortable.destroy();
    expenseListSortable = null;
  }
}

function initExpenseListSortable() {
  if (typeof Sortable === "undefined" || isTableViewMode()) return;

  destroyExpenseListSortable();
  expenseListSortable = Sortable.create(expenseList, {
    handle: ".drag-handle",
    animation: 220,
    easing: "cubic-bezier(0.25, 1, 0.5, 1)",
    ghostClass: "sortable-ghost",
    chosenClass: "sortable-chosen",
    dragClass: "sortable-drag",
    forceFallback: true,
    fallbackOnBody: true,
    fallbackTolerance: 5,
    onStart(event) {
      dragPointerY = event.originalEvent?.clientY ?? null;
      stopDragAutoScroll = enableDragAutoScroll();
      applyMultiColumnDragGhostLayout();
      requestAnimationFrame(applyMultiColumnDragGhostLayout);
    },
    onMove(_event, originalEvent) {
      if (originalEvent && typeof originalEvent.clientY === "number") {
        dragPointerY = originalEvent.clientY;
      }
      return true;
    },
    onEnd() {
      stopDragAutoScroll?.();
      stopDragAutoScroll = null;
      syncExpensesFromDom();
      activeSortColumn = null;
      updateSortButtonsUI();
      reindexCards();
    },
  });
}

function getContentSuggestion(category) {
  return CONTENT_SUGGESTIONS[category] || CONTENT_SUGGESTIONS.Meal;
}

function isContentEmpty(value) {
  return !String(value ?? "").trim();
}

function updateContentPlaceholderInContainer(container, category) {
  const contentInput = container?.querySelector(".field-content");
  if (contentInput) {
    contentInput.placeholder = getContentSuggestion(category);
  }
}

function refreshContentPlaceholders(expense) {
  const category = expense.category || "Meal";
  const card = getExpenseCard(expense);
  if (card) updateContentPlaceholderInContainer(card, category);
  if (previewExpense?.id === expense.id) {
    updateContentPlaceholderInContainer(imagePreviewSidebar, category);
  }
}

function applyContentSuggestionIfEmpty(expense, contentInput, peerContainer) {
  if (!isContentEmpty(contentInput.value)) return false;
  const suggestion = getContentSuggestion(expense.category || "Meal");
  expense.content = suggestion;
  contentInput.value = suggestion;
  if (peerContainer) {
    const peerContent = peerContainer.querySelector(".field-content");
    if (peerContent) peerContent.value = suggestion;
  }
  return true;
}

function bindContentTabSuggestion(getExpense, contentInput, getPeerContainer) {
  contentInput.addEventListener("keydown", (e) => {
    if (e.key !== "Tab" || e.shiftKey) return;
    const expense = typeof getExpense === "function" ? getExpense() : getExpense;
    if (!expense) return;
    const peer = typeof getPeerContainer === "function" ? getPeerContainer() : getPeerContainer;
    applyContentSuggestionIfEmpty(expense, contentInput, peer || null);
  });
}

async function copyContentField(textarea) {
  const value = textarea.value;
  if (!value.trim()) {
    showToast("沒有可複製的內容", true);
    return;
  }
  try {
    await navigator.clipboard.writeText(value);
    showToast("已複製內容");
  } catch {
    showToast("複製失敗", true);
  }
}

function bindContentCopyButton(container) {
  const wrap = container?.querySelector(".content-field-wrap");
  if (!wrap) return;
  const textarea = wrap.querySelector(".field-content");
  const btn = wrap.querySelector(".content-copy-btn");
  if (!textarea || !btn || btn.dataset.copyBound === "1") return;
  btn.dataset.copyBound = "1";
  btn.addEventListener("click", async (e) => {
    e.preventDefault();
    await copyContentField(textarea);
  });
}

function syncExpenseFormToContainer(expense, container) {
  if (!container || !expense) return;
  const dateInput = container.querySelector(".field-date");
  const categorySelect = container.querySelector(".field-category");
  const invoiceInput = container.querySelector(".field-invoice");
  const amountInput = container.querySelector(".field-amount");
  const contentInput = container.querySelector(".field-content");
  if (dateInput) dateInput.value = expense.date || "";
  if (categorySelect) categorySelect.value = expense.category || "Meal";
  if (invoiceInput) invoiceInput.value = expense.invoice_number ?? "";
  if (amountInput) amountInput.value = getAmountInputDisplay(expense);
  updateAmountCurrencyLabelInContainer(container, getExpenseAmountCurrency(expense));
  if (contentInput) {
    contentInput.value = expense.content || "";
    updateContentPlaceholderInContainer(container, expense.category || "Meal");
  }
}

function syncExpenseToCard(expense) {
  syncExpenseFormToContainer(expense, getExpenseCard(expense));
}

function initPreviewFormBindings() {
  previewFieldDate.addEventListener("change", (e) => {
    if (!previewExpense) return;
    previewExpense.date = e.target.value;
    syncExpenseToCard(previewExpense);
  });

  previewFieldCategory.addEventListener("change", (e) => {
    if (!previewExpense) return;
    previewExpense.category = e.target.value;
    refreshContentPlaceholders(previewExpense);
    syncExpenseToCard(previewExpense);
  });

  previewFieldInvoice.addEventListener("input", (e) => {
    if (!previewExpense) return;
    previewExpense.invoice_number = e.target.value;
    syncExpenseToCard(previewExpense);
  });

  bindAmountFieldInput(previewFieldAmount, () => previewExpense, {
    afterChange: (expense) => {
      syncExpenseToCard(expense);
      updateUI();
    },
  });

  previewFieldContent.addEventListener("input", (e) => {
    if (!previewExpense) return;
    previewExpense.content = e.target.value;
    syncExpenseToCard(previewExpense);
  });

  bindContentTabSuggestion(
    () => previewExpense,
    previewFieldContent,
    () => (previewExpense ? getExpenseCard(previewExpense) : null)
  );

  bindContentCopyButton(imagePreviewSidebar);
  bindAmountCurrencyToggle(imagePreviewSidebar, () => previewExpense);
}

function openImagePreview(expense, caption = "") {
  previewExpense = expense;
  resetPreviewZoom();
  resetOcrOverlay();
  imagePreviewCaption.textContent = caption;
  syncExpenseFormToContainer(expense, imagePreviewSidebar);
  imagePreview.classList.remove("hidden");
  imagePreview.setAttribute("aria-hidden", "false");
  document.body.style.overflow = "hidden";

  const restoreCachedOcr = async () => {
    if (previewExpense !== expense) return;
    await waitForPreviewImage();
    if (previewExpense !== expense) return;
    if (expense.ocr_lines?.length) {
      renderOcrOverlay(expense.ocr_lines);
      ocrStatus.textContent = `已還原 ${expense.ocr_lines.length} 個文字區塊，雙擊即可複製`;
    }
  };

  imagePreviewImg.onload = () => restoreCachedOcr();
  imagePreviewImg.src = expense.image;
  if (imagePreviewImg.complete) {
    restoreCachedOcr();
  }
}

function closeImagePreview() {
  ocrRunId += 1;
  previewExpense = null;
  resetPreviewZoom();
  resetOcrOverlay();
  imagePreview.classList.add("hidden");
  imagePreview.setAttribute("aria-hidden", "true");
  imagePreviewImg.removeAttribute("src");
  document.body.style.overflow = "";
}

function resetPreviewZoom() {
  stopPreviewPan();
  previewZoom = 1;
  previewBaseWidth = 0;
  imagePreviewImg.style.width = "";
  imagePreviewImg.style.height = "";
  imagePreviewStageWrap.classList.remove("is-zoomed");
}

function refreshPreviewOcrAfterZoom() {
  if (!previewExpense?.ocr_lines?.length || ocrOverlay.classList.contains("hidden")) return;
  renderOcrOverlay(previewExpense.ocr_lines);
}

function setPreviewZoom(nextZoom, anchor) {
  if (!imagePreviewImg.naturalWidth) return;

  const wrap = imagePreviewStageWrap;
  const oldZoom = previewZoom;
  if (oldZoom === 1 || previewBaseWidth <= 0) {
    previewBaseWidth = imagePreviewImg.clientWidth;
  }
  if (previewBaseWidth <= 0) return;

  previewZoom = Math.min(PREVIEW_ZOOM_MAX, Math.max(PREVIEW_ZOOM_MIN, nextZoom));
  if (Math.abs(previewZoom - 1) < 0.05) previewZoom = 1;
  if (Math.abs(previewZoom - oldZoom) < 0.001) return;

  let contentX = 0;
  let contentY = 0;
  if (anchor) {
    contentX = (wrap.scrollLeft + anchor.x) / oldZoom;
    contentY = (wrap.scrollTop + anchor.y) / oldZoom;
  }

  if (previewZoom === 1) {
    resetPreviewZoom();
  } else {
    imagePreviewImg.style.width = `${previewBaseWidth * previewZoom}px`;
    imagePreviewImg.style.height = "auto";
    wrap.classList.add("is-zoomed");
  }

  refreshPreviewOcrAfterZoom();

  if (!anchor) return;
  wrap.scrollLeft = contentX * previewZoom - anchor.x;
  wrap.scrollTop = contentY * previewZoom - anchor.y;
}

function handlePreviewZoomWheel(event) {
  if (!(event.ctrlKey || event.metaKey)) return;
  if (imagePreview.classList.contains("hidden")) return;

  event.preventDefault();
  const factor = event.deltaY < 0 ? PREVIEW_ZOOM_FACTOR : 1 / PREVIEW_ZOOM_FACTOR;
  const rect = imagePreviewStageWrap.getBoundingClientRect();
  setPreviewZoom(previewZoom * factor, {
    x: event.clientX - rect.left,
    y: event.clientY - rect.top,
  });
}

function stopPreviewPan() {
  if (!previewPanning) return;
  previewPanning = false;
  imagePreviewStageWrap.classList.remove("is-panning");
}

function handlePreviewPanStart(event) {
  if (event.button !== 1) return;
  if (imagePreview.classList.contains("hidden")) return;
  if (previewZoom === 1) return;

  event.preventDefault();
  previewPanning = true;
  previewPanLastX = event.clientX;
  previewPanLastY = event.clientY;
  imagePreviewStageWrap.classList.add("is-panning");
}

function handlePreviewPanMove(event) {
  if (!previewPanning) return;
  event.preventDefault();
  const dx = event.clientX - previewPanLastX;
  const dy = event.clientY - previewPanLastY;
  previewPanLastX = event.clientX;
  previewPanLastY = event.clientY;
  imagePreviewStageWrap.scrollLeft -= dx;
  imagePreviewStageWrap.scrollTop -= dy;
}

function handlePreviewPanEnd(event) {
  if (!previewPanning) return;
  if (event && event.button !== 1 && event.type === "mouseup") return;
  stopPreviewPan();
}

function handlePreviewMiddleClick(event) {
  if (event.button !== 1) return;
  event.preventDefault();
}

function resetOcrOverlay() {
  ocrOverlay.innerHTML = "";
  ocrOverlay.classList.add("hidden");
  ocrStatus.textContent = "辨識後雙擊圖片上的區塊即可複製文字";
  ocrStatus.classList.remove("is-active");
  runOcrBtn.disabled = false;
  clearOcrBtn.classList.add("hidden");
  imagePreviewStage.querySelectorAll(".copy-feedback").forEach((el) => el.remove());
}

function clearOcrCache() {
  if (previewExpense) {
    delete previewExpense.ocr_lines;
  }
  resetOcrOverlay();
}

async function copyOcrText(text, hitEl) {
  const value = text.trim();
  if (!value) return;
  await navigator.clipboard.writeText(value);
  showCopyFeedback(value, hitEl);
}

function showCopyFeedback(text, anchorEl) {
  imagePreviewStage.querySelectorAll(".copy-feedback").forEach((el) => el.remove());

  const feedback = document.createElement("div");
  feedback.className = "copy-feedback";

  const label = document.createElement("span");
  label.className = "copy-feedback-label";
  label.textContent = "已複製";

  const content = document.createElement("span");
  content.className = "copy-feedback-text";
  content.textContent = text;

  feedback.append(label, content);
  imagePreviewStage.appendChild(feedback);

  const stageRect = imagePreviewStage.getBoundingClientRect();
  const anchorRect = anchorEl.getBoundingClientRect();
  let top = anchorRect.top - stageRect.top - feedback.offsetHeight - 8;
  const left = anchorRect.left - stageRect.left + anchorRect.width / 2;
  if (top < 0) {
    top = anchorRect.bottom - stageRect.top + 8;
  }

  feedback.style.top = `${top}px`;
  feedback.style.left = `${left}px`;

  requestAnimationFrame(() => feedback.classList.add("visible"));
  setTimeout(() => feedback.classList.add("fade-out"), 1400);
  setTimeout(() => feedback.remove(), 3200);
}

function renderOcrOverlay(items) {
  const { scaleX, scaleY } = getImageDisplayScale();
  ocrOverlay.style.width = `${imagePreviewImg.clientWidth}px`;
  ocrOverlay.style.height = `${imagePreviewImg.clientHeight}px`;
  ocrOverlay.innerHTML = "";

  for (const item of items) {
    const text = item.text?.trim();
    if (!text) continue;

    const { x0, y0, x1, y1 } = item.bbox;
    const hit = document.createElement("button");
    hit.type = "button";
    hit.className = "ocr-hit";
    hit.style.left = `${x0 * scaleX}px`;
    hit.style.top = `${y0 * scaleY}px`;
    hit.style.width = `${Math.max((x1 - x0) * scaleX, 12)}px`;
    hit.style.height = `${Math.max((y1 - y0) * scaleY, 12)}px`;
    hit.title = text;
    hit.setAttribute("aria-label", `雙擊複製：${text}`);

    hit.addEventListener("dblclick", async (event) => {
      event.preventDefault();
      event.stopPropagation();
      hit.classList.add("copied");
      setTimeout(() => hit.classList.remove("copied"), 600);
      try {
        await copyOcrText(text, hit);
      } catch {
        showToast("複製失敗", true);
      }
    });

    ocrOverlay.appendChild(hit);
  }

  ocrOverlay.classList.remove("hidden");
  clearOcrBtn.classList.remove("hidden");
  ocrStatus.classList.add("is-active");
}

async function loadTesseract() {
  if (window.Tesseract) return window.Tesseract;
  throw new Error("OCR 引擎尚未載入，請重新整理頁面");
}

function waitForPreviewImage() {
  return new Promise((resolve) => {
    if (imagePreviewImg.complete && imagePreviewImg.naturalWidth > 0) {
      resolve();
      return;
    }
    imagePreviewImg.onload = () => resolve();
    imagePreviewImg.onerror = () => resolve();
  });
}

function getImageDisplayScale() {
  const img = imagePreviewImg;
  return {
    scaleX: img.clientWidth / img.naturalWidth,
    scaleY: img.clientHeight / img.naturalHeight,
  };
}

function filterOcrWords(words) {
  return (words || []).filter((word) => word.text?.trim() && (word.confidence ?? 0) >= 20);
}

async function recognizeImageWords(imageSrc, onProgress) {
  const Tesseract = await loadTesseract();
  const result = await Tesseract.recognize(imageSrc, "chi_tra+eng", {
    logger: (message) => {
      if (message.status !== "recognizing text") return;
      onProgress?.(Math.round(message.progress * 100));
    },
  });
  return filterOcrWords(result.data.words);
}

async function ensureExpenseOcr(expense, onProgress) {
  if (expense.ocr_lines?.length) {
    return expense.ocr_lines;
  }

  const words = await recognizeImageWords(expense.image, onProgress);
  if (!words.length) {
    throw new Error("未辨識到文字，請改用較清晰的圖片");
  }

  expense.ocr_lines = serializeOcrItems(words);
  return expense.ocr_lines;
}

function getOcrFullText(ocrLines) {
  const parts = ocrLines.map((item) => item.text?.trim()).filter(Boolean);
  return `${parts.join("\n")}\n${parts.join("")}`;
}

function normalizeOcrText(text) {
  return text.replace(/\s+/g, " ");
}

function parseRocDate(match) {
  const rocYear = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  if (rocYear < 1 || rocYear > 200 || month < 1 || month > 12 || day < 1 || day > 31) return null;
  const year = rocYear + 1911;
  return `${year}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
}

function parseSmartDate(text) {
  const normalized = normalizeOcrText(text);

  const isoMatch = normalized.match(/\b(20\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})\s*日?/);
  if (isoMatch) {
    const year = Number(isoMatch[1]);
    const month = Number(isoMatch[2]);
    const day = Number(isoMatch[3]);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return `${year}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
    }
  }

  const rocMatch = normalized.match(/(?:民國\s*)?(\d{2,3})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/);
  if (rocMatch) {
    const parsed = parseRocDate(rocMatch);
    if (parsed) return parsed;
  }

  const slashRoc = normalized.match(/\b(\d{2,3})\/(\d{1,2})\/(\d{1,2})\b/);
  if (slashRoc && Number(slashRoc[1]) >= 100 && Number(slashRoc[1]) <= 200) {
    const parsed = parseRocDate(slashRoc);
    if (parsed) return parsed;
  }

  const dmyMatch = normalized.match(/\b(\d{1,2})[-/.](\d{1,2})[-/.](20\d{2})\b/);
  if (dmyMatch) {
    const month = Number(dmyMatch[1]);
    const day = Number(dmyMatch[2]);
    const year = Number(dmyMatch[3]);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return `${year}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
    }
  }

  return null;
}

function parseSmartInvoiceNumber(text) {
  const normalized = normalizeOcrText(text).toUpperCase();

  const labeled = normalized.match(
    /(?:發票號碼|發票|INVOICE\s*(?:NO|NUMBER)?|統一編號)\s*[:：]?\s*([A-Z]{2})[-\s]?(\d{8})/
  );
  if (labeled) return `${labeled[1]}${labeled[2]}`;

  const matches = [...normalized.matchAll(/\b([A-Z]{2})[-\s]?(\d{8})\b/g)];
  if (matches.length) {
    return `${matches[0][1]}${matches[0][2]}`;
  }

  const loose = normalized.match(/\b([A-Z]{2})(\d{8})\b/);
  if (loose) return `${loose[1]}${loose[2]}`;

  return null;
}

function parseAmountValue(raw) {
  const cleaned = String(raw).replace(/,/g, "").replace(/[^\d.]/g, "");
  if (!cleaned) return null;
  const value = Number(cleaned);
  if (!Number.isFinite(value) || value <= 0) return null;
  return Math.round(value);
}

const AMOUNT_EXCLUSION_CONTEXT = /統一編號|統編|用戶帳號|用戶號碼|通知單流水號|流水號|電話號碼|門號|信用卡號|傳真/;
const AMOUNT_KEYWORD_CONTEXT = /應繳|繳費|合計|總計|總金額|實付|應付|金額|銷售額|本月應繳/;
const AMOUNT_TOKEN = "(\\d{1,3}(?:,\\d{3})+|\\d{1,2}[\\s,]+\\d{3}|\\d{2,6})";

function isExcludedAmountContext(text, matchIndex) {
  const start = Math.max(0, matchIndex - 28);
  const end = Math.min(text.length, matchIndex + 28);
  return AMOUNT_EXCLUSION_CONTEXT.test(text.slice(start, end));
}

function isNearAmountKeyword(text, matchIndex) {
  const start = Math.max(0, matchIndex - 36);
  const end = Math.min(text.length, matchIndex + 8);
  return AMOUNT_KEYWORD_CONTEXT.test(text.slice(start, end));
}

function readAmountFromMatch(match) {
  const parts = match.slice(1).filter(Boolean);
  let raw;
  if (parts.length === 2 && /^\d{1,2}$/.test(parts[0]) && /^\d{3}$/.test(parts[1])) {
    raw = `${parts[0]},${parts[1]}`;
  } else {
    raw = parts[0];
  }
  return { raw, value: parseAmountValue(raw) };
}

function isLikelyNonAmount(value, rawContext = "", options = {}) {
  const { hasCurrency = false, hasComma = false, nearKeyword = false } = options;
  if (value === null) return true;
  if (value > 500000) return true;

  const digits = String(value);
  if (/^09\d{8}$/.test(digits) || /^9\d{8}$/.test(digits)) return true;
  if (digits.length >= 9 && !hasCurrency && !hasComma) return true;

  if (!hasCurrency && !hasComma && !nearKeyword) {
    if (value >= 10000) return true;
    if (digits.length >= 6) return true;
  }

  return false;
}

function collectAmountCandidates(text, pattern, amounts, options = {}) {
  for (const match of text.matchAll(pattern)) {
    if (isExcludedAmountContext(text, match.index)) continue;

    const { raw, value } = readAmountFromMatch(match);
    const hasCurrency = options.hasCurrency || /[$￥]/.test(match[0]);
    const hasComma = /,/.test(raw);
    const nearKeyword = options.nearKeyword || isNearAmountKeyword(text, match.index);

    if (isLikelyNonAmount(value, raw, { hasCurrency, hasComma, nearKeyword })) continue;

    amounts.push({
      value,
      priority: options.priority ?? 0,
      hasCurrency,
      hasComma,
    });
  }
}

function pickBestAmountCandidate(candidates) {
  if (!candidates.length) return null;

  const sorted = [...candidates].sort((a, b) => {
    if (b.priority !== a.priority) return b.priority - a.priority;
    if (Number(b.hasCurrency) !== Number(a.hasCurrency)) return Number(b.hasCurrency) - Number(a.hasCurrency);
    if (Number(b.hasComma) !== Number(a.hasComma)) return Number(b.hasComma) - Number(a.hasComma);
    return b.value - a.value;
  });

  return sorted[0].value;
}

function parseSmartAmount(text) {
  const normalized = normalizeOcrText(text);
  const candidates = [];

  const priorityLabels = [
    { label: "應繳總金額(?:\\s*\\([^)]*\\))?", window: 70, priority: 100 },
    { label: "應繳(?:總)?金額", window: 55, priority: 90 },
    { label: "繳費金額", window: 40, priority: 85 },
    { label: "(?:合計|總計|實付|應付|銷售額|本月應繳)", window: 35, priority: 80 },
    { label: "(?:TOTAL|AMOUNT)", window: 20, priority: 75 },
  ];

  for (const { label, window, priority } of priorityLabels) {
    collectAmountCandidates(
      normalized,
      new RegExp(`${label}[\\s\\S]{0,${window}}?[$￥]?\\s*${AMOUNT_TOKEN}`, "gi"),
      candidates,
      { priority, nearKeyword: true }
    );
  }

  const headerSlice = normalized.slice(0, Math.min(normalized.length, 900));
  collectAmountCandidates(
    headerSlice,
    new RegExp(`應繳[\\s\\S]{0,90}?[$￥]\\s*${AMOUNT_TOKEN}`, "gi"),
    candidates,
    { priority: 95, nearKeyword: true, hasCurrency: true }
  );

  collectAmountCandidates(normalized, /[$￥]\s*(\d{1,3}(?:,\d{3})+)/g, candidates, {
    priority: 70,
    hasCurrency: true,
  });
  collectAmountCandidates(normalized, /[$￥]\s*(\d{1,2})[\s,]+(\d{3})\b/g, candidates, {
    priority: 70,
    hasCurrency: true,
  });
  collectAmountCandidates(normalized, /[$￥]\s*(\d{2,6})\b/g, candidates, {
    priority: 65,
    hasCurrency: true,
  });

  collectAmountCandidates(normalized, /\b(\d{1,3}(?:,\d{3})+)\b/g, candidates, { priority: 50 });
  collectAmountCandidates(normalized, /\b(\d{1,2})[\s,]+(\d{3})\b/g, candidates, { priority: 45 });

  const best = pickBestAmountCandidate(candidates);
  if (best !== null) return best;

  const fallback = [];
  collectAmountCandidates(normalized, /\b(\d{2,6})\b/g, fallback, { priority: 10 });
  const plausible = fallback.filter((item) => item.value >= 10 && item.value <= 9999);
  if (!plausible.length) return null;
  return pickBestAmountCandidate(plausible);
}

function scoreCategoryKeywords(text) {
  const lower = text.toLowerCase();
  let best = null;
  let bestScore = 0;

  for (const { category, keywords } of CATEGORY_KEYWORDS) {
    let score = 0;
    for (const keyword of keywords) {
      if (lower.includes(keyword.toLowerCase())) {
        score += keyword.length;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      best = category;
    }
  }

  return { category: best, score: bestScore };
}

function looksLikeShippingReceipt(text) {
  const normalized = normalizeOcrText(text);
  const shippingSignals = [
    /運費/,
    /燃油附加費/,
    /速運/,
    /順豐/,
    /(?:快遞|物流|托運|包裹|郵資|郵局|郵寄|宅配|交貨便)/,
    /黑貓|宅急便/i,
    /\b(?:dhl|fedex|ups)\b/i,
  ];
  return shippingSignals.some((pattern) => pattern.test(normalized));
}

function looksLikeFoodOrDrinkReceipt(text) {
  if (looksLikeShippingReceipt(text)) return false;

  const normalized = normalizeOcrText(text);
  const hasTotal = /(?:合計|總計|總金額)\s*[$￥]?\s*[\d,]+/.test(normalized);
  const linePrices = normalized.match(/[$￥]\s*\d{1,4}\b/g) || [];
  const quantityLines = (normalized.match(/[x×]\s*1\b/gi) || []).length;
  const hasCarrier = /(?:載具|手機條碼|電子發票)/.test(normalized);
  const hasMenuBullet = /[•·‧]\s*[\u4e00-\u9fff]/.test(normalized);
  const hasFoodCue = /(?:紅茶|綠茶|拿鐵|奶茶|餐|飲|食|便當|咖啡|茶飲|手搖)/.test(normalized);

  if (hasFoodCue && (hasTotal || linePrices.length >= 1)) return true;
  if (hasMenuBullet && linePrices.length >= 2 && hasFoodCue) return true;
  if (hasCarrier && quantityLines >= 2 && hasFoodCue) return true;
  return false;
}

function looksLikeGeneralPurchase(text) {
  if (looksLikeShippingReceipt(text) || looksLikeFoodOrDrinkReceipt(text)) return false;

  const normalized = normalizeOcrText(text);
  return (
    /(?:合計|總計|總金額|銷售額)/.test(normalized) ||
    /(?:發票|電子發票|載具|統一編號|統編)/.test(normalized) ||
    /\b[A-Z]{2}\s?\d{8}\b/.test(normalized) ||
    /[$￥]\s*\d{2,}/.test(normalized)
  );
}

function looksLikeGoogleMapsRoute(text) {
  const normalized = normalizeOcrText(text);
  if (!/\d+(?:\.\d+)?\s*公\s*里/.test(normalized)) return false;

  const signals = [
    /新增目的地/,
    /詳細資料/,
    /預覽/,
    /最快路線/,
    /最短路線/,
    /避開收費路段/,
    /雖然比平常/,
    /途經/,
    /大眾運輸/,
    /騎自行車/,
    /google\s*maps/i,
    /maps\.google/i,
    /\d+\s*分\b/,
    /環河|快速道路|高速公路|國道|台\d+線/,
  ];

  if (signals.some((pattern) => pattern.test(normalized))) return true;

  return /\d+\s*分/.test(normalized) && /(?:開車|機車|步行)/.test(normalized);
}

function parseGoogleMapsKilometers(text) {
  const normalized = normalizeOcrText(text);
  const matches = [...normalized.matchAll(/(\d+(?:\.\d+)?)\s*公\s*里/g)];
  if (!matches.length) return null;

  const withDecimals = matches.filter((match) => match[1].includes("."));
  const chosen = (withDecimals.length ? withDecimals : matches)[
    (withDecimals.length ? withDecimals : matches).length - 1
  ];
  const km = Number(chosen[1]);
  if (!Number.isFinite(km) || km <= 0 || km > 5000) return null;

  return { km, kmText: chosen[1] };
}

function parseGoogleMapsRoute(text) {
  if (!looksLikeGoogleMapsRoute(text)) return null;

  const distance = parseGoogleMapsKilometers(text);
  if (!distance) return null;

  const { km, kmText } = distance;
  return {
    category: "Transportation",
    amountDisplay: Math.round(km * GOOGLE_MAPS_KM_RATE * 10) / 10,
    amountFormula: `=${kmText}*${GOOGLE_MAPS_KM_RATE}`,
    invoice_number: "NA",
  };
}

function parseSmartCategory(text) {
  if (looksLikeGoogleMapsRoute(text)) return "Transportation";
  if (looksLikeShippingReceipt(text)) return "postage";

  const { category, score } = scoreCategoryKeywords(text);
  if (score > 0) return category;

  if (looksLikeFoodOrDrinkReceipt(text)) return "Meal";

  if (looksLikeGeneralPurchase(text) || text.trim().length >= 8) return "office";

  return null;
}

function smartParseFields(fullText) {
  const googleMaps = parseGoogleMapsRoute(fullText);
  if (googleMaps) {
    return {
      date: parseSmartDate(fullText),
      category: googleMaps.category,
      invoice_number: googleMaps.invoice_number,
      amount: googleMaps.amountDisplay,
      amount_formula: googleMaps.amountFormula,
    };
  }

  return {
    date: parseSmartDate(fullText),
    category: parseSmartCategory(fullText),
    invoice_number: parseSmartInvoiceNumber(fullText),
    amount: parseSmartAmount(fullText),
  };
}

function applySmartFieldToExpense(expense, field, value) {
  if (value === null || value === undefined || value === "") return false;

  if (field === "date") {
    expense.date = value;
    if (previewExpense?.id === expense.id) {
      previewFieldDate.value = value;
    }
    return true;
  }
  if (field === "category") {
    expense.category = value;
    if (previewExpense?.id === expense.id) {
      previewFieldCategory.value = value;
    }
    refreshContentPlaceholders(expense);
    return true;
  }
  if (field === "invoice_number") {
    expense.invoice_number = value;
    if (previewExpense?.id === expense.id) {
      previewFieldInvoice.value = value;
    }
    return true;
  }
  if (field === "amount") {
    expense.amount = String(value);
    if (previewExpense?.id === expense.id) {
      previewFieldAmount.value = getAmountInputDisplay(expense);
    }
    return true;
  }
  return false;
}

function applySmartFieldToCard(expense, card, field, value) {
  if (value === null || value === undefined || value === "") return false;

  if (field === "date") {
    expense.date = value;
    card.querySelector(".field-date").value = value;
    if (previewExpense?.id === expense.id) {
      previewFieldDate.value = value;
    }
    return true;
  }
  if (field === "category") {
    expense.category = value;
    const select = card.querySelector(".field-category");
    if ([...select.options].some((opt) => opt.value === value)) {
      select.value = value;
      if (previewExpense?.id === expense.id) {
        previewFieldCategory.value = value;
      }
      refreshContentPlaceholders(expense);
      return true;
    }
    return false;
  }
  if (field === "invoice_number") {
    expense.invoice_number = value;
    card.querySelector(".field-invoice").value = value;
    if (previewExpense?.id === expense.id) {
      previewFieldInvoice.value = value;
    }
    return true;
  }
  if (field === "amount") {
    expense.amount = String(value);
    const display = getAmountInputDisplay(expense);
    card.querySelector(".field-amount").value = display;
    if (previewExpense?.id === expense.id) {
      previewFieldAmount.value = display;
    }
    updateUI();
    return true;
  }
  return false;
}

function getExpenseCard(expense) {
  return expenseList.querySelector(`.expense-card[data-id="${expense.id}"]`);
}

function showCardRecognizeProgress(card) {
  card?.querySelector(".card-recognize-status")?.classList.remove("hidden");
}

function hideCardRecognizeProgress(card) {
  card?.querySelector(".card-recognize-status")?.classList.add("hidden");
}

function updateCardRecognizeProgress(card, { progress = 0, message = "", state = "idle" } = {}) {
  if (!card) return;

  const statusEl = card.querySelector(".card-recognize-status");
  const barEl = card.querySelector(".recognize-progress-bar");
  const textEl = card.querySelector(".recognize-status-text");
  if (!statusEl || !barEl || !textEl) return;

  showCardRecognizeProgress(card);

  const clamped = Math.max(0, Math.min(100, progress));
  barEl.style.width = `${clamped}%`;
  textEl.textContent = message;

  statusEl.classList.toggle("is-active", state === "active");
}

function beginRecognizeRun(expense) {
  const runId = (recognizeRunIds.get(expense.id) || 0) + 1;
  recognizeRunIds.set(expense.id, runId);
  return runId;
}

function isRecognizeRunStale(expense, runId) {
  return recognizeRunIds.get(expense.id) !== runId;
}

function beginAutoRecognizeBatch(count) {
  if (count <= 0) return;
  if (!autoRecognizeBatch) {
    autoRecognizeBatch = { total: 0, pending: 0 };
  }
  autoRecognizeBatch.total += count;
  autoRecognizeBatch.pending += count;
}

function finishAutoRecognizeTask(expense) {
  if (!expense._inAutoRecognizeBatch) return;
  delete expense._inAutoRecognizeBatch;

  if (!autoRecognizeBatch || autoRecognizeBatch.pending <= 0) return;

  autoRecognizeBatch.pending -= 1;
  if (autoRecognizeBatch.pending === 0) {
    const { total } = autoRecognizeBatch;
    autoRecognizeBatch = null;
    showToast(`共 ${total} 張憑證已完成自動辨識，請檢查各筆欄位是否正確`);
  }
}

async function runSmartRecognize(expense, card, { auto = false } = {}) {
  const runId = beginRecognizeRun(expense);
  const hadCache = Boolean(expense.ocr_lines?.length);

  if (card) {
    updateCardRecognizeProgress(card, {
      progress: hadCache ? 70 : 8,
      message: hadCache ? "分析中…" : "辨識中…（首次使用需下載語言包）",
      state: "active",
    });
  }

  try {
    const ocrLines = await ensureExpenseOcr(expense, (progress) => {
      if (isRecognizeRunStale(expense, runId)) return;
      if (!hadCache && card) {
        updateCardRecognizeProgress(card, {
          progress,
          message: `辨識中… ${progress}%`,
          state: "active",
        });
      }
    });

    if (isRecognizeRunStale(expense, runId)) return;

    if (card) {
      updateCardRecognizeProgress(card, {
        progress: 92,
        message: "填入欄位中…",
        state: "active",
      });
    }

    if (previewExpense?.id === expense.id && imagePreviewImg.src === expense.image) {
      renderOcrOverlay(ocrLines);
      ocrStatus.textContent = `已標記 ${ocrLines.length} 個文字，雙擊即可複製`;
    }

    const parsed = smartParseFields(getOcrFullText(ocrLines));
    if (parsed.amount_formula) {
      expense.amount_formula = parsed.amount_formula;
    } else {
      delete expense.amount_formula;
    }

    const filled = [];
    for (const field of Object.keys(SMART_FIELD_LABELS)) {
      const applied = card
        ? applySmartFieldToCard(expense, card, field, parsed[field])
        : applySmartFieldToExpense(expense, field, parsed[field]);
      if (applied) {
        filled.push(SMART_FIELD_LABELS[field]);
      }
    }

    if (isRecognizeRunStale(expense, runId)) return;

    if (card) {
      hideCardRecognizeProgress(card);
    }
    if (isTableViewMode()) {
      renderExpenseListTable();
      updateUI();
    }

    if (filled.length) {
      if (!auto) {
        showToast(`${hadCache ? "已從辨識紀錄" : "智慧識別"}填入：${filled.join("、")}`);
      }
    } else if (!auto) {
      showToast("無法從圖片推測欄位內容，請手動填寫", true);
    }
  } catch (error) {
    if (isRecognizeRunStale(expense, runId)) return;
    if (card) {
      hideCardRecognizeProgress(card);
    }
    if (!auto) {
      showToast(error.message || "智慧識別失敗", true);
    }
  } finally {
    if (auto) {
      finishAutoRecognizeTask(expense);
    }
  }
}

function queueSmartRecognize(expense) {
  const card = getExpenseCard(expense);
  void runSmartRecognize(expense, card, { auto: true });
}

async function runOcrOnPreview() {
  if (!imagePreviewImg.src || !previewExpense) return;

  const runId = ++ocrRunId;
  runOcrBtn.disabled = true;
  clearOcrBtn.classList.add("hidden");
  ocrStatus.textContent = "辨識中…（首次使用需下載語言包）";

  try {
    await waitForPreviewImage();
    if (runId !== ocrRunId) return;

    const words = await recognizeImageWords(imagePreviewImg.src, (progress) => {
      if (runId !== ocrRunId) return;
      ocrStatus.textContent = `辨識中… ${progress}%`;
    });

    if (runId !== ocrRunId) return;

    if (!words.length) {
      showToast("未辨識到文字，請改用較清晰的圖片", true);
      ocrStatus.textContent = "辨識後雙擊圖片上的區塊即可複製文字";
      return;
    }

    renderOcrOverlay(words);
    previewExpense.ocr_lines = serializeOcrItems(words);
    ocrStatus.textContent = `已標記 ${words.length} 個文字，雙擊即可複製`;

    const card = getExpenseCard(previewExpense);
    if (card) {
      void runSmartRecognize(previewExpense, card, { auto: true });
    }
  } catch (error) {
    if (runId !== ocrRunId) return;
    showToast(error.message || "文字辨識失敗", true);
    ocrStatus.textContent = "辨識後雙擊圖片上的區塊即可複製文字";
  } finally {
    if (runId === ocrRunId) runOcrBtn.disabled = false;
  }
}

function cloneExpense(expense) {
  const copy = {
    id: expense.id,
    date: expense.date,
    content: expense.content,
    invoice_number: expense.invoice_number,
    category: expense.category,
    amount: expense.amount,
    image: expense.image,
  };
  if (expense.amount_formula) {
    copy.amount_formula = expense.amount_formula;
  }
  if (expense.amount_currency === "EUR") {
    copy.amount_currency = "EUR";
  }
  if (expense.ocr_lines?.length) {
    copy.ocr_lines = expense.ocr_lines.map((item) => ({
      text: item.text,
      bbox: { ...item.bbox },
    }));
  }
  return copy;
}

function recordDeletedExpense(expense, index) {
  deletedExpenses.push({ expense: cloneExpense(expense), index });
  if (deletedExpenses.length > MAX_UNDO_DELETE) {
    deletedExpenses.shift();
  }
}

function clearDeleteUndoStack() {
  deletedExpenses.length = 0;
}

function removeExpense(expense, card) {
  const index = expenses.findIndex((item) => item.id === expense.id);
  if (index < 0) return;
  recordDeletedExpense(expense, index);
  recognizeRunIds.delete(expense.id);
  expenses.splice(index, 1);
  if (isTableViewMode()) {
    renderExpenseListTable();
  } else {
    card.remove();
    reindexCards();
  }
  updateUI();
}

function undoDeleteExpense() {
  if (!deletedExpenses.length) return false;

  const { expense, index } = deletedExpenses.pop();
  const insertAt = Math.min(index, expenses.length);
  expenses.splice(insertAt, 0, expense);
  createExpenseCard(expense, insertAt);
  updateUI();
  showToast(`已復原第 ${insertAt + 1} 筆明細`);
  return true;
}

function createExpenseCard(expense, insertIndex = null) {
  if (isTableViewMode()) {
    renderExpenseListTable();
    return;
  }

  const node = template.content.cloneNode(true);
  const card = node.querySelector(".expense-card");
  card.dataset.id = expense.id;

  const img = card.querySelector(".preview-img");
  img.src = expense.image;

  const imageBox = card.querySelector(".card-image");
  imageBox.addEventListener("click", () => {
    const index = card.querySelector(".index-num").textContent;
    openImagePreview(expense, `憑證 #${index}`);
  });
  imageBox.addEventListener("contextmenu", (event) => {
    const index = card.querySelector(".index-num").textContent;
    showImageSaveMenu(event, expense.image, buildVoucherImageFilenameBase(index));
  });

  const dateInput = card.querySelector(".field-date");
  dateInput.value = expense.date;
  dateInput.addEventListener("change", (e) => {
    expense.date = e.target.value;
    applyExpenseSearchFilter();
  });

  const categorySelect = card.querySelector(".field-category");
  categorySelect.value = expense.category;
  categorySelect.addEventListener("change", (e) => {
    expense.category = e.target.value;
    refreshContentPlaceholders(expense);
    if (previewExpense?.id === expense.id) {
      previewFieldCategory.value = expense.category;
    }
    applyExpenseSearchFilter();
  });

  const invoiceInput = card.querySelector(".field-invoice");
  invoiceInput.value = expense.invoice_number;
  invoiceInput.addEventListener("input", (e) => {
    expense.invoice_number = e.target.value;
    applyExpenseSearchFilter();
  });

  const amountInput = card.querySelector(".field-amount");
  amountInput.value = getAmountInputDisplay(expense);
  updateAmountCurrencyLabelInContainer(card, getExpenseAmountCurrency(expense));
  bindAmountCurrencyToggle(card, () => expense);
  bindAmountFieldInput(amountInput, () => expense, {
    afterChange: () => updateUI(),
  });

  const contentInput = card.querySelector(".field-content");
  contentInput.value = expense.content;
  updateContentPlaceholderInContainer(card, expense.category);
  contentInput.addEventListener("input", (e) => {
    expense.content = e.target.value;
    applyExpenseSearchFilter();
  });
  bindContentTabSuggestion(
    () => expense,
    contentInput,
    () => (previewExpense?.id === expense.id ? imagePreviewSidebar : null)
  );
  bindContentCopyButton(card);

  card.querySelector(".btn-remove").addEventListener("click", () => {
    removeExpense(expense, card);
  });

  if (insertIndex === null || insertIndex >= expenseList.children.length) {
    expenseList.appendChild(node);
  } else {
    expenseList.insertBefore(node, expenseList.children[insertIndex]);
  }
  reindexCards();

  hideCardRecognizeProgress(card);
  applyExpenseSearchFilter();
}

async function addFiles(files, insertIndex = null) {
  const imageFiles = Array.from(files).filter(
    (file) => file.type.startsWith("image/") || /\.(jpe?g|png|webp|gif|bmp)$/i.test(file.name)
  );
  if (!imageFiles.length) {
    return false;
  }

  const queued = [];
  let nextInsertAt = insertIndex;

  for (const file of imageFiles) {
    let image;
    try {
      image = await compressImage(file);
    } catch (error) {
      showToast(`${file.name}：${error.message}`, true);
      continue;
    }

    const expense = {
      id: ++idCounter,
      date: todayISO(),
      content: "",
      invoice_number: "NA",
      category: "Meal",
      amount: "",
      image,
      _inAutoRecognizeBatch: true,
    };

    if (nextInsertAt === null || nextInsertAt >= expenses.length) {
      expenses.push(expense);
      createExpenseCard(expense);
    } else {
      expenses.splice(nextInsertAt, 0, expense);
      createExpenseCard(expense, nextInsertAt);
      nextInsertAt += 1;
    }

    queued.push(expense);
  }

  if (queued.length) {
    beginAutoRecognizeBatch(queued.length);
    queued.forEach(queueSmartRecognize);
    activeSortColumn = null;
    updateSortButtonsUI();
    updateUI();
    const positionHint =
      insertIndex !== null && insertIndex < expenses.length - queued.length
        ? `（已插入第 ${insertIndex + 1} 筆位置）`
        : "";
    showToast(`已新增 ${queued.length} 張憑證${positionHint}，正在自動辨識…`);
  }

  return queued.length > 0;
}

function filesFromClipboardData(clipboardData) {
  if (!clipboardData?.items) return [];
  const files = [];
  for (const item of clipboardData.items) {
    if (item.type.startsWith("image/")) {
      const file = item.getAsFile();
      if (file) files.push(file);
    }
  }
  return files;
}

function isClipboardReadAvailable() {
  return window.isSecureContext && typeof navigator.clipboard?.read === "function";
}

let awaitingButtonPaste = false;
let awaitingButtonPasteTimer = null;

function cancelAwaitingButtonPaste() {
  awaitingButtonPaste = false;
  dropzone?.classList.remove("awaiting-paste");
  if (awaitingButtonPasteTimer) {
    clearTimeout(awaitingButtonPasteTimer);
    awaitingButtonPasteTimer = null;
  }
}

function startAwaitingButtonPaste() {
  cancelAwaitingButtonPaste();
  awaitingButtonPaste = true;
  dropzoneHovered = true;
  dropzone?.classList.add("awaiting-paste");
  dropzone?.focus({ preventScroll: true });
  awaitingButtonPasteTimer = window.setTimeout(() => {
    cancelAwaitingButtonPaste();
    showToast("等待貼上已逾時，請再按一次按鈕", true);
  }, 15000);

  const message = isClipboardReadAvailable()
    ? "請按 Ctrl+V（或 Shift+Insert）貼上圖片"
    : "此網址無法直接讀取剪貼簿（需 HTTPS 或 localhost），請按 Ctrl+V 貼上圖片";
  showToast(message);
}

async function filesFromClipboardApi() {
  if (!navigator.clipboard?.read) {
    throw new Error("瀏覽器不支援讀取剪貼簿");
  }

  const files = [];
  const items = await navigator.clipboard.read();
  for (const item of items) {
    for (const type of item.types) {
      if (!type.startsWith("image/")) continue;
      const blob = await item.getType(type);
      const ext = type.split("/")[1]?.replace("jpeg", "jpg") || "png";
      files.push(new File([blob], `clipboard-${Date.now()}-${files.length}.${ext}`, { type }));
    }
  }
  return files;
}

async function pasteImagesFromClipboard() {
  cancelClipboardPasteOffer();

  if (!isClipboardReadAvailable()) {
    startAwaitingButtonPaste();
    return;
  }

  let files = [];
  try {
    files = await filesFromClipboardApi();
  } catch {
    startAwaitingButtonPaste();
    return;
  }

  if (!files.length) {
    showToast("剪貼簿沒有圖片", true);
    return;
  }

  const added = await addFiles(files);
  if (!added) {
    showToast("剪貼簿沒有圖片", true);
  }
}

function clearClipboardPasteOfferAttrs() {
  toast.removeAttribute("role");
  toast.removeAttribute("tabindex");
  toast.removeAttribute("aria-label");
}

function cancelClipboardPasteOffer() {
  if (!clipboardPasteOfferActive) {
    clearClipboardPasteOfferTimer();
    clearClipboardPasteOfferAttrs();
    return;
  }
  clipboardPasteOfferActive = false;
  clearClipboardPasteOfferTimer();
  clearClipboardPasteOfferAttrs();
  if (toast.classList.contains("offer")) {
    hideToast();
  }
}

function isBlockingOverlayOpen() {
  return (
    !excelPreview.classList.contains("hidden") ||
    !pdfPreview.classList.contains("hidden") ||
    !comparePreview.classList.contains("hidden") ||
    !imagePreview.classList.contains("hidden")
  );
}

async function canQuietlyReadClipboard() {
  if (!isClipboardReadAvailable()) return false;
  try {
    const status = await navigator.permissions.query({ name: "clipboard-read" });
    // prompt 時無使用者手勢不會跳出授權窗，失敗就靜默略過
    return status.state !== "denied";
  } catch {
    // 部分瀏覽器不支援此 permission；改為嘗試靜默讀取
    return true;
  }
}

async function clipboardHasImageQuietly() {
  if (!(await canQuietlyReadClipboard())) return false;
  try {
    const items = await navigator.clipboard.read();
    return items.some((item) => item.types.some((type) => type.startsWith("image/")));
  } catch {
    return false;
  }
}

function showClipboardPasteOffer() {
  clearTimeout(showToast.timer);
  clearTimeout(showToast.hideTimer);
  clearClipboardPasteOfferTimer();

  clipboardPasteOfferActive = true;
  toast.textContent = "偵測到剪貼簿圖片，按 Enter 或點此貼上";
  toast.classList.remove("hidden", "is-hiding", "error", "warning");
  toast.classList.add("offer");
  toast.setAttribute("role", "button");
  toast.setAttribute("tabindex", "0");
  toast.setAttribute("aria-label", "貼上剪貼簿圖片");

  clipboardPasteOfferTimer = window.setTimeout(() => {
    cancelClipboardPasteOffer();
  }, CLIPBOARD_OFFER_DURATION_MS);
}

async function confirmClipboardPasteOffer() {
  if (!clipboardPasteOfferActive) return;
  clipboardPasteOfferActive = false;
  clearClipboardPasteOfferTimer();
  clearClipboardPasteOfferAttrs();
  if (toast.classList.contains("offer")) {
    hideToast();
  }
  await pasteImagesFromClipboard();
}

toast.addEventListener("click", () => {
  if (!clipboardPasteOfferActive || !toast.classList.contains("offer")) return;
  confirmClipboardPasteOffer();
});

async function maybeOfferClipboardPasteAfterFocus() {
  const checkId = ++clipboardOfferCheckId;
  if (clipboardPasteOfferActive || awaitingButtonPaste) return;
  if (isBlockingOverlayOpen()) return;
  if (document.activeElement?.closest("input, textarea, select, [contenteditable='true']")) return;

  const hasImage = await clipboardHasImageQuietly();
  if (checkId !== clipboardOfferCheckId) return;
  if (!hasImage) return;
  if (isBlockingOverlayOpen()) return;

  showClipboardPasteOffer();
}

function notePageLostFocus() {
  pageLostFocusAt = Date.now();
}

function handlePageRegainedFocus() {
  if (!pageLostFocusAt) return;
  const awayMs = Date.now() - pageLostFocusAt;
  pageLostFocusAt = 0;
  if (awayMs < CLIPBOARD_OFFER_MIN_AWAY_MS || awayMs > CLIPBOARD_OFFER_MAX_AWAY_MS) return;

  window.setTimeout(() => {
    maybeOfferClipboardPasteAfterFocus();
  }, 250);
}

window.addEventListener("blur", notePageLostFocus);
window.addEventListener("focus", handlePageRegainedFocus);
document.addEventListener("visibilitychange", () => {
  if (document.hidden) {
    notePageLostFocus();
    return;
  }
  handlePageRegainedFocus();
});

function isDraftFile(file) {
  if (isImageFile(file)) return false;
  return /\.(expensio\.json|json)$/i.test(file.name) || file.type === "application/json";
}

function isImageFile(file) {
  return file.type.startsWith("image/") || /\.(jpe?g|png|webp|gif|bmp)$/i.test(file.name);
}

function collectDroppedFileHandles(dataTransfer) {
  if (!supportsFileSystemAccess) return Promise.resolve([]);
  const pending = [...(dataTransfer?.items || [])]
    .filter((item) => item.kind === "file" && typeof item.getAsFileSystemHandle === "function")
    .map((item) => item.getAsFileSystemHandle().catch(() => null));
  return Promise.all(pending);
}

async function handleDroppedFiles(fileList, insertIndex = null, handlesPromise = null) {
  const files = Array.from(fileList);
  const draftFiles = files.filter(isDraftFile);
  const imageFiles = files.filter((file) => !isDraftFile(file) && isImageFile(file));

  if (draftFiles.length > 1) {
    showToast("一次只能載入一個草稿檔", true);
    return;
  }

  if (draftFiles.length === 1) {
    const handles = (await handlesPromise) || [];
    const draftHandle =
      handles.find((handle) => handle?.kind === "file" && handle.name === draftFiles[0].name) || null;
    await loadDraftFile(draftFiles[0], draftHandle);
    if (imageFiles.length) {
      await addFiles(imageFiles, insertIndex);
    }
    return;
  }

  if (imageFiles.length) {
    await addFiles(imageFiles, insertIndex);
    return;
  }

  showToast("請拖曳圖片或 Expensio 草稿 (.expensio.json)", true);
}

function isFileDragEvent(event) {
  return [...(event.dataTransfer?.types || [])].includes("Files");
}

function isExpenseSortDragActive() {
  return expenseList.querySelector(".sortable-chosen, .sortable-drag") !== null;
}

function getExpenseCardsInDomOrder() {
  return [...expenseList.querySelectorAll(".expense-card")];
}

function computeInsertIndexFromPointer(clientX, clientY) {
  const cards = getExpenseCardsInDomOrder();
  if (!cards.length) return 0;

  const entries = cards.map((card) => ({
    card,
    rect: card.getBoundingClientRect(),
    index: [...expenseList.children].indexOf(card),
  }));

  entries.sort((a, b) => {
    const rowThreshold = Math.min(a.rect.height, b.rect.height) * 0.45;
    if (Math.abs(a.rect.top - b.rect.top) > rowThreshold) {
      return a.rect.top - b.rect.top;
    }
    return a.rect.left - b.rect.left;
  });

  for (let i = 0; i < entries.length; i++) {
    const { rect, index } = entries[i];
    const centerX = rect.left + rect.width / 2;
    const next = entries[i + 1];
    const sameRow =
      next && Math.abs(next.rect.top - rect.top) <= Math.min(rect.height, next.rect.height) * 0.45;

    if (clientY < rect.top) {
      return index;
    }

    if (clientY <= rect.bottom) {
      if (clientX < centerX) {
        return index;
      }
      if (!sameRow) {
        return index + 1;
      }
      continue;
    }
  }

  return entries[entries.length - 1].index + 1;
}

let dropInsertIndicator = null;
let pendingDropInsertIndex = null;

function ensureDropInsertIndicator() {
  if (!dropInsertIndicator) {
    dropInsertIndicator = document.createElement("div");
    dropInsertIndicator.className = "drop-insert-indicator hidden";
    dropInsertIndicator.setAttribute("aria-hidden", "true");
    document.body.appendChild(dropInsertIndicator);
  }
  return dropInsertIndicator;
}

function isMultiColumnLayout() {
  return currentLayoutCols > 1;
}

function showDropInsertIndicator(insertIndex) {
  const indicator = ensureDropInsertIndicator();
  const cards = getExpenseCardsInDomOrder();
  const listRect = expenseList.getBoundingClientRect();
  const isVertical = isMultiColumnLayout();
  pendingDropInsertIndex = insertIndex;

  expensesSection?.classList.add("file-drag-active");
  expenseList.classList.add("is-file-dragover");
  indicator.classList.toggle("is-vertical", isVertical);
  indicator.classList.toggle("is-horizontal", !isVertical);

  if (!cards.length) {
    emptyState.classList.add("drop-target-active");
    indicator.classList.add("hidden");
    return;
  }

  emptyState.classList.remove("drop-target-active");

  if (isVertical) {
    const lineThickness = 4;
    let anchorRect;

    if (insertIndex >= cards.length) {
      anchorRect = cards[cards.length - 1].getBoundingClientRect();
      indicator.style.left = `${anchorRect.right - lineThickness / 2}px`;
      indicator.style.top = `${anchorRect.top}px`;
      indicator.style.width = `${lineThickness}px`;
      indicator.style.height = `${anchorRect.height}px`;
    } else {
      anchorRect = cards[insertIndex].getBoundingClientRect();
      indicator.style.left = `${anchorRect.left - lineThickness / 2}px`;
      indicator.style.top = `${anchorRect.top}px`;
      indicator.style.width = `${lineThickness}px`;
      indicator.style.height = `${anchorRect.height}px`;
    }
  } else {
    let top;
    let left = listRect.left + 8;
    let width = Math.max(listRect.width - 16, 120);

    if (insertIndex >= cards.length) {
      const lastRect = cards[cards.length - 1].getBoundingClientRect();
      top = lastRect.bottom + 4;
    } else {
      const targetRect = cards[insertIndex].getBoundingClientRect();
      top = targetRect.top - 4;
      left = targetRect.left;
      width = targetRect.width;
    }

    indicator.style.top = `${top}px`;
    indicator.style.left = `${left}px`;
    indicator.style.width = `${width}px`;
    indicator.style.height = "";
  }

  indicator.dataset.insertIndex = String(insertIndex);
  indicator.classList.remove("hidden");
}

function hideDropInsertIndicator() {
  pendingDropInsertIndex = null;
  expensesSection?.classList.remove("file-drag-active");
  expenseList?.classList.remove("is-file-dragover");
  emptyState?.classList.remove("drop-target-active");
  dropInsertIndicator?.classList.add("hidden");
}

function isPointInElement(element, clientX, clientY) {
  if (!element) return false;
  const rect = element.getBoundingClientRect();
  return (
    clientX >= rect.left &&
    clientX <= rect.right &&
    clientY >= rect.top &&
    clientY <= rect.bottom
  );
}

function clearPageFileDragVisuals() {
  hideDropInsertIndicator();
  dropzone?.classList.remove("dragover");
  document.body.classList.remove("file-drag-active");
}

function updatePageFileDragVisuals(clientX, clientY) {
  document.body.classList.add("file-drag-active");

  if (isPointInElement(expensesSection, clientX, clientY)) {
    dropzone?.classList.remove("dragover");
    const insertIndex = computeInsertIndexFromPointer(clientX, clientY);
    showDropInsertIndicator(insertIndex);
    return;
  }

  hideDropInsertIndicator();
  dropzone?.classList.toggle("dragover", isPointInElement(dropzone, clientX, clientY));
}

function initPageFileDrop() {
  let fileDragDepth = 0;

  document.addEventListener("dragenter", (event) => {
    if (!isFileDragEvent(event) || isExpenseSortDragActive()) return;
    event.preventDefault();
    fileDragDepth += 1;
    document.body.classList.add("file-drag-active");
  });

  document.addEventListener("dragover", (event) => {
    if (!isFileDragEvent(event) || isExpenseSortDragActive()) return;
    event.preventDefault();
    event.dataTransfer.dropEffect = "copy";
    updatePageFileDragVisuals(event.clientX, event.clientY);
  });

  document.addEventListener("dragleave", (event) => {
    if (!isFileDragEvent(event)) return;
    fileDragDepth = Math.max(0, fileDragDepth - 1);
    if (fileDragDepth === 0) {
      clearPageFileDragVisuals();
    }
  });

  document.addEventListener("drop", async (event) => {
    if (!isFileDragEvent(event)) return;
    event.preventDefault();

    const overExpenses = isPointInElement(expensesSection, event.clientX, event.clientY);
    const insertIndex = overExpenses
      ? pendingDropInsertIndex ?? computeInsertIndexFromPointer(event.clientX, event.clientY)
      : null;

    fileDragDepth = 0;
    clearPageFileDragVisuals();

    // DataTransfer items are only readable synchronously within the drop event.
    const handlesPromise = collectDroppedFileHandles(event.dataTransfer);
    const files = [...event.dataTransfer.files];
    const hasDraft = files.some(isDraftFile);
    await handleDroppedFiles(files, hasDraft || !overExpenses ? null : insertIndex, handlesPromise);
  });

  document.addEventListener("dragend", () => {
    fileDragDepth = 0;
    clearPageFileDragVisuals();
  });
}

function getMissingContentIndices() {
  const missing = [];
  for (let i = 0; i < expenses.length; i++) {
    if (!expenses[i].content.trim()) {
      missing.push(i + 1);
    }
  }
  return missing;
}

function validateExpenses() {
  if (!expenses.length) {
    showToast("請先上傳至少一張憑證", true);
    return false;
  }

  for (let i = 0; i < expenses.length; i++) {
    const item = expenses[i];
    if (!item.date) {
      showToast(`第 ${i + 1} 筆缺少日期`, true);
      return false;
    }
    const amountError = getAmountValidationMessage(
      item.amount_formula || item.amount
    );
    if (amountError) {
      showToast(`第 ${i + 1} 筆${amountError}`, true);
      return false;
    }
  }

  return true;
}

function buildPayload() {
  return {
    employee_name: employeeName.value.trim(),
    expenses: expenses.map((item) => ({
      date: item.date,
      content: item.content.trim(),
      invoice_number: item.invoice_number.trim() || "NA",
      category: item.category,
      amount: item.amount_formula
        ? item.amount_formula
        : typeof item.amount === "string" && item.amount.startsWith("=")
          ? item.amount
          : Number(item.amount),
      amount_currency: getExpenseAmountCurrency(item),
      image: item.image,
    })),
  };
}

function sanitizeFilename(name) {
  return name.replace(/[\\/:*?"<>|]/g, "_").trim();
}

function buildDraft() {
  return {
    version: DRAFT_VERSION,
    app: "Expensio",
    saved_at: new Date().toISOString(),
    employee_name: employeeName.value.trim(),
    id_counter: idCounter,
    expenses: expenses.map(({ id, date, content, invoice_number, category, amount, amount_formula, amount_currency, image, ocr_lines }) => {
      const item = { id, date, content, invoice_number, category, amount, image };
      if (amount_formula) item.amount_formula = amount_formula;
      if (amount_currency === "EUR") item.amount_currency = "EUR";
      if (ocr_lines?.length) item.ocr_lines = ocr_lines;
      return item;
    }),
  };
}

function buildDraftFilename() {
  const dateLabel = new Date().toISOString().slice(0, 10);
  const namePart = sanitizeFilename(employeeName.value.trim());
  return namePart
    ? `Expensio Draft - ${namePart} - ${dateLabel}.expensio.json`
    : `Expensio Draft - ${dateLabel}.expensio.json`;
}

function setDraftFileHandle(handle) {
  draftFileHandle = handle || null;
  updateDraftFileUI();
}

function updateDraftFileUI() {
  const hasHandle = Boolean(draftFileHandle);
  saveDraftToFileBtn.hidden = !hasHandle;
  saveDraftToFileBtn.disabled = !hasHandle || !expenses.length;
  saveDraftToFileBtn.title = hasHandle ? `覆寫儲存至 ${draftFileHandle.name}（Ctrl+S）` : "";
}

async function writeDraftToHandle(handle) {
  const options = { mode: "readwrite" };
  if (typeof handle.queryPermission === "function" && (await handle.queryPermission(options)) !== "granted") {
    if ((await handle.requestPermission(options)) !== "granted") {
      throw new Error("未取得檔案寫入權限");
    }
  }
  const writable = await handle.createWritable();
  await writable.write(JSON.stringify(buildDraft(), null, 2));
  await writable.close();
}

async function saveDraftToFile() {
  if (!expenses.length) {
    showToast("沒有可儲存的資料", true);
    return;
  }
  if (!draftFileHandle) {
    await saveDraft();
    return;
  }

  try {
    await writeDraftToHandle(draftFileHandle);
  } catch (error) {
    if (error?.name === "AbortError") return;
    showToast(`儲存失敗：${error?.message || error}`, true);
    return;
  }
  showToast(`已儲存至 ${draftFileHandle.name}（${expenses.length} 筆）`);
}

async function saveDraft() {
  if (!expenses.length) {
    showToast("沒有可儲存的資料", true);
    return;
  }

  const filename = buildDraftFilename();

  if (supportsFileSystemAccess) {
    let handle;
    try {
      handle = await window.showSaveFilePicker({ suggestedName: filename, types: DRAFT_PICKER_TYPES });
      await writeDraftToHandle(handle);
    } catch (error) {
      if (error?.name === "AbortError") return;
      showToast(`儲存失敗：${error?.message || error}`, true);
      return;
    }
    setDraftFileHandle(handle);
    showToast(`草稿已儲存至 ${handle.name}（${expenses.length} 筆）`);
    return;
  }

  const blob = new Blob([JSON.stringify(buildDraft(), null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  link.click();
  URL.revokeObjectURL(url);

  showToast(`草稿已儲存（${expenses.length} 筆）`);
}

function validateDraft(data) {
  if (!data || typeof data !== "object") {
    throw new Error("檔案格式不正確");
  }
  if (data.app !== "Expensio") {
    throw new Error("這不是 Expensio 草稿檔");
  }
  if (!Array.isArray(data.expenses)) {
    throw new Error("草稿缺少費用資料");
  }
  if (!data.expenses.length) {
    throw new Error("草稿沒有任何費用紀錄");
  }
  for (let i = 0; i < data.expenses.length; i++) {
    const item = data.expenses[i];
    if (!item.image) {
      throw new Error(`草稿第 ${i + 1} 筆缺少憑證圖片`);
    }
  }
}

function restoreDraft(data) {
  clearDeleteUndoStack();
  resetExpenseSearch();
  expenses.length = 0;
  expenseList.innerHTML = "";
  idCounter = Number.isFinite(data.id_counter) ? data.id_counter : 0;
  employeeName.value = data.employee_name || "";

  for (const item of data.expenses) {
    const expense = {
      id: item.id ?? ++idCounter,
      date: item.date || todayISO(),
      content: item.content || "",
      invoice_number: item.invoice_number || "NA",
      category: item.category || "Meal",
      amount: item.amount ?? "",
      image: item.image,
    };
    if (item.amount_formula) {
      expense.amount_formula = item.amount_formula;
    }
    if (item.amount_currency === "EUR") {
      expense.amount_currency = "EUR";
    }
    if (item.ocr_lines?.length) {
      expense.ocr_lines = item.ocr_lines;
    }
    idCounter = Math.max(idCounter, expense.id);
    expenses.push(expense);
    createExpenseCard(expense);
  }

  updateUI();
}

function clearDraft() {
  if (!expenses.length) return;

  const confirmed = window.confirm(
    "確定要清除目前所有費用明細嗎？此動作無法復原。"
  );
  if (!confirmed) return;

  clearDeleteUndoStack();
  recognizeRunIds.clear();
  autoRecognizeBatch = null;
  resetExpenseSearch();
  expenses.length = 0;
  expenseList.innerHTML = "";
  idCounter = 0;
  employeeName.value = "";
  draftFileHandle = null;
  activeSortColumn = null;
  updateSortButtonsUI();
  closeImagePreview();
  closeExcelPreview();
  updateUI();
  showToast("已清除草稿");
}

async function openDraftFromPicker() {
  if (!supportsFileSystemAccess) {
    draftInput.click();
    return;
  }

  let handle;
  let file;
  try {
    [handle] = await window.showOpenFilePicker({ types: DRAFT_PICKER_TYPES, multiple: false });
    file = await handle.getFile();
  } catch (error) {
    if (error?.name === "AbortError") return;
    showToast(error?.message || "無法開啟草稿檔", true);
    return;
  }
  await loadDraftFile(file, handle);
}

async function loadDraftFile(file, handle = null) {
  let data;
  try {
    data = JSON.parse(await file.text());
    validateDraft(data);
  } catch (error) {
    showToast(error.message || "無法讀取草稿檔", true);
    return;
  }

  if (expenses.length) {
    const confirmed = window.confirm(
      "目前已有未完成的資料，載入草稿會覆蓋現有內容。確定要繼續嗎？"
    );
    if (!confirmed) return;
  }

  draftFileHandle = handle;
  restoreDraft(data);
  showToast(`已載入草稿（${data.expenses.length} 筆）`);
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function formatExcelPreviewDate(dateStr) {
  if (!dateStr) return "";
  const [year, month, day] = dateStr.split("-");
  if (!year || !month || !day) return dateStr;
  return `${month}-${day}-${year.slice(-2)}`;
}

function buildExcelPreviewTitle(reportDateStr, name) {
  const reportDate = reportDateStr ? new Date(`${reportDateStr}T00:00:00`) : new Date();
  const monthLabel = reportDate.toLocaleDateString("en-US", { month: "long", year: "numeric" });
  const trimmedName = name.trim();
  if (trimmedName) {
    return `MONTHLY EXPENSES - ${monthLabel} - ${trimmedName}`;
  }
  return `MONTHLY EXPENSES - ${monthLabel}`;
}

function getExcelAmountDisplay(item) {
  const raw = item.amount_formula ?? item.amount;
  if (typeof raw === "string" && raw.startsWith("=")) {
    return raw;
  }
  const num = Number(raw);
  if (Number.isNaN(num)) return "";
  return num.toLocaleString("en-US");
}

function renderExcelPreviewTable(options = {}) {
  const { interactive = false, highlightIndex = -1 } = options;
  const payload = buildPayload();
  const title = buildExcelPreviewTitle(
    payload.expenses[0]?.date || "",
    payload.employee_name
  );
  const { totalNtd, totalEur } = getExpenseTotalsByCurrency(payload.expenses);

  const dataRows = payload.expenses
    .map((item, index) => {
      const invoice = (item.invoice_number || "NA").trim() || "NA";
      const amountDisplay = escapeHtml(getExcelAmountDisplay(item));
      const isEur = getExpenseAmountCurrency(item) === "EUR";
      const rowClasses = [];
      if (interactive) {
        rowClasses.push("compare-row", "clickable-row");
        if (index === highlightIndex) rowClasses.push("row-highlight");
      }
      const rowClassAttr = rowClasses.length ? ` class="${rowClasses.join(" ")}"` : "";
      const rowAttrs = interactive
        ? `${rowClassAttr} data-page="${index + 1}" role="button" tabindex="0"`
        : rowClassAttr;
      return `
        <tr${rowAttrs}>
          <td class="col-index">${index + 1}</td>
          <td class="col-date">${escapeHtml(formatExcelPreviewDate(item.date))}</td>
          <td class="col-event">${escapeHtml(item.content || "")}</td>
          <td class="col-invoice">${escapeHtml(invoice)}</td>
          <td class="col-category">${escapeHtml(item.category || "Meal")}</td>
          <td class="col-amount">${isEur ? "" : amountDisplay}</td>
          <td class="col-eur">${isEur ? amountDisplay : ""}</td>
        </tr>
      `;
    })
    .join("");

  return `
    <div class="excel-preview-sheet">
      <table class="excel-preview-table">
        <colgroup>
          <col class="col-index">
          <col class="col-date">
          <col class="col-event">
          <col class="col-invoice">
          <col class="col-category">
          <col class="col-amount">
          <col class="col-eur">
        </colgroup>
        <tbody>
          <tr>
            <td class="excel-preview-title" colspan="7">${escapeHtml(title)}</td>
          </tr>
          <tr>
            <th scope="col">#</th>
            <th scope="col">date</th>
            <th scope="col">event</th>
            <th scope="col">invoice number</th>
            <th scope="col">category</th>
            <th scope="col">amount<br>(in local currency 1)</th>
            <th scope="col">amount<br>(in EUR currency 2)</th>
          </tr>
          ${dataRows}
          <tr>
            <td colspan="5"></td>
            <td class="col-amount sum-cell">${escapeHtml(totalNtd.toLocaleString("en-US"))}</td>
            <td class="col-eur sum-cell">${totalEur ? escapeHtml(totalEur.toLocaleString("en-US")) : ""}</td>
          </tr>
          <tr class="excel-preview-legend">
            <td colspan="7" class="legend-gap"></td>
          </tr>
          <tr class="excel-preview-legend">
            <td colspan="2"></td>
            <td>\\</td>
            <td colspan="4"></td>
          </tr>
          <tr class="excel-preview-legend">
            <td colspan="2"></td>
            <td colspan="5">category: Transportation, office, Meal, exhibition, postage, hotel</td>
          </tr>
        </tbody>
      </table>
    </div>
  `;
}

function openExcelPreview() {
  if (!expenses.length) {
    showToast("請先上傳至少一張憑證", true);
    return;
  }

  excelPreviewBody.innerHTML = renderExcelPreviewTable();
  excelPreview.classList.remove("hidden");
  excelPreview.setAttribute("aria-hidden", "false");
  document.body.style.overflow = "hidden";
}

function closeExcelPreview() {
  excelPreview.classList.add("hidden");
  excelPreview.setAttribute("aria-hidden", "true");
  excelPreviewBody.innerHTML = "";
  document.body.style.overflow = "";
}

function validateForPdfPreview() {
  if (!validateExpenses()) return false;

  const missingImages = expenses
    .map((item, index) => (!item.image ? index + 1 : null))
    .filter(Boolean);
  if (missingImages.length) {
    showToast(`第 ${missingImages.join("、")} 筆缺少憑證圖片，無法預覽 PDF`, true);
    return false;
  }
  return true;
}

function revokeBlobUrl(url) {
  if (url) URL.revokeObjectURL(url);
}

async function fetchPdfBlob() {
  return generateExpensePdf(buildPayload().expenses);
}

function setPdfPreviewLoading(isLoading) {
  pdfPreviewLoading.classList.toggle("hidden", !isLoading);
}

async function openPdfPreview() {
  if (!validateForPdfPreview()) return;

  pdfPreview.classList.remove("hidden");
  pdfPreview.setAttribute("aria-hidden", "false");
  document.body.style.overflow = "hidden";
  setPdfPreviewLoading(true);
  pdfPreviewFrame.src = "";
  revokeBlobUrl(pdfPreviewBlobUrl);
  pdfPreviewBlobUrl = null;

  previewPdfBtn.disabled = true;

  try {
    const blob = await fetchPdfBlob();
    pdfPreviewBlobUrl = URL.createObjectURL(blob);
    pdfPreviewFrame.src = pdfPreviewBlobUrl;
    setPdfPreviewLoading(false);
  } catch (error) {
    closePdfPreview();
    showToast(error.message || "PDF 預覽失敗", true);
  } finally {
    updateUI();
  }
}

function closePdfPreview() {
  pdfPreview.classList.add("hidden");
  pdfPreview.setAttribute("aria-hidden", "true");
  pdfPreviewFrame.src = "";
  setPdfPreviewLoading(false);
  revokeBlobUrl(pdfPreviewBlobUrl);
  pdfPreviewBlobUrl = null;
  document.body.style.overflow = "";
}

function resetComparePdfViewer() {
  comparePdfRenderId += 1;
  if (comparePdfRenderTask) {
    comparePdfRenderTask.cancel();
    comparePdfRenderTask = null;
  }
  if (comparePdfDoc) {
    comparePdfDoc.destroy();
    comparePdfDoc = null;
  }
  comparePdfPages.innerHTML = "";
}

function scrollComparePdfToPage(pageNum, behavior = "smooth") {
  const target = comparePdfPages.querySelector(`.compare-pdf-page[data-page="${pageNum}"]`);
  if (!target) return;
  const containerRect = comparePreviewPdf.getBoundingClientRect();
  const targetRect = target.getBoundingClientRect();
  const top = comparePreviewPdf.scrollTop + (targetRect.top - containerRect.top) - 12;
  comparePreviewPdf.scrollTo({ top: Math.max(0, top), behavior });
}

function goToComparePage(pageNum) {
  comparePreviewExcel.querySelectorAll(".compare-row").forEach((row) => {
    row.classList.toggle("row-highlight", Number(row.dataset.page) === pageNum);
  });
  comparePdfPages.querySelectorAll(".compare-pdf-page").forEach((page) => {
    page.classList.toggle("is-active", Number(page.dataset.page) === pageNum);
  });
  scrollComparePdfToPage(pageNum);
}

async function renderComparePdf(blob) {
  const renderId = ++comparePdfRenderId;
  if (typeof pdfjsLib === "undefined") {
    throw new Error("PDF 預覽元件載入失敗");
  }
  pdfjsLib.GlobalWorkerOptions.workerSrc = "vendor/pdfjs/pdf.worker.min.js";

  if (comparePdfRenderTask) {
    comparePdfRenderTask.cancel();
    comparePdfRenderTask = null;
  }
  if (comparePdfDoc) {
    comparePdfDoc.destroy();
    comparePdfDoc = null;
  }
  comparePdfPages.innerHTML = "";

  const data = await blob.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  if (renderId !== comparePdfRenderId) {
    pdf.destroy();
    return;
  }
  comparePdfDoc = pdf;

  const containerWidth = comparePreviewPdf.clientWidth || 480;
  const targetWidth = Math.max(240, containerWidth - 32);
  const pixelRatio = Math.min(window.devicePixelRatio || 1, 2);

  for (let pageNum = 1; pageNum <= pdf.numPages; pageNum += 1) {
    if (renderId !== comparePdfRenderId) return;

    const page = await pdf.getPage(pageNum);
    if (renderId !== comparePdfRenderId) return;

    const unscaled = page.getViewport({ scale: 1 });
    const viewport = page.getViewport({ scale: targetWidth / unscaled.width });
    const wrap = document.createElement("div");
    wrap.className = "compare-pdf-page";
    wrap.dataset.page = String(pageNum);
    if (pageNum === 1) wrap.classList.add("is-active");

    const canvas = document.createElement("canvas");
    canvas.width = Math.floor(viewport.width * pixelRatio);
    canvas.height = Math.floor(viewport.height * pixelRatio);
    canvas.style.width = `${Math.floor(viewport.width)}px`;
    canvas.style.height = `${Math.floor(viewport.height)}px`;
    const context = canvas.getContext("2d");
    context.setTransform(pixelRatio, 0, 0, pixelRatio, 0, 0);
    wrap.appendChild(canvas);
    comparePdfPages.appendChild(wrap);

    try {
      comparePdfRenderTask = page.render({ canvasContext: context, viewport });
      await comparePdfRenderTask.promise;
    } catch (error) {
      if (renderId !== comparePdfRenderId || error?.name === "RenderingCancelledException") return;
      throw error;
    } finally {
      if (comparePdfRenderTask && renderId === comparePdfRenderId) {
        comparePdfRenderTask = null;
      }
    }
  }
}

function bindCompareRowClicks() {
  comparePreviewExcel.querySelectorAll(".compare-row").forEach((row) => {
    row.addEventListener("click", () => goToComparePage(Number(row.dataset.page)));
    row.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        goToComparePage(Number(row.dataset.page));
      }
    });
  });
}

function setComparePreviewLoading(isLoading) {
  comparePreviewLoading.classList.toggle("hidden", !isLoading);
  comparePreviewPanels.classList.toggle("hidden", isLoading);
}

async function openComparePreview() {
  if (!validateForPdfPreview()) return;

  const requestId = ++comparePreviewRequestId;
  comparePreview.classList.remove("hidden");
  comparePreview.setAttribute("aria-hidden", "false");
  document.body.style.overflow = "hidden";
  setComparePreviewLoading(true);
  comparePreviewExcel.innerHTML = "";
  resetComparePdfViewer();

  previewCompareBtn.disabled = true;

  try {
    const blob = await fetchPdfBlob();
    if (requestId !== comparePreviewRequestId) return;

    comparePreviewExcel.innerHTML = renderExcelPreviewTable({
      interactive: true,
      highlightIndex: 0,
    });
    bindCompareRowClicks();
    comparePreviewPanels.classList.remove("hidden");
    await renderComparePdf(blob);
    if (requestId !== comparePreviewRequestId) return;
    setComparePreviewLoading(false);
  } catch (error) {
    if (requestId !== comparePreviewRequestId) return;
    closeComparePreview();
    showToast(error.message || "對比預覽失敗", true);
  } finally {
    if (requestId === comparePreviewRequestId || comparePreview.classList.contains("hidden")) {
      updateUI();
    }
  }
}

function closeComparePreview() {
  comparePreviewRequestId += 1;
  comparePreview.classList.add("hidden");
  comparePreview.setAttribute("aria-hidden", "true");
  comparePreviewExcel.innerHTML = "";
  setComparePreviewLoading(false);
  resetComparePdfViewer();
  document.body.style.overflow = "";
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

let imageSaveTarget = null;

function buildVoucherImageFilenameBase(index) {
  const num = String(index || 1).padStart(2, "0");
  return `憑證-${num}`;
}

function hideImageSaveMenu() {
  if (!imageSaveMenu) return;
  imageSaveMenu.classList.add("hidden");
  imageSaveMenu.hidden = true;
  imageSaveTarget = null;
}

function showImageSaveMenu(event, dataUrl, filenameBase) {
  if (!imageSaveMenu || !dataUrl) return;
  event.preventDefault();
  event.stopPropagation();

  imageSaveTarget = { dataUrl, filenameBase: filenameBase || "憑證" };
  imageSaveMenu.classList.remove("hidden");
  imageSaveMenu.hidden = false;

  const padding = 8;
  const menuWidth = imageSaveMenu.offsetWidth;
  const menuHeight = imageSaveMenu.offsetHeight;
  let x = event.clientX;
  let y = event.clientY;
  if (x + menuWidth > window.innerWidth - padding) {
    x = window.innerWidth - menuWidth - padding;
  }
  if (y + menuHeight > window.innerHeight - padding) {
    y = window.innerHeight - menuHeight - padding;
  }
  imageSaveMenu.style.left = `${Math.max(padding, x)}px`;
  imageSaveMenu.style.top = `${Math.max(padding, y)}px`;
}

function convertDataUrlToImageBlob(dataUrl, format) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.onload = () => {
      const canvas = document.createElement("canvas");
      canvas.width = image.naturalWidth || image.width;
      canvas.height = image.naturalHeight || image.height;
      if (!canvas.width || !canvas.height) {
        reject(new Error("無法讀取憑證圖片"));
        return;
      }
      const ctx = canvas.getContext("2d");
      if (format === "jpg") {
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);
      }
      ctx.drawImage(image, 0, 0);
      const mimeType = format === "png" ? "image/png" : "image/jpeg";
      const quality = format === "jpg" ? 0.95 : undefined;
      canvas.toBlob((blob) => {
        if (!blob) {
          reject(new Error("無法產生圖檔"));
          return;
        }
        resolve(blob);
      }, mimeType, quality);
    };
    image.onerror = () => reject(new Error("無法讀取憑證圖片"));
    image.src = dataUrl;
  });
}

async function saveVoucherImageAs(format) {
  if (!imageSaveTarget?.dataUrl) return;
  const { dataUrl, filenameBase } = imageSaveTarget;
  hideImageSaveMenu();
  try {
    const blob = await convertDataUrlToImageBlob(dataUrl, format);
    const extension = format === "png" ? "png" : "jpg";
    const filename = `${filenameBase}.${extension}`;
    triggerDownload(blob, filename);
    showToast(`已儲存 ${filename}`);
  } catch (error) {
    showToast(error.message || "儲存失敗", true);
  }
}

async function downloadExport(kind) {
  if (!validateExpenses()) return;

  const missingContent = getMissingContentIndices();

  const buttons = [exportExcel, exportPdf, exportWord];
  buttons.forEach((btn) => (btn.disabled = true));

  try {
    const payload = buildPayload();
    let blob;
    let extension;
    if (kind === "excel") {
      blob = await generateExpenseWorkbook(payload);
      extension = "xlsx";
    } else if (kind === "pdf") {
      blob = await generateExpensePdf(payload.expenses);
      extension = "pdf";
    } else if (kind === "word") {
      blob = await generateExpenseWord(payload.expenses);
      extension = "docx";
    } else {
      throw new Error("不支援的匯出格式");
    }

    const filename = buildReportFilename(payload.expenses[0].date, payload.employee_name, extension);
    triggerDownload(blob, filename);

    if (missingContent.length) {
      showToast(
        `匯出成功（注意：第 ${missingContent.join("、")} 筆缺少內容）`,
        false,
        true
      );
    } else {
      showToast("匯出成功");
    }
  } catch (error) {
    showToast(error.message || "匯出失敗", true);
  } finally {
    updateUI();
  }
}

dropzone.addEventListener("click", (event) => {
  if (event.target.closest("button")) return;
  fileInput.click();
});

dropzone.addEventListener("mouseenter", () => {
  dropzoneHovered = true;
  const active = document.activeElement;
  if (!active?.closest("input, textarea, select")) {
    dropzone.focus({ preventScroll: true });
  }
});

dropzone.addEventListener("mouseleave", () => {
  dropzoneHovered = false;
});

document.addEventListener(
  "paste",
  async (event) => {
    if (!dropzoneHovered && !awaitingButtonPaste) return;
    if (event.target.closest("input, textarea, select")) return;
    const files = filesFromClipboardData(event.clipboardData);
    if (!files.length) return;
    event.preventDefault();
    cancelAwaitingButtonPaste();
    await addFiles(files);
  },
  true
);

function bindPasteImageButton(btn) {
  btn?.addEventListener("click", async (event) => {
    event.stopPropagation();
    await pasteImagesFromClipboard();
  });
}

bindPasteImageButton(pasteImageBtn);
bindPasteImageButton(pasteImageFloatBtn);

fileInput.addEventListener("change", async (e) => {
  const added = await addFiles(e.target.files);
  if (!added) {
    showToast("請選擇 JPG、PNG 等圖片檔案", true);
  }
  fileInput.value = "";
});

previewExcelBtn.addEventListener("click", openExcelPreview);
previewPdfBtn.addEventListener("click", openPdfPreview);
previewCompareBtn.addEventListener("click", openComparePreview);
excelPreviewClose.addEventListener("click", closeExcelPreview);
excelPreviewBackdrop.addEventListener("click", closeExcelPreview);
pdfPreviewClose.addEventListener("click", closePdfPreview);
pdfPreviewBackdrop.addEventListener("click", closePdfPreview);
comparePreviewClose.addEventListener("click", closeComparePreview);
comparePreviewBackdrop.addEventListener("click", closeComparePreview);
exportExcel.addEventListener("click", () => downloadExport("excel"));
exportPdf.addEventListener("click", () => downloadExport("pdf"));
exportWord.addEventListener("click", () => downloadExport("word"));
saveDraftBtn.addEventListener("click", saveDraft);
saveDraftToFileBtn.addEventListener("click", saveDraftToFile);
clearDraftBtn.addEventListener("click", clearDraft);
layoutToggleGroup?.addEventListener("click", (event) => {
  const btn = event.target.closest(".toggle-btn");
  if (!btn) return;
  if (btn.dataset.view === "table") {
    if (isTableViewMode()) return;
    setViewMode("table");
    return;
  }
  const cols = Number(btn.dataset.cols);
  if (isTableViewMode()) {
    setViewMode("cards", { cols });
    return;
  }
  if (cols === currentLayoutCols) return;
  setLayoutCols(cols);
});
sortByDateBtn.addEventListener("click", sortExpensesByDate);
sortByAmountBtn.addEventListener("click", sortExpensesByAmount);
loadDraftBtn.addEventListener("click", openDraftFromPicker);
draftInput.addEventListener("change", async (e) => {
  const file = e.target.files?.[0];
  if (file) await loadDraftFile(file);
  draftInput.value = "";
});

imagePreviewClose.addEventListener("click", closeImagePreview);
imagePreviewBackdrop.addEventListener("click", closeImagePreview);
imagePreviewStageWrap.addEventListener("wheel", handlePreviewZoomWheel, { passive: false });
imagePreviewStageWrap.addEventListener("mousedown", handlePreviewPanStart);
imagePreviewStageWrap.addEventListener("auxclick", handlePreviewMiddleClick);
imagePreviewStageWrap.addEventListener("contextmenu", (event) => {
  if (!previewExpense?.image) return;
  const match = imagePreviewCaption.textContent?.match(/#(\d+)/);
  const fallbackIndex = expenses.findIndex((item) => item.id === previewExpense.id) + 1;
  const index = match?.[1] || (fallbackIndex > 0 ? fallbackIndex : 1);
  showImageSaveMenu(event, previewExpense.image, buildVoucherImageFilenameBase(index));
});
imageSaveMenu?.addEventListener("click", (event) => {
  const item = event.target.closest("[data-format]");
  if (!item) return;
  event.preventDefault();
  saveVoucherImageAs(item.dataset.format);
});
document.addEventListener("pointerdown", (event) => {
  if (!imageSaveMenu || imageSaveMenu.hidden) return;
  if (imageSaveMenu.contains(event.target)) return;
  hideImageSaveMenu();
});
window.addEventListener("resize", hideImageSaveMenu);
window.addEventListener("scroll", hideImageSaveMenu, true);
document.addEventListener("mousemove", handlePreviewPanMove);
document.addEventListener("mouseup", handlePreviewPanEnd);
window.addEventListener("blur", stopPreviewPan);
runOcrBtn.addEventListener("click", runOcrOnPreview);
clearOcrBtn.addEventListener("click", clearOcrCache);
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && imageSaveMenu && !imageSaveMenu.hidden) {
    hideImageSaveMenu();
    return;
  }
  if (e.key === "Escape" && !excelPreview.classList.contains("hidden")) {
    closeExcelPreview();
    return;
  }
  if (e.key === "Escape" && !pdfPreview.classList.contains("hidden")) {
    closePdfPreview();
    return;
  }
  if (e.key === "Escape" && !comparePreview.classList.contains("hidden")) {
    closeComparePreview();
    return;
  }
  if (e.key === "Escape" && !imagePreview.classList.contains("hidden")) {
    closeImagePreview();
    return;
  }
  if (e.key === "Escape" && clipboardPasteOfferActive) {
    cancelClipboardPasteOffer();
    return;
  }

  if (e.key === "Enter" && clipboardPasteOfferActive) {
    if (e.target.closest("input, textarea, select, [contenteditable='true']")) return;
    if (e.isComposing) return;
    e.preventDefault();
    confirmClipboardPasteOffer();
    return;
  }

  const isSave = (e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s" && !e.shiftKey && !e.altKey;
  if (isSave) {
    e.preventDefault();
    if (expenses.length) saveDraftToFile();
    return;
  }

  const isUndo = (e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z" && !e.shiftKey;
  if (!isUndo) return;
  if (e.target.closest("input, textarea, select")) return;

  e.preventDefault();
  undoDeleteExpense();
});

function updateBackToTopVisibility() {
  if (!backToTopBtn) return;
  backToTopBtn.classList.toggle("hidden", window.scrollY < 240);
}

backToTopBtn?.addEventListener("click", () => {
  window.scrollTo({ top: 0, behavior: "smooth" });
});

window.addEventListener("scroll", updateBackToTopVisibility, { passive: true });

checkExportLibraries();
initTheme();
initExpenseSearch();
initPreviewFormBindings();
initExpenseListSortable();
initPageFileDrop();
loadLayoutPreference();
updateSectionDesc();
updateBackToTopVisibility();
updateUI();
