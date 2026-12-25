/**
 * SheetGuard for Google Sheets (Editor Add-on)
 * Least-privilege scopes: spreadsheets.currentonly + script.container.ui (zero external network access).
 * 1. Shopify & Google Merchant Center (GMC) Feed Auditor (Title, Price, GTIN/EAN/UPC checksum, URL)
 * 2. EU B2B Invoice IBAN (MOD-97), EU VAT ID & Net+Tax=Gross (EN 16931 BR-CO-15) Auditor
 * Monetized via Creem Pro License Key (https://einvoice.ii-x.com/#pricing)
 */

const FREE_ROW_LIMIT = 50;

function onInstall(e) {
  onOpen(e);
}

function onOpen(e) {
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem("Open Audit & Fix Sidebar", "showSidebar")
    .addItem("Insert Sample EU Invoice Table", "insertSampleInvoices")
    .addItem("Activate Pro License Key", "promptLicenseKey")
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile("Sidebar")
    .setTitle("SheetGuard — Feed & EU Invoice Auditor");
  SpreadsheetApp.getUi().showSidebar(html);
}

function isProUser() {
  const key = PropertiesService.getUserProperties().getProperty("SHEETGUARD_LICENSE_KEY") || "";
  return /^(ff_live_|acg_live_|cra_live_)[a-f0-9]{16,}$/i.test(key.trim());
}

function promptLicenseKey() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt(
    "Activate SheetGuard Pro",
    "Enter your Creem Pro License Key (unlock unlimited rows — get one at https://einvoice.ii-x.com/#pricing):",
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() === ui.Button.OK) {
    const val = (res.getResponseText() || "").trim();
    PropertiesService.getUserProperties().setProperty("SHEETGUARD_LICENSE_KEY", val);
    ui.alert(
      isProUser()
        ? "Pro license activated — unlimited rows unlocked."
        : "Key saved. Please double-check key format (ff_live_...) if Pro features remain locked."
    );
  }
}

function insertSampleInvoices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const rows = [
    ["Invoice_No", "Seller_VAT_ID", "IBAN", "Net_EUR", "Tax_EUR", "Gross_EUR"],
    ["RE-2027-001", "DE123456789", "DE89370400440532013000", 1000.00, 190.00, 1190.00],
    ["RE-2027-002", "DE999", "DE00370400440532013000", 500.00, 95.00, 600.00],
    ["FA-2027-003", "FR12345678901", "FR7630006000011234567890189", 250.00, 50.00, 300.00]
  ];
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  return { ok: true, message: "Inserted 3 sample EU invoice rows (row 3 intentionally has invalid VAT ID, IBAN, and gross total)." };
}

function clearHighlights() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const range = sheet.getDataRange();
  if (range.getNumRows() > 1) {
    sheet.getRange(2, 1, range.getNumRows() - 1, range.getNumColumns()).setBackground(null);
  }
  return { ok: true, message: "Cleared cell highlights." };
}

function isValidGtin(raw) {
  const digits = String(raw || "").replace(/\D/g, "");
  if (![8, 12, 13, 14].includes(digits.length)) return false;
  let sum = 0;
  for (let i = 0; i < digits.length - 1; i++) {
    const n = parseInt(digits[digits.length - 2 - i], 10);
    sum += i % 2 === 0 ? n * 3 : n;
  }
  const check = (10 - (sum % 10)) % 10;
  return check === parseInt(digits[digits.length - 1], 10);
}

function isValidIban(raw) {
  const clean = String(raw || "").replace(/\s+/g, "").toUpperCase();
  if (!/^[A-Z]{2}[0-9]{2}[A-Z0-9]{11,30}$/.test(clean)) return false;
  const rearranged = clean.slice(4) + clean.slice(0, 4);
  const expanded = rearranged.replace(/[A-Z]/g, (c) => String(c.charCodeAt(0) - 55));
  let mod = 0;
  for (let i = 0; i < expanded.length; i += 7) {
    mod = parseInt(String(mod) + expanded.slice(i, i + 7), 10) % 97;
  }
  return mod === 1;
}

function runShopifyGmcAudit() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return { ok: false, error: "Need at least a header row and 1 data row." };

  const pro = isProUser();
  const headers = data[0].map((h) => String(h || "").trim().toLowerCase());
  const titleIdx = headers.findIndex((h) => h === "title" || h === "product title");
  const priceIdx = headers.findIndex((h) => h.includes("price"));
  const gtinIdx = headers.findIndex((h) => h.includes("gtin") || h.includes("barcode") || h.includes("ean") || h.includes("upc"));
  const urlIdx = headers.findIndex((h) => h === "link" || h.includes("image"));

  const maxRows = pro ? data.length - 1 : Math.min(data.length - 1, FREE_ROW_LIMIT);
  let issues = 0;
  const bg = sheet.getRange(2, 1, maxRows, headers.length).getBackgrounds();

  for (let r = 0; r < maxRows; r++) {
    const row = data[r + 1];
    if (titleIdx >= 0 && (!String(row[titleIdx] || "").trim() || String(row[titleIdx]).length > 150)) {
      bg[r][titleIdx] = "#fecaca";
      issues++;
    }
    if (priceIdx >= 0 && !(parseFloat(String(row[priceIdx] || "").replace(/[^0-9.]/g, "")) > 0)) {
      bg[r][priceIdx] = "#fecaca";
      issues++;
    }
    if (gtinIdx >= 0 && String(row[gtinIdx] || "").trim() && !isValidGtin(row[gtinIdx])) {
      bg[r][gtinIdx] = "#fecaca";
      issues++;
    }
    if (urlIdx >= 0 && String(row[urlIdx] || "").trim() && !/^https?:\/\//i.test(String(row[urlIdx]).trim())) {
      bg[r][urlIdx] = "#fecaca";
      issues++;
    }
  }
  sheet.getRange(2, 1, maxRows, headers.length).setBackgrounds(bg);
  return {
    ok: true,
    rowsScanned: maxRows,
    totalRows: data.length - 1,
    issuesFound: issues,
    hitFreeCap: !pro && (data.length - 1) > FREE_ROW_LIMIT
  };
}

function runEuInvoiceAudit() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return { ok: false, error: "Need at least a header row and 1 invoice row." };

  const pro = isProUser();
  const headers = data[0].map((h) => String(h || "").trim().toLowerCase());
  const ibanIdx = headers.findIndex((h) => h.includes("iban"));
  const vatIdx = headers.findIndex((h) => h.includes("vat_id") || h.includes("ust") || h === "vat");
  const netIdx = headers.findIndex((h) => h.includes("net"));
  const taxIdx = headers.findIndex((h) => h.includes("tax") || h.includes("mwst"));
  const grossIdx = headers.findIndex((h) => h.includes("gross") || h.includes("total"));

  const maxRows = pro ? data.length - 1 : Math.min(data.length - 1, FREE_ROW_LIMIT);
  let issues = 0;
  const bg = sheet.getRange(2, 1, maxRows, headers.length).getBackgrounds();

  for (let r = 0; r < maxRows; r++) {
    const row = data[r + 1];
    if (ibanIdx >= 0 && String(row[ibanIdx] || "").trim() && !isValidIban(row[ibanIdx])) {
      bg[r][ibanIdx] = "#fecaca";
      issues++;
    }
    if (vatIdx >= 0 && String(row[vatIdx] || "").trim() && !/^[A-Z]{2}[A-Z0-9]{7,12}$/i.test(String(row[vatIdx]).replace(/\s+/g, ""))) {
      bg[r][vatIdx] = "#fecaca";
      issues++;
    }
    if (netIdx >= 0 && taxIdx >= 0 && grossIdx >= 0) {
      const net = parseFloat(row[netIdx]) || 0;
      const tax = parseFloat(row[taxIdx]) || 0;
      const gross = parseFloat(row[grossIdx]) || 0;
      if (Math.abs((net + tax) - gross) > 0.02) {
        bg[r][grossIdx] = "#fecaca";
        issues++;
      }
    }
  }
  sheet.getRange(2, 1, maxRows, headers.length).setBackgrounds(bg);
  return {
    ok: true,
    rowsScanned: maxRows,
    totalRows: data.length - 1,
    issuesFound: issues,
    hitFreeCap: !pro && (data.length - 1) > FREE_ROW_LIMIT
  };
}
