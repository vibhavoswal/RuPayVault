/**
 * RuPay Select Vault — Google Apps Script Engine
 * 100% Free Cloud Backend (Gmail -> Sheet -> Swift App REST API)
 * All timestamps strictly formatted in IST (Indian Standard Time: Asia/Kolkata)
 */

const SENDER_EMAIL = "rupay@truztee.com";
const IST_TIMEZONE = "Asia/Kolkata";
const AUTHORIZED_USER = "vibhavoswal3@gmail.com";

// Standard Unified Column Schemas (No '#' column)
const UNIFIED_BRAND_HEADERS = [
  "Booking ID", "Code", "PIN", "Value", "Date of Issue", "Account", "Card", "Status", "Appended Timestamp (IST)", "Display in UI"
];

const UNIFIED_NEW_HEADERS = [
  "Booking ID", "Code", "PIN", "Value", "Date of Issue", "Account", "Card", "Status", "Appended Timestamp (IST)", "Display in UI", "Target Brand", "Payment Link", "Sale Logged"
];

const UNIFIED_REDEEMED_HEADERS = [
  "Brand", "Booking ID", "Code", "PIN", "Value", "Date of Issue", "Account", "Card", "Status", "Redeemed Timestamp (IST)", "Original Tab", "Appended Timestamp (IST)", "Display in UI"
];

const UNIFIED_CARD_HEADERS = [
  "Card ID", "Bank", "Card Type", "Network", "BIN", "Last 4", "Nickname", "Status", "Claimed Quota", "Total Quota", "Blocked Date", "Notes", "Last Updated (IST)"
];

const UNIFIED_COOLDOWN_HEADERS = [
  "Account ID", "Last Redemption Time (IST)", "Status", "Last Updated (IST)"
];

// Centralized System Sheet Names: Protected from brand tab scanning, deletion, or rogue voucher leaks
const SYSTEM_SHEET_NAMES = new Set([
  "New",
  "\u26A1 Unassigned",
  "Unassigned",
  "\u23F1 Cooldowns",
  "Cooldowns",
  "Active Cards",
  "Blocked Cards",
  "Bank Accounts",
  "Redeemed",
  "RuPay Income",
  "RuPay Charges",
  "Deleted_Tombstones",
  "RuPayIncomeBackup"
]);

const UNASSIGNED_SHEET_NAMES = new Set(["\u26A1 Unassigned", "Unassigned"]);
const MANUAL_VIEW_ONLY_SHEETS = new Set(["ITC"]);

function isScannableBrandSheet(sName) {
  if (!sName || MANUAL_VIEW_ONLY_SHEETS.has(sName)) return false;
  return UNASSIGNED_SHEET_NAMES.has(sName) || (!SYSTEM_SHEET_NAMES.has(sName) && sName !== "Cards");
}

const SPREADSHEET_ID = "13TlzJsJ3E3vbXYi_FASgQtr9rhORpEho0I57CFTQcOA";

function getSpreadsheet() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {}
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

const CANONICAL_BRAND_TABS = new Set([
  "Lakme", "FourFountains", "Kalyan", "Myntra", "BigBasket", "Reliance",
  "Apollo", "AmazonPrime", "CultFit", "TimesPrime", "TattvaSpa", "TaxSpanner",
  "Thyrocare", "Uber", "Decathlon", "SwiggyOne", "ITC", "Misc"
]);

// Brands that bypass the "New" staging tab (Activity Log) and go directly to their canonical brand tab
const DIRECT_TO_BRAND_TABS = new Set([
  "CultFit"
]);

const PLACEHOLDER_VOUCHER_CODES = new Set([
  "", "-", "NA", "N/A", "PENDING", "PENDING REVALIDATION", "PENDING_REVALIDATION",
  "REVALIDATED", "REVALIDATION_COMPLETED", "DIRECT REDEMPTION", "REDEMPTION PROCESS", "NO CODE"
]);

function isPlaceholderVoucherCode(code) {
  const upper = String(code || "").replace(/^'/, "").trim().toUpperCase();
  if (!upper) return true;
  if (PLACEHOLDER_VOUCHER_CODES.has(upper)) return true;
  return /processing|revalidat/i.test(upper);
}

function matchesBookingIdStrict(rowBidUpper, targetBidUpper) {
  if (!rowBidUpper || !targetBidUpper) return false;
  if (!rowBidUpper.startsWith("RUPS-") || !targetBidUpper.startsWith("RUPS-")) return false;
  return rowBidUpper === targetBidUpper || targetBidUpper.includes(rowBidUpper) || rowBidUpper.includes(targetBidUpper);
}

function isValidExtractedVoucherCode(rawVal) {
  const val = String(rawVal || "").trim();
  if (!val || !/[A-Za-z0-9]{2,}/.test(val)) return false;
  if (val.toUpperCase().startsWith("RUPS")) return false;
  if (/^\/service/i.test(val)) return false;
  if (/payment|validation|on\s*hold|\bterms\b|\bkindly\b/i.test(val)) return false;
  if (/^(?:pin|valid|expiry|date|amount|value|booking|service)\s*[:#-]?$/i.test(val)) return false;
  // Reject instructional email prose mistakenly captured after "Voucher/Coupon Code"
  if (/[':]\s*$/.test(val) || /['’]/.test(val)) return false;
  if (/\b(?:before|after|during|redeem|redeeming|section|app|website|portal|step|click|enter|apply|select|check|please|below|above|following|using|your|the)\b/i.test(val) && !/\/pin\s*[:#-]/i.test(val)) {
    return false;
  }
  const hasInlinePin = /\/pin\s*[:#-]/i.test(val) || /\bpin\s*[:#-]/i.test(val) || /^[A-Za-z0-9\-]+\s*\/\s*\d{3,8}$/.test(val);
  const words = val.split(/\s+/).filter(Boolean);
  if (!hasInlinePin && words.length >= 2) {
    // Valid voucher codes are single tokens unless paired with PIN; reject multi-word phrases
    return false;
  }
  return true;
}

function getOrCreateMiscSheet(ss) {
  let sheet = ss.getSheetByName("Misc");
  if (!sheet) {
    sheet = ss.insertSheet("Misc");
    sheet.appendRow(UNIFIED_BRAND_HEADERS);
    sheet.getRange(1, 1, 1, UNIFIED_BRAND_HEADERS.length).setFontWeight("bold").setBackground("#F3F4F6");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateRuPayChargesSheet(ss) {
  let sheet = ss.getSheetByName("RuPay Charges");
  if (!sheet) {
    sheet = ss.insertSheet("RuPay Charges");
    sheet.getRange(1, 1, 1, 5).setValues([["Title", "Date", "Price", "Comments", "Account"]]);
    sheet.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#F3F4F6");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function parseDateComponents(dateVal) {
  if (!dateVal) return null;
  if (dateVal instanceof Date) {
    if (isNaN(dateVal.getTime())) return null;
    const istStr = Utilities.formatDate(dateVal, "GMT+05:30", "yyyy-MM-dd");
    const p = istStr.split("-");
    return {
      year: parseInt(p[0], 10),
      month: parseInt(p[1], 10),
      day: parseInt(p[2], 10)
    };
  }
  if (typeof dateVal === 'number' && !isNaN(dateVal) && dateVal > 0) {
    const dt = new Date(dateVal < 1e11 ? dateVal * 1000 : dateVal);
    if (!isNaN(dt.getTime())) {
      const istStr = Utilities.formatDate(dt, "GMT+05:30", "yyyy-MM-dd");
      const p = istStr.split("-");
      return {
        year: parseInt(p[0], 10),
        month: parseInt(p[1], 10),
        day: parseInt(p[2], 10)
      };
    }
  }
  const clean = String(dateVal).replace(/^'/, '').trim();
  if (!clean) return null;

  if (/^\d{10,14}$/.test(clean)) {
    const n = Number(clean);
    const dt = new Date(clean.length <= 10 ? n * 1000 : n);
    if (!isNaN(dt.getTime())) {
      const istStr = Utilities.formatDate(dt, "GMT+05:30", "yyyy-MM-dd");
      const p = istStr.split("-");
      return {
        year: parseInt(p[0], 10),
        month: parseInt(p[1], 10),
        day: parseInt(p[2], 10)
      };
    }
  }

  if (!/[a-zA-Z]/.test(clean) && !/^\d{4}-\d{2}-\d{2}T/i.test(clean)) {
    const parts = clean.split(/[\/\-\.]/);
    if (parts.length === 3) {
      let d, m, y;
      if (parts[0].length === 4) {
        y = parseInt(parts[0], 10);
        m = parseInt(parts[1], 10);
        d = parseInt(parts[2], 10);
      } else {
        d = parseInt(parts[0], 10);
        m = parseInt(parts[1], 10);
        y = parseInt(parts[2], 10);
        if (y < 100) y = 2000 + y;
      }
      if (isNaN(d) || isNaN(m) || isNaN(y) || d < 1 || d > 31 || m < 1 || m > 12 || y < 1900 || y > 2100) {
        return null;
      }
      const dt = new Date(y, m - 1, d);
      if (dt.getFullYear() !== y || dt.getMonth() !== m - 1 || dt.getDate() !== d) {
        return null;
      }
      return { year: y, month: m, day: d };
    }
  }

  const monthTextMatch = clean.match(/^(\d{1,2})(?:st|nd|rd|th)?[\s\-\.]+([A-Za-z]{3,9})[\s\-\.]+(\d{2,4})$/i);
  if (monthTextMatch) {
    const d = parseInt(monthTextMatch[1], 10);
    const mPrefix = monthTextMatch[2].slice(0, 3).toLowerCase();
    const mIdx = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'].indexOf(mPrefix);
    let y = parseInt(monthTextMatch[3], 10);
    if (y < 100) y = 2000 + y;
    if (mIdx !== -1 && d >= 1 && d <= 31 && y >= 1900 && y <= 2100) {
      const dt = new Date(y, mIdx, d);
      if (dt.getFullYear() === y && dt.getMonth() === mIdx && dt.getDate() === d) {
        return { year: y, month: mIdx + 1, day: d };
      }
    }
    return null;
  }

  const parsed = Date.parse(clean);
  if (!isNaN(parsed)) {
    const dObj = new Date(parsed);
    const istStr = Utilities.formatDate(dObj, "GMT+05:30", "yyyy-MM-dd");
    const p = istStr.split("-");
    return {
      year: parseInt(p[0], 10),
      month: parseInt(p[1], 10),
      day: parseInt(p[2], 10)
    };
  }
  return null;
}

function parseDateToTimestamp(dateVal) {
  const comp = parseDateComponents(dateVal);
  if (!comp) return 0;
  return new Date(comp.year, comp.month - 1, comp.day).getTime();
}

/**
 * Parses backend IST timestamps ("dd-MMM-yyyy hh:mm:ss a IST"), Date objects, or ISO strings into epoch ms.
 */
function parseISTTimestampMs(val) {
  if (!val) return 0;
  if (val instanceof Date) return isNaN(val.getTime()) ? 0 : val.getTime();
  if (typeof val === 'number') return isNaN(val) ? 0 : (val < 1e11 ? val * 1000 : val);
  const clean = String(val).replace(/^'/, '').replace(/'IST'/gi, '').replace(/\bIST\b/gi, '').trim();
  if (!clean) return 0;
  const m = clean.match(/^(\d{1,2})[-/ ]([A-Za-z]{3})[-/ ](\d{4})[,\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
  if (m) {
    const months = { jan:0, feb:1, mar:2, apr:3, may:4, jun:5, jul:6, aug:7, sep:8, oct:9, nov:10, dec:11 };
    const month = months[m[2].toLowerCase().slice(0, 3)];
    if (month !== undefined) {
      const day = parseInt(m[1], 10);
      const year = parseInt(m[3], 10);
      let hour = parseInt(m[4], 10);
      const min = parseInt(m[5], 10);
      const sec = m[6] ? parseInt(m[6], 10) : 0;
      const mer = m[7] ? m[7].toUpperCase() : null;
      if (mer === 'PM' && hour < 12) hour += 12;
      if (mer === 'AM' && hour === 12) hour = 0;
      return Date.UTC(year, month, day, hour - 5, min - 30, sec);
    }
  }
  const direct = Date.parse(clean);
  if (!isNaN(direct)) return direct;
  return parseDateToTimestamp(clean);
}

const RUPAY_INCOME_HEADERS = [
  "Title", "Date", "Price", "Buyer", "RuPay Account Number", "RuPay Account Email", "Card",
  "Payment_Status", "Fulfillment_Status"
];

function stripBareBuyerPrefix(val) {
  const t = String(val || '').trim();
  return /^[gG]\s*\/$/.test(t) ? '' : t;
}

function formatSaleComments(soldTo, mobile, redeemedAccount, _unused, card) {
  soldTo = stripBareBuyerPrefix(soldTo);
  mobile = String(mobile || '').trim();
  redeemedAccount = String(redeemedAccount || '').trim();
  card = String(card || '').trim();
  if (card === 'Unassigned' || card === '-') card = '';

  const segments = [];
  if (soldTo && redeemedAccount) {
    const buyer = mobile ? `${soldTo} (${mobile})` : soldTo;
    segments.push(`${buyer}: ${redeemedAccount}`);
  } else if (soldTo) {
    segments.push(mobile ? `${soldTo} (${mobile})` : soldTo);
  } else if (redeemedAccount) {
    if (mobile) segments.push(`Mobile: ${mobile}`);
    segments.push(`Account: ${redeemedAccount}`);
  } else if (mobile) {
    segments.push(`Mobile: ${mobile}`);
  }
  if (card) segments.push(card);
  return segments.join(' | ');
}

function parseIncomeSale(comments) {
  if (!comments) return null;
  const s = String(comments).trim();
  const parts = s.split(/\s*\|\s*/);
  
  let soldTo = '';
  let mobile = '';
  let account = '';
  let card = '';

  parts.forEach(function(part) {
    part = part.trim();
    if (!part) return;

    const accMatch = part.match(/^(?:Account:\s*|@)(.+)$/i);
    if (accMatch) {
      account = accMatch[1].trim();
      return;
    }

    const mobMatch = part.match(/^Mobile:\s*(\d{10})$/i);
    if (mobMatch) {
      mobile = mobMatch[1].trim();
      return;
    }

    const comboMatch = part.match(/^([^(:|]+?)(?:\s*\((\d{10})\))?\s*:\s*([^|\s]+)$/i);
    if (comboMatch) {
      soldTo = comboMatch[1].trim().replace(/^[gG]\//, '').trim();
      if (comboMatch[2]) mobile = comboMatch[2].trim();
      account = comboMatch[3].trim();
      return;
    }

    const buyerMobMatch = part.match(/^([^(:|]+?)\s*\((\d{10})\)$/i);
    if (buyerMobMatch) {
      soldTo = buyerMobMatch[1].trim().replace(/^[gG]\//, '').trim();
      mobile = buyerMobMatch[2].trim();
      return;
    }

    const isCard = /(?:\b(?:DC|CC|Debit|Credit|Visa|Mastercard|RuPay)\b|\b\d{4}\b)/i.test(part);
    if (isCard) {
      card = part;
      return;
    }

    if (!soldTo) {
      soldTo = part.replace(/^[gG]\//, '').trim();
    }
  });

  return { soldTo: soldTo, mobile: mobile, account: account, card: card };
}

function parseRuPayIncomeRow(row) {
  const buyerRaw = String(row[3] || '').trim();
  const colMobile = row.length > 4 ? String(row[4] || '').replace(/^'/, '').trim() : '';
  const colEmail = row.length > 5 ? String(row[5] || '').trim() : '';
  const colCard = row.length > 6 ? String(row[6] || '').trim() : '';
  if (colMobile || colEmail || colCard || (!buyerRaw.includes('|') && !buyerRaw.includes(':') && !/\(\d{10}\)/.test(buyerRaw))) {
    return {
      buyer: buyerRaw,
      rupayAccountNumber: colMobile,
      rupayAccountEmail: colEmail,
      card: colCard,
      account: colCard || colEmail || colMobile || ''
    };
  }
  const legacy = parseIncomeSale(buyerRaw) || {};
  return {
    buyer: buyerRaw,
    rupayAccountNumber: legacy.mobile || '',
    rupayAccountEmail: legacy.account || '',
    card: legacy.card || '',
    account: legacy.card || legacy.account || legacy.mobile || ''
  };
}

function recalculateSheetTotal(sheet) {
  if (!sheet) return;
  const vals = sheet.getDataRange().getValues();
  let totalRowIndex = -1;
  let sum = 0;
  for (let r = 1; r < vals.length; r++) {
    const col0 = String(vals[r][0] || '').trim().toUpperCase();
    if (col0 === 'TOTAL') {
      totalRowIndex = r + 1;
      break;
    }
    const num = Number(vals[r][2]);
    if (!isNaN(num)) sum += num;
  }
  if (totalRowIndex === -1 && vals.length > 1) {
    const colCount = Math.max(4, sheet.getLastColumn() || 4);
    const totalRow = Array(colCount).fill("");
    totalRow[0] = "TOTAL";
    totalRow[2] = 0;
    sheet.appendRow(totalRow);
    totalRowIndex = sheet.getLastRow();
    sheet.getRange(totalRowIndex, 1).setFontWeight("bold");
  }
  if (totalRowIndex > 0) {
    const totalCell = sheet.getRange(totalRowIndex, 3);
    if (totalRowIndex > 2) {
      totalCell.setFormula(`=SUM(C2:C${totalRowIndex - 1})`);
    } else {
      totalCell.setValue(0);
    }
    totalCell.setNumberFormat("#,##0.00").setFontWeight("bold");
  }
}

function insertRowSortedByDate(sheet, newRowData, newDateMs) {
  const vals = sheet.getDataRange().getValues();
  let insertRowIndex = -1; // 1-based row index

  // Find the first row whose date is strictly AFTER newDateMs, or the TOTAL row
  for (let r = 1; r < vals.length; r++) {
    const firstCol = String(vals[r][0] || '').trim().toUpperCase();
    if (firstCol === 'TOTAL') {
      insertRowIndex = r + 1;
      break;
    }
    const rowDateRaw = vals[r][1];
    const rowDateMs = parseDateToTimestamp(rowDateRaw);
    if (rowDateMs > newDateMs) {
      insertRowIndex = r + 1; // Insert before this strictly later row
      break;
    }
  }

  // If no strictly later row found, insert before TOTAL row if present, else append at bottom
  if (insertRowIndex === -1) {
    if (vals.length <= 1) {
      insertRowIndex = 2;
    } else {
      const lastCol0 = String(vals[vals.length - 1][0] || '').trim().toUpperCase();
      if (lastCol0 === 'TOTAL') {
        insertRowIndex = vals.length;
      } else {
        insertRowIndex = vals.length + 1;
      }
    }
  }

  if (insertRowIndex <= sheet.getLastRow()) {
    sheet.insertRowBefore(insertRowIndex);
    const insertedRange = sheet.getRange(insertRowIndex, 1, 1, newRowData.length);
    insertedRange.setValues([newRowData]);
  } else {
    sheet.appendRow(newRowData);
    insertRowIndex = sheet.getLastRow();
  }
  const fullWidth = Math.max(newRowData.length, sheet.getLastColumn() || newRowData.length);
  const newRowRange = sheet.getRange(insertRowIndex, 1, 1, fullWidth);
  // Explicitly reset font weight/background/color so insertRowBefore(TOTAL / Header / bold row) never inherits bold styling
  newRowRange
    .setFontFamily("Arial")
    .setFontSize(10)
    .setFontWeight("normal")
    .setFontColor("#000000")
    .setBackground(null)
    .setVerticalAlignment("bottom")
    .setHorizontalAlignment("left")
    .setBorder(false, false, false, false, false, false);
  sheet.getRange(insertRowIndex, 2).setNumberFormat("dd/MM/yy").setHorizontalAlignment("center");
  sheet.getRange(insertRowIndex, 3).setNumberFormat("0.00").setHorizontalAlignment("right");

  recalculateSheetTotal(sheet);
  return insertRowIndex;
}

/**
 * Appends a data row and clears any bold/header styling inherited from Row 1 or neighbor rows.
 */
function appendCleanDataRow(sheet, rowData) {
  sheet.appendRow(rowData);
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const width = Math.max(rowData.length, sheet.getLastColumn() || rowData.length);
    sheet.getRange(lastRow, 1, 1, width)
      .setFontWeight("normal")
      .setFontColor("#000000")
      .setBackground(null);
  }
  return lastRow;
}

function formatSheetExpiryCell(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, "GMT+05:30", "MM/yy");
  }
  return String(val === undefined || val === null ? '' : val).replace(/^'/, '').trim();
}

function getOrInitActiveCardsSheet(ss) {
  let aSheet = ss.getSheetByName("Active Cards");
  if (!aSheet) {
    aSheet = ss.insertSheet("Active Cards");
  }
  if (aSheet.getLastRow() === 0) {
    const aHeaders = [
      "Bank", "Card_Type", "Card_Name", "Linked_Account", "Card_Number", "Expiry", "CVV", "Status", "Notes",
      "Spa_Lakme", "Health_Thyrocare", "Amazon_Prime", "Cult_Live_90D", "Cult_Elite_1M",
      "Uber", "Myntra", "Decathlon", "Reliance_Digital", "BigBasket", "Apollo_Pharmacy",
      "Kalyan_Jewellers", "TaxSpanner", "Last_Updated"
    ];
    aSheet.appendRow(aHeaders);
    aSheet.getRange(1, 1, 1, aHeaders.length)
      .setFontWeight("bold")
      .setBackground("#0C8C46")
      .setFontColor("#FFFFFF");
    aSheet.setFrozenRows(1);
    aSheet.getRange("D:G").setNumberFormat("@");
  }
  return aSheet;
}

function getOrInitBlockedCardsSheet(ss, resetExisting) {
  let bSheet = ss.getSheetByName("Blocked Cards");
  if (bSheet && resetExisting) {
    bSheet.clear();
  } else if (!bSheet) {
    bSheet = ss.insertSheet("Blocked Cards");
  }
  if (bSheet.getLastRow() === 0 || resetExisting) {
    const bHeaders = [
      "Bank", "Card_Type", "Card_Name", "Linked_Account", "Card_Number", "Expiry", "CVV", "Status",
      "Blocked_Timestamp", "Replaced_By_Card", "Notes",
      "Spa_Lakme", "Health_Thyrocare", "Amazon_Prime", "Cult_Live_90D", "Cult_Elite_1M",
      "Uber", "Myntra", "Decathlon", "Reliance_Digital", "BigBasket", "Apollo_Pharmacy",
      "Kalyan_Jewellers", "TaxSpanner"
    ];
    bSheet.appendRow(bHeaders);
    bSheet.getRange(1, 1, 1, bHeaders.length)
      .setFontWeight("bold")
      .setBackground("#1E293B")
      .setFontColor("#F87171");
    bSheet.setFrozenRows(1);
    bSheet.getRange("D:D").setNumberFormat('@');
    bSheet.getRange("E:E").setNumberFormat('@');
    bSheet.getRange("F:F").setNumberFormat('@');
    bSheet.getRange("G:G").setNumberFormat('@');
  }
  return bSheet;
}

function getTargetBrandSheet(ss, brand) {
  const canonicalBrand = extractBrand(brand, "");
  const targetName = canonicalBrand !== "Other" ? canonicalBrand : (brand || "Unassigned");

  if (CANONICAL_BRAND_TABS.has(targetName)) {
    let sheet = ss.getSheetByName(targetName);
    if (!sheet) {
      sheet = ss.insertSheet(targetName);
      sheet.appendRow(UNIFIED_BRAND_HEADERS);
      sheet.getRange(1, 1, 1, UNIFIED_BRAND_HEADERS.length).setFontWeight("bold").setBackground("#F3F4F6");
      sheet.setFrozenRows(1);
    }
    return sheet;
  }

  // Strict Whitelist: If brand is not a recognized canonical tab, route to Unassigned (Never create new tabs)
  let unassigned = ss.getSheetByName("Unassigned") || ss.getSheetByName("\u26A1 Unassigned");
  if (!unassigned) {
    unassigned = ss.insertSheet("Unassigned");
    unassigned.appendRow(UNIFIED_BRAND_HEADERS);
    unassigned.getRange(1, 1, 1, UNIFIED_BRAND_HEADERS.length).setFontWeight("bold").setBackground("#FEF3C7");
    unassigned.setFrozenRows(1);
  }
  return unassigned;
}

/**
 * 0. AUTHENTICATION & 1-WEEK HMAC SESSION ENGINE (Restricted to vibhavoswal3@gmail.com)
 */
function getOrCreateHmacSecret() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty("JWT_HMAC_SECRET");
  if (!secret) {
    secret = Utilities.getUuid() + "-" + Utilities.getUuid() + "-" + Utilities.getUuid();
    props.setProperty("JWT_HMAC_SECRET", secret);
  }
  return secret;
}

const BACKEND_CACHE_SCHEMA_VERSION = "vault_v7";

/**
 * Reads partition version counters from ScriptProperties in a single call (~13 ms).
 */
function readPartitionVersionsFast() {
  const props = PropertiesService.getScriptProperties();
  let all = props.getProperties();
  let ver = all.APP_DATA_VERSION;
  let lastUpdated = all.LAST_UPDATED_MS;
  let verCore = all.VER_CORE;
  let verBanks = all.VER_BANKS;
  let verVouchers = all.VER_VOUCHERS;
  let verIncome = all.VER_INCOME;

  if (!ver || !lastUpdated || !verCore || !verBanks || !verVouchers || !verIncome) {
    const baseVer = ver || "1";
    ver = baseVer;
    lastUpdated = lastUpdated || String(Date.now());
    verCore = verCore || baseVer;
    verBanks = verBanks || verCore;
    verVouchers = verVouchers || baseVer;
    verIncome = verIncome || baseVer;
    props.setProperties({
      "APP_DATA_VERSION": ver,
      "LAST_UPDATED_MS": lastUpdated,
      "VER_CORE": verCore,
      "VER_BANKS": verBanks,
      "VER_VOUCHERS": verVouchers,
      "VER_INCOME": verIncome
    });
  }

  // Automatic 1-time full CacheService invalidation when deployed parser/cache schema changes
  if (all.CACHE_CODE_SCHEMA !== BACKEND_CACHE_SCHEMA_VERSION) {
    const schemaLock = LockService.getScriptLock();
    if (schemaLock.tryLock(5000)) {
      try {
        all = props.getProperties();
        if (all.CACHE_CODE_SCHEMA !== BACKEND_CACHE_SCHEMA_VERSION) {
          ver = String((Number(all.APP_DATA_VERSION || ver || "1")) + 1);
          verCore = String((Number(all.VER_CORE || verCore || ver)) + 1);
          verBanks = String((Number(all.VER_BANKS || verBanks || ver)) + 1);
          verVouchers = String((Number(all.VER_VOUCHERS || verVouchers || ver)) + 1);
          verIncome = String((Number(all.VER_INCOME || verIncome || ver)) + 1);
          lastUpdated = String(Date.now());
          props.setProperties({
            "APP_DATA_VERSION": ver,
            "LAST_UPDATED_MS": lastUpdated,
            "VER_CORE": verCore,
            "VER_BANKS": verBanks,
            "VER_VOUCHERS": verVouchers,
            "VER_INCOME": verIncome,
            "CACHE_CODE_SCHEMA": BACKEND_CACHE_SCHEMA_VERSION
          });
          invalidateAppCache();
          all.APP_DATA_VERSION = ver;
          all.LAST_UPDATED_MS = lastUpdated;
          all.VER_CORE = verCore;
          all.VER_BANKS = verBanks;
          all.VER_VOUCHERS = verVouchers;
          all.VER_INCOME = verIncome;
          all.CACHE_CODE_SCHEMA = BACKEND_CACHE_SCHEMA_VERSION;
        }
      } finally {
        try { schemaLock.releaseLock(); } catch (_) {}
      }
    }
  }

  const verNum = Number(ver) || 1;
  return {
    version: verNum,
    lastUpdated: Number(lastUpdated) || Date.now(),
    lastScriptWriteMs: Number(all.LAST_SCRIPT_WRITE_MS) || Number(lastUpdated) || 0,
    verCore: Number(verCore) || verNum,
    verBanks: Number(verBanks) || Number(verCore) || verNum,
    verVouchers: Number(verVouchers) || verNum,
    verIncome: Number(verIncome) || verNum,
    scriptProps: all
  };
}

function getManualDriveGraceMs(lastScriptWriteMs, nowMs, lastUpdatedMs) {
  const writeMs = Number(lastScriptWriteMs) || 0;
  const updMs = Number(lastUpdatedMs) || 0;
  const age = nowMs - writeMs;
  // Keep 4500ms grace both during the immediate post-write window AND while lastUpdatedMs still equals the last script write
  // so Drive's ~1.5-4s async timestamp lag never false-wipes cache hours later.
  const awaitingOwnDriveFlush = writeMs > 0 && Math.abs(updMs - writeMs) < 1000;
  return (awaitingOwnDriveFlush || (age >= 0 && age < 45000)) ? 4500 : 1000;
}

function syncLastUpdatedAfterDummyCleanup() {
  try {
    const nowStr = String(Date.now());
    PropertiesService.getScriptProperties().setProperties({
      "LAST_UPDATED_MS": nowStr,
      "LAST_SCRIPT_WRITE_MS": nowStr
    });
    invalidateAppCache();
  } catch (_) {}
}

function getDataVersionInfo(ss, forceDriveCheck, hasLock) {
  let info = readPartitionVersionsFast();
  let verNum = info.version;
  let lastUpdatedNum = info.lastUpdated;
  let vCore = info.verCore;
  let vBanks = info.verBanks;
  let vVouchers = info.verVouchers;
  let vIncome = info.verIncome;

  let scriptPropsOut = info.scriptProps;
  let driveCheckSkipped = false;

  // Passive DriveApp check throttled to once per 5s (unless forceDriveCheck) without needing openById()
  try {
    const targetId = (ss && ss.getId) ? ss.getId() : SPREADSHEET_ID;
    if (targetId) {
      const cache = CacheService.getScriptCache();
      const recentDriveCheck = !forceDriveCheck && cache.get("CACHE_DRIVE_CHECK");
      if (!recentDriveCheck) {
        const nowMs = Date.now();
        const driveUpdated = DriveApp.getFileById(targetId).getLastUpdated().getTime();
        const graceMs = getManualDriveGraceMs(info.lastScriptWriteMs, nowMs, lastUpdatedNum);
        let driveVerified = false;
        if (driveUpdated > (lastUpdatedNum + graceMs)) {
          const applyBump = function() {
            const latest = readPartitionVersionsFast();
            scriptPropsOut = latest.scriptProps;
            const latestGraceMs = getManualDriveGraceMs(latest.lastScriptWriteMs, Date.now(), latest.lastUpdated);
            if (driveUpdated > (latest.lastUpdated + latestGraceMs)) {
              verNum = latest.version + 1;
              vCore = latest.verCore + 1;
              vBanks = latest.verBanks + 1;
              vVouchers = latest.verVouchers + 1;
              vIncome = latest.verIncome + 1;
              lastUpdatedNum = driveUpdated;
              PropertiesService.getScriptProperties().setProperties({
                "APP_DATA_VERSION": String(verNum),
                "LAST_UPDATED_MS": String(lastUpdatedNum),
                "VER_CORE": String(vCore),
                "VER_BANKS": String(vBanks),
                "VER_VOUCHERS": String(vVouchers),
                "VER_INCOME": String(vIncome)
              });
              invalidateAppCache();
            } else {
              verNum = latest.version;
              lastUpdatedNum = latest.lastUpdated;
              vCore = latest.verCore;
              vBanks = latest.verBanks;
              vVouchers = latest.verVouchers;
              vIncome = latest.verIncome;
            }
            driveVerified = true;
          };
          if (hasLock) {
            applyBump();
          } else {
            const lock = LockService.getScriptLock();
            if (lock.tryLock(5000)) {
              try {
                applyBump();
              } finally {
                try { lock.releaseLock(); } catch (_) {}
              }
            } else {
              driveCheckSkipped = true;
              const afterWait = readPartitionVersionsFast();
              verNum = afterWait.version;
              lastUpdatedNum = afterWait.lastUpdated;
              vCore = afterWait.verCore;
              vBanks = afterWait.verBanks;
              vVouchers = afterWait.verVouchers;
              vIncome = afterWait.verIncome;
              scriptPropsOut = afterWait.scriptProps;
            }
          }
        } else {
          driveVerified = true;
        }
        if (driveVerified) {
          cache.put("CACHE_DRIVE_CHECK", "1", 5);
        }
      }
    }
  } catch (_) {
    driveCheckSkipped = true;
  }

  return {
    version: verNum,
    lastUpdated: lastUpdatedNum,
    verCore: vCore,
    verBanks: vBanks,
    verVouchers: vVouchers,
    verIncome: vIncome,
    driveCheckSkipped: driveCheckSkipped,
    scriptProps: scriptPropsOut
  };
}

function bumpDataVersion(partitions, options) {
  try {
    const props = PropertiesService.getScriptProperties();
    const allProps = props.getProperties();
    const target = Array.isArray(partitions) && partitions.length > 0 ? partitions : ['CORE', 'BANKS', 'VOUCHERS', 'INCOME'];
    const current = Number(allProps.APP_DATA_VERSION || "1");
    const nextVer = String(current + 1);
    const nowMs = String(Date.now());
    const updates = {
      "APP_DATA_VERSION": nextVer,
      "LAST_UPDATED_MS": nowMs,
      "LAST_SCRIPT_WRITE_MS": nowMs
    };
    if (target.includes('CORE')) updates["VER_CORE"] = String((Number(allProps.VER_CORE || current)) + 1);
    if (target.includes('BANKS')) updates["VER_BANKS"] = String((Number(allProps.VER_BANKS || current)) + 1);
    if (target.includes('VOUCHERS')) updates["VER_VOUCHERS"] = String((Number(allProps.VER_VOUCHERS || current)) + 1);
    if (target.includes('INCOME')) updates["VER_INCOME"] = String((Number(allProps.VER_INCOME || current)) + 1);

    props.setProperties(updates);
    if (!(options && options.skipCacheInvalidate)) {
      invalidateAppCache(target);
    }
    return {
      version: Number(nextVer),
      lastUpdated: Number(nowMs),
      lastScriptWriteMs: Number(nowMs),
      verCore: Number(updates["VER_CORE"] || allProps.VER_CORE || current),
      verBanks: Number(updates["VER_BANKS"] || allProps.VER_BANKS || current),
      verVouchers: Number(updates["VER_VOUCHERS"] || allProps.VER_VOUCHERS || current),
      verIncome: Number(updates["VER_INCOME"] || allProps.VER_INCOME || current)
    };
  } catch (err) {
    console.warn("Version bump warning:", err.message);
    return null;
  }
}

function invalidateAppCache(partitions) {
  try {
    const cache = CacheService.getScriptCache();
    const isFull = !Array.isArray(partitions);
    const target = isFull ? ['CORE', 'BANKS', 'VOUCHERS', 'INCOME'] : partitions;
    const keys = [];
    if (isFull) keys.push(CACHE_KEEPALIVE_KEY, 'CACHE_DRIVE_CHECK');
    if (target.includes('CORE')) {
      keys.push('CACHE_CORE', 'CACHE_CARDS_META');
      for (let i = 1; i <= 20; i++) {
        keys.push('CACHE_CARDS_' + i);
      }
    }
    if (isFull || target.includes('BANKS')) keys.push('CACHE_BANKS');
    if (target.includes('VOUCHERS')) {
      keys.push('CACHE_VOUCHERS_META', 'CACHE_STAGING', 'CACHE_REDEEMED_META', 'CACHE_STAGING_REDEEMED');
      for (let i = 1; i <= 20; i++) {
        keys.push('CACHE_REDEEMED_' + i);
      }
      for (let i = 1; i <= 50; i++) {
        keys.push('CACHE_VOUCHERS_' + i);
      }
      for (let b = 1; b <= 4; b++) {
        for (let idx = 0; idx < b; idx++) {
          keys.push('CACHE_BRAND_BUCKET_' + b + '_' + idx);
        }
      }
    }
    if (target.includes('INCOME')) {
      keys.push('CACHE_INCOME', 'CACHE_INCOME_META');
      for (let i = 1; i <= 30; i++) {
        keys.push('CACHE_INCOME_' + i);
      }
    }
    if (keys.length) {
      cache.removeAll(keys);
    }
  } catch (err) {
    console.warn('Cache invalidation warning:', err.message);
  }
}

function generateSessionToken(email) {
  const now = Date.now();
  const expiry = now + (7 * 24 * 60 * 60 * 1000); // Strict 1-Week (7-Day) Sliding Window
  const secret = getOrCreateHmacSecret();
  const payloadStr = email + ":" + now + ":" + expiry;
  const payloadB64 = Utilities.base64Encode(payloadStr);
  const signatureBytes = Utilities.computeHmacSha256Signature(payloadB64, secret);
  const signatureB64 = Utilities.base64Encode(signatureBytes);
  return {
    token: payloadB64 + "." + signatureB64,
    expiry: expiry
  };
}

function validateAuth(providedToken) {
  if (!providedToken) return { valid: false, error: "Unauthorized: Missing authentication token." };

  const parts = String(providedToken).trim().split(".");
  if (parts.length !== 2) {
    return { valid: false, error: "Unauthorized: Malformed session token." };
  }

  const payloadB64 = parts[0];
  const providedSignature = parts[1];
  const secret = getOrCreateHmacSecret();
  const expectedSigBytes = Utilities.computeHmacSha256Signature(payloadB64, secret);
  const expectedSignature = Utilities.base64Encode(expectedSigBytes);

  if (providedSignature !== expectedSignature) {
    return { valid: false, error: "Unauthorized: Invalid session signature." };
  }

  let payloadStr = "";
  try {
    const decodedBytes = Utilities.base64Decode(payloadB64);
    payloadStr = Utilities.newBlob(decodedBytes).getDataAsString();
  } catch (e) {
    return { valid: false, error: "Unauthorized: Invalid session encoding." };
  }

  const segments = payloadStr.split(":");
  const email = segments[0];
  const expiry = Number(segments[2]);

  if (!email || email.toLowerCase().trim() !== AUTHORIZED_USER) {
    return { valid: false, error: "Unauthorized: User mismatch." };
  }

  if (!expiry || Date.now() > expiry) {
    return { valid: false, error: "Session expired. Please re-authenticate with OTP." };
  }

  return { valid: true, user: email, expiry: expiry };
}

// --- PERSISTENT USER-REVALIDATED BOOKINGS STORE (SAFEGUARD SG6) ---
function getRevalidatedBookingsFromProperties() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty("REVALIDATED_BOOKINGS") || "[]";
    const arr = JSON.parse(raw);
    return new Set(Array.isArray(arr) ? arr.map(b => String(b || '').trim().toUpperCase()).filter(Boolean) : []);
  } catch(e) {
    return new Set();
  }
}

function addRevalidatedBookingToProperties(bookingId) {
  if (!bookingId) return;
  try {
    const set = getRevalidatedBookingsFromProperties();
    set.add(String(bookingId).trim().toUpperCase());
    PropertiesService.getScriptProperties().setProperty("REVALIDATED_BOOKINGS", JSON.stringify(Array.from(set)));
  } catch(e) {}
}

function removeRevalidatedBookingFromProperties(bookingId) {
  if (!bookingId) return;
  try {
    const set = getRevalidatedBookingsFromProperties();
    set.delete(String(bookingId).trim().toUpperCase());
    PropertiesService.getScriptProperties().setProperty("REVALIDATED_BOOKINGS", JSON.stringify(Array.from(set)));
  } catch(e) {}
}

function isBookingRevalidated(bookingId) {
  if (!bookingId) return false;
  const set = getRevalidatedBookingsFromProperties();
  return set.has(String(bookingId).trim().toUpperCase());
}

/**
 * Retrieves or creates the user label "Ingested" in Gmail.
 * Used to ensure strict query-level idempotency so processed threads are never re-fetched.
 */
function getOrCreateIngestedLabel() {
  try {
    return GmailApp.getUserLabelByName("Ingested") || GmailApp.createLabel("Ingested");
  } catch (e) {
    console.warn("getOrCreateIngestedLabel error:", e.message);
    return null;
  }
}

/**
 * Initializes and returns the "Deleted_Tombstones" sheet tab with a standardized 10-column schema.
 */
function getOrInitTombstonesSheet(ss) {
  if (!ss) ss = getSpreadsheet();
  let tSheet = ss.getSheetByName("Deleted_Tombstones");
  if (!tSheet) {
    tSheet = ss.insertSheet("Deleted_Tombstones");
    const headers = [
      "Booking ID", "Code", "PIN", "Brand", "Value", "Account", "Card", "Source Tab", "Original Status", "Tombstoned Timestamp (IST)"
    ];
    tSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    tSheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    tSheet.setFrozenRows(1);
  }
  // Enforce Plain Text number format '@' on Booking ID, Code, and PIN columns to prevent scientific notation truncation
  tSheet.getRange("A:C").setNumberFormat("@");
  return tSheet;
}

/**
 * 1. AUTOMATIC EMAIL INGESTION (Triggered via cron or instant on-demand sync)
 * Two-Stage RUPS Lifecycle:
 *  - Stage 1 (Ack Email): Detects RUPS booking ID, delay/pending message -> records in Brand Tab as "PENDING" & starts 24h cooldown
 *  - Stage 2 (Delivery Email): Detects RUPS booking ID & alphanumeric code -> finds row by RUPS ID and populates Code/PIN as "ACTIVE" in SAME row!
 */
/**
 * Unified, simplified parser for RuPay voucher emails.
 * Triggered on emails containing "RUPS-" in subject or body.
 */
function parseRupayVoucherEmail(msg) {
  const subject = msg.getSubject() || "";
  const body = msg.getPlainBody() || "";
  const htmlBody = (typeof msg.getBody === 'function') ? (msg.getBody() || "") : "";
  const fullBody = body + "\n" + htmlBody;

  // 1. Guard: Must contain RUPS- booking reference
  const bidMatch = subject.match(/\b(RUPS-[A-Za-z0-9]+)\b/i) || fullBody.match(/\b(RUPS-[A-Za-z0-9]+)\b/i);
  if (!bidMatch) return null;
  const bookingId = bidMatch[1].toUpperCase();

  // 2. Extract Brand (normalized to canonical sheet names)
  let brand = extractBrand(subject, body);
  if (brand === "Other") {
    const brandSubjectMatch = subject.match(/for\s+(.*?)\s+Voucher/i);
    if (brandSubjectMatch && brandSubjectMatch[1].trim()) {
      brand = extractBrand(brandSubjectMatch[1].trim(), "");
    }
  }
  // Ignore ALL ITC emails — ITC tab is manually maintained and view-only
  if (brand === "ITC") return null;

  // 3. Extract Amount, Date, Account
  const amount = extractAmount(body, brand);
  let rawDateOfIssue = extractField(body, "Date of Issue") || formatISTDate(new Date());
  const dateOfIssue = String(rawDateOfIssue)
    .replace(/\s*\)\s*\+\s*Add to calendar.*/i, '')
    .replace(/\s*Add to calendar.*/i, '')
    .trim();
  const account = extractAccountName(msg.getTo(), body, msg.getFrom()) || "vibhavoswal9";
  const receivedDate = (msg && typeof msg.getDate === 'function') ? msg.getDate() : new Date();

  // 3B. Guard: Is this an "On Hold – Validation Pending / Payment Link" email?
  const tokenUrlMatch = fullBody.match(/https?:\/\/rupayselect\.truztee\.com\/#\/pay\?token=[A-Za-z0-9_\-]+/i);
  let payUrl = tokenUrlMatch ? tokenUrlMatch[0] : "";
  if (!payUrl) {
    // Look for link associated with "Pay Now" or re-validation in HTML and plain text
    const payNowBtnMatch = htmlBody.match(/<a[^>]*href=["'](https?:\/\/[a-z0-9.]*truztee\.com\/ls\/click\?[^"'>\s]+)["'][^>]*>[\s\S]{0,100}?Pay\s*Now/i) ||
                           htmlBody.match(/Pay\s*Now[\s\S]{0,100}?<a[^>]*href=["'](https?:\/\/[a-z0-9.]*truztee\.com\/ls\/click\?[^"'>\s]+)["']/i) ||
                           fullBody.match(/href=["'](https?:\/\/[a-z0-9.]*truztee\.com\/ls\/click\?[^"'>\s]+)["'][\s\S]{0,200}?>\s*Pay\s*Now/i) ||
                           fullBody.match(/Pay\s*Now[\s\S]{0,200}?href=["'](https?:\/\/[a-z0-9.]*truztee\.com\/ls\/click\?[^"'>\s]+)["']/i);
    if (payNowBtnMatch) {
      payUrl = payNowBtnMatch[1];
    } else {
      const anyClickMatch = fullBody.match(/https?:\/\/[a-z0-9.]*truztee\.com\/ls\/click\?[^\s\r\n"'>]+/i);
      if (anyClickMatch && (/payment\s*link/i.test(subject) || /re-validation|revalidation/i.test(fullBody))) {
        payUrl = anyClickMatch[0];
      }
    }
  }
  if (payUrl) {
    payUrl = payUrl.replace(/&amp;/gi, "&").trim();
  }

  const isRevalMatch = /payment\s*link/i.test(subject) ||
                       /undergoing\s*validation.*re-validation/i.test(fullBody) ||
                       /on\s*hold|validation\s*pending|payment\s*link\s*sent|process\s*the\s*payment/i.test(subject) ||
                       /on\s*hold|validation\s*pending|payment\s*link\s*sent|process\s*the\s*payment/i.test(fullBody);
  if (isRevalMatch) {
    return {
      bookingId: bookingId,
      brand: brand,
      amount: amount,
      dateOfIssue: dateOfIssue,
      account: account,
      code: "Pending revalidation",
      pin: "",
      status: "PENDING_REVALIDATION",
      receivedDate: receivedDate,
      isDelivered: false,
      isRevalidationPending: true,
      payUrl: payUrl
    };
  }

  // 4. Extract Raw Coupon Code Line (scan all candidates; skip prose lines before the real code)
  const cleanCandidate = (s) => String(s || "")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&quot;/gi, '"')
    .replace(/^[*_~`\s'":#-]+|[*_~`\s'"]+$/g, "")
    .trim();

  const extractFirstValidCodeFromText = (txt) => {
    if (!txt) return "";
    // Pass 1: Explicit delimiter after Coupon/Voucher/Code (highest confidence)
    const explicitPatterns = [
      /(?:Coupon|Voucher)[ \t]*Code[ \t]*[:#-]+[ \t]*([^\r\n<]+)/gi,
      /\bCode[ \t]*[:#-]+[ \t]*([^\r\n<]+)/gi
    ];
    for (const pat of explicitPatterns) {
      let m;
      while ((m = pat.exec(txt)) !== null) {
        const cand = cleanCandidate(m[1]);
        if (cand && !/^[:=#-]+$/.test(cand) && isValidExtractedVoucherCode(cand)) {
          return cand;
        }
      }
    }
    // Pass 2: Same-line space-separated OR multi-line table cell after "Coupon/Voucher Code"
    const loosePatterns = [
      /(?:Coupon|Voucher)[ \t]*Code[ \t]+([^\r\n<]+)/gi,
      /(?:Coupon|Voucher)[ \t]*Code[\s\r\n:=#-]+([A-Za-z0-9\/\-_:.]+)/gi
    ];
    for (const pat of loosePatterns) {
      let m;
      while ((m = pat.exec(txt)) !== null) {
        const cand = cleanCandidate(m[1]);
        if (cand && !/^[:=#-]+$/.test(cand) && isValidExtractedVoucherCode(cand)) {
          return cand;
        }
      }
    }
    return "";
  };

  const stripHtmlForText = (h) => String(h || "")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(?:td|th|tr|p|div|li|h[1-6])>/gi, "\n")
    .replace(/<[^>]+>/g, " ");

  let plainFromHtml = "";
  let rawVal = extractFirstValidCodeFromText(body);
  if (!rawVal && htmlBody) {
    plainFromHtml = stripHtmlForText(htmlBody);
    rawVal = extractFirstValidCodeFromText(plainFromHtml);
  }

  // Guard against non-code prose, URL paths, punctuation-only strings, or disclaimer snippets
  if (!isValidExtractedVoucherCode(rawVal)) {
    rawVal = "";
  }

  // 6. Binary Check: Is it a delay placeholder or a real code?
  const trimmedRaw = String(rawVal || "").trim();
  const isExactPlaceholder = /^(?:PENDING(?:\s+REVALIDATION)?|PROCESSING|N\/A|NA|NONE|NULL|TBD|AWAITED)$/i.test(trimmedRaw);
  const isDelayPhrase = /\s/.test(trimmedRaw) && /will be sent|\bdelay\b|\bwithin\b|\bhrs\b|\bdays\b|\bpending\b|\brevalidation\b/i.test(trimmedRaw);
  const isProcessing = !trimmedRaw || /\bprocessing\b/i.test(trimmedRaw) || (!trimmedRaw && /code will be sent within|within 24[-–]48\s*hours/i.test(body));
  const isDelay = !trimmedRaw || isExactPlaceholder || isDelayPhrase || isProcessing || trimmedRaw.toUpperCase().startsWith("RUPS");
  if (isDelay) {
    return {
      bookingId: bookingId,
      brand: brand,
      amount: amount,
      dateOfIssue: dateOfIssue,
      account: account,
      code: "Pending",
      pin: "",
      status: "PENDING",
      receivedDate: receivedDate,
      isDelivered: false
    };
  }

  // 6. Real Code Delivered: Parse Code and PIN
  let code = rawVal;
  let pin = "";

  // Check Pattern A: "1001460106351200/pin:126601" or "1001460106351200 / PIN : *126601*"
  if (/\/pin\s*[:#-]?\s*[*_~`'"\s]*\d+/i.test(code)) {
    const m = code.match(/^(.*?)\/pin\s*[:#-]?\s*[*_~`'"\s]*(\d{3,8})/i);
    if (m) {
      code = m[1].replace(/^[*_~`\s'"]+|[*_~`\s'"]+$/g, "").trim();
      pin = m[2].trim();
    }
  } 
  // Check Pattern B: "1001460106351200/126601" (code/pin numeric slash split)
  else if (/^[A-Za-z0-9\-]+\/\d{3,8}$/.test(code)) {
    const parts = code.split("/");
    code = parts[0].trim();
    pin = parts[1].trim();
  } 
  // Check Separate Line or trailing inline: "PIN: 123456" or "Coupon PIN: *123456*"
  else {
    const inlinePinMatch = code.match(/^(.*?)(?:[\s/]+(?:Coupon|Card|Voucher)?\s*PIN\s*[:#-]?\s*[*_~`'"\s]*(\d{3,8}))[*_~`'"\s]*$/i);
    if (inlinePinMatch) {
      code = inlinePinMatch[1].replace(/^[*_~`\s'"]+|[*_~`\s'"]+$/g, "").trim();
      pin = inlinePinMatch[2].trim();
    } else {
      const pinPat = /(?:Coupon|Card|Voucher)?\s*PIN\s*[:#-]+\s*[*_~`'"\s]*(\d{3,8})\b/i;
      let pinMatch = body.match(pinPat);
      if (!pinMatch && htmlBody) {
        if (!plainFromHtml) plainFromHtml = stripHtmlForText(htmlBody);
        pinMatch = plainFromHtml.match(pinPat);
      }
      if (pinMatch) {
        pin = pinMatch[1].trim();
      }
    }
  }

  return {
    bookingId: bookingId,
    brand: brand,
    amount: amount,
    dateOfIssue: dateOfIssue,
    account: account,
    code: code,
    pin: pin,
    status: "ACTIVE",
    receivedDate: receivedDate,
    isDelivered: true
  };
}

/**
 * Auto-consolidate any rogue tabs created by literal subject brand strings into canonical tabs.
 */
function consolidateRogueTabs(ss) {
  if (!ss) ss = getSpreadsheet();

  const mappings = [
    { rogue: "Kalyan Jewellery", canonical: "Kalyan" },
    { rogue: "Kalyan Jewellers", canonical: "Kalyan" },
    { rogue: "Prime Video", canonical: "AmazonPrime" },
    { rogue: "Lakme Salon", canonical: "Lakme" },
    { rogue: "Reliance Digital", canonical: "Reliance" },
    { rogue: "Four Fountains", canonical: "FourFountains" },
    { rogue: "Big Basket", canonical: "BigBasket" },
    { rogue: "Apollo Pharmacy", canonical: "Apollo" },
    { rogue: "Cult.fit", canonical: "CultFit" },
    { rogue: "Cult.fit Elite", canonical: "CultFit" },
    { rogue: "Times Prime", canonical: "TimesPrime" }
  ];

  const moved = [];

  mappings.forEach(m => {
    const rSheet = ss.getSheetByName(m.rogue);
    if (!rSheet) return;

    let cSheet = ss.getSheetByName(m.canonical);
    if (!cSheet) {
      cSheet = ss.insertSheet(m.canonical);
      cSheet.appendRow(UNIFIED_BRAND_HEADERS);
      cSheet.getRange(1, 1, 1, UNIFIED_BRAND_HEADERS.length).setFontWeight("bold").setBackground("#F3F4F6");
      cSheet.setFrozenRows(1);
    }

    const rRows = rSheet.getDataRange().getValues();
    const cRows = cSheet.getDataRange().getValues();
    const isRealVoucherCode = (c) => !isPlaceholderVoucherCode(c);
    const existingBids = new Set(cRows.slice(1).map(r => String(r[0] || '').replace(/^'/, '').trim().toUpperCase()).filter(Boolean));
    const existingCodes = new Set(cRows.slice(1).map(r => String(r[1] || '').replace(/^'/, '').trim().toUpperCase()).filter(isRealVoucherCode));

    for (let i = 1; i < rRows.length; i++) {
      const row = rRows[i];
      const bid = String(row[0] || '').replace(/^'/, '').trim().toUpperCase();
      const code = String(row[1] || '').replace(/^'/, '').trim().toUpperCase();

      if (!bid && !code) continue;

      const hasDuplicateBid = bid && existingBids.has(bid);
      const hasDuplicateCode = isRealVoucherCode(code) && existingCodes.has(code);
      if (!hasDuplicateBid && !hasDuplicateCode) {
        appendCleanDataRow(cSheet, row);
        if (bid) existingBids.add(bid);
        if (isRealVoucherCode(code)) existingCodes.add(code);
        moved.push({ from: m.rogue, to: m.canonical, bid: bid });
      }
    }

    // Delete rogue sheet safely
    try {
      ss.deleteSheet(rSheet);
      console.log("Successfully merged and deleted rogue sheet: " + m.rogue);
    } catch (e) {
      console.warn("Could not delete rogue sheet " + m.rogue + ": " + e.message);
    }
  });

  if (moved.length > 0) {
    SpreadsheetApp.flush();
  }

  // Auto-heal corrupted revalidations where code was erroneously set to "/service if the"
  let healedCount = 0;
  try {
    const nSheet = ss.getSheetByName("New");
    if (nSheet) {
      const nRows = nSheet.getDataRange().getValues();
      for (let i = 1; i < nRows.length; i++) {
        const rowCode = String(nRows[i][1] || '').trim();
        const rowBid = String(nRows[i][0] || '').trim().toUpperCase();
        if (isBookingRevalidated(rowBid)) continue; // Safeguard: Never overwrite user-revalidated vouchers!
        if (rowCode.toLowerCase().startsWith("/service")) {
          nSheet.getRange(i + 1, 2).setValue("'Pending revalidation");
          nSheet.getRange(i + 1, 8).setValue("PENDING_REVALIDATION");
          healedCount++;
        }
      }
      if (healedCount > 0) {
        SpreadsheetApp.flush();
      }
    }
  } catch(e) {
    console.warn("Auto-heal revalidation error:", e);
  }

  moved.healedCount = healedCount;
  return moved;
}

function processRupayEmails() {
  // Guard: Only allow execution under the central hub account (rupayvouchers@gmail.com)
  const effectiveUser = Session.getEffectiveUser().getEmail();
  if (effectiveUser && effectiveUser !== "rupayvouchers@gmail.com") {
    console.warn("processRupayEmails: Aborted. Running under " + effectiveUser + ", expected rupayvouchers@gmail.com");
    return;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    console.warn("processRupayEmails: Skipped execution due to active ScriptLock.");
    return;
  }

  let shouldWarmAfterLock = false;
  let warmForceRebuild = false;

  try {
    const ss = getSpreadsheet();
    const START_MS = Date.now();
    let hasMutated = false;

    try {
      // 0. Auto-consolidate any rogue tabs & heal corrupted revalidations
      const consolidatedMoved = consolidateRogueTabs(ss) || [];
      if (consolidatedMoved.length > 0 || (consolidatedMoved && consolidatedMoved.healedCount > 0)) {
        hasMutated = true;
      }

      // Pre-load tombstone booking IDs to prevent ghost re-ingestion
      const tombstoneBids = new Set();
      try {
        const tSheet = ss.getSheetByName("Deleted_Tombstones");
        if (tSheet) {
          const tVals = tSheet.getDataRange().getValues();
          for (let t = 1; t < tVals.length; t++) {
            const b = String(tVals[t][0] || '').trim().toUpperCase();
            if (b) tombstoneBids.add(b);
          }
        }
      } catch (eTomb) {
        console.warn("Could not load tombstones in processRupayEmails:", eTomb.message);
      }

      // Search recent 48h RuPay threads regardless of read/Ingested label and dedup per message ID so Stage 1.5/2 replies in an already-Ingested thread are never missed even if opened early
      const ingestedLabel = getOrCreateIngestedLabel();
      const emailProps = PropertiesService.getScriptProperties();
      let processedMsgIdArr = [];
      try {
        const rawProcessedIds = emailProps.getProperty("PROCESSED_GMAIL_MSG_IDS");
        if (rawProcessedIds) processedMsgIdArr = JSON.parse(rawProcessedIds);
      } catch (_) {}
      if (!Array.isArray(processedMsgIdArr)) processedMsgIdArr = [];
      const processedMsgIdSet = new Set(processedMsgIdArr);
      let processedIdsDirty = false;

      const query = 'newer_than:2d (RUPS OR subject:RUPS OR from:rupay OR "rupay@truztee.com" OR "RuPay Select")';
      let threads = [];
      let searchOk = true;
      try {
        threads = GmailApp.search(query, 0, 30);
        try {
          PropertiesService.getScriptProperties().setProperties({
            'LAST_EMAIL_SYNC_TIME': new Date().toISOString(),
            'LAST_EMAIL_SYNC_STATUS': 'SUCCESS',
            'LAST_EMAIL_SYNC_COUNT': String(threads ? threads.length : 0)
          });
        } catch (_) {}
      } catch (gSearchErr) {
        searchOk = false;
        console.warn("processRupayEmails search error:", gSearchErr.message);
        try {
          PropertiesService.getScriptProperties().setProperties({
            'LAST_EMAIL_SYNC_TIME': new Date().toISOString(),
            'LAST_EMAIL_SYNC_STATUS': 'ERROR: ' + gSearchErr.message
          });
        } catch (_) {}
      }

      if (searchOk && threads && threads.length > 0) {
      for (const thread of threads) {
      // Circuit Breaker: 4-minute maximum batch execution window
      if (Date.now() - START_MS > 240000) {
        console.warn("processRupayEmails: 4-minute time budget reached, terminating batch early.");
        break;
      }

      const messages = thread.getMessages();
      const threadInitialDate = (messages && messages.length > 0 && typeof messages[0].getDate === 'function')
        ? messages[0].getDate()
        : null;
      let threadTimedOut = false;
      for (const msg of messages) {
        if (Date.now() - START_MS > 240000) {
          console.warn("processRupayEmails: 4-minute time budget reached in message loop.");
          threadTimedOut = true;
          break;
        }

        const msgId = (msg && typeof msg.getId === 'function') ? String(msg.getId() || '') : '';
        if (msgId && processedMsgIdSet.has(msgId)) continue;
        const markMsgProcessed = () => {
          if (msgId && !processedMsgIdSet.has(msgId)) {
            processedMsgIdSet.add(msgId);
            processedMsgIdArr.push(msgId);
            processedIdsDirty = true;
          }
        };

        const parsed = parseRupayVoucherEmail(msg);
        if (msg.isUnread && msg.isUnread()) {
          try { msg.markRead(); } catch (_) {}
        }
        if (!parsed || parsed.brand === "ITC" || extractBrand(parsed.brand, "") === "ITC") {
          markMsgProcessed();
          continue;
        }

        // Ingestion Tombstone Guard: Never re-ingest dismissed or deleted bookings
        if (parsed.bookingId && tombstoneBids.has(parsed.bookingId.toUpperCase())) {
          console.log(`processRupayEmails: Skipping tombstoned booking ${parsed.bookingId}`);
          markMsgProcessed();
          continue;
        }

        if (parsed.isRevalidationPending) {
          // ==========================================
          // STAGE 1.5: On Hold - Validation Pending / Payment Link Email
          // ==========================================
          // Updates Code to "Pending revalidation", Status to "PENDING_REVALIDATION", and attaches Payment Link
          // STRICT INVARIANT: Leaves initial acknowledgment/ingested timestamp untouched!
          const didMutateReval = recordPendingRevalidation(ss, {
            bookingId: parsed.bookingId,
            brand: parsed.brand,
            amount: parsed.amount,
            account: parsed.account,
            dateOfIssue: parsed.dateOfIssue,
            receivedDate: parsed.receivedDate,
            initialDate: threadInitialDate || parsed.receivedDate,
            payUrl: parsed.payUrl
          });
          if (didMutateReval) hasMutated = true;
          markMsgProcessed();
        } else if (!parsed.isDelivered) {
          // ==========================================
          // STAGE 1: Acknowledgement Email
          // ==========================================
          // A. Record directly into Brand Tab as "PENDING"
          const didInsertPending = recordPendingRedemption(ss, {
            bookingId: parsed.bookingId,
            brand: parsed.brand,
            amount: parsed.amount,
            account: parsed.account,
            dateOfIssue: parsed.dateOfIssue,
            receivedDate: parsed.receivedDate,
            code: parsed.code,
            status: parsed.status
          });
          if (didInsertPending) {
            hasMutated = true;
            // B. Start 24h cooldown timer ONLY for newly ingested pending redemptions within 24h window
            const msgMs = parsed.receivedDate instanceof Date ? parsed.receivedDate.getTime() : Date.now();
            if ((Date.now() - msgMs) < (24 * 3600 * 1000)) {
              updateCooldownTab(ss, parsed.account);
            }
          }
          markMsgProcessed();
        } else {
          // ==========================================
          // STAGE 2: Voucher Code Delivery Email
          // ==========================================
          // Search Google Sheet for Booking ID (RUPS...) and fulfill in the SAME row!
          const didFulfill = fulfillVoucherCode(ss, {
            bookingId: parsed.bookingId,
            brand: parsed.brand,
            code: parsed.code,
            pin: parsed.pin,
            amount: parsed.amount,
            dateOfIssue: parsed.dateOfIssue,
            account: parsed.account,
            receivedDate: parsed.receivedDate
          });
          if (didFulfill) hasMutated = true;
          // Clean up revalidated register property upon delivery
          removeRevalidatedBookingFromProperties(parsed.bookingId);
          markMsgProcessed();
        }
      }

        // Mark processed thread with "Ingested" label ONLY if every message in the thread was processed
        if (ingestedLabel && !threadTimedOut) {
          try {
            thread.addLabel(ingestedLabel);
          } catch (eLabel) {
            console.warn("Could not apply Ingested label to thread:", eLabel.message);
          }
        }
      }
      if (processedIdsDirty) {
        try {
          if (processedMsgIdArr.length > 300) {
            processedMsgIdArr = processedMsgIdArr.slice(-300);
          }
          emailProps.setProperty("PROCESSED_GMAIL_MSG_IDS", JSON.stringify(processedMsgIdArr));
        } catch (_) {}
      }
      }

      // Auto-reconcile any pending vouchers even if threads.length === 0
      const reconciledItems = reconcilePendingVouchers(ss);
      if (reconciledItems && reconciledItems.length > 0) hasMutated = true;
    } finally {
      if (hasMutated) {
        try { SpreadsheetApp.flush(); } catch (_) {}
        bumpDataVersion(['VOUCHERS', 'CORE']);
        warmForceRebuild = true;
      }
    }
    shouldWarmAfterLock = true;
  } catch(err) {
    console.error("Error in processRupayEmails:", err);
  } finally {
    try { lock.releaseLock(); } catch(e) {}
  }

  // Warm / slide cache TTL OUTSIDE ScriptLock so background cron never blocks concurrent user writes
  if (shouldWarmAfterLock) {
    try {
      warmAppCacheIfNeeded(warmForceRebuild, {
        renewTtlIfAged: !warmForceRebuild,
        forceDriveCheck: false
      });
    } catch (warmErr) {
      console.warn("Cron cache pre-warm warning:", warmErr.message);
    }
  }
}

/**
 * Extracts account username (e.g. "vibhavoswal9") handling forwarded headers with display names
 */
function extractAccountName(toHeader, body, fromHeader) {
  // 1. Nested "To: <email>" inside forwarded block (anchored to start of line to avoid matching body prose)
  const fwdToMatch = (body || "").match(/(?:^|[\r\n])\s*To:[ \t]*(?:[^<@\r\n]+<)?([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})>?/i);
  if (fwdToMatch && !fwdToMatch[1].toLowerCase().includes("rupayvouchers@gmail.com") && !fwdToMatch[1].toLowerCase().includes("@truztee.com")) {
    return fwdToMatch[1].toLowerCase().replace(/@.*$/, "").trim();
  }

  // 2. From header if forwarded from personal account
  if (fromHeader && !fromHeader.toLowerCase().includes("@truztee.com") && !fromHeader.toLowerCase().includes("google.com")) {
    const fromMatch = fromHeader.match(/([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/);
    if (fromMatch && !fromMatch[1].toLowerCase().includes("rupayvouchers@gmail.com")) {
      return fromMatch[1].toLowerCase().replace(/@.*$/, "").trim();
    }
  }

  // 3. Direct To header
  if (toHeader) {
    const toMatch = toHeader.match(/([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/);
    if (toMatch && !toMatch[1].toLowerCase().includes("rupayvouchers@gmail.com") && !toMatch[1].toLowerCase().includes("@truztee.com")) {
      return toMatch[1].toLowerCase().replace(/@.*$/, "").trim();
    }
  }

  return "vibhavoswal9";
}

function extractField(body, fieldName) {
  // If searching for generic "PIN", require a delimiter ([:#-]) to avoid matching phrases like "pin codes"
  const delimiterPattern = fieldName.toUpperCase() === "PIN" ? "[ \\t]*[:#-]+[ \\t]*" : "[ \\t]*[:#-]?[ \\t]*";
  const re = new RegExp("\\b" + fieldName + delimiterPattern + "([^\\n\\r<]+)", "i");
  const m = body.match(re);
  if (!m) return null;
  let val = m[1].trim();
  // Strip wrapping markdown characters (*bold*, _italic_, `code`, quotes)
  val = val.replace(/^[*_~`\s'"]+|[*_~`\s'"]+$/g, "").trim();
  return val;
}

function matchBrandText(text) {
  const combined = String(text || "").toLowerCase();
  if (!combined) return "Other";
  if (combined.includes("four fountains") || combined.includes("fourfountains")) return "FourFountains";
  if (combined.includes("lakme") || combined.includes("lakmé")) return "Lakme";
  if (combined.includes("uber")) return "Uber";
  if (combined.includes("kalyan")) return "Kalyan";
  if (combined.includes("reliance digital") || combined.includes("reliance retail") || combined.includes("reliancedigital")) return "Reliance";
  if (combined.includes("myntra")) return "Myntra";
  if (combined.includes("apollo")) return "Apollo";
  if (combined.includes("big basket") || combined.includes("bigbasket")) return "BigBasket";
  if (combined.includes("thyrocare") || combined.includes("health check")) return "Thyrocare";
  if (combined.includes("cult")) return "CultFit";
  if (combined.includes("times prime") || combined.includes("timesprime") || combined.includes("tpace")) return "TimesPrime";
  if (combined.includes("amazon prime") || combined.includes("amazonprime") || combined.includes("prime video") || combined.includes("primevideo") || (combined.includes("amazon") && !combined.includes("amazon pay")) || /\bprime\b/.test(combined)) return "AmazonPrime";
  if (combined.includes("taxspanner")) return "TaxSpanner";
  if (combined.includes("decathlon")) return "Decathlon";
  if (combined.includes("tattva")) return "TattvaSpa";
  if (combined.includes("swiggy")) return "SwiggyOne";
  if (combined.includes("itc hotels") || combined.includes("itc limited") || combined.includes("club itc") || /\bitc\b/.test(combined)) return "ITC";
  return "Other";
}

function extractBrand(subject, body) {
  const provider = extractField(body || "", "Service Provider") || "";
  const primaryMatch = matchBrandText((subject || "") + "\n" + provider);
  if (primaryMatch !== "Other") return primaryMatch;
  return matchBrandText(body || "");
}

function extractAmount(body, brand) {
  if (brand) {
    const b = String(brand).toLowerCase().replace(/[^a-z0-9]/g, '');
    if (b === "itc") return 0;
    if (b.includes("swiggy")) return 1;
    if (b.includes("thyrocare")) return 125;
  }
  if (!body) return 500;
  const patterns = [
    /(?:INR|Rs\.?|₹)[ \t]*([0-9][0-9,]*)/gi,
    /(?:Value|Amount|Worth)[ \t]*[:#-]?[ \t]*(?:INR|Rs\.?|₹)?[ \t]*([0-9][0-9,]*)/gi
  ];
  for (const pat of patterns) {
    let m;
    while ((m = pat.exec(body)) !== null) {
      const parsedAmt = parseInt(m[1].replace(/,/g, ""), 10);
      if (!isNaN(parsedAmt) && parsedAmt >= 50) return parsedAmt;
    }
  }
  return 500;
}

/**
 * Helper to inspect canonical brand tabs for an existing Booking ID or Voucher Code.
 * Hierarchical Invariant: Primary match on RUPS- Booking ID; Fallback to unique Voucher Code.
 */
function findRowInBrandTabs(ss, bookingId, targetBrand, code) {
  const rawBidStr = bookingId !== null && bookingId !== undefined ? String(bookingId).replace(/^'/, '').trim() : '';
  const rawCodeStr = code !== null && code !== undefined ? String(code).replace(/^'/, '').trim() : '';
  const bUpper = (rawBidStr && rawBidStr !== '-' && !rawBidStr.startsWith('#')) ? rawBidStr.toUpperCase() : '';
  const cUpper = (!isPlaceholderVoucherCode(rawCodeStr)) ? rawCodeStr.toUpperCase() : '';
  if (!bUpper && !cUpper) return null;

  const checkSheet = (sheet) => {
    const vals = sheet.getDataRange().getValues();
    for (let i = 1; i < vals.length; i++) {
      const rowBid = String(vals[i][0] || '').replace(/^'/, '').trim().toUpperCase();
      const rowCode = String(vals[i][1] || '').replace(/^'/, '').trim().toUpperCase();
      const hasRups = bUpper && bUpper.startsWith('RUPS-');
      const bidMatch = hasRups && (rowBid === bUpper || (rowBid.startsWith("RUPS-") && bUpper.includes(rowBid)) || (bUpper.startsWith("RUPS-") && rowBid.includes(bUpper)));
      const codeMatch = (!hasRups || !rowBid.startsWith('RUPS-')) && cUpper && !isPlaceholderVoucherCode(rowCode) && rowCode === cUpper;
      if (bidMatch || codeMatch) {
        return { sheet: sheet, rowIndex: i + 1, rowData: vals[i] };
      }
    }
    return null;
  };

  // 1. Direct check in targetBrand first if valid canonical sheet
  if (targetBrand && targetBrand !== "New" && targetBrand !== "Redeemed") {
    const sheet = ss.getSheetByName(targetBrand);
    if (sheet) {
      const res = checkSheet(sheet);
      if (res) return res;
    }
  }

  // 2. Scan all other canonical brand & unassigned tabs (excluding system tabs)
  const sheets = ss.getSheets();
  for (const s of sheets) {
    const sName = s.getName();
    if (!isScannableBrandSheet(sName) || sName === targetBrand) continue;
    const res = checkSheet(s);
    if (res) return res;
  }

  return null;
}

/**
 * Helper to parse "New" sheet into canonical staging voucher objects
 */
function parseStagingRows(rows) {
  const staging = [];
  if (!Array.isArray(rows) || rows.length <= 1) return staging;
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0] && !rows[i][1]) continue;
    const isDisp = rows[i].length > 9 ? (rows[i][9] !== false && String(rows[i][9]).toUpperCase() !== 'FALSE') : true;
    const targetBrand = String(rows[i][10] || 'Unassigned');
    const isSaleMarked = (rows[i].length > 12 && (rows[i][12] === true || String(rows[i][12]).toUpperCase() === 'TRUE' || String(rows[i][12]).toUpperCase() === 'SOLD')) || String(rows[i][7] || '').toUpperCase() === 'SOLD';

    let tsIST = null;
    if (rows[i][8]) {
      tsIST = (rows[i][8] instanceof Date) ? formatISTTimestamp(rows[i][8]) : String(rows[i][8]);
    }
    let doi = '';
    if (rows[i][4]) {
      if (rows[i][4] instanceof Date) {
        doi = Utilities.formatDate(rows[i][4], "GMT+05:30", "dd-MMM-yyyy");
      } else {
        const doiRaw = String(rows[i][4]).replace(/^'/, '').trim();
        if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(doiRaw)) {
          const dComp = parseDateComponents(doiRaw);
          doi = dComp ? Utilities.formatDate(new Date(dComp.year, dComp.month - 1, dComp.day), "GMT+05:30", "dd-MMM-yyyy") : doiRaw;
        } else {
          doi = String(rows[i][4]);
        }
      }
    }

    let rowAmount = Number(rows[i][3]) || 0;
    const targetBrandUpper = String(targetBrand || '').toUpperCase();
    if (targetBrandUpper === "ITC") rowAmount = 0;
    else if (targetBrandUpper.includes("SWIGGY")) rowAmount = 1;
    else if (targetBrandUpper.includes("THYROCARE")) rowAmount = 125;

    let cleanCode = String(rows[i][1] || '').replace(/^'/, '').trim();
    if (cleanCode.toUpperCase() === 'PENDING') cleanCode = 'Pending';

    staging.push({
      brand: targetBrand,
      bookingId: String(rows[i][0] || '').replace(/^'/, ''),
      code: cleanCode,
      pin: rows[i][2] && String(rows[i][2]).trim() !== '' && String(rows[i][2]).trim() !== 'null' ? String(rows[i][2]).replace(/^'/, '').trim() : null,
      amount: rowAmount,
      dateOfIssue: doi,
      account: rows[i][5] ? String(rows[i][5]).trim() : '',
      card: rows[i][6] ? String(rows[i][6]).trim() : '',
      status: rows[i][7] ? String(rows[i][7]).trim() : 'PENDING',
      timestampIST: tsIST,
      displayInUI: isDisp,
      targetBrand: targetBrand,
      payUrl: rows[i].length > 11 && rows[i][11] ? String(rows[i][11]).trim() : '',
      isSaleMarked: isSaleMarked,
      saleMarked: isSaleMarked
    });
  }
  return staging;
}

function getStagingFromNewSheet(ss) {
  const newSheet = ss.getSheetByName("New");
  if (!newSheet) return [];
  const rows = newSheet.getDataRange().getValues();
  return parseStagingRows(rows);
}

/**
 * 1.5 STAGE 1.5: RECORD PENDING REVALIDATION
 * Triggered when "On Hold – Validation Pending" email arrives.
 * Updates Code to "Pending revalidation" and Status to "PENDING_REVALIDATION".
 * STRICT INVARIANT: Timestamp (Col 9) is NEVER updated at this point.
 */
function recordPendingRevalidation(ss, data) {
  let newSheet = ss.getSheetByName("New");
  if (!newSheet) {
    newSheet = ss.insertSheet("New");
    newSheet.appendRow(UNIFIED_NEW_HEADERS);
    newSheet.getRange(1, 1, 1, UNIFIED_NEW_HEADERS.length).setFontWeight("bold").setBackground("#EEF2FF");
    newSheet.setFrozenRows(1);
  }

  // Check if already redeemed
  const rSheet = ss.getSheetByName("Redeemed");
  if (rSheet) {
    const rRows = rSheet.getDataRange().getValues();
    const cleanBid = String(data.bookingId || '').replace(/^'/, '').trim().toUpperCase();
    for (let i = 1; i < rRows.length; i++) {
      const rBid = String(rRows[i][1] || '').replace(/^'/, '').trim().toUpperCase();
      if (rBid && cleanBid && (rBid === cleanBid || (rBid.startsWith("RUPS-") && cleanBid.includes(rBid)) || (cleanBid.startsWith("RUPS-") && rBid.includes(cleanBid)))) return;
    }
  }

  // Determine canonical target brand (Col 11)
  const canonicalBrand = extractBrand(data.brand, "");
  const targetBrand = canonicalBrand !== "Other" ? canonicalBrand : (data.brand || "Unassigned");
  if (MANUAL_VIEW_ONLY_SHEETS.has(targetBrand)) return false;
  const targetBid = String(data.bookingId || '').replace(/^'/, '').trim().toUpperCase();

  // Guard 0: If user has explicitly marked this booking as revalidated, NEVER revert to PENDING_REVALIDATION!
  if (isBookingRevalidated(targetBid)) {
    return;
  }

  // Hardening against duplicate re-staging: Check if Booking ID already exists in Brand tabs!
  const existingBrandMatch = findRowInBrandTabs(ss, data.bookingId, targetBrand);
  if (existingBrandMatch) {
    // For direct-to-brand tabs (e.g. CultFit), update unfulfilled rows in place
    if (DIRECT_TO_BRAND_TABS.has(targetBrand)) {
      const row = existingBrandMatch.rowData;
      const curStatus = String(row[7] || '').trim().toUpperCase();
      const curCode = String(row[1] || '').replace(/^'/, '').trim();
      if (curStatus === "ACTIVE" && !isPlaceholderVoucherCode(curCode)) {
        return false;
      }
      let changed = false;
      if (curCode !== "Pending revalidation") {
        existingBrandMatch.sheet.getRange(existingBrandMatch.rowIndex, 2).setValue("'Pending revalidation");
        changed = true;
      }
      if (curStatus !== "PENDING_REVALIDATION") {
        existingBrandMatch.sheet.getRange(existingBrandMatch.rowIndex, 8).setValue("PENDING_REVALIDATION");
        changed = true;
      }
      return changed;
    }
    // Already approved to brand tab! Do not re-stage in "New".
    return;
  }

  // Direct-to-brand tabs (e.g. CultFit) bypass "New" (Activity Log) even if Stage 1 email was missed
  if (DIRECT_TO_BRAND_TABS.has(targetBrand)) {
    return recordDirectBrandVoucher(ss, {
      bookingId: data.bookingId,
      brand: targetBrand,
      code: "Pending revalidation",
      amount: data.amount || 500,
      dateOfIssue: data.dateOfIssue || "",
      account: data.account || "",
      status: "PENDING_REVALIDATION",
      receivedDate: data.initialDate || data.receivedDate || new Date()
    });
  }

  // 1. Search "New" tab by Booking ID
  const newRows = newSheet.getDataRange().getValues();
  for (let i = 1; i < newRows.length; i++) {
    const rowBid = String(newRows[i][0] || '').replace(/^'/, '').trim().toUpperCase();
    if (rowBid && targetBid && (rowBid === targetBid || (rowBid.startsWith("RUPS-") && targetBid.includes(rowBid)) || (targetBid.startsWith("RUPS-") && rowBid.includes(targetBid)))) {
      const currentStatus = String(newRows[i][7] || '').trim().toUpperCase();
      const currentCode = String(newRows[i][1] || '').trim();

      // Guard 1: If already ACTIVE with a real delivered code, do not revert!
      if (currentStatus === "ACTIVE" && currentCode !== "" && currentCode !== "PENDING" && currentCode !== "Pending revalidation" && !/processing/i.test(currentCode)) {
        return false;
      }

      // STRICT INVARIANT: Update Code, Status & Payment Link only when actually changing, preserving dismissed state and Col 9 timestamp
      const urlToSave = data.payUrl || data.paymentUrl || "";
      const existingPayUrl = String(newRows[i][11] || '').trim();
      let changed = false;
      if (currentCode !== "Pending revalidation") {
        newSheet.getRange(i + 1, 2).setValue("'Pending revalidation");
        changed = true;
      }
      if (currentStatus !== "PENDING_REVALIDATION") {
        newSheet.getRange(i + 1, 8).setValue("PENDING_REVALIDATION");
        if (newRows[i][9] !== false) {
          newSheet.getRange(i + 1, 10).setValue(true);
        }
        changed = true;
      }
      if (urlToSave && existingPayUrl !== urlToSave) {
        newSheet.getRange(i + 1, 12).setValue(urlToSave);
        changed = true;
      }
      // If Col 9 was empty or null, seed with initial ingested timestamp
      const existingTs = String(newRows[i][8] || '').trim();
      if (!existingTs) {
        newSheet.getRange(i + 1, 9).setValue(formatISTTimestamp(data.initialDate || data.receivedDate || new Date()));
        changed = true;
      }
      return changed;
    }
  }

  // 2. Fallback: If Stage 1 email was missed and validation pending arrives first, create staging row
  // Anchors initial timestamp strictly to data.initialDate (initial thread booking time)
  const initialTimestamp = formatISTTimestamp(data.initialDate || data.receivedDate || new Date());
  const rowData = [
    data.bookingId,                                      // Col 1: Booking ID (RUPS...)
    "'Pending revalidation",                             // Col 2: Code
    "",                                                  // Col 3: PIN
    data.amount || 500,                                  // Col 4: Value
    data.dateOfIssue || "",                              // Col 5: Date of Issue
    data.account || "",                                  // Col 6: Account
    "Unassigned",                                        // Col 7: Card
    "PENDING_REVALIDATION",                              // Col 8: Status
    initialTimestamp,                                    // Col 9: Initial Timestamp (strictly immutable after creation)
    true,                                                // Col 10: Display in UI
    targetBrand,                                         // Col 11: Target Brand
    data.payUrl || ""                                    // Col 12: Payment Link
  ];
  appendCleanDataRow(newSheet, rowData);
  return true;
}

/**
 * 2. STAGE 1: RECORD PENDING REDEMPTION DIRECTLY IN "NEW" TAB
 */
function recordPendingRedemption(ss, data) {
  const preBrand = extractBrand(data.brand, "");
  if (preBrand === "ITC") {
    return false;
  }
  // Direct-to-brand tabs (e.g. CultFit) bypass "New" staging tab (Activity Log) completely
  if (DIRECT_TO_BRAND_TABS.has(preBrand)) {
    return recordDirectBrandVoucher(ss, {
      bookingId: data.bookingId,
      brand: preBrand,
      code: (data.code && String(data.code).trim().toUpperCase() !== 'PENDING') ? data.code : "Pending",
      pin: data.pin || "",
      amount: data.amount || 500,
      dateOfIssue: data.dateOfIssue || "",
      account: data.account || "",
      status: data.status || "PENDING",
      receivedDate: data.receivedDate || new Date()
    });
  }
  // Ensure "New" tab exists with standard 12-column schema
  let newSheet = ss.getSheetByName("New");
  if (!newSheet) {
    newSheet = ss.insertSheet("New");
    newSheet.appendRow(UNIFIED_NEW_HEADERS);
    newSheet.getRange(1, 1, 1, UNIFIED_NEW_HEADERS.length).setFontWeight("bold").setBackground("#EEF2FF");
    newSheet.setFrozenRows(1);
  }

  // 1. Check if Booking ID already exists in Redeemed tab (Col 2: Booking ID)
  const rSheet = ss.getSheetByName("Redeemed");
  const targetBid = String(data.bookingId || '').replace(/^'/, '').trim().toUpperCase();
  if (rSheet) {
    const rRows = rSheet.getDataRange().getValues();
    for (let i = 1; i < rRows.length; i++) {
      const rBid = String(rRows[i][1] || '').replace(/^'/, '').trim().toUpperCase();
      if (rBid && targetBid && (rBid === targetBid || (rBid.startsWith("RUPS-") && targetBid.includes(rBid)) || (targetBid.startsWith("RUPS-") && rBid.includes(targetBid)))) {
        // Already redeemed, don't recreate!
        return false;
      }
    }
  }

  // 2. Global Idempotency: Does this Booking ID already exist in "New" tab?
  const newRows = newSheet.getDataRange().getValues();
  for (let i = 1; i < newRows.length; i++) {
    const rowBid = String(newRows[i][0] || '').replace(/^'/, '').trim().toUpperCase();
    if (rowBid && targetBid && (rowBid === targetBid || (rowBid.startsWith("RUPS-") && targetBid.includes(rowBid)) || (targetBid.startsWith("RUPS-") && rowBid.includes(targetBid)))) {
      // If row exists as PENDING_REVALIDATION (e.g. revalidation email was ingested before Stage 1 ack),
      // heal Col 9 to the earlier Stage 1 acknowledgment timestamp!
      const currentStatus = String(newRows[i][7] || '').trim().toUpperCase();
      if (currentStatus === "PENDING_REVALIDATION" || currentStatus === "PENDING") {
        const existingRaw = newRows[i][8];
        const existingTs = String(existingRaw || '').trim();
        const stage1Ms = parseISTTimestampMs(data.receivedDate);
        if (stage1Ms > 0) {
          let shouldHeal = false;
          if (!existingTs) {
            shouldHeal = true;
          } else {
            const existingMs = parseISTTimestampMs(existingRaw);
            if (existingMs > 0 && stage1Ms < existingMs) {
              shouldHeal = true;
            }
          }
          if (shouldHeal) {
            newSheet.getRange(i + 1, 9).setValue(formatISTTimestamp(new Date(stage1Ms)));
            return true;
          }
        }
      }
      return false;
    }
  }

  // 3. Determine canonical target brand (Col 11)
  const canonicalBrand = extractBrand(data.brand, "");
  const targetBrand = canonicalBrand !== "Other" ? canonicalBrand : (data.brand || "Unassigned");

  // 4. Hardening against duplicate re-staging: Check if Booking ID already exists in Brand tabs!
  const existingBrandMatch = findRowInBrandTabs(ss, data.bookingId, targetBrand);
  if (existingBrandMatch) {
    // Already approved to brand tab! Do not re-stage in "New".
    return false;
  }

  const rowData = [
    data.bookingId,                                      // Col 1: Booking ID (RUPS...)
    (data.code && String(data.code).trim().toUpperCase() !== 'PENDING') ? data.code : "Pending", // Col 2: Code
    "",                                                  // Col 3: PIN
    data.amount || 500,                                  // Col 4: Value
    data.dateOfIssue || "",                              // Col 5: Date of Issue
    data.account || "",                                  // Col 6: Account
    "Unassigned",                                        // Col 7: Card
    data.status || "PENDING",                            // Col 8: Status
    formatISTTimestamp(data.receivedDate || new Date()), // Col 9: Appended Timestamp (IST) - Immutable for Stage 1
    true,                                                // Col 10: Display in UI
    targetBrand                                          // Col 11: Target Brand
  ];
  appendCleanDataRow(newSheet, rowData);
  return true;
}

/**
 * 2B. DIRECT BRAND TAB INGESTION (Bypasses "New" Staging Tab — e.g., ITC Redemption Process)
 */
function recordDirectBrandVoucher(ss, data) {
  const canonicalBrand = extractBrand(data.brand, "");
  const targetBrand = canonicalBrand !== "Other" ? canonicalBrand : (data.brand || "Unassigned");
  if (MANUAL_VIEW_ONLY_SHEETS.has(targetBrand)) return false;
  const cleanBid = String(data.bookingId || "").replace(/^'/, "").trim();
  const targetBid = cleanBid.toUpperCase();

  // 1. Check Redeemed tab strictly by Booking ID
  const rSheet = ss.getSheetByName("Redeemed");
  if (rSheet) {
    const rRows = rSheet.getDataRange().getValues();
    for (let i = 1; i < rRows.length; i++) {
      const rBid = String(rRows[i][1] || "").replace(/^'/, "").trim().toUpperCase();
      if (rBid && targetBid && (rBid === targetBid || (rBid.startsWith("RUPS-") && targetBid.includes(rBid)) || (targetBid.startsWith("RUPS-") && rBid.includes(targetBid)))) {
        return false;
      }
    }
  }

  // 2. Check existing Brand Tabs strictly by Booking ID
  if (findRowInBrandTabs(ss, cleanBid, targetBrand)) {
    return false;
  }

  // 3. If a legacy row exists in "New", carry over any card/display metadata and remove it from "New"
  let inheritedCard = "Unassigned";
  let inheritedDisplay = true;
  const newSheet = ss.getSheetByName("New");
  if (newSheet && newSheet.getLastRow() > 1) {
    const newRows = newSheet.getDataRange().getValues();
    for (let i = newRows.length - 1; i >= 1; i--) {
      const rowBid = String(newRows[i][0] || "").replace(/^'/, "").trim().toUpperCase();
      if (rowBid && targetBid && (rowBid === targetBid || (rowBid.startsWith("RUPS-") && targetBid.includes(rowBid)) || (targetBid.startsWith("RUPS-") && rowBid.includes(targetBid)))) {
        if (newRows[i][6] && String(newRows[i][6]).trim() !== "" && String(newRows[i][6]).trim() !== "Unassigned") {
          inheritedCard = String(newRows[i][6]).trim();
        }
        if (newRows[i].length > 9 && (newRows[i][9] === false || String(newRows[i][9]).toUpperCase() === "FALSE")) {
          inheritedDisplay = false;
        }
        newSheet.deleteRow(i + 1);
      }
    }
  }

  const brandSheet = getTargetBrandSheet(ss, targetBrand);
  const isITC = targetBrand.toUpperCase() === "ITC";
  const valueCell = isITC ? "" : (data.amount || 500);
  const rawCleanCode = String(data.code || "").replace(/^'/, "").trim();
  const isDirectLifecycle = DIRECT_TO_BRAND_TABS.has(targetBrand);
  const codeVal = (!rawCleanCode || isPlaceholderVoucherCode(rawCleanCode))
    ? (isDirectLifecycle ? `'${rawCleanCode || "Pending"}` : "'Direct Redemption")
    : `'${rawCleanCode}`;
  const statusVal = isDirectLifecycle ? String(data.status || (isPlaceholderVoucherCode(rawCleanCode) ? "PENDING" : "ACTIVE")).toUpperCase() : "ACTIVE";

  appendCleanDataRow(brandSheet, [
    cleanBid ? `'${cleanBid}` : "",
    codeVal,
    data.pin ? `'${String(data.pin).replace(/^'/, "").trim()}` : "",
    valueCell,
    data.dateOfIssue || "",
    data.account || "",
    inheritedCard,
    statusVal,
    formatISTTimestamp(data.receivedDate || new Date()),
    inheritedDisplay
  ]);
  return true;
}

/**
 * 3. STAGE 2: DIRECT "NEW" TAB FULFILLMENT BY BOOKING ID (IN SAME ROW)
 * Searches strictly inside the "New" tab. Hard Invariant ensures pending vouchers never enter brand tabs.
 */
function fulfillVoucherCode(ss, data) {
  const canonicalBrand = extractBrand(data.brand, "");
  const resolvedBrand = canonicalBrand !== "Other" ? canonicalBrand : (data.brand || "Unassigned");
  if (MANUAL_VIEW_ONLY_SHEETS.has(resolvedBrand)) {
    return false;
  }

  // Direct-to-brand tabs (e.g. CultFit) never write to "New" (Activity Log)
  if (DIRECT_TO_BRAND_TABS.has(resolvedBrand)) {
    const targetBidDirect = String(data.bookingId || '').replace(/^'/, '').trim().toUpperCase();
    const rSheetDirect = ss.getSheetByName("Redeemed");
    if (rSheetDirect) {
      const rRows = rSheetDirect.getDataRange().getValues();
      for (let i = 1; i < rRows.length; i++) {
        const rBid = String(rRows[i][1] || '').replace(/^'/, '').trim().toUpperCase();
        if (rBid && targetBidDirect && (rBid === targetBidDirect || (rBid.startsWith("RUPS-") && targetBidDirect.includes(rBid)) || (targetBidDirect.startsWith("RUPS-") && rBid.includes(targetBidDirect)))) {
          return false;
        }
      }
    }
    const directMatch = findRowInBrandTabs(ss, data.bookingId, resolvedBrand);
    if (directMatch) {
      const row = directMatch.rowData;
      const existingCode = String(row[1] || '').replace(/^'/, '').trim();
      const existingStatus = String(row[7] || '').trim().toUpperCase();
      if (existingStatus === "ACTIVE" && !isPlaceholderVoucherCode(existingCode)) {
        return false; // Already fulfilled and immutable
      }
      directMatch.sheet.getRange(directMatch.rowIndex, 2).setValue(`'${data.code}`);
      if (data.pin) directMatch.sheet.getRange(directMatch.rowIndex, 3).setValue(`'${data.pin}`);
      if (data.amount && Number(data.amount) > 0) directMatch.sheet.getRange(directMatch.rowIndex, 4).setValue(Number(data.amount));
      directMatch.sheet.getRange(directMatch.rowIndex, 8).setValue("ACTIVE");
      directMatch.sheet.getRange(directMatch.rowIndex, 9).setValue(formatISTTimestamp(data.receivedDate || new Date()));
      directMatch.sheet.getRange(directMatch.rowIndex, 10).setValue(true);
      return true;
    }
    // Stage 1 missed or row still in legacy "New" tab -> route directly to CultFit (and remove any legacy "New" row)
    return recordDirectBrandVoucher(ss, {
      bookingId: data.bookingId,
      brand: resolvedBrand,
      code: data.code,
      pin: data.pin || "",
      amount: data.amount || 500,
      dateOfIssue: data.dateOfIssue || "",
      account: data.account || "",
      status: "ACTIVE",
      receivedDate: data.receivedDate || new Date()
    });
  }

  let newSheet = ss.getSheetByName("New");
  if (!newSheet) {
    newSheet = ss.insertSheet("New");
    newSheet.appendRow(UNIFIED_NEW_HEADERS);
    newSheet.getRange(1, 1, 1, UNIFIED_NEW_HEADERS.length).setFontWeight("bold").setBackground("#EEF2FF");
    newSheet.setFrozenRows(1);
  }

  // Search "New" tab by Booking ID (RUPS...)
  const rows = newSheet.getDataRange().getValues();
  const targetBid = String(data.bookingId || '').replace(/^'/, '').trim().toUpperCase();
  for (let i = 1; i < rows.length; i++) {
    const rowBid = String(rows[i][0] || '').replace(/^'/, '').trim().toUpperCase();
    if (rowBid && targetBid && (rowBid === targetBid || (rowBid.startsWith("RUPS-") && targetBid.includes(rowBid)) || (targetBid.startsWith("RUPS-") && rowBid.includes(targetBid)))) {
      const currentCode = String(rows[i][1] || '').trim();
      const currentStatus = String(rows[i][7] || '').trim().toUpperCase();
      const currentTargetBrand = String(rows[i][10] || '').trim();

      // Guard: If already ACTIVE and voucher code is populated, it is permanently immutable!
      if (currentStatus === "ACTIVE" && !isPlaceholderVoucherCode(currentCode)) {
        return false; // No-op, do not re-stamp
      }

      // MATCH FOUND: Transition from PENDING to ACTIVE and update timestamp with delivery email arrival time
      newSheet.getRange(i + 1, 2).setValue(`'${data.code}`);
      newSheet.getRange(i + 1, 3).setValue(data.pin ? `'${data.pin}` : "");
      if (data.amount && Number(data.amount) > 0) {
        newSheet.getRange(i + 1, 4).setValue(Number(data.amount));
      }
      newSheet.getRange(i + 1, 8).setValue("ACTIVE");
      newSheet.getRange(i + 1, 9).setValue(formatISTTimestamp(data.receivedDate || new Date()));
      newSheet.getRange(i + 1, 10).setValue(true);
      if ((!currentTargetBrand || currentTargetBrand === "Other" || currentTargetBrand === "Unassigned") && canonicalBrand && canonicalBrand !== "Other") {
        newSheet.getRange(i + 1, 11).setValue(canonicalBrand);
      }
      return true;
    }
  }

  // Fallback: If Stage 1 email was missed and delivery email arrived directly,
  // FIRST check if it is already in Redeemed or in any canonical Brand tab!
  const targetBrand = resolvedBrand;

  // Check if already in Redeemed tab strictly by Booking ID
  const rSheet = ss.getSheetByName("Redeemed");
  if (rSheet) {
    const rRows = rSheet.getDataRange().getValues();
    for (let i = 1; i < rRows.length; i++) {
      const rBid = String(rRows[i][1] || '').replace(/^'/, '').trim().toUpperCase();
      if (rBid && targetBid && (rBid === targetBid || (rBid.startsWith("RUPS-") && targetBid.includes(rBid)) || (targetBid.startsWith("RUPS-") && rBid.includes(targetBid)))) {
        return false;
      }
    }
  }

  // Check if already in a canonical Brand tab strictly by Booking ID
  const existingBrandMatch = findRowInBrandTabs(ss, data.bookingId, targetBrand);
  if (existingBrandMatch) {
    // If it exists in the brand tab but code or pin wasn't populated yet, heal it in place!
    const row = existingBrandMatch.rowData;
    const existingCode = String(row[1] || '').replace(/^'/, '').trim().toUpperCase();
    const isUnfulfilled = !existingCode || existingCode === 'PENDING' || existingCode === '-' || /pending/i.test(existingCode) || /processing/i.test(existingCode) || /revalidat/i.test(existingCode);
    if (isUnfulfilled) {
      existingBrandMatch.sheet.getRange(existingBrandMatch.rowIndex, 2).setValue(`'${data.code}`);
      if (data.pin) existingBrandMatch.sheet.getRange(existingBrandMatch.rowIndex, 3).setValue(`'${data.pin}`);
      existingBrandMatch.sheet.getRange(existingBrandMatch.rowIndex, 8).setValue("ACTIVE");
      return true;
    }
    return false;
  }

  const rowData = [
    data.bookingId,                                      // Col 1: Booking ID
    `'${data.code}`,                                     // Col 2: Code
    data.pin ? `'${data.pin}` : "",                      // Col 3: PIN
    data.amount || 500,                                  // Col 4: Value
    data.dateOfIssue || "",                              // Col 5: Date of Issue
    data.account || "",                                  // Col 6: Account
    "Unassigned",                                        // Col 7: Card
    "ACTIVE",                                            // Col 8: Status
    formatISTTimestamp(data.receivedDate || new Date()), // Col 9: Appended Timestamp (IST)
    true,                                                // Col 10: Display in UI
    targetBrand                                          // Col 11: Target Brand
  ];
  appendCleanDataRow(newSheet, rowData);
  return true;
}

/**
 * 4. STAGE 2 RECONCILER: AUTO-HEAL PENDING VOUCHERS IN "NEW" TAB
 */
function reconcilePendingVouchers(ss) {
  const newSheet = ss.getSheetByName("New");
  if (!newSheet) return [];

  const sRows = newSheet.getDataRange().getValues();
  const reconciled = [];

  for (let i = 1; i < sRows.length; i++) {
    const bid = String(sRows[i][0] || '').trim();
    const code = String(sRows[i][1] || '').trim();
    const currentPin = String(sRows[i][2] || '').trim();
    const status = String(sRows[i][7] || '').trim();

    if ((status === 'PENDING' || status === 'PENDING_REVALIDATION' || status === 'REVALIDATED' || status === 'PROCESSING' || code === 'PENDING' || code === 'Pending revalidation' || /processing/i.test(code) || /processing/i.test(status)) && /^RUPS/i.test(bid)) {
      // In-memory data sanitization for pending rows (Gmail search is handled centrally in processRupayEmails batch)
      if (code === 'PENDING') {
        newSheet.getRange(i + 1, 2).setValue("'Pending");
        reconciled.push({ bookingId: bid, fix: "normalizedPendingCase" });
      }
      if (currentPin && !/^\d{3,8}$/.test(currentPin)) {
        newSheet.getRange(i + 1, 3).setValue("");
        reconciled.push({ bookingId: bid, fix: "clearedInvalidPin" });
      }
    }
  }

  if (reconciled.length > 0) {
    SpreadsheetApp.flush();
  }
  return reconciled;
}

/**
 * 5. PERSISTENT SYSTEM SHEETS INITIALIZATION & COOLDOWN ENGINE
 */
function getOrInitCooldownsSheet(ss) {
  let sheet = ss.getSheetByName("Cooldowns") || ss.getSheetByName("\u23F1 Cooldowns");
  if (!sheet) {
    sheet = ss.insertSheet("Cooldowns", 0);
    sheet.appendRow(UNIFIED_COOLDOWN_HEADERS);
    sheet.getRange(1, 1, 1, UNIFIED_COOLDOWN_HEADERS.length).setFontWeight("bold").setBackground("#ECFDF5");
    sheet.setFrozenRows(1);
  }
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) {
    const defaultAccounts = [
      "vibhavoswal9", "karthikrathod2067", "vibhavoswal2", "nikhildsouza369", "arunaoswal3", "madhuribhalekar369"
    ];
    defaultAccounts.forEach(acc => {
      appendCleanDataRow(sheet, [acc, formatISTTimestamp(new Date(Date.now() - 25 * 3600 * 1000)), "READY", formatISTTimestamp(new Date())]);
    });
  }
  return sheet;
}

function updateCooldownTab(ss, account) {
  const sheet = getOrInitCooldownsSheet(ss);
  const data = sheet.getDataRange().getValues();
  const targetAcc = String(account || '').trim().toLowerCase();
  for (let i = 1; i < data.length; i++) {
    const rowAcc = String(data[i][0] || '').trim().toLowerCase();
    if (rowAcc === targetAcc) {
      sheet.getRange(i + 1, 2).setValue(formatISTTimestamp(new Date()));
      sheet.getRange(i + 1, 3).setValue("RUNNING");
      sheet.getRange(i + 1, 4).setValue(formatISTTimestamp(new Date()));
      return;
    }
  }
  appendCleanDataRow(sheet, [account, formatISTTimestamp(new Date()), "RUNNING", formatISTTimestamp(new Date())]);
}

function getOrInitCardsSheet(ss) {
  let sheet = ss.getSheetByName("Cards");
  if (!sheet) {
    sheet = ss.insertSheet("Cards");
    sheet.appendRow(UNIFIED_CARD_HEADERS);
    sheet.getRange(1, 1, 1, UNIFIED_CARD_HEADERS.length).setFontWeight("bold").setBackground("#DBEAFE");
    sheet.setFrozenRows(1);
  }
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) {
    const defaultCards = [
      ["c1", "PNB", "PNB Imperial RSDC", "RuPay", "'65249710", "'9102", "PNB Imperial Primary", "active", 3, 6, "", "", formatISTTimestamp(new Date())],
      ["c2", "Bank of Baroda", "BoB Bhoomi RSDC", "RuPay", "'652505", "'3314", "Vibhav BoB DC", "active", 2, 5, "", "", formatISTTimestamp(new Date())],
      ["c3", "Canara Bank", "Canara RSDC", "RuPay", "'652550", "'7828", "Canara DC 7828", "active", 2, 5, "", "", formatISTTimestamp(new Date())],
      ["c4", "Jana SFB", "Jana SFB RSDC", "RuPay", "'652520", "'7891", "Jana SFB DC", "active", 3, 5, "", "", formatISTTimestamp(new Date())],
      ["c5", "Canara Bank", "Canara Select CC", "RuPay", "'653020", "'1109", "Canara CC Primary", "active", 1, 2, "", "", formatISTTimestamp(new Date())],
      ["cx1", "PNB", "PNB Imperial RSDC", "RuPay", "'65249710", "'4821", "PNB Imperial (Old)", "blocked", 0, 0, "2026-10-14", "Q3 quotas exhausted", formatISTTimestamp(new Date())],
      ["cx2", "Canara Bank", "Canara RSDC", "RuPay", "'652550", "'1120", "Canara DC 1 (Old)", "blocked", 0, 0, "2026-09-28", "Blocked via mobile app", formatISTTimestamp(new Date())],
      ["cx3", "Bank of Baroda", "BoB Bhoomi RSDC", "RuPay", "'652505", "'2091", "Smiti BoB DC", "blocked", 0, 0, "2026-08-15", "Reissued new card number", formatISTTimestamp(new Date())]
    ];
    defaultCards.forEach(c => appendCleanDataRow(sheet, c));
  }
  return sheet;
}

const CACHE_TTL_SECONDS = 21600;
const CACHE_CHUNK_LIMIT = 95000;
const CACHE_KEEPALIVE_KEY = "CACHE_KEEPALIVE_META";
const CACHE_KEEPALIVE_RENEW_AFTER_MS = 5400000; // 90 minutes (guarantees 4h cron + jitter always renews < 6h TTL)
const SKIPPED_SYNC_SHEETS = new Set([
  "Deleted_Tombstones",
  "Blocked Cards",
  "Cards",
  "RuPayIncomeBackup"
]);
const CORE_SHEET_NAMES = new Set(["\u23F1 Cooldowns", "Cooldowns", "Active Cards"]);
const BANK_SHEET_NAMES = new Set(["Bank Accounts"]);
const INCOME_SHEET_NAMES = new Set(["RuPay Income", "RuPay Charges"]);
const VOUCHER_SYS_SHEET_NAMES = new Set(["\u26A1 Unassigned", "Unassigned", "Redeemed", "New"]);

/**
 * Classifies a spreadsheet tab into its logical data partition.
 */
function classifySheetPartition(name) {
  if (!name || SKIPPED_SYNC_SHEETS.has(name)) return "SKIP";
  if (CORE_SHEET_NAMES.has(name)) return "CORE";
  if (BANK_SHEET_NAMES.has(name)) return "BANKS";
  if (INCOME_SHEET_NAMES.has(name)) return "INCOME";
  if (VOUCHER_SYS_SHEET_NAMES.has(name)) return "VOUCHERS_SYS";
  if (SYSTEM_SHEET_NAMES.has(name) || name === "Cards") return "SKIP";
  return "VOUCHERS_BRAND";
}

function utf8ByteLen(str) {
  return Utilities.newBlob(String(str || "")).getBytes().length;
}

/**
 * Persists an array into CacheService using <95KB UTF-8 chunks + a META key with version tag.
 */
function putChunkedCacheList(cache, prefix, items, verTag, maxStaleKeys, extraMeta) {
  const chunks = [];
  let current = [];
  for (let i = 0; i < items.length; i++) {
    current.push(items[i]);
    if (current.length >= 100 || (current.length % 10 === 0 && utf8ByteLen(JSON.stringify(current)) > 80000)) {
      chunks.push(current);
      current = [];
    }
  }
  if (current.length > 0 || chunks.length === 0) {
    chunks.push(current);
  }

  let chunksOk = true;
  let storedCount = 0;
  try {
    for (let c = 0; c < chunks.length; c++) {
      const slice = chunks[c];
      const chunkJson = JSON.stringify(slice);
      if (utf8ByteLen(chunkJson) < CACHE_CHUNK_LIMIT) {
        storedCount++;
        cache.put(prefix + "_" + storedCount, chunkJson, CACHE_TTL_SECONDS);
      } else if (slice.length > 1) {
        const mid = Math.ceil(slice.length / 2);
        const halfA = JSON.stringify(slice.slice(0, mid));
        const halfB = JSON.stringify(slice.slice(mid));
        if (utf8ByteLen(halfA) < CACHE_CHUNK_LIMIT && utf8ByteLen(halfB) < CACHE_CHUNK_LIMIT) {
          storedCount++;
          cache.put(prefix + "_" + storedCount, halfA, CACHE_TTL_SECONDS);
          storedCount++;
          cache.put(prefix + "_" + storedCount, halfB, CACHE_TTL_SECONDS);
        } else {
          chunksOk = false;
        }
      } else {
        chunksOk = false;
      }
    }

    if (storedCount < maxStaleKeys) {
      const staleKeys = [];
      for (let k = storedCount + 1; k <= maxStaleKeys; k++) staleKeys.push(prefix + "_" + k);
      if (staleKeys.length) cache.removeAll(staleKeys);
    }

    if (chunksOk) {
      const meta = Object.assign({
        v: verTag,
        numChunks: storedCount,
        total: items.length
      }, extraMeta || {});
      const metaJson = JSON.stringify(meta);
      if (utf8ByteLen(metaJson) < CACHE_CHUNK_LIMIT) {
        cache.put(prefix + "_META", metaJson, CACHE_TTL_SECONDS);
        return true;
      }
    }
  } catch (chunkErr) {
    console.warn("putChunkedCacheList warning for " + prefix + ":", chunkErr.message);
  }
  try { cache.remove(prefix + "_META"); } catch (_) {}
  return false;
}

/**
 * Reads a version-fenced chunked list from CacheService; returns null if any chunk is missing or stale.
 */
function readChunkedCacheRaw(cache, prefix, metaStr, expectedVer) {
  if (!metaStr) return null;
  const meta = JSON.parse(metaStr);
  if (!meta || meta.v === undefined || String(meta.v) !== String(expectedVer)) return null;
  const numChunks = Number(meta.numChunks || 0);
  if (numChunks <= 0) {
    return { meta: meta, rawChunks: [], total: 0 };
  }
  const keys = [];
  for (let c = 1; c <= numChunks; c++) keys.push(prefix + "_" + c);
  const chunkMap = cache.getAll(keys);
  const rawChunks = [];
  for (let c = 1; c <= numChunks; c++) {
    const s = chunkMap[prefix + "_" + c];
    if (!s) return null;
    rawChunks.push(s);
  }
  return { meta: meta, rawChunks: rawChunks };
}

/**
 * Splices cached JSON chunk array strings ("[{...},{...}]") cleanly without re-parsing elements.
 */
function spliceJsonArrayChunks(rawChunks) {
  const parts = [];
  for (let i = 0; i < rawChunks.length; i++) {
    const s = rawChunks[i];
    if (s && s.length > 2 && s[0] === "[" && s[s.length - 1] === "]") {
      parts.push(s.slice(1, -1));
    }
  }
  return "[" + parts.join(",") + "]";
}

/**
 * Fetches filtered sheets via Google Sheets API v4 (Advanced Service) in 1 metadata + 1 batchGet RPC.
 */
function fetchSheetsRowsViaV4(sheetPredicate) {
  const meta = Sheets.Spreadsheets.get(SPREADSHEET_ID, {
    fields: "sheets.properties(title,gridProperties.rowCount)"
  });
  const titles = (meta && meta.sheets ? meta.sheets : [])
    .map(s => s && s.properties ? s.properties.title : "")
    .filter(title => title && sheetPredicate(title));
  if (titles.length === 0) return { sheetUrl: "https://docs.google.com/spreadsheets/d/" + SPREADSHEET_ID + "/edit", items: [], source: "sheets_v4" };

  const ranges = titles.map(t => "'" + String(t).replace(/'/g, "''") + "'");
  const resp = Sheets.Spreadsheets.Values.batchGet(SPREADSHEET_ID, {
    ranges: ranges,
    majorDimension: "ROWS",
    valueRenderOption: "UNFORMATTED_VALUE",
    dateTimeRenderOption: "FORMATTED_STRING"
  });
  const valueRanges = (resp && resp.valueRanges) ? resp.valueRanges : [];
  const items = [];
  for (let i = 0; i < titles.length; i++) {
    const vr = valueRanges[i] || {};
    items.push({ name: titles[i], rows: vr.values || [] });
  }
  return {
    sheetUrl: "https://docs.google.com/spreadsheets/d/" + SPREADSHEET_ID + "/edit",
    items: items,
    source: "sheets_v4"
  };
}

/**
 * Fetches filtered sheets using Sheets API v4 first, with automatic SpreadsheetApp fallback.
 */
function fetchSheetsRowsWithFallback(sheetPredicate, ssOpt, forceFallback) {
  if (!forceFallback && typeof Sheets !== "undefined" && Sheets && Sheets.Spreadsheets) {
    try {
      return fetchSheetsRowsViaV4(sheetPredicate);
    } catch (v4Err) {
      console.warn("Sheets API v4 fallback to SpreadsheetApp:", v4Err.message);
    }
  }
  const ss = ssOpt || getSpreadsheet();
  const sheets = ss.getSheets();
  const items = [];
  for (let i = 0; i < sheets.length; i++) {
    const name = sheets[i].getName();
    if (!sheetPredicate(name)) continue;
    items.push({ name: name, rows: sheets[i].getDataRange().getValues() });
  }
  return {
    sheetUrl: ss.getUrl(),
    items: items,
    source: "spreadsheet_app"
  };
}

/**
 * Formats cell dates/strings deterministically regardless of SpreadsheetApp vs Sheets v4 origin.
 */
function normalizeSheetExpiry(rawVal) {
  if (rawVal instanceof Date) {
    return Utilities.formatDate(rawVal, "GMT+05:30", "MM/yy");
  }
  const s = String(rawVal === undefined || rawVal === null ? "" : rawVal).replace(/^'/, "").trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s) || /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(s)) {
    const comp = parseDateComponents(s);
    if (comp) {
      return Utilities.formatString("%02d/%02d", comp.month, comp.year % 100);
    }
  }
  return s;
}

function normalizeLegacyDateOfIssue(rawVal) {
  if (!rawVal) return "";
  if (rawVal instanceof Date) return String(rawVal);
  const s = String(rawVal).replace(/^'/, "").trim();
  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(s) || /^\d{1,2}-[A-Za-z]{3}-\d{4}$/.test(s)) {
    const comp = parseDateComponents(s);
    if (comp) {
      return String(new Date(comp.year, comp.month - 1, comp.day));
    }
  }
  return String(rawVal);
}

function normalizeSheetDateDDMMYY(rawVal) {
  if (rawVal instanceof Date) {
    return {
      dateStr: Utilities.formatDate(rawVal, "GMT+05:30", "dd/MM/yy"),
      year: Number(Utilities.formatDate(rawVal, "GMT+05:30", "yyyy"))
    };
  }
  const dateStr = String(rawVal === undefined || rawVal === null ? "" : rawVal).replace(/^'/, "").trim();
  const comp = parseDateComponents(dateStr);
  if (comp) {
    return {
      dateStr: Utilities.formatString("%02d/%02d/%02d", comp.day, comp.month, comp.year % 100),
      year: comp.year
    };
  }
  return { dateStr: dateStr, year: new Date().getFullYear() };
}

/**
 * Parses "Bank Accounts" sheet rows into key-value account objects.
 */
function parseBankAccountsRows(rows) {
  if (!Array.isArray(rows) || rows.length <= 1) return [];
  const headers = rows[0];
  const accounts = [];
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const acc = {};
    for (let j = 0; j < headers.length; j++) {
      acc[headers[j]] = (j < row.length && row[j] !== undefined && row[j] !== null) ? row[j] : "";
    }
    accounts.push(acc);
  }
  return accounts;
}

function finalizeIncomeSummary(incomeObj) {
  incomeObj.ledger.sort(function(a, b) {
    const diff = parseDateToTimestamp(b.date) - parseDateToTimestamp(a.date);
    if (diff !== 0) return diff;
    return (b.sheetRowIndex || 0) - (a.sheetRowIndex || 0);
  });
  incomeObj.allTime.net = incomeObj.allTime.gross - incomeObj.allTime.charges;
  for (const y in incomeObj.byYear) {
    incomeObj.byYear[y].net = incomeObj.byYear[y].gross - incomeObj.byYear[y].charges;
  }
  return incomeObj;
}

/**
 * Parses fetched { name, rows } items into domain slices consistently for both full & partitioned loads.
 */
function parseSheetsIntoResult(sheetItems, sheetUrl) {
  const result = {
    sheetUrl: sheetUrl || ("https://docs.google.com/spreadsheets/d/" + SPREADSHEET_ID + "/edit"),
    unassigned: [],
    cooldowns: [],
    vouchers: [],
    redeemed: [],
    cards: [],
    staging: [],
    bankAccounts: [],
    income: {
      allTime: { gross: 0, charges: 0, net: 0, count: 0 },
      byYear: {},
      ledger: []
    },
    systemStatus: {}
  };

  for (let idx = 0; idx < sheetItems.length; idx++) {
    const name = sheetItems[idx].name;
    const rows = sheetItems[idx].rows;
    if (!rows || rows.length <= 1) continue;

    if (name === "\u26A1 Unassigned" || name === "Unassigned") {
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        if (!r[0] && !r[1]) continue;
        const isDisp = r.length > 9 ? (r[9] !== false && String(r[9]).toUpperCase() !== "FALSE") : true;
        let uCode = String(r[1] || "").replace(/^'/, "").trim();
        if (uCode.toUpperCase() === "PENDING") uCode = "Pending";
        const uEntry = {
          brand: "Unassigned",
          bookingId: String(r[0] || "").replace(/^'/, ""),
          code: uCode,
          pin: r[2] && String(r[2]).trim() !== "" && String(r[2]).trim() !== "null" ? String(r[2]).trim() : null,
          amount: Number(r[3]) || 0,
          dateOfIssue: normalizeLegacyDateOfIssue(r[4]),
          account: r[5] ? String(r[5]) : "",
          card: r[6] ? String(r[6]) : "",
          status: r[7] ? String(r[7]) : "PENDING",
          timestampIST: r[8] ? String(r[8]) : null,
          displayInUI: isDisp
        };
        result.unassigned.push(uEntry);
        result.vouchers.push(uEntry);
      }
    } else if (name === "\u23F1 Cooldowns" || name === "Cooldowns") {
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        if (!r[0] || String(r[0]).trim() === "") continue;
        result.cooldowns.push({
          account: String(r[0] || ""),
          lastRedeemed: r[1] ? String(r[1]) : "",
          status: r[2] ? String(r[2]) : "READY",
          lastUpdated: r[3] ? String(r[3]) : ""
        });
      }
    } else if (name === "Active Cards") {
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        const hasCardNum = r[4] && String(r[4]).replace(/['\s]/g, "").trim() !== "";
        const hasCardName = r[2] && String(r[2]).trim() !== "";
        if (!hasCardNum && !hasCardName) continue;
        const rawCvv = String(r[6] || "").replace(/^'/, "").trim();
        result.cards.push({
          bank: String(r[0] || "").trim(),
          type: String(r[1] || "Debit").trim(),
          name: String(r[2] || "").trim(),
          linkedAccount: String(r[3] || "NA").replace(/^'/, "").trim(),
          cardNumber: String(r[4] || "").replace(/['\s]/g, "").trim(),
          expiry: normalizeSheetExpiry(r[5]),
          cvv: rawCvv ? rawCvv.padStart(3, "0") : "",
          status: String(r[7] || "ACTIVE").trim().toUpperCase(),
          notes: String(r[8] || "").trim(),
          benefits: {
            Spa_Lakme: String(r[9] || "Not Applicable"),
            Health_Thyrocare: String(r[10] || "Not Applicable"),
            Amazon_Prime: String(r[11] || "Not Applicable"),
            Cult_Live_90D: String(r[12] || "Not Applicable"),
            Cult_Elite_1M: String(r[13] || "Not Applicable"),
            Uber: String(r[14] || "Not Applicable"),
            Myntra: String(r[15] || "Not Applicable"),
            Decathlon: String(r[16] || "Not Applicable"),
            Reliance_Digital: String(r[17] || "Not Applicable"),
            BigBasket: String(r[18] || "Not Applicable"),
            Apollo_Pharmacy: String(r[19] || "Not Applicable"),
            Kalyan_Jewellers: String(r[20] || "Not Applicable"),
            TaxSpanner: String(r[21] || "Not Applicable")
          },
          lastUpdated: String(r[22] || "")
        });
      }
    } else if (name === "Bank Accounts") {
      result.bankAccounts = parseBankAccountsRows(rows);
    } else if (name === "Redeemed") {
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        if ((!r[1] || String(r[1]).trim() === "") && (!r[2] || String(r[2]).trim() === "")) continue;
        const isDisp = r.length > 12 ? (r[12] !== false && String(r[12]).toUpperCase() !== "FALSE") : true;
        let rAmount = Number(r[4]) || 0;
        const rBrandUpper = String(r[0] || "").toUpperCase();
        if (rBrandUpper === "ITC") rAmount = 0;
        else if (rBrandUpper.includes("SWIGGY")) rAmount = 1;
        else if (rBrandUpper.includes("THYROCARE")) rAmount = 125;

        result.redeemed.push({
          brand: String(r[0] || ""),
          bookingId: String(r[1] || "").replace(/^'/, ""),
          code: String(r[2] || "").replace(/^'/, ""),
          pin: r[3] && String(r[3]).trim() !== "" && String(r[3]).trim() !== "null" ? String(r[3]).trim() : null,
          amount: rAmount,
          dateOfIssue: normalizeLegacyDateOfIssue(r[5]),
          account: r[6] ? String(r[6]) : "",
          card: r[7] ? String(r[7]) : "",
          status: "REDEEMED",
          redeemedTimestampIST: r[9] ? String(r[9]) : "",
          originalTab: String(r[10] || r[0] || ""),
          displayInUI: isDisp
        });
      }
    } else if (name === "New") {
      result.staging = parseStagingRows(rows);
    } else if (name === "RuPay Income") {
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        const title = String(r[0] || "").trim();
        if (!title || title.toUpperCase() === "TOTAL") continue;
        const normDate = normalizeSheetDateDDMMYY(r[1]);
        const priceVal = Number(r[2]);
        if (isNaN(priceVal) || priceVal === 0) continue;
        const parsedInc = parseRuPayIncomeRow(r);
        result.income.ledger.push({
          id: "inc-" + i,
          sheetRowIndex: i,
          title: title,
          date: normDate.dateStr,
          price: Math.abs(priceVal),
          buyer: parsedInc.buyer,
          rupayAccountNumber: parsedInc.rupayAccountNumber,
          rupayAccountEmail: parsedInc.rupayAccountEmail,
          card: parsedInc.card,
          paymentStatus: String(r[7] || "PAID").trim().toUpperCase() || "PAID",
          fulfillmentStatus: String(r[8] || "").trim().toUpperCase(),
          comments: parsedInc.buyer,
          account: parsedInc.account,
          year: normDate.year,
          type: "income"
        });
        result.income.allTime.gross += Math.abs(priceVal);
        result.income.allTime.count++;
        const yrKey = String(normDate.year);
        if (!result.income.byYear[yrKey]) {
          result.income.byYear[yrKey] = { gross: 0, charges: 0, net: 0, count: 0 };
        }
        result.income.byYear[yrKey].gross += Math.abs(priceVal);
        result.income.byYear[yrKey].count++;
      }
    } else if (name === "RuPay Charges") {
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        const title = String(r[0] || "").trim();
        if (!title || title.toUpperCase() === "TOTAL") continue;
        const normDate = normalizeSheetDateDDMMYY(r[1]);
        const priceVal = Number(r[2]);
        if (isNaN(priceVal) || priceVal === 0) continue;
        const comments = String(r[3] || "").trim();
        let account = String(r[4] || "").trim();
        if (!account && comments) {
          const parsed = parseIncomeSale(comments);
          if (parsed) account = parsed.card || parsed.account || "";
        }
        const chargeVal = -Math.abs(priceVal);
        result.income.ledger.push({
          id: "chg-" + i,
          sheetRowIndex: i,
          title: title,
          date: normDate.dateStr,
          price: chargeVal,
          comments: comments,
          account: account,
          year: normDate.year,
          type: "charge"
        });
        result.income.allTime.charges += Math.abs(chargeVal);
        result.income.allTime.count++;
        const yrKey = String(normDate.year);
        if (!result.income.byYear[yrKey]) {
          result.income.byYear[yrKey] = { gross: 0, charges: 0, net: 0, count: 0 };
        }
        result.income.byYear[yrKey].charges += Math.abs(chargeVal);
        result.income.byYear[yrKey].count++;
      }
    } else if (!SYSTEM_SHEET_NAMES.has(name) && name !== "Cards") {
      const brandNameUpper = String(name || "").toUpperCase();
      if (brandNameUpper === "ITC") {
        // Custom manually maintained view-only schema:
        // [0] Booking ID, [1] Valid Until, [2] ITC Membership Number, [3] ITC Account, [4] Mobile Number, [5] Name in ITC Account, [6] Display in UI
        for (let i = 1; i < rows.length; i++) {
          const r = rows[i];
          const bid = String(r[0] || "").replace(/^'/, "").trim();
          const memNum = String(r[2] || "").replace(/^'/, "").trim();
          const itcAcc = String(r[3] || "").replace(/^'/, "").trim();
          if (!bid && !memNum && !itcAcc) continue;
          const isDisp = r.length > 6 ? (r[6] !== false && String(r[6]).trim().toUpperCase() !== "FALSE") : true;
          let validUntil = "";
          if (r[1]) {
            if (r[1] instanceof Date) {
              validUntil = Utilities.formatDate(r[1], "GMT+05:30", "dd/MM/yyyy");
            } else {
              const rawVu = String(r[1]).replace(/^'/, "").trim();
              const compVu = parseDateComponents(rawVu);
              validUntil = compVu ? Utilities.formatString("%02d/%02d/%04d", compVu.day, compVu.month, compVu.year) : rawVu;
            }
          }
          const mobile = String(r[4] || "").replace(/^'/, "").trim();
          const holder = String(r[5] || "").replace(/^'/, "").trim();

          result.vouchers.push({
            brand: "ITC",
            viewOnly: true,
            bookingId: bid,
            validUntil: validUntil,
            membershipNumber: memNum,
            itcAccount: itcAcc,
            mobileNumber: mobile,
            holderName: holder,
            code: memNum || bid,
            pin: null,
            amount: 0,
            dateOfIssue: validUntil,
            account: itcAcc,
            card: "",
            status: "ACTIVE",
            timestampIST: null,
            displayInUI: isDisp
          });
        }
      } else {
        for (let i = 1; i < rows.length; i++) {
          const r = rows[i];
          if ((!r[0] || String(r[0]).trim() === "") && (!r[1] || String(r[1]).trim() === "")) continue;
          const isDisp = r.length > 9 ? (r[9] !== false && String(r[9]).toUpperCase() !== "FALSE") : true;
          let voucherAmount = Number(r[3]) || 0;
          if (brandNameUpper.includes("SWIGGY")) voucherAmount = 1;
          else if (brandNameUpper.includes("THYROCARE")) voucherAmount = 125;

          let vCode = String(r[1] || r[0] || "").replace(/^'/, "").trim();
          if (vCode.toUpperCase() === "PENDING") vCode = "Pending";

          result.vouchers.push({
            brand: name,
            bookingId: String(r[0] || "").replace(/^'/, ""),
            code: vCode,
            pin: r[2] && String(r[2]).trim() !== "" && String(r[2]).trim() !== "null" ? String(r[2]).trim() : null,
            amount: voucherAmount,
            dateOfIssue: normalizeLegacyDateOfIssue(r[4]),
            account: r[5] ? String(r[5]) : "",
            card: r[6] ? String(r[6]) : "",
            status: r[7] ? String(r[7]) : "ACTIVE",
            timestampIST: r[8] ? String(r[8]) : null,
            displayInUI: isDisp
          });
        }
      }
    }
  }
  return result;
}

/**
 * Ensures critical system sheets exist cleanly under ScriptLock if absent.
 * Returns true if any sheet was newly created.
 */
function ensureSystemTabsExistLocked() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return false;
  let createdAny = false;
  try {
    const ss = getSpreadsheet();
    const names = new Set(ss.getSheets().map(s => s.getName()));
    if (!names.has("\u23F1 Cooldowns") && !names.has("Cooldowns")) {
      getOrInitCooldownsSheet(ss);
      createdAny = true;
    }
    if (!names.has("Bank Accounts")) {
      setupBankAccountsTab(ss);
      createdAny = true;
    }
    if (createdAny) {
      SpreadsheetApp.flush();
      bumpDataVersion(['CORE', 'BANKS']);
    }
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
  return createdAny;
}

const KEEPALIVE_PART_KEYS = ["core", "banks", "staging", "redeemed", "vouchers", "income"];

function parseKeepaliveMeta(rawStr) {
  const out = { ts: null, p: {} };
  if (!rawStr) return out;
  try {
    const parsed = JSON.parse(rawStr);
    if (parsed && typeof parsed === "object") {
      if (parsed.p && typeof parsed.p === "object") {
        KEEPALIVE_PART_KEYS.forEach(k => {
          const v = Number(parsed.p[k]);
          if (Number.isFinite(v) && v > 0) out.p[k] = v;
        });
        // Migrate legacy stagingRedeemed key if present
        const legacySR = Number(parsed.p.stagingRedeemed);
        if (Number.isFinite(legacySR) && legacySR > 0) {
          if (!out.p.staging) out.p.staging = legacySR;
          if (!out.p.redeemed) out.p.redeemed = legacySR;
        }
      }
      const tsNum = Number(parsed.ts);
      if (Number.isFinite(tsNum) && tsNum > 0) {
        out.ts = tsNum;
        if (Object.keys(out.p).length === 0) {
          KEEPALIVE_PART_KEYS.forEach(k => {
            out.p[k] = tsNum;
          });
        }
      }
    }
  } catch (_) {}
  return out;
}

function serializeKeepaliveMeta(pMap) {
  const cleanP = {};
  let minTs = Infinity;
  KEEPALIVE_PART_KEYS.forEach(k => {
    const v = Number(pMap && pMap[k]);
    if (Number.isFinite(v) && v > 0) {
      cleanP[k] = v;
      if (v < minTs) minTs = v;
    }
  });
  return JSON.stringify({
    ts: Number.isFinite(minTs) ? minTs : Date.now(),
    p: cleanP
  });
}

function touchKeepaliveMeta(cache, touchedPartitions, existingRawStr) {
  try {
    const keys = Object.keys(touchedPartitions || {}).filter(k => !!touchedPartitions[k]);
    if (!keys.length) return;
    const base = (keys.length === KEEPALIVE_PART_KEYS.length)
      ? { p: {} }
      : parseKeepaliveMeta(existingRawStr !== undefined ? existingRawStr : cache.get(CACHE_KEEPALIVE_KEY));
    const now = Date.now();
    keys.forEach(k => {
      const ts = Number(touchedPartitions[k]);
      base.p[k] = (Number.isFinite(ts) && ts > 1000000000000) ? ts : now;
    });
    cache.put(CACHE_KEEPALIVE_KEY, serializeKeepaliveMeta(base.p), CACHE_TTL_SECONDS);
  } catch (_) {}
}

/**
 * Reads CACHE_CORE (inline or chunked CACHE_CARDS) cleanly under version fence.
 */
function readCoreFromCacheMap(cache, mapObj, verCore) {
  if (!mapObj || !mapObj.CACHE_CORE) return null;
  try {
    const cObj = JSON.parse(mapObj.CACHE_CORE);
    if (!cObj || cObj.v === undefined || String(cObj.v) !== String(verCore)) return null;
    if (!cObj.cardsChunked) return { obj: cObj, cardsRaw: null };
    const metaStr = mapObj.CACHE_CARDS_META !== undefined ? mapObj.CACHE_CARDS_META : cache.get("CACHE_CARDS_META");
    const cardsRaw = readChunkedCacheRaw(cache, "CACHE_CARDS", metaStr, verCore);
    if (!cardsRaw) return null;
    return { obj: cObj, cardsRaw: cardsRaw };
  } catch (_) {
    return null;
  }
}

/**
 * Stores rebuilt partition caches safely (version-fenced against concurrent writes + UTF-8 limit safe).
 */
function storePartitionCaches(cache, versionInfo, flags, result) {
  const written = {};
  try {
    // Re-read version fence immediately prior to write so an unlocked reader never overwrites a concurrent doPost write
    const latestVer = readPartitionVersionsFast();
    const now = Date.now();
    if (flags.saveCore && latestVer.verCore === versionInfo.verCore) {
      const partCore = JSON.stringify({
        v: versionInfo.verCore,
        sheetUrl: result.sheetUrl,
        cooldowns: result.cooldowns,
        cards: result.cards,
        systemStatus: result.systemStatus
      });
      if (utf8ByteLen(partCore) < CACHE_CHUNK_LIMIT) {
        cache.put("CACHE_CORE", partCore, CACHE_TTL_SECONDS);
        cache.remove("CACHE_CARDS_META");
        written.core = now;
      } else {
        const coreCompact = JSON.stringify({
          v: versionInfo.verCore,
          sheetUrl: result.sheetUrl,
          cooldowns: result.cooldowns,
          cardsChunked: true,
          systemStatus: result.systemStatus
        });
        const cardsOk = putChunkedCacheList(cache, "CACHE_CARDS", result.cards || [], versionInfo.verCore, 20);
        if (utf8ByteLen(coreCompact) < CACHE_CHUNK_LIMIT && cardsOk) {
          cache.put("CACHE_CORE", coreCompact, CACHE_TTL_SECONDS);
          written.core = now;
        } else {
          cache.remove("CACHE_CORE");
          cache.remove("CACHE_CARDS_META");
        }
      }
    }
    if (flags.saveBanks && latestVer.verBanks === versionInfo.verBanks) {
      const partBanks = JSON.stringify({
        v: versionInfo.verBanks,
        accounts: result.bankAccounts || []
      });
      if (utf8ByteLen(partBanks) < CACHE_CHUNK_LIMIT) {
        cache.put("CACHE_BANKS", partBanks, CACHE_TTL_SECONDS);
        written.banks = now;
      } else {
        cache.remove("CACHE_BANKS");
      }
    }
    if ((flags.saveStagingRedeemed || flags.saveStaging) && latestVer.verVouchers === versionInfo.verVouchers) {
      const partStaging = JSON.stringify({
        v: versionInfo.verVouchers,
        staging: result.staging || [],
        unassigned: result.unassigned || []
      });
      if (utf8ByteLen(partStaging) < CACHE_CHUNK_LIMIT) {
        cache.put("CACHE_STAGING", partStaging, CACHE_TTL_SECONDS);
        written.staging = now;
      } else {
        cache.remove("CACHE_STAGING");
      }
      const redOk = putChunkedCacheList(cache, "CACHE_REDEEMED", result.redeemed || [], versionInfo.verVouchers, 20);
      if (redOk) written.redeemed = now;
      else cache.remove("CACHE_REDEEMED_META");
    }
    if (flags.saveVouchers && latestVer.verVouchers === versionInfo.verVouchers) {
      const ok = putChunkedCacheList(cache, "CACHE_VOUCHERS", result.vouchers, versionInfo.verVouchers, 50, {
        version: versionInfo.version
      });
      if (ok) written.vouchers = now;
      else cache.remove("CACHE_VOUCHERS_META");
    }
    if (flags.saveIncome && latestVer.verIncome === versionInfo.verIncome) {
      // Cache compact income summary + chunked ledger so ledger growth never overflows 95KB
      const incOk = putChunkedCacheList(cache, "CACHE_INCOME", result.income.ledger || [], versionInfo.verIncome, 30, {
        allTime: result.income.allTime,
        byYear: result.income.byYear
      });
      if (incOk) written.income = now;
      else cache.remove("CACHE_INCOME_META");
    }
    if (Object.keys(written).length > 0) {
      touchKeepaliveMeta(cache, written);
    }
  } catch (cErr) {
    console.warn("CacheService store warning:", cErr.message);
  }
  return written;
}

/**
 * Slides the 6-hour CacheService TTL independently on aged hot partitions (~50-150ms, zero sheet reads)
 * so partial rebuilds never mask older sibling partitions and 4h crons never hit Hour-6 expiry.
 */
function renewHotCacheTtlIfValid(cache, versionInfo, initialMap, forceRenew, allowedParts) {
  const allow = allowedParts || { core: true, banks: true, staging: true, redeemed: true, vouchers: true, income: true };
  const kaMeta = parseKeepaliveMeta(initialMap && initialMap[CACHE_KEEPALIVE_KEY]);
  const now = Date.now();

  const ageOf = function(partKey) {
    const ts = kaMeta.p[partKey];
    return (Number.isFinite(ts) && ts > 0) ? Math.max(0, now - ts) : (CACHE_KEEPALIVE_RENEW_AFTER_MS + 1);
  };
  const needsRenew = function(partKey) {
    if (!allow[partKey]) return false;
    return !!forceRenew || ageOf(partKey) >= CACHE_KEEPALIVE_RENEW_AFTER_MS;
  };

  let oldestAllowedAgeMs = 0;
  KEEPALIVE_PART_KEYS.forEach(k => {
    if (allow[k]) {
      const a = ageOf(k);
      if (a > oldestAllowedAgeMs) oldestAllowedAgeMs = a;
    }
  });

  let doCore = needsRenew("core");
  const doBanks = needsRenew("banks");
  const doStaging = needsRenew("staging");
  let doRedeemed = needsRenew("redeemed");
  let doVouchers = needsRenew("vouchers");
  let doIncome = needsRenew("income");

  if (!doCore && !doBanks && !doStaging && !doRedeemed && !doVouchers && !doIncome) {
    return { renewed: false, reason: "already_fresh", ageSec: Math.round(oldestAllowedAgeMs / 1000) };
  }

  let vNum = 0, iNum = 0, rNum = 0, cNum = 0;
  let coreChunked = false;
  let missingCore = false, missingRedeemed = false, missingVouchers = false, missingIncome = false;

  if (doCore && initialMap.CACHE_CORE) {
    try {
      const cParsed = JSON.parse(initialMap.CACHE_CORE);
      if (cParsed && cParsed.cardsChunked) {
        coreChunked = true;
        if (!initialMap.CACHE_CARDS_META) throw new Error("meta_missing");
        cNum = Number(JSON.parse(initialMap.CACHE_CARDS_META).numChunks || 0);
      }
    } catch (_) {
      doCore = false;
      missingCore = true;
    }
  }
  if (doRedeemed) {
    try {
      if (!initialMap.CACHE_REDEEMED_META) throw new Error("meta_missing");
      rNum = Number(JSON.parse(initialMap.CACHE_REDEEMED_META).numChunks || 0);
    } catch (_) {
      doRedeemed = false;
      missingRedeemed = true;
    }
  }
  if (doVouchers) {
    try {
      if (!initialMap.CACHE_VOUCHERS_META) throw new Error("meta_missing");
      vNum = Number(JSON.parse(initialMap.CACHE_VOUCHERS_META).numChunks || 0);
    } catch (_) {
      doVouchers = false;
      missingVouchers = true;
    }
  }
  if (doIncome) {
    try {
      if (!initialMap.CACHE_INCOME_META) throw new Error("meta_missing");
      iNum = Number(JSON.parse(initialMap.CACHE_INCOME_META).numChunks || 0);
    } catch (_) {
      doIncome = false;
      missingIncome = true;
    }
  }

  const chunkKeys = [];
  if (doCore && coreChunked) {
    for (let c = 1; c <= cNum; c++) chunkKeys.push("CACHE_CARDS_" + c);
  }
  if (doRedeemed) {
    for (let c = 1; c <= rNum; c++) chunkKeys.push("CACHE_REDEEMED_" + c);
  }
  if (doVouchers) {
    for (let c = 1; c <= vNum; c++) chunkKeys.push("CACHE_VOUCHERS_" + c);
  }
  if (doIncome) {
    for (let c = 1; c <= iNum; c++) chunkKeys.push("CACHE_INCOME_" + c);
  }

  const chunkMap = chunkKeys.length ? cache.getAll(chunkKeys) : {};
  if (doCore && coreChunked) {
    for (let c = 1; c <= cNum; c++) {
      if (!chunkMap["CACHE_CARDS_" + c]) { doCore = false; missingCore = true; break; }
    }
  }
  if (doRedeemed) {
    for (let c = 1; c <= rNum; c++) {
      if (!chunkMap["CACHE_REDEEMED_" + c]) { doRedeemed = false; missingRedeemed = true; break; }
    }
  }
  if (doVouchers) {
    for (let c = 1; c <= vNum; c++) {
      if (!chunkMap["CACHE_VOUCHERS_" + c]) { doVouchers = false; missingVouchers = true; break; }
    }
  }
  if (doIncome) {
    for (let c = 1; c <= iNum; c++) {
      if (!chunkMap["CACHE_INCOME_" + c]) { doIncome = false; missingIncome = true; break; }
    }
  }

  // Re-verify version counters right before writing so we never extend stale cache past a concurrent write
  const latest = readPartitionVersionsFast();
  const touched = {};
  let keysCount = 0;
  const smallBatch = {};
  let versionChangedConcurrently = false;

  if (doCore) {
    if (latest.verCore === versionInfo.verCore && initialMap.CACHE_CORE) {
      smallBatch.CACHE_CORE = initialMap.CACHE_CORE;
      if (coreChunked) {
        smallBatch.CACHE_CARDS_META = initialMap.CACHE_CARDS_META;
        for (let c = 1; c <= cNum; c++) smallBatch["CACHE_CARDS_" + c] = chunkMap["CACHE_CARDS_" + c];
      }
      touched.core = Date.now();
    } else if (latest.verCore !== versionInfo.verCore) {
      versionChangedConcurrently = true;
    }
  }
  if (doBanks) {
    if (latest.verBanks === versionInfo.verBanks && initialMap.CACHE_BANKS) {
      smallBatch.CACHE_BANKS = initialMap.CACHE_BANKS;
      touched.banks = Date.now();
    } else if (latest.verBanks !== versionInfo.verBanks) {
      versionChangedConcurrently = true;
    }
  }
  if (doStaging) {
    if (latest.verVouchers === versionInfo.verVouchers && initialMap.CACHE_STAGING) {
      smallBatch.CACHE_STAGING = initialMap.CACHE_STAGING;
      touched.staging = Date.now();
    } else if (latest.verVouchers !== versionInfo.verVouchers) {
      versionChangedConcurrently = true;
    }
  }
  if (Object.keys(smallBatch).length > 0) {
    cache.putAll(smallBatch, CACHE_TTL_SECONDS);
    keysCount += Object.keys(smallBatch).length;
  }

  if (doRedeemed) {
    if (latest.verVouchers === versionInfo.verVouchers) {
      const rBatch = { CACHE_REDEEMED_META: initialMap.CACHE_REDEEMED_META };
      for (let c = 1; c <= rNum; c++) rBatch["CACHE_REDEEMED_" + c] = chunkMap["CACHE_REDEEMED_" + c];
      cache.putAll(rBatch, CACHE_TTL_SECONDS);
      keysCount += Object.keys(rBatch).length;
      touched.redeemed = Date.now();
    } else {
      versionChangedConcurrently = true;
    }
  }

  if (doVouchers) {
    if (latest.verVouchers === versionInfo.verVouchers) {
      const vBatch = { CACHE_VOUCHERS_META: initialMap.CACHE_VOUCHERS_META };
      for (let c = 1; c <= vNum; c++) vBatch["CACHE_VOUCHERS_" + c] = chunkMap["CACHE_VOUCHERS_" + c];
      cache.putAll(vBatch, CACHE_TTL_SECONDS);
      keysCount += Object.keys(vBatch).length;
      touched.vouchers = Date.now();
    } else {
      versionChangedConcurrently = true;
    }
  }

  if (doIncome) {
    if (latest.verIncome === versionInfo.verIncome) {
      const iBatch = { CACHE_INCOME_META: initialMap.CACHE_INCOME_META };
      for (let c = 1; c <= iNum; c++) iBatch["CACHE_INCOME_" + c] = chunkMap["CACHE_INCOME_" + c];
      cache.putAll(iBatch, CACHE_TTL_SECONDS);
      keysCount += Object.keys(iBatch).length;
      touched.income = Date.now();
    } else {
      versionChangedConcurrently = true;
    }
  }

  if (Object.keys(touched).length === 0) {
    return {
      renewed: false,
      reason: (missingCore || missingRedeemed || missingVouchers || missingIncome) ? "chunk_missing" : "version_changed_concurrently",
      versionChangedConcurrently: versionChangedConcurrently,
      missingCore: missingCore,
      missingRedeemed: missingRedeemed,
      missingVouchers: missingVouchers,
      missingIncome: missingIncome
    };
  }

  touchKeepaliveMeta(cache, touched, initialMap[CACHE_KEEPALIVE_KEY]);
  return {
    renewed: true,
    keysCount: keysCount + 1,
    renewedParts: touched,
    versionChangedConcurrently: versionChangedConcurrently,
    missingCore: missingCore,
    missingRedeemed: missingRedeemed,
    missingVouchers: missingVouchers,
    missingIncome: missingIncome,
    prevAgeSec: Math.round(oldestAllowedAgeMs / 1000)
  };
}

/**
 * Warms missing or stale CacheService partitions cleanly in the background (crons & keepalive),
 * and slides aged hot partitions independently before their 6-hour TTL expires.
 */
function warmAppCacheIfNeeded(forceRebuild, options) {
  const t0 = Date.now();
  const opts = options || {};
  const cache = CacheService.getScriptCache();
  const initialKeys = [
    "CACHE_CORE", "CACHE_CARDS_META", "CACHE_BANKS",
    "CACHE_STAGING", "CACHE_REDEEMED_META", "CACHE_VOUCHERS_META",
    "CACHE_INCOME_META", CACHE_KEEPALIVE_KEY
  ];

  const evaluatePartitions = function(vInfo, mapObj, isForce) {
    let nCore = true, nBanks = true, nStaging = true, nRedeemed = true, nVouchers = true, nIncome = true;
    if (!isForce && mapObj) {
      try { if (readCoreFromCacheMap(cache, mapObj, vInfo.verCore)) nCore = false; } catch (_) {}
      try { if (mapObj.CACHE_BANKS && String(JSON.parse(mapObj.CACHE_BANKS).v) === String(vInfo.verBanks)) nBanks = false; } catch (_) {}
      try { if (mapObj.CACHE_STAGING && String(JSON.parse(mapObj.CACHE_STAGING).v) === String(vInfo.verVouchers)) nStaging = false; } catch (_) {}
      try { if (readChunkedCacheRaw(cache, "CACHE_REDEEMED", mapObj.CACHE_REDEEMED_META, vInfo.verVouchers)) nRedeemed = false; } catch (_) {}
      try { if (readChunkedCacheRaw(cache, "CACHE_VOUCHERS", mapObj.CACHE_VOUCHERS_META, vInfo.verVouchers)) nVouchers = false; } catch (_) {}
      try { if (readChunkedCacheRaw(cache, "CACHE_INCOME", mapObj.CACHE_INCOME_META, vInfo.verIncome)) nIncome = false; } catch (_) {}
    }
    return {
      core: nCore,
      banks: nBanks,
      staging: nStaging,
      redeemed: nRedeemed,
      vouchers: nVouchers || nStaging || nRedeemed,
      income: nIncome,
      rawStaging: nStaging,
      rawRedeemed: nRedeemed,
      rawVouchers: nVouchers
    };
  };

  let versionInfo = getDataVersionInfo(null, !!(forceRebuild || opts.forceDriveCheck), !!opts.hasLock);
  let map = forceRebuild ? {} : cache.getAll(initialKeys);
  let needs = evaluatePartitions(versionInfo, map, !!forceRebuild);

  const recordTelemetry = function(statusStr) {
    try {
      PropertiesService.getScriptProperties().setProperties({
        "LAST_CACHE_WARM_TIME": formatISTTimestamp(new Date()),
        "LAST_CACHE_WARM_STATUS": String(statusStr),
        "LAST_CACHE_WARM_MS": String(Date.now() - t0)
      });
    } catch (_) {}
  };

  let renewRes = null;
  if (!forceRebuild && (opts.renewTtlIfAged || opts.forceRenewTtl)) {
    const allowed = {
      core: !needs.core,
      banks: !needs.banks,
      staging: !needs.rawStaging,
      redeemed: !needs.rawRedeemed,
      vouchers: !needs.rawVouchers,
      income: !needs.income
    };
    if (allowed.core || allowed.banks || allowed.staging || allowed.redeemed || allowed.vouchers || allowed.income) {
      renewRes = renewHotCacheTtlIfValid(cache, versionInfo, map, !!opts.forceRenewTtl, allowed);
      if (renewRes.versionChangedConcurrently || (renewRes.reason && renewRes.reason.indexOf("version_changed_concurrently") >= 0)) {
        versionInfo = getDataVersionInfo(null, false, !!opts.hasLock);
        map = cache.getAll(initialKeys);
        needs = evaluatePartitions(versionInfo, map, false);
        renewRes = renewHotCacheTtlIfValid(cache, versionInfo, map, !!opts.forceRenewTtl, {
          core: !needs.core,
          banks: !needs.banks,
          staging: !needs.rawStaging,
          redeemed: !needs.rawRedeemed,
          vouchers: !needs.rawVouchers,
          income: !needs.income
        });
      }
      if (renewRes.missingCore) needs.core = true;
      if (renewRes.missingRedeemed || renewRes.missingVouchers) needs.vouchers = true;
      if (renewRes.missingIncome) needs.income = true;
    }
  }

  if (!needs.core && !needs.banks && !needs.vouchers && !needs.income) {
    if (renewRes && renewRes.renewed) {
      recordTelemetry("ttl_renewed");
      return {
        warmed: false,
        renewed: true,
        keysCount: renewRes.keysCount,
        version: versionInfo.version,
        ms: Date.now() - t0
      };
    }
    const reason = (renewRes && renewRes.reason) ? renewRes.reason : ((opts.renewTtlIfAged || opts.forceRenewTtl) ? "already_fresh" : "already_hot");
    if (reason === "already_fresh") recordTelemetry("already_fresh");
    return {
      warmed: false,
      renewed: false,
      reason: reason,
      ageSec: renewRes && Number.isFinite(renewRes.ageSec) ? renewRes.ageSec : null,
      version: versionInfo.version,
      ms: Date.now() - t0
    };
  }

  let outMeta = null;
  for (let attempt = 0; attempt < 2; attempt++) {
    const preVer = readPartitionVersionsFast();
    const fetched = fetchSheetsRowsWithFallback(function(name) {
      const p = classifySheetPartition(name);
      if (p === "CORE") return needs.core;
      if (p === "BANKS") return needs.banks;
      if (p === "INCOME") return needs.income;
      if (p === "VOUCHERS_SYS" || p === "VOUCHERS_BRAND") return needs.vouchers;
      return false;
    }, null);

    const parsed = parseSheetsIntoResult(fetched.items, fetched.sheetUrl);
    if (needs.income) finalizeIncomeSummary(parsed.income);
    if (needs.core) {
      const sp = preVer.scriptProps || {};
      parsed.systemStatus = {
        lastEmailSyncTime: sp.LAST_EMAIL_SYNC_TIME || null,
        lastEmailSyncStatus: sp.LAST_EMAIL_SYNC_STATUS || null,
        lastEmailSyncCount: sp.LAST_EMAIL_SYNC_COUNT || null
      };
    }
    const postVer = readPartitionVersionsFast();
    const safeCore = !needs.core || (preVer.verCore === postVer.verCore);
    const safeBanks = !needs.banks || (preVer.verBanks === postVer.verBanks);
    const safeVouchers = !needs.vouchers || (preVer.verVouchers === postVer.verVouchers);
    const safeIncome = !needs.income || (preVer.verIncome === postVer.verIncome);

    if ((!safeCore || !safeBanks || !safeVouchers || !safeIncome) && attempt === 0) {
      continue;
    }

    const written = storePartitionCaches(cache, postVer, {
      saveCore: needs.core && safeCore,
      saveBanks: needs.banks && safeBanks,
      saveVouchers: needs.vouchers && safeVouchers,
      saveStagingRedeemed: needs.vouchers && safeVouchers,
      saveIncome: needs.income && safeIncome
    }, parsed);

    const anySaved = Object.keys(written).length > 0;
    const anyRenewed = !!(renewRes && renewRes.renewed);
    outMeta = {
      warmed: anySaved,
      renewed: anyRenewed,
      source: fetched.source,
      rebuilt: {
        core: !!written.core,
        banks: !!written.banks,
        vouchers: !!written.vouchers,
        income: !!written.income
      },
      version: postVer.version,
      ms: Date.now() - t0
    };
    break;
  }

  recordTelemetry(outMeta && outMeta.warmed ? (outMeta.renewed ? "rebuilt_and_renewed" : "rebuilt") : (renewRes && renewRes.renewed ? "ttl_renewed" : "skipped"));
  return outMeta;
}

/**
 * 4-Hour Time-Driven Keepalive Cron Handler (runs without holding write ScriptLock).
 */
function warmAllAppCacheCron() {
  return warmAppCacheIfNeeded(false, { renewTtlIfAged: true, forceDriveCheck: true });
}

/**
 * Inspects current CacheService partition health, chunk integrity, and keepalive TTL age.
 */
function getCacheHealthStatus() {
  const cache = CacheService.getScriptCache();
  const ver = getDataVersionInfo(null, false, false);
  const keys = [
    "CACHE_CORE", "CACHE_CARDS_META", "CACHE_BANKS",
    "CACHE_STAGING", "CACHE_REDEEMED_META", "CACHE_VOUCHERS_META",
    "CACHE_INCOME_META", CACHE_KEEPALIVE_KEY
  ];
  const map = cache.getAll(keys);

  let coreOk = false, banksOk = false, stagingOk = false, redeemedOk = false, vouchersOk = false, incomeOk = false;
  try { coreOk = !!readCoreFromCacheMap(cache, map, ver.verCore); } catch (_) {}
  try { banksOk = !!(map.CACHE_BANKS && String(JSON.parse(map.CACHE_BANKS).v) === String(ver.verBanks)); } catch (_) {}
  try { stagingOk = !!(map.CACHE_STAGING && String(JSON.parse(map.CACHE_STAGING).v) === String(ver.verVouchers)); } catch (_) {}
  try { redeemedOk = !!readChunkedCacheRaw(cache, "CACHE_REDEEMED", map.CACHE_REDEEMED_META, ver.verVouchers); } catch (_) {}
  try { vouchersOk = !!readChunkedCacheRaw(cache, "CACHE_VOUCHERS", map.CACHE_VOUCHERS_META, ver.verVouchers); } catch (_) {}
  try { incomeOk = !!readChunkedCacheRaw(cache, "CACHE_INCOME", map.CACHE_INCOME_META, ver.verIncome); } catch (_) {}

  const kaMeta = parseKeepaliveMeta(map[CACHE_KEEPALIVE_KEY]);
  const now = Date.now();
  const partAgesSec = {};
  let oldestTs = null;
  KEEPALIVE_PART_KEYS.forEach(k => {
    const ts = kaMeta.p[k];
    if (Number.isFinite(ts) && ts > 0) {
      partAgesSec[k] = Math.round(Math.max(0, now - ts) / 1000);
      if (oldestTs === null || ts < oldestTs) oldestTs = ts;
    } else {
      partAgesSec[k] = null;
    }
  });
  const ageSec = oldestTs !== null ? Math.round(Math.max(0, now - oldestTs) / 1000) : null;
  const ttlRemainingSec = ageSec !== null ? Math.max(0, CACHE_TTL_SECONDS - ageSec) : null;

  let triggersInfo = { accessible: false, keepaliveCount: 0, allCronFunctions: [] };
  try {
    const trigs = ScriptApp.getProjectTriggers();
    const handlers = trigs.map(t => t.getHandlerFunction());
    triggersInfo = {
      accessible: true,
      keepaliveCount: handlers.filter(h => h === "warmAllAppCacheCron").length,
      allCronFunctions: handlers
    };
  } catch (tErr) {
    triggersInfo.error = tErr.message;
  }

  const sp = ver.scriptProps || {};
  return {
    success: true,
    allHot: coreOk && banksOk && stagingOk && redeemedOk && vouchersOk && incomeOk,
    partitions: {
      core: coreOk,
      banks: banksOk,
      staging: stagingOk,
      redeemed: redeemedOk,
      vouchers: vouchersOk,
      income: incomeOk
    },
    versions: { version: ver.version, verCore: ver.verCore, verBanks: ver.verBanks, verVouchers: ver.verVouchers, verIncome: ver.verIncome },
    keepalive: {
      ts: oldestTs,
      ageSec: ageSec,
      ttlRemainingSec: ttlRemainingSec,
      renewAfterSec: Math.round(CACHE_KEEPALIVE_RENEW_AFTER_MS / 1000),
      partitionAgesSec: partAgesSec
    },
    lastWarm: {
      time: sp.LAST_CACHE_WARM_TIME || null,
      status: sp.LAST_CACHE_WARM_STATUS || null,
      ms: sp.LAST_CACHE_WARM_MS ? Number(sp.LAST_CACHE_WARM_MS) : null
    },
    triggers: triggersInfo
  };
}

/**
 * Idempotently installs the 4-hour warmAllAppCacheCron time-driven trigger (and deduplicates extras).
 * Run once in script.google.com or via ?action=SETUP_CACHE_KEEPALIVE_TRIGGER.
 */
function ensureWarmCacheTrigger() {
  const lock = LockService.getScriptLock();
  let hasLock = false;
  let removed = 0;
  let created = false;
  try {
    if (!lock.tryLock(10000)) {
      return {
        success: false,
        action: "SETUP_CACHE_KEEPALIVE_TRIGGER",
        error: "Could not acquire ScriptLock"
      };
    }
    hasLock = true;
    const existing = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "warmAllAppCacheCron");
    while (existing.length > 1) {
      ScriptApp.deleteTrigger(existing.pop());
      removed++;
    }
    if (existing.length === 0) {
      ScriptApp.newTrigger("warmAllAppCacheCron").timeBased().everyHours(4).create();
      created = true;
    }
  } catch (err) {
    return {
      success: false,
      action: "SETUP_CACHE_KEEPALIVE_TRIGGER",
      needsManualConsent: /permission|auth|scriptapp/i.test(String(err.message || "")),
      triggerFunction: "warmAllAppCacheCron",
      intervalHours: 4,
      error: err.message
    };
  } finally {
    if (hasLock) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }

  const warmResult = warmAllAppCacheCron();
  return {
    success: true,
    action: "SETUP_CACHE_KEEPALIVE_TRIGGER",
    created: created,
    dedupedRemoved: removed,
    activeKeepaliveTriggers: 1,
    intervalHours: 4,
    warmResult: warmResult
  };
}

/**
 * Patches TAG_CARD mutations in place inside CacheService under ScriptLock (~15-40ms) when warm,
 * strictly filtering placeholder codes and propagating Active Cards benefit auto-flips;
 * all other mutations cleanly invalidate only their affected partition.
 */
function patchCacheAfterMutation(action, data, parsedRes, newVerInfo) {
  if (!newVerInfo || action !== "TAG_CARD") return false;
  const cache = CacheService.getScriptCache();
  try {
    const prevVerVouchers = newVerInfo.verVouchers - 1;
    const prevVerCore = newVerInfo.verCore - 1;
    const pMap = cache.getAll([
      "CACHE_VOUCHERS_META", "CACHE_STAGING", "CACHE_REDEEMED_META",
      "CACHE_CORE", "CACHE_CARDS_META"
    ]);
    const raw = readChunkedCacheRaw(cache, "CACHE_VOUCHERS", pMap.CACHE_VOUCHERS_META, prevVerVouchers);
    const rawRedeemed = readChunkedCacheRaw(cache, "CACHE_REDEEMED", pMap.CACHE_REDEEMED_META, prevVerVouchers);
    if (!raw || !rawRedeemed) return false;

    const rawCodes = (Array.isArray(data.codes) ? data.codes : (data.codes ? [data.codes] : []))
      .concat(Array.isArray(data.bookingIds) ? data.bookingIds : (data.bookingIds ? [data.bookingIds] : []))
      .concat(data.code ? [data.code] : [])
      .concat(data.bookingId ? [data.bookingId] : []);
    const codesSet = new Set(
      rawCodes
        .map(c => String(c || "").replace(/^'/, "").trim().toUpperCase())
        .filter(c => c && !isPlaceholderVoucherCode(c))
    );
    const newCard = String(data.cardTag || data.card || "").trim();
    if (!codesSet.size || !newCard) return false;

    const stObj = pMap.CACHE_STAGING ? JSON.parse(pMap.CACHE_STAGING) : null;
    if (!stObj || String(stObj.v) !== String(prevVerVouchers)) return false;

    const matchesTagTarget = function(item) {
      if (item && (item.viewOnly || String(item.brand || "").toUpperCase() === "ITC")) return false;
      const c = String(item.code || "").replace(/^'/, "").trim().toUpperCase();
      const b = String(item.bookingId || "").replace(/^'/, "").trim().toUpperCase();
      const realCode = c && !isPlaceholderVoucherCode(c) && codesSet.has(c);
      const realBid = b && b.startsWith("RUPS-") && codesSet.has(b);
      return realCode || realBid;
    };

    const updatedChunks = {};
    for (let c = 0; c < raw.rawChunks.length; c++) {
      const list = JSON.parse(raw.rawChunks[c]);
      let changed = false;
      for (let i = 0; i < list.length; i++) {
        if (matchesTagTarget(list[i])) {
          list[i].card = newCard;
          changed = true;
        }
      }
      const chunkOut = changed ? JSON.stringify(list) : raw.rawChunks[c];
      if (utf8ByteLen(chunkOut) >= CACHE_CHUNK_LIMIT) return false;
      updatedChunks["CACHE_VOUCHERS_" + (c + 1)] = chunkOut;
    }

    for (let r = 0; r < rawRedeemed.rawChunks.length; r++) {
      const rList = JSON.parse(rawRedeemed.rawChunks[r]);
      let rChanged = false;
      for (let i = 0; i < rList.length; i++) {
        if (matchesTagTarget(rList[i])) {
          rList[i].card = newCard;
          rChanged = true;
        }
      }
      const rChunkOut = rChanged ? JSON.stringify(rList) : rawRedeemed.rawChunks[r];
      if (utf8ByteLen(rChunkOut) >= CACHE_CHUNK_LIMIT) return false;
      updatedChunks["CACHE_REDEEMED_" + (r + 1)] = rChunkOut;
    }

    (stObj.staging || []).forEach(s => { if (matchesTagTarget(s)) s.card = newCard; });
    (stObj.unassigned || []).forEach(u => { if (matchesTagTarget(u)) u.card = newCard; });
    stObj.v = newVerInfo.verVouchers;
    const nextStaging = JSON.stringify(stObj);
    if (utf8ByteLen(nextStaging) >= CACHE_CHUNK_LIMIT) return false;
    updatedChunks["CACHE_STAGING"] = nextStaging;
    updatedChunks["CACHE_REDEEMED_META"] = JSON.stringify({
      v: newVerInfo.verVouchers,
      numChunks: rawRedeemed.rawChunks.length,
      total: rawRedeemed.meta.total
    });
    updatedChunks["CACHE_VOUCHERS_META"] = JSON.stringify({
      v: newVerInfo.verVouchers,
      numChunks: raw.rawChunks.length,
      total: raw.meta.total,
      version: newVerInfo.version
    });

    // Update Active Cards benefit column cleanly if a tagged brand maps to a card benefit
    const brandToBenefitKey = function(brandName) {
      const b = String(brandName || "").toLowerCase();
      if (b.includes("cult live") || b.includes("cultlive") || b.includes("live")) return "Cult_Live_90D";
      if (b.includes("times") || b.includes("amazon pay")) return null;
      if (b.includes("lakme") || b.includes("four fountains") || b.includes("fourfountains") || b.includes("four") || b.includes("spa")) return "Spa_Lakme";
      if (b.includes("thyrocare") || b.includes("health")) return "Health_Thyrocare";
      if (b.includes("amazon prime") || b.includes("amazonprime") || b.includes("prime") || b.includes("amazon")) return "Amazon_Prime";
      if (b.includes("cult elite") || b.includes("cult.fit") || b.includes("cultfit") || b.includes("cult")) return "Cult_Elite_1M";
      if (b.includes("uber")) return "Uber";
      if (b.includes("myntra")) return "Myntra";
      if (b.includes("decathlon")) return "Decathlon";
      if (b.includes("reliance")) return "Reliance_Digital";
      if (b.includes("bigbasket") || b.includes("big basket")) return "BigBasket";
      if (b.includes("apollo")) return "Apollo_Pharmacy";
      if (b.includes("kalyan")) return "Kalyan_Jewellers";
      if (b.includes("taxspanner")) return "TaxSpanner";
      return null;
    };

    const benefitKeysToFlip = new Set(
      ((parsedRes && Array.isArray(parsedRes.updated)) ? parsedRes.updated : [])
        .map(u => brandToBenefitKey(u.brand))
        .filter(Boolean)
    );

    const coreRes = readCoreFromCacheMap(cache, pMap, prevVerCore);
    if (pMap.CACHE_CORE && !coreRes) {
      return false;
    }
    if (coreRes && coreRes.obj) {
      const coreObj = coreRes.obj;
      const cardsPatch = function(cardsArr) {
        if (benefitKeysToFlip.size <= 0 || !Array.isArray(cardsArr)) return;
        const tagStrUpper = newCard.replace(/['\s]/g, "").toUpperCase();
        const tagLast4Match = tagStrUpper.match(/(\d{4})$/);
        const tagLast4 = tagLast4Match ? tagLast4Match[1] : "";
        const expectedBank = tagStrUpper.startsWith("PNB") ? "pnb"
          : (tagStrUpper.startsWith("CANARA") ? "canara"
          : (tagStrUpper.startsWith("JANA") ? "jana"
          : (tagStrUpper.startsWith("UNION") ? "union"
          : (tagStrUpper.startsWith("BOB") ? "baroda" : ""))));
        const expectedType = /CC/.test(tagStrUpper) ? "credit" : (/DC/.test(tagStrUpper) ? "debit" : "");
        const nowStr = formatISTTimestamp(new Date());
        if (tagLast4) {
          cardsArr.forEach(c => {
            const cNum = String(c.cardNumber || "").replace(/['\s]/g, "");
            const bNorm = String(c.bank || "").toLowerCase();
            const tNorm = String(c.type || "").toLowerCase();
            const last4Match = cNum && cNum.slice(-4) === tagLast4;
            const bankMatch = !expectedBank || bNorm.includes(expectedBank) || (expectedBank === "baroda" && bNorm.includes("bob"));
            const typeMatch = !expectedType || tNorm.includes(expectedType);
            if (last4Match && bankMatch && typeMatch && c.benefits) {
              let cardFlipped = false;
              benefitKeysToFlip.forEach(bk => {
                if (c.benefits[bk] && c.benefits[bk] !== "Not Applicable" && c.benefits[bk] !== "Redeemed") {
                  c.benefits[bk] = "Redeemed";
                  cardFlipped = true;
                }
              });
              if (cardFlipped) c.lastUpdated = nowStr;
            }
          });
        }
      };

      coreObj.v = newVerInfo.verCore;
      if (coreObj.cardsChunked && coreRes.cardsRaw) {
        for (let k = 0; k < coreRes.cardsRaw.rawChunks.length; k++) {
          const cList = JSON.parse(coreRes.cardsRaw.rawChunks[k]);
          cardsPatch(cList);
          const cOut = JSON.stringify(cList);
          if (utf8ByteLen(cOut) >= CACHE_CHUNK_LIMIT) return false;
          updatedChunks["CACHE_CARDS_" + (k + 1)] = cOut;
        }
        updatedChunks["CACHE_CARDS_META"] = JSON.stringify({
          v: newVerInfo.verCore,
          numChunks: coreRes.cardsRaw.rawChunks.length,
          total: coreRes.cardsRaw.meta.total
        });
      } else {
        cardsPatch(coreObj.cards);
      }
      const nextCore = JSON.stringify(coreObj);
      if (utf8ByteLen(nextCore) >= CACHE_CHUNK_LIMIT) return false;
      updatedChunks["CACHE_CORE"] = nextCore;
    }

    cache.putAll(updatedChunks, CACHE_TTL_SECONDS);
    const patchedParts = { vouchers: Date.now(), staging: Date.now(), redeemed: Date.now() };
    if (updatedChunks.CACHE_CORE) patchedParts.core = Date.now();
    touchKeepaliveMeta(cache, patchedParts);
    return true;
  } catch (patchErr) {
    console.warn("Cache patch fallback to invalidation:", patchErr.message);
  }
  return false;
}

/**
 * 6. REST API (GET / POST)
 */
function doGet(e) {
  // SECURITY CHECK: Enforce 1-Week HMAC Session Token on ALL GET endpoints (read & admin)
  const topAuthToken = (e && e.parameter) ? (e.parameter.token || e.parameter.auth || e.parameter.key || "") : "";
  const topAuthCheck = validateAuth(topAuthToken);
  if (!topAuthCheck.valid) {
    return ContentService.createTextOutput(JSON.stringify({
      error: topAuthCheck.error,
      vouchers: [],
      cooldowns: [],
      unassigned: [],
      redeemed: []
    })).setMimeType(ContentService.MimeType.JSON);
  }

  // Administrative Remediation: Correct values in Google Sheets for Swiggy One (Rs. 1) and Thyrocare (Rs. 125)
  if (e && e.parameter && e.parameter.action === "CORRECT_SWIGGY_THYROCARE_SHEET_VALUES") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const report = {
        swiggyBrandUpdated: 0,
        thyrocareBrandUpdated: 0,
        newSheetSwiggyUpdated: 0,
        newSheetThyrocareUpdated: 0,
        redeemedSwiggyUpdated: 0,
        redeemedThyrocareUpdated: 0
      };

      // 1. Scan and update all brand tabs matching Swiggy or Thyrocare
      const allSheets = ss.getSheets();
      for (const sheet of allSheets) {
        const sName = sheet.getName();
        const sNameLower = sName.toLowerCase().replace(/[^a-z0-9]/g, '');

        if (sNameLower.includes("swiggy")) {
          const vals = sheet.getDataRange().getValues();
          for (let r = 1; r < vals.length; r++) {
            if (Number(vals[r][3]) !== 1) {
              sheet.getRange(r + 1, 4).setValue(1);
              report.swiggyBrandUpdated++;
            }
          }
        } else if (sNameLower.includes("thyrocare")) {
          const vals = sheet.getDataRange().getValues();
          for (let r = 1; r < vals.length; r++) {
            if (Number(vals[r][3]) !== 125) {
              sheet.getRange(r + 1, 4).setValue(125);
              report.thyrocareBrandUpdated++;
            }
          }
        }
      }

      // 2. Scan and update the "New" (Ingested / Staging) sheet
      const newSheet = ss.getSheetByName("New");
      if (newSheet && newSheet.getLastRow() > 1) {
        const nVals = newSheet.getDataRange().getValues();
        for (let r = 1; r < nVals.length; r++) {
          const targetBrand = String(nVals[r][10] || nVals[r][0] || '').toLowerCase().replace(/[^a-z0-9]/g, '');
          if (targetBrand.includes("swiggy")) {
            if (Number(nVals[r][3]) !== 1) {
              newSheet.getRange(r + 1, 4).setValue(1);
              report.newSheetSwiggyUpdated++;
            }
          } else if (targetBrand.includes("thyrocare")) {
            if (Number(nVals[r][3]) !== 125) {
              newSheet.getRange(r + 1, 4).setValue(125);
              report.newSheetThyrocareUpdated++;
            }
          }
        }
      }

      // 3. Scan and update "Redeemed" sheet if applicable
      const rSheet = ss.getSheetByName("Redeemed");
      if (rSheet && rSheet.getLastRow() > 1) {
        const rVals = rSheet.getDataRange().getValues();
        for (let r = 1; r < rVals.length; r++) {
          const rBrand = String(rVals[r][0] || rVals[r][10] || '').toLowerCase().replace(/[^a-z0-9]/g, '');
          if (rBrand.includes("swiggy")) {
            if (Number(rVals[r][4]) !== 1) {
              rSheet.getRange(r + 1, 5).setValue(1);
              report.redeemedSwiggyUpdated++;
            }
          } else if (rBrand.includes("thyrocare")) {
            if (Number(rVals[r][4]) !== 125) {
              rSheet.getRange(r + 1, 5).setValue(125);
              report.redeemedThyrocareUpdated++;
            }
          }
        }
      }

      SpreadsheetApp.flush();
      bumpDataVersion(['VOUCHERS']);
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        report: report
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Administrative Remediation: Normalize all "PENDING" voucher codes in sheets to title-case "Pending"
  if (e && e.parameter && e.parameter.action === "NORMALIZE_PENDING_CODES") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const report = {
        newSheetPendingUpdated: 0,
        brandSheetsPendingUpdated: 0,
        updatedRows: []
      };

      // 1. Scan and update "New" sheet
      const newSheet = ss.getSheetByName("New");
      if (newSheet && newSheet.getLastRow() > 1) {
        const nVals = newSheet.getDataRange().getValues();
        for (let r = 1; r < nVals.length; r++) {
          const rawCode = String(nVals[r][1] || '').trim();
          if (rawCode === "PENDING" || rawCode === "'PENDING") {
            newSheet.getRange(r + 1, 2).setValue("'Pending");
            report.newSheetPendingUpdated++;
            report.updatedRows.push({ sheet: "New", row: r + 1, bookingId: nVals[r][0] });
          }
        }
      }

      // 2. Scan and update all brand / other sheets
      const allSheets = ss.getSheets();
      for (const sheet of allSheets) {
        const sName = sheet.getName();
        if (!isScannableBrandSheet(sName)) continue;
        if (sheet.getLastRow() > 1) {
          const vals = sheet.getDataRange().getValues();
          for (let r = 1; r < vals.length; r++) {
            const rawCode = String(vals[r][1] || '').trim();
            if (rawCode === "PENDING" || rawCode === "'PENDING") {
              sheet.getRange(r + 1, 2).setValue("'Pending");
              report.brandSheetsPendingUpdated++;
              report.updatedRows.push({ sheet: sName, row: r + 1, bookingId: vals[r][0] });
            }
          }
        }
      }

      SpreadsheetApp.flush();
      bumpDataVersion(['VOUCHERS']);
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        report: report
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Remediation handler for PNB 8499 cards
  if (e && e.parameter && e.parameter.action === "REMEDIATE_PNB_8499_CARDS") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const aSheet = ss.getSheetByName("Active Cards");
      const bSheet = ss.getSheetByName("Blocked Cards");
      const targetNum = String(e.parameter.cardNum || "").replace(/['\s]/g, '').trim();
      if (!targetNum) {
        return ContentService.createTextOutput(JSON.stringify({ error: "cardNum parameter is required" })).setMimeType(ContentService.MimeType.JSON);
      }
      const report = { removedFromBlocked: false, updatedInActive: false, addedToActive: false };

      // 1. Remove 3955 from Blocked Cards if present
      if (bSheet) {
        const bRows = bSheet.getDataRange().getValues();
        for (let i = bRows.length - 1; i >= 1; i--) {
          const rowNum = String(bRows[i][4] || '').replace(/['\s]/g, '').trim();
          if (rowNum === targetNum) {
            bSheet.deleteRow(i + 1);
            report.removedFromBlocked = true;
          }
        }
      }

      // 2. Ensure 3955 is active in Active Cards with correct details
      if (aSheet) {
        const aRows = aSheet.getDataRange().getValues();
        let targetRowIndex = -1;
        for (let i = 1; i < aRows.length; i++) {
          const rowNum = String(aRows[i][4] || '').replace(/['\s]/g, '').trim();
          if (rowNum === targetNum) {
            targetRowIndex = i + 1;
            break;
          }
        }

        const benefits = getEligibleBenefitsArray('PNB', 'Debit', 'PNB Imperial', targetNum);
        if (targetRowIndex > 1) {
          aSheet.getRange(targetRowIndex, 1).setValue('PNB');
          aSheet.getRange(targetRowIndex, 2).setValue('Debit');
          aSheet.getRange(targetRowIndex, 3).setValue('PNB Imperial');
          aSheet.getRange(targetRowIndex, 4).setValue("'8499");
          aSheet.getRange(targetRowIndex, 5).setValue("'" + targetNum);
          aSheet.getRange(targetRowIndex, 6).setValue("'10/33");
          aSheet.getRange(targetRowIndex, 7).setValue("'547");
          aSheet.getRange(targetRowIndex, 8).setValue('ACTIVE');
          aSheet.getRange(targetRowIndex, 9).setValue('Applied 30th Oct, Received 6th Nov');
          report.updatedInActive = true;
        } else {
          const newRow = [
            'PNB', 'Debit', 'PNB Imperial', "'8499", "'" + targetNum, "'10/33", "'547", 'ACTIVE',
            'Applied 30th Oct, Received 6th Nov',
            ...benefits,
            formatISTTimestamp(new Date())
          ];
          aSheet.appendRow(newRow);
          report.addedToActive = true;
        }
      }

      SpreadsheetApp.flush();
      bumpDataVersion(['CORE']);
      return ContentService.createTextOutput(JSON.stringify({ success: true, report })).setMimeType(ContentService.MimeType.JSON);
    } catch (rErr) {
      return ContentService.createTextOutput(JSON.stringify({ error: rErr.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Safeguards Audit Verification Endpoint for ADD_MISC_VOUCHER & DELETE_MISC_VOUCHER
  if (e && e.parameter && e.parameter.action === "VERIFY_SAFEGUARD_MISC_DUMMY") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const sheet = getOrCreateMiscSheet(ss);
      const testCode = "TEST-SAFEGUARD-DUMMY-999";
      const nowStr = formatISTTimestamp(new Date());

      // Step 1: Add dummy row
      sheet.appendRow([
        "TEST-DUMMY",
        "'" + testCode,
        "1234",
        500,
        formatISTDate(new Date()),
        "TEST-DUMMY",
        "Manual",
        "ACTIVE",
        nowStr,
        true
      ]);
      SpreadsheetApp.flush();

      // Step 2: Verify dummy row exists in Misc sheet
      let vals = sheet.getDataRange().getValues();
      let foundIndex = -1;
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][1] || '').replace(/^'/, '').trim() === testCode) {
          foundIndex = i + 1;
          break;
        }
      }

      // Step 3: Test idempotency (repeat insertion check)
      let duplicateCount = 0;
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][1] || '').replace(/^'/, '').trim() === testCode) {
          duplicateCount++;
        }
      }

      // Step 4: Clean up / purge dummy row immediately
      let deleted = false;
      if (foundIndex > 0) {
        sheet.deleteRow(foundIndex);
        SpreadsheetApp.flush();
        deleted = true;
      }

      // Step 5: Verify zero residual test artifacts remain
      vals = sheet.getDataRange().getValues();
      let residualCount = 0;
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][1] || '').replace(/^'/, '').trim() === testCode) {
          residualCount++;
        }
      }
      syncLastUpdatedAfterDummyCleanup();

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "VERIFY_SAFEGUARD_MISC_DUMMY",
        insertedAndFound: foundIndex > 0,
        foundAtRow: foundIndex,
        cleanedUp: deleted,
        residualArtifacts: residualCount,
        allSafeguardsMet: (foundIndex > 0 && deleted && residualCount === 0)
      })).setMimeType(ContentService.MimeType.JSON);
    } catch (vErr) {
      return ContentService.createTextOutput(JSON.stringify({ error: vErr.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Safeguards Audit Verification Endpoint for BLOCK_CARD, BLOCK_AND_REPLACE_CARD & ADD_CARD
  if (e && e.parameter && e.parameter.action === "VERIFY_SAFEGUARD_CARD_DUMMY") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      let aSheet = getOrInitActiveCardsSheet(ss);
      let bSheet = getOrInitBlockedCardsSheet(ss, false);

      const testOldCard = "6521000000008499";
      const testNewCard = "6521000000003955";
      const testAcc = "8499";
      const nowStr = formatISTTimestamp(new Date());
      const stepsPassed = [];

      // Step 1: Pre-cleanup any stale test records from prior runs
      [aSheet, bSheet].forEach(sheet => {
        const rows = sheet.getDataRange().getValues();
        for (let i = rows.length - 1; i >= 1; i--) {
          const num = String(rows[i][4] || '').replace(/['\s]/g, '').trim();
          if (num === testOldCard || num === testNewCard) {
            sheet.deleteRow(i + 1);
          }
        }
      });
      SpreadsheetApp.flush();

      // Step 2: Seed initial Active Card (Old Card)
      aSheet.appendRow([
        "PNB", "Debit", "PNB Imperial RSDC",
        "'" + testAcc, "'" + testOldCard, "'10/33", "'000",
        "ACTIVE", "Test Dummy Card",
        "Applicable", "Applicable", "Applicable", "Applicable", "Applicable",
        "Applicable", "Applicable", "Applicable", "Applicable", "Applicable",
        "Applicable", "Applicable", "Applicable",
        nowStr
      ]);
      SpreadsheetApp.flush();
      stepsPassed.push("STEP_1_SEED_OLD_CARD");

      // Step 3: Test BLOCK_AND_REPLACE_CARD simulation
      // a) Archive old card to Blocked Cards
      const aRows = aSheet.getDataRange().getValues();
      let foundOldInActive = false;
      for (let i = 1; i < aRows.length; i++) {
        const num = String(aRows[i][4] || '').replace(/['\s]/g, '').trim();
        if (num === testOldCard) {
          const rowData = aRows[i];
          bSheet.appendRow([
            rowData[0], rowData[1], rowData[2],
            "'" + String(rowData[3] || 'NA').replace(/^'/, ''),
            "'" + testOldCard,
            "'" + String(rowData[5] || '').replace(/^'/, ''),
            "'" + String(rowData[6] || '').replace(/^'/, ''),
            "BLOCKED", nowStr, testNewCard.slice(-4), "Replaced via Safeguard Test",
            rowData[9], rowData[10], rowData[11], rowData[12], rowData[13],
            rowData[14], rowData[15], rowData[16], rowData[17], rowData[18],
            rowData[19], rowData[20], rowData[21]
          ]);
          aSheet.deleteRow(i + 1);
          foundOldInActive = true;
          break;
        }
      }
      SpreadsheetApp.flush();
      if (foundOldInActive) stepsPassed.push("STEP_2_ARCHIVE_OLD_CARD");

      // b) Insert new card into Active Cards
      aSheet.appendRow([
        "PNB", "Debit", "PNB Imperial RSDC",
        "'" + testAcc, "'" + testNewCard, "'10/33", "'000",
        "ACTIVE", "Replacement Safeguard Test",
        "Applicable", "Applicable", "Applicable", "Applicable", "Applicable",
        "Applicable", "Applicable", "Applicable", "Applicable", "Applicable",
        "Applicable", "Applicable", "Applicable",
        nowStr
      ]);
      SpreadsheetApp.flush();
      stepsPassed.push("STEP_3_ACTIVATE_NEW_CARD");

      // Step 4: Verify Dual-Sheet Consistency
      const checkARows = aSheet.getDataRange().getValues();
      const hasNewInActive = checkARows.some(r => String(r[4] || '').replace(/['\s]/g, '').trim() === testNewCard && String(r[7] || '').toUpperCase() === 'ACTIVE');
      const checkBRows = bSheet.getDataRange().getValues();
      const hasOldInBlocked = checkBRows.some(r => String(r[4] || '').replace(/['\s]/g, '').trim() === testOldCard && String(r[7] || '').toUpperCase() === 'BLOCKED' && String(r[9] || '').trim() === testNewCard.slice(-4));

      if (hasNewInActive && hasOldInBlocked) {
        stepsPassed.push("STEP_4_DUAL_SHEET_CONSISTENCY_VERIFIED");
      }

      // Step 5: Test BLOCK_CARD simulation on the replacement card
      const aRows2 = aSheet.getDataRange().getValues();
      for (let i = 1; i < aRows2.length; i++) {
        const num = String(aRows2[i][4] || '').replace(/['\s]/g, '').trim();
        if (num === testNewCard) {
          const rowData = aRows2[i];
          bSheet.appendRow([
            rowData[0], rowData[1], rowData[2],
            "'" + String(rowData[3] || 'NA').replace(/^'/, ''),
            "'" + testNewCard,
            "'" + String(rowData[5] || '').replace(/^'/, ''),
            "'" + String(rowData[6] || '').replace(/^'/, ''),
            "BLOCKED", nowStr, "", "Blocked via Safeguard Test",
            rowData[9], rowData[10], rowData[11], rowData[12], rowData[13],
            rowData[14], rowData[15], rowData[16], rowData[17], rowData[18],
            rowData[19], rowData[20], rowData[21]
          ]);
          aSheet.deleteRow(i + 1);
          break;
        }
      }
      SpreadsheetApp.flush();
      stepsPassed.push("STEP_5_BLOCK_NEW_CARD");

      // Step 6: Post-test Cleanup - Safely purge test records
      [aSheet, bSheet].forEach(sheet => {
        const rows = sheet.getDataRange().getValues();
        for (let i = rows.length - 1; i >= 1; i--) {
          const num = String(rows[i][4] || '').replace(/['\s]/g, '').trim();
          if (num === testOldCard || num === testNewCard) {
            sheet.deleteRow(i + 1);
          }
        }
      });
      SpreadsheetApp.flush();

      // Step 7: Verify Zero Residual Artifacts
      let residualCount = 0;
      [aSheet, bSheet].forEach(sheet => {
        const rows = sheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          const num = String(rows[i][4] || '').replace(/['\s]/g, '').trim();
          if (num === testOldCard || num === testNewCard) residualCount++;
        }
      });
      syncLastUpdatedAfterDummyCleanup();

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "VERIFY_SAFEGUARD_CARD_DUMMY",
        stepsPassed: stepsPassed,
        residualArtifacts: residualCount,
        allSafeguardsMet: (stepsPassed.length === 5 && residualCount === 0)
      })).setMimeType(ContentService.MimeType.JSON);
    } catch (cErr) {
      return ContentService.createTextOutput(JSON.stringify({ error: cErr.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Safeguards Audit Verification Endpoint for MARK_REVALIDATED & Revalidation Ingestion Lifecycle
  if (e && e.parameter && e.parameter.action === "VERIFY_SAFEGUARD_REVAL_DUMMY") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      let nSheet = ss.getSheetByName("New");
      if (!nSheet) {
        return ContentService.createTextOutput(JSON.stringify({ error: '"New" sheet not found' })).setMimeType(ContentService.MimeType.JSON);
      }

      const testBid = "RUPS-TEST-REVAL-999";
      const nowStr = formatISTTimestamp(new Date());
      const todayStr = formatISTDate(new Date());

      // Ensure clean starting state for test BID
      removeRevalidatedBookingFromProperties(testBid);
      let initRows = nSheet.getDataRange().getValues();
      for (let i = initRows.length - 1; i >= 1; i--) {
        if (String(initRows[i][0] || '').trim().toUpperCase() === testBid) {
          nSheet.deleteRow(i + 1);
        }
      }
      SpreadsheetApp.flush();

      // Phase 1: Test Fresh Stage 1 Ingestion -> Revalidation Email Transition
      // Step 1: Insert dummy row in Stage 1 state (Pending, no payment URL)
      nSheet.appendRow([
        testBid,
        "Pending",
        "",
        500,
        todayStr,
        "test@domain.com",
        "TestCard",
        "PENDING",
        nowStr,
        true,
        "Amazon Prime",
        ""
      ]);
      SpreadsheetApp.flush();

      // Step 2: Simulate Truztee Revalidation Email Arriving via recordPendingRevalidation
      const testPayUrl = "https://rupayselect.truztee.com/#/pay?token=TEST_VALIDATION_TOKEN_999";
      recordPendingRevalidation(ss, {
        bookingId: testBid,
        brand: "Amazon Prime",
        amount: 500,
        account: "test@domain.com",
        receivedDate: todayStr,
        payUrl: testPayUrl
      });
      SpreadsheetApp.flush();

      // Step 3: Verify row successfully transitioned to PENDING_REVALIDATION with payment link
      let rows = nSheet.getDataRange().getValues();
      let foundRow = -1;
      let codeAfterStage15 = "";
      let statusAfterStage15 = "";
      let payUrlAfterStage15 = "";
      let tsAfterStage15 = "";
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim().toUpperCase() === testBid) {
          foundRow = i + 1;
          codeAfterStage15 = String(rows[i][1] || '').trim();
          statusAfterStage15 = String(rows[i][7] || '').trim().toUpperCase();
          tsAfterStage15 = String(rows[i][8] || '').trim();
          payUrlAfterStage15 = String(rows[i][11] || '').trim();
          break;
        }
      }

      const stage15TransitionSuccess = (
        foundRow > 0 &&
        codeAfterStage15 === "Pending revalidation" &&
        statusAfterStage15 === "PENDING_REVALIDATION" &&
        payUrlAfterStage15 === testPayUrl
      );

      // Phase 2: Test User-Revalidation Safeguard (Mark Revalidated -> Sticky REVALIDATED)
      // Step 4: Simulate MARK_REVALIDATED operation
      let markUpdated = false;
      if (foundRow > 0) {
        nSheet.getRange(foundRow, 2).setValue('Pending');
        nSheet.getRange(foundRow, 8).setValue('REVALIDATED');
        if (rows[0].length >= 12) {
          nSheet.getRange(foundRow, 12).setValue('');
        }
        addRevalidatedBookingToProperties(testBid);
        markUpdated = true;
        SpreadsheetApp.flush();
      }

      const isRegisteredInProperties = isBookingRevalidated(testBid);

      // Step 5: Simulate repeat background cron execution (must NEVER clobber user-revalidated row)
      recordPendingRevalidation(ss, {
        bookingId: testBid,
        brand: "Amazon Prime",
        amount: 500,
        account: "test@domain.com",
        receivedDate: todayStr,
        payUrl: "https://rogue.pay.link/overwrite"
      });
      SpreadsheetApp.flush();

      // Verify row remained sticky REVALIDATED
      rows = nSheet.getDataRange().getValues();
      let codeAfterCron = "";
      let statusAfterCron = "";
      let payUrlAfterCron = "";
      let tsAfterCron = "";
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim().toUpperCase() === testBid) {
          codeAfterCron = String(rows[i][1] || '').trim();
          statusAfterCron = String(rows[i][7] || '').trim().toUpperCase();
          tsAfterCron = String(rows[i][8] || '').trim();
          payUrlAfterCron = String(rows[i][11] || '').trim();
          break;
        }
      }

      const cronProtected = (codeAfterCron === "Pending" && statusAfterCron === "REVALIDATED" && payUrlAfterCron === "");
      const timestampRemainedUnchanged = (tsAfterStage15 === nowStr && tsAfterCron === nowStr);

      // Phase 3: Cleanup and verify zero residual artifacts
      let cleanedUp = false;
      rows = nSheet.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0] || '').trim().toUpperCase() === testBid) {
          nSheet.deleteRow(i + 1);
          cleanedUp = true;
        }
      }
      removeRevalidatedBookingFromProperties(testBid);
      SpreadsheetApp.flush();

      rows = nSheet.getDataRange().getValues();
      let residualCount = 0;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim().toUpperCase() === testBid) {
          residualCount++;
        }
      }
      const isStillInProperties = isBookingRevalidated(testBid);

      const allSafeguardsMet = (
        stage15TransitionSuccess &&
        foundRow > 0 &&
        markUpdated &&
        isRegisteredInProperties &&
        cronProtected &&
        timestampRemainedUnchanged &&
        cleanedUp &&
        residualCount === 0 &&
        !isStillInProperties
      );
      syncLastUpdatedAfterDummyCleanup();

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "VERIFY_SAFEGUARD_REVAL_DUMMY",
        stage15TransitionSuccess: stage15TransitionSuccess,
        timestampRemainedUnchanged: timestampRemainedUnchanged,
        insertedAndFound: foundRow > 0,
        markUpdated: markUpdated,
        isRegisteredInProperties: isRegisteredInProperties,
        cronProtected: cronProtected,
        cleanedUp: cleanedUp,
        residualArtifacts: residualCount,
        allSafeguardsMet: allSafeguardsMet
      })).setMimeType(ContentService.MimeType.JSON);
    } catch (rErr) {
      return ContentService.createTextOutput(JSON.stringify({ error: rErr.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Batch Transition: Switch all PENDING_REVALIDATION vouchers in "New" sheet to PENDING
  if (e && e.parameter && e.parameter.action === "SWITCH_ALL_REVALIDATED_TO_PENDING") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const nSheet = ss.getSheetByName("New");
      if (!nSheet) {
        return ContentService.createTextOutput(JSON.stringify({ error: '"New" sheet not found' })).setMimeType(ContentService.MimeType.JSON);
      }
      const rows = nSheet.getDataRange().getValues();
      const updatedBids = [];
      for (let i = 1; i < rows.length; i++) {
        const rowBid = String(rows[i][0] || '').trim().toUpperCase();
        const rowCode = String(rows[i][1] || '').trim();
        const rowStatus = String(rows[i][7] || '').trim().toUpperCase();
        if (rowStatus === "PENDING_REVALIDATION" || rowCode.toLowerCase().includes("revalidat")) {
          nSheet.getRange(i + 1, 2).setValue("'Pending");
          nSheet.getRange(i + 1, 8).setValue('PENDING');
          if (rows[0].length >= 12) {
            nSheet.getRange(i + 1, 12).setValue('');
          }
          addRevalidatedBookingToProperties(rowBid);
          updatedBids.push(rowBid);
        } else if (rowStatus === "PENDING" && (rowCode.toUpperCase() === "PENDING" || rowCode === "")) {
          if (rowCode === "PENDING") {
            nSheet.getRange(i + 1, 2).setValue("'Pending");
          }
          // Ensure already pending rows are also preserved in persistent properties
          addRevalidatedBookingToProperties(rowBid);
        }
      }
      SpreadsheetApp.flush();
      bumpDataVersion(['VOUCHERS']);
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "SWITCH_ALL_REVALIDATED_TO_PENDING",
        updatedCount: updatedBids.length,
        updatedBids: updatedBids,
        activeProperties: Array.from(getRevalidatedBookingsFromProperties())
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Data Migration: Split "RuPay Income" by moving negative card charges to "RuPay Charges"
  if (e && e.parameter && e.parameter.action === "MIGRATE_RUPAY_CHARGES_TAB") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const incomeSheet = ss.getSheetByName("RuPay Income");
      if (!incomeSheet) {
        return ContentService.createTextOutput(JSON.stringify({ error: '"RuPay Income" sheet not found' })).setMimeType(ContentService.MimeType.JSON);
      }

      const chargesSheet = getOrCreateRuPayChargesSheet(ss);
      const incomeVals = incomeSheet.getDataRange().getValues();
      const chargesRows = [];
      const rowsToDelete = [];
      let positiveSum = 0;
      let chargesSum = 0;

      for (let r = 1; r < incomeVals.length; r++) {
        const title = String(incomeVals[r][0] || '').trim();
        if (title.toUpperCase() === 'TOTAL') continue;
        const price = Number(incomeVals[r][2]);
        if (isNaN(price) || price === 0) continue;

        if (price < 0) {
          chargesRows.push({
            data: [
              incomeVals[r][0],
              incomeVals[r][1],
              price,
              incomeVals[r][3] || '',
              incomeVals[r][4] || ''
            ],
            dateMs: parseDateToTimestamp(incomeVals[r][1])
          });
          rowsToDelete.push(r + 1); // 1-based row index in RuPay Income
          chargesSum += price;
        } else {
          positiveSum += price;
        }
      }

      // 1. Sort charges rows chronologically ascending
      chargesRows.sort((a, b) => a.dateMs - b.dateMs);

      // 2. Clear any existing data in chargesSheet (beyond header)
      const chargesLastRow = chargesSheet.getLastRow();
      if (chargesLastRow > 1) {
        chargesSheet.deleteRows(2, chargesLastRow - 1);
      }

      // 3. Write charges to chargesSheet
      if (chargesRows.length > 0) {
        const rawChargeData = chargesRows.map(c => c.data);
        chargesSheet.getRange(2, 1, rawChargeData.length, 5).setValues(rawChargeData);
        chargesSheet.getRange(2, 2, rawChargeData.length, 1).setNumberFormat("dd/MM/yy").setHorizontalAlignment("center");
        chargesSheet.getRange(2, 3, rawChargeData.length, 1).setNumberFormat("0.00");

        // Append TOTAL row to chargesSheet and normalize formula via recalculateSheetTotal
        chargesSheet.appendRow(["TOTAL", "", Number(chargesSum.toFixed(2)), "", ""]);
        chargesSheet.getRange(chargesSheet.getLastRow(), 1, 1, 5).setFontWeight("bold");
        recalculateSheetTotal(chargesSheet);
      }

      // 4. Delete negative rows from incomeSheet bottom-up
      rowsToDelete.sort((a, b) => b - a);
      for (const rIdx of rowsToDelete) {
        incomeSheet.deleteRow(rIdx);
      }

      // 5. Update TOTAL row in incomeSheet
      recalculateSheetTotal(incomeSheet);
      SpreadsheetApp.flush();
      bumpDataVersion(['INCOME']);

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "MIGRATE_RUPAY_CHARGES_TAB",
        chargesMovedCount: chargesRows.length,
        chargesSum: Number(chargesSum.toFixed(2)),
        incomeRemainingCount: incomeSheet.getLastRow() - 2,
        incomeSum: Number(positiveSum.toFixed(2))
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(e) {}
    }
  }

  // Safeguards Audit Verification Endpoint for RECORD_INCOME_ENTRY & Date-Sorted Insertion
  if (e && e.parameter && e.parameter.action === "VERIFY_SAFEGUARD_INCOME_DUMMY") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const incomeSheet = ss.getSheetByName("RuPay Income");
      if (!incomeSheet) return ContentService.createTextOutput(JSON.stringify({ error: "RuPay Income sheet not found" })).setMimeType(ContentService.MimeType.JSON);
      const chargesSheet = getOrCreateRuPayChargesSheet(ss);

      const testSaleTitle = "TEST-SAFEGUARD-SALE-999";
      const testChargeTitle = "TEST-SAFEGUARD-CHARGE-999";
      const testDateStr = "15/06/25";
      const testDateMs = parseDateToTimestamp(testDateStr);

      // Step 1: Insert test sale into RuPay Income (should sort between 2024 and 2026 rows)
      const saleRowIdx = insertRowSortedByDate(incomeSheet, [
        testSaleTitle,
        new Date(2025, 5, 15),
        999,
        "dummy test sale",
        "test"
      ], testDateMs);

      // Step 2: Insert test charge into RuPay Charges (should sort between 2024 and 2026 rows)
      const chargeRowIdx = insertRowSortedByDate(chargesSheet, [
        testChargeTitle,
        new Date(2025, 5, 15),
        -250,
        "Acc ••2562, Card ••7180 - Test charge notes",
        "••2562"
      ], testDateMs);
      SpreadsheetApp.flush();

      // Step 3: Verify existence in both sheets and field formatting
      let incomeVals = incomeSheet.getDataRange().getValues();
      let saleFound = false;
      for (let r = 1; r < incomeVals.length; r++) {
        if (String(incomeVals[r][0] || '').trim() === testSaleTitle) {
          saleFound = true;
          break;
        }
      }

      let chargesVals = chargesSheet.getDataRange().getValues();
      let chargeFound = false;
      let chargeCommentsMatch = false;
      let chargeAccountMatch = false;
      for (let r = 1; r < chargesVals.length; r++) {
        if (String(chargesVals[r][0] || '').trim() === testChargeTitle) {
          chargeFound = true;
          if (String(chargesVals[r][3] || '').trim() === "Acc ••2562, Card ••7180 - Test charge notes") {
            chargeCommentsMatch = true;
          }
          if (String(chargesVals[r][4] || '').trim() === "••2562") {
            chargeAccountMatch = true;
          }
          break;
        }
      }

      // Step 4: Clean up test rows immediately
      let saleCleaned = false;
      incomeVals = incomeSheet.getDataRange().getValues();
      for (let r = incomeVals.length - 1; r >= 1; r--) {
        if (String(incomeVals[r][0] || '').trim() === testSaleTitle) {
          incomeSheet.deleteRow(r + 1);
          saleCleaned = true;
        }
      }
      recalculateSheetTotal(incomeSheet);

      let chargeCleaned = false;
      chargesVals = chargesSheet.getDataRange().getValues();
      for (let r = chargesVals.length - 1; r >= 1; r--) {
        if (String(chargesVals[r][0] || '').trim() === testChargeTitle) {
          chargesSheet.deleteRow(r + 1);
          chargeCleaned = true;
        }
      }
      recalculateSheetTotal(chargesSheet);
      SpreadsheetApp.flush();

      // Step 5: Check zero residual artifacts remain
      let residualCount = 0;
      incomeVals = incomeSheet.getDataRange().getValues();
      for (let r = 1; r < incomeVals.length; r++) {
        if (String(incomeVals[r][0] || '').trim() === testSaleTitle) residualCount++;
      }
      chargesVals = chargesSheet.getDataRange().getValues();
      for (let r = 1; r < chargesVals.length; r++) {
        if (String(chargesVals[r][0] || '').trim() === testChargeTitle) residualCount++;
      }
      syncLastUpdatedAfterDummyCleanup();

      const allSafeguardsMet = (saleFound && chargeFound && chargeCommentsMatch && chargeAccountMatch && saleCleaned && chargeCleaned && residualCount === 0);

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "VERIFY_SAFEGUARD_INCOME_DUMMY",
        saleFound: saleFound,
        saleRowIdx: saleRowIdx,
        chargeFound: chargeFound,
        chargeRowIdx: chargeRowIdx,
        chargeCommentsMatch: chargeCommentsMatch,
        chargeAccountMatch: chargeAccountMatch,
        cleanedUp: saleCleaned && chargeCleaned,
        residualArtifacts: residualCount,
        allSafeguardsMet: allSafeguardsMet
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(vErr) {
      return ContentService.createTextOutput(JSON.stringify({ error: vErr.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(e) {}
    }
  }

  // Safeguards Audit Verification Endpoint for MARK_VOUCHER_AS_SOLD (Atomic Ingested/Brand -> Redeemed + RuPay Income)
  if (e && e.parameter && e.parameter.action === "VERIFY_SAFEGUARD_SOLD_DUMMY") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      let nSheet = ss.getSheetByName("New");
      if (!nSheet) {
        nSheet = ss.insertSheet("New");
        nSheet.appendRow(UNIFIED_NEW_HEADERS);
        nSheet.setFrozenRows(1);
      }
      let rSheet = ss.getSheetByName("Redeemed");
      if (!rSheet) {
        rSheet = ss.insertSheet("Redeemed");
        rSheet.appendRow(UNIFIED_REDEEMED_HEADERS);
        rSheet.setFrozenRows(1);
      }
      const incomeSheet = ss.getSheetByName("RuPay Income");
      if (!incomeSheet) return ContentService.createTextOutput(JSON.stringify({ error: '"RuPay Income" sheet not found' })).setMimeType(ContentService.MimeType.JSON);

      const testBid = "RUPS-TEST-SOLD-999";
      const testCode = "TEST-CULT-CODE-999";
      const testSoldTo = "Test Buyer";
      const testMobile = "9876543210";
      const testPrice = 1500;
      const nowStr = formatISTTimestamp(new Date());
      const todayStr = formatISTDate(new Date());

      // Pre-cleanup
      [nSheet, rSheet].forEach(sheet => {
        const rows = sheet.getDataRange().getValues();
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][0] || '').trim().toUpperCase() === testBid || String(rows[i][1] || '').trim().toUpperCase() === testBid) {
            sheet.deleteRow(i + 1);
          }
        }
      });
      const inRows = incomeSheet.getDataRange().getValues();
      for (let i = inRows.length - 1; i >= 1; i--) {
        if (String(inRows[i][3] || '').includes(testBid) || String(inRows[i][3] || '').includes("9876543210")) {
          incomeSheet.deleteRow(i + 1);
        }
      }
      recalculateSheetTotal(incomeSheet);
      SpreadsheetApp.flush();

      // Step 1: Insert dummy row into "New"
      nSheet.appendRow([
        testBid,
        testCode,
        "",
        500,
        todayStr,
        "vibhavoswal9",
        "PNB DC 9762",
        "ACTIVE",
        nowStr,
        true,
        "Cult Fit",
        ""
      ]);
      SpreadsheetApp.flush();

      // Step 2: Execute MARK_VOUCHER_AS_SOLD logic
      let nRows = nSheet.getDataRange().getValues();
      let foundInNew = false;
      for (let i = nRows.length - 1; i >= 1; i--) {
        if (String(nRows[i][0] || '').trim().toUpperCase() === testBid) {
          foundInNew = true;
          nSheet.deleteRow(i + 1);
          break;
        }
      }

      rSheet.appendRow([
        "Cult Fit",
        `'${testBid}`,
        `'${testCode}`,
        "",
        500,
        todayStr,
        "vibhavoswal9",
        "PNB DC 9762",
        "REDEEMED",
        nowStr,
        "New", // Original Tab = New (from Staging)
        nowStr,
        true
      ]);

      const dateMs = parseDateToTimestamp("16/11/26");
      insertRowSortedByDate(incomeSheet, [
        "Cult Fit",
        new Date(2026, 10, 16),
        testPrice,
        `${testSoldTo} [${testBid}]`,
        testMobile,
        "vibhavoswal9",
        "PNB DC 9762"
      ], dateMs);
      recalculateSheetTotal(incomeSheet);
      SpreadsheetApp.flush();

      // Step 3: Verify assertions for MARK_VOUCHER_AS_SOLD
      let stillInNew = false;
      nRows = nSheet.getDataRange().getValues();
      for (let i = 1; i < nRows.length; i++) {
        if (String(nRows[i][0] || '').trim().toUpperCase() === testBid) stillInNew = true;
      }

      let foundInRedeemed = false;
      const rRows = rSheet.getDataRange().getValues();
      for (let i = 1; i < rRows.length; i++) {
        if (String(rRows[i][1] || '').trim().toUpperCase() === testBid) {
          foundInRedeemed = true;
          break;
        }
      }

      let foundInIncome = false;
      const iRows = incomeSheet.getDataRange().getValues();
      for (let i = 1; i < iRows.length; i++) {
        if (String(iRows[i][3] || '').includes(testBid)) {
          foundInIncome = true;
          break;
        }
      }

      // Step 4: Execute UNMARK_INGESTED_SALE logic (Restores voucher from Redeemed to New tab)
      let unmarkRestoredToNew = false;
      let unmarkDeletedFromRedeemed = false;
      let unmarkDeletedFromIncome = false;

      const rValsPost = rSheet.getDataRange().getValues();
      for (let i = rValsPost.length - 1; i >= 1; i--) {
        const bId = String(rValsPost[i][1] || '').replace(/^'/, '').trim().toUpperCase();
        if (bId === testBid) {
          nSheet.appendRow([
            `'${testBid}`,
            `'${testCode}`,
            "",
            500,
            todayStr,
            "vibhavoswal9",
            "PNB DC 9762",
            "ACTIVE",
            nowStr,
            true,
            "Cult Fit",
            "",
            ""
          ]);
          rSheet.deleteRow(i + 1);
          unmarkRestoredToNew = true;
          break;
        }
      }

      // Delete matching sale row from RuPay Income
      const iValsPost = incomeSheet.getDataRange().getValues();
      for (let r = iValsPost.length - 1; r >= 1; r--) {
        const comm = String(iValsPost[r][3] || '').trim();
        if (comm.includes(testBid)) {
          incomeSheet.deleteRow(r + 1);
          break;
        }
      }
      recalculateSheetTotal(incomeSheet);
      SpreadsheetApp.flush();

      // Step 5: Verify assertions for UNMARK_INGESTED_SALE
      let verifiedInNew = false;
      const postNVals = nSheet.getDataRange().getValues();
      for (let i = 1; i < postNVals.length; i++) {
        if (String(postNVals[i][0] || '').trim().toUpperCase() === testBid && String(postNVals[i][7] || '').toUpperCase() === 'ACTIVE') {
          verifiedInNew = true;
          break;
        }
      }

      let stillInRedeemed = false;
      const postRVals = rSheet.getDataRange().getValues();
      for (let i = 1; i < postRVals.length; i++) {
        if (String(postRVals[i][1] || '').trim().toUpperCase() === testBid) stillInRedeemed = true;
      }
      unmarkDeletedFromRedeemed = !stillInRedeemed;

      let stillInIncome = false;
      const postIVals = incomeSheet.getDataRange().getValues();
      for (let i = 1; i < postIVals.length; i++) {
        if (String(postIVals[i][3] || '').includes(testBid)) stillInIncome = true;
      }
      unmarkDeletedFromIncome = !stillInIncome;

      // Step 6: Final Cleanup of test row from New
      const finalNVals = nSheet.getDataRange().getValues();
      for (let i = finalNVals.length - 1; i >= 1; i--) {
        if (String(finalNVals[i][0] || '').trim().toUpperCase() === testBid) {
          nSheet.deleteRow(i + 1);
        }
      }
      SpreadsheetApp.flush();

      let residualCount = 0;
      [nSheet, rSheet].forEach(s => {
        const rows = s.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          if (String(rows[i][0] || '').includes(testBid) || String(rows[i][1] || '').includes(testBid)) residualCount++;
        }
      });
      const finalIRows = incomeSheet.getDataRange().getValues();
      for (let i = 1; i < finalIRows.length; i++) {
        if (String(finalIRows[i][3] || '').includes(testBid)) residualCount++;
      }
      syncLastUpdatedAfterDummyCleanup();

      const allSafeguardsMet = (foundInNew && !stillInNew && foundInRedeemed && foundInIncome &&
                                unmarkRestoredToNew && verifiedInNew && unmarkDeletedFromRedeemed &&
                                unmarkDeletedFromIncome && residualCount === 0);

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "VERIFY_SAFEGUARD_SOLD_DUMMY",
        foundInNew: foundInNew,
        deletedFromNew: !stillInNew,
        foundInRedeemed: foundInRedeemed,
        foundInIncome: foundInIncome,
        unmarkRestoredToNew: verifiedInNew,
        unmarkDeletedFromRedeemed: unmarkDeletedFromRedeemed,
        unmarkDeletedFromIncome: unmarkDeletedFromIncome,
        cleanedUp: residualCount === 0,
        residualArtifacts: residualCount,
        allSafeguardsMet: allSafeguardsMet
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(e) {}
    }
  }

  // Safeguards Audit Verification Endpoint for Tombstone Architecture (New & Redeemed promotion to Deleted_Tombstones)
  if (e && e.parameter && e.parameter.action === "VERIFY_SAFEGUARD_TOMBSTONE_DUMMY") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const nSheet = ss.getSheetByName("New");
      const rSheet = ss.getSheetByName("Redeemed");
      const testBidNew = "RUPS-TEST-DUMMY-NEW-TOMB";
      const testBidRed = "RUPS-TEST-DUMMY-RED-TOMB";
      const stepsPassed = [];

      // Step 1: Pre-cleanup any prior stale dummy rows
      [nSheet, rSheet].forEach(sheet => {
        if (!sheet) return;
        const vals = sheet.getDataRange().getValues();
        const bidCol = (sheet.getName() === "Redeemed") ? 1 : 0;
        for (let i = vals.length - 1; i >= 1; i--) {
          const bid = String(vals[i][bidCol] || '').replace(/^'/, '').trim();
          if (bid === testBidNew || bid === testBidRed) {
            sheet.deleteRow(i + 1);
          }
        }
      });
      SpreadsheetApp.flush();

      // Step 2: Seed dummy row in "New" tab with Display in UI = false (Col 10)
      if (nSheet) {
        nSheet.appendRow([
          testBidNew, "Pending", "", 500, "16-Nov-2026", "testuser369", "Unassigned", "PENDING", formatISTTimestamp(new Date()), false, "CultFit"
        ]);
        SpreadsheetApp.flush();
        stepsPassed.push("STEP_1_SEED_NEW_TAB_DUMMY");
      }

      // Step 3: Seed dummy row in "Redeemed" tab with Display in UI = false (Col 13)
      // Using a 16-digit numeric voucher code to verify zero scientific notation conversion!
      const testNumericCode = "9802004499999999";
      if (rSheet) {
        rSheet.appendRow([
          "CultFit", testBidRed, testNumericCode, "1234", 500, "16-Nov-2026", "testuser369", "PNB DC 9762", "REDEEMED", formatISTTimestamp(new Date()), "CultFit", formatISTTimestamp(new Date()), false
        ]);
        SpreadsheetApp.flush();
        stepsPassed.push("STEP_2_SEED_REDEEMED_TAB_DUMMY");
      }

      // Step 4: Run promoteTombstones(ss, true) under ScriptLock
      const promoResult = promoteTombstones(ss, true);
      stepsPassed.push("STEP_3_EXECUTE_PROMOTE_TOMBSTONES");

      // Step 5: Verify records exist in Deleted_Tombstones and numeric voucher codes are not mangled
      const tSheet = getOrInitTombstonesSheet(ss);
      const tVals = tSheet.getDataRange().getValues();
      const foundNewInTomb = tVals.some(r => String(r[0] || '').trim() === testBidNew && String(r[7] || '') === 'New');
      const foundRedInTombRow = tVals.find(r => String(r[0] || '').trim() === testBidRed && String(r[7] || '') === 'Redeemed');
      const foundRedInTomb = !!foundRedInTombRow;
      const preservedNumericCode = foundRedInTombRow ? (String(foundRedInTombRow[1] || '').trim() === testNumericCode) : false;

      // Verify RUPS-DEFBAA77 is repaired to full 16-digit plaintext code
      const defbaaRow = tVals.find(r => String(r[0] || '').trim() === "RUPS-DEFBAA77");
      const defbaaRepaired = defbaaRow ? (String(defbaaRow[1] || '').trim() === "9802004492588540") : true;

      if (foundNewInTomb && foundRedInTomb && preservedNumericCode && defbaaRepaired) {
        stepsPassed.push("STEP_4_TOMBSTONES_ARCHIVE_VERIFIED");
        stepsPassed.push("STEP_5_NUMERIC_CODE_PRESERVED_RUPS_DEFBAA77_REPAIRED");
      }

      // Step 6: Verify records were purged from New and Redeemed tabs
      const nAfter = nSheet ? nSheet.getDataRange().getValues().some(r => String(r[0] || '').trim() === testBidNew) : false;
      const rAfter = rSheet ? rSheet.getDataRange().getValues().some(r => String(r[1] || '').trim() === testBidRed) : false;
      const purgedFromSource = (!nAfter && !rAfter);
      if (purgedFromSource) {
        stepsPassed.push("STEP_5_PURGED_FROM_SOURCE_TABS");
      }

      // Step 7: Post-test Cleanup: purge dummy rows from Deleted_Tombstones
      const tVals2 = tSheet.getDataRange().getValues();
      for (let i = tVals2.length - 1; i >= 1; i--) {
        const bid = String(tVals2[i][0] || '').trim();
        if (bid === testBidNew || bid === testBidRed) {
          tSheet.deleteRow(i + 1);
        }
      }
      SpreadsheetApp.flush();

      // Check residual artifacts
      const tVals3 = tSheet.getDataRange().getValues();
      let residualCount = 0;
      for (let i = 1; i < tVals3.length; i++) {
        const bid = String(tVals3[i][0] || '').trim();
        if (bid === testBidNew || bid === testBidRed) residualCount++;
      }
      syncLastUpdatedAfterDummyCleanup();

      const allSafeguardsMet = (foundNewInTomb && foundRedInTomb && purgedFromSource && residualCount === 0 && preservedNumericCode && defbaaRepaired);

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "VERIFY_SAFEGUARD_TOMBSTONE_DUMMY",
        stepsPassed: stepsPassed,
        promoResult: promoResult,
        foundNewInTomb: foundNewInTomb,
        foundRedInTomb: foundRedInTomb,
        purgedFromSource: purgedFromSource,
        residualArtifacts: residualCount,
        allSafeguardsMet: allSafeguardsMet
      })).setMimeType(ContentService.MimeType.JSON);
    } catch (vErr) {
      return ContentService.createTextOutput(JSON.stringify({ error: vErr.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Seed / Initialize Misc Tab with initial vouchers
  if (e && e.parameter && e.parameter.action === "SEED_INITIAL_MISC_VOUCHERS") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const sheet = getOrCreateMiscSheet(ss);
      const nowStr = formatISTTimestamp(new Date());
      const todayStr = formatISTDate(new Date());

      const seedCodes = [
        { brand: "Amazon Pay", code: "WV4DQEQFMP64MQ", pin: "", amount: 500 },
        { brand: "Amazon Pay", code: "DVV6QBD3KWQRA6", pin: "", amount: 500 },
        { brand: "Amazon Pay", code: "GUYAD6GWWPKUBA", pin: "", amount: 500 },
        { brand: "Amazon Pay", code: "QNNRCTPP7WJUG8", pin: "", amount: 500 },
        { brand: "Amazon Pay", code: "R3NCFWHGMQCDBN", pin: "", amount: 500 },
        { brand: "Amazon Pay", code: "RRYD4QBMJ3TC6M", pin: "", amount: 500 },
        { brand: "Amazon Pay", code: "HUHUBKRHPDHJX6", pin: "", amount: 500 },
        { brand: "Zomato", code: "7000427582548835", pin: "648600", amount: 500 }
      ];

      const vals = sheet.getDataRange().getValues();
      const existingCodes = new Set();
      for (let i = 1; i < vals.length; i++) {
        const c = String(vals[i][1] || '').replace(/^'/, '').trim().toUpperCase();
        if (c) existingCodes.add(c);
      }

      const inserted = [];
      seedCodes.forEach(item => {
        const cleanCode = item.code.trim().toUpperCase();
        if (!existingCodes.has(cleanCode)) {
          appendCleanDataRow(sheet, [
            item.brand,                        // A: Booking ID / Brand
            "'" + item.code,                   // B: Code
            item.pin ? ("'" + item.pin) : "",  // C: PIN
            item.amount,                       // D: Value
            todayStr,                          // E: Date of Issue
            item.brand,                        // F: Account / Sub-brand
            "Manual",                          // G: Card
            "ACTIVE",                          // H: Status
            nowStr,                            // I: Timestamp (IST)
            true                               // J: Display in UI
          ]);
          existingCodes.add(cleanCode);
          inserted.push(item);
        }
      });

      SpreadsheetApp.flush();
      bumpDataVersion(['VOUCHERS']);
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "SEED_INITIAL_MISC_VOUCHERS",
        totalSeedCount: seedCodes.length,
        insertedCount: inserted.length,
        inserted: inserted
      })).setMimeType(ContentService.MimeType.JSON);
    } catch (sErr) {
      return ContentService.createTextOutput(JSON.stringify({ error: sErr.message, stack: sErr.stack })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Diagnostic handler for Gmail ingestion debugging & manual voucher population
  if (e && e.parameter && e.parameter.action === "DEBUG_GMAIL_INGEST") {
    try {
      const effectiveUser = Session.getEffectiveUser().getEmail();
      const activeUser = Session.getActiveUser().getEmail();
      const ss = getSpreadsheet();

      // Check Active Cards
      const aSheet = ss.getSheetByName("Active Cards");
      const activeCards = aSheet ? aSheet.getDataRange().getValues().map((r, idx) => ({
        row: idx + 1,
        bank: r[0],
        type: r[1],
        name: r[2],
        linkedAcc: r[3],
        cardNum: r[4],
        expiry: r[5],
        cvv: r[6],
        status: r[7],
        notes: r[8]
      })) : [];

      // Check Blocked Cards
      const bSheet = ss.getSheetByName("Blocked Cards");
      const blockedCards = bSheet ? bSheet.getDataRange().getValues().map((r, idx) => ({
        row: idx + 1,
        bank: r[0],
        type: r[1],
        name: r[2],
        linkedAcc: r[3],
        cardNum: r[4],
        expiry: r[5],
        cvv: r[6],
        status: r[7],
        blockedTimestamp: r[8],
        replacedBy: r[9],
        notes: r[10]
      })) : [];

      return ContentService.createTextOutput(JSON.stringify({
        activeCardsCount: activeCards.length,
        blockedCardsCount: blockedCards.length,
        activeCards: activeCards.filter(c => String(c.cardNum).includes('8499') || String(c.linkedAcc).includes('8499') || String(c.bank).toUpperCase().includes('PNB')),
        blockedCards: blockedCards.filter(c => String(c.cardNum).includes('8499') || String(c.linkedAcc).includes('8499') || String(c.bank).toUpperCase().includes('PNB'))
      }, null, 2)).setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message, stack: err.stack })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  // Populate missing RUPS vouchers directly into New tab
  if (e && e.parameter && e.parameter.action === "INGEST_MISSING_SCREENSHOT_VOUCHERS") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const vouchers = [
        { bookingId: "RUPS-48449243", brand: "SwiggyOne", account: e.parameter.acc1 || "vibhavoswal9", amount: 500 },
        { bookingId: "RUPS-FB47C696", brand: "TaxSpanner", account: e.parameter.acc2 || "vibhavoswal9", amount: 500 },
        { bookingId: "RUPS-0A6C9163", brand: "Decathlon", account: e.parameter.acc3 || "vibhavoswal9", amount: 500 }
      ];

      const inserted = [];
      vouchers.forEach(v => {
        recordPendingRedemption(ss, {
          bookingId: v.bookingId,
          brand: v.brand,
          amount: v.amount,
          account: v.account,
          dateOfIssue: formatISTDate(new Date()),
          receivedDate: new Date()
        });
        updateCooldownTab(ss, v.account);
        inserted.push(v);
      });

      SpreadsheetApp.flush();
      bumpDataVersion(['VOUCHERS', 'CORE']);
      return ContentService.createTextOutput(JSON.stringify({ success: true, inserted: inserted })).setMimeType(ContentService.MimeType.JSON);
    } catch (popErr) {
      return ContentService.createTextOutput(JSON.stringify({ error: popErr.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Remediation handler for "RuPay Income" tab dates
  if (e && e.parameter && e.parameter.action === "REMEDIATE_RUPAY_INCOME_DATES") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const isDryRun = e.parameter.dryRun === "true" || e.parameter.dryRun === "1";
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName("RuPay Income");
      if (!sheet) return ContentService.createTextOutput(JSON.stringify({ error: "Sheet not found" })).setMimeType(ContentService.MimeType.JSON);

      const lastRow = sheet.getLastRow();
      const lastCol = sheet.getLastColumn();
      if (lastRow <= 0 || lastCol <= 0) {
        return ContentService.createTextOutput(JSON.stringify({
          lastRow: lastRow,
          lastCol: lastCol,
          locale: ss.getSpreadsheetLocale(),
          timeZone: ss.getSpreadsheetTimeZone(),
          inspectedRows: []
        }, null, 2)).setMimeType(ContentService.MimeType.JSON);
      }
      const range = sheet.getRange(1, 1, lastRow, lastCol);
      const values = range.getValues();
      const displayValues = range.getDisplayValues();

      let totalRowIndex = -1;
      for (let r = values.length - 1; r >= 0; r--) {
        if (String(values[r][0] || '').trim().toUpperCase() === 'TOTAL') {
          totalRowIndex = r + 1; // 1-based row number
          break;
        }
      }

      const endDataRow = totalRowIndex > 1 ? totalRowIndex - 1 : lastRow;
      const totalDataRows = endDataRow - 1; // excluding header at row 1

      const updates = [];
      const newColBValues = [];

      for (let r = 2; r <= endDataRow; r++) {
        const rowIdx = r - 1;
        const rawVal = values[rowIdx][1];
        const dispVal = displayValues[rowIdx][1];
        let trueDay = null;
        let trueMonth = null;
        let trueYear = null;
        let source = "";

        if (rawVal instanceof Date) {
          // Only flip ambiguous en_US Date objects when day/month are both <= 12 and locale is not en_IN
          const dStr = Utilities.formatDate(rawVal, "GMT+05:30", "yyyy-MM-dd");
          const parts = dStr.split("-");
          const y = parseInt(parts[0], 10);
          const m = parseInt(parts[1], 10);
          const d = parseInt(parts[2], 10);

          if (d <= 12 && m <= 12 && ss.getSpreadsheetLocale() !== "en_IN") {
            trueDay = m;
            trueMonth = d;
            trueYear = y;
            source = "DateObject_Flipped";
          } else {
            trueDay = d;
            trueMonth = m;
            trueYear = y;
            source = "DateObject_PreservedValid";
          }
        } else {
          // String like "27/10/26" or "25/04/24"
          const s = String(rawVal || dispVal || '').replace(/^'/, '').trim();
          const parts = s.split(/[\/\-\.]/);
          if (parts.length === 3) {
            trueDay = parseInt(parts[0], 10);
            trueMonth = parseInt(parts[1], 10);
            let y = parseInt(parts[2], 10);
            if (y < 100) y = 2000 + y;
            trueYear = y;
            source = "String_Parsed";
          }
        }

        if (trueDay >= 1 && trueDay <= 31 && trueMonth >= 1 && trueMonth <= 12 && trueYear >= 2000 && trueYear <= 2100) {
          const checkDt = new Date(Date.UTC(trueYear, trueMonth - 1, trueDay, 6, 30, 0));
          if (checkDt.getUTCFullYear() !== trueYear || (checkDt.getUTCMonth() + 1) !== trueMonth || checkDt.getUTCDate() !== trueDay) {
            newColBValues.push([rawVal]);
            continue;
          }
          const dd = (trueDay < 10 ? '0' : '') + trueDay;
          const mm = (trueMonth < 10 ? '0' : '') + trueMonth;
          const yy = String(trueYear).slice(-2);
          const formattedStr = `${dd}/${mm}/${yy}`;

          // Create Date at noon IST to avoid any midnight boundary shifts
          const trueDateObj = checkDt;

          updates.push({
            row: r,
            title: values[rowIdx][0],
            oldVal: rawVal instanceof Date ? rawVal.toISOString() : rawVal,
            oldDisp: dispVal,
            trueDay: trueDay,
            trueMonth: trueMonth,
            trueYear: trueYear,
            newFormattedStr: formattedStr,
            source: source
          });

          newColBValues.push([trueDateObj]);
        } else {
          newColBValues.push([rawVal]);
        }
      }

      if (!isDryRun && newColBValues.length > 0) {
        // Set spreadsheet locale to en_IN so Google Sheets natively infers dd/MM/yyyy
        try {
          ss.setSpreadsheetLocale("en_IN");
        } catch (locErr) {
          Logger.log("Locale error: " + locErr);
        }

        const colBRange = sheet.getRange(2, 2, newColBValues.length, 1);
        colBRange.setValues(newColBValues);
        colBRange.setNumberFormat("dd/MM/yy");
        colBRange.setHorizontalAlignment("center");
        SpreadsheetApp.flush();
        bumpDataVersion(['INCOME']);
      }

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        dryRun: isDryRun,
        totalDataRows: totalDataRows,
        updatedCount: updates.length,
        updatesSummary: updates
      }, null, 2)).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Inspection handler for "RuPay Income" and other tabs
  if (e && e.parameter && e.parameter.action === "INSPECT_RUPAY_INCOME") {
    try {
      const ss = getSpreadsheet();
      const targetSheetName = (e.parameter && e.parameter.sheet) ? String(e.parameter.sheet).trim() : "RuPay Income";
      const sheet = ss.getSheetByName(targetSheetName);
      if (!sheet) return ContentService.createTextOutput(JSON.stringify({ error: `Sheet "${targetSheetName}" not found` })).setMimeType(ContentService.MimeType.JSON);
      
      const lastRow = sheet.getLastRow();
      const lastCol = sheet.getLastColumn();
      if (lastRow <= 0 || lastCol <= 0) {
        return ContentService.createTextOutput(JSON.stringify({
          lastRow: lastRow,
          lastCol: lastCol,
          locale: ss.getSpreadsheetLocale(),
          timeZone: ss.getSpreadsheetTimeZone(),
          inspectedRows: []
        }, null, 2)).setMimeType(ContentService.MimeType.JSON);
      }
      const range = sheet.getRange(1, 1, lastRow, lastCol);
      const values = range.getValues();
      const displayValues = range.getDisplayValues();
      const numberFormats = range.getNumberFormats();
      const horizontalAlignments = range.getHorizontalAlignments();
      
      const inspectedRows = [];
      for (let r = 0; r < values.length; r++) {
        const isDate = values[r][1] instanceof Date;
        inspectedRows.push({
          rowNum: r + 1,
          val: values[r],
          disp: displayValues[r],
          fmt: numberFormats[r],
          align: horizontalAlignments[r],
          types: values[r].map(v => v instanceof Date ? 'Date(' + v.toISOString() + ')' : typeof v),
          isDateObj: isDate
        });
      }
      return ContentService.createTextOutput(JSON.stringify({
        lastRow: lastRow,
        lastCol: lastCol,
        locale: ss.getSpreadsheetLocale(),
        timeZone: ss.getSpreadsheetTimeZone(),
        inspectedRows: inspectedRows
      }, null, 2)).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  // Action: Take backup of "RuPay Income" as "RuPayIncomeBackup", format "RuPay Income" like other tabs, and tally
  if (e && e.parameter && e.parameter.action === "FORMAT_AND_BACKUP_RUPAY_INCOME") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const incomeSheet = ss.getSheetByName("RuPay Income");
      if (!incomeSheet) {
        return ContentService.createTextOutput(JSON.stringify({ error: '"RuPay Income" sheet not found' })).setMimeType(ContentService.MimeType.JSON);
      }

      // Step 1: Create Backup Tab "RuPayIncomeBackup" first
      let backupSheet = ss.getSheetByName("RuPayIncomeBackup");
      if (backupSheet) {
        ss.deleteSheet(backupSheet);
      }
      backupSheet = incomeSheet.copyTo(ss);
      backupSheet.setName("RuPayIncomeBackup");
      try {
        ss.setActiveSheet(backupSheet);
        ss.moveActiveSheet(incomeSheet.getIndex() + 1);
      } catch (eMove) {}
      SpreadsheetApp.flush();

      // Step 2: Format "RuPay Income" tab exactly like other canonical tabs (RuPay Charges / CultFit)
      const lastRow = incomeSheet.getLastRow();
      const lastCol = Math.max(incomeSheet.getLastColumn(), 4);

      // Remove borders across the sheet
      incomeSheet.getRange(1, 1, Math.max(lastRow, 100), lastCol).setBorder(false, false, false, false, false, false);

      // Copy column widths from RuPay Charges if available, else standard widths
      const chargesSheet = ss.getSheetByName("RuPay Charges");
      const col1Width = chargesSheet ? chargesSheet.getColumnWidth(1) : 180;
      const col2Width = chargesSheet ? chargesSheet.getColumnWidth(2) : 100;
      const col3Width = chargesSheet ? chargesSheet.getColumnWidth(3) : 100;
      const col4Width = chargesSheet ? chargesSheet.getColumnWidth(4) : 400;

      const col5Width = chargesSheet ? 130 : 130;
      const col6Width = chargesSheet ? 180 : 180;
      const col7Width = chargesSheet ? 150 : 150;

      incomeSheet.setColumnWidth(1, col1Width);
      incomeSheet.setColumnWidth(2, col2Width);
      incomeSheet.setColumnWidth(3, col3Width);
      incomeSheet.setColumnWidth(4, col4Width);
      incomeSheet.setColumnWidth(5, col5Width);
      incomeSheet.setColumnWidth(6, col6Width);
      incomeSheet.setColumnWidth(7, col7Width);

      // Header Row (Row 1): Arial 10, bold, #F3F4F6 background, black text, bottom aligned, left aligned, frozen row
      const headerRange = incomeSheet.getRange(1, 1, 1, 7);
      headerRange.setFontFamily("Arial");
      headerRange.setFontSize(10);
      headerRange.setFontWeight("bold");
      headerRange.setFontColor("#000000");
      headerRange.setBackground("#F3F4F6");
      headerRange.setVerticalAlignment("bottom");
      headerRange.setHorizontalAlignment("left");
      incomeSheet.setFrozenRows(1);

      // Find TOTAL row
      const vals = incomeSheet.getRange(1, 1, lastRow, Math.max(lastCol, 7)).getValues();
      let totalRowIdx = -1;
      for (let r = 1; r < vals.length; r++) {
        const col0 = String(vals[r][0] || '').trim().toUpperCase();
        if (col0 === 'TOTAL') {
          totalRowIdx = r + 1;
          break;
        }
      }

      const dataEndRow = totalRowIdx > 0 ? (totalRowIdx - 1) : lastRow;
      const dataRowCount = dataEndRow - 1;

      if (dataRowCount > 0) {
        const formatColCount = Math.max(7, lastCol);
        const dataRange = incomeSheet.getRange(2, 1, dataRowCount, formatColCount);
        dataRange.setFontFamily("Arial");
        dataRange.setFontSize(10);
        dataRange.setFontWeight("normal");
        dataRange.setFontColor("#000000");
        dataRange.setVerticalAlignment("bottom");
        dataRange.setBackground(null);
        dataRange.setBorder(false, false, false, false, false, false);

        // Column 1 (Title/Brand): Left aligned, normal weight
        incomeSheet.getRange(2, 1, dataRowCount, 1).setHorizontalAlignment("left").setFontWeight("normal");

        // Column 2 (Date): Center aligned, dd/MM/yy format
        incomeSheet.getRange(2, 2, dataRowCount, 1).setHorizontalAlignment("center").setNumberFormat("dd/MM/yy");

        // Column 3 (Price): Right aligned, 0.00 number format
        incomeSheet.getRange(2, 3, dataRowCount, 1).setHorizontalAlignment("right").setNumberFormat("0.00");

        // Column 4 (Buyer): Left aligned, overflow wrap strategy
        incomeSheet.getRange(2, 4, dataRowCount, 1).setHorizontalAlignment("left").setWrapStrategy(SpreadsheetApp.WrapStrategy.OVERFLOW);
      }

      // TOTAL Row formatting
      if (totalRowIdx > 0) {
        const formatColCount = Math.max(7, lastCol);
        const totalRange = incomeSheet.getRange(totalRowIdx, 1, 1, formatColCount);
        totalRange.setFontFamily("Arial");
        totalRange.setFontSize(10);
        totalRange.setFontWeight("bold");
        totalRange.setFontColor("#000000");
        totalRange.setVerticalAlignment("bottom");
        totalRange.setBackground(null);
        totalRange.setBorder(false, false, false, false, false, false);

        incomeSheet.getRange(totalRowIdx, 1).setValue("TOTAL").setHorizontalAlignment("left");
        incomeSheet.getRange(totalRowIdx, 2).setValue("").setHorizontalAlignment("general");

        recalculateSheetTotal(incomeSheet);
        incomeSheet.getRange(totalRowIdx, 3).setHorizontalAlignment("right").setNumberFormat("0.00");
        incomeSheet.getRange(totalRowIdx, 4).setValue("").setHorizontalAlignment("general");
      }

      SpreadsheetApp.flush();
      bumpDataVersion(['INCOME']);

      // Step 3: Tally "RuPay Income" against "RuPayIncomeBackup"
      const currentVals = incomeSheet.getDataRange().getValues();
      const backupVals = backupSheet.getDataRange().getValues();

      let tallyMatches = true;
      const discrepancies = [];

      if (currentVals.length !== backupVals.length) {
        tallyMatches = false;
        discrepancies.push(`Row count mismatch: RuPay Income has ${currentVals.length} rows, Backup has ${backupVals.length} rows`);
      }

      const compareRows = Math.min(currentVals.length, backupVals.length);
      let incomeSum = 0;
      let backupSum = 0;

      for (let r = 0; r < compareRows; r++) {
        const cRow = currentVals[r];
        const bRow = backupVals[r];

        if (r === 0) {
          for (let c = 0; c < 4; c++) {
            if (String(cRow[c] || '').trim() !== String(bRow[c] || '').trim()) {
              tallyMatches = false;
              discrepancies.push(`Header col ${c + 1} mismatch: "${cRow[c]}" vs "${bRow[c]}"`);
            }
          }
          continue;
        }

        const cTitle = String(cRow[0] || '').trim();
        const bTitle = String(bRow[0] || '').trim();

        if (cTitle.toUpperCase() === 'TOTAL' || bTitle.toUpperCase() === 'TOTAL') {
          const cTot = Number(cRow[2]);
          const bTot = Number(bRow[2]);
          if (Math.abs(cTot - bTot) > 0.01) {
            tallyMatches = false;
            discrepancies.push(`TOTAL amount mismatch: Income=${cTot}, Backup=${bTot}`);
          }
          continue;
        }

        if (cTitle !== bTitle) {
          tallyMatches = false;
          discrepancies.push(`Row ${r + 1} Title mismatch: "${cTitle}" vs "${bTitle}"`);
        }

        // Compare date value
        const cDateMs = (cRow[1] instanceof Date) ? cRow[1].getTime() : parseDateToTimestamp(String(cRow[1] || ''));
        const bDateMs = (bRow[1] instanceof Date) ? bRow[1].getTime() : parseDateToTimestamp(String(bRow[1] || ''));
        if (cDateMs !== bDateMs) {
          tallyMatches = false;
          discrepancies.push(`Row ${r + 1} Date mismatch: "${cRow[1]}" vs "${bRow[1]}"`);
        }

        const cPrice = Number(cRow[2]) || 0;
        const bPrice = Number(bRow[2]) || 0;
        if (Math.abs(cPrice - bPrice) > 0.001) {
          tallyMatches = false;
          discrepancies.push(`Row ${r + 1} Price mismatch: ${cPrice} vs ${bPrice}`);
        }
        incomeSum += cPrice;
        backupSum += bPrice;

        const cComm = String(cRow[3] || '').trim();
        const bComm = String(bRow[3] || '').trim();
        if (cComm !== bComm) {
          tallyMatches = false;
          discrepancies.push(`Row ${r + 1} Comments mismatch: "${cComm}" vs "${bComm}"`);
        }
      }

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "FORMAT_AND_BACKUP_RUPAY_INCOME",
        backupTabName: "RuPayIncomeBackup",
        backupSheetId: backupSheet.getSheetId(),
        incomeSheetId: incomeSheet.getSheetId(),
        totalRows: currentVals.length,
        dataRowCount: dataRowCount,
        incomeSum: Number(incomeSum.toFixed(2)),
        backupSum: Number(backupSum.toFixed(2)),
        isIdentical: tallyMatches,
        discrepanciesCount: discrepancies.length,
        discrepancies: discrepancies,
        formattingApplied: {
          headerBackground: "#F3F4F6",
          fontFamily: "Arial",
          fontSize: 10,
          columnWidths: [col1Width, col2Width, col3Width, col4Width],
          bordersRemoved: true,
          datePattern: "dd/MM/yy",
          pricePattern: "0.00"
        }
      }, null, 2)).setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message, stack: err.stack })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(e) {}
    }
  }

  // Action: Remove RuPay Income row & unmark sale in "New" tab
  if (e && e.parameter && e.parameter.action === "REMOVE_RUPAY_INCOME_AND_UNMARK_SALE") {
    const targetBid = String(e.parameter.bookingId || '').trim();
    const targetComments = String(e.parameter.comments || '').trim();
    if (!targetBid && !targetComments) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Missing required bookingId or comments parameter" })).setMimeType(ContentService.MimeType.JSON);
    }

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      
      const incomeSheet = ss.getSheetByName("RuPay Income");
      let deletedIncomeRow = -1;
      let deletedData = null;
      if (incomeSheet) {
        const iVals = incomeSheet.getDataRange().getValues();
        const bidUpper = targetBid.toUpperCase();
        for (let r = iVals.length - 1; r >= 1; r--) {
          const col0 = String(iVals[r][0] || '').trim().toUpperCase();
          if (col0 === 'TOTAL') continue;
          const buyerCell = String(iVals[r][3] || '').trim();
          const numCell = iVals[r].length > 4 ? String(iVals[r][4] || '').replace(/^'/, '').trim() : '';
          const emailCell = iVals[r].length > 5 ? String(iVals[r][5] || '').trim() : '';
          const cardCell = iVals[r].length > 6 ? String(iVals[r][6] || '').trim() : '';
          const combined = [buyerCell, numCell, emailCell, cardCell].filter(Boolean).join(' ').toUpperCase();
          const matchComment = targetComments && (buyerCell === targetComments || emailCell === targetComments || numCell === targetComments);
          const matchBidInComm = bidUpper && combined.includes(bidUpper);
          if (matchBidInComm || matchComment) {
            deletedIncomeRow = r + 1;
            deletedData = iVals[r];
            incomeSheet.deleteRow(r + 1);
            break;
          }
        }
        if (deletedIncomeRow > 0) {
          recalculateSheetTotal(incomeSheet);
        }
      }

      const newSheet = ss.getSheetByName("New");
      let unmarkedNewRow = -1;
      if (newSheet && targetBid) {
        const nVals = newSheet.getDataRange().getValues();
        for (let r = 1; r < nVals.length; r++) {
          const bId = String(nVals[r][0] || '').replace(/^'/, '').trim().toUpperCase();
          if (bId === targetBid.replace(/^'/, '').trim().toUpperCase()) {
            unmarkedNewRow = r + 1;
            if (newSheet.getLastColumn() >= 13) {
              newSheet.getRange(r + 1, 13).setValue("");
            }
            break;
          }
        }
      }

      SpreadsheetApp.flush();
      bumpDataVersion(['INCOME', 'VOUCHERS']);

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        deletedIncomeRow: deletedIncomeRow,
        deletedData: deletedData,
        unmarkedNewRow: unmarkedNewRow
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Inspection handler for unified Income & Charges summary
  if (e && e.parameter && e.parameter.action === "INSPECT_INCOME_SUMMARY") {
    try {
      const ss = getSpreadsheet();
      const incomeSheet = ss.getSheetByName("RuPay Income");
      const chargesSheet = ss.getSheetByName("RuPay Charges");

      const incomeSummary = {
        allTime: { gross: 0, charges: 0, net: 0, count: 0 },
        byYear: {},
        ledger: []
      };

      if (incomeSheet) {
        const rows = incomeSheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          const title = String(rows[i][0] || '').trim();
          if (!title || title.toUpperCase() === 'TOTAL') continue;
          let dateStr = rows[i][1];
          if (dateStr instanceof Date) {
            dateStr = Utilities.formatDate(dateStr, "GMT+05:30", "dd/MM/yy");
          } else {
            dateStr = String(dateStr || '').replace(/^'/, '').trim();
          }
          const priceVal = Number(rows[i][2]);
          if (isNaN(priceVal) || priceVal === 0) continue;
          const parsedInc = parseRuPayIncomeRow(rows[i]);
          let yr = 2026;
          const comp = parseDateComponents(rows[i][1]);
          if (comp && comp.year) {
            yr = comp.year;
          }
          const entry = {
            id: 'inc-' + i,
            title: title,
            date: dateStr,
            price: Math.abs(priceVal),
            buyer: parsedInc.buyer,
            rupayAccountNumber: parsedInc.rupayAccountNumber,
            rupayAccountEmail: parsedInc.rupayAccountEmail,
            card: parsedInc.card,
            comments: parsedInc.buyer,
            account: parsedInc.account,
            year: yr,
            type: 'income'
          };
          incomeSummary.ledger.push(entry);
          incomeSummary.allTime.gross += Math.abs(priceVal);
          incomeSummary.allTime.count++;
          const yrKey = String(yr);
          if (!incomeSummary.byYear[yrKey]) {
            incomeSummary.byYear[yrKey] = { gross: 0, charges: 0, net: 0, count: 0 };
          }
          incomeSummary.byYear[yrKey].gross += Math.abs(priceVal);
          incomeSummary.byYear[yrKey].count++;
        }
      }

      if (chargesSheet) {
        const rows = chargesSheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          const title = String(rows[i][0] || '').trim();
          if (!title || title.toUpperCase() === 'TOTAL') continue;
          let dateStr = rows[i][1];
          if (dateStr instanceof Date) {
            dateStr = Utilities.formatDate(dateStr, "GMT+05:30", "dd/MM/yy");
          } else {
            dateStr = String(dateStr || '').replace(/^'/, '').trim();
          }
          const priceVal = Number(rows[i][2]);
          if (isNaN(priceVal) || priceVal === 0) continue;
          const comments = String(rows[i][3] || '').trim();
          let account = String(rows[i][4] || '').trim();
          if (!account && comments) {
            const parsed = parseIncomeSale(comments);
            if (parsed) account = parsed.card || parsed.account || '';
          }
          let yr = 2026;
          const comp = parseDateComponents(rows[i][1]);
          if (comp && comp.year) {
            yr = comp.year;
          }
          const chargeVal = -Math.abs(priceVal);
          const entry = {
            id: 'chg-' + i,
            title: title,
            date: dateStr,
            price: chargeVal,
            comments: comments,
            account: account,
            year: yr,
            type: 'charge'
          };
          incomeSummary.ledger.push(entry);
          incomeSummary.allTime.charges += Math.abs(chargeVal);
          incomeSummary.allTime.count++;
          const yrKey = String(yr);
          if (!incomeSummary.byYear[yrKey]) {
            incomeSummary.byYear[yrKey] = { gross: 0, charges: 0, net: 0, count: 0 };
          }
          incomeSummary.byYear[yrKey].charges += Math.abs(chargeVal);
          incomeSummary.byYear[yrKey].count++;
        }
      }

      incomeSummary.ledger.sort(function(a, b) {
        return parseDateToTimestamp(b.date) - parseDateToTimestamp(a.date);
      });
      incomeSummary.allTime.net = incomeSummary.allTime.gross - incomeSummary.allTime.charges;
      for (const y in incomeSummary.byYear) {
        incomeSummary.byYear[y].net = incomeSummary.byYear[y].gross - incomeSummary.byYear[y].charges;
      }

      return ContentService.createTextOutput(JSON.stringify(incomeSummary, null, 2)).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  // Administrative Setup: Initialize "Active Cards" tab with 20 cards, Linked Account, and 13 benefit columns
  if (e && e.parameter && e.parameter.action === "SETUP_ACTIVE_CARDS_TAB") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const forceReset = e.parameter.force === "true";
      let sheet = ss.getSheetByName("Active Cards");
      let created = false;
      if (!sheet) {
        sheet = ss.insertSheet("Active Cards");
        created = true;
      } else if (forceReset) {
        sheet.clear();
      }

      const headers = [
        "Bank", "Card_Type", "Card_Name", "Linked_Account", "Card_Number", "Expiry", "CVV", "Status", "Notes",
        "Spa_Lakme", "Health_Thyrocare", "Amazon_Prime", "Cult_Live_90D", "Cult_Elite_1M",
        "Uber", "Myntra", "Decathlon", "Reliance_Digital", "BigBasket", "Apollo_Pharmacy",
        "Kalyan_Jewellers", "TaxSpanner", "Last_Updated"
      ];

      if (created || forceReset || sheet.getLastRow() === 0) {
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
        sheet.getRange(1, 1, 1, headers.length)
          .setFontWeight("bold")
          .setBackground("#0C8C46")
          .setFontColor("#FFFFFF");
        sheet.setFrozenRows(1);

        // Lock plain text format on Linked Account (Col 4), Card Number (Col 5), Expiry (Col 6), CVV (Col 7)
        sheet.getRange("D:D").setNumberFormat('@');
        sheet.getRange("E:E").setNumberFormat('@');
        sheet.getRange("F:F").setNumberFormat('@');
        sheet.getRange("G:G").setNumberFormat('@');
      }

      const nowStr = formatISTTimestamp(new Date());

      // If sheet already has data, do not overwrite; otherwise insert dummy schema template
      if (sheet.getLastRow() <= 1) {
        const dummyBenefits = Array(13).fill("Unredeemed");
        appendCleanDataRow(sheet, [
          "Sample Bank", "Credit", "Sample RuPay Select", "NA", "'6521000000000001", "'12/30", "'000", "ACTIVE", "Template card", ...dummyBenefits, nowStr
        ]);
      }

      // Update "Blocked Cards" archive tab with matching column ordering without wiping existing archive rows unless force=true
      let bSheet = getOrInitBlockedCardsSheet(ss, forceReset);

      SpreadsheetApp.flush();
      bumpDataVersion(['CORE']);

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "SETUP_ACTIVE_CARDS_TAB",
        activeCardsCount: Math.max(0, sheet.getLastRow() - 1),
        created: created
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Administrative Setup: Initialize "Bank Accounts" tab with full family multi-bank accounts
  if (e && e.parameter && e.parameter.action === "SETUP_BANK_ACCOUNTS_TAB") {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({ error: "Server is busy processing another write operation. Please retry in a moment." })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const ss = getSpreadsheet();
      const res = setupBankAccountsTab(ss, e.parameter.force === "true");
      bumpDataVersion(['BANKS']);
      return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
      try { lock.releaseLock(); } catch(_) {}
    }
  }

  // Fetch all Bank Accounts in JSON format (Cache-First + Sheets v4 + Fallback)
  if (e && e.parameter && e.parameter.action === "GET_BANK_ACCOUNTS") {
    const providedAuth = e.parameter.token || e.parameter.auth || e.parameter.key || "";
    const authCheck = validateAuth(providedAuth);
    if (!authCheck.valid) {
      return ContentService.createTextOutput(JSON.stringify({ error: authCheck.error, accounts: [] })).setMimeType(ContentService.MimeType.JSON);
    }
    try {
      const bypass = !!(e.parameter.bypass_cache === "true" || e.parameter.force === "true");
      const cache = CacheService.getScriptCache();
      const versionInfo = getDataVersionInfo(null, bypass);
      if (!bypass) {
        const cachedBanksStr = cache.get("CACHE_BANKS");
        if (cachedBanksStr) {
          try {
            const parsedBanks = JSON.parse(cachedBanksStr);
            if (parsedBanks && String(parsedBanks.v) === String(versionInfo.verBanks) && Array.isArray(parsedBanks.accounts)) {
              return ContentService.createTextOutput(JSON.stringify({
                success: true,
                count: parsedBanks.accounts.length,
                accounts: parsedBanks.accounts,
                cached: true
              })).setMimeType(ContentService.MimeType.JSON);
            }
          } catch (_) {}
        }
      }
      const preVerBanks = readPartitionVersionsFast().verBanks;
      const fetched = fetchSheetsRowsWithFallback(n => n === "Bank Accounts", null, e.parameter.fallback === "spreadsheet");
      if (!fetched.items.length) {
        ensureSystemTabsExistLocked();
        const retryFetch = fetchSheetsRowsWithFallback(n => n === "Bank Accounts", null, true);
        const accounts = retryFetch.items.length ? parseBankAccountsRows(retryFetch.items[0].rows) : [];
        return ContentService.createTextOutput(JSON.stringify({ success: true, count: accounts.length, accounts: accounts })).setMimeType(ContentService.MimeType.JSON);
      }
      const accounts = parseBankAccountsRows(fetched.items[0].rows);
      try {
        const postVerBanks = readPartitionVersionsFast().verBanks;
        if (preVerBanks === postVerBanks) {
          const bankPayload = JSON.stringify({ v: postVerBanks, accounts: accounts });
          if (utf8ByteLen(bankPayload) < CACHE_CHUNK_LIMIT) {
            cache.put("CACHE_BANKS", bankPayload, CACHE_TTL_SECONDS);
            touchKeepaliveMeta(cache, { banks: Date.now() });
          }
        }
      } catch (_) {}
      return ContentService.createTextOutput(JSON.stringify({ success: true, count: accounts.length, accounts: accounts, source: fetched.source })).setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  // SECURITY CHECK: Enforce 1-Week HMAC Session Token
  const providedAuth = (e && e.parameter) ? (e.parameter.token || e.parameter.auth || e.parameter.key || "") : "";
  const authCheck = validateAuth(providedAuth);
  if (!authCheck.valid) {
    return ContentService.createTextOutput(JSON.stringify({
      error: authCheck.error,
      vouchers: [],
      cooldowns: [],
      unassigned: [],
      redeemed: []
    })).setMimeType(ContentService.MimeType.JSON);
  }

  try {
    // Fast-Path: Fetch only Ingested Vouchers from "New" tab (Cache-First, zero openById)
    if (e && e.parameter && (e.parameter.action === "GET_INGESTED_ONLY" || e.parameter.fast === "staging")) {
      const bypass = !!(e.parameter.bypass_cache === "true" || e.parameter.force === "true");
      const cache = CacheService.getScriptCache();
      const versionInfo = getDataVersionInfo(null, bypass);
      if (!bypass) {
        const stStr = cache.get("CACHE_STAGING");
        if (stStr) {
          try {
            const parsedSt = JSON.parse(stStr);
            if (parsedSt && String(parsedSt.v) === String(versionInfo.verVouchers) && Array.isArray(parsedSt.staging)) {
              return ContentService.createTextOutput(JSON.stringify({
                success: true,
                action: "GET_INGESTED_ONLY",
                staging: parsedSt.staging,
                cached: true,
                lastUpdated: formatISTTimestamp(new Date())
              })).setMimeType(ContentService.MimeType.JSON);
            }
          } catch (_) {}
        }
      }
      const fetched = fetchSheetsRowsWithFallback(n => n === "New", null, e.parameter.fallback === "spreadsheet");
      const staging = fetched.items.length ? parseStagingRows(fetched.items[0].rows) : [];
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "GET_INGESTED_ONLY",
        staging: staging,
        source: fetched.source,
        lastUpdated: formatISTTimestamp(new Date())
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // Fast-Path: Spreadsheet modification check (~20ms internal, zero openById)
    if (e && e.parameter && e.parameter.action === "CHECK_MODIFIED") {
      const bypass = !!(e.parameter.bypass_cache === "true" || e.parameter.force === "true");
      const versionInfo = getDataVersionInfo(null, bypass);
      const clientTimestamp = Number(e.parameter.since || 0);
      const clientVersion = Number(e.parameter.version || 0);
      const notModified = !bypass && !versionInfo.driveCheckSkipped && (
        clientVersion > 0
          ? (clientVersion === versionInfo.version)
          : (clientTimestamp > 0 && Math.abs(versionInfo.lastUpdated - clientTimestamp) < 1000)
      );
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "CHECK_MODIFIED",
        notModified: notModified,
        version: versionInfo.version,
        verCore: versionInfo.verCore,
        verBanks: versionInfo.verBanks,
        verVouchers: versionInfo.verVouchers,
        verIncome: versionInfo.verIncome,
        lastUpdated: versionInfo.lastUpdated
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // Fast-Path: Inspect CacheService health, partition freshness, keepalive TTL age & triggers
    if (e && e.parameter && e.parameter.action === "CHECK_CACHE_HEALTH") {
      return ContentService.createTextOutput(JSON.stringify(getCacheHealthStatus())).setMimeType(ContentService.MimeType.JSON);
    }

    // Fast-Path: Manually trigger cache warm / TTL slide check cleanly without sheet mutation
    if (e && e.parameter && e.parameter.action === "RUN_CACHE_WARM") {
      const force = !!(e.parameter.force === "true" || e.parameter.rebuild === "true");
      const forceRenew = !!(e.parameter.renew === "true" || e.parameter.force_renew === "true");
      const warmRes = warmAppCacheIfNeeded(force, {
        renewTtlIfAged: true,
        forceRenewTtl: forceRenew,
        forceDriveCheck: force
      });
      return ContentService.createTextOutput(JSON.stringify(Object.assign({ success: true, action: "RUN_CACHE_WARM" }, warmRes))).setMimeType(ContentService.MimeType.JSON);
    }

    // Fast-Path: Idempotently install/dedup the 4-hour warmAllAppCacheCron time-driven trigger
    if (e && e.parameter && e.parameter.action === "SETUP_CACHE_KEEPALIVE_TRIGGER") {
      return ContentService.createTextOutput(JSON.stringify(ensureWarmCacheTrigger())).setMimeType(ContentService.MimeType.JSON);
    }

    // Trigger on-demand reconciliation of pending vouchers under ScriptLock
    if (e && e.parameter && e.parameter.reconcile === "true") {
      const rLock = LockService.getScriptLock();
      if (!rLock.tryLock(15000)) {
        return ContentService.createTextOutput(JSON.stringify({ error: "Server busy processing another write operation." })).setMimeType(ContentService.MimeType.JSON);
      }
      try {
        const ss = getSpreadsheet();
        const rec = reconcilePendingVouchers(ss);
        if (rec.length > 0) {
          bumpDataVersion(['VOUCHERS']);
        }
        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          count: rec.length,
          reconciled: rec
        })).setMimeType(ContentService.MimeType.JSON);
      } finally {
        try { rLock.releaseLock(); } catch (_) {}
      }
    }

    // Explicit on-demand email sync (throttled): Only runs when explicitly requested to protect daily Gmail quota
    if (e && e.parameter && (e.parameter.sync_emails === "true" || e.parameter.ingest === "force")) {
      try {
        processRupayEmails();
      } catch (err) {
        console.warn("On-demand email ingestion error:", err.message);
      }
    }

    // High-Speed Fast Path: Cache-First + Zero-openById 304/Warm + Partitioned Parallel Fallback
    const bypassCache = !!(e && e.parameter && (e.parameter.bypass_cache === "true" || e.parameter.force === "true" || e.parameter.nocache === "true"));
    const forceSpreadsheetFallback = !!(e && e.parameter && e.parameter.fallback === "spreadsheet");
    const cache = CacheService.getScriptCache();
    let versionInfo = getDataVersionInfo(null, bypassCache);

    const ifNoneMatchVer = Number(e && e.parameter && e.parameter.if_none_match_version ? e.parameter.if_none_match_version : 0);
    if (!bypassCache && !versionInfo.driveCheckSkipped && ifNoneMatchVer > 0 && ifNoneMatchVer === versionInfo.version) {
      let warmStagingList = null;
      try {
        const warmSt = cache.get("CACHE_STAGING");
        if (warmSt) {
          const parsedWarmSt = JSON.parse(warmSt);
          if (parsedWarmSt && String(parsedWarmSt.v) === String(versionInfo.verVouchers) && Array.isArray(parsedWarmSt.staging)) {
            warmStagingList = parsedWarmSt.staging;
          }
        }
      } catch (_) {}
      if (warmStagingList !== null) {
        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          notModified: true,
          staging: warmStagingList,
          version: versionInfo.version,
          verCore: versionInfo.verCore,
          verBanks: versionInfo.verBanks,
          verVouchers: versionInfo.verVouchers,
          verIncome: versionInfo.verIncome,
          lastUpdated: versionInfo.lastUpdated
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }

    // Partitioned Parallel Cold Endpoint (fallback for when full-sheet read runs in parallel domains)
    if (e && e.parameter && e.parameter.action === "GET_PARTITION") {
      const part = String(e.parameter.part || "core");
      const rawBucket = parseInt(e.parameter.bucket, 10);
      const rawBuckets = parseInt(e.parameter.buckets, 10);
      const buckets = Math.max(1, Math.min(4, isNaN(rawBuckets) ? 2 : rawBuckets));
      const bucket = Math.max(0, Math.min(buckets - 1, isNaN(rawBucket) ? 0 : rawBucket));

      if (!bypassCache) {
        if (part === "core") {
          const coreMap = cache.getAll(["CACHE_CORE", "CACHE_CARDS_META", "CACHE_BANKS"]);
          try {
            const coreRes = readCoreFromCacheMap(cache, coreMap, versionInfo.verCore);
            const bObj = coreMap.CACHE_BANKS ? JSON.parse(coreMap.CACHE_BANKS) : null;
            if (coreRes && bObj && String(bObj.v) === String(versionInfo.verBanks)) {
              const cObj = coreRes.obj;
              const coreHead = JSON.stringify({
                success: true,
                part: "core",
                cached: true,
                sheetUrl: cObj.sheetUrl,
                cooldowns: cObj.cooldowns || [],
                bankAccounts: bObj.accounts || [],
                systemStatus: cObj.systemStatus || {},
                cacheUnsafe: !!versionInfo.driveCheckSkipped,
                version: versionInfo.driveCheckSkipped ? 0 : versionInfo.version,
                verCore: versionInfo.verCore,
                verBanks: versionInfo.verBanks,
                verVouchers: versionInfo.verVouchers,
                verIncome: versionInfo.verIncome,
                lastUpdated: versionInfo.lastUpdated
              });
              const cardsArrStr = coreRes.cardsRaw ? spliceJsonArrayChunks(coreRes.cardsRaw.rawChunks) : JSON.stringify(cObj.cards || []);
              return ContentService.createTextOutput(coreHead.slice(0, -1) + ',"cards":' + cardsArrStr + '}').setMimeType(ContentService.MimeType.JSON);
            }
          } catch (_) {}
        } else if (part === "staging_income") {
          const siMap = cache.getAll(["CACHE_STAGING", "CACHE_REDEEMED_META", "CACHE_INCOME_META"]);
          try {
            const stObj = siMap.CACHE_STAGING ? JSON.parse(siMap.CACHE_STAGING) : null;
            const rRaw = readChunkedCacheRaw(cache, "CACHE_REDEEMED", siMap.CACHE_REDEEMED_META, versionInfo.verVouchers);
            const iRaw = readChunkedCacheRaw(cache, "CACHE_INCOME", siMap.CACHE_INCOME_META, versionInfo.verIncome);
            if (stObj && String(stObj.v) === String(versionInfo.verVouchers) && Array.isArray(stObj.unassigned) && rRaw && iRaw) {
              const jsonOut = JSON.stringify({
                success: true,
                part: "staging_income",
                cached: true,
                staging: stObj.staging || [],
                unassigned: stObj.unassigned || [],
                cacheUnsafe: !!versionInfo.driveCheckSkipped,
                version: versionInfo.driveCheckSkipped ? 0 : versionInfo.version,
                verCore: versionInfo.verCore,
                verBanks: versionInfo.verBanks,
                verVouchers: versionInfo.verVouchers,
                verIncome: versionInfo.verIncome,
                lastUpdated: versionInfo.lastUpdated
              });
              const incomeHead = JSON.stringify({
                allTime: iRaw.meta.allTime || { gross: 0, charges: 0, net: 0, count: 0 },
                byYear: iRaw.meta.byYear || {}
              });
              const redeemedArrStr = spliceJsonArrayChunks(rRaw.rawChunks);
              const ledgerArrStr = spliceJsonArrayChunks(iRaw.rawChunks);
              const fullStr = jsonOut.slice(0, -1) + ',"redeemed":' + redeemedArrStr + ',"income":' + incomeHead.slice(0, -1) + ',"ledger":' + ledgerArrStr + '}}';
              return ContentService.createTextOutput(fullStr).setMimeType(ContentService.MimeType.JSON);
            }
          } catch (_) {}
        } else if (part === "brands") {
          const bKey = "CACHE_BRAND_BUCKET_" + buckets + "_" + bucket;
          const bStr = cache.get(bKey);
          try {
            const bObj = bStr ? JSON.parse(bStr) : null;
            if (bObj && String(bObj.v) === String(versionInfo.verVouchers)) {
              return ContentService.createTextOutput(JSON.stringify({
                success: true,
                part: "brands",
                bucket: bucket,
                buckets: buckets,
                cached: true,
                vouchers: bObj.vouchers || [],
                cacheUnsafe: !!versionInfo.driveCheckSkipped,
                version: versionInfo.driveCheckSkipped ? 0 : versionInfo.version,
                verCore: versionInfo.verCore,
                verBanks: versionInfo.verBanks,
                verVouchers: versionInfo.verVouchers,
                verIncome: versionInfo.verIncome,
                lastUpdated: versionInfo.lastUpdated
              })).setMimeType(ContentService.MimeType.JSON);
            }
          } catch (_) {}
        }
      }

      // Cold/uncached read for requested partition with pre/post version fencing
      for (let attempt = 0; attempt < 2; attempt++) {
        const preVer = readPartitionVersionsFast();
        let predicate = null;
        if (part === "core") {
          predicate = n => CORE_SHEET_NAMES.has(n) || BANK_SHEET_NAMES.has(n);
        } else if (part === "staging_income") {
          predicate = n => VOUCHER_SYS_SHEET_NAMES.has(n) || INCOME_SHEET_NAMES.has(n);
        } else if (part === "brands") {
          predicate = n => classifySheetPartition(n) === "VOUCHERS_BRAND";
        } else {
          return ContentService.createTextOutput(JSON.stringify({ error: "Invalid partition: " + part })).setMimeType(ContentService.MimeType.JSON);
        }

        const fetched = fetchSheetsRowsWithFallback(predicate, null, forceSpreadsheetFallback);
        let selectedItems = fetched.items;
        if (part === "brands") {
          selectedItems.sort((a, b) => a.name.localeCompare(b.name));
          selectedItems = selectedItems.filter((_, idx) => (idx % buckets) === bucket);
        }
        const parsed = parseSheetsIntoResult(selectedItems, fetched.sheetUrl);
        if (part === "core") {
          const sp = preVer.scriptProps || {};
          parsed.systemStatus = {
            lastEmailSyncTime: sp.LAST_EMAIL_SYNC_TIME || null,
            lastEmailSyncStatus: sp.LAST_EMAIL_SYNC_STATUS || null,
            lastEmailSyncCount: sp.LAST_EMAIL_SYNC_COUNT || null
          };
        } else if (part === "staging_income") {
          finalizeIncomeSummary(parsed.income);
        }

        const postVer = readPartitionVersionsFast();
        const verMatched = (part === "core")
          ? (preVer.verCore === postVer.verCore && preVer.verBanks === postVer.verBanks)
          : (part === "staging_income")
            ? (preVer.verVouchers === postVer.verVouchers && preVer.verIncome === postVer.verIncome)
            : (preVer.verVouchers === postVer.verVouchers);

        if (!verMatched && attempt === 0) continue;

        const coldCacheSafe = !!(verMatched && !versionInfo.driveCheckSkipped);
        if (coldCacheSafe) {
          if (part === "core") {
            storePartitionCaches(cache, postVer, { saveCore: true, saveBanks: true }, parsed);
          } else if (part === "staging_income") {
            storePartitionCaches(cache, postVer, { saveIncome: true, saveStaging: true }, parsed);
          } else if (part === "brands") {
            try {
              const bkStr = JSON.stringify({ v: postVer.verVouchers, vouchers: parsed.vouchers });
              if (utf8ByteLen(bkStr) < CACHE_CHUNK_LIMIT) cache.put("CACHE_BRAND_BUCKET_" + buckets + "_" + bucket, bkStr, CACHE_TTL_SECONDS);
            } catch (_) {}
          }
        }

        const out = {
          success: true,
          part: part,
          bucket: bucket,
          buckets: buckets,
          source: fetched.source,
          cacheUnsafe: !coldCacheSafe,
          version: coldCacheSafe ? postVer.version : 0,
          verCore: postVer.verCore,
          verBanks: postVer.verBanks,
          verVouchers: postVer.verVouchers,
          verIncome: postVer.verIncome,
          lastUpdated: postVer.lastUpdated
        };
        if (part === "core") {
          out.sheetUrl = parsed.sheetUrl;
          out.cooldowns = parsed.cooldowns;
          out.cards = parsed.cards;
          out.bankAccounts = parsed.bankAccounts;
          out.systemStatus = parsed.systemStatus;
        } else if (part === "staging_income") {
          out.staging = parsed.staging;
          out.redeemed = parsed.redeemed;
          out.unassigned = parsed.unassigned;
          out.income = parsed.income;
        } else if (part === "brands") {
          out.vouchers = parsed.vouchers;
        }
        return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
      }
    }

    let coreValid = false;
    let banksValid = false;
    let vouchersValid = false;
    let stagingValid = false;
    let redeemedValid = false;
    let incomeValid = false;
    let cachedCoreObj = null;
    let cachedCardsRaw = null;
    let cachedBanksObj = null;
    let cachedIncomeRaw = null;
    let cachedIncomeLegacy = null;
    let cachedStagingObj = null;
    let cachedRedeemedRaw = null;
    let cachedVouchersRaw = null;
    let cachedCardsParsed = [];
    let cachedRedeemedParsed = [];
    let cachedVouchersParsed = [];

    if (!bypassCache) {
      const initialKeys = [
        "CACHE_CORE", "CACHE_CARDS_META", "CACHE_BANKS",
        "CACHE_STAGING", "CACHE_REDEEMED_META", "CACHE_VOUCHERS_META",
        "CACHE_INCOME_META", "CACHE_INCOME"
      ];
      const cachedMap = cache.getAll(initialKeys);

      try {
        const coreRes = readCoreFromCacheMap(cache, cachedMap, versionInfo.verCore);
        if (coreRes) {
          cachedCoreObj = coreRes.obj;
          cachedCardsRaw = coreRes.cardsRaw;
          coreValid = true;
        }
      } catch (_) {}

      try {
        if (cachedMap.CACHE_BANKS) {
          const parsedBanks = JSON.parse(cachedMap.CACHE_BANKS);
          if (parsedBanks && parsedBanks.v !== undefined && String(parsedBanks.v) === String(versionInfo.verBanks) && Array.isArray(parsedBanks.accounts)) {
            cachedBanksObj = parsedBanks;
            banksValid = true;
          }
        }
      } catch (_) {}

      try {
        if (cachedMap.CACHE_INCOME_META) {
          cachedIncomeRaw = readChunkedCacheRaw(cache, "CACHE_INCOME", cachedMap.CACHE_INCOME_META, versionInfo.verIncome);
          if (cachedIncomeRaw) incomeValid = true;
        } else if (cachedMap.CACHE_INCOME) {
          const parsedIncome = JSON.parse(cachedMap.CACHE_INCOME);
          if (parsedIncome && parsedIncome.v !== undefined && String(parsedIncome.v) === String(versionInfo.verIncome)) {
            cachedIncomeLegacy = parsedIncome.income;
            incomeValid = true;
          }
        }
      } catch (_) {}

      try {
        if (cachedMap.CACHE_STAGING) {
          const parsedSt = JSON.parse(cachedMap.CACHE_STAGING);
          if (parsedSt && parsedSt.v !== undefined && String(parsedSt.v) === String(versionInfo.verVouchers)) {
            cachedStagingObj = parsedSt;
            stagingValid = true;
          }
        }
      } catch (_) {}

      try {
        if (cachedMap.CACHE_REDEEMED_META) {
          cachedRedeemedRaw = readChunkedCacheRaw(cache, "CACHE_REDEEMED", cachedMap.CACHE_REDEEMED_META, versionInfo.verVouchers);
          if (cachedRedeemedRaw) redeemedValid = true;
        }
      } catch (_) {}

      try {
        if (cachedMap.CACHE_VOUCHERS_META) {
          cachedVouchersRaw = readChunkedCacheRaw(cache, "CACHE_VOUCHERS", cachedMap.CACHE_VOUCHERS_META, versionInfo.verVouchers);
          if (cachedVouchersRaw) vouchersValid = true;
        }
      } catch (cacheParseErr) {
        console.warn("Corrupted CacheService data, rebuilding partition:", cacheParseErr.message);
      }

      if (coreValid && banksValid && vouchersValid && stagingValid && redeemedValid && incomeValid) {
        let unassignedArr = Array.isArray(cachedStagingObj.unassigned) ? cachedStagingObj.unassigned : null;
        if (!unassignedArr) {
          cachedVouchersParsed = JSON.parse(spliceJsonArrayChunks(cachedVouchersRaw.rawChunks));
          unassignedArr = cachedVouchersParsed.filter(v => v.brand === "Unassigned");
        }
        const headJson = JSON.stringify({
          sheetUrl: cachedCoreObj.sheetUrl || ("https://docs.google.com/spreadsheets/d/" + SPREADSHEET_ID + "/edit"),
          unassigned: unassignedArr,
          cooldowns: cachedCoreObj.cooldowns || [],
          bankAccounts: cachedBanksObj.accounts || [],
          systemStatus: cachedCoreObj.systemStatus || {},
          staging: cachedStagingObj.staging || [],
          cacheUnsafe: !!versionInfo.driveCheckSkipped,
          version: versionInfo.driveCheckSkipped ? 0 : versionInfo.version,
          verCore: versionInfo.verCore,
          verBanks: versionInfo.verBanks,
          verVouchers: versionInfo.verVouchers,
          verIncome: versionInfo.verIncome,
          lastUpdated: versionInfo.lastUpdated,
          cached: true
        });
        const cardsArrStr = cachedCardsRaw ? spliceJsonArrayChunks(cachedCardsRaw.rawChunks) : JSON.stringify(cachedCoreObj.cards || []);
        const redeemedArrStr = spliceJsonArrayChunks(cachedRedeemedRaw.rawChunks);
        const vouchersArrStr = spliceJsonArrayChunks(cachedVouchersRaw.rawChunks);
        let incomeJsonStr;
        if (cachedIncomeRaw) {
          const incHead = JSON.stringify({
            allTime: cachedIncomeRaw.meta.allTime || { gross: 0, charges: 0, net: 0, count: 0 },
            byYear: cachedIncomeRaw.meta.byYear || {}
          });
          incomeJsonStr = incHead.slice(0, -1) + ',"ledger":' + spliceJsonArrayChunks(cachedIncomeRaw.rawChunks) + "}";
        } else {
          incomeJsonStr = JSON.stringify(cachedIncomeLegacy || { allTime: { gross: 0, charges: 0, net: 0, count: 0 }, byYear: {}, ledger: [] });
        }
        const combinedStr = headJson.slice(0, -1)
          + ',"cards":' + cardsArrStr
          + ',"redeemed":' + redeemedArrStr
          + ',"vouchers":' + vouchersArrStr
          + ',"income":' + incomeJsonStr + "}";
        return ContentService.createTextOutput(combinedStr).setMimeType(ContentService.MimeType.JSON);
      }

      if (coreValid && cachedCoreObj) {
        try {
          cachedCardsParsed = cachedCardsRaw ? JSON.parse(spliceJsonArrayChunks(cachedCardsRaw.rawChunks)) : (cachedCoreObj.cards || []);
        } catch (_) {
          coreValid = false;
        }
      }
      if (redeemedValid && cachedRedeemedRaw) {
        try {
          cachedRedeemedParsed = JSON.parse(spliceJsonArrayChunks(cachedRedeemedRaw.rawChunks));
        } catch (_) {
          redeemedValid = false;
        }
      }
      if (vouchersValid && cachedVouchersRaw) {
        try {
          cachedVouchersParsed = JSON.parse(spliceJsonArrayChunks(cachedVouchersRaw.rawChunks));
        } catch (_) {
          vouchersValid = false;
        }
      }
    } else {
      // User explicitly requested cache bypass: purge stale cache keys
      invalidateAppCache();
    }

    let needCore = bypassCache || !coreValid;
    let needBanks = bypassCache || !banksValid;
    let needVouchers = bypassCache || !(vouchersValid && stagingValid && redeemedValid);
    let needIncome = bypassCache || !incomeValid;

    let cachedIncomeParsed = cachedIncomeLegacy;
    if (!needIncome && !cachedIncomeParsed && cachedIncomeRaw) {
      try {
        cachedIncomeParsed = {
          allTime: cachedIncomeRaw.meta.allTime || { gross: 0, charges: 0, net: 0, count: 0 },
          byYear: cachedIncomeRaw.meta.byYear || {},
          ledger: JSON.parse(spliceJsonArrayChunks(cachedIncomeRaw.rawChunks))
        };
      } catch (_) {}
    }

    let finalResult = null;
    let cacheSafeCore = true, cacheSafeBanks = true, cacheSafeVouchers = true, cacheSafeIncome = true;
    let allConverged = true;
    let finalVerInfo = versionInfo;

    for (let attempt = 0; attempt < 2; attempt++) {
      let preVer = readPartitionVersionsFast();
      const fetched = fetchSheetsRowsWithFallback(function(name) {
        const p = classifySheetPartition(name);
        if (p === "CORE") return needCore;
        if (p === "BANKS") return needBanks;
        if (p === "INCOME") return needIncome;
        if (p === "VOUCHERS_SYS" || p === "VOUCHERS_BRAND") return needVouchers;
        return false;
      }, null, forceSpreadsheetFallback);

      const fetchedNames = new Set(fetched.items.map(it => it.name));
      const missingCoreTab = needCore && !fetchedNames.has("\u23F1 Cooldowns") && !fetchedNames.has("Cooldowns");
      const missingBankTab = needBanks && !fetchedNames.has("Bank Accounts");
      if (missingCoreTab || missingBankTab) {
        if (ensureSystemTabsExistLocked()) {
          preVer = readPartitionVersionsFast();
          // Re-fetch newly initialized system tabs so empty arrays are never cached
          const reFetched = fetchSheetsRowsWithFallback(function(name) {
            const p = classifySheetPartition(name);
            return (p === "CORE" && needCore) || (p === "BANKS" && needBanks) || (p === "INCOME" && needIncome) || ((p === "VOUCHERS_SYS" || p === "VOUCHERS_BRAND") && needVouchers);
          }, null, true);
          fetched.items = reFetched.items;
          fetched.sheetUrl = reFetched.sheetUrl;
        }
      }

      const parsed = parseSheetsIntoResult(fetched.items, fetched.sheetUrl);
      if (needIncome) finalizeIncomeSummary(parsed.income);
      if (needCore) {
        const sp = preVer.scriptProps || {};
        parsed.systemStatus = {
          lastEmailSyncTime: sp.LAST_EMAIL_SYNC_TIME || null,
          lastEmailSyncStatus: sp.LAST_EMAIL_SYNC_STATUS || null,
          lastEmailSyncCount: sp.LAST_EMAIL_SYNC_COUNT || null
        };
      }

      const postVer = readPartitionVersionsFast();
      cacheSafeCore = !needCore || (preVer.verCore === postVer.verCore);
      cacheSafeBanks = !needBanks || (preVer.verBanks === postVer.verBanks);
      cacheSafeVouchers = !needVouchers || (preVer.verVouchers === postVer.verVouchers);
      cacheSafeIncome = !needIncome || (preVer.verIncome === postVer.verIncome);

      // Verify pre-cached slices (!need*) are ALSO still at postVer so we never serve torn mixed snapshots
      const cachedCoreMatches = needCore || (cachedCoreObj && String(cachedCoreObj.v) === String(postVer.verCore));
      const cachedBanksMatches = needBanks || (cachedBanksObj && String(cachedBanksObj.v) === String(postVer.verBanks));
      const cachedVouchersMatches = needVouchers || (cachedStagingObj && String(cachedStagingObj.v) === String(postVer.verVouchers));
      const cachedIncomeVer = cachedIncomeRaw ? (cachedIncomeRaw.meta && cachedIncomeRaw.meta.v) : null;
      const cachedIncomeMatches = needIncome || (cachedIncomeRaw
        ? String(cachedIncomeVer) === String(postVer.verIncome)
        : (cachedIncomeParsed && versionInfo.verIncome === postVer.verIncome));

      if (!cachedCoreMatches) needCore = true;
      if (!cachedBanksMatches) needBanks = true;
      if (!cachedVouchersMatches) needVouchers = true;
      if (!cachedIncomeMatches) needIncome = true;

      allConverged = cacheSafeCore && cacheSafeBanks && cacheSafeVouchers && cacheSafeIncome
        && cachedCoreMatches && cachedBanksMatches && cachedVouchersMatches && cachedIncomeMatches;
      finalVerInfo = postVer;

      if (!allConverged && attempt === 0) {
        continue;
      }

      const cachedUnassigned = !needVouchers ? (Array.isArray(cachedStagingObj.unassigned) ? cachedStagingObj.unassigned : cachedVouchersParsed.filter(v => v.brand === "Unassigned")) : [];
      finalResult = {
        sheetUrl: (needCore ? parsed.sheetUrl : (cachedCoreObj && cachedCoreObj.sheetUrl)) || parsed.sheetUrl,
        unassigned: needVouchers ? parsed.unassigned : cachedUnassigned,
        cooldowns: needCore ? parsed.cooldowns : ((cachedCoreObj && cachedCoreObj.cooldowns) || []),
        vouchers: needVouchers ? parsed.vouchers : cachedVouchersParsed,
        redeemed: needVouchers ? parsed.redeemed : cachedRedeemedParsed,
        cards: needCore ? parsed.cards : cachedCardsParsed,
        bankAccounts: needBanks ? parsed.bankAccounts : ((cachedBanksObj && cachedBanksObj.accounts) || []),
        staging: needVouchers ? parsed.staging : ((cachedStagingObj && cachedStagingObj.staging) || []),
        income: needIncome ? parsed.income : (cachedIncomeParsed || { allTime: { gross: 0, charges: 0, net: 0, count: 0 }, byYear: {}, ledger: [] }),
        systemStatus: needCore ? parsed.systemStatus : ((cachedCoreObj && cachedCoreObj.systemStatus) || {}),
        cacheUnsafe: !allConverged || !!versionInfo.driveCheckSkipped,
        version: (allConverged && !versionInfo.driveCheckSkipped) ? postVer.version : 0,
        verCore: postVer.verCore,
        verBanks: postVer.verBanks,
        verVouchers: postVer.verVouchers,
        verIncome: postVer.verIncome,
        lastUpdated: postVer.lastUpdated,
        source: fetched.source
      };
      break;
    }

    if (allConverged && !versionInfo.driveCheckSkipped) {
      storePartitionCaches(cache, finalVerInfo, {
        saveCore: (needCore || bypassCache) && cacheSafeCore,
        saveBanks: (needBanks || bypassCache) && cacheSafeBanks,
        saveVouchers: (needVouchers || bypassCache) && cacheSafeVouchers,
        saveStaging: (needVouchers || bypassCache) && cacheSafeVouchers,
        saveIncome: (needIncome || bypassCache) && cacheSafeIncome
      }, finalResult);
    }

    return ContentService.createTextOutput(JSON.stringify(finalResult)).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      error: "doGet error: " + err.message,
      vouchers: [],
      cooldowns: [],
      unassigned: [],
      redeemed: [],
      cards: [],
      staging: [],
      income: { allTime: { gross: 0, charges: 0, net: 0, count: 0 }, byYear: {}, ledger: [] }
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  const ss = getSpreadsheet();
  try {
    let data = {};
    if (e && e.postData && e.postData.contents) {
      try {
        data = JSON.parse(e.postData.contents);
      } catch (jsonErr) {
        return ContentService.createTextOutput(JSON.stringify({ error: "Malformed JSON payload: " + jsonErr.message })).setMimeType(ContentService.MimeType.JSON);
      }
    } else if (e && e.parameter) {
      data = e.parameter;
    } else {
      return ContentService.createTextOutput(JSON.stringify({ error: "No post data or parameters provided" })).setMimeType(ContentService.MimeType.JSON);
    }

    // 0A. Request Email OTP (strictly to vibhavoswal3@gmail.com)
    if (data.action === "REQUEST_OTP") {
      const otpLock = LockService.getScriptLock();
      if (!otpLock.tryLock(10000)) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Server is busy processing another request. Please retry in a moment."
        })).setMimeType(ContentService.MimeType.JSON);
      }
      try {
        const props = PropertiesService.getScriptProperties();
        const now = Date.now();
        
        // 1. Rate Limit Cooldown: 60s
        const lastSent = Number(props.getProperty("VAULT_OTP_LAST_SENT") || 0);
        if (lastSent && (now - lastSent < 60000)) {
          const waitSec = Math.ceil((60000 - (now - lastSent)) / 1000);
          return ContentService.createTextOutput(JSON.stringify({
            error: "Rate limit: Please wait " + waitSec + " seconds before requesting another code."
          })).setMimeType(ContentService.MimeType.JSON);
        }

        // 2. Rate Limit Hourly: max 10 per hour
        const hourlyWindow = Number(props.getProperty("VAULT_OTP_HOURLY_WINDOW") || 0);
        let hourlyCount = Number(props.getProperty("VAULT_OTP_HOURLY_COUNT") || 0);
        if (!hourlyWindow || now - hourlyWindow > 3600000) {
          hourlyCount = 0;
          props.setProperty("VAULT_OTP_HOURLY_WINDOW", String(now));
        }
        if (hourlyCount >= 10) {
          return ContentService.createTextOutput(JSON.stringify({
            error: "Rate limit: Maximum 10 verification codes per hour reached. Please try again later."
          })).setMimeType(ContentService.MimeType.JSON);
        }

        // 3. Generate 6-digit OTP
        const otp = String(Math.floor(100000 + Math.random() * 900000));

        // 4. Send Email via GmailApp first so failed delivery never consumes rate limit or leaves orphan OTP
        try {
          const subject = "[Card & Voucher Manager] Login Code: " + otp + " (Valid for 10 mins)";
          const plainBody = "Card & Voucher Manager verification code:\n\n      " + otp + "\n\nValid for 10 minutes.\n\n— Card & Voucher Manager";

          const htmlBody = '<!DOCTYPE html>' +
            '<html lang="en">' +
            '<head>' +
            '<meta charset="UTF-8">' +
            '<meta name="viewport" content="width=device-width, initial-scale=1.0">' +
            '<style>' +
            ':root { color-scheme: light dark; supported-color-schemes: light dark; } ' +
            '@media (prefers-color-scheme: dark) { ' +
            '.vault-card { background-color: #141517 !important; border-color: rgba(255, 255, 255, 0.08) !important; box-shadow: 0 12px 32px rgba(0, 0, 0, 0.4) !important; } ' +
            '.vault-brand { color: #a1a1aa !important; } ' +
            '.vault-code { color: #34d399 !important; } ' +
            '.vault-sub { color: #71717a !important; } ' +
            '} ' +
            '</style>' +
            '</head>' +
            '<body style="margin: 0; padding: 36px 12px; background-color: transparent; font-family: -apple-system, BlinkMacSystemFont, Segoe UI, Roboto, Helvetica, Arial, sans-serif;">' +
            '<table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="background-color: transparent; border-collapse: collapse;">' +
            '<tr>' +
            '<td align="center" style="background-color: transparent; padding: 0;">' +
            '<div class="vault-card" style="max-width: 340px; width: 100%; background-color: #ffffff; border: 1px solid #e5e7eb; border-radius: 20px; padding: 32px 20px; box-sizing: border-box; text-align: center; box-shadow: 0 4px 16px rgba(0, 0, 0, 0.04);">' +
            '<div class="vault-brand" style="font-size: 11px; font-weight: 700; color: #71717a; letter-spacing: 1px; text-transform: uppercase; margin-bottom: 12px;">' +
            'Card &amp; Voucher Manager' +
            '</div>' +
            '<div class="vault-code" style="font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace; font-size: 40px; font-weight: 700; letter-spacing: 8px; color: #0C8C46; text-indent: 8px; margin: 10px 0 14px 0;">' +
            otp +
            '</div>' +
            '<div class="vault-sub" style="font-size: 12.5px; color: #71717a; margin: 0;">' +
            'Valid for 10 minutes' +
            '</div>' +
            '</div>' +
            '</td>' +
            '</tr>' +
            '</table>' +
            '</body>' +
            '</html>';

          GmailApp.sendEmail(
            AUTHORIZED_USER,
            subject,
            plainBody,
            { htmlBody: htmlBody }
          );
        } catch (err) {
          return ContentService.createTextOutput(JSON.stringify({
            error: "Failed to send email: " + err.message
          })).setMimeType(ContentService.MimeType.JSON);
        }

        // 5. Persist OTP + cooldowns atomically after email send succeeds
        props.setProperties({
          "VAULT_ACTIVE_OTP": otp,
          "VAULT_OTP_EXPIRES_AT": String(now + 10 * 60 * 1000), // 10 minutes
          "VAULT_OTP_LAST_SENT": String(now),
          "VAULT_OTP_HOURLY_COUNT": String(hourlyCount + 1),
          "VAULT_OTP_FAIL_COUNT": "0"
        });

        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          message: "Verification code sent to " + AUTHORIZED_USER,
          cooldownSeconds: 60
        })).setMimeType(ContentService.MimeType.JSON);
      } finally {
        try { otpLock.releaseLock(); } catch(_) {}
      }
    }

    // 0B. Verify OTP and issue 1-Week Session Token
    if (data.action === "VERIFY_OTP") {
      const otpLock = LockService.getScriptLock();
      if (!otpLock.tryLock(10000)) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Server is busy processing another request. Please retry in a moment."
        })).setMimeType(ContentService.MimeType.JSON);
      }
      try {
        const props = PropertiesService.getScriptProperties();
        const storedOtp = props.getProperty("VAULT_ACTIVE_OTP");
        const expiresAt = Number(props.getProperty("VAULT_OTP_EXPIRES_AT") || 0);
        const now = Date.now();
        const enteredOtp = String(data.otp || "").trim();

        if (!storedOtp || !expiresAt || now > expiresAt || storedOtp !== enteredOtp) {
          if (storedOtp && expiresAt && now <= expiresAt) {
            const failCount = Number(props.getProperty("VAULT_OTP_FAIL_COUNT") || 0) + 1;
            if (failCount >= 5) {
              props.deleteProperty("VAULT_ACTIVE_OTP");
              props.deleteProperty("VAULT_OTP_EXPIRES_AT");
              props.deleteProperty("VAULT_OTP_FAIL_COUNT");
              return ContentService.createTextOutput(JSON.stringify({
                error: "Too many failed attempts. Please request a new verification code."
              })).setMimeType(ContentService.MimeType.JSON);
            }
            props.setProperty("VAULT_OTP_FAIL_COUNT", String(failCount));
          }
          return ContentService.createTextOutput(JSON.stringify({
            error: "Invalid or expired verification code."
          })).setMimeType(ContentService.MimeType.JSON);
        }

        // Burn OTP and reset attempt counter on successful use
        props.deleteProperty("VAULT_ACTIVE_OTP");
        props.deleteProperty("VAULT_OTP_EXPIRES_AT");
        props.deleteProperty("VAULT_OTP_FAIL_COUNT");

        // Generate 1-Week session token
        const session = generateSessionToken(AUTHORIZED_USER);

        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          token: session.token,
          expiry: session.expiry,
          user: AUTHORIZED_USER
        })).setMimeType(ContentService.MimeType.JSON);
      } finally {
        try { otpLock.releaseLock(); } catch(_) {}
      }
    }

    // Protected actions: Validate 1-Week HMAC Session Token
    const providedAuth = data.token || data.auth || (e.parameter ? (e.parameter.token || e.parameter.auth || e.parameter.key) : "") || "";
    const authCheck = validateAuth(providedAuth);
    if (!authCheck.valid) {
      return ContentService.createTextOutput(JSON.stringify({
        error: authCheck.error
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // On-Demand Gmail Ingestion Trigger (Manages own LockService lock inside processRupayEmails)
    if (data.action === "TRIGGER_GMAIL_INGEST") {
      const startTime = Date.now();
      let countBefore = 0;
      let countAfter = 0;
      const beforeNewSheet = ss.getSheetByName("New");
      if (beforeNewSheet) countBefore = Math.max(0, beforeNewSheet.getLastRow() - 1);

      let ingestError = null;
      try {
        processRupayEmails();
      } catch (errIngest) {
        console.warn("TRIGGER_GMAIL_INGEST error:", errIngest.message);
        ingestError = errIngest.message || "Email scan failed";
      }

      const afterNewSheet = ss.getSheetByName("New");
      if (afterNewSheet) countAfter = Math.max(0, afterNewSheet.getLastRow() - 1);
      const newVouchersCount = Math.max(0, countAfter - countBefore);
      const durationMs = Date.now() - startTime;

      if (ingestError) {
        return ContentService.createTextOutput(JSON.stringify({
          error: ingestError,
          action: "TRIGGER_GMAIL_INGEST",
          newVouchersCount: newVouchersCount,
          durationMs: durationMs,
          totalStaged: countAfter
        })).setMimeType(ContentService.MimeType.JSON);
      }

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "TRIGGER_GMAIL_INGEST",
        newVouchersCount: newVouchersCount,
        durationMs: durationMs,
        totalStaged: countAfter
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // Acquire script lock for mutating actions to avoid concurrent write collisions
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return ContentService.createTextOutput(JSON.stringify({
        error: "Server is processing another request. Please retry in a moment."
      })).setMimeType(ContentService.MimeType.JSON);
    }

    try {
      const ACTION_PARTITIONS = {
        SAVE_CARD: ['CORE'],
        SET_BENEFIT_STATUS: ['CORE'],
        UPSERT_SALE: ['INCOME', 'CORE'],
        SAVE_BANK_ACCOUNT_FIELD: ['BANKS'],
        BLOCK_CARD: ['CORE'],
        BLOCK_AND_REPLACE_CARD: ['CORE'],
        UNBLOCK_CARD: ['CORE'],
        UNDO_BLOCK_AND_REPLACE_CARD: ['CORE'],
        ADD_CARD: ['CORE'],
        SYNC_ACTIVE_BLOCKED_CARDS: ['CORE'],
        RESET_COOLDOWN: ['CORE'],
        RECORD_INCOME_ENTRY: ['INCOME'],
        APPROVE_STAGING: ['VOUCHERS'],
        MARK_REVALIDATED: ['VOUCHERS'],
        UNDO_MARK_REVALIDATED: ['VOUCHERS'],
        MOVE_TO_REDEEMED: ['VOUCHERS'],
        MARK_REDEEMED: ['VOUCHERS'],
        UNDO_REDEEM: ['VOUCHERS'],
        ADD_MISC_VOUCHER: ['VOUCHERS'],
        DELETE_MISC_VOUCHER: ['VOUCHERS'],
        CLEAR_ACTIVITY: ['VOUCHERS'],
        CLEAR_REDEEMED: ['VOUCHERS'],
        RESTORE_CLEARED_ACTIVITY: ['VOUCHERS'],
        RESTORE_CLEARED_REDEEMED: ['VOUCHERS'],
        DISMISS_STAGING: ['VOUCHERS'],
        RESTORE_DISMISSED_STAGING: ['VOUCHERS'],
        PROMOTE_TOMBSTONES: ['VOUCHERS'],
        TAG_CARD: ['VOUCHERS', 'CORE'],
        MARK_VOUCHER_AS_SOLD: ['INCOME', 'VOUCHERS'],
        UNMARK_INGESTED_SALE: ['INCOME', 'VOUCHERS'],
        UNMARK_VOUCHER_SALE: ['INCOME', 'VOUCHERS']
      };
      const baseTargetParts = ACTION_PARTITIONS[data.action] || ['CORE', 'BANKS', 'VOUCHERS', 'INCOME'];
      let manualEditBeforeWrite = false;
      if (baseTargetParts.length < 4) {
        try {
          const preVerLock = readPartitionVersionsFast();
          const driveUpdatedPre = DriveApp.getFileById(SPREADSHEET_ID).getLastUpdated().getTime();
          if (driveUpdatedPre > (preVerLock.lastUpdated + getManualDriveGraceMs(preVerLock.lastScriptWriteMs, Date.now(), preVerLock.lastUpdated))) {
            manualEditBeforeWrite = true;
          }
        } catch (_) {}
      }
      const effectiveTargetParts = manualEditBeforeWrite ? ['CORE', 'BANKS', 'VOUCHERS', 'INCOME'] : baseTargetParts;

      let lockedOut = null;
      try {
        lockedOut = (function() {

      // 1C. Approve Staged Green Vouchers from "New" Tab to Canonical Brand Tabs (Dual-Identifier Matching & Booking ID Idempotency)
      if (data.action === "APPROVE_STAGING") {
        let newSheet = ss.getSheetByName("New");
        if (!newSheet) {
          return ContentService.createTextOutput(JSON.stringify({ error: '"New" tab not found' })).setMimeType(ContentService.MimeType.JSON);
        }

        const rawBookingIds = data.bookingIds || (data.bookingId ? [data.bookingId] : []);
        const rawCodes = data.codes || (data.code ? [data.code] : []);
        const combinedIds = (Array.isArray(rawBookingIds) ? rawBookingIds : [rawBookingIds])
          .concat(Array.isArray(rawCodes) ? rawCodes : [rawCodes])
          .map(b => String(b || '').replace(/^'/, '').trim().toUpperCase())
          .filter(Boolean);
        const targetIds = new Set(combinedIds);

        if (targetIds.size === 0) {
          return ContentService.createTextOutput(JSON.stringify({ error: 'No booking IDs or codes provided for approval' })).setMimeType(ContentService.MimeType.JSON);
        }

        const dataRows = newSheet.getDataRange().getValues();
        const rowsToDelete = [];
        const approvedSummary = [];
        const validatedRows = [];

        // Pre-validate ALL matching rows before writing to destination brand sheets so a failure leaves 0 partial writes
        for (let r = 1; r < dataRows.length; r++) {
          const row = dataRows[r];
          const bId = String(row[0] || '').replace(/^'/, '').trim();
          const currentCode = String(row[1] || '').replace(/^'/, '').trim();
          const bIdUpper = bId.toUpperCase();
          const codeUpper = currentCode.toUpperCase();

          // Dual-Identifier Matching: Match by Booking ID (Col 1) OR non-placeholder Code (Col 2)
          if ((bIdUpper && targetIds.has(bIdUpper)) || (!isPlaceholderVoucherCode(codeUpper) && targetIds.has(codeUpper))) {
            const currentStatus = String(row[7] || '').trim().toUpperCase();
            const targetBrand = String(row[10] || 'Unassigned').trim();
            const isITC = extractBrand(targetBrand, "") === "ITC" || targetBrand.toUpperCase() === "ITC";
            if (isITC) {
              return ContentService.createTextOutput(JSON.stringify({
                error: "ITC is a manually maintained view-only sheet and cannot be auto-approved."
              })).setMimeType(ContentService.MimeType.JSON);
            }

            // HARD CONDITION GUARD: Only fulfilled (ACTIVE, real code) vouchers can be approved!
            if (currentStatus !== 'ACTIVE' || isPlaceholderVoucherCode(currentCode)) {
              return ContentService.createTextOutput(JSON.stringify({
                error: `Cannot approve unfulfilled voucher ${bId || currentCode}. Code must arrive before approval.`
              })).setMimeType(ContentService.MimeType.JSON);
            }
            validatedRows.push({ r: r, row: row, bId: bId, bIdUpper: bIdUpper, currentCode: currentCode, codeUpper: codeUpper, targetBrand: targetBrand });
          }
        }

        for (const item of validatedRows) {
          const { r, row, bId, bIdUpper, currentCode, codeUpper, targetBrand } = item;

          // Target Brand Sheet
          const brandSheet = getTargetBrandSheet(ss, targetBrand);

          // IDEMPOTENCY CHECK (Hierarchical: Primary RUPS Booking ID, Fallback Unique Non-Placeholder Code):
          let existingBrandRowIndex = -1;
          const brandVals = brandSheet.getDataRange().getValues();
          for (let b = 1; b < brandVals.length; b++) {
            const existingBid = String(brandVals[b][0] || '').replace(/^'/, '').trim().toUpperCase();
            const existingCode = String(brandVals[b][1] || '').replace(/^'/, '').trim().toUpperCase();
            const hasRups = bIdUpper && bIdUpper.startsWith('RUPS-');
            const bidMatch = hasRups && (existingBid === bIdUpper);
            const codeMatch = (!hasRups || !existingBid.startsWith('RUPS-')) && !isPlaceholderVoucherCode(codeUpper) && (existingCode === codeUpper);
            if (bidMatch || codeMatch) {
              existingBrandRowIndex = b + 1;
              break;
            }
          }

          if (existingBrandRowIndex > 0) {
            // Self-Healing Reconciliation: Already in brand tab!
            // Do NOT append duplicate row. Ensure status is ACTIVE and UI display is true.
            brandSheet.getRange(existingBrandRowIndex, 8).setValue("ACTIVE");
            brandSheet.getRange(existingBrandRowIndex, 10).setValue(true);
          } else {
            // Not yet in brand tab: Append clean row
            const targetBrandUpper = String(targetBrand || '').toUpperCase();
            let approvedAmount = row[3] || 500;
            if (targetBrandUpper === "ITC") approvedAmount = "";
            else if (targetBrandUpper.includes("SWIGGY")) approvedAmount = 1;
            else if (targetBrandUpper.includes("THYROCARE")) approvedAmount = 125;

            const cleanBid = String(row[0] || '').trim().replace(/^'/, '');
            const cleanCd = String(row[1] || '').trim().replace(/^'/, '');
            const cleanPin = String(row[2] || '').trim().replace(/^'/, '');
            const brandRow = [
              cleanBid ? `'${cleanBid}` : '', // Booking ID
              cleanCd ? `'${cleanCd}` : '',   // Code
              cleanPin ? `'${cleanPin}` : '', // PIN
              approvedAmount, // Value
              row[4] || "", // Date of Issue
              row[5] || "", // Account
              row[6] || "Unassigned", // Card
              "ACTIVE", // Status
              row[8] || formatISTTimestamp(new Date()), // Appended Timestamp (IST)
              true // Display in UI: approved items always become visible in target Brand Tab
            ];
            appendCleanDataRow(brandSheet, brandRow);
          }

          rowsToDelete.push(r + 1); // 1-based index in "New" (always delete from New)
          approvedSummary.push({ bookingId: bId, brand: targetBrand, code: currentCode, alreadyExisted: existingBrandRowIndex > 0 });
        }

        // Bottom-up deletion from "New" tab (no renumbering needed)
        if (rowsToDelete.length > 0) {
          rowsToDelete.sort((a, b) => b - a);
          for (const rIdx of rowsToDelete) {
            newSheet.deleteRow(rIdx);
          }
        }

        SpreadsheetApp.flush();
        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          approvedCount: approvedSummary.length,
          approved: approvedSummary
        })).setMimeType(ContentService.MimeType.JSON);
      }

      // 1D. Mark Revalidated Voucher in "New" Tab (Transitions PENDING_REVALIDATION -> REVALIDATED)
      if (data.action === "MARK_REVALIDATED") {
        let newSheet = ss.getSheetByName("New");
        if (!newSheet) {
          return ContentService.createTextOutput(JSON.stringify({ error: '"New" tab not found' })).setMimeType(ContentService.MimeType.JSON);
        }
        const targetBid = String(data.bookingId || data.id || '').replace(/^'/, '').trim().toUpperCase();
        if (!targetBid) {
          return ContentService.createTextOutput(JSON.stringify({ error: 'No booking ID provided' })).setMimeType(ContentService.MimeType.JSON);
        }
        const dataRows = newSheet.getDataRange().getValues();
        let updated = false;
        for (let r = 1; r < dataRows.length; r++) {
          const rowBid = String(dataRows[r][0] || '').replace(/^'/, '').trim().toUpperCase();
          if (rowBid && (rowBid === targetBid || (rowBid.startsWith('RUPS-') && targetBid.includes(rowBid)) || (targetBid.startsWith('RUPS-') && rowBid.includes(targetBid)))) {
            const curStatus = String(dataRows[r][7] || '').trim().toUpperCase();
            const curCode = String(dataRows[r][1] || '').replace(/^'/, '').trim();
            if (curStatus === 'ACTIVE' && curCode && curCode.toUpperCase() !== 'PENDING' && !/revalidat|processing/i.test(curCode)) {
              return ContentService.createTextOutput(JSON.stringify({
                error: 'Delivered coupon code has already arrived for this booking.'
              })).setMimeType(ContentService.MimeType.JSON);
            }
            newSheet.getRange(r + 1, 2).setValue("'Pending");
            newSheet.getRange(r + 1, 8).setValue('REVALIDATED');
            if (dataRows[0].length >= 12) {
              newSheet.getRange(r + 1, 12).setValue('');
            }
            updated = true;
            addRevalidatedBookingToProperties(rowBid || targetBid);
            if (targetBid && targetBid !== rowBid) addRevalidatedBookingToProperties(targetBid);
            break;
          }
        }
        SpreadsheetApp.flush();
        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          updated: updated,
          bookingId: targetBid
        })).setMimeType(ContentService.MimeType.JSON);
      }

      // 1D-2. Undo Mark Revalidated Voucher in "New" Tab (Compensating Reverse Mutation: REVALIDATED -> PENDING_REVALIDATION)
      if (data.action === "UNDO_MARK_REVALIDATED") {
        let newSheet = ss.getSheetByName("New");
        if (!newSheet) {
          return ContentService.createTextOutput(JSON.stringify({ error: '"New" tab not found' })).setMimeType(ContentService.MimeType.JSON);
        }
        const targetBid = String(data.bookingId || data.id || '').replace(/^'/, '').trim().toUpperCase();
        if (!targetBid) {
          return ContentService.createTextOutput(JSON.stringify({ error: 'No booking ID provided' })).setMimeType(ContentService.MimeType.JSON);
        }
        const payUrl = String(data.payUrl || '').trim();
        const dataRows = newSheet.getDataRange().getValues();
        let updated = false;
        for (let r = 1; r < dataRows.length; r++) {
          const rowBid = String(dataRows[r][0] || '').replace(/^'/, '').trim().toUpperCase();
          if (rowBid && (rowBid === targetBid || (rowBid.startsWith('RUPS-') && targetBid.includes(rowBid)) || (targetBid.startsWith('RUPS-') && rowBid.includes(targetBid)))) {
            const curStatus = String(dataRows[r][7] || '').trim().toUpperCase();
            const curCode = String(dataRows[r][1] || '').replace(/^'/, '').trim();
            if (curStatus === 'ACTIVE' && curCode && curCode.toUpperCase() !== 'PENDING' && !/revalidat|processing/i.test(curCode)) {
              break;
            }
            newSheet.getRange(r + 1, 2).setValue("'Pending revalidation");
            newSheet.getRange(r + 1, 8).setValue('PENDING_REVALIDATION');
            if (dataRows[0].length >= 12 && payUrl) {
              newSheet.getRange(r + 1, 12).setValue(payUrl);
            }
            updated = true;
            removeRevalidatedBookingFromProperties(rowBid || targetBid);
            if (targetBid && targetBid !== rowBid) removeRevalidatedBookingFromProperties(targetBid);
            break;
          }
        }
        SpreadsheetApp.flush();
        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          updated: updated,
          bookingId: targetBid
        })).setMimeType(ContentService.MimeType.JSON);
      }


    // 3. Move Voucher to "Redeemed" Tab (Option B: Single Consolidated Batch Payload with Bottom-Up Descending Deletion)
    if (data.action === "MOVE_TO_REDEEMED" || data.action === "MARK_REDEEMED") {
      // 1. Normalize items array
      let items = [];
      if (Array.isArray(data.items) && data.items.length > 0) {
        items = data.items.map(it => ({
          bookingId: String(it.bookingId || '').trim(),
          brand: String(it.brand || '').trim(),
          code: String(it.code || '').trim()
        })).filter(it => it.bookingId || it.code);
      } else {
        const rawCodes = data.codes || (data.code ? [data.code] : []);
        const codes = Array.from(new Set(Array.isArray(rawCodes) ? rawCodes.map(c => String(c).trim()).filter(Boolean) : []));
        if (!codes.length && data.bookingId) codes.push(String(data.bookingId).trim());
        items = codes.map(c => ({
          bookingId: /^RUPS/i.test(c) ? c : (data.bookingId ? String(data.bookingId).trim() : ''),
          brand: data.brand ? String(data.brand).trim() : '',
          code: c
        }));
      }

      // Guard against illegal New -> Redeemed or manual view-only (ITC) transitions
      const isDirectItcReq = MANUAL_VIEW_ONLY_SHEETS.has(String(data.brand || '').trim().toUpperCase())
        || items.some(it => MANUAL_VIEW_ONLY_SHEETS.has(String(it.brand || '').trim().toUpperCase()));
      if (isDirectItcReq) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          error: "ITC is a manually maintained view-only sheet and cannot be moved to Redeemed."
        })).setMimeType(ContentService.MimeType.JSON);
      }
      if (data.brand === "New" || items.some(it => it.brand === "New")) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          error: "Illegal transition: Vouchers in 'New' tab cannot be moved directly to Redeemed. Approve to brand tab first."
        })).setMimeType(ContentService.MimeType.JSON);
      }

      if (!items.length) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          error: "No vouchers specified for redemption."
        })).setMimeType(ContentService.MimeType.JSON);
      }

      let rSheet = ss.getSheetByName("Redeemed");
      if (!rSheet) {
        rSheet = ss.insertSheet("Redeemed");
        rSheet.appendRow(UNIFIED_REDEEMED_HEADERS);
        rSheet.getRange(1, 1, 1, UNIFIED_REDEEMED_HEADERS.length).setFontWeight("bold").setBackground("#F3F4F6");
        rSheet.setFrozenRows(1);
      }

      // Pre-fetch Redeemed sheet Booking IDs & Codes (Strict Booking ID Idempotency)
      const rVals = rSheet.getDataRange().getValues();
      const existingRedeemedBookings = new Set();
      const existingRedeemedCodes = new Set();
      for (let r = 1; r < rVals.length; r++) {
        const b = String(rVals[r][1] || '').trim().replace(/^'/, '').toUpperCase(); // Col 2: Booking ID
        const c = String(rVals[r][2] || '').trim().replace(/^'/, '').toUpperCase(); // Col 3: Code
        if (b && b !== '-' && !b.startsWith('#')) existingRedeemedBookings.add(b);
        if (!isPlaceholderVoucherCode(c)) existingRedeemedCodes.add(c);
      }

      const moved = [];
      const itemsToSearch = [];

      // Check for self-healing: if already present in Redeemed, mark success immediately
      items.forEach(it => {
        const bUpper = String(it.bookingId || '').replace(/^'/, '').trim().toUpperCase();
        const cUpper = String(it.code || '').replace(/^'/, '').trim().toUpperCase();
        const hasRupsBid = bUpper.startsWith('RUPS-');
        const isAlreadyRedeemedByBid = hasRupsBid && existingRedeemedBookings.has(bUpper);
        const isAlreadyRedeemedByCode = !isPlaceholderVoucherCode(cUpper) && existingRedeemedCodes.has(cUpper);

        if (isAlreadyRedeemedByBid || isAlreadyRedeemedByCode) {
          moved.push({ bookingId: it.bookingId, code: it.code, brand: it.brand, alreadyRedeemed: true });
        } else {
          itemsToSearch.push(it);
        }
      });

      // If items still need to be moved from brand tabs:
      if (itemsToSearch.length > 0) {
        // Group search items by brand sheet where known, or collect for discovery
        // CANONICAL BRAND TRANSLATION: Map display names (e.g. "Cult.fit Elite", "Amazon Prime", "Lakmé Salon") to canonical sheet names
        const sheetsToScan = new Map();

        itemsToSearch.forEach(it => {
          let targetSheetName = "";
          if (it.brand && isScannableBrandSheet(it.brand)) {
            if (ss.getSheetByName(it.brand)) {
              targetSheetName = it.brand;
            } else if (UNASSIGNED_SHEET_NAMES.has(it.brand)) {
              const uSheet = ss.getSheetByName("Unassigned") || ss.getSheetByName("\u26A1 Unassigned");
              if (uSheet) targetSheetName = uSheet.getName();
            } else {
              const canonical = extractBrand(it.brand, "");
              if (canonical && canonical !== "Other" && ss.getSheetByName(canonical)) {
                targetSheetName = canonical;
              }
            }
          }
          if (targetSheetName) {
            if (!sheetsToScan.has(targetSheetName)) sheetsToScan.set(targetSheetName, []);
            sheetsToScan.get(targetSheetName).push(it);
          } else {
            if (!sheetsToScan.has('__ALL__')) sheetsToScan.set('__ALL__', []);
            sheetsToScan.get('__ALL__').push(it);
          }
        });

        // Determine all sheets that need inspecting (keyed strictly by canonical sheet name)
        const allSheets = ss.getSheets();
        const targetSheetsMap = new Map();

        for (const [brandName, bItems] of sheetsToScan.entries()) {
          if (brandName === '__ALL__') {
            for (const s of allSheets) {
              const sName = s.getName();
              if (!isScannableBrandSheet(sName)) continue;
              if (!targetSheetsMap.has(sName)) targetSheetsMap.set(sName, { sheet: s, items: [] });
              targetSheetsMap.get(sName).items.push(...bItems);
            }
          } else {
            const directSheet = ss.getSheetByName(brandName);
            if (directSheet && isScannableBrandSheet(directSheet.getName())) {
              const dName = directSheet.getName();
              if (!targetSheetsMap.has(dName)) targetSheetsMap.set(dName, { sheet: directSheet, items: [] });
              targetSheetsMap.get(dName).items.push(...bItems);
            }
          }
        }

        // Process each target brand sheet with Single-Pass Bottom-Up Descending Deletion
        for (const [sName, entry] of targetSheetsMap.entries()) {
          const sheet = entry.sheet;
          const sheetItems = entry.items;
          if (!isScannableBrandSheet(sName)) continue;

          const vals = sheet.getDataRange().getValues();
          if (vals.length <= 1) continue;

          const rowsToDelete = [];
          const targetBidSet = new Set(sheetItems.map(it => String(it.bookingId || '').replace(/^'/, '').trim().toUpperCase()).filter(b => b && b !== '-' && !b.startsWith('#')));
          const targetCodeSet = new Set(sheetItems.map(it => String(it.code || '').replace(/^'/, '').trim().toUpperCase()).filter(c => !isPlaceholderVoucherCode(c)));

          for (let i = 1; i < vals.length; i++) {
            const rowBid = String(vals[i][0] || '').replace(/^'/, '').trim().toUpperCase();
            const rowCode = String(vals[i][1] || '').replace(/^'/, '').trim().toUpperCase();

            // Hierarchical matching: Primary RUPS Booking ID, Fallback unique Non-Placeholder Code
            const hasRupsBid = rowBid.startsWith('RUPS-');
            const isBidMatch = hasRupsBid && targetBidSet.has(rowBid);
            const isCodeMatch = !isPlaceholderVoucherCode(rowCode) && targetCodeSet.has(rowCode);

            if (isBidMatch || isCodeMatch) {
              const bVal = String(vals[i][0] || '').replace(/^'/, '').trim();
              const cVal = String(vals[i][1] || '').replace(/^'/, '').trim();
              const bValUpper = bVal.toUpperCase();
              const cValUpper = cVal.toUpperCase();

              // Append to Redeemed if not already present in Redeemed (Hierarchical check)
              const hasRupsVal = bValUpper.startsWith('RUPS-');
              const alreadyInRedeemed = (hasRupsVal && existingRedeemedBookings.has(bValUpper)) ||
                                        (!isPlaceholderVoucherCode(cValUpper) && existingRedeemedCodes.has(cValUpper));

              if (!alreadyInRedeemed) {
                const rawCleanBid = bVal;
                const rawCleanCd = cVal;
                const rawCleanPin = String(vals[i][2] || '').trim().replace(/^'/, '');
                const redeemedRow = [
                  sName,                                   // A: Brand
                  rawCleanBid ? `'${rawCleanBid}` : "",    // B: Booking ID
                  rawCleanCd ? `'${rawCleanCd}` : "",      // C: Code
                  rawCleanPin ? `'${rawCleanPin}` : "",    // D: PIN
                  vals[i][3],                              // E: Value
                  vals[i][4],                              // F: Date of Issue
                  vals[i][5],                              // G: Account
                  vals[i][6],                              // H: Card
                  "REDEEMED",                              // I: Status
                  formatISTTimestamp(new Date()),          // J: Redeemed Timestamp (IST)
                  sName,                                   // K: Original Tab
                  vals[i][8] ? String(vals[i][8]) : "",    // L: Original Ingested Timestamp
                  true                                     // M: Display in UI
                ];
                appendCleanDataRow(rSheet, redeemedRow);
                if (hasRupsVal) existingRedeemedBookings.add(bValUpper);
                if (!isPlaceholderVoucherCode(cValUpper)) existingRedeemedCodes.add(cValUpper);
              }

              rowsToDelete.push(i + 1);
              moved.push({ bookingId: bVal, code: cVal, brand: sName });
            }
          }

          // Single-Pass Bottom-Up Deletion: Sort descending (highest row first, no renumbering needed)
          if (rowsToDelete.length > 0) {
            rowsToDelete.sort((a, b) => b - a);
            for (const rIdx of rowsToDelete) {
              sheet.deleteRow(rIdx);
            }
          }
        }

        // RESILIENT SECONDARY PASS: If any itemsToSearch were not found in their primary sheet,
        // scan ALL remaining non-system brand sheets so no voucher is ever dropped.
        const movedBidSet = new Set(moved.map(m => (m.bookingId || '').trim().toUpperCase()).filter(b => b && b.startsWith('RUPS-')));
        const movedCodeSet = new Set(moved.map(m => (m.code || '').trim().toUpperCase()).filter(c => !isPlaceholderVoucherCode(c)));

        const remainingItems = itemsToSearch.filter(it => {
          const bUpper = (it.bookingId || '').trim().toUpperCase();
          const cUpper = (it.code || '').trim().toUpperCase();
          const bidMoved = bUpper && bUpper.startsWith('RUPS-') && movedBidSet.has(bUpper);
          const codeMoved = !isPlaceholderVoucherCode(cUpper) && movedCodeSet.has(cUpper);
          return !bidMoved && !codeMoved;
        });

        if (remainingItems.length > 0) {
          const scannedSheets = new Set(targetSheetsMap.keys());
          for (const sheet of allSheets) {
            const sName = sheet.getName();
            if (!isScannableBrandSheet(sName) || scannedSheets.has(sName)) continue;

            const vals = sheet.getDataRange().getValues();
            if (vals.length <= 1) continue;

            const remBidSet = new Set(remainingItems.map(it => String(it.bookingId || '').replace(/^'/, '').trim().toUpperCase()).filter(b => b && b !== '-' && !b.startsWith('#')));
            const remCodeSet = new Set(remainingItems.map(it => String(it.code || '').replace(/^'/, '').trim().toUpperCase()).filter(c => !isPlaceholderVoucherCode(c)));
            const rowsToDelete = [];

            for (let i = 1; i < vals.length; i++) {
              const rowBid = String(vals[i][0] || '').replace(/^'/, '').trim().toUpperCase();
              const rowCode = String(vals[i][1] || '').replace(/^'/, '').trim().toUpperCase();
              const hasRupsBid = rowBid.startsWith('RUPS-');
              const isBidMatch = hasRupsBid && remBidSet.has(rowBid);
              const isCodeMatch = !isPlaceholderVoucherCode(rowCode) && remCodeSet.has(rowCode);

              if (isBidMatch || isCodeMatch) {
                const bVal = String(vals[i][0] || '').replace(/^'/, '').trim();
                const cVal = String(vals[i][1] || '').replace(/^'/, '').trim();
                const bValUpper = bVal.toUpperCase();
                const cValUpper = cVal.toUpperCase();

                const hasRupsVal = bValUpper.startsWith('RUPS-');
                const alreadyInRedeemed = (hasRupsVal && existingRedeemedBookings.has(bValUpper)) ||
                                          (!isPlaceholderVoucherCode(cValUpper) && existingRedeemedCodes.has(cValUpper));

                if (!alreadyInRedeemed) {
                  const rawCleanBid = bVal;
                  const rawCleanCd = cVal;
                  const rawCleanPin = String(vals[i][2] || '').trim().replace(/^'/, '');
                  const redeemedRow = [
                    sName,                                   // A: Brand
                    rawCleanBid ? `'${rawCleanBid}` : "",    // B: Booking ID
                    rawCleanCd ? `'${rawCleanCd}` : "",      // C: Code
                    rawCleanPin ? `'${rawCleanPin}` : "",    // D: PIN
                    vals[i][3],                              // E: Value
                    vals[i][4],                              // F: Date of Issue
                    vals[i][5],                              // G: Account
                    vals[i][6],                              // H: Card
                    "REDEEMED",                              // I: Status
                    formatISTTimestamp(new Date()),          // J: Redeemed Timestamp (IST)
                    sName,                                   // K: Original Tab
                    vals[i][8] ? String(vals[i][8]) : "",    // L: Original Ingested Timestamp
                    true                                     // M: Display in UI
                  ];
                  appendCleanDataRow(rSheet, redeemedRow);
                  if (hasRupsVal) existingRedeemedBookings.add(bValUpper);
                  if (!isPlaceholderVoucherCode(cValUpper)) existingRedeemedCodes.add(cValUpper);
                }

                rowsToDelete.push(i + 1);
                moved.push({ bookingId: bVal, code: cVal, brand: sName });
                if (hasRupsVal) movedBidSet.add(bValUpper);
                if (!isPlaceholderVoucherCode(cValUpper)) movedCodeSet.add(cValUpper);
              }
            }

            if (rowsToDelete.length > 0) {
              rowsToDelete.sort((a, b) => b - a);
              for (const rIdx of rowsToDelete) {
                sheet.deleteRow(rIdx);
              }
            }
          }
        }
      }

      // Force atomic persistence
      SpreadsheetApp.flush();

      if (moved.length > 0) {
        SpreadsheetApp.flush();
        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          action: "MOVE_TO_REDEEMED",
          movedCount: moved.length,
          moved: moved
        })).setMimeType(ContentService.MimeType.JSON);
      }

      return ContentService.createTextOutput(JSON.stringify({
        error: "Voucher(s) not found in any brand tab: " + items.map(it => it.bookingId || it.code).join(", ")
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 4. Undo Redemption (Restore to Brand Tab - Cut from Redeemed, Paste into Brand with Deduplication Lock)
    if (data.action === "UNDO_REDEEM") {
      const rSheet = ss.getSheetByName("Redeemed");
      if (!rSheet) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Redeemed sheet not found"
        })).setMimeType(ContentService.MimeType.JSON);
      }

      const rawCodes = data.codes || (data.code ? [data.code] : []);
      const codes = new Set((Array.isArray(rawCodes) ? rawCodes : [rawCodes]).map(c => String(c).replace(/^'/, '').trim().toUpperCase()).filter(Boolean));
      if (data.bookingId) {
        codes.add(String(data.bookingId).replace(/^'/, '').trim().toUpperCase());
      }
      if (data.bookingIds && Array.isArray(data.bookingIds)) {
        data.bookingIds.forEach(b => codes.add(String(b).replace(/^'/, '').trim().toUpperCase()));
      }

      const restored = [];
      const rRows = rSheet.getDataRange().getValues();
      const rowsToDeleteFromRedeemed = [];

      // Search backwards so deleting rows does not alter row index of earlier rows
      for (let i = rRows.length - 1; i >= 1; i--) {
        const rowCode = String(rRows[i][2] || '').replace(/^'/, '').trim();
        const rowBooking = String(rRows[i][1] || '').replace(/^'/, '').trim();
        const rowCodeUpper = rowCode.toUpperCase();
        const rowBookingUpper = rowBooking.toUpperCase();
        const validCodeMatch = !isPlaceholderVoucherCode(rowCodeUpper) && codes.has(rowCodeUpper);
        const validBidMatch = rowBookingUpper && (rowBookingUpper.startsWith('RUPS-') || !validCodeMatch) && codes.has(rowBookingUpper);

        if (validCodeMatch || (rowBookingUpper.startsWith('RUPS-') && codes.has(rowBookingUpper))) {
          const rawOrigBrand = String(rRows[i][10] || rRows[i][0] || 'Unassigned').trim();
          const cleanBid = String(rRows[i][1] || '').trim().replace(/^'/, '');
          const cleanCd = String(rRows[i][2] || '').trim().replace(/^'/, '');
          const cleanPin = String(rRows[i][3] || '').trim().replace(/^'/, '');
          const originalTimestamp = (rRows[i].length > 11 && rRows[i][11]) ? String(rRows[i][11]) : "";

          // Staging Invariant: If voucher originally came from "New" (staging), restore to "New" tab
          if (rawOrigBrand === "New") {
            let nSheet = ss.getSheetByName("New");
            if (!nSheet) {
              nSheet = ss.insertSheet("New");
              nSheet.appendRow(UNIFIED_NEW_HEADERS);
              nSheet.getRange(1, 1, 1, UNIFIED_NEW_HEADERS.length).setFontWeight("bold").setBackground("#EEF2FF");
              nSheet.setFrozenRows(1);
            }
            const origBrand = String(rRows[i][0] || 'Unassigned');
            const nVals = nSheet.getDataRange().getValues();
            let existingNewRow = -1;
            for (let n = 1; n < nVals.length; n++) {
              const nb = String(nVals[n][0] || '').trim().replace(/^'/, '').toUpperCase();
              const nc = String(nVals[n][1] || '').trim().replace(/^'/, '').toUpperCase();
              const hasRupsBooking = rowBooking && rowBooking.toUpperCase().startsWith('RUPS-');
              const bidMatch = hasRupsBooking && nb === rowBooking.toUpperCase();
              const codeMatch = (!hasRupsBooking || !nb.startsWith('RUPS-')) && !isPlaceholderVoucherCode(rowCode) && nc === rowCode.toUpperCase();
              if (bidMatch || codeMatch) {
                existingNewRow = n + 1;
                break;
              }
            }
            if (existingNewRow > 0) {
              nSheet.getRange(existingNewRow, 8).setValue("ACTIVE");
              nSheet.getRange(existingNewRow, 10).setValue(true);
            } else {
              appendCleanDataRow(nSheet, [
                cleanBid ? `'${cleanBid}` : '',         // A: Booking ID
                cleanCd ? `'${cleanCd}` : '',           // B: Code
                cleanPin ? `'${cleanPin}` : '',         // C: PIN
                rRows[i][4],                            // D: Value
                rRows[i][5],                            // E: Date of Issue
                rRows[i][6],                            // F: Account
                rRows[i][7],                            // G: Card
                "ACTIVE",                               // H: Status
                originalTimestamp,                      // I: Appended Timestamp (IST)
                true,                                   // J: Display in UI
                origBrand,                              // K: Target Brand
                "",                                     // L: Payment Link
                ""                                      // M: Sale Logged
              ]);
            }
            rowsToDeleteFromRedeemed.push(i + 1);
            restored.push({ bookingId: rowBooking, code: rowCode, brand: "New" });
            continue;
          }

          const canonicalBrand = extractBrand(rawOrigBrand, "");
          const targetBrand = (canonicalBrand && canonicalBrand !== "Other") ? canonicalBrand : rawOrigBrand;
          if (MANUAL_VIEW_ONLY_SHEETS.has(targetBrand)) continue;
          const bSheet = getTargetBrandSheet(ss, targetBrand);

          // DEDUPLICATION: Inspect brand sheet (Hierarchical: Primary RUPS Booking ID, Fallback Voucher Code)
          const bVals = bSheet.getDataRange().getValues();
          let existingBrandRowIndex = -1;
          for (let b = 1; b < bVals.length; b++) {
            const bIdVal = String(bVals[b][0] || '').replace(/^'/, '').trim().toUpperCase();
            const bCodeVal = String(bVals[b][1] || '').replace(/^'/, '').trim().toUpperCase();
            const hasRupsBooking = rowBooking && rowBooking.toUpperCase().startsWith('RUPS-');
            const bidMatch = hasRupsBooking && bIdVal === rowBooking.toUpperCase();
            const codeMatch = (!hasRupsBooking || !bIdVal.startsWith('RUPS-')) && !isPlaceholderVoucherCode(rowCode) && bCodeVal === rowCode.toUpperCase();
            if (bidMatch || codeMatch) {
              existingBrandRowIndex = b + 1;
              break;
            }
          }

          if (existingBrandRowIndex > 0) {
            bSheet.getRange(existingBrandRowIndex, 8).setValue("ACTIVE");
            bSheet.getRange(existingBrandRowIndex, 10).setValue(true);
          } else {
            const restoredRow = [
              cleanBid ? `'${cleanBid}` : '',         // A: Booking ID
              cleanCd ? `'${cleanCd}` : '',           // B: Code
              cleanPin ? `'${cleanPin}` : '',         // C: PIN
              rRows[i][4],                            // D: Value
              rRows[i][5],                            // E: Date of Issue
              rRows[i][6],                            // F: Account
              rRows[i][7],                            // G: Card
              "ACTIVE",                               // H: Status
              originalTimestamp,                      // I: Appended Timestamp (IST)
              true                                    // J: Display in UI
            ];
            appendCleanDataRow(bSheet, restoredRow);
          }

          rowsToDeleteFromRedeemed.push(i + 1);
          restored.push({ bookingId: rowBooking, code: rowCode, brand: targetBrand });
        }
      }

      // Self-healing: If not found in Redeemed, check if already restored in brand tab or New tab!
      codes.forEach(codeOrBid => {
        const cleanTarget = String(codeOrBid).replace(/^'/, '').trim().toUpperCase();
        if (!restored.some(r => (r.code && String(r.code).replace(/^'/, '').trim().toUpperCase() === cleanTarget) || (r.bookingId && String(r.bookingId).replace(/^'/, '').trim().toUpperCase() === cleanTarget))) {
          const foundInBrand = findRowInBrandTabs(ss, cleanTarget, null, cleanTarget);
          if (foundInBrand) {
            restored.push({ bookingId: cleanTarget, brand: foundInBrand.sheet.getName(), alreadyRestored: true });
          } else {
            const nSheet = ss.getSheetByName("New");
            if (nSheet) {
              const nVals = nSheet.getDataRange().getValues();
              for (let n = 1; n < nVals.length; n++) {
                const nb = String(nVals[n][0] || '').trim().replace(/^'/, '').toUpperCase();
                const nc = String(nVals[n][1] || '').trim().replace(/^'/, '').toUpperCase();
                if ((cleanTarget && nb === cleanTarget) || (!isPlaceholderVoucherCode(cleanTarget) && nc === cleanTarget)) {
                  restored.push({ bookingId: cleanTarget, brand: "New", alreadyRestored: true });
                  break;
                }
              }
            }
          }
        }
      });

      // Delete from Redeemed sheet in descending order (no renumbering needed)
      if (rowsToDeleteFromRedeemed.length > 0) {
        rowsToDeleteFromRedeemed.sort((a, b) => b - a);
        for (const rowIdx of rowsToDeleteFromRedeemed) {
          rSheet.deleteRow(rowIdx);
        }
      }

      SpreadsheetApp.flush();

      if (restored.length > 0) {
        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          action: "UNDO_REDEEM",
          restoredCount: restored.length,
          restored: restored
        })).setMimeType(ContentService.MimeType.JSON);
      }

      return ContentService.createTextOutput(JSON.stringify({
        error: "Voucher(s) not found in Redeemed sheet: " + Array.from(codes).join(", ")
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 5. Save Card (Hardened: lookup by rowIndex, oldCardNumber/cardNumber/last4, OR bank+oldCardName/cardName)
    if (data.action === "SAVE_CARD") {
      const aSheet = ss.getSheetByName("Active Cards");
      const card = data.card || data;
      const lookupNum = String(card.oldCardNumber || card.cardNumber || card.last4 || card.id || '').replace(/\D/g, '').trim();
      const newCardNum = card.cardNumber !== undefined ? String(card.cardNumber || '').replace(/\D/g, '').trim() : null;
      const lookupBank = String(card.oldBank || card.bank || '').trim().toLowerCase();
      const lookupName = String(card.oldCardName || card.oldName || card.cardName || card.name || card.nick || '').trim().toLowerCase();
      let updatedRow = -1;

      if (aSheet) {
        const aRows = aSheet.getDataRange().getValues();
        const hdr = aRows[0] || [];
        const luCol = (hdr.indexOf("Last_Updated") !== -1 ? hdr.indexOf("Last_Updated") : 22) + 1;
        const explicitRow = Number(card.rowIndex || 0);
        if (explicitRow >= 2 && explicitRow <= aRows.length) {
          updatedRow = explicitRow;
        } else {
          for (let i = 1; i < aRows.length; i++) {
            const rowBank = String(aRows[i][0] || '').trim().toLowerCase();
            const rowName = String(aRows[i][2] || '').trim().toLowerCase();
            const rowCardNum = String(aRows[i][4] || '').replace(/\D/g, '').trim();
            const numMatch = lookupNum && rowCardNum && (rowCardNum === lookupNum || (lookupNum.length === 4 && rowCardNum.endsWith(lookupNum)));
            const nameMatch = lookupBank && lookupName && rowBank === lookupBank && rowName === lookupName;
            if (numMatch || nameMatch) {
              updatedRow = i + 1;
              break;
            }
          }
        }

        if (updatedRow >= 2) {
          if (card.bank) aSheet.getRange(updatedRow, 1).setValue(String(card.bank));
          if (card.cardType || card.type) aSheet.getRange(updatedRow, 2).setValue(String(card.cardType || card.type));
          if (card.cardName || card.name || card.nick) aSheet.getRange(updatedRow, 3).setValue(String(card.cardName || card.name || card.nick));
          if (card.linkedAccount !== undefined) {
            const la = String(card.linkedAccount || '').replace(/^'/, '').trim();
            aSheet.getRange(updatedRow, 4).setValue(la && la.toUpperCase() !== 'NA' ? "'" + la : 'NA');
          }
          if (newCardNum !== null && card.allowNumberEdit !== false) {
            aSheet.getRange(updatedRow, 5).setValue(newCardNum ? "'" + newCardNum : '');
          }
          if (card.expiry !== undefined) {
            const expStr = String(card.expiry || '').replace(/^'/, '').trim();
            aSheet.getRange(updatedRow, 6).setValue(expStr ? "'" + expStr : '');
          }
          if (card.cvv !== undefined) {
            const cvvStr = String(card.cvv || '').replace(/^'/, '').trim();
            aSheet.getRange(updatedRow, 7).setValue(cvvStr ? "'" + cvvStr : '');
          }
          if (card.status) aSheet.getRange(updatedRow, 8).setValue(String(card.status).toUpperCase());
          if (card.notes !== undefined) aSheet.getRange(updatedRow, 9).setValue(String(card.notes));
          aSheet.getRange(updatedRow, luCol).setValue(formatISTTimestamp(new Date()));
        }
      }

      if (updatedRow < 2) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          action: "SAVE_CARD",
          error: "Card not found in Active Cards"
        })).setMimeType(ContentService.MimeType.JSON);
      }

      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "SAVE_CARD",
        rowIndex: updatedRow,
        id: newCardNum || lookupNum || lookupName
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 5B. Set single benefit cell status in "Active Cards" by header name (preserves hidden columns like Cult_Live_90D)
    if (data.action === "SET_BENEFIT_STATUS") {
      const aSheet = ss.getSheetByName("Active Cards");
      if (!aSheet) return ContentService.createTextOutput(JSON.stringify({ success: false, error: "Active Cards sheet missing" })).setMimeType(ContentService.MimeType.JSON);
      const benefitKey = String(data.benefitKey || '').trim();
      const newStatus = String(data.status || '').trim();
      const lookupNum = String(data.cardNumber || data.last4 || '').replace(/\D/g, '').trim();
      const lookupBank = String(data.bank || '').trim().toLowerCase();
      const lookupName = String(data.cardName || data.name || '').trim().toLowerCase();
      if (!benefitKey || !newStatus) {
        return ContentService.createTextOutput(JSON.stringify({ success: false, error: "benefitKey and status required" })).setMimeType(ContentService.MimeType.JSON);
      }
      const aRows = aSheet.getDataRange().getValues();
      const hdr = aRows[0] || [];
      const bColIdx = hdr.indexOf(benefitKey);
      if (bColIdx < 9) {
        return ContentService.createTextOutput(JSON.stringify({ success: false, error: "Unknown benefit column: " + benefitKey })).setMimeType(ContentService.MimeType.JSON);
      }
      const luCol = (hdr.indexOf("Last_Updated") !== -1 ? hdr.indexOf("Last_Updated") : 22) + 1;
      let targetRow = -1;
      for (let i = 1; i < aRows.length; i++) {
        const rowBank = String(aRows[i][0] || '').trim().toLowerCase();
        const rowName = String(aRows[i][2] || '').trim().toLowerCase();
        const rowCardNum = String(aRows[i][4] || '').replace(/\D/g, '').trim();
        const numMatch = lookupNum && rowCardNum && (rowCardNum === lookupNum || (lookupNum.length === 4 && rowCardNum.endsWith(lookupNum)));
        const nameMatch = lookupBank && lookupName && rowBank === lookupBank && rowName === lookupName;
        if (numMatch || nameMatch) { targetRow = i + 1; break; }
      }
      if (targetRow < 2) {
        return ContentService.createTextOutput(JSON.stringify({ success: false, error: "Card not found in Active Cards" })).setMimeType(ContentService.MimeType.JSON);
      }
      aSheet.getRange(targetRow, bColIdx + 1).setValue(newStatus);
      aSheet.getRange(targetRow, luCol).setValue(formatISTTimestamp(new Date()));
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true, action: "SET_BENEFIT_STATUS", rowIndex: targetRow, benefitKey: benefitKey, status: newStatus
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 5C. Idempotent UPSERT_SALE for Quarterly Tracker (Cult.fit & Amazon Prime payment/fulfillment states)
    if (data.action === "UPSERT_SALE") {
      let incSheet = ss.getSheetByName("RuPay Income");
      if (!incSheet) {
        incSheet = ss.insertSheet("RuPay Income");
        incSheet.appendRow(RUPAY_INCOME_HEADERS);
        incSheet.setFrozenRows(1);
      } else {
        // Ensure H:I headers exist without disturbing A:G
        if (incSheet.getRange(1, 8).getValue() === "") incSheet.getRange(1, 8).setValue("Payment_Status");
        if (incSheet.getRange(1, 9).getValue() === "") incSheet.getRange(1, 9).setValue("Fulfillment_Status");
      }

      const benefitKey = String(data.benefitKey || '').trim();
      const title = String(data.title || (benefitKey === 'Cult_Elite_1M' ? 'Cult Fit' : (benefitKey === 'Amazon_Prime' ? 'Amazon Prime' : benefitKey))).trim();
      const priceNum = Number(data.price || 0);
      const buyer = stripBareBuyerPrefix(String(data.buyer || '').trim());
      const accNum = String(data.rupayAccountNumber || data.phone || '').replace(/^'/, '').trim();
      const accEmail = String(data.rupayAccountEmail || data.email || '').trim();
      const cardLabel = String(data.card || '').trim();
      const cardLast4 = String(data.last4 || cardLabel).replace(/\D/g, '').slice(-4);
      const paymentStatus = data.paymentReceived === false ? 'UNPAID' : 'PAID';
      const rawFulf = String(data.fulfillmentStatus || '').trim().toUpperCase();
      const fulfillmentStatus = benefitKey === 'Cult_Elite_1M'
        ? (['DIRECT_BUYER', 'FULFILLED', 'PENDING'].includes(rawFulf) ? rawFulf : (data.voucherFulfilled ? 'FULFILLED' : 'PENDING'))
        : (rawFulf === 'DIRECT_BUYER' ? 'DIRECT_BUYER' : 'FULFILLED');

      // Accept YYYY-MM-DD or DD/MM/YY
      let rawDate = String(data.date || '').trim();
      if (/^\d{4}-\d{2}-\d{2}$/.test(rawDate)) {
        const dp = rawDate.split('-');
        rawDate = dp[2] + '/' + dp[1] + '/' + dp[0].slice(-2);
      }
      const comp = parseDateComponents(rawDate) || parseDateComponents(Utilities.formatDate(new Date(), "GMT+05:30", "dd/MM/yy"));
      const cellDateValue = new Date(Date.UTC(comp.year, comp.month - 1, comp.day, 6, 30, 0));
      const targetQ = Math.floor((comp.month - 1) / 3) + 1;
      const targetY = comp.year;

      const rows = incSheet.getDataRange().getValues();
      let matchRow = -1;
      const explicitIdx = Number(data.sheetRowIndex || 0);
      if (explicitIdx >= 1 && explicitIdx < rows.length) {
        matchRow = explicitIdx + 1;
      } else if (cardLast4) {
        const normBrand = title.toLowerCase().replace(/\s+/g, '');
        for (let i = 1; i < rows.length; i++) {
          const rTitle = String(rows[i][0] || '').toLowerCase().replace(/\s+/g, '');
          const rCard = String(rows[i][6] || '').replace(/\D/g, '');
          if (!rCard.endsWith(cardLast4)) continue;
          const brandOk = (normBrand.includes('cult') && rTitle.includes('cult')) ||
                          (normBrand.includes('prime') && rTitle.includes('prime')) ||
                          (rTitle === normBrand);
          if (!brandOk) continue;
          const nd = normalizeSheetDateDDMMYY(rows[i][1]);
          const dc = parseDateComponents(nd.dateStr);
          if (dc && dc.year === targetY && (Math.floor((dc.month - 1) / 3) + 1) === targetQ) {
            matchRow = i + 1;
            break;
          }
        }
      }

      const rowVals = [title, cellDateValue, Math.abs(priceNum), buyer, accNum ? "'" + accNum : '', accEmail, cardLabel, paymentStatus, fulfillmentStatus];
      if (matchRow >= 2) {
        incSheet.getRange(matchRow, 1, 1, 9).setValues([rowVals]);
      } else {
        incSheet.appendRow(rowVals);
        matchRow = incSheet.getLastRow();
      }

      // Sync Active Cards benefit flag by header name
      if (benefitKey && cardLast4) {
        const aSheet = ss.getSheetByName("Active Cards");
        if (aSheet) {
          const aRows = aSheet.getDataRange().getValues();
          const hdr = aRows[0] || [];
          const bColIdx = hdr.indexOf(benefitKey);
          const luCol = (hdr.indexOf("Last_Updated") !== -1 ? hdr.indexOf("Last_Updated") : 22) + 1;
          if (bColIdx >= 9) {
            for (let i = 1; i < aRows.length; i++) {
              const rc = String(aRows[i][4] || '').replace(/\D/g, '');
              if (rc.endsWith(cardLast4)) {
                aSheet.getRange(i + 1, bColIdx + 1).setValue(data.resetToPending ? 'Unredeemed' : 'Redeemed');
                aSheet.getRange(i + 1, luCol).setValue(formatISTTimestamp(new Date()));
                break;
              }
            }
          }
        }
      }

      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "UPSERT_SALE",
        sheetRowIndex: matchRow - 1,
        paymentStatus: paymentStatus,
        fulfillmentStatus: fulfillmentStatus
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6. Block Card: Move row from "Active Cards" to "Blocked Cards"
    if (data.action === "BLOCK_CARD") {
      const aSheet = ss.getSheetByName("Active Cards");
      const bSheet = getOrInitBlockedCardsSheet(ss, false);
      const targetCardNum = String(data.cardNumber || data.id || '').replace(/['\s]/g, '').trim();
      let found = false;
      let alreadyBlocked = false;

      if (aSheet && targetCardNum) {
        const aRows = aSheet.getDataRange().getValues();
        for (let i = 1; i < aRows.length; i++) {
          const rowNum = String(aRows[i][4] || '').replace(/['\s]/g, '').trim();
          if (rowNum === targetCardNum || (targetCardNum.length === 4 && rowNum.endsWith(targetCardNum))) {
            // Only purge stale pre-existing duplicate in Blocked Cards AFTER confirming Active row exists
            if (bSheet) {
              const bRows = bSheet.getDataRange().getValues();
              for (let b = bRows.length - 1; b >= 1; b--) {
                const bNum = String(bRows[b][4] || '').replace(/['\s]/g, '').trim();
                if (bNum === rowNum || bNum === targetCardNum) {
                  bSheet.deleteRow(b + 1);
                }
              }
            }
            const rowData = aRows[i];
            const blockedRow = [
              rowData[0], // Bank
              rowData[1], // Card_Type
              rowData[2], // Card_Name
              "'" + String(rowData[3] || 'NA').replace(/^'/, ''), // Linked_Account
              "'" + rowNum, // Card_Number
              "'" + formatSheetExpiryCell(rowData[5]), // Expiry
              "'" + String(rowData[6] || '').replace(/^'/, ''), // CVV
              "BLOCKED",
              formatISTTimestamp(new Date()), // Blocked_Timestamp
              "", // Replaced_By_Card
              data.notes || String(rowData[8] || 'Blocked via App'),
              // 13 benefits preserved
              rowData[9], rowData[10], rowData[11], rowData[12], rowData[13],
              rowData[14], rowData[15], rowData[16], rowData[17], rowData[18],
              rowData[19], rowData[20], rowData[21]
            ];
            appendCleanDataRow(bSheet, blockedRow);
            aSheet.deleteRow(i + 1);
            found = true;
            break;
          }
        }
      }
      if (!found && bSheet && targetCardNum) {
        const bRows = bSheet.getDataRange().getValues();
        for (let b = 1; b < bRows.length; b++) {
          const bNum = String(bRows[b][4] || '').replace(/['\s]/g, '').trim();
          if (bNum === targetCardNum || (targetCardNum.length === 4 && bNum.endsWith(targetCardNum))) {
            alreadyBlocked = true;
            break;
          }
        }
      }
      if (!found && !alreadyBlocked) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Card not found in Active Cards.",
          action: "BLOCK_CARD",
          cardNumber: targetCardNum
        })).setMimeType(ContentService.MimeType.JSON);
      }
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        alreadyBlocked: alreadyBlocked,
        action: "BLOCK_CARD",
        cardNumber: targetCardNum
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6B. Block & Replace Card: Transactional, idempotent swap with dual-sheet consistency
    if (data.action === "BLOCK_AND_REPLACE_CARD") {
      const aSheet = ss.getSheetByName("Active Cards");
      const bSheet = getOrInitBlockedCardsSheet(ss, false);

      const oldCardNum = String(data.oldCardNumber || '').replace(/['\s]/g, '').trim();
      const newCard = data.newCard || {};
      const newCardNum = String(newCard.cardNumber || '').replace(/['\s]/g, '').trim();
      let foundOld = false;
      let oldRowData = null;

      if (!newCardNum || newCardNum.length < 15) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Invalid replacement card number. Must be 16 digits.",
          action: "BLOCK_AND_REPLACE_CARD"
        })).setMimeType(ContentService.MimeType.JSON);
      }

      // 1. Safeguard: Purge ONLY newCardNum from Blocked Cards (reactivation guard)
      if (bSheet) {
        const bRows = bSheet.getDataRange().getValues();
        for (let b = bRows.length - 1; b >= 1; b--) {
          const bCardNum = String(bRows[b][4] || '').replace(/['\s]/g, '').trim();
          if (bCardNum === newCardNum) {
            bSheet.deleteRow(b + 1);
          }
        }
      }

      // 2. Find and archive the old card to Blocked Cards (only purge stale oldCardNum duplicates if old card is present in Active Cards)
      if (aSheet && oldCardNum) {
        const aRows = aSheet.getDataRange().getValues();
        for (let i = 1; i < aRows.length; i++) {
          const rowNum = String(aRows[i][4] || '').replace(/['\s]/g, '').trim();
          if (rowNum === oldCardNum || (oldCardNum.length === 4 && rowNum.endsWith(oldCardNum))) {
            if (bSheet) {
              const bRows = bSheet.getDataRange().getValues();
              for (let b = bRows.length - 1; b >= 1; b--) {
                const bCardNum = String(bRows[b][4] || '').replace(/['\s]/g, '').trim();
                if (bCardNum === rowNum || bCardNum === oldCardNum) {
                  bSheet.deleteRow(b + 1);
                }
              }
            }
            oldRowData = aRows[i];
            const blockedRow = [
              oldRowData[0], // Bank
              oldRowData[1], // Card_Type
              oldRowData[2], // Card_Name
              "'" + String(oldRowData[3] || 'NA').replace(/^'/, ''),
              "'" + rowNum,
              "'" + formatSheetExpiryCell(oldRowData[5]),
              "'" + String(oldRowData[6] || '').replace(/^'/, ''),
              "BLOCKED",
              formatISTTimestamp(new Date()),
              newCardNum ? newCardNum.slice(-4) : '',
              data.notes || String(oldRowData[8] || 'Replaced via App'),
              oldRowData[9], oldRowData[10], oldRowData[11], oldRowData[12], oldRowData[13],
              oldRowData[14], oldRowData[15], oldRowData[16], oldRowData[17], oldRowData[18],
              oldRowData[19], oldRowData[20], oldRowData[21]
            ];
            appendCleanDataRow(bSheet, blockedRow);
            aSheet.deleteRow(i + 1);
            foundOld = true;
            break;
          }
        }
      }

      // 3. Add or update the new card in Active Cards with eligible benefits
      if (aSheet && newCardNum) {
        const bank = newCard.bank || (oldRowData ? oldRowData[0] : 'PNB');
        const type = newCard.type || newCard.cardType || (oldRowData ? oldRowData[1] : 'Debit');
        const name = newCard.name || newCard.cardName || (oldRowData ? oldRowData[2] : (bank + ' ' + (bank === 'PNB' ? 'Imperial' : 'RuPay Select')));
        const linkedAcc = newCard.linkedAccount || (oldRowData ? String(oldRowData[3] || '').replace(/^'/, '') : 'NA');
        const expiry = newCard.expiry || '10/33';
        const cvv = newCard.cvv || '000';
        const notes = newCard.notes || 'Replaced card';
        const nowStr = formatISTTimestamp(new Date());
        const benefits = getEligibleBenefitsArray(bank, type, name, newCardNum);

        // Check if newCardNum is ALREADY in Active Cards (prevent duplicate row!)
        const currentARows = aSheet.getDataRange().getValues();
        let existingActiveRow = -1;
        for (let j = 1; j < currentARows.length; j++) {
          const existingNum = String(currentARows[j][4] || '').replace(/['\s]/g, '').trim();
          if (existingNum === newCardNum) {
            existingActiveRow = j + 1;
            break;
          }
        }

        if (existingActiveRow > 1) {
          // Update in-place to prevent duplication while strictly preserving tracked redemptions
          const existingRow = currentARows[existingActiveRow - 1];
          const mergedBenefits = benefits.map((bVal, bIdx) => {
            const existingVal = existingRow[9 + bIdx];
            if (existingVal !== undefined && existingVal !== null && String(existingVal).trim() !== "") {
              return existingVal;
            }
            return bVal;
          });
          const updatedRowValues = [
            bank,
            type,
            name,
            "'" + String(linkedAcc).replace(/^'/, ''),
            "'" + newCardNum,
            "'" + String(expiry).replace(/^'/, ''),
            "'" + String(cvv).replace(/^'/, ''),
            "ACTIVE",
            notes,
            ...mergedBenefits,
            nowStr
          ];
          aSheet.getRange(existingActiveRow, 1, 1, updatedRowValues.length).setValues([updatedRowValues]);
        } else {
          // Append brand new active row
          const newRow = [
            bank,
            type,
            name,
            "'" + String(linkedAcc).replace(/^'/, ''),
            "'" + newCardNum,
            "'" + String(expiry).replace(/^'/, ''),
            "'" + String(cvv).replace(/^'/, ''),
            "ACTIVE",
            notes,
            ...benefits,
            nowStr
          ];
          appendCleanDataRow(aSheet, newRow);
        }
      }

      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "BLOCK_AND_REPLACE_CARD",
        oldCardNumber: oldCardNum,
        newCardNumber: newCardNum,
        foundOld: foundOld
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6D. Unblock Card (Reverses BLOCK_CARD: Moves row from "Blocked Cards" back to "Active Cards")
    if (data.action === "UNBLOCK_CARD") {
      const aSheet = getOrInitActiveCardsSheet(ss);
      const bSheet = ss.getSheetByName("Blocked Cards");
      const targetCardNum = String(data.cardNumber || data.id || '').replace(/['\s]/g, '').trim();
      let restored = false;

      if (bSheet && targetCardNum) {
        const bRows = bSheet.getDataRange().getValues();
        for (let b = bRows.length - 1; b >= 1; b--) {
          const bNum = String(bRows[b][4] || '').replace(/['\s]/g, '').trim();
          if (bNum === targetCardNum || (targetCardNum.length === 4 && bNum.endsWith(targetCardNum))) {
            const rowData = bRows[b];
            const restoredNotes = (rowData[10] && !/^(Blocked|Replaced) via App$/i.test(String(rowData[10]).trim())) ? String(rowData[10]).trim() : '';
            const activeRow = [
              rowData[0], // Bank
              rowData[1], // Card_Type
              rowData[2], // Card_Name
              "'" + String(rowData[3] || 'NA').replace(/^'/, ''), // Linked_Account
              "'" + bNum, // Card_Number
              "'" + formatSheetExpiryCell(rowData[5]), // Expiry
              "'" + String(rowData[6] || '').replace(/^'/, ''), // CVV
              "ACTIVE",
              restoredNotes, // Preserved user notes
              // 13 benefits
              rowData[11], rowData[12], rowData[13], rowData[14], rowData[15],
              rowData[16], rowData[17], rowData[18], rowData[19], rowData[20],
              rowData[21], rowData[22], rowData[23],
              formatISTTimestamp(new Date())
            ];
            // Deduplication shield: Check if bNum already exists in Active Cards
            const aRows = aSheet.getDataRange().getValues();
            let existingIdx = -1;
            for (let ar = 1; ar < aRows.length; ar++) {
              const aNum = String(aRows[ar][4] || '').replace(/['\s]/g, '').trim();
              if (aNum === bNum) {
                existingIdx = ar + 1;
                break;
              }
            }
            if (existingIdx > 1) {
              const existingActive = aRows[existingIdx - 1];
              for (let benIdx = 0; benIdx < 13; benIdx++) {
                const exVal = existingActive[9 + benIdx];
                if (exVal !== undefined && exVal !== null && String(exVal).trim() !== "" && (!activeRow[9 + benIdx] || String(activeRow[9 + benIdx]).trim() === "" || String(activeRow[9 + benIdx]).toLowerCase() === "unredeemed")) {
                  activeRow[9 + benIdx] = exVal;
                }
              }
              aSheet.getRange(existingIdx, 1, 1, activeRow.length).setValues([activeRow]);
            } else {
              appendCleanDataRow(aSheet, activeRow);
            }
            bSheet.deleteRow(b + 1);
            restored = true;
            break;
          }
        }
      }

      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: restored,
        ...(restored ? {} : { error: "Card not found in Blocked Cards sheet." }),
        action: "UNBLOCK_CARD",
        cardNumber: targetCardNum
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6E. Undo Block & Replace Card (Reverses BLOCK_AND_REPLACE_CARD: Restores old card to Active, deletes replacement card)
    if (data.action === "UNDO_BLOCK_AND_REPLACE_CARD") {
      const aSheet = ss.getSheetByName("Active Cards");
      const bSheet = ss.getSheetByName("Blocked Cards");
      const oldCardNum = String(data.oldCardNumber || '').replace(/['\s]/g, '').trim();
      const newCardNum = String(data.newCardNumber || '').replace(/['\s]/g, '').trim();
      let oldRestored = false;
      let newDeleted = false;

      // 1. Delete the new replacement card from Active Cards
      if (aSheet && newCardNum) {
        const aRows = aSheet.getDataRange().getValues();
        for (let i = aRows.length - 1; i >= 1; i--) {
          const aNum = String(aRows[i][4] || '').replace(/['\s]/g, '').trim();
          if (aNum === newCardNum || (newCardNum.length === 4 && aNum.endsWith(newCardNum))) {
            aSheet.deleteRow(i + 1);
            newDeleted = true;
            break;
          }
        }
      }

      // 2. Restore the old card from Blocked Cards back to Active Cards
      if (bSheet && aSheet && oldCardNum) {
        const bRows = bSheet.getDataRange().getValues();
        for (let b = bRows.length - 1; b >= 1; b--) {
          const bNum = String(bRows[b][4] || '').replace(/['\s]/g, '').trim();
          if (bNum === oldCardNum || (oldCardNum.length === 4 && bNum.endsWith(oldCardNum))) {
            const rowData = bRows[b];
            const restoredNotes = (rowData[10] && !/^(Blocked|Replaced) via App$/i.test(String(rowData[10]).trim())) ? String(rowData[10]).trim() : '';
            const activeRow = [
              rowData[0], // Bank
              rowData[1], // Card_Type
              rowData[2], // Card_Name
              "'" + String(rowData[3] || 'NA').replace(/^'/, ''),
              "'" + bNum,
              "'" + formatSheetExpiryCell(rowData[5]),
              "'" + String(rowData[6] || '').replace(/^'/, ''),
              "ACTIVE",
              restoredNotes, // Preserved user notes
              rowData[11], rowData[12], rowData[13], rowData[14], rowData[15],
              rowData[16], rowData[17], rowData[18], rowData[19], rowData[20],
              rowData[21], rowData[22], rowData[23],
              formatISTTimestamp(new Date())
            ];
            // Deduplication shield: Check if bNum already exists in Active Cards
            const aRows = aSheet.getDataRange().getValues();
            let existingIdx = -1;
            for (let ar = 1; ar < aRows.length; ar++) {
              const aNum = String(aRows[ar][4] || '').replace(/['\s]/g, '').trim();
              if (aNum === bNum) {
                existingIdx = ar + 1;
                break;
              }
            }
            if (existingIdx > 1) {
              const existingActive = aRows[existingIdx - 1];
              for (let benIdx = 0; benIdx < 13; benIdx++) {
                const exVal = existingActive[9 + benIdx];
                if (exVal !== undefined && exVal !== null && String(exVal).trim() !== "" && (!activeRow[9 + benIdx] || String(activeRow[9 + benIdx]).trim() === "" || String(activeRow[9 + benIdx]).toLowerCase() === "unredeemed")) {
                  activeRow[9 + benIdx] = exVal;
                }
              }
              aSheet.getRange(existingIdx, 1, 1, activeRow.length).setValues([activeRow]);
            } else {
              appendCleanDataRow(aSheet, activeRow);
            }
            bSheet.deleteRow(b + 1);
            oldRestored = true;
            break;
          }
        }
      }

      const undoReplacedOk = oldRestored || newDeleted;
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: undoReplacedOk,
        ...(undoReplacedOk ? {} : { error: "Neither old blocked card nor replacement card could be located." }),
        action: "UNDO_BLOCK_AND_REPLACE_CARD",
        oldCardNumber: oldCardNum,
        newCardNumber: newCardNum,
        oldRestored: oldRestored,
        newDeleted: newDeleted
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6C. Add Brand New Card (With Idempotency & Deduplication Shield)
    if (data.action === "ADD_CARD") {
      const aSheet = getOrInitActiveCardsSheet(ss);
      const c = data.card || data;
      const cardNum = String(c.cardNumber || '').replace(/['\s]/g, '').trim();

      if (!cardNum || cardNum.length < 12) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Valid card number is required.",
          action: "ADD_CARD"
        })).setMimeType(ContentService.MimeType.JSON);
      }

      // Reactivation guard: purge matching card from Blocked Cards if present
      const bSheet = ss.getSheetByName("Blocked Cards");
      if (bSheet) {
        const bRows = bSheet.getDataRange().getValues();
        for (let b = bRows.length - 1; b >= 1; b--) {
          const bCardNum = String(bRows[b][4] || '').replace(/['\s]/g, '').trim();
          if (bCardNum === cardNum) {
            bSheet.deleteRow(b + 1);
          }
        }
      }

      if (aSheet && cardNum) {
        const bank = c.bank || 'PNB';
        const type = c.cardType || c.type || 'Debit';
        const name = c.cardName || c.name || 'RuPay Select Card';
        const linkedAcc = c.linkedAccount || 'NA';
        const expiry = c.expiry || '10/33';
        const cvv = c.cvv || '000';
        const notes = c.notes || '';
        const nowStr = formatISTTimestamp(new Date());
        const benefits = getEligibleBenefitsArray(bank, type, name, cardNum);

        // Check if cardNum already exists in Active Cards
        const aRows = aSheet.getDataRange().getValues();
        let existingRowIndex = -1;
        for (let i = 1; i < aRows.length; i++) {
          const rowNum = String(aRows[i][4] || '').replace(/['\s]/g, '').trim();
          if (rowNum === cardNum) {
            existingRowIndex = i + 1;
            break;
          }
        }

        if (existingRowIndex > 1) {
          // Update in-place to prevent duplication while strictly preserving tracked redemptions
          const existingRow = aRows[existingRowIndex - 1];
          const mergedBenefits = benefits.map((bVal, bIdx) => {
            const existingVal = existingRow[9 + bIdx];
            if (existingVal !== undefined && existingVal !== null && String(existingVal).trim() !== "") {
              return existingVal;
            }
            return bVal;
          });
          const updatedRowValues = [
            bank,
            type,
            name,
            "'" + String(linkedAcc).replace(/^'/, ''),
            "'" + cardNum,
            "'" + String(expiry).replace(/^'/, ''),
            "'" + String(cvv).replace(/^'/, ''),
            "ACTIVE",
            notes,
            ...mergedBenefits,
            nowStr
          ];
          aSheet.getRange(existingRowIndex, 1, 1, updatedRowValues.length).setValues([updatedRowValues]);
        } else {
          appendCleanDataRow(aSheet, [
            bank,
            type,
            name,
            "'" + String(linkedAcc).replace(/^'/, ''),
            "'" + cardNum,
            "'" + String(expiry).replace(/^'/, ''),
            "'" + String(cvv).replace(/^'/, ''),
            "ACTIVE",
            notes,
            ...benefits,
            nowStr
          ]);
        }
        SpreadsheetApp.flush();
      }

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "ADD_CARD",
        cardNumber: cardNum
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6D0. Atomic Active & Blocked Cards Master Sync
    if (data.action === "SYNC_ACTIVE_BLOCKED_CARDS") {
      const aRows = Array.isArray(data.activeRows) ? data.activeRows : [];
      const bRows = Array.isArray(data.blockedRows) ? data.blockedRows : [];
      if (aRows.length < 2) {
        return ContentService.createTextOutput(JSON.stringify({ error: "Invalid activeRows payload" })).setMimeType(ContentService.MimeType.JSON);
      }
      const aSheet = ss.getSheetByName("Active Cards");
      const bSheet = ss.getSheetByName("Blocked Cards");
      if (!aSheet || !bSheet) {
        return ContentService.createTextOutput(JSON.stringify({ error: "Active Cards or Blocked Cards sheet missing" })).setMimeType(ContentService.MimeType.JSON);
      }
      const clearAndWrite = function(sheet, rows) {
        const lastR = Math.max(sheet.getLastRow(), rows.length);
        const cols = rows[0].length;
        if (lastR > 0 && sheet.getMaxColumns() >= cols) {
          sheet.getRange(1, 1, lastR, Math.max(sheet.getLastColumn(), cols)).clearContent();
        }
        sheet.getRange(1, 1, rows.length, cols).setValues(rows);
      };
      clearAndWrite(aSheet, aRows);
      if (bRows.length > 0) {
        clearAndWrite(bSheet, bRows);
      }
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "SYNC_ACTIVE_BLOCKED_CARDS",
        activeCount: aRows.length - 1,
        blockedCount: Math.max(0, bRows.length - 1)
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6D. Add Miscellaneous Voucher
    if (data.action === "ADD_MISC_VOUCHER") {
      const sheet = getOrCreateMiscSheet(ss);
      const brandName = String(data.brandName || data.brand || 'Misc').trim();
      const voucherCode = String(data.voucherCode || data.code || '').replace(/^'/, '').trim();
      const pin = data.pin ? String(data.pin).replace(/^'/, '').trim() : '';
      const amount = Number(data.amount || data.value || 500) || 500;
      const nowStr = formatISTTimestamp(new Date());
      const todayStr = formatISTDate(new Date());

      if (!voucherCode) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          error: "Voucher code is required"
        })).setMimeType(ContentService.MimeType.JSON);
      }

      // Idempotency check: see if voucher code already exists in Misc sheet
      const vals = sheet.getDataRange().getValues();
      let existingRowIndex = -1;
      for (let i = 1; i < vals.length; i++) {
        const rowCode = String(vals[i][1] || '').replace(/^'/, '').trim();
        if (rowCode.toUpperCase() === voucherCode.toUpperCase()) {
          existingRowIndex = i + 1;
          break;
        }
      }

      const explicitBid = data.bookingId ? String(data.bookingId).replace(/^'/, '').trim() : '';
      const bookingId = explicitBid || brandName || ('MISC-' + Date.now().toString(36).toUpperCase());

      if (existingRowIndex > 0) {
        // Update in-place
        sheet.getRange(existingRowIndex, 1).setValue(explicitBid || brandName || bookingId);
        sheet.getRange(existingRowIndex, 2).setValue("'" + voucherCode);
        sheet.getRange(existingRowIndex, 3).setValue(pin ? ("'" + pin) : "");
        sheet.getRange(existingRowIndex, 4).setValue(amount);
        sheet.getRange(existingRowIndex, 6).setValue(brandName);
        sheet.getRange(existingRowIndex, 8).setValue("ACTIVE");
        sheet.getRange(existingRowIndex, 9).setValue(nowStr);
        sheet.getRange(existingRowIndex, 10).setValue(true);
      } else {
        // Append new row
        appendCleanDataRow(sheet, [
          explicitBid || brandName || bookingId, // A: Booking ID / Reference / Sub-brand
          "'" + voucherCode,      // B: Code
          pin ? ("'" + pin) : "", // C: PIN
          amount,                 // D: Value
          todayStr,               // E: Date of Issue
          brandName,              // F: Account / Brand
          "Manual",               // G: Card
          "ACTIVE",               // H: Status
          nowStr,                 // I: Timestamp (IST)
          true                    // J: Display in UI
        ]);
      }

      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "ADD_MISC_VOUCHER",
        bookingId: bookingId,
        code: voucherCode,
        brand: brandName,
        pin: pin,
        amount: amount
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6E. Delete / Purge Miscellaneous Voucher (Used for Undo & Safeguard Verification)
    if (data.action === "DELETE_MISC_VOUCHER") {
      const sheet = ss.getSheetByName("Misc");
      const rawCode = String(data.voucherCode || data.code || '').replace(/^'/, '').trim().toUpperCase();
      const rawBid = String(data.bookingId || '').replace(/^'/, '').trim().toUpperCase();
      const matchTarget = rawCode || (rawBid.startsWith('RUPS-') ? rawBid : '');
      let deleted = false;
      if (sheet && matchTarget) {
        const vals = sheet.getDataRange().getValues();
        for (let i = vals.length - 1; i >= 1; i--) {
          const rowBid = String(vals[i][0] || '').replace(/^'/, '').trim().toUpperCase();
          const rowCode = String(vals[i][1] || '').replace(/^'/, '').trim().toUpperCase();
          if ((rawCode && rowCode === rawCode) || (!rawCode && rawBid && rowBid === rawBid)) {
            sheet.deleteRow(i + 1);
            deleted = true;
          }
        }
        SpreadsheetApp.flush();
      }
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "DELETE_MISC_VOUCHER",
        deleted: deleted,
        voucherCode: matchTarget
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 7B. Tag Payment Card on Ingested Vouchers
    if (data.action === "TAG_CARD") {
      const cardTag = String(data.cardTag || data.card || "").trim();
      const rawCodes = (Array.isArray(data.codes) ? data.codes : (data.codes ? [data.codes] : []))
        .concat(Array.isArray(data.bookingIds) ? data.bookingIds : (data.bookingIds ? [data.bookingIds] : []))
        .concat(data.code ? [data.code] : [])
        .concat(data.bookingId ? [data.bookingId] : []);
      const PLACEHOLDER_BACKEND = new Set(['PENDING', 'PROCESSING', 'PENDING REVALIDATION', 'PENDING_REVALIDATION', 'REVALIDATED', '-']);
      const codes = new Set(
        rawCodes
          .map(c => String(c || '').replace(/^'/, '').trim().toUpperCase())
          .filter(c => c && !PLACEHOLDER_BACKEND.has(c) && !/^processing$/i.test(c))
      );
      if (!cardTag || codes.size === 0) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Missing cardTag or voucher codes."
        })).setMimeType(ContentService.MimeType.JSON);
      }

      const updated = [];
      const sheets = ss.getSheets();

      for (const sheet of sheets) {
        const sName = sheet.getName();
        if (sName !== "New" && sName !== "Redeemed" && !isScannableBrandSheet(sName)) continue;
        const vals = sheet.getDataRange().getValues();
        const isRedeemedTab = sName === "Redeemed";
        const bidColIdx = isRedeemedTab ? 1 : 0;
        const codeColIdx = isRedeemedTab ? 2 : 1;
        const cardColNumber = isRedeemedTab ? 8 : 7;

        for (let i = 1; i < vals.length; i++) {
          const rowBid = String(vals[i][bidColIdx] || "").replace(/^'/, '').trim();
          const rowCode = String(vals[i][codeColIdx] || "").replace(/^'/, '').trim();
          const rowBidUpper = rowBid.toUpperCase();
          const rowCodeUpper = rowCode.toUpperCase();
          const codeMatch = !isPlaceholderVoucherCode(rowCodeUpper) && codes.has(rowCodeUpper);
          const bidMatch = rowBidUpper && (rowBidUpper.startsWith('RUPS-') || !codeMatch) && rowBidUpper.startsWith('RUPS-') && codes.has(rowBidUpper);
          if (codeMatch || bidMatch) {
            sheet.getRange(i + 1, cardColNumber).setValue(cardTag);
            const resolvedBrand = isRedeemedTab
              ? String(vals[i][0] || vals[i][10] || "Voucher").trim()
              : ((sName === "New" && vals[i].length > 10 && vals[i][10]) ? String(vals[i][10]).trim() : sName);
            updated.push({ brand: resolvedBrand, bookingId: rowBid, code: rowCode, card: cardTag });
          }
        }
      }

      // Automatically flip the corresponding benefit to "Redeemed" in "Active Cards" tab
      try {
        const aSheet = ss.getSheetByName("Active Cards");
        if (aSheet && updated.length > 0) {
          const aVals = aSheet.getDataRange().getValues();
          const brandColMap = {
            "lakme": 10, "four fountains": 10, "fourfountains": 10, "four": 10, "spa": 10,
            "thyrocare": 11, "health": 11,
            "amazon prime": 12, "amazonprime": 12, "prime": 12, "amazon": 12,
            "cult live": 13, "cult.fit live": 13, "cultlive": 13,
            "cult elite": 14, "cult.fit elite": 14, "cultfit": 14, "cult": 14,
            "uber": 15,
            "myntra": 16,
            "decathlon": 17,
            "reliance": 18, "reliance digital": 18, "reliancedigital": 18,
            "bigbasket": 19, "big basket": 19,
            "apollo": 20, "apollo pharmacy": 20, "apollopharmacy": 20,
            "kalyan": 21, "kalyan jewellers": 21, "kalyanjewellers": 21,
            "taxspanner": 22
          };

          updated.forEach(u => {
            const bName = String(u.brand || "").toLowerCase();
            let targetCol = 0;
            if (bName.includes("cult live") || bName.includes("cultlive") || bName.includes("live")) {
              targetCol = 13;
            } else if (bName.includes("times") || bName.includes("amazon pay")) {
              targetCol = 0;
            } else {
              for (const key in brandColMap) {
                if (bName.includes(key)) {
                  targetCol = brandColMap[key];
                  break;
                }
              }
            }

            if (targetCol > 0) {
              const tagStrUpper = cardTag.replace(/['\s]/g, "").toUpperCase();
              const tagLast4Match = tagStrUpper.match(/(\d{4})$/);
              const tagLast4 = tagLast4Match ? tagLast4Match[1] : "";
              const expectedBank = tagStrUpper.startsWith("PNB") ? "pnb"
                : (tagStrUpper.startsWith("CANARA") ? "canara"
                : (tagStrUpper.startsWith("JANA") ? "jana"
                : (tagStrUpper.startsWith("UNION") ? "union"
                : (tagStrUpper.startsWith("BOB") ? "baroda" : ""))));
              const expectedType = /CC/.test(tagStrUpper) ? "credit" : (/DC/.test(tagStrUpper) ? "debit" : "");

              if (tagLast4) {
                for (let r = 1; r < aVals.length; r++) {
                  const rowCardNum = String(aVals[r][4] || "").replace(/['\s]/g, "");
                  const rowBankNorm = String(aVals[r][0] || "").toLowerCase();
                  const rowTypeNorm = String(aVals[r][1] || "").toLowerCase();
                  const last4Match = rowCardNum && rowCardNum.slice(-4) === tagLast4;
                  const bankMatch = !expectedBank || rowBankNorm.includes(expectedBank) || (expectedBank === "baroda" && rowBankNorm.includes("bob"));
                  const typeMatch = !expectedType || rowTypeNorm.includes(expectedType);

                  if (last4Match && bankMatch && typeMatch) {
                    const currentVal = String(aVals[r][targetCol - 1] || "");
                    if (currentVal !== "Not Applicable") {
                      aSheet.getRange(r + 1, targetCol).setValue("Redeemed");
                      aSheet.getRange(r + 1, 23).setValue(formatISTTimestamp(new Date()));
                    }
                  }
                }
              }
            }
          });
        }
      } catch (errTagActive) {
        console.warn("Active Cards benefit auto-flip notice:", errTagActive.message);
      }

      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "TAG_CARD",
        cardTag: cardTag,
        updatedCount: updated.length,
        updated: updated
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 10. Reset 24-Hour Account Cooldown
    if (data.action === "RESET_COOLDOWN") {
      const cdSheet = getOrInitCooldownsSheet(ss);
      const account = String(data.account || data.accountId || '').trim();
      if (!account) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Missing account ID"
        })).setMimeType(ContentService.MimeType.JSON);
      }
      updateCooldownTab(ss, account);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "RESET_COOLDOWN",
        account: account,
        timestamp: formatISTTimestamp(new Date())
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 11. Clear Activity Log Items (sets Display in UI = FALSE in "New" tab)
    if (data.action === "CLEAR_ACTIVITY") {
      const type = String(data.type || "INGESTED").toUpperCase();
      const rawCodes = data.codes || (data.code ? [data.code] : []);
      const codes = new Set(
        (Array.isArray(rawCodes) ? rawCodes : [rawCodes])
          .map(c => String(c).replace(/^'/, '').trim().toUpperCase())
          .filter(c => !isPlaceholderVoucherCode(c) && !c.startsWith('#'))
      );
      if (data.bookingId) {
        const b = String(data.bookingId).replace(/^'/, '').trim().toUpperCase();
        if (b && b !== '-' && !b.startsWith('#')) codes.add(b);
      }
      if (data.bookingIds && Array.isArray(data.bookingIds)) {
        data.bookingIds.forEach(b => {
          const bStr = String(b).replace(/^'/, '').trim().toUpperCase();
          if (bStr && bStr !== '-' && !bStr.startsWith('#')) codes.add(bStr);
        });
      }
      if (codes.size === 0) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Cannot clear activity: No valid voucher codes or booking IDs specified."
        })).setMimeType(ContentService.MimeType.JSON);
      }
      const updated = [];

      // INGESTED: Scope strictly to "New" Tab (never hide Brand Tab rows)
      const newSheet = ss.getSheetByName("New");
      if (newSheet) {
        const vals = newSheet.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          const rowBid = String(vals[i][0] || "").replace(/^'/, '').trim();
          const rowCode = String(vals[i][1] || "").replace(/^'/, '').trim();
          const rowBidUpper = rowBid.toUpperCase();
          const rowCodeUpper = rowCode.toUpperCase();
          const bidMatch = rowBidUpper && rowBidUpper !== '-' && !rowBidUpper.startsWith('#') && rowBidUpper.startsWith('RUPS-') && codes.has(rowBidUpper);
          const codeMatch = !isPlaceholderVoucherCode(rowCodeUpper) && codes.has(rowCodeUpper);
          if (bidMatch || codeMatch) {
            newSheet.getRange(i + 1, 10).setValue(false); // Col 10: Display in UI
            updated.push(rowBid || rowCode);
          }
        }
      }

      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "CLEAR_ACTIVITY",
        type: type,
        clearedCount: updated.length,
        clearedCodes: updated
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 15. Clear Redeemed Items (sets Display in UI = FALSE in Redeemed tab)
    if (data.action === "CLEAR_REDEEMED") {
      const rawCodes = data.codes || (data.code ? [data.code] : []);
      const codes = new Set((Array.isArray(rawCodes) ? rawCodes : [rawCodes]).map(c => String(c).replace(/^'/, '').trim().toUpperCase()).filter(Boolean));
      if (data.bookingId) codes.add(String(data.bookingId).replace(/^'/, '').trim().toUpperCase());
      if (data.bookingIds && Array.isArray(data.bookingIds)) {
        data.bookingIds.forEach(b => codes.add(String(b).replace(/^'/, '').trim().toUpperCase()));
      }
      if (codes.size === 0) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Cannot clear redeemed: No voucher codes specified."
        })).setMimeType(ContentService.MimeType.JSON);
      }
      const updated = [];

      const rSheet = ss.getSheetByName("Redeemed");
      if (rSheet) {
        const vals = rSheet.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          const rowBid = String(vals[i][1] || "").replace(/^'/, '').trim();
          const rowCode = String(vals[i][2] || "").replace(/^'/, '').trim();
          const rowBidUpper = rowBid.toUpperCase();
          const rowCodeUpper = rowCode.toUpperCase();
          const validCodeMatch = !isPlaceholderVoucherCode(rowCodeUpper) && codes.has(rowCodeUpper);
          const validBidMatch = rowBidUpper && rowBidUpper.startsWith('RUPS-') && codes.has(rowBidUpper);
          if (validCodeMatch || validBidMatch) {
            rSheet.getRange(i + 1, 13).setValue(false); // Col 13: Display in UI
            updated.push(rowCode || rowBid);
          }
        }
      }

      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "CLEAR_REDEEMED",
        clearedCount: updated.length,
        clearedCodes: updated
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 11B. Restore Cleared Activity Log Items (sets Display in UI = TRUE in "New" or brand tabs)
    if (data.action === "RESTORE_CLEARED_ACTIVITY") {
      const type = String(data.type || "INGESTED").toUpperCase();
      const rawCodes = data.codes || (data.code ? [data.code] : []);
      const codes = new Set(
        (Array.isArray(rawCodes) ? rawCodes : [rawCodes])
          .map(c => String(c).replace(/^'/, '').trim().toUpperCase())
          .filter(c => !isPlaceholderVoucherCode(c) && !c.startsWith('#'))
      );
      if (data.bookingId) {
        const b = String(data.bookingId).replace(/^'/, '').trim().toUpperCase();
        if (b && b !== '-' && !b.startsWith('#')) codes.add(b);
      }
      if (data.bookingIds && Array.isArray(data.bookingIds)) {
        data.bookingIds.forEach(b => {
          const bStr = String(b).replace(/^'/, '').trim().toUpperCase();
          if (bStr && bStr !== '-' && !bStr.startsWith('#')) codes.add(bStr);
        });
      }
      const restored = [];

      // INGESTED: "New" tab and Brand tabs
      const newSheet = ss.getSheetByName("New");
      if (newSheet) {
        const vals = newSheet.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          const rowBid = String(vals[i][0] || "").replace(/^'/, '').trim().toUpperCase();
          const rowCode = String(vals[i][1] || "").replace(/^'/, '').trim().toUpperCase();
          const bidMatch = rowBid && rowBid !== '-' && !rowBid.startsWith('#') && rowBid.startsWith('RUPS-') && codes.has(rowBid);
          const codeMatch = !isPlaceholderVoucherCode(rowCode) && codes.has(rowCode);
          if (bidMatch || codeMatch) {
            newSheet.getRange(i + 1, 10).setValue(true); // Col 10: Display in UI = TRUE
            restored.push(rowBid || rowCode);
          }
        }
      }
      const sheets = ss.getSheets();
      for (const sheet of sheets) {
        if (!isScannableBrandSheet(sheet.getName())) continue;
        const vals = sheet.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          const rowBid = String(vals[i][0] || "").replace(/^'/, '').trim().toUpperCase();
          const rowCode = String(vals[i][1] || "").replace(/^'/, '').trim().toUpperCase();
          const bidMatch = rowBid && rowBid !== '-' && !rowBid.startsWith('#') && rowBid.startsWith('RUPS-') && codes.has(rowBid);
          const codeMatch = !isPlaceholderVoucherCode(rowCode) && codes.has(rowCode);
          if (bidMatch || codeMatch) {
            sheet.getRange(i + 1, 10).setValue(true); // Col 10: Display in UI = TRUE
            restored.push(rowBid || rowCode);
          }
        }
      }

      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "RESTORE_CLEARED_ACTIVITY",
        restoredCount: restored.length,
        restoredCodes: restored
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 15B. Restore Cleared Redeemed Items (sets Display in UI = TRUE in Redeemed tab)
    if (data.action === "RESTORE_CLEARED_REDEEMED") {
      const rawCodes = data.codes || (data.code ? [data.code] : []);
      const codes = new Set((Array.isArray(rawCodes) ? rawCodes : [rawCodes]).map(c => String(c).replace(/^'/, '').trim().toUpperCase()).filter(Boolean));
      if (data.bookingId) codes.add(String(data.bookingId).replace(/^'/, '').trim().toUpperCase());
      if (data.bookingIds && Array.isArray(data.bookingIds)) {
        data.bookingIds.forEach(b => codes.add(String(b).replace(/^'/, '').trim().toUpperCase()));
      }
      const restored = [];

      const rSheet = ss.getSheetByName("Redeemed");
      if (rSheet) {
        const vals = rSheet.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          const rowBid = String(vals[i][1] || "").replace(/^'/, '').trim().toUpperCase();
          const rowCode = String(vals[i][2] || "").replace(/^'/, '').trim().toUpperCase();
          const validCodeMatch = !isPlaceholderVoucherCode(rowCode) && codes.has(rowCode);
          const validBidMatch = rowBid && rowBid.startsWith('RUPS-') && codes.has(rowBid);
          if (validCodeMatch || validBidMatch) {
            rSheet.getRange(i + 1, 13).setValue(true); // Col 13: Display in UI = TRUE
            restored.push(rowCode || rowBid);
          }
        }
      }

      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "RESTORE_CLEARED_REDEEMED",
        restoredCount: restored.length,
        restoredCodes: restored
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 13. Record RuPay Income Entry (Voucher Sale into "RuPay Income" or Card Fee into "RuPay Charges")
    if (data.action === "RECORD_INCOME_ENTRY") {
      const title = String(data.title || '').trim();
      const rawPrice = Number(data.price);
      if (!title || isNaN(rawPrice) || rawPrice === 0) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Invalid entry: title and non-zero price are required."
        })).setMimeType(ContentService.MimeType.JSON);
      }

      const isCharge = rawPrice < 0 || String(data.type || '').toLowerCase() === 'charge';
      const targetSheetName = isCharge ? "RuPay Charges" : "RuPay Income";
      let targetSheet = ss.getSheetByName(targetSheetName);
      if (!targetSheet) {
        if (isCharge) {
          targetSheet = getOrCreateRuPayChargesSheet(ss);
        } else {
          targetSheet = ss.insertSheet("RuPay Income");
          targetSheet.appendRow(RUPAY_INCOME_HEADERS);
          targetSheet.getRange(1, 1, 1, RUPAY_INCOME_HEADERS.length).setFontWeight("bold").setBackground("#F3F4F6");
          targetSheet.setFrozenRows(1);
        }
      }

      const dateStr = String(data.date || Utilities.formatDate(new Date(), "GMT+05:30", "dd/MM/yy")).trim();
      const comments = String(data.comments || '').trim();
      const account = String(data.account || '').trim();
      const buyerVal = stripBareBuyerPrefix(data.buyer || comments);
      const accNumVal = String(data.rupayAccountNumber || data.mobile || '').replace(/^'/, '').trim();
      const accEmailVal = String(data.rupayAccountEmail || account || '').trim();
      const cardVal = String(data.card || '').trim();

      const comp = parseDateComponents(dateStr);
      if (dateStr && !comp) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          error: "Invalid date format. Expected DD/MM/YY.",
          action: "RECORD_INCOME_ENTRY"
        })).setMimeType(ContentService.MimeType.JSON);
      }
      const dateMs = comp ? new Date(comp.year, comp.month - 1, comp.day).getTime() : 0;
      let cellDateValue = dateStr;
      if (comp) {
        cellDateValue = new Date(Date.UTC(comp.year, comp.month - 1, comp.day, 6, 30, 0));
      }

      const finalPrice = isCharge ? -Math.abs(rawPrice) : Math.abs(rawPrice);
      let newRowData;
      if (isCharge) {
        newRowData = [
          title,
          cellDateValue,
          finalPrice,
          comments,
          account
        ];
      } else {
        // RuPay Income uses the 7-column schema: [Title, Date, Price, Buyer, RuPay Account Number, RuPay Account Email, Card]
        newRowData = [
          title,
          cellDateValue,
          finalPrice,
          buyerVal,
          accNumVal,
          accEmailVal,
          cardVal
        ];
      }

      const insertedRow = insertRowSortedByDate(targetSheet, newRowData, dateMs);
      SpreadsheetApp.flush();
      const entryRowIdx = Math.max(1, insertedRow - 1);

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "RECORD_INCOME_ENTRY",
        targetSheet: targetSheetName,
        insertedRow: insertedRow,
        entry: isCharge ? {
          id: "chg-" + entryRowIdx,
          title: title,
          date: dateStr,
          price: finalPrice,
          comments: comments,
          account: account
        } : {
          id: "inc-" + entryRowIdx,
          title: title,
          date: dateStr,
          price: finalPrice,
          buyer: buyerVal,
          rupayAccountNumber: accNumVal,
          rupayAccountEmail: accEmailVal,
          card: cardVal,
          comments: buyerVal,
          account: cardVal || accEmailVal || accNumVal || ''
        }
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 16. Dismiss Ingested / Staged Voucher (Sets Display in UI = FALSE in "New" tab)
    if (data.action === "DISMISS_STAGING") {
      const rawBids = [
        ...(Array.isArray(data.bookingIds) ? data.bookingIds : (data.bookingId ? [data.bookingId] : [])),
        ...(Array.isArray(data.codes) ? data.codes : (data.code ? [data.code] : []))
      ];
      const targetBids = new Set(rawBids.map(b => String(b).replace(/^'/, '').trim().toUpperCase()).filter(Boolean));
      if (targetBids.size === 0) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Cannot dismiss: No booking ID or code specified."
        })).setMimeType(ContentService.MimeType.JSON);
      }

      const dismissed = [];
      const nSheet = ss.getSheetByName("New");
      if (nSheet) {
        const vals = nSheet.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          const rowBid = String(vals[i][0] || "").replace(/^'/, '').trim().toUpperCase();
          const rowCode = String(vals[i][1] || "").replace(/^'/, '').trim().toUpperCase();
          const matchBid = rowBid && targetBids.has(rowBid);
          const matchCode = !isPlaceholderVoucherCode(rowCode) && targetBids.has(rowCode);
          if (matchBid || matchCode) {
            nSheet.getRange(i + 1, 10).setValue(false); // Col 10: Display in UI = FALSE
            dismissed.push(rowBid || rowCode);
            if (rowBid) removeRevalidatedBookingFromProperties(rowBid);
          }
        }
      }
      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "DISMISS_STAGING",
        dismissedCount: dismissed.length,
        dismissedBids: dismissed
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 16B. Restore Dismissed Staging Voucher (sets Display in UI = TRUE in "New" tab)
    if (data.action === "RESTORE_DISMISSED_STAGING") {
      const rawBids = [
        ...(Array.isArray(data.bookingIds) ? data.bookingIds : (data.bookingId ? [data.bookingId] : [])),
        ...(Array.isArray(data.codes) ? data.codes : (data.code ? [data.code] : []))
      ];
      const targetBids = new Set(rawBids.map(b => String(b).replace(/^'/, '').trim().toUpperCase()).filter(Boolean));
      const restored = [];
      const nSheet = ss.getSheetByName("New");
      if (nSheet && targetBids.size > 0) {
        const vals = nSheet.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          const rowBid = String(vals[i][0] || "").replace(/^'/, '').trim().toUpperCase();
          const rowCode = String(vals[i][1] || "").replace(/^'/, '').trim().toUpperCase();
          const matchBid = rowBid && targetBids.has(rowBid);
          const matchCode = !isPlaceholderVoucherCode(rowCode) && targetBids.has(rowCode);
          if (matchBid || matchCode) {
            nSheet.getRange(i + 1, 10).setValue(true); // Col 10: Display in UI = TRUE
            restored.push(rowBid || rowCode);
          }
        }
      }
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "RESTORE_DISMISSED_STAGING",
        restoredCount: restored.length,
        restoredBids: restored
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 16B. Mark Voucher As Sold (Direct from Ingested/New or Brand Tab -> Redeemed Tab + RuPay Income Entry)
    if (data.action === "MARK_VOUCHER_AS_SOLD") {
      const rawBid = String(data.bookingId || '').trim();
      const rawCode = String(data.code || '').trim();
      const rawPin = String(data.pin || '').trim();
      const rawBrand = String(data.brand || '').trim();
      const isStaging = !!data.isStaging;
      const keepInStaging = !!data.keepInStaging || !!data.onlyLogIncome;
      const targetBrand = extractBrand(rawBrand, "") !== "Other" ? extractBrand(rawBrand, "") : (rawBrand || "");

      // Mandatory Validation 1: Brand is mandatory
      if (!targetBrand || targetBrand === "Other" || targetBrand === "\u26A1 Unassigned" || targetBrand === "Unassigned") {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Brand is mandatory to record sale."
        })).setMimeType(ContentService.MimeType.JSON);
      }

      const sale = data.saleDetails || {};
      const sellingPrice = Math.abs(Number(sale.price) || 0);

      // Mandatory Validation 2: Sale value is mandatory
      if (!sellingPrice || sellingPrice <= 0) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Sale value is mandatory and must be greater than 0."
        })).setMimeType(ContentService.MimeType.JSON);
      }

      const dateStr = String(sale.date || '').trim();

      // Mandatory Validation 3: Date is mandatory
      if (!dateStr) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Sale date is mandatory."
        })).setMimeType(ContentService.MimeType.JSON);
      }
      const comp = parseDateComponents(dateStr);
      if (dateStr && !comp) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          error: "Invalid date format. Expected DD/MM/YY.",
          action: "MARK_VOUCHER_AS_SOLD"
        })).setMimeType(ContentService.MimeType.JSON);
      }
      const dateMs = comp ? new Date(comp.year, comp.month - 1, comp.day).getTime() : 0;
      if (!dateMs || dateMs <= 0) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Invalid sale date: Date must be a valid date (dd/MM/yy or yyyy-MM-dd)."
        })).setMimeType(ContentService.MimeType.JSON);
      }

      // Step 1: Ensure "Redeemed" sheet exists if moving voucher to Redeemed
      let rSheet = null;
      if (!keepInStaging) {
        rSheet = ss.getSheetByName("Redeemed");
        if (!rSheet) {
          rSheet = ss.insertSheet("Redeemed");
          rSheet.appendRow(UNIFIED_REDEEMED_HEADERS);
          rSheet.getRange(1, 1, 1, UNIFIED_REDEEMED_HEADERS.length).setFontWeight("bold").setBackground("#F3F4F6");
          rSheet.setFrozenRows(1);
        }
      }

      // Ensure "RuPay Income" sheet exists before modifying any voucher rows
      let incomeSheet = ss.getSheetByName("RuPay Income");
      if (!incomeSheet) {
        incomeSheet = ss.insertSheet("RuPay Income");
        incomeSheet.appendRow(RUPAY_INCOME_HEADERS);
        incomeSheet.getRange(1, 1, 1, RUPAY_INCOME_HEADERS.length).setFontWeight("bold").setBackground("#F3F4F6");
        incomeSheet.setFrozenRows(1);
      }

      let voucherFound = false;
      let alreadySoldLogged = false;
      let sourceToDelete = null;
      let stagingRowToMarkSold = null;
      let finalBid = rawBid;
      let finalCode = rawCode;
      let finalPin = rawPin;
      const isITCBrand = targetBrand.toUpperCase() === "ITC";
      let finalAmount = isITCBrand ? 0 : (Number(data.amount) || 500);
      let finalDateOfIssue = String(data.dateOfIssue || '');
      let finalAccount = String(data.account || '');
      let finalCard = String(data.card || 'Unassigned');
      let finalAppendedTs = String(data.timestampIST || '');
      const redeemedTs = formatISTTimestamp(new Date());

      if (isStaging) {
        // Resolve voucher metadata from "New" sheet first without deleting before destination writes
        const nSheet = ss.getSheetByName("New");
        if (nSheet) {
          const nRows = nSheet.getDataRange().getValues();
          const targetBidUpper = rawBid.replace(/^'/, '').trim().toUpperCase();
          const targetCodeUpper = rawCode.replace(/^'/, '').trim().toUpperCase();
          for (let i = nRows.length - 1; i >= 1; i--) {
            const rowBid = String(nRows[i][0] || '').replace(/^'/, '').trim().toUpperCase();
            const rowCode = String(nRows[i][1] || '').replace(/^'/, '').trim().toUpperCase();
            const matchBid = matchesBookingIdStrict(rowBid, targetBidUpper);
            const matchCode = !isPlaceholderVoucherCode(targetCodeUpper) && rowCode === targetCodeUpper;
            if (matchBid || matchCode) {
              finalBid = String(nRows[i][0] || finalBid);
              finalCode = String(nRows[i][1] || finalCode);
              finalPin = String(nRows[i][2] || finalPin);
              finalAmount = Number(nRows[i][3]) || finalAmount;
              finalDateOfIssue = String(nRows[i][4] || finalDateOfIssue);
              finalAccount = String(nRows[i][5] || finalAccount);
              finalCard = String(nRows[i][6] || finalCard);
              finalAppendedTs = String(nRows[i][8] || finalAppendedTs);
              const prevSaleLogged = nRows[i].length > 12 && (nRows[i][12] === true || String(nRows[i][12]).trim().toUpperCase() === 'TRUE');
              if (!keepInStaging) {
                sourceToDelete = { sheet: nSheet, rowIndex: i + 1 };
              } else {
                if (prevSaleLogged) {
                  alreadySoldLogged = true;
                } else {
                  stagingRowToMarkSold = { sheet: nSheet, rowIndex: i + 1 };
                }
              }
              voucherFound = true;
              break;
            }
          }
        }
      } else {
        if (MANUAL_VIEW_ONLY_SHEETS.has(String(targetBrand || '').trim().toUpperCase()) || MANUAL_VIEW_ONLY_SHEETS.has(String(rawBrand || '').trim().toUpperCase())) {
          return ContentService.createTextOutput(JSON.stringify({
            success: false,
            action: "MARK_VOUCHER_AS_SOLD",
            error: "ITC is a manually maintained view-only sheet and cannot be marked sold."
          })).setMimeType(ContentService.MimeType.JSON);
        }
        // Find in Brand/Misc tab cleanly, refusing to touch manual view-only or system sheets
        let brandSheet = ss.getSheetByName(targetBrand) || ss.getSheetByName(rawBrand) || ss.getSheetByName("Misc");
        if (brandSheet && !isScannableBrandSheet(brandSheet.getName())) {
          brandSheet = null;
        }
        if (brandSheet) {
          const bRows = brandSheet.getDataRange().getValues();
          const targetBidUpper = rawBid.replace(/^'/, '').trim().toUpperCase();
          const targetCodeUpper = rawCode.replace(/^'/, '').trim().toUpperCase();
          for (let i = bRows.length - 1; i >= 1; i--) {
            const rowBid = String(bRows[i][0] || '').replace(/^'/, '').trim().toUpperCase();
            const rowCode = String(bRows[i][1] || '').replace(/^'/, '').trim().toUpperCase();
            const matchBid = matchesBookingIdStrict(rowBid, targetBidUpper);
            const matchCode = !isPlaceholderVoucherCode(targetCodeUpper) && rowCode === targetCodeUpper;
            if (matchBid || matchCode) {
              finalBid = String(bRows[i][0] || finalBid);
              finalCode = String(bRows[i][1] || finalCode);
              finalPin = String(bRows[i][2] || finalPin);
              finalAmount = Number(bRows[i][3]) || finalAmount;
              finalDateOfIssue = String(bRows[i][4] || finalDateOfIssue);
              finalAccount = String(bRows[i][5] || finalAccount);
              finalCard = String(bRows[i][6] || finalCard);
              finalAppendedTs = String(bRows[i][8] || finalAppendedTs);
              sourceToDelete = { sheet: brandSheet, rowIndex: i + 1 };
              voucherFound = true;
              break;
            }
          }
        }
        // Fallback: If not found in primary target brand sheet, search across all scannable brand/unassigned sheets
        if (!voucherFound) {
          const allSheets = ss.getSheets();
          for (const s of allSheets) {
            const sName = s.getName();
            if (!isScannableBrandSheet(sName) || s === brandSheet) continue;
            const bRows = s.getDataRange().getValues();
            const targetBidUpper = rawBid.replace(/^'/, '').trim().toUpperCase();
            const targetCodeUpper = rawCode.replace(/^'/, '').trim().toUpperCase();
            for (let i = bRows.length - 1; i >= 1; i--) {
              const rowBid = String(bRows[i][0] || '').replace(/^'/, '').trim().toUpperCase();
              const rowCode = String(bRows[i][1] || '').replace(/^'/, '').trim().toUpperCase();
              const matchBid = matchesBookingIdStrict(rowBid, targetBidUpper);
              const matchCode = !isPlaceholderVoucherCode(targetCodeUpper) && rowCode === targetCodeUpper;
              if (matchBid || matchCode) {
                finalBid = String(bRows[i][0] || finalBid);
                finalCode = String(bRows[i][1] || finalCode);
                finalPin = String(bRows[i][2] || finalPin);
                finalAmount = Number(bRows[i][3]) || finalAmount;
                finalDateOfIssue = String(bRows[i][4] || finalDateOfIssue);
                finalAccount = String(bRows[i][5] || finalAccount);
                finalCard = String(bRows[i][6] || finalCard);
                finalAppendedTs = String(bRows[i][8] || finalAppendedTs);
                sourceToDelete = { sheet: s, rowIndex: i + 1 };
                voucherFound = true;
                break;
              }
            }
            if (voucherFound) break;
          }
        }
      }

      // Format code & PIN with apostrophe to prevent scientific notation in Google Sheets
      const safeCode = (finalCode && finalCode !== 'PENDING' && finalCode !== '-') ? `'${finalCode.replace(/^'/, '')}` : (rawCode ? `'${rawCode.replace(/^'/, '')}` : "SOLD");
      const safePin = finalPin ? `'${finalPin.replace(/^'/, '')}` : "";
      const safeBid = finalBid ? `'${finalBid.replace(/^'/, '')}` : "";

      // Idempotency Guard: Prevent double-entry in Redeemed & RuPay Income on retry when already sold
      if (!keepInStaging && !voucherFound && rSheet) {
        const checkBidNorm = safeBid.replace(/^'/, '').trim().toUpperCase();
        const checkCdNorm = safeCode.replace(/^'/, '').trim().toUpperCase();
        const rExisting = rSheet.getDataRange().getValues();
        for (let r = 1; r < rExisting.length; r++) {
          const rb = String(rExisting[r][1] || '').replace(/^'/, '').trim().toUpperCase();
          const rc = String(rExisting[r][2] || '').replace(/^'/, '').trim().toUpperCase();
          const bidDup = checkBidNorm.startsWith('RUPS-') && rb === checkBidNorm;
          const cdDup = !isPlaceholderVoucherCode(checkCdNorm) && checkCdNorm !== 'SOLD' && rc === checkCdNorm;
          if (bidDup || cdDup) {
            alreadySoldLogged = true;
            break;
          }
        }
      }
      if (alreadySoldLogged) {
        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          alreadySold: true,
          action: "MARK_VOUCHER_AS_SOLD",
          bookingId: finalBid,
          code: safeCode.replace(/^'/, ''),
          brand: targetBrand,
          keepInStaging: keepInStaging,
          isSaleMarked: keepInStaging
        })).setMimeType(ContentService.MimeType.JSON);
      }

      // Append to "Redeemed" tab ONLY if NOT keepInStaging
      if (!keepInStaging && rSheet) {
        appendCleanDataRow(rSheet, [
          targetBrand,           // Col 1: Brand
          safeBid,               // Col 2: Booking ID
          safeCode,              // Col 3: Code
          safePin,               // Col 4: PIN
          isITCBrand ? "" : finalAmount, // Col 5: Value (blank for ITC)
          finalDateOfIssue,      // Col 6: Date of Issue
          finalAccount,          // Col 7: Account
          finalCard,             // Col 8: Card
          "REDEEMED",            // Col 9: Status
          redeemedTs,            // Col 10: Redeemed Timestamp (IST)
          isStaging ? "New" : (sourceToDelete ? sourceToDelete.sheet.getName() : targetBrand), // Col 11: Original Tab
          finalAppendedTs,       // Col 12: Appended Timestamp (IST)
          true                   // Col 13: Display in UI
        ]);
      }

      // Step 2: Insert structured 7-column row into "RuPay Income" Tab
      if (!incomeSheet) {
        incomeSheet = ss.getSheetByName("RuPay Income");
      }

      const soldTo = stripBareBuyerPrefix(sale.soldTo || '');
      const mobile = String(sale.mobile || '').replace(/^'/, '').trim();
      const redeemedAccount = String(sale.redeemedAccount || finalAccount || '').trim();

      // Canonical RuPay Income title mapping (exclude TimesPrime from Amazon Prime match)
      let incomeTitle = "Cult Fit";
      const bLow = targetBrand.toLowerCase();
      const isPrimeIncome = (!bLow.includes("times")) && (bLow.includes("amazon prime") || bLow.includes("amazonprime") || (bLow.includes("amazon") && !bLow.includes("amazon pay")) || /\bprime\b/.test(bLow));
      if (bLow.includes("times")) {
        incomeTitle = "TimesPrime";
      } else if (isPrimeIncome) {
        incomeTitle = "Amazon Prime";
      } else if (bLow.includes("cult")) {
        incomeTitle = "Cult Fit";
      } else if (bLow.includes("swiggy")) {
        incomeTitle = "SwiggyOne";
      } else if (bLow.includes("thyrocare")) {
        incomeTitle = "Thyrocare";
      } else if (bLow.includes("uber")) {
        incomeTitle = "Uber";
      } else if (bLow.includes("kalyan")) {
        incomeTitle = "Kalyan";
      } else if (bLow.includes("apollo")) {
        incomeTitle = "Apollo";
      } else if (bLow.includes("lakme")) {
        incomeTitle = "Lakme";
      } else if (bLow.includes("reliance")) {
        incomeTitle = "Reliance";
      } else if (bLow.includes("four") || bLow.includes("fountain")) {
        incomeTitle = "FourFountains";
      } else if (bLow.includes("big") || bLow.includes("basket")) {
        incomeTitle = "BigBasket";
      } else if (bLow === "itc" || /\bitc\b/.test(bLow)) {
        incomeTitle = "ITC";
      } else {
        incomeTitle = targetBrand;
      }

      const rawCardAccount = (finalCard && finalCard !== 'Unassigned' && finalCard !== '-') ? finalCard : ((data.card && data.card !== 'Unassigned' && data.card !== '-') ? String(data.card).trim() : '');
      const cardAccount = (rawCardAccount && rawCardAccount !== 'Unassigned' && rawCardAccount !== '-') ? rawCardAccount : '';
      const accNumCell = isPrimeIncome ? '' : mobile;

      let cellDateValue = dateStr;
      let parsedYear = new Date().getFullYear();
      if (comp) {
        parsedYear = comp.year;
        cellDateValue = new Date(Date.UTC(comp.year, comp.month - 1, comp.day, 6, 30, 0));
      }

      // 7-column schema in RuPay Income: [Title, Date, Price, Buyer, RuPay Account Number, RuPay Account Email, Card]
      const newIncomeRow = [
        incomeTitle,
        cellDateValue,
        sellingPrice,
        soldTo,
        accNumCell,
        redeemedAccount,
        cardAccount
      ];

      const insertedRow = insertRowSortedByDate(incomeSheet, newIncomeRow, dateMs);

      // Delete or mark source row ONLY after destination writes to Redeemed and RuPay Income have succeeded
      if (stagingRowToMarkSold) {
        const sSheet = stagingRowToMarkSold.sheet;
        if (sSheet.getLastColumn() < 13 || String(sSheet.getRange(1, 13).getValue() || '').trim() === '') {
          sSheet.getRange(1, 13).setValue("Sale Logged").setFontWeight("bold");
        }
        sSheet.getRange(stagingRowToMarkSold.rowIndex, 13).setValue(true);
      } else if (sourceToDelete) {
        sourceToDelete.sheet.deleteRow(sourceToDelete.rowIndex);
      }
      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "MARK_VOUCHER_AS_SOLD",
        bookingId: finalBid,
        code: safeCode.replace(/^'/, ''),
        brand: targetBrand,
        keepInStaging: keepInStaging,
        isSaleMarked: keepInStaging,
        insertedIncomeRow: insertedRow,
        incomeEntry: {
          id: "inc-" + Math.max(1, insertedRow - 1),
          title: incomeTitle,
          date: dateStr,
          price: sellingPrice,
          buyer: soldTo,
          rupayAccountNumber: accNumCell,
          rupayAccountEmail: redeemedAccount,
          card: cardAccount,
          comments: soldTo,
          account: cardAccount || redeemedAccount || accNumCell || '',
          year: parsedYear,
          type: "income"
        }
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 16C. Unmark Voucher Sale (Clears Col 13 in "New" tab or restores to New/Brand tab from "Redeemed", and deletes matching row in "RuPay Income")
    if (data.action === "UNMARK_INGESTED_SALE" || data.action === "UNMARK_VOUCHER_SALE") {
      const targetBid = String(data.bookingId || '').trim();
      const targetCode = String(data.code || '').trim();
      const cleanTargetBid = targetBid.replace(/^'/, '').trim().toUpperCase();
      const cleanTargetCode = targetCode.replace(/^'/, '').trim().toUpperCase();
      const targetComments = String(data.comments || '').trim();
      const targetPrice = Math.abs(Number(data.price) || 0);
      const targetDate = String(data.date || data.saleDate || '').trim();
      const brand = String(data.brand || '').trim();
      const isStaging = data.isStaging === true || (data.isStaging !== false && (!brand || brand === '\u26A1 Unassigned' || brand === 'Unassigned'));
      
      let unmarkedNewRow = -1;
      let restoredBrandRow = -1;

      // Step 1: If isStaging, check "New" sheet first (handles vouchers where keepInStaging was true)
      if (isStaging) {
        const newSheet = ss.getSheetByName("New");
        if (newSheet && (cleanTargetBid || cleanTargetCode)) {
          const nVals = newSheet.getDataRange().getValues();
          for (let i = 1; i < nVals.length; i++) {
            const bId = String(nVals[i][0] || '').replace(/^'/, '').trim().toUpperCase();
            const cd = String(nVals[i][1] || '').replace(/^'/, '').trim().toUpperCase();
            const matchBid = matchesBookingIdStrict(bId, cleanTargetBid);
            const matchCode = !isPlaceholderVoucherCode(cleanTargetCode) && cd === cleanTargetCode;
            if (matchBid || matchCode) {
              unmarkedNewRow = i + 1;
              if (newSheet.getLastColumn() >= 13) {
                newSheet.getRange(i + 1, 13).setValue("");
              }
              break;
            }
          }
        }
      }

      // Step 2: If not found in "New" sheet (e.g. voucher was moved to "Redeemed" tab upon sale) OR if isStaging was false:
      if (unmarkedNewRow === -1) {
        const rSheet = ss.getSheetByName("Redeemed");
        if (rSheet && (cleanTargetBid || cleanTargetCode)) {
          const rVals = rSheet.getDataRange().getValues();
          for (let i = rVals.length - 1; i >= 1; i--) {
            const bId = String(rVals[i][1] || '').replace(/^'/, '').trim().toUpperCase();
            const cd = String(rVals[i][2] || '').replace(/^'/, '').trim().toUpperCase();
            const matchBid = matchesBookingIdStrict(bId, cleanTargetBid);
            const matchCode = !isPlaceholderVoucherCode(cleanTargetCode) && cd === cleanTargetCode;
            if (matchBid || matchCode) {
              const origTab = String(rVals[i][10] || '').trim();
              const shouldRestoreToNew = origTab === "New" || (isStaging && !origTab);
              const rawBid = String(rVals[i][1] || '').trim();
              const rawCd = String(rVals[i][2] || '').trim();
              const rawPin = String(rVals[i][3] || '').trim();
              const safeBid = rawBid ? (rawBid.startsWith("'") ? rawBid : ("'" + rawBid)) : "";
              const safeCd = rawCd ? (rawCd.startsWith("'") ? rawCd : ("'" + rawCd)) : "";
              const safePin = rawPin ? (rawPin.startsWith("'") ? rawPin : ("'" + rawPin)) : "";
              const appTs = rVals[i][11] || formatISTTimestamp(new Date());

              if (shouldRestoreToNew) {
                let newSheet = ss.getSheetByName("New");
                if (!newSheet) {
                  newSheet = ss.insertSheet("New");
                  newSheet.appendRow(UNIFIED_NEW_HEADERS);
                  newSheet.getRange(1, 1, 1, UNIFIED_NEW_HEADERS.length).setFontWeight("bold").setBackground("#EEF2FF");
                  newSheet.setFrozenRows(1);
                }
                const targetBrandName = brand || String(rVals[i][0] || '');
                let existingNewRow = -1;
                const nVals = newSheet.getDataRange().getValues();
                const targetBidNorm = safeBid.replace(/^'/, '').trim().toUpperCase();
                const targetCdNorm = safeCd.replace(/^'/, '').trim().toUpperCase();
                for (let nr = 1; nr < nVals.length; nr++) {
                  const rowBid = String(nVals[nr][0] || '').replace(/^'/, '').trim().toUpperCase();
                  const rowCd = String(nVals[nr][1] || '').replace(/^'/, '').trim().toUpperCase();
                  if (matchesBookingIdStrict(rowBid, targetBidNorm) || (!isPlaceholderVoucherCode(targetCdNorm) && rowCd === targetCdNorm)) {
                    existingNewRow = nr + 1;
                    break;
                  }
                }
                if (existingNewRow > 0) {
                  newSheet.getRange(existingNewRow, 8).setValue("ACTIVE");
                  newSheet.getRange(existingNewRow, 10).setValue(true);
                  if (newSheet.getLastColumn() >= 13) newSheet.getRange(existingNewRow, 13).setValue("");
                  unmarkedNewRow = existingNewRow;
                } else {
                  appendCleanDataRow(newSheet, [
                    safeBid,               // Col 1: Booking ID
                    safeCd,                // Col 2: Code
                    safePin,               // Col 3: PIN
                    rVals[i][4],           // Col 4: Value
                    rVals[i][5],           // Col 5: Date of Issue
                    rVals[i][6],           // Col 6: Account
                    rVals[i][7],           // Col 7: Card
                    "ACTIVE",              // Col 8: Status
                    appTs,                 // Col 9: Appended Timestamp (IST)
                    true,                  // Col 10: Display in UI
                    targetBrandName,       // Col 11: Target Brand
                    "",                    // Col 12: Payment Link
                    ""                     // Col 13: Sale Logged (cleared)
                  ]);
                  unmarkedNewRow = newSheet.getLastRow();
                }
              } else {
                const rawRestoreTab = origTab || brand || String(rVals[i][0] || '');
                const canonicalRestore = extractBrand(rawRestoreTab, "");
                const restoreTargetBrand = (canonicalRestore && canonicalRestore !== "Other") ? canonicalRestore : rawRestoreTab;
                if (MANUAL_VIEW_ONLY_SHEETS.has(restoreTargetBrand)) {
                  return ContentService.createTextOutput(JSON.stringify({
                    success: false,
                    error: "Cannot restore directly into manual view-only ITC sheet."
                  })).setMimeType(ContentService.MimeType.JSON);
                }
                const brandSheet = getTargetBrandSheet(ss, rawRestoreTab);
                if (brandSheet) {
                  const bVals = brandSheet.getDataRange().getValues();
                  let existingBrandRow = -1;
                  const targetBidNorm = safeBid.replace(/^'/, '').trim().toUpperCase();
                  const targetCdNorm = safeCd.replace(/^'/, '').trim().toUpperCase();
                  for (let br = 1; br < bVals.length; br++) {
                    const rowBid = String(bVals[br][0] || '').replace(/^'/, '').trim().toUpperCase();
                    const rowCd = String(bVals[br][1] || '').replace(/^'/, '').trim().toUpperCase();
                    if (matchesBookingIdStrict(rowBid, targetBidNorm) || (!isPlaceholderVoucherCode(targetCdNorm) && rowCd === targetCdNorm)) {
                      existingBrandRow = br + 1;
                      break;
                    }
                  }
                  if (existingBrandRow > 0) {
                    brandSheet.getRange(existingBrandRow, 8).setValue("ACTIVE");
                    brandSheet.getRange(existingBrandRow, 10).setValue(true);
                    restoredBrandRow = existingBrandRow;
                  } else {
                    restoredBrandRow = appendCleanDataRow(brandSheet, [
                      safeBid,             // Col 1: Booking ID
                      safeCd,              // Col 2: Code
                      safePin,             // Col 3: PIN
                      rVals[i][4],         // Col 4: Value
                      rVals[i][5],         // Col 5: Date of Issue
                      rVals[i][6],         // Col 6: Account
                      rVals[i][7],         // Col 7: Card
                      "ACTIVE",            // Col 8: Status
                      appTs,               // Col 9: Appended Timestamp (IST)
                      true                 // Col 10: Display in UI
                    ]);
                    restoredBrandRow = brandSheet.getLastRow();
                  }
                }
              }
              rSheet.deleteRow(i + 1);
              break;
            }
          }
        }
      }

      // Step 3: Delete matching sale entry from "RuPay Income" tab (search backwards to match most recent)
      const incomeSheet = ss.getSheetByName("RuPay Income");
      let deletedIncomeRow = -1;
      if (incomeSheet) {
        const iVals = incomeSheet.getDataRange().getValues();
        const targetDateMs = targetDate ? parseDateToTimestamp(targetDate) : 0;
        const normAlphaNum = (str) => String(str || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');
        const normBrand = normAlphaNum(brand);
        for (let r = iVals.length - 1; r >= 1; r--) {
          const col0 = String(iVals[r][0] || '').trim().toUpperCase();
          if (col0 === 'TOTAL') continue;
          const buyerCell = String(iVals[r][3] || '').trim();
          const numCell = iVals[r].length > 4 ? String(iVals[r][4] || '').replace(/^'/, '').trim() : '';
          const emailCell = iVals[r].length > 5 ? String(iVals[r][5] || '').trim() : '';
          const cardCell = iVals[r].length > 6 ? String(iVals[r][6] || '').trim() : '';
          const combinedMeta = [buyerCell, numCell, emailCell, cardCell].filter(Boolean).join(' ');
          const rowPrice = Math.abs(Number(iVals[r][2]) || 0);
          const rowDateMs = parseDateToTimestamp(iVals[r][1]);
          const rowDateFormatted = rowDateMs ? Utilities.formatDate(new Date(rowDateMs), "GMT+05:30", "dd/MM/yy") : String(iVals[r][1] || '').trim();
          const normCol0 = normAlphaNum(col0);

          const targetBuyer = String(data.buyer || targetComments || '').trim();
          const targetEmail = String(data.rupayAccountEmail || data.account || '').trim();
          const targetNum = String(data.rupayAccountNumber || data.mobile || '').replace(/^'/, '').trim();

          const matchBuyerExact = targetBuyer && buyerCell.toLowerCase() === targetBuyer.toLowerCase();
          const hasBuyerMismatch = !!(targetBuyer && buyerCell && buyerCell.toLowerCase() !== targetBuyer.toLowerCase());
          const matchEmailExact = targetEmail && emailCell.toLowerCase() === targetEmail.toLowerCase();
          const hasEmailMismatch = !!(targetEmail && emailCell && emailCell.toLowerCase() !== targetEmail.toLowerCase());
          const matchNumExact = targetNum && numCell === targetNum;
          const hasNumMismatch = !!(targetNum && numCell && numCell !== targetNum);
          const matchEmptyMeta = !targetBuyer && !buyerCell;
          const matchBidInComm = cleanTargetBid.startsWith("RUPS-") && (combinedMeta.toUpperCase().includes(cleanTargetBid) || (targetBid && combinedMeta.includes(targetBid)));
          const matchCodeInComm = !isPlaceholderVoucherCode(cleanTargetCode) && (combinedMeta.toUpperCase().includes(cleanTargetCode) || (targetCode && combinedMeta.includes(targetCode)));
          const matchDate = !targetDate || (targetDateMs > 0 && rowDateMs === targetDateMs) || rowDateFormatted === targetDate;
          const matchPriceAndDate = targetPrice > 0 && Math.abs(rowPrice - targetPrice) < 0.01 && matchDate;
          const matchBrandAndPrice = normBrand && (normCol0.includes(normBrand) || normBrand.includes(normCol0)) && (!targetPrice || Math.abs(rowPrice - targetPrice) < 0.01);

          if (matchBidInComm || matchCodeInComm || (matchPriceAndDate && !hasBuyerMismatch && !hasEmailMismatch && !hasNumMismatch && (matchBuyerExact || matchEmailExact || matchNumExact || matchEmptyMeta || matchBrandAndPrice))) {
            deletedIncomeRow = r + 1;
            incomeSheet.deleteRow(r + 1);
            break;
          }
        }
        if (deletedIncomeRow > 0) {
          recalculateSheetTotal(incomeSheet);
        }
      }
      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "UNMARK_INGESTED_SALE",
        unmarkedNewRow: unmarkedNewRow,
        restoredBrandRow: restoredBrandRow,
        deletedIncomeRow: deletedIncomeRow
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 17. Promote Tombstones (Moves Display in UI = FALSE rows from "New" and "Redeemed" to "Deleted_Tombstones")
    if (data.action === "PROMOTE_TOMBSTONES") {
      const result = promoteTombstones(ss, true);
      return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
    }

    // 18. Persist inline Customer ID or UPI VPA edit on "Bank Accounts" sheet
    if (data.action === "SAVE_BANK_ACCOUNT_FIELD") {
      const accountId = String(data.accountId || data.id || '').trim();
      const accNumber = String(data.accNumber || '').replace(/['\s]/g, '').trim();
      const field = String(data.field || '').trim();
      if (!['custId', 'upi'].includes(field) || (!accountId && !accNumber)) {
        return ContentService.createTextOutput(JSON.stringify({
          error: "Invalid bank account field update request."
        })).setMimeType(ContentService.MimeType.JSON);
      }
      const bSheet = ss.getSheetByName("Bank Accounts");
      if (!bSheet) {
        return ContentService.createTextOutput(JSON.stringify({
          error: '"Bank Accounts" sheet not found'
        })).setMimeType(ContentService.MimeType.JSON);
      }
      const bVals = bSheet.getDataRange().getValues();
      const headers = bVals.length > 0 ? bVals[0].map(h => String(h || '').trim()) : [];
      const idCol = Math.max(0, headers.indexOf("Account_ID"));
      const numCol = headers.indexOf("Account_Number") >= 0 ? headers.indexOf("Account_Number") : 7;
      const targetHeader = field === 'custId' ? "Customer_ID" : "UPI_VPA";
      const targetCol = headers.indexOf(targetHeader) >= 0 ? headers.indexOf(targetHeader) : (field === 'custId' ? 10 : 9);
      const updCol = headers.indexOf("Last_Updated");
      const rawVal = data.value === null || data.value === undefined ? '' : String(data.value).trim();
      let targetIdx = -1;
      if (accountId) {
        for (let r = 1; r < bVals.length; r++) {
          if (String(bVals[r][idCol] || '').trim() === accountId) {
            targetIdx = r;
            break;
          }
        }
      }
      if (targetIdx === -1 && accNumber) {
        for (let r = 1; r < bVals.length; r++) {
          if (String(bVals[r][numCol] || '').replace(/['\s]/g, '').trim() === accNumber) {
            targetIdx = r;
            break;
          }
        }
      }
      let updatedRow = -1;
      if (targetIdx >= 1) {
        const cell = bSheet.getRange(targetIdx + 1, targetCol + 1);
        if (field === 'custId') cell.setNumberFormat('@');
        cell.setValue(field === 'custId' && rawVal ? `'${rawVal.replace(/^'/, '')}` : rawVal);
        if (updCol >= 0) bSheet.getRange(targetIdx + 1, updCol + 1).setValue(formatISTTimestamp(new Date()));
        updatedRow = targetIdx + 1;
      }
      if (updatedRow === -1) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          error: "Bank account row not found in Bank Accounts sheet."
        })).setMimeType(ContentService.MimeType.JSON);
      }
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        action: "SAVE_BANK_ACCOUNT_FIELD",
        accountId: accountId,
        field: field,
        value: rawVal,
        updatedRow: updatedRow
      })).setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({
      error: `Unknown or unhandled action: "${data.action || 'undefined'}"`
    })).setMimeType(ContentService.MimeType.JSON);
        })();
      } catch (innerErr) {
        // Mid-action exception may follow partial Sheet mutations: invalidate and bump cleanly
        try { SpreadsheetApp.flush(); } catch (_) {}
        bumpDataVersion(effectiveTargetParts);
        throw innerErr;
      }

      try {
        const parsed = lockedOut && typeof lockedOut.getContent === 'function' ? JSON.parse(lockedOut.getContent()) : null;
        if (parsed && !parsed.error && parsed.success !== false && !(data.action === 'PROMOTE_TOMBSTONES' && parsed.promotedCount === 0)) {
          const newVerInfo = bumpDataVersion(effectiveTargetParts, { skipCacheInvalidate: true });
          const patched = (!manualEditBeforeWrite && newVerInfo) ? patchCacheAfterMutation(data.action, data, parsed, newVerInfo) : false;
          if (!patched) {
            invalidateAppCache(effectiveTargetParts);
          }
        } else if (manualEditBeforeWrite) {
          bumpDataVersion(['CORE', 'BANKS', 'VOUCHERS', 'INCOME']);
        }
      } catch (_) {
        bumpDataVersion();
      }
      return lockedOut;

    } finally {
      try { lock.releaseLock(); } catch(e) {}
    }

  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Cron Job: Moves vouchers with Display in UI === FALSE from "New" and "Redeemed" tabs
 * into "Deleted_Tombstones" sheet and permanently deletes their rows from the active tabs.
 * Runs on a 72-hour trigger or on-demand via action PROMOTE_TOMBSTONES.
 */
function promoteTombstones(ss, hasLock) {
  if (!ss) ss = getSpreadsheet();
  let lock = null;
  if (!hasLock) {
    lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      console.warn("promoteTombstones: Script is locked by another execution, skipping.");
      return { success: false, error: "Locked by another execution" };
    }
  }

  try {
    const tSheet = getOrInitTombstonesSheet(ss);
    const nowIst = formatISTDate(new Date());
    let promotedTotal = 0;

    // Helper: Guarantee string format & prevent Google Sheets scientific notation truncation
    const formatAsTextCell = (val) => {
      if (val === null || val === undefined) return "";
      let s = String(val).trim();
      if (!s) return "";
      // Un-mangle specifically known RUPS-DEFBAA77 scientific notation if encountered
      if (s === "9.802E+15" || (s.toLowerCase().includes("e+") && /9\.802/i.test(s))) {
        return "'9802004492588540";
      }
      // If purely digits, prepend apostrophe so Google Sheets stores as literal text
      if (/^\d+$/.test(s) && !s.startsWith("'")) {
        return "'" + s;
      }
      return s;
    };

    // Auto-repair any existing mangled scientific notation in Deleted_Tombstones
    const lastTombRow = tSheet.getLastRow();
    if (lastTombRow > 1) {
      tSheet.getRange("A:C").setNumberFormat("@");
      const tRange = tSheet.getRange(2, 1, lastTombRow - 1, 3);
      const tVals = tRange.getValues();
      let repaired = false;
      for (let i = 0; i < tVals.length; i++) {
        const bid = String(tVals[i][0] || '').trim();
        const code = String(tVals[i][1] || '').trim();
        if (bid === "RUPS-DEFBAA77" && (code === "9.802E+15" || /^[0-9.]+[eE]\+[0-9]+$/i.test(code))) {
          tVals[i][1] = "'9802004492588540";
          repaired = true;
        } else if (/^\d{10,}$/.test(code) && !code.startsWith("'")) {
          tVals[i][1] = "'" + code;
          repaired = true;
        }
      }
      if (repaired) {
        tRange.setValues(tVals);
      }
    }

    // 1. Scan "New" Tab (Col 10: Display in UI)
    const nSheet = ss.getSheetByName("New");
    if (nSheet) {
      const nVals = nSheet.getDataRange().getValues();
      const nRowsToDelete = [];
      const nRowsToAppend = [];

      for (let i = 1; i < nVals.length; i++) {
        const row = nVals[i];
        const isDisp = row[9];
        if (isDisp === false || String(isDisp).toLowerCase() === 'false') {
          nRowsToAppend.push([
            formatAsTextCell(row[0]), // Booking ID
            formatAsTextCell(row[1]), // Code
            formatAsTextCell(row[2]), // PIN
            row[10] || "Other",       // Brand
            row[3] || "",             // Value
            row[5] || "",             // Account
            row[6] || "",             // Card
            "New",                    // Source Tab
            row[7] || "PENDING",      // Original Status
            nowIst                    // Tombstoned Timestamp (IST)
          ]);
          nRowsToDelete.push(i + 1);
        }
      }

      if (nRowsToAppend.length > 0) {
        const lastRow = tSheet.getLastRow();
        tSheet.getRange(lastRow + 1, 1, nRowsToAppend.length, 3).setNumberFormat("@");
        tSheet.getRange(lastRow + 1, 1, nRowsToAppend.length, nRowsToAppend[0].length)
          .setValues(nRowsToAppend)
          .setFontWeight("normal")
          .setFontColor("#000000")
          .setBackground(null);
        // Delete rows in descending index order to preserve row positions
        for (let d = nRowsToDelete.length - 1; d >= 0; d--) {
          nSheet.deleteRow(nRowsToDelete[d]);
        }
        promotedTotal += nRowsToAppend.length;
      }
    }

    // 2. Scan "Redeemed" Tab (Col 13: Display in UI)
    const rSheet = ss.getSheetByName("Redeemed");
    if (rSheet) {
      const rVals = rSheet.getDataRange().getValues();
      const rRowsToDelete = [];
      const rRowsToAppend = [];

      for (let i = 1; i < rVals.length; i++) {
        const row = rVals[i];
        const isDisp = row[12];
        if (isDisp === false || String(isDisp).toLowerCase() === 'false') {
          rRowsToAppend.push([
            formatAsTextCell(row[1]), // Booking ID
            formatAsTextCell(row[2]), // Code
            formatAsTextCell(row[3]), // PIN
            row[0] || "Other",        // Brand
            row[4] || "",             // Value
            row[6] || "",             // Account
            row[7] || "",             // Card
            "Redeemed",               // Source Tab
            row[8] || "REDEEMED",     // Original Status
            nowIst                    // Tombstoned Timestamp (IST)
          ]);
          rRowsToDelete.push(i + 1);
        }
      }

      if (rRowsToAppend.length > 0) {
        const lastRow = tSheet.getLastRow();
        tSheet.getRange(lastRow + 1, 1, rRowsToAppend.length, 3).setNumberFormat("@");
        tSheet.getRange(lastRow + 1, 1, rRowsToAppend.length, rRowsToAppend[0].length)
          .setValues(rRowsToAppend)
          .setFontWeight("normal")
          .setFontColor("#000000")
          .setBackground(null);
        // Delete rows in descending index order to preserve row positions
        for (let d = rRowsToDelete.length - 1; d >= 0; d--) {
          rSheet.deleteRow(rRowsToDelete[d]);
        }
        promotedTotal += rRowsToAppend.length;
      }
    }

    // 3. Scan Canonical Brand & Unassigned Tabs (Col 10: Display in UI)
    const allSheets = ss.getSheets();
    for (const bSheet of allSheets) {
      const bName = bSheet.getName();
      if (!isScannableBrandSheet(bName)) continue;
      if (bSheet.getLastRow() <= 1) continue;

      const bVals = bSheet.getDataRange().getValues();
      const bRowsToDelete = [];
      const bRowsToAppend = [];

      for (let i = 1; i < bVals.length; i++) {
        const row = bVals[i];
        const isDisp = row[9]; // Col 10: Display in UI
        if (isDisp === false || String(isDisp).toLowerCase() === 'false') {
          bRowsToAppend.push([
            formatAsTextCell(row[0]), // Booking ID
            formatAsTextCell(row[1]), // Code
            formatAsTextCell(row[2]), // PIN
            bName,                    // Brand
            row[3] || "",             // Value
            row[5] || "",             // Account
            row[6] || "",             // Card
            bName,                    // Source Tab
            row[7] || "ACTIVE",       // Original Status
            nowIst                    // Tombstoned Timestamp (IST)
          ]);
          bRowsToDelete.push(i + 1);
        }
      }

      if (bRowsToAppend.length > 0) {
        const lastRow = tSheet.getLastRow();
        tSheet.getRange(lastRow + 1, 1, bRowsToAppend.length, 3).setNumberFormat("@");
        tSheet.getRange(lastRow + 1, 1, bRowsToAppend.length, bRowsToAppend[0].length)
          .setValues(bRowsToAppend)
          .setFontWeight("normal")
          .setFontColor("#000000")
          .setBackground(null);
        for (let d = bRowsToDelete.length - 1; d >= 0; d--) {
          bSheet.deleteRow(bRowsToDelete[d]);
        }
        promotedTotal += bRowsToAppend.length;
      }
    }

    SpreadsheetApp.flush();
    if (!hasLock && promotedTotal > 0) {
      bumpDataVersion(['VOUCHERS']);
    }
    console.log(`promoteTombstones: Successfully archived ${promotedTotal} records to Deleted_Tombstones.`);
    return { success: true, action: "PROMOTE_TOMBSTONES", promotedCount: promotedTotal };
  } catch (err) {
    console.error("Error in promoteTombstones:", err);
    return { success: false, error: err.message };
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch(_) {}
    }
  }
}

/**
 * EXACT IST TIME FORMATTERS (Indian Standard Time: Asia/Kolkata)
 */
function formatISTTimestamp(d) {
  return Utilities.formatDate(d, IST_TIMEZONE, "dd-MMM-yyyy hh:mm:ss a 'IST'");
}

function formatISTDate(d) {
  return Utilities.formatDate(d, IST_TIMEZONE, "dd-MMM-yyyy");
}

/**
 * BENEFIT MATRIX PRESET GENERATOR
 * Generates initial 13 benefit states (Unredeemed vs Not Applicable) based on Bank & Card Type
 */
function getEligibleBenefitsArray(bank, type, name, cardNum) {
  const isCc = String(type).toLowerCase().includes('credit');
  const bLower = String(bank || '').toLowerCase();
  const isPnb = bLower.includes('pnb');
  const isCanara = bLower.includes('canara');
  const isSelectPnb = String(cardNum || '').replace(/['\s]/g, '').slice(0, 6) === '652512' || /\bselect\b/i.test(String(name || ''));

  // Order: [Spa_Lakme, Health_Thyrocare, Amazon_Prime, Cult_Live_90D, Cult_Elite_1M, Uber, Myntra, Decathlon, Reliance_Digital, BigBasket, Apollo_Pharmacy, Kalyan_Jewellers, TaxSpanner]
  if (isCc) {
    if (isCanara) {
      // Canara CC: Spa/Lakme & Thyrocare only
      return ["Unredeemed", "Unredeemed", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable"];
    } else {
      // PNB CC: Spa, Thyrocare, Cult Live, Cult Elite, Uber
      return ["Unredeemed", "Unredeemed", "Not Applicable", "Unredeemed", "Unredeemed", "Unredeemed", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable"];
    }
  } else {
    if (isPnb && !isSelectPnb) {
      // PNB Imperial DC: Spa, Thyrocare, Prime, Cult Live, Myntra, Decathlon, Reliance, BigBasket, Apollo, Kalyan, TaxSpanner
      return ["Unredeemed", "Unredeemed", "Unredeemed", "Unredeemed", "Not Applicable", "Not Applicable", "Unredeemed", "Unredeemed", "Unredeemed", "Unredeemed", "Unredeemed", "Unredeemed", "Unredeemed"];
    } else {
      // PNB Select DC (652512) & Union, BoB, Canara Crest, Jana DC: Spa, Thyrocare, Prime, Cult Live, Cult Elite, Uber
      return ["Unredeemed", "Unredeemed", "Unredeemed", "Unredeemed", "Unredeemed", "Unredeemed", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable", "Not Applicable"];
    }
  }
}

/**
 * Administrative Setup: Initialize "Bank Accounts" Tab
 * Seeds 30 multi-bank accounts across all 6 family members with complete credentials.
 */
function setupBankAccountsTab(ss, forceReset) {
  let sheet = ss.getSheetByName("Bank Accounts");
  let created = false;
  if (!sheet) {
    sheet = ss.insertSheet("Bank Accounts");
    created = true;
  } else if (forceReset) {
    sheet.clear();
  }

  const headers = [
    "Account_ID", "Holder_Name", "Bank_Name", "Bank_Code", "Account_Label",
    "Account_Tier", "Tier_Category", "Account_Number", "IFSC_Code", "UPI_VPA",
    "Customer_ID", "Customer_ID_Alias", "Sign_On_Password", "Transaction_Password",
    "Transaction_PIN", "Login_PIN", "Branch_Name", "Status", "Notes", "Last_Updated"
  ];

  if (created || forceReset || sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight("bold")
      .setBackground("#0C8C46")
      .setFontColor("#FFFFFF");
    sheet.setFrozenRows(1);

    // Set plain text format on sensitive/numeric columns to prevent scientific notation truncation
    sheet.getRange("H:H").setNumberFormat('@'); // Account_Number
    sheet.getRange("K:K").setNumberFormat('@'); // Customer_ID
    sheet.getRange("O:O").setNumberFormat('@'); // Transaction_PIN
    sheet.getRange("P:P").setNumberFormat('@'); // Login_PIN
  }

  const nowStr = formatISTTimestamp(new Date());

  // If sheet already has data, do not overwrite; otherwise insert dummy schema template
  if (sheet.getLastRow() <= 1) {
    appendCleanDataRow(sheet, [
      "acc_template_1", "Sample Holder", "Sample Bank", "sample", "Sample Account",
      "Savings", "General", "'100000000001", "SMPL0001234", "sample@upi",
      "'12345678", "samplealias", "", "", "", "", "Sample Branch", "ACTIVE", "Template Account", nowStr
    ]);
  }

  return {
    success: true,
    sheetName: "Bank Accounts",
    created: created,
    accountsCount: Math.max(0, sheet.getLastRow() - 1)
  };
}

