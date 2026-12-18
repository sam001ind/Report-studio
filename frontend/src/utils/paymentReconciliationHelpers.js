import * as XLSX from 'xlsx';

export const normalizeText = (text) => String(text ?? '').trim().toUpperCase();

/**
 * Normalizes transaction/bank reference strings for exact case-insensitive comparison.
 * Strips trailing ".0" artifacts from Excel-stringified integers before removing punctuation.
 */
export const normalizeRef = (val) => {
  if (val === null || val === undefined) return '';
  let str = String(val).trim();
  if (!str) return '';
  // Guard against float strings like "20990417121827.0"
  if (/^\d+\.0+$/.test(str)) {
    str = str.replace(/\.0+$/, '');
  }
  return str.replace(/[^a-zA-Z0-9]/g, '').toUpperCase();
};

/**
 * Extracts the base merchant order/reference number when gateways (notably SBI ePay MIS)
 * append "_<CLIENTAPPLICATIONID>" suffixes such as "20261216102914611_114" -> "20261216102914611".
 */
export const extractBaseMerchantRef = (val) => {
  if (val === null || val === undefined) return '';
  const str = String(val).trim().replace(/\.0+$/, '');
  if (!str) return '';
  const suffixed = str.match(/^([A-Za-z0-9]{10,})[_\s-]+(\d{1,6})$/);
  if (suffixed) {
    return suffixed[1].toUpperCase();
  }
  return '';
};

/**
 * Returns a leading-zero-stripped version ONLY for purely numeric references (>= 6 digits),
 * used as a safe fallback when Excel CSV exports drop leading zeros.
 */
export const normalizeNumericRef = (ref) => {
  const norm = normalizeRef(ref);
  if (!norm || !/^\d{6,}$/.test(norm)) return '';
  return norm.replace(/^0+/, '') || '0';
};

const EMPTY_REF_TOKENS = new Set(['', 'NA', 'N/A', 'NULL', 'NONE', 'NIL', 'NAN', '0', '-', '--']);

export const isMeaningfulRef = (val) => {
  const raw = String(val ?? '').trim().toUpperCase();
  if (EMPTY_REF_TOKENS.has(raw)) return false;
  const norm = normalizeRef(raw);
  return norm.length > 0 && !EMPTY_REF_TOKENS.has(norm);
};

/**
 * Parses currency strings like "₹ 1,365.00", "INR 965", or plain numbers safely.
 */
export const parseAmount = (val) => {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const raw = String(val ?? '').trim();
  if (!raw) return 0;
  const cleaned = raw.replace(/[₹$,\s]|INR|RS\.?/gi, '');
  if (!cleaned) return 0;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : 0;
};

const isNegatedStatus = (s) =>
  /\b(NOT|NON)\s+(RECONCILED|PAID|SETTLED|SUCCESS|COMPLETED|APPROVED|VERIFIED)\b/.test(s) ||
  /\b(UNRECONCILED|UNPAID|UNSETTLED|UNSUCCESSFUL)\b/.test(s) ||
  s.includes('FAILED TO RECONCILE');

export const isReversalOrRefundStatus = (statusStr) => {
  const s = normalizeText(statusStr);
  if (!s) return false;
  return (
    s === 'AUTO REVERSAL' ||
    s === 'AUTO REFUND' ||
    s === 'REVERSAL' ||
    s === 'REVERSED' ||
    s === 'REFUND' ||
    s === 'REFUNDED' ||
    s === 'CHARGEBACK' ||
    s.includes('REFUND') ||
    s.includes('REVERSAL') ||
    s.includes('REVERSED') ||
    s.includes('CHARGEBACK')
  );
};

export const isSuccessStatus = (statusStr) => {
  const s = normalizeText(statusStr);
  if (!s || isNegatedStatus(s) || isReversalOrRefundStatus(s)) return false;
  return (
    s === 'SUCCESS' ||
    s === 'SUCCESSFUL' ||
    s === 'TRANSACTION IS SUCCESSFUL' ||
    s === 'COMPLETED' ||
    s === 'COMPLETE' ||
    s === 'RECONCILED' ||
    (s.includes('RECONCILED') && !isNegatedStatus(s)) ||
    s === 'OK' ||
    s === 'PAID' ||
    s === 'PAID OUT' ||
    s === 'TRANSACTION PAID OUT' ||
    s === 'SETTLED' ||
    s === 'RS' ||
    s === 'CAPTURED' ||
    s === 'APPROVED' ||
    s === 'VERIFIED' ||
    s === 'S'
  );
};

export const isFailedStatus = (statusStr) => {
  const s = normalizeText(statusStr);
  if (!s) return false;
  if (isSuccessStatus(s)) return false;
  if (isNegatedStatus(s) || isReversalOrRefundStatus(s)) return true;
  return (
    s === 'FAILED' ||
    s === 'FAIL' ||
    s === 'FAILURE' ||
    s === 'F' ||
    s === 'INITIATED' ||
    s === 'PENDING' ||
    s === 'CANCELLED' ||
    s === 'CANCELED' ||
    s === 'DECLINED' ||
    s === 'RNS' ||
    s === 'ABORTED' ||
    s === 'TIMEOUT' ||
    s === 'TIMED OUT' ||
    s === 'EXPIRED' ||
    s === 'DROPPED' ||
    s === 'USER DROPPED' ||
    s === 'REJECTED' ||
    s === 'BOOKED' ||
    s === 'INPROGRESS' ||
    s === 'IN PROCESS' ||
    s === 'AWAITED' ||
    s === 'INCOMPLETE' ||
    s === 'AUTHENTICATION FAILED' ||
    s === 'AUTHORIZATION FAILED' ||
    s.includes('FAILED') ||
    s.includes('CANCELLED') ||
    s.includes('ABORTED')
  );
};

// Flexible Date Parser handling ISO, DD/MM/YYYY, DD/MM/YY, DD-Mon-YYYY, and Excel serial numbers
export const parseFlexibleDate = (raw) => {
  if (raw === null || raw === undefined || raw === '') return null;
  if (raw instanceof Date) {
    return isNaN(raw.getTime()) ? null : raw;
  }
  if (typeof raw === 'number') {
    if (raw > 20000 && raw < 80000) {
      const utcDays = Math.floor(raw - 25569);
      const utcValue = utcDays * 86400;
      const dateInfo = new Date(utcValue * 1000);
      const fractionalDay = raw - Math.floor(raw) + 0.0000001;
      const totalSeconds = Math.floor(86400 * fractionalDay);
      const seconds = totalSeconds % 60;
      const hours = Math.floor(totalSeconds / 3600);
      const minutes = Math.floor((totalSeconds % 3600) / 60);
      const d = new Date(
        dateInfo.getUTCFullYear(),
        dateInfo.getUTCMonth(),
        dateInfo.getUTCDate(),
        hours,
        minutes,
        seconds
      );
      return isNaN(d.getTime()) ? null : d;
    }
    return null;
  }

  let s = String(raw).trim();
  if (!s || s === '—' || s === 'NA' || s === 'N/A' || s === 'null' || s === 'undefined') return null;

  let isPM = false;
  let hasAMPM = false;
  if (/(\bAM\b|\bPM\b)/i.test(s)) {
    hasAMPM = true;
    isPM = /\bPM\b/i.test(s);
    s = s.replace(/\s*(AM|PM)\s*/gi, ' ').trim();
  }

  // Pattern 1: DD-Mon-YYYY or DD Mon YY (e.g. 22-Apr-2099 11:15:30)
  const monMatch = s.match(/^(\d{1,2})[-\s/]([A-Za-z]{3,9})[-\s/](\d{2,4})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/);
  if (monMatch) {
    const months = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
    const mStr = monMatch[2].toLowerCase().substring(0, 3);
    const m = months[mStr];
    if (m !== undefined) {
      const day = parseInt(monMatch[1], 10);
      let year = parseInt(monMatch[3], 10);
      if (year < 100) year += 2000;
      let hour = monMatch[4] ? parseInt(monMatch[4], 10) : 0;
      const min = monMatch[5] ? parseInt(monMatch[5], 10) : 0;
      const sec = monMatch[6] ? parseInt(monMatch[6], 10) : 0;
      if (hasAMPM) {
        if (isPM && hour < 12) hour += 12;
        if (!isPM && hour === 12) hour = 0;
      }
      const d = new Date(year, m, day, hour, min, sec);
      if (!isNaN(d.getTime())) return d;
    }
  }

  // Pattern 2: YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = s.match(/^(\d{4})[-\s/](\d{1,2})[-\s/](\d{1,2})(?:[T\s](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/);
  if (isoMatch) {
    const year = parseInt(isoMatch[1], 10);
    const month = parseInt(isoMatch[2], 10) - 1;
    const day = parseInt(isoMatch[3], 10);
    let hour = isoMatch[4] ? parseInt(isoMatch[4], 10) : 0;
    const min = isoMatch[5] ? parseInt(isoMatch[5], 10) : 0;
    const sec = isoMatch[6] ? parseInt(isoMatch[6], 10) : 0;
    if (hasAMPM) {
      if (isPM && hour < 12) hour += 12;
      if (!isPM && hour === 12) hour = 0;
    }
    const d = new Date(year, month, day, hour, min, sec);
    if (!isNaN(d.getTime())) return d;
  }

  // Pattern 3: DD/MM/YYYY or DD-MM-YY
  const dmyMatch = s.match(/^(\d{1,2})[-\s/](\d{1,2})[-\s/](\d{2,4})(?:[T\s](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/);
  if (dmyMatch) {
    const day = parseInt(dmyMatch[1], 10);
    const month = parseInt(dmyMatch[2], 10) - 1;
    let year = parseInt(dmyMatch[3], 10);
    if (year < 100) year += 2000;
    let hour = dmyMatch[4] ? parseInt(dmyMatch[4], 10) : 0;
    const min = dmyMatch[5] ? parseInt(dmyMatch[5], 10) : 0;
    const sec = dmyMatch[6] ? parseInt(dmyMatch[6], 10) : 0;
    if (hasAMPM) {
      if (isPM && hour < 12) hour += 12;
      if (!isPM && hour === 12) hour = 0;
    }
    const d = new Date(year, month, day, hour, min, sec);
    if (!isNaN(d.getTime())) return d;
  }

  const parsed = new Date(s);
  return isNaN(parsed.getTime()) ? null : parsed;
};

export const formatDisplayDate = (d, includeTime = false) => {
  if (!d || isNaN(d.getTime())) return '—';
  const day = String(d.getDate()).padStart(2, '0');
  const monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const month = monthNames[d.getMonth()];
  const year = d.getFullYear();

  if (includeTime) {
    let hours = d.getHours();
    const minutes = String(d.getMinutes()).padStart(2, '0');
    const ampm = hours >= 12 ? 'PM' : 'AM';
    hours = hours % 12 || 12;
    return `${day} ${month} ${year}, ${String(hours).padStart(2, '0')}:${minutes} ${ampm}`;
  }
  return `${day} ${month} ${year}`;
};

export const extractDateRange = (dateStrings = []) => {
  let minDate = null;
  let maxDate = null;
  let validCount = 0;

  dateStrings.forEach((val) => {
    const d = parseFlexibleDate(val);
    if (d) {
      validCount++;
      if (!minDate || d < minDate) minDate = d;
      if (!maxDate || d > maxDate) maxDate = d;
    }
  });

  if (!minDate || !maxDate) {
    return {
      hasDates: false,
      startDate: null,
      endDate: null,
      startDateStr: '—',
      endDateStr: '—',
      startDateTimeStr: '—',
      endDateTimeStr: '—',
      daysSpan: 0,
      validCount: 0
    };
  }

  const msPerDay = 1000 * 60 * 60 * 24;
  const startDay = new Date(minDate.getFullYear(), minDate.getMonth(), minDate.getDate()).getTime();
  const endDay = new Date(maxDate.getFullYear(), maxDate.getMonth(), maxDate.getDate()).getTime();
  const daysSpan = Math.max(1, Math.round((endDay - startDay) / msPerDay) + 1);

  return {
    hasDates: true,
    startDate: minDate,
    endDate: maxDate,
    startDateStr: formatDisplayDate(minDate, false),
    endDateStr: formatDisplayDate(maxDate, false),
    startDateTimeStr: formatDisplayDate(minDate, true),
    endDateTimeStr: formatDisplayDate(maxDate, true),
    daysSpan,
    validCount
  };
};

/**
 * Case- and punctuation-insensitive cell lookup helper.
 * Preserves numeric 0 and boolean false, ignores blank strings.
 */
export const getVal = (row, ...keys) => {
  if (!row || typeof row !== 'object') return '';
  for (const k of keys) {
    if (row[k] !== undefined && row[k] !== null && String(row[k]).trim() !== '') {
      return row[k];
    }
  }
  const actualKeys = Object.keys(row);
  for (const k of keys) {
    const target = String(k).toLowerCase().replace(/[^a-z0-9]/g, '');
    if (!target) continue;
    for (const actualKey of actualKeys) {
      if (actualKey.toLowerCase().replace(/[^a-z0-9]/g, '') === target) {
        if (row[actualKey] !== undefined && row[actualKey] !== null && String(row[actualKey]).trim() !== '') {
          return row[actualKey];
        }
      }
    }
  }
  return '';
};

const UPS_HEADER_HINTS = [
  'clientapptranscationreferencenumber',
  'clientapptransactionreferencenumber',
  'transcationreferencenumber',
  'transactionreferencenumber',
  'upsstatus',
  'purposename',
  'transactionpurposeid',
  'transactiondate',
  'ref1'
];

const GATEWAY_HEADER_HINTS = [
  'merchanttxnid',
  'atomtxnid',
  'atomtid',
  'reconstatus',
  'txnstatus',
  'bankrefno',
  'merchantorderno',
  'merchantordernumber',
  'atrn',
  'gatewaytracenumber',
  'cinnumber',
  'merchantorderamount',
  'statusdescription',
  'paymodecode',
  'transactionsuccessdatetime'
];

const normalizeHeaderCell = (val) =>
  String(val ?? '')
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .trim();

const normToken = (val) => normalizeHeaderCell(val).toLowerCase().replace(/[^a-z0-9]/g, '');

const isSummaryOrBlankRow = (arr) => {
  const nonEmpty = arr.map((v) => String(v ?? '').trim()).filter((v) => v !== '');
  if (nonEmpty.length === 0) return true;
  if (nonEmpty.length <= 2) {
    const joined = nonEmpty.join(' ').toLowerCase();
    if (/^(total|grand total|sub ?total|summary|end of report)/.test(joined)) return true;
  }
  return false;
};

/**
 * Parses an ArrayBuffer / Uint8Array into a SheetJS workbook while preserving
 * 16+ digit transaction IDs and leading zeros across .xlsx, .xls, .csv, and HTML-table exports.
 */
export const parsePaymentWorkbook = (buffer) => {
  const uint8 = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  try {
    return XLSX.read(uint8, { type: 'array', cellDates: false, raw: true });
  } catch {
    try {
      const text = new TextDecoder('utf-8').decode(uint8);
      return XLSX.read(text, { type: 'string', cellDates: false, raw: true });
    } catch {
      const text = new TextDecoder('windows-1252').decode(uint8);
      return XLSX.read(text, { type: 'string', cellDates: false, raw: true });
    }
  }
};

/**
 * Scans the top 25 rows of a worksheet to locate the actual table header row
 * (bypassing title banners / metadata rows common in SBI ePay & ATOM MIS downloads)
 * and extracts clean keyed row objects, skipping trailing summary/blank lines.
 */
export const extractSheetRowsWithHeaderScan = (sheet, mode = 'auto') => {
  if (!sheet) return [];
  const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '' });
  if (!aoa || aoa.length === 0) return [];

  const hints =
    mode === 'ups'
      ? UPS_HEADER_HINTS
      : mode === 'gateway'
      ? GATEWAY_HEADER_HINTS
      : [...UPS_HEADER_HINTS, ...GATEWAY_HEADER_HINTS];

  let bestRowIdx = 0;
  let bestScore = -1;
  const maxScan = Math.min(25, aoa.length);

  for (let r = 0; r < maxScan; r++) {
    const row = aoa[r];
    if (!Array.isArray(row)) continue;
    const tokens = row.map(normToken).filter(Boolean);
    if (tokens.length < 2) continue;

    let hintMatches = 0;
    tokens.forEach((tok) => {
      if (hints.some((h) => tok === h || tok.includes(h))) {
        hintMatches += 1;
      }
    });

    // Prefer exact domain header matches heavily; fall back to widest text row if generic
    const score = hintMatches * 100 + Math.min(tokens.length, 20);
    if (score > bestScore && (hintMatches > 0 || bestScore < 0)) {
      bestScore = score;
      bestRowIdx = r;
    }
  }

  const rawHeaders = aoa[bestRowIdx] || [];
  const seenCounts = new Map();
  const headers = rawHeaders.map((cell, idx) => {
    let base = normalizeHeaderCell(cell) || `__EMPTY_${idx}`;
    const count = (seenCounts.get(base) || 0) + 1;
    seenCounts.set(base, count);
    if (count > 1) base = `${base}_${count}`;
    return base;
  });

  const rows = [];
  for (let r = bestRowIdx + 1; r < aoa.length; r++) {
    const arr = aoa[r];
    if (!Array.isArray(arr) || isSummaryOrBlankRow(arr)) continue;
    const obj = {};
    let hasValue = false;
    for (let c = 0; c < headers.length; c++) {
      const val = arr[c] !== undefined && arr[c] !== null ? arr[c] : '';
      obj[headers[c]] = val;
      if (String(val).trim() !== '') hasValue = true;
    }
    if (hasValue) rows.push(obj);
  }
  return rows;
};

export const detectGatewayFromRows = (rows) => {
  if (!rows || rows.length === 0) return 'UNKNOWN';
  const keySet = new Set();
  const sampleCount = Math.min(rows.length, 5);
  for (let i = 0; i < sampleCount; i++) {
    Object.keys(rows[i] || {}).forEach((k) => {
      keySet.add(k.toLowerCase().replace(/[^a-z0-9]/g, ''));
    });
  }
  const keys = Array.from(keySet);

  const hasAtom = keys.some(
    (k) =>
      k.includes('atomtxnid') ||
      k.includes('atomtransactionid') ||
      k.includes('ntpltxnid') ||
      k.includes('merchanttxnid') ||
      k.includes('mertxnid') ||
      k.includes('atommid') ||
      k.includes('atomtid') ||
      k.includes('reconstatus') ||
      k.includes('discriminator')
  );
  if (hasAtom) return 'ATOM';

  const hasEpay = keys.some(
    (k) =>
      k.includes('atrn') ||
      k.includes('sbiepayref') ||
      k.includes('merchantorderno') ||
      k.includes('merchantordernumber') ||
      k.includes('gatewaytracenumber') ||
      k.includes('cinnumber') ||
      k.includes('paymodecode') ||
      k.includes('transactionsuccessdatetime')
  );
  if (hasEpay) return 'SBI_EPAY';

  return 'UNKNOWN';
};

export const pickDefaultSheetName = (wb, preferredPatterns = []) => {
  if (!wb || !wb.SheetNames || wb.SheetNames.length === 0) return '';
  const match = wb.SheetNames.find((s) =>
    preferredPatterns.some((pat) => s.toLowerCase().includes(pat))
  );
  if (match) return match;
  // Otherwise prefer first sheet that contains data rows
  const nonEmpty = wb.SheetNames.find((s) => {
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[s], { header: 1, raw: true, defval: '' });
    return aoa && aoa.length > 1;
  });
  return nonEmpty || wb.SheetNames[0];
};

export const extractGatewayRecord = (row, forcedType = 'auto') => {
  const hasAtomMarker =
    getVal(
      row,
      'Merchant Txn ID',
      'MerchantTxnID',
      'Mer Txn ID',
      'Merc Txn ID',
      'Merchant Transaction ID',
      'Atom Txn ID',
      'AtomTxnID',
      'Atom Transaction ID',
      'Atom TID',
      'NTPL Txn ID'
    ) !== '';
  const hasEpayMarker =
    getVal(
      row,
      'MERCHANT ORDER NO',
      'MerchantOrderNo',
      'Merchant Order Number',
      'ATRN',
      'SBIePay Ref ID',
      'SBI ePay Ref ID',
      'GATEWAY TRACE NUMBER',
      'CIN NUMBER'
    ) !== '';

  let isAtom = forcedType === 'atom';
  if (forcedType === 'auto') {
    if (hasAtomMarker && !hasEpayMarker) {
      isAtom = true;
    } else if (hasEpayMarker && !hasAtomMarker) {
      isAtom = false;
    } else if (row?._fileGateway === 'ATOM') {
      isAtom = true;
    } else if (row?._fileGateway === 'SBI_EPAY') {
      isAtom = false;
    } else {
      isAtom = hasAtomMarker;
    }
  }

  if (isAtom) {
    const primaryStatus = String(
      getVal(row, 'Txn Status', 'TxnStatus', 'Transaction Status', 'Txn State', 'Status')
    ).trim();
    const reconStatus = String(
      getVal(row, 'Recon Status', 'ReconStatus', 'Reconciliation Status')
    ).trim();
    const gatewayStatus = primaryStatus || reconStatus;

    return {
      gatewayName: 'ATOM',
      merchantName: String(getVal(row, 'Merchant Name', 'MerchantName')).trim(),
      merchantId: String(getVal(row, 'Merchant ID', 'MerchantID', 'MID', 'Atom MW MID')).trim(),
      clientCode: String(getVal(row, 'Client Code', 'ClientCode')).trim(),
      currency: String(getVal(row, 'Currency')).trim() || 'INR',
      product: String(getVal(row, 'Product', 'Product Name')).trim(),
      paymentMode: String(getVal(row, 'Discriminator', 'QR Transaction Type', 'Card Type', 'Scheme')).trim(),
      bankName: String(getVal(row, 'Bank Name', 'BankName')).trim(),
      settlementDate: String(getVal(row, 'Settlement Date', 'SettlementDate')).trim(),
      bookingDate: '',
      merchantRef: normalizeRef(
        getVal(
          row,
          'Merchant Txn ID',
          'MerchantTxnID',
          'Mer Txn ID',
          'Merc Txn ID',
          'Merchant Transaction ID',
          'Merchant Ref No',
          'Merchant Ref',
          'Order ID',
          'Customer Acc. No.'
        )
      ),
      gatewayTxnId: normalizeRef(
        getVal(row, 'Atom Txn ID', 'AtomTxnID', 'Atom Transaction ID', 'Atom TID', 'NTPL Txn ID')
      ),
      bankRefNo: normalizeRef(
        getVal(row, 'Bank Ref No', 'BankRefNo', 'Bank Reference No', 'RRN')
      ),
      authNo: normalizeRef(getVal(row, 'Auth No.', 'AuthNo', 'Auth Code')),
      amount: parseAmount(
        getVal(row, 'Amount', 'Txn Amount', 'Transaction Amount', 'Gross Txn Amount', 'Total Chargeable', 'Net Amount')
      ),
      gatewayStatus,
      reconStatus,
      description: String(getVal(row, 'Description', 'Remarks', 'Status Description')).trim(),
      txnDate: String(getVal(row, 'Txn Date', 'TxnDate', 'Transaction Date', 'Settlement Date', 'Recon Date')).trim(),
      customerName: String(getVal(row, 'Customer Name', 'Udf1', 'Billing Name')).trim(),
      customerEmail: String(getVal(row, 'Udf2', 'Email', 'Customer Email')).trim(),
      customerPhone: String(getVal(row, 'Udf3', 'Phone', 'Mobile', 'Customer Mobile')).trim(),
      raw: row
    };
  }

  // SBI ePay
  const epayPrimaryStatus = String(getVal(row, 'STATUS', 'Txn Status', 'Payment Status')).trim();
  const epayStatusDesc = String(getVal(row, 'STATUS DESCRIPTION', 'StatusDescription', 'DESCRIPTION')).trim();
  let gatewayStatus = epayPrimaryStatus || epayStatusDesc;
  // If SBI ePay status code is vague single character like "P" or blank while description clarifies
  if (epayPrimaryStatus && !isSuccessStatus(epayPrimaryStatus) && !isFailedStatus(epayPrimaryStatus) && epayStatusDesc) {
    if (isSuccessStatus(epayStatusDesc) || isFailedStatus(epayStatusDesc)) {
      gatewayStatus = epayStatusDesc;
    }
  }

  const rawEpayOrderNo = getVal(
    row,
    'MERCHANT ORDER NO',
    'MerchantOrderNo',
    'Merchant Order Number',
    'ORDER NO',
    'ORDER ID',
    'Order No',
    'Merchant Txn ID',
    'Merchant Ref'
  );
  const epayNormalizedRef = normalizeRef(rawEpayOrderNo);
  const epayExplicitStripped = normalizeRef(getVal(row, 'MERCHANT ORDER Number', 'Verifcation', 'Verification'));
  const epayBaseRef = extractBaseMerchantRef(rawEpayOrderNo) || (epayExplicitStripped && epayExplicitStripped !== epayNormalizedRef ? epayExplicitStripped : '');

  return {
    gatewayName: 'SBI_EPAY',
    merchantName: String(getVal(row, 'MERCHANT NAME', 'Merchant Name')).trim(),
    merchantId: String(getVal(row, 'MERCHANT ID', 'Merchant ID', 'MID')).trim(),
    clientCode: '',
    currency: String(getVal(row, 'TRANSACTION CURRENCY', 'SETTLEMENT CURRENCY', 'CURRENCY', 'Currency')).trim() || 'INR',
    product: String(getVal(row, 'MERCHANT OTHER DETAILS', 'OTHER DETAILS', 'Purpose', 'Description')).trim(),
    paymentMode: String(getVal(row, 'PAY MODE CODE', 'PayModeCode', 'Pay Mode')).trim(),
    bankName: String(getVal(row, 'GATEWAY NAME', 'GatewayName', 'Bank Name')).trim(),
    settlementDate: String(
      getVal(row, 'PAYOUT DATE & TIME', 'FUND RECIEVED DATE & TIME', 'FUND RECEIVED DATE & TIME', 'PAYOUT DATE', 'SETTLEMENT DATE', 'Settlement Date')
    ).trim(),
    bookingDate: String(
      getVal(row, 'TRANSACTION REQUEST DATE & TIME', 'TRANSACTION BOOKING DATE & TIME', 'Request Date')
    ).trim(),
    merchantRef: epayNormalizedRef,
    merchantBaseRef: epayBaseRef,
    gatewayTxnId: normalizeRef(
      getVal(row, 'ATRN', 'SBIePay Ref ID', 'SBI ePay Ref ID', 'Gateway Ref', 'Gateway Txn ID')
    ),
    bankRefNo: normalizeRef(
      getVal(row, 'GATEWAY TRACE NUMBER', 'GatewayTraceNumber', 'Bank Ref No', 'RRN')
    ),
    authNo: normalizeRef(getVal(row, 'CIN NUMBER', 'CinNumber', 'CIN')),
    amount: parseAmount(
      getVal(
        row,
        'MERCHANT ORDER AMOUNT',
        'ORDER AMOUNT',
        'TXN AMOUNT',
        'Amount',
        'GATEWAY POSTING AMOUNT',
        'PAYOUT AMOUNT'
      )
    ),
    gatewayStatus,
    reconStatus: epayStatusDesc,
    description: epayStatusDesc,
    txnDate: String(
      getVal(
        row,
        'TRANSACTION SUCCESS DATE & TIME',
        'TRANSACTION BOOKING DATE & TIME',
        'TRANSACTION REQUEST DATE & TIME',
        'Txn Date',
        'Settlement Date'
      )
    ).trim(),
    customerName: String(getVal(row, 'BILLING NAME', 'Customer Name', 'MERCHANT OTHER DETAILS', 'Other Details')).trim(),
    customerEmail: String(getVal(row, 'BILLING EMAIL ADDRESS', 'Email', 'Customer Email')).trim(),
    customerPhone: String(getVal(row, 'BILLING MOBILE NUMBER', 'Mobile', 'Phone')).trim(),
    raw: row
  };
};

const addToMultiMap = (map, key, value) => {
  if (!key) return;
  const list = map.get(key);
  if (list) list.push(value);
  else map.set(key, [value]);
};

const selectBestGatewayCandidate = (candidates = [], expectedAmount = 0) => {
  if (!candidates || candidates.length === 0) return { match: null, conflictNote: '', matchedIndices: [] };
  if (candidates.length === 1) {
    return { match: candidates[0], conflictNote: '', matchedIndices: [candidates[0]._origIndex] };
  }

  // Deduplicate exact repeated gateway entries (same gatewayName, merchantRef, status, amount, txnId)
  const successList = candidates.filter((c) => isSuccessStatus(c.gatewayStatus));
  const reversalList = candidates.filter((c) => isReversalOrRefundStatus(c.gatewayStatus));

  let chosen = candidates[0];
  let conflictNote = '';

  if (successList.length > 0 && reversalList.length > 0) {
    // Both a debit/success and reversal/refund exist for this merchantRef
    chosen = reversalList[0];
    conflictNote = `Gateway contains conflicting SUCCESS + ${reversalList[0].gatewayStatus} entries for this ref.`;
  } else if (successList.length > 0) {
    // Prefer exact amount match among multiple success rows if available
    const exactAmt =
      expectedAmount > 0
        ? successList.find((c) => c.amount > 0 && Math.abs(c.amount - expectedAmount) <= 1)
        : null;
    chosen = exactAmt || successList[0];
    const distinctSuccessTxnIds = new Set(successList.map((c) => c.gatewayTxnId || c.bankRefNo).filter(Boolean));
    if (distinctSuccessTxnIds.size > 1) {
      conflictNote = `Duplicate PAID gateway entries detected (${distinctSuccessTxnIds.size} distinct txn IDs)! Check for double debit.`;
    }
  } else {
    const exactAmt =
      expectedAmount > 0
        ? candidates.find((c) => c.amount > 0 && Math.abs(c.amount - expectedAmount) <= 1)
        : null;
    chosen = exactAmt || candidates[0];
  }

  // Mark matched candidate plus identical failed/retry attempts sharing the same merchantRef as resolved
  // ONLY keep distinct paid duplicates (multiple distinct paid txn IDs) unmatched? Actually mark all rows
  // sharing the same merchantRef EXCEPT extra distinct paid transactions so double-debits remain visible.
  const matchedIndices = [chosen._origIndex];
  candidates.forEach((c) => {
    if (c._origIndex === chosen._origIndex) return;
    const isExtraDistinctSuccess =
      isSuccessStatus(c.gatewayStatus) &&
      chosen.gatewayTxnId &&
      c.gatewayTxnId &&
      c.gatewayTxnId !== chosen.gatewayTxnId;
    if (!isExtraDistinctSuccess) {
      matchedIndices.push(c._origIndex);
    }
  });

  return { match: chosen, conflictNote, matchedIndices };
};

/**
 * Core reconciliation engine comparing UPS records against ATOM & SBI ePay gateway records.
 */
export const reconcilePayments = (
  upsRawRows = [],
  gatewayRawRows = [],
  { gatewayType = 'auto', upsDateRange = null, gatewayDateRange = null } = {}
) => {
  if (!upsRawRows.length && !gatewayRawRows.length) {
    return {
      reconciledRecords: [],
      kpiSummary: {
        total: 0,
        actionNeededCount: 0,
        actionNeededAmount: 0,
        reconciledCount: 0,
        reconciledAmount: 0,
        bothFailedCount: 0,
        discrepancyCount: 0,
        discrepancyAmount: 0,
        missingInGatewayCount: 0,
        missingInGatewayPaidCount: 0,
        missingInUpsCount: 0,
        missingInUpsPaidCount: 0,
        missingInUpsPaidAmount: 0,
        rnsCount: 0,
        rnsAmount: 0,
        atomTicketCount: 0,
        epayTicketCount: 0,
        dateSummary: {
          hasDates: false,
          startDate: null,
          endDate: null,
          startDateStr: '—',
          endDateStr: '—',
          startDateTimeStr: '—',
          endDateTimeStr: '—',
          daysSpan: 0,
          validCount: 0,
          upsStartDateStr: '—',
          upsEndDateStr: '—',
          upsStartDateTimeStr: '—',
          upsEndDateTimeStr: '—',
          upsDaysSpan: 0,
          upsCount: 0,
          gatewayStartDateStr: '—',
          gatewayEndDateStr: '—',
          gatewayStartDateTimeStr: '—',
          gatewayEndDateTimeStr: '—',
          gatewayDaysSpan: 0,
          gatewayCount: 0,
          hasDiscrepancy: false
        }
      },
      uniquePurposes: []
    };
  }

  // 1. Index Gateway Records in O(1) lookup maps
  const gatewayByMerchantRef = new Map();
  const gatewayByNumericRef = new Map();
  const gatewayByTxnId = new Map();
  const gatewayByBankRef = new Map();
  const allGatewayRecords = [];
  const seenCrossFileGatewayKeys = new Set();

  gatewayRawRows.forEach((row) => {
    const gRec = extractGatewayRecord(row, gatewayType);
    const hasAnyIdentifier = gRec.merchantRef || gRec.gatewayTxnId || gRec.bankRefNo;
    if (!hasAnyIdentifier) return;

    // Deduplicate identical rows uploaded across overlapping gateway files
    if (row?._sourceFileId) {
      const dedupeKey = `${gRec.gatewayName}|${gRec.merchantRef}|${gRec.gatewayTxnId}|${normalizeText(gRec.gatewayStatus)}|${gRec.amount}`;
      const srcTag = `${dedupeKey}|file:${row._sourceFileId}`;
      // Only skip if we ALREADY saw this exact transaction in a DIFFERENT file
      if (seenCrossFileGatewayKeys.has(dedupeKey) && !seenCrossFileGatewayKeys.has(srcTag)) {
        return;
      }
      seenCrossFileGatewayKeys.add(dedupeKey);
      seenCrossFileGatewayKeys.add(srcTag);
    }

    const indexedRec = { ...gRec, _origIndex: allGatewayRecords.length };
    allGatewayRecords.push(indexedRec);

    addToMultiMap(gatewayByMerchantRef, gRec.merchantRef, indexedRec);
    const numMerchantRef = normalizeNumericRef(gRec.merchantRef);
    addToMultiMap(gatewayByNumericRef, numMerchantRef, indexedRec);

    if (gRec.merchantBaseRef && gRec.merchantBaseRef !== gRec.merchantRef) {
      addToMultiMap(gatewayByMerchantRef, gRec.merchantBaseRef, indexedRec);
      const numBaseRef = normalizeNumericRef(gRec.merchantBaseRef);
      addToMultiMap(gatewayByNumericRef, numBaseRef, indexedRec);
    }

    if (isMeaningfulRef(gRec.gatewayTxnId)) {
      addToMultiMap(gatewayByTxnId, gRec.gatewayTxnId, indexedRec);
    }
    if (isMeaningfulRef(gRec.bankRefNo)) {
      addToMultiMap(gatewayByBankRef, gRec.bankRefNo, indexedRec);
    }
  });

  const purposes = new Set();
  const matchedGatewayIndices = new Set();
  const results = [];
  const seenCrossFileUpsKeys = new Set();

  // 2. Iterate UPS Records and Cross-Reference against Gateways
  upsRawRows.forEach((row, idx) => {
    const rawUpsTxnRef = getVal(
      row,
      'CLIENTAPPTRANSCATIONREFERENCENUMBER',
      'CLIENTAPPTRANSACTIONREFERENCENUMBER',
      'ClientAppTranscationReferenceNumber',
      'ClientAppTransactionReferenceNumber',
      'Client App Txn Ref',
      'Merchant Order No',
      'Merchant Txn ID',
      'Order Id',
      'Txn Ref'
    );
    const upsBaseTxnRef = extractBaseMerchantRef(rawUpsTxnRef);
    const upsTxnRef = upsBaseTxnRef || normalizeRef(rawUpsTxnRef);
    const upsFullTxnRef = normalizeRef(rawUpsTxnRef);
    const upsClientAppId = normalizeRef(getVal(row, 'CLIENTAPPLICATIONID', 'ClientApplicationId'));
    const upsBankRefRaw = getVal(
      row,
      'TRANSCATIONREFERENCENUMBER',
      'TRANSACTIONREFERENCENUMBER',
      'TranscationReferenceNumber',
      'TransactionReferenceNumber',
      'Bank Ref',
      'ATRN',
      'Gateway Ref'
    );
    const upsBankRef = isMeaningfulRef(upsBankRefRaw) ? normalizeRef(upsBankRefRaw) : '';
    const prn = String(
      getVal(row, 'REF1', 'ref1', 'PRN', 'prn', 'Register No', 'Reg No', 'Candidate Code', 'Student ID')
    ).trim();
    const studentName = String(getVal(row, 'NAME', 'Student Name', 'Candidate Name', 'name')).trim();
    const purpose =
      String(getVal(row, 'PURPOSENAME', 'PurposeName', 'Purpose', 'Fee Purpose', 'Description')).trim() ||
      'General Fee';
    const amount = parseAmount(getVal(row, 'AMOUNT', 'amount', 'Fee', 'Total Amount', 'Total'));
    const upsStatus =
      String(getVal(row, 'UPSSTATUS', 'upsstatus', 'UPS Status', 'Status', 'Payment Status')).trim() || 'Pending';
    const txnDate = String(
      getVal(row, 'TRANSACTIONDATE', 'TransactionDate', 'Date', 'Created At', 'Txn Date')
    ).trim();

    if (!upsTxnRef && !upsBankRef && !prn && !studentName) return;

    // Deduplicate identical rows if user uploaded overlapping UPS files
    if (row?._sourceFileId && upsTxnRef) {
      const upsKey = `${upsTxnRef}|${prn}|${normalizeText(upsStatus)}|${amount}`;
      const srcTag = `${upsKey}|file:${row._sourceFileId}`;
      if (seenCrossFileUpsKeys.has(upsKey) && !seenCrossFileUpsKeys.has(srcTag)) {
        return;
      }
      seenCrossFileUpsKeys.add(upsKey);
      seenCrossFileUpsKeys.add(srcTag);
    }

    if (purpose) purposes.add(purpose);

    // Multi-tier O(1) lookup: Primary Merchant Ref -> Base/Full Ref (strips SBI ePay _CLIENTID suffix) -> Numeric Zero-Trimmed -> Secondary Bank/ATRN Ref
    let candidates = upsTxnRef ? gatewayByMerchantRef.get(upsTxnRef) : null;
    let matchMethod = candidates ? 'Merchant Ref' : '';

    if (!candidates && upsFullTxnRef && upsFullTxnRef !== upsTxnRef) {
      candidates = gatewayByMerchantRef.get(upsFullTxnRef);
      if (candidates) matchMethod = 'Full Merchant Order Ref';
    }

    if (!candidates && upsTxnRef && upsClientAppId) {
      candidates = gatewayByMerchantRef.get(`${upsTxnRef}${upsClientAppId}`);
      if (candidates) matchMethod = 'Merchant Order No (_ClientID)';
    }

    if (!candidates && upsTxnRef) {
      const numRef = normalizeNumericRef(upsTxnRef);
      if (numRef) {
        candidates = gatewayByNumericRef.get(numRef);
        if (candidates) matchMethod = 'Numeric Ref (Zero-Trimmed)';
      }
    }

    if (!candidates && upsBankRef) {
      candidates =
        gatewayByTxnId.get(upsBankRef) ||
        gatewayByBankRef.get(upsBankRef) ||
        gatewayByMerchantRef.get(upsBankRef);
      if (candidates) matchMethod = 'Bank Ref / ATRN Fallback';
    }

    if (!candidates && upsTxnRef) {
      candidates = gatewayByTxnId.get(upsTxnRef) || gatewayByBankRef.get(upsTxnRef);
      if (candidates) matchMethod = 'Gateway Txn/Bank Ref Fallback';
    }

    const { match: gMatch, conflictNote, matchedIndices } = selectBestGatewayCandidate(candidates, amount);
    matchedIndices.forEach((mIdx) => matchedGatewayIndices.add(mIdx));

    const upsIsSuccess = isSuccessStatus(upsStatus);
    const upsIsFailed = isFailedStatus(upsStatus);

    let category = 'MISSING_IN_GATEWAY';
    let remarks = upsIsSuccess
      ? 'WARNING: Marked Success/Reconciled in UPS, but not found in uploaded Gateway report(s).'
      : 'No transaction found in payment gateway report.';

    if (gMatch) {
      const gatewayIsSuccess = isSuccessStatus(gMatch.gatewayStatus);
      const gatewayIsFailed = isFailedStatus(gMatch.gatewayStatus);
      const gatewayHasRefundOrReversal =
        isReversalOrRefundStatus(gMatch.gatewayStatus) || isReversalOrRefundStatus(gMatch.reconStatus);
      const hasAmountMismatch = amount > 0 && gMatch.amount > 0 && Math.abs(amount - gMatch.amount) > 1;

      if (gatewayHasRefundOrReversal && upsIsSuccess) {
        category = 'DISCREPANCY';
        remarks = `WARNING: UPS marked Complete, but Gateway shows Reversal/Refund (${gMatch.reconStatus || gMatch.gatewayStatus}).`;
      } else if (upsIsFailed && gatewayIsSuccess) {
        category = 'ACTION_NEEDED';
        const reconNorm = normalizeText(gMatch.reconStatus);
        if (gMatch.gatewayName === 'ATOM' && reconNorm === 'RNS') {
          remarks = 'CRITICAL: Paid in ATOM (OK) with Recon Status RNS (Not Settled) while UPS shows Failed/Pending. Raise ATOM Recon Ticket & sync UPS!';
        } else if (gMatch.gatewayName === 'ATOM' && reconNorm === 'RS') {
          remarks = `CRITICAL: Paid & Settled in ATOM (RS${gMatch.settlementDate ? ' on ' + gMatch.settlementDate : ''}), but marked Failed/Pending in UPS. Fee sync required!`;
        } else if (gMatch.gatewayName === 'SBI_EPAY') {
          remarks = `CRITICAL: Paid in SBI ePay (${gMatch.reconStatus || gMatch.gatewayStatus}${gMatch.settlementDate ? ' — Payout: ' + gMatch.settlementDate : ''}) while UPS shows Failed/Pending. Fee sync / ePay ticket required!`;
        } else {
          remarks = 'CRITICAL: Paid in Gateway but marked Failed/Pending in UPS. Fee sync required!';
        }
      } else if (upsIsSuccess && gatewayIsSuccess) {
        if (hasAmountMismatch) {
          category = 'DISCREPANCY';
          remarks = `WARNING: Both succeeded, but Amount Mismatch detected (UPS ₹${amount} vs Gateway ₹${gMatch.amount}).`;
        } else if (
          gMatch.reconStatus &&
          isFailedStatus(gMatch.reconStatus) &&
          !isSuccessStatus(gMatch.reconStatus)
        ) {
          category = 'DISCREPANCY';
          remarks = `WARNING: Gateway Recon Status is ${gMatch.reconStatus} despite Txn Status ${gMatch.gatewayStatus}.`;
        } else {
          category = 'RECONCILED';
          remarks = 'Verified: Payment is fully recorded in both UPS and Gateway.';
        }
      } else if (upsIsSuccess && gatewayIsFailed) {
        category = 'DISCREPANCY';
        remarks = 'WARNING: Marked Complete in UPS, but Gateway reports Failed / Reversed.';
      } else if (upsIsFailed && gatewayIsFailed) {
        category = 'BOTH_FAILED';
        remarks = 'Clean Fail: Both systems confirm incomplete/failed payment. No funds held.';
      } else {
        category = 'DISCREPANCY';
        remarks = `Status divergence: UPS (${upsStatus}) vs Gateway (${gMatch.gatewayStatus}).`;
      }

      if (hasAmountMismatch && category !== 'DISCREPANCY') {
        remarks += ` [Amount Mismatch: UPS ₹${amount} vs Gateway ₹${gMatch.amount}]`;
      }
      if (matchMethod && matchMethod !== 'Merchant Ref') {
        remarks += ` [Matched via ${matchMethod}]`;
      }
      if (conflictNote) {
        remarks += ` [${conflictNote}]`;
      }
    }

    results.push({
      id: `ups_${idx}`,
      refNo: upsTxnRef || upsBankRef || '—',
      upsBankRef: upsBankRef || '—',
      prn,
      studentName,
      purpose,
      amount,
      upsStatus,
      upsDate: txnDate,
      gatewayMatched: !!gMatch,
      gatewayName: gMatch ? (gMatch.gatewayName === 'SBI_EPAY' ? 'SBI ePay' : 'ATOM') : '—',
      gatewayTxnId: gMatch && gMatch.gatewayTxnId ? gMatch.gatewayTxnId : '—',
      gatewayBankRef: gMatch && gMatch.bankRefNo ? gMatch.bankRefNo : '—',
      gatewayAuthNo: gMatch && gMatch.authNo ? gMatch.authNo : '—',
      gatewayAmount: gMatch ? gMatch.amount : 0,
      gatewayStatus: gMatch ? gMatch.gatewayStatus : 'NOT_FOUND',
      reconStatus: gMatch ? gMatch.reconStatus : '',
      settlementDate: gMatch ? gMatch.settlementDate : '',
      paymentMode: gMatch ? gMatch.paymentMode : '',
      bankName: gMatch ? gMatch.bankName : '',
      merchantName: gMatch ? gMatch.merchantName : '',
      merchantId: gMatch ? gMatch.merchantId : String(getVal(row, 'CLIENTAPPLICATIONID') || '').trim(),
      clientCode: gMatch ? gMatch.clientCode : String(getVal(row, 'REF2') || '').trim(),
      product: gMatch ? gMatch.product : '',
      currency: gMatch ? gMatch.currency : 'INR',
      gatewayDesc: gMatch ? gMatch.description : '—',
      gatewayDate: gMatch ? gMatch.txnDate : '—',
      gatewayBookingDate: gMatch ? gMatch.bookingDate : '',
      category,
      remarks,
      rawUps: row,
      rawGateway: gMatch ? gMatch.raw : null,
      sourceUpsFile: row?._sourceFileName || '',
      sourceGatewayFile: gMatch ? gMatch.raw?._sourceFileName || '' : ''
    });
  });

  // 3. Collect unmatched Gateway records (missing in UPS or distinct double-debit gateway rows)
  allGatewayRecords.forEach((g, idx) => {
    if (!matchedGatewayIndices.has(idx)) {
      const gatewayIsSuccess = isSuccessStatus(g.gatewayStatus);
      const refCandidates = [g.merchantRef, g.merchantBaseRef].filter(Boolean);
      const isDuplicateRefInGateway = refCandidates.some((key) =>
        (gatewayByMerchantRef.get(key) || []).some((cand) => matchedGatewayIndices.has(cand._origIndex))
      );

      results.push({
        id: `gateway_${idx}`,
        refNo: g.merchantBaseRef || g.merchantRef || g.gatewayTxnId || '—',
        upsBankRef: '—',
        prn: 'UNKNOWN (Gateway Only)',
        studentName: g.customerName || g.customerEmail || '—',
        purpose: isDuplicateRefInGateway ? 'Duplicate Gateway Settlement' : 'Unrecorded in UPS',
        amount: g.amount,
        upsStatus: isDuplicateRefInGateway ? 'DUPLICATE_IN_GW' : 'MISSING',
        upsDate: '—',
        gatewayMatched: false,
        gatewayName: g.gatewayName === 'SBI_EPAY' ? 'SBI ePay' : 'ATOM',
        gatewayTxnId: g.gatewayTxnId || '—',
        gatewayBankRef: g.bankRefNo || '—',
        gatewayAuthNo: g.authNo || '—',
        gatewayAmount: g.amount,
        gatewayStatus: g.gatewayStatus || 'UNKNOWN',
        reconStatus: g.reconStatus || '',
        settlementDate: g.settlementDate || '',
        paymentMode: g.paymentMode || '',
        bankName: g.bankName || '',
        merchantName: g.merchantName || '',
        merchantId: g.merchantId || '',
        clientCode: g.clientCode || '',
        product: g.product || '',
        currency: g.currency || 'INR',
        gatewayDesc: g.description || '—',
        gatewayDate: g.txnDate || '—',
        gatewayBookingDate: g.bookingDate || '',
        category: 'MISSING_IN_UPS',
        remarks: isDuplicateRefInGateway
          ? 'Duplicate PAID attempt in Gateway for a ref already matched in UPS. Audit for refund/double-debit.'
          : gatewayIsSuccess
          ? 'CRITICAL: Gateway processed fee (SUCCESS), but transaction record is absent from UPS report.'
          : 'Unlinked failed attempt recorded on gateway.',
        rawUps: null,
        rawGateway: g.raw,
        sourceUpsFile: '',
        sourceGatewayFile: g.raw?._sourceFileName || ''
      });
    }
  });

  // 4. Calculate KPI metrics
  let actionNeededCount = 0;
  let actionNeededAmount = 0;
  let reconciledCount = 0;
  let reconciledAmount = 0;
  let bothFailedCount = 0;
  let discrepancyCount = 0;
  let discrepancyAmount = 0;
  let missingInGatewayCount = 0;
  let missingInGatewayPaidCount = 0;
  let missingInUpsCount = 0;
  let missingInUpsPaidCount = 0;
  let missingInUpsPaidAmount = 0;
  let rnsCount = 0;
  let rnsAmount = 0;

  results.forEach((r) => {
    if (r.gatewayName === 'ATOM' && normalizeText(r.reconStatus) === 'RNS') {
      rnsCount++;
      rnsAmount += r.gatewayAmount || r.amount || 0;
    }
    if (r.category === 'ACTION_NEEDED') {
      actionNeededCount++;
      actionNeededAmount += r.gatewayAmount || r.amount || 0;
    } else if (r.category === 'RECONCILED') {
      reconciledCount++;
      reconciledAmount += r.amount || r.gatewayAmount || 0;
    } else if (r.category === 'BOTH_FAILED') {
      bothFailedCount++;
    } else if (r.category === 'DISCREPANCY') {
      discrepancyCount++;
      discrepancyAmount += r.amount || r.gatewayAmount || 0;
    } else if (r.category === 'MISSING_IN_GATEWAY') {
      missingInGatewayCount++;
      if (isSuccessStatus(r.upsStatus)) missingInGatewayPaidCount++;
    } else if (r.category === 'MISSING_IN_UPS') {
      missingInUpsCount++;
      if (isSuccessStatus(r.gatewayStatus)) {
        missingInUpsPaidCount++;
        missingInUpsPaidAmount += r.gatewayAmount || r.amount || 0;
      }
    }
  });

  const atomTicketCount = results.filter(
    (r) => r.gatewayName === 'ATOM' && r.category === 'ACTION_NEEDED'
  ).length;
  const epayTicketCount = results.filter(
    (r) => r.gatewayName === 'SBI ePay' && r.category === 'ACTION_NEEDED'
  ).length;

  // 5. Calculate date summary across UPS and Gateway
  const effectiveUpsRange =
    upsDateRange ||
    extractDateRange(
      upsRawRows.map((r) =>
        getVal(
          r,
          'TRANSACTIONDATE',
          'TransactionDate',
          'Date',
          'Created At',
          'TRANSACTION_DATE',
          'Txn Date',
          'TxnDate',
          'CLIENTSYNCDATE'
        )
      )
    );
  const effectiveGwRange =
    gatewayDateRange ||
    extractDateRange(gatewayRawRows.map((r) => extractGatewayRecord(r, gatewayType).txnDate));

  const allDates = [];
  results.forEach((r) => {
    if (r.upsDate && r.upsDate !== '—') allDates.push(r.upsDate);
    if (r.gatewayDate && r.gatewayDate !== '—') allDates.push(r.gatewayDate);
  });
  const overallDateRange = extractDateRange(allDates);

  const dateSummary = {
    ...overallDateRange,
    upsStartDateStr: effectiveUpsRange.startDateStr,
    upsEndDateStr: effectiveUpsRange.endDateStr,
    upsStartDateTimeStr: effectiveUpsRange.startDateTimeStr,
    upsEndDateTimeStr: effectiveUpsRange.endDateTimeStr,
    upsDaysSpan: effectiveUpsRange.daysSpan,
    upsCount: upsRawRows.length,
    gatewayStartDateStr: effectiveGwRange.startDateStr,
    gatewayEndDateStr: effectiveGwRange.endDateStr,
    gatewayStartDateTimeStr: effectiveGwRange.startDateTimeStr,
    gatewayEndDateTimeStr: effectiveGwRange.endDateTimeStr,
    gatewayDaysSpan: effectiveGwRange.daysSpan,
    gatewayCount: gatewayRawRows.length,
    hasDiscrepancy:
      effectiveUpsRange.hasDates &&
      effectiveGwRange.hasDates &&
      (effectiveUpsRange.startDateStr !== effectiveGwRange.startDateStr ||
        effectiveUpsRange.endDateStr !== effectiveGwRange.endDateStr)
  };

  return {
    reconciledRecords: results,
    kpiSummary: {
      total: results.length,
      actionNeededCount,
      actionNeededAmount,
      reconciledCount,
      reconciledAmount,
      bothFailedCount,
      discrepancyCount,
      discrepancyAmount,
      missingInGatewayCount,
      missingInGatewayPaidCount,
      missingInUpsCount,
      missingInUpsPaidCount,
      missingInUpsPaidAmount,
      rnsCount,
      rnsAmount,
      atomTicketCount,
      epayTicketCount,
      dateSummary
    },
    uniquePurposes: Array.from(purposes).sort()
  };
};

/**
 * Forces long identifier/numeric columns in a SheetJS worksheet to text (@) so Excel
 * never converts 17-digit transaction references into scientific notation (e.g. 2.02612E+16).
 */
export const forceTextColumns = (ws, headerNames = []) => {
  if (!ws || !ws['!ref']) return;
  const range = XLSX.utils.decode_range(ws['!ref']);
  const targetCols = new Set();
  for (let c = range.s.c; c <= range.e.c; c++) {
    const hdrCell = ws[XLSX.utils.encode_cell({ r: range.s.r, c })];
    const hdr = hdrCell ? String(hdrCell.v || '').trim() : '';
    if (headerNames.includes(hdr)) targetCols.add(c);
  }
  for (let r = range.s.r + 1; r <= range.e.r; r++) {
    targetCols.forEach((c) => {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (cell && cell.v !== undefined && cell.v !== null && cell.v !== '') {
        cell.t = 's';
        cell.v = String(cell.v);
        cell.z = '@';
      }
    });
  }
};

export const UPS_FAILED_SHEET_HEADERS = [
  'TRANSACTIONDATE',
  'CLIENTAPPLICATIONID',
  'NAME',
  'TRANSACTIONPURPOSEID',
  'PURPOSENAME',
  'AMOUNT',
  'CLIENTAPPTRANSCATIONREFERENCENUMBER',
  'TRANSCATIONREFERENCENUMBER',
  'DESCRIPTION',
  'OTHERPARAMETERS',
  'REF1',
  'REF2',
  'REF3',
  'REF4',
  'REF5',
  'CLIENTSYNCDATE',
  'UPSSTATUS'
];

export const ATOM_TRANSACTION_FALLBACK_HEADERS = [
  'Merchant Name',
  'Merchant ID',
  'Client Code',
  'Atom Txn ID',
  'Merchant Txn ID',
  'Verification',
  'Amount',
  'Currency',
  'Txn Date',
  'Product',
  'Txn Type',
  'Bank Name',
  'Txn Status',
  'Recon Status',
  'Bank Ref No',
  'Auth No.',
  'Customer Acc. No.',
  'IFSC Code',
  'Settlement Date',
  'Merchant Type',
  'Discriminator',
  'Description',
  'Udf2',
  'Udf3'
];

export const EPAY_TRANSACTION_FALLBACK_HEADERS = [
  'TRANSACTION REQUEST DATE & TIME',
  'TRANSACTION SUCCESS DATE & TIME',
  'ATRN',
  'MERCHANT ORDER NO',
  'GATEWAY TRACE NUMBER',
  'MERCHANT ORDER AMOUNT',
  'STATUS',
  'STATUS DESCRIPTION',
  'GATEWAY NAME',
  'PAY MODE CODE',
  'CIN NUMBER',
  'BILLING NAME',
  'BILLING EMAIL ADDRESS',
  'BILLING MOBILE NUMBER'
];

const pickUpsField = (rawUps, key, fallback = '') => {
  if (rawUps && rawUps[key] !== undefined && rawUps[key] !== null && rawUps[key] !== '') {
    return rawUps[key];
  }
  return fallback;
};

const stripInternalKeys = (obj) => {
  if (!obj || typeof obj !== 'object') return {};
  const clean = {};
  Object.keys(obj).forEach((k) => {
    if (!k.startsWith('_')) {
      clean[k] = obj[k];
    }
  });
  return clean;
};

const buildUpsFailedRow = (r, gatewayStatusColName) => {
  const u = r.rawUps || {};
  const row = {
    TRANSACTIONDATE: pickUpsField(u, 'TRANSACTIONDATE', r.upsDate !== '—' ? r.upsDate : ''),
    CLIENTAPPLICATIONID: pickUpsField(u, 'CLIENTAPPLICATIONID', r.merchantId || ''),
    NAME: pickUpsField(u, 'NAME', r.studentName || ''),
    TRANSACTIONPURPOSEID: pickUpsField(u, 'TRANSACTIONPURPOSEID', ''),
    PURPOSENAME: pickUpsField(u, 'PURPOSENAME', r.purpose || ''),
    AMOUNT: pickUpsField(u, 'AMOUNT', r.amount || r.gatewayAmount || 0),
    CLIENTAPPTRANSCATIONREFERENCENUMBER: pickUpsField(
      u,
      'CLIENTAPPTRANSCATIONREFERENCENUMBER',
      pickUpsField(u, 'CLIENTAPPTRANSACTIONREFERENCENUMBER', r.refNo !== '—' ? r.refNo : '')
    ),
    TRANSCATIONREFERENCENUMBER: pickUpsField(
      u,
      'TRANSCATIONREFERENCENUMBER',
      pickUpsField(u, 'TRANSACTIONREFERENCENUMBER', r.upsBankRef !== '—' ? r.upsBankRef : 'NA')
    ),
    DESCRIPTION: pickUpsField(u, 'DESCRIPTION', ''),
    OTHERPARAMETERS: pickUpsField(u, 'OTHERPARAMETERS', ''),
    REF1: pickUpsField(u, 'REF1', r.prn !== 'UNKNOWN (Gateway Only)' ? r.prn : ''),
    REF2: pickUpsField(u, 'REF2', r.clientCode || ''),
    REF3: pickUpsField(u, 'REF3', ''),
    REF4: pickUpsField(u, 'REF4', ''),
    REF5: pickUpsField(u, 'REF5', ''),
    CLIENTSYNCDATE: pickUpsField(u, 'CLIENTSYNCDATE', ''),
    UPSSTATUS: pickUpsField(u, 'UPSSTATUS', r.upsStatus || '')
  };
  row[gatewayStatusColName] = r.gatewayStatus !== 'NOT_FOUND' ? r.gatewayStatus : '';
  return row;
};

/**
 * Selects only ACTION_NEEDED (UPS Failed / Gateway Paid) ATOM records in source order.
 */
export const getAtomTicketRecords = (reconciledRecords = []) =>
  (reconciledRecords || []).filter(
    (r) => r.gatewayName === 'ATOM' && r.category === 'ACTION_NEEDED'
  );

/**
 * Selects only ACTION_NEEDED (UPS Failed / Gateway Paid) SBI ePay records in source order.
 */
export const getEpayTicketRecords = (reconciledRecords = []) =>
  (reconciledRecords || []).filter(
    (r) => r.gatewayName === 'SBI ePay' && r.category === 'ACTION_NEEDED'
  );

/**
 * Builds the exact 2-sheet ATOM Reconciliation Ticket Excel ("UPS failed" + "Atom transaction")
 * matching the university technical team's uploaded workbook structure.
 */
export const buildAtomTicketWorkbook = (reconciledRecords = []) => {
  const records = getAtomTicketRecords(reconciledRecords);
  const wb = XLSX.utils.book_new();

  // Sheet 1: UPS failed (exact columns A-Q + Atom)
  const upsHeaders = [...UPS_FAILED_SHEET_HEADERS, 'Atom'];
  const upsRows = records.map((r) => buildUpsFailedRow(r, 'Atom'));
  const wsUps = upsRows.length
    ? XLSX.utils.json_to_sheet(upsRows, { header: upsHeaders })
    : XLSX.utils.aoa_to_sheet([upsHeaders]);
  wsUps['!cols'] = upsHeaders.map((h) => ({ wch: Math.max(h.length + 3, 14) }));
  forceTextColumns(wsUps, [
    'CLIENTAPPTRANSCATIONREFERENCENUMBER',
    'TRANSCATIONREFERENCENUMBER',
    'REF1'
  ]);
  XLSX.utils.book_append_sheet(wb, wsUps, 'UPS failed');

  // Sheet 2: Atom transaction (exact raw columns preserved from uploaded ATOM sheet)
  const atomRawRows = records.map((r) => {
    const clean = stripInternalKeys(r.rawGateway);
    if (Object.keys(clean).length > 0) return clean;
    return {
      'Merchant Name': r.merchantName || 'KANNUR UNIVERSITY',
      'Merchant ID': r.merchantId || '',
      'Client Code': r.clientCode || '',
      'Atom Txn ID': r.gatewayTxnId !== '—' ? r.gatewayTxnId : '',
      'Merchant Txn ID': r.refNo !== '—' ? r.refNo : '',
      Verification: r.refNo !== '—' ? r.refNo : '',
      Amount: r.gatewayAmount || r.amount || 0,
      Currency: r.currency || 'INR',
      'Txn Date': r.gatewayDate !== '—' ? r.gatewayDate : '',
      Product: r.product || 'UNIVERSITY_FEES',
      'Txn Type': 'sale',
      'Bank Name': r.bankName || '',
      'Txn Status': r.gatewayStatus !== 'NOT_FOUND' ? r.gatewayStatus : '',
      'Recon Status': r.reconStatus || '',
      'Bank Ref No': r.gatewayBankRef !== '—' ? r.gatewayBankRef : '',
      'Auth No.': r.gatewayAuthNo !== '—' ? r.gatewayAuthNo : '',
      'Customer Acc. No.': '',
      'IFSC Code': '',
      'Settlement Date': r.settlementDate || '',
      'Merchant Type': 'MERCHANT',
      Discriminator: r.paymentMode || '',
      Description: r.gatewayDesc !== '—' ? r.gatewayDesc : '',
      Udf2: '',
      Udf3: ''
    };
  });

  // Preserve union of exact raw headers in first-seen order
  const atomHeaderSet = [];
  const seenHdr = new Set();
  atomRawRows.forEach((row) => {
    Object.keys(row).forEach((k) => {
      if (!seenHdr.has(k)) {
        seenHdr.add(k);
        atomHeaderSet.push(k);
      }
    });
  });
  const finalAtomHeaders = atomHeaderSet.length ? atomHeaderSet : ATOM_TRANSACTION_FALLBACK_HEADERS;
  const wsAtom = atomRawRows.length
    ? XLSX.utils.json_to_sheet(atomRawRows, { header: finalAtomHeaders })
    : XLSX.utils.aoa_to_sheet([finalAtomHeaders]);
  wsAtom['!cols'] = finalAtomHeaders.map((h) => ({ wch: Math.max(h.length + 3, 15) }));
  forceTextColumns(wsAtom, [
    'Atom Txn ID',
    'Merchant Txn ID',
    'Verification',
    'Bank Ref No',
    'Auth No.',
    'Client Code',
    'Card Number',
    'Atom MW MID',
    'Atom TID',
    'Switch MID',
    'Switch TID',
    'executionTxnId'
  ]);
  XLSX.utils.book_append_sheet(wb, wsAtom, 'Atom transaction');

  const rnsCount = records.filter((r) => normalizeText(r.reconStatus) === 'RNS').length;
  const rsCount = records.filter((r) => normalizeText(r.reconStatus) === 'RS').length;

  return {
    wb,
    rowCount: records.length,
    rnsCount,
    rsCount,
    filename: `atom_reconciliation_ticket_format_${new Date().toISOString().slice(0, 10)}.xlsx`
  };
};

/**
 * Builds the exact 2-sheet SBI ePay Reconciliation Ticket Excel ("UPS failed" + "ePay transaction")
 * mirroring the uploaded 2-sheet format for the technical team.
 */
export const buildEpayTicketWorkbook = (reconciledRecords = []) => {
  const records = getEpayTicketRecords(reconciledRecords);
  const wb = XLSX.utils.book_new();

  // Sheet 1: UPS failed (exact columns A-Q + ePay)
  const upsHeaders = [...UPS_FAILED_SHEET_HEADERS, 'ePay'];
  const upsRows = records.map((r) => buildUpsFailedRow(r, 'ePay'));
  const wsUps = upsRows.length
    ? XLSX.utils.json_to_sheet(upsRows, { header: upsHeaders })
    : XLSX.utils.aoa_to_sheet([upsHeaders]);
  wsUps['!cols'] = upsHeaders.map((h) => ({ wch: Math.max(h.length + 3, 14) }));
  forceTextColumns(wsUps, [
    'CLIENTAPPTRANSCATIONREFERENCENUMBER',
    'TRANSCATIONREFERENCENUMBER',
    'REF1'
  ]);
  XLSX.utils.book_append_sheet(wb, wsUps, 'UPS failed');

  // Sheet 2: ePay transaction (exact raw columns preserved from uploaded SBI ePay sheet)
  const epayRawRows = records.map((r) => {
    const clean = stripInternalKeys(r.rawGateway);
    if (Object.keys(clean).length > 0) return clean;
    return {
      'TRANSACTION REQUEST DATE & TIME': r.gatewayBookingDate || '',
      'TRANSACTION SUCCESS DATE & TIME': r.gatewayDate !== '—' ? r.gatewayDate : '',
      ATRN: r.gatewayTxnId !== '—' ? r.gatewayTxnId : '',
      'MERCHANT ORDER NO': r.refNo !== '—' ? r.refNo : '',
      'GATEWAY TRACE NUMBER': r.gatewayBankRef !== '—' ? r.gatewayBankRef : '',
      'MERCHANT ORDER AMOUNT': r.gatewayAmount || r.amount || 0,
      STATUS: r.gatewayStatus !== 'NOT_FOUND' ? r.gatewayStatus : '',
      'STATUS DESCRIPTION': r.gatewayDesc !== '—' ? r.gatewayDesc : '',
      'GATEWAY NAME': r.bankName || '',
      'PAY MODE CODE': r.paymentMode || '',
      'CIN NUMBER': r.gatewayAuthNo !== '—' ? r.gatewayAuthNo : '',
      'BILLING NAME': r.studentName || '',
      'BILLING EMAIL ADDRESS': '',
      'BILLING MOBILE NUMBER': ''
    };
  });

  const epayHeaderSet = [];
  const seenHdr = new Set();
  epayRawRows.forEach((row) => {
    Object.keys(row).forEach((k) => {
      if (!seenHdr.has(k)) {
        seenHdr.add(k);
        epayHeaderSet.push(k);
      }
    });
  });
  const finalEpayHeaders = epayHeaderSet.length ? epayHeaderSet : EPAY_TRANSACTION_FALLBACK_HEADERS;
  const wsEpay = epayRawRows.length
    ? XLSX.utils.json_to_sheet(epayRawRows, { header: finalEpayHeaders })
    : XLSX.utils.aoa_to_sheet([finalEpayHeaders]);
  wsEpay['!cols'] = finalEpayHeaders.map((h) => ({ wch: Math.max(h.length + 3, 16) }));
  forceTextColumns(wsEpay, [
    'ATRN',
    'MERCHANT ORDER NO',
    'MERCHANT ORDER Number',
    'Verifcation',
    'Verification',
    'GATEWAY TRACE NUMBER',
    'CIN NUMBER',
    'BILLING MOBILE NUMBER'
  ]);
  XLSX.utils.book_append_sheet(wb, wsEpay, 'ePay transaction');

  return {
    wb,
    rowCount: records.length,
    filename: `epay_reconciliation_ticket_format_${new Date().toISOString().slice(0, 10)}.xlsx`
  };
};
