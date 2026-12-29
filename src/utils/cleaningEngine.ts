import type {
  CleanedRow,
  CleaningLogEntry,
  CleaningRules,
  QualityIssue,
  RawRecord,
} from '../types/workbook';

export const DEFAULT_CLEANING_RULES: CleaningRules = {
  trimWhitespace: true,
  standardizeCase: true,
  normalizeDates: true,
  parseNumericStrings: true,
  imputeMissingValues: true,
  removeDuplicates: true,
};

export const NO_CLEANING_RULES: CleaningRules = {
  trimWhitespace: false,
  standardizeCase: false,
  normalizeDates: false,
  parseNumericStrings: false,
  imputeMissingValues: false,
  removeDuplicates: false,
};

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTH_MAP: Record<string, number> = {
  jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
  jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
};
const WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

function pad2(n: number) {
  return n < 10 ? `0${n}` : `${n}`;
}

export function normalizeWhitespace(val: string): string {
  return val.trim().replace(/\s+/g, ' ');
}

export function toProperCase(val: string): string {
  const minor = new Set(['and', 'of', 'the', '&', 'co']);
  return val
    .toLowerCase()
    .split(' ')
    .map((word, idx) => {
      if (!word) return '';
      if (word.toUpperCase() === 'SMB' || word.toUpperCase() === 'EMEA' || word.toUpperCase() === 'APAC' || word.toUpperCase() === 'LATAM' || word.toUpperCase() === 'USB-C' || word.toUpperCase() === 'BI' || word.toUpperCase() === 'SSO' || word.toUpperCase() === 'SLA') {
        return word.toUpperCase();
      }
      if (idx > 0 && minor.has(word)) return word;
      return word.charAt(0).toUpperCase() + word.slice(1);
    })
    .join(' ');
}

export function isIsoDate(val: string): boolean {
  return /^\d{4}-\d{2}-\d{2}$/.test(val.trim());
}

export function parseFlexibleDate(raw: string): string {
  const s = raw.trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

  // M/D/YYYY or MM/DD/YYYY
  const slashMatch = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (slashMatch) {
    const [, m, d, y] = slashMatch;
    return `${y}-${pad2(Number(m))}-${pad2(Number(d))}`;
  }

  // DD-MMM-YYYY (e.g., 14-Mar-2025)
  const dmyMatch = s.match(/^(\d{1,2})-([A-Za-z]{3})-(\d{4})$/);
  if (dmyMatch) {
    const [, d, mon, y] = dmyMatch;
    const mNum = MONTH_MAP[mon.toLowerCase()] || 1;
    return `${y}-${pad2(mNum)}-${pad2(Number(d))}`;
  }

  // Fallback parse
  const parsed = new Date(s);
  if (!Number.isNaN(parsed.getTime())) {
    return `${parsed.getUTCFullYear()}-${pad2(parsed.getUTCMonth() + 1)}-${pad2(parsed.getUTCDate())}`;
  }
  return '2025-06-15';
}

export function hasNumericFormatting(raw: string): boolean {
  return /[$,%]/.test(raw);
}

export function parseNumericFlexible(raw: string, isDiscount = false): number {
  const s = raw.trim();
  if (!s) return 0;
  if (s.endsWith('%')) {
    const n = parseFloat(s.replace(/[^0-9.-]/g, ''));
    return Number.isNaN(n) ? 0 : n / 100;
  }
  const n = parseFloat(s.replace(/[^0-9.-]/g, ''));
  if (Number.isNaN(n)) return 0;
  if (isDiscount && n > 1) return n / 100;
  return n;
}

function diffDaysIso(startIso: string, endIso: string): number {
  const [sy, sm, sd] = startIso.split('-').map(Number);
  const [ey, em, ed] = endIso.split('-').map(Number);
  const s = Date.UTC(sy, sm - 1, sd);
  const e = Date.UTC(ey, em - 1, ed);
  return Math.max(0, Math.round((e - s) / 86400000));
}

function getWeekdayName(iso: string): string {
  const [y, m, d] = iso.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  return WEEKDAYS[dt.getUTCDay()] || 'Mon';
}

function getRepInitials(name: string): string {
  const parts = name.trim().split(/\s+/);
  if (parts.length >= 2) return `${parts[0][0] || ''}${parts[1][0] || ''}`.toUpperCase();
  return name.slice(0, 2).toUpperCase();
}

function getModeValue(values: string[], fallback: string): string {
  const counts = new Map<string, number>();
  for (const v of values) {
    const clean = v.trim();
    if (!clean) continue;
    counts.set(clean, (counts.get(clean) || 0) + 1);
  }
  let best = fallback;
  let bestCount = -1;
  counts.forEach((c, k) => {
    if (c > bestCount) {
      best = k;
      bestCount = c;
    }
  });
  return best;
}

export function detectQualityIssues(rawRows: RawRecord[]): QualityIssue[] {
  const issues: QualityIssue[] = [];
  const seenIds = new Set<string>();

  const regionMode = toProperCase(getModeValue(rawRows.map((r) => r.region), 'East'));
  const segmentMode = toProperCase(getModeValue(rawRows.map((r) => r.segment), 'Corporate'));
  const repMode = toProperCase(getModeValue(rawRows.map((r) => r.salesRep), 'Claire Bennett'));

  const textFields: Array<{ key: keyof RawRecord; label: string }> = [
    { key: 'customerName', label: 'Customer Name' },
    { key: 'salesRep', label: 'Sales Rep' },
    { key: 'productName', label: 'Product' },
    { key: 'region', label: 'Region' },
    { key: 'category', label: 'Category' },
    { key: 'segment', label: 'Segment' },
    { key: 'channel', label: 'Channel' },
  ];

  for (const row of rawRows) {
    // Duplicates
    const cleanId = row.orderId.trim().toUpperCase();
    if (seenIds.has(cleanId)) {
      issues.push({
        id: `${row.rowNum}-dup`,
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'orderId',
        label: 'Order ID',
        type: 'Duplicate ID',
        rawValue: row.orderId,
        suggestedValue: '(Remove duplicate row)',
        ruleKey: 'removeDuplicates',
      });
    } else {
      seenIds.add(cleanId);
    }

    // Missing checks
    if (!row.region.trim()) {
      issues.push({
        id: `${row.rowNum}-reg-miss`,
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'region',
        label: 'Region',
        type: 'Missing Value',
        rawValue: '(blank)',
        suggestedValue: `${regionMode} (Mode)`,
        ruleKey: 'imputeMissingValues',
      });
    }
    if (!row.segment.trim()) {
      issues.push({
        id: `${row.rowNum}-seg-miss`,
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'segment',
        label: 'Segment',
        type: 'Missing Value',
        rawValue: '(blank)',
        suggestedValue: `${segmentMode} (Mode)`,
        ruleKey: 'imputeMissingValues',
      });
    }
    if (!row.salesRep.trim()) {
      issues.push({
        id: `${row.rowNum}-rep-miss`,
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'salesRep',
        label: 'Sales Rep',
        type: 'Missing Value',
        rawValue: '(blank)',
        suggestedValue: `${repMode} (Mode)`,
        ruleKey: 'imputeMissingValues',
      });
    }
    if (!row.discount.trim()) {
      issues.push({
        id: `${row.rowNum}-disc-miss`,
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'discount',
        label: 'Discount',
        type: 'Missing Value',
        rawValue: '(blank)',
        suggestedValue: '0.00 (Default)',
        ruleKey: 'imputeMissingValues',
      });
    }

    // Whitespace & casing
    for (const f of textFields) {
      const val = String(row[f.key] ?? '');
      if (!val.trim()) continue;
      if (val !== normalizeWhitespace(val)) {
        issues.push({
          id: `${row.rowNum}-${f.key}-ws`,
          rowNum: row.rowNum,
          orderId: row.orderId,
          field: f.key,
          label: f.label,
          type: 'Whitespace',
          rawValue: JSON.stringify(val),
          suggestedValue: normalizeWhitespace(val),
          ruleKey: 'trimWhitespace',
        });
      }
      const trimmed = normalizeWhitespace(val);
      const proper = toProperCase(trimmed);
      // Flag explicit case mismatch (all lower, or all upper on non-acronym word)
      const isAllLower = trimmed === trimmed.toLowerCase() && /[a-z]/.test(trimmed);
      const isAllUpperLong =
        trimmed === trimmed.toUpperCase() &&
        /[A-Z]{4,}/.test(trimmed) &&
        !['EMEA', 'APAC', 'LATAM'].includes(trimmed);
      if ((isAllLower || isAllUpperLong) && proper !== trimmed) {
        issues.push({
          id: `${row.rowNum}-${f.key}-case`,
          rowNum: row.rowNum,
          orderId: row.orderId,
          field: f.key,
          label: f.label,
          type: 'Case Mismatch',
          rawValue: trimmed,
          suggestedValue: proper,
          ruleKey: 'standardizeCase',
        });
      }
    }

    // Dates
    if (row.orderDate.trim() && !isIsoDate(row.orderDate)) {
      issues.push({
        id: `${row.rowNum}-odate`,
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'orderDate',
        label: 'Order Date',
        type: 'Date Format',
        rawValue: row.orderDate,
        suggestedValue: parseFlexibleDate(row.orderDate),
        ruleKey: 'normalizeDates',
      });
    }
    if (row.shipDate.trim() && !isIsoDate(row.shipDate)) {
      issues.push({
        id: `${row.rowNum}-sdate`,
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'shipDate',
        label: 'Ship Date',
        type: 'Date Format',
        rawValue: row.shipDate,
        suggestedValue: parseFlexibleDate(row.shipDate),
        ruleKey: 'normalizeDates',
      });
    }

    // Numeric strings
    for (const numField of [
      { key: 'unitPrice' as const, label: 'Unit Price', isDisc: false },
      { key: 'unitCost' as const, label: 'Unit Cost', isDisc: false },
      { key: 'discount' as const, label: 'Discount', isDisc: true },
    ]) {
      const val = String(row[numField.key] ?? '');
      if (val && hasNumericFormatting(val)) {
        issues.push({
          id: `${row.rowNum}-${numField.key}-num`,
          rowNum: row.rowNum,
          orderId: row.orderId,
          field: numField.key,
          label: numField.label,
          type: 'Numeric Text',
          rawValue: val,
          suggestedValue: parseNumericFlexible(val, numField.isDisc).toFixed(2),
          ruleKey: 'parseNumericStrings',
        });
      }
    }
  }

  return issues;
}

export function runCleaningPipeline(
  rawRows: RawRecord[],
  rules: CleaningRules
): {
  cleanedRows: CleanedRow[];
  auditLog: CleaningLogEntry[];
  removedDuplicates: number;
  allIssues: QualityIssue[];
  unresolvedIssues: number;
} {
  const allIssues = detectQualityIssues(rawRows);
  const auditLog: CleaningLogEntry[] = [];
  const seenIds = new Set<string>();
  const cleanedRows: CleanedRow[] = [];
  let removedDuplicates = 0;

  const regionMode = toProperCase(getModeValue(rawRows.map((r) => r.region), 'East'));
  const segmentMode = toProperCase(getModeValue(rawRows.map((r) => r.segment), 'Corporate'));
  const repMode = toProperCase(getModeValue(rawRows.map((r) => r.salesRep), 'Claire Bennett'));

  const issueCountByRow = new Map<number, number>();
  for (const iss of allIssues) {
    issueCountByRow.set(iss.rowNum, (issueCountByRow.get(iss.rowNum) || 0) + 1);
  }

  for (const row of rawRows) {
    const idKey = row.orderId.trim().toUpperCase();
    if (seenIds.has(idKey) && rules.removeDuplicates) {
      removedDuplicates++;
      auditLog.push({
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'Order ID',
        type: 'Duplicate ID',
        before: row.orderId,
        after: 'Row removed',
      });
      continue;
    }
    seenIds.add(idKey);

    let rowCleaned = false;

    const cleanText = (field: keyof RawRecord, label: string, missingFallback?: string): string => {
      let val = String(row[field] ?? '');
      if (!val.trim() && missingFallback) {
        if (rules.imputeMissingValues) {
          auditLog.push({
            rowNum: row.rowNum,
            orderId: row.orderId,
            field: label,
            type: 'Missing Value',
            before: '(blank)',
            after: missingFallback,
          });
          rowCleaned = true;
          return missingFallback;
        }
        return '(Blank)';
      }

      if (rules.trimWhitespace) {
        const next = normalizeWhitespace(val);
        if (next !== val) {
          auditLog.push({
            rowNum: row.rowNum,
            orderId: row.orderId,
            field: label,
            type: 'Whitespace',
            before: val,
            after: next,
          });
          val = next;
          rowCleaned = true;
        }
      }

      if (rules.standardizeCase) {
        const t = val.trim();
        const isAllLower = t === t.toLowerCase() && /[a-z]/.test(t);
        const isAllUpperLong =
          t === t.toUpperCase() && /[A-Z]{4,}/.test(t) && !['EMEA', 'APAC', 'LATAM'].includes(t);
        if (isAllLower || isAllUpperLong) {
          const next = toProperCase(t);
          if (next !== t) {
            auditLog.push({
              rowNum: row.rowNum,
              orderId: row.orderId,
              field: label,
              type: 'Case Mismatch',
              before: val,
              after: next,
            });
            val = val.replace(t, next);
            rowCleaned = true;
          }
        }
      }
      return val;
    };

    const customerName = cleanText('customerName', 'Customer Name');
    const salesRep = cleanText('salesRep', 'Sales Rep', repMode);
    const productName = cleanText('productName', 'Product');
    const region = cleanText('region', 'Region', regionMode);
    const category = cleanText('category', 'Category');
    const subCategory = cleanText('subCategory', 'Sub-Category');
    const segment = cleanText('segment', 'Segment', segmentMode);
    const channel = cleanText('channel', 'Channel');
    const shippingMode = cleanText('shippingMode', 'Shipping Mode');

    let orderDate = row.orderDate;
    if (rules.normalizeDates && !isIsoDate(orderDate)) {
      const next = parseFlexibleDate(orderDate);
      auditLog.push({
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'Order Date',
        type: 'Date Format',
        before: orderDate,
        after: next,
      });
      orderDate = next;
      rowCleaned = true;
    } else if (!isIsoDate(orderDate)) {
      orderDate = parseFlexibleDate(orderDate);
    }

    let shipDate = row.shipDate;
    if (rules.normalizeDates && !isIsoDate(shipDate)) {
      const next = parseFlexibleDate(shipDate);
      auditLog.push({
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'Ship Date',
        type: 'Date Format',
        before: shipDate,
        after: next,
      });
      shipDate = next;
      rowCleaned = true;
    } else if (!isIsoDate(shipDate)) {
      shipDate = parseFlexibleDate(shipDate);
    }

    const quantity = Math.max(1, Math.round(parseNumericFlexible(row.quantity)));

    if (rules.parseNumericStrings && hasNumericFormatting(row.unitPrice)) {
      auditLog.push({
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'Unit Price',
        type: 'Numeric Text',
        before: row.unitPrice,
        after: parseNumericFlexible(row.unitPrice).toFixed(2),
      });
      rowCleaned = true;
    }
    const unitPrice = parseNumericFlexible(row.unitPrice);

    if (rules.parseNumericStrings && hasNumericFormatting(row.unitCost)) {
      auditLog.push({
        rowNum: row.rowNum,
        orderId: row.orderId,
        field: 'Unit Cost',
        type: 'Numeric Text',
        before: row.unitCost,
        after: parseNumericFlexible(row.unitCost).toFixed(2),
      });
      rowCleaned = true;
    }
    const unitCost = parseNumericFlexible(row.unitCost);

    let discount = 0;
    if (!row.discount.trim()) {
      if (rules.imputeMissingValues) {
        auditLog.push({
          rowNum: row.rowNum,
          orderId: row.orderId,
          field: 'Discount',
          type: 'Missing Value',
          before: '(blank)',
          after: '0.00',
        });
        rowCleaned = true;
      }
      discount = 0;
    } else {
      if (rules.parseNumericStrings && hasNumericFormatting(row.discount)) {
        auditLog.push({
          rowNum: row.rowNum,
          orderId: row.orderId,
          field: 'Discount',
          type: 'Numeric Text',
          before: row.discount,
          after: parseNumericFlexible(row.discount, true).toFixed(2),
        });
        rowCleaned = true;
      }
      discount = Math.min(0.95, Math.max(0, parseNumericFlexible(row.discount, true)));
    }

    // Excel Formula Computations
    const grossSales = quantity * unitPrice;
    const discountAmount = grossSales * discount;
    const netRevenue = grossSales - discountAmount;
    const totalCost = quantity * unitCost;
    const grossProfit = netRevenue - totalCost;
    const profitMargin = netRevenue === 0 ? 0 : grossProfit / netRevenue;

    const orderTier: CleanedRow['orderTier'] =
      netRevenue >= 4000 ? 'Enterprise' : netRevenue >= 1200 ? 'Mid-Market' : 'SMB';

    const marginStatus: CleanedRow['marginStatus'] =
      profitMargin >= 0.30 ? 'Strong' : profitMargin >= 0.16 ? 'Healthy' : 'At Risk';

    const discountRisk: CleanedRow['discountRisk'] =
      discount >= 0.18 ? 'High Discount' : discount >= 0.10 ? 'Moderate' : 'Standard';

    const shipDays = diffDaysIso(orderDate, shipDate);
    const slaLimit =
      shippingMode === 'Same-Day' || shippingMode === 'Auto-Provision'
        ? 1
        : shippingMode === 'Express' || shippingMode === 'Guided Setup'
          ? 3
          : shippingMode === 'Freight'
            ? 7
            : 5;
    const shipSla: CleanedRow['shipSla'] = shipDays <= slaLimit ? 'On Time' : 'Delayed';

    const [y, m] = orderDate.split('-').map(Number);
    const year = y || 2025;
    const monthNum = Math.min(12, Math.max(1, m || 1));
    const monthName = MONTHS[monthNum - 1];
    const yearMonth = `${year}-${pad2(monthNum)}`;
    const quarter = `Q${Math.ceil(monthNum / 3)}`;
    const weekday = getWeekdayName(orderDate);
    const orderCode = `${row.orderId.trim().slice(0, 3).toUpperCase()}-${region.trim().slice(0, 2).toUpperCase()}-${year}`;
    const repInitials = getRepInitials(salesRep);
    const customerLen = customerName.length;

    cleanedRows.push({
      rowNum: cleanedRows.length + 2,
      orderId: row.orderId.trim().toUpperCase(),
      orderDate,
      shipDate,
      customerName,
      segment,
      region,
      channel,
      category,
      subCategory,
      productName,
      salesRep,
      quantity,
      unitPrice,
      unitCost,
      discount,
      shippingMode,
      grossSales,
      discountAmount,
      netRevenue,
      totalCost,
      grossProfit,
      profitMargin,
      orderTier,
      marginStatus,
      discountRisk,
      shipDays,
      shipSla,
      year,
      monthNum,
      monthName,
      yearMonth,
      quarter,
      weekday,
      orderCode,
      repInitials,
      customerLen,
      wasCleaned: rowCleaned,
      issuesCount: issueCountByRow.get(row.rowNum) || 0,
    });
  }

  const unresolvedIssues = allIssues.filter((i) => !rules[i.ruleKey]).length;

  return {
    cleanedRows,
    auditLog,
    removedDuplicates,
    allIssues,
    unresolvedIssues,
  };
}
