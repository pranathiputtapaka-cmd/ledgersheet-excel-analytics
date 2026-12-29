import * as XLSX from 'xlsx';
import type {
  BusinessInsight,
  CleanedRow,
  CustomNote,
  DatasetMeta,
  RawRecord,
} from '../types/workbook';
import { computeGroupBreakdown, computeSummaryMetrics } from './analyticsEngine';

function makeFormulaCell(formula: string, cachedValue: number | string, numFmt?: string): XLSX.CellObject {
  const isNum = typeof cachedValue === 'number';
  const cell: XLSX.CellObject = {
    t: isNum ? 'n' : 's',
    f: formula,
    v: cachedValue,
  };
  if (numFmt) cell.z = numFmt;
  return cell;
}

export function exportExcelWorkbook(params: {
  meta: DatasetMeta;
  rawRows: RawRecord[];
  cleanedRows: CleanedRow[];
  insights: BusinessInsight[];
  customNotes: CustomNote[];
  removedDuplicates: number;
  totalIssues: number;
}) {
  const { meta, rawRows, cleanedRows, insights, customNotes, removedDuplicates, totalIssues } = params;
  const wb = XLSX.utils.book_new();
  wb.Props = {
    Title: `${meta.name} — Excel Data Analysis & Reporting`,
    Subject: 'Structured Business Data Analysis Workbook',
    Author: 'LedgerSheet Analytics',
    CreatedDate: new Date(),
  };

  // =========================================================================
  // SHEET 1: 01_Raw_Data (Original uncleaned source dataset)
  // =========================================================================
  const rawHeaders = [
    'Order ID', 'Order Date', 'Ship Date', 'Customer Name', 'Segment',
    'Region', 'Channel', 'Category', 'Sub-Category', 'Product Name',
    'Sales Rep', 'Quantity', 'Unit Price', 'Unit Cost', 'Discount', 'Shipping Mode',
  ];
  const rawAoa = [
    rawHeaders,
    ...rawRows.map((r) => [
      r.orderId, r.orderDate, r.shipDate, r.customerName, r.segment,
      r.region, r.channel, r.category, r.subCategory, r.productName,
      r.salesRep, r.quantity, r.unitPrice, r.unitCost, r.discount, r.shippingMode,
    ]),
  ];
  const wsRaw = XLSX.utils.aoa_to_sheet(rawAoa);
  wsRaw['!cols'] = rawHeaders.map((h) => ({ wch: Math.max(h.length + 4, 15) }));
  wsRaw['!autofilter'] = { ref: `A1:P${rawAoa.length}` };
  XLSX.utils.book_append_sheet(wb, wsRaw, '01_Raw_Data');

  // =========================================================================
  // SHEET 2: 02_Cleaned_Data (With live Excel formulas in every derived column!)
  // =========================================================================
  const cleanHeaders = [
    'Order ID',       // A
    'Order Date',     // B
    'Ship Date',      // C
    'Customer Name',  // D
    'Segment',        // E
    'Region',         // F
    'Channel',        // G
    'Category',       // H
    'Sub-Category',   // I
    'Product Name',   // J
    'Sales Rep',      // K
    'Quantity',       // L
    'Unit Price',     // M
    'Unit Cost',      // N
    'Discount',       // O
    'Shipping Mode',  // P
    // Live Formula Columns
    'Gross Sales',       // Q =L2*M2
    'Discount Amount',   // R =Q2*O2
    'Net Revenue',       // S =Q2-R2
    'Total Cost',        // T =L2*N2
    'Gross Profit',      // U =S2-T2
    'Profit Margin %',   // V =IF(S2=0,0,U2/S2)
    'Order Tier (IFS)',  // W =IFS(S2>=4000,"Enterprise",S2>=1200,"Mid-Market",TRUE,"SMB")
    'Margin Status',     // X =IFS(V2>=0.3,"Strong",V2>=0.16,"Healthy",TRUE,"At Risk")
    'Discount Risk (IF)',// Y =IF(O2>=0.18,"High Discount",IF(O2>=0.1,"Moderate","Standard"))
    'Ship Days',         // Z =DAYS(C2,B2)
    'Year',              // AA =YEAR(B2)
    'Month Num',         // AB =MONTH(B2)
    'Month Name',        // AC =TEXT(B2,"mmm")
    'Year-Month',        // AD =TEXT(B2,"yyyy-mm")
    'Quarter',           // AE ="Q"&ROUNDUP(MONTH(B2)/3,0)
    'Order Code (TEXT)', // AF =LEFT(A2,3)&"-"&UPPER(LEFT(F2,2))&"-"&YEAR(B2)
    'Customer Length',   // AG =LEN(D2)
    'Proper Rep Name',   // AH =PROPER(TRIM(K2))
  ];

  const wsClean = XLSX.utils.aoa_to_sheet([cleanHeaders]);

  cleanedRows.forEach((row, i) => {
    const r = i + 2; // Excel row index (1-based)
    const baseValues: Array<string | number> = [
      row.orderId,
      row.orderDate,
      row.shipDate,
      row.customerName,
      row.segment,
      row.region,
      row.channel,
      row.category,
      row.subCategory,
      row.productName,
      row.salesRep,
      row.quantity,
      Number(row.unitPrice.toFixed(2)),
      Number(row.unitCost.toFixed(2)),
      Number(row.discount.toFixed(4)),
      row.shippingMode,
    ];

    baseValues.forEach((v, c) => {
      const addr = XLSX.utils.encode_cell({ r: r - 1, c });
      const cell: XLSX.CellObject = { t: typeof v === 'number' ? 'n' : 's', v };
      if (c === 12 || c === 13) cell.z = '$#,##0.00';
      if (c === 14) cell.z = '0.0%';
      wsClean[addr] = cell;
    });

    // Live Excel formula columns Q..AH (col index 16..33)
    const formulas: Array<XLSX.CellObject> = [
      makeFormulaCell(`L${r}*M${r}`, Number(row.grossSales.toFixed(2)), '$#,##0.00'),
      makeFormulaCell(`Q${r}*O${r}`, Number(row.discountAmount.toFixed(2)), '$#,##0.00'),
      makeFormulaCell(`Q${r}-R${r}`, Number(row.netRevenue.toFixed(2)), '$#,##0.00'),
      makeFormulaCell(`L${r}*N${r}`, Number(row.totalCost.toFixed(2)), '$#,##0.00'),
      makeFormulaCell(`S${r}-T${r}`, Number(row.grossProfit.toFixed(2)), '$#,##0.00'),
      makeFormulaCell(`IF(S${r}=0,0,U${r}/S${r})`, Number(row.profitMargin.toFixed(4)), '0.0%'),
      makeFormulaCell(`IF(S${r}>=4000,"Enterprise",IF(S${r}>=1200,"Mid-Market","SMB"))`, row.orderTier),
      makeFormulaCell(`IF(V${r}>=0.3,"Strong",IF(V${r}>=0.16,"Healthy","At Risk"))`, row.marginStatus),
      makeFormulaCell(`IF(O${r}>=0.18,"High Discount",IF(O${r}>=0.1,"Moderate","Standard"))`, row.discountRisk),
      makeFormulaCell(`DATEVALUE(C${r})-DATEVALUE(B${r})`, row.shipDays, '0'),
      makeFormulaCell(`YEAR(DATEVALUE(B${r}))`, row.year, '0'),
      makeFormulaCell(`MONTH(DATEVALUE(B${r}))`, row.monthNum, '0'),
      makeFormulaCell(`TEXT(DATEVALUE(B${r}),"mmm")`, row.monthName),
      makeFormulaCell(`TEXT(DATEVALUE(B${r}),"yyyy-mm")`, row.yearMonth),
      makeFormulaCell(`"Q"&ROUNDUP(MONTH(DATEVALUE(B${r}))/3,0)`, row.quarter),
      makeFormulaCell(`LEFT(A${r},3)&"-"&UPPER(LEFT(F${r},2))&"-"&YEAR(DATEVALUE(B${r}))`, row.orderCode),
      makeFormulaCell(`LEN(D${r})`, row.customerLen, '0'),
      makeFormulaCell(`PROPER(TRIM(K${r}))`, row.salesRep),
    ];

    formulas.forEach((cellObj, idx) => {
      const addr = XLSX.utils.encode_cell({ r: r - 1, c: 16 + idx });
      wsClean[addr] = cellObj;
    });
  });

  // Add Totals Row using SUBTOTAL formulas
  const lastDataRow = cleanedRows.length + 1;
  const totalRow = lastDataRow + 1;
  const metrics = computeSummaryMetrics(cleanedRows);
  wsClean[XLSX.utils.encode_cell({ r: totalRow - 1, c: 0 })] = { t: 's', v: 'TOTAL / SUMMARY' };
  wsClean[XLSX.utils.encode_cell({ r: totalRow - 1, c: 11 })] = makeFormulaCell(`SUBTOTAL(9,L2:L${lastDataRow})`, metrics.totalUnits, '#,##0');
  wsClean[XLSX.utils.encode_cell({ r: totalRow - 1, c: 14 })] = makeFormulaCell(`SUBTOTAL(1,O2:O${lastDataRow})`, Number(metrics.avgDiscount.toFixed(4)), '0.0%');
  wsClean[XLSX.utils.encode_cell({ r: totalRow - 1, c: 16 })] = makeFormulaCell(`SUBTOTAL(9,Q2:Q${lastDataRow})`, Number(metrics.grossSales.toFixed(2)), '$#,##0.00');
  wsClean[XLSX.utils.encode_cell({ r: totalRow - 1, c: 17 })] = makeFormulaCell(`SUBTOTAL(9,R2:R${lastDataRow})`, Number(metrics.totalDiscount.toFixed(2)), '$#,##0.00');
  wsClean[XLSX.utils.encode_cell({ r: totalRow - 1, c: 18 })] = makeFormulaCell(`SUBTOTAL(9,S2:S${lastDataRow})`, Number(metrics.netRevenue.toFixed(2)), '$#,##0.00');
  wsClean[XLSX.utils.encode_cell({ r: totalRow - 1, c: 19 })] = makeFormulaCell(`SUBTOTAL(9,T2:T${lastDataRow})`, Number(metrics.totalCost.toFixed(2)), '$#,##0.00');
  wsClean[XLSX.utils.encode_cell({ r: totalRow - 1, c: 20 })] = makeFormulaCell(`SUBTOTAL(9,U2:U${lastDataRow})`, Number(metrics.grossProfit.toFixed(2)), '$#,##0.00');
  wsClean[XLSX.utils.encode_cell({ r: totalRow - 1, c: 21 })] = makeFormulaCell(`IF(S${totalRow}=0,0,U${totalRow}/S${totalRow})`, Number(metrics.grossMargin.toFixed(4)), '0.0%');

  wsClean['!ref'] = `A1:${XLSX.utils.encode_cell({ r: totalRow - 1, c: cleanHeaders.length - 1 })}`;
  wsClean['!cols'] = cleanHeaders.map((h) => ({ wch: Math.max(h.length + 3, 14) }));
  wsClean['!autofilter'] = { ref: `A1:AH${lastDataRow}` };
  XLSX.utils.book_append_sheet(wb, wsClean, '02_Cleaned_Data');

  // =========================================================================
  // SHEET 3: 03_Formula_Summary (KPIs + SUMIFS/COUNTIFS Live Matrix)
  // =========================================================================
  const wsSum = XLSX.utils.aoa_to_sheet([
    [`${meta.name} — Formula Summary & KPI Sheet`],
    ['Fiscal Period', meta.fiscalPeriod, 'Source Sheet', '02_Cleaned_Data'],
    [],
    ['Executive KPI', 'Value', 'Live Excel Formula'],
  ]);

  const kpiRows: Array<[string, XLSX.CellObject, string]> = [
    ['Total Orders', makeFormulaCell(`COUNTA('02_Cleaned_Data'!A2:A${lastDataRow})`, metrics.orderCount, '#,##0'), `=COUNTA('02_Cleaned_Data'!A2:A${lastDataRow})`],
    ['Total Units Sold', makeFormulaCell(`SUM('02_Cleaned_Data'!L2:L${lastDataRow})`, metrics.totalUnits, '#,##0'), `=SUM('02_Cleaned_Data'!L2:L${lastDataRow})`],
    ['Gross Sales', makeFormulaCell(`SUM('02_Cleaned_Data'!Q2:Q${lastDataRow})`, Number(metrics.grossSales.toFixed(2)), '$#,##0.00'), `=SUM('02_Cleaned_Data'!Q2:Q${lastDataRow})`],
    ['Total Discounts', makeFormulaCell(`SUM('02_Cleaned_Data'!R2:R${lastDataRow})`, Number(metrics.totalDiscount.toFixed(2)), '$#,##0.00'), `=SUM('02_Cleaned_Data'!R2:R${lastDataRow})`],
    ['Net Revenue', makeFormulaCell(`SUM('02_Cleaned_Data'!S2:S${lastDataRow})`, Number(metrics.netRevenue.toFixed(2)), '$#,##0.00'), `=SUM('02_Cleaned_Data'!S2:S${lastDataRow})`],
    ['Gross Profit', makeFormulaCell(`SUM('02_Cleaned_Data'!U2:U${lastDataRow})`, Number(metrics.grossProfit.toFixed(2)), '$#,##0.00'), `=SUM('02_Cleaned_Data'!U2:U${lastDataRow})`],
    ['Gross Margin %', makeFormulaCell(`IF(B9=0,0,B10/B9)`, Number(metrics.grossMargin.toFixed(4)), '0.0%'), '=IF(B9=0,0,B10/B9)'],
    ['Average Order Value', makeFormulaCell(`AVERAGE('02_Cleaned_Data'!S2:S${lastDataRow})`, Number(metrics.avgOrderValue.toFixed(2)), '$#,##0.00'), `=AVERAGE('02_Cleaned_Data'!S2:S${lastDataRow})`],
    ['Median Order Value', makeFormulaCell(`MEDIAN('02_Cleaned_Data'!S2:S${lastDataRow})`, Number(metrics.medianOrderValue.toFixed(2)), '$#,##0.00'), `=MEDIAN('02_Cleaned_Data'!S2:S${lastDataRow})`],
    ['Max Order Value', makeFormulaCell(`MAX('02_Cleaned_Data'!S2:S${lastDataRow})`, Number(metrics.maxOrderValue.toFixed(2)), '$#,##0.00'), `=MAX('02_Cleaned_Data'!S2:S${lastDataRow})`],
    ['Min Order Value', makeFormulaCell(`MIN('02_Cleaned_Data'!S2:S${lastDataRow})`, Number(metrics.minOrderValue.toFixed(2)), '$#,##0.00'), `=MIN('02_Cleaned_Data'!S2:S${lastDataRow})`],
    ['Average Discount %', makeFormulaCell(`AVERAGE('02_Cleaned_Data'!O2:O${lastDataRow})`, Number(metrics.avgDiscount.toFixed(4)), '0.0%'), `=AVERAGE('02_Cleaned_Data'!O2:O${lastDataRow})`],
    ['High Discount Orders (>=18%)', makeFormulaCell(`COUNTIF('02_Cleaned_Data'!O2:O${lastDataRow},">=0.18")`, metrics.highDiscountOrders, '#,##0'), `=COUNTIF('02_Cleaned_Data'!O2:O${lastDataRow},">=0.18")`],
    ['At-Risk Margin Orders (<16%)', makeFormulaCell(`COUNTIF('02_Cleaned_Data'!X2:X${lastDataRow},"At Risk")`, metrics.atRiskOrders, '#,##0'), `=COUNTIF('02_Cleaned_Data'!X2:X${lastDataRow},"At Risk")`],
  ];

  kpiRows.forEach(([label, cell, formulaTxt], idx) => {
    const r = 4 + idx;
    wsSum[XLSX.utils.encode_cell({ r, c: 0 })] = { t: 's', v: label };
    wsSum[XLSX.utils.encode_cell({ r, c: 1 })] = cell;
    wsSum[XLSX.utils.encode_cell({ r, c: 2 })] = { t: 's', v: formulaTxt };
  });

  // Regional Breakdown using SUMIFS & COUNTIFS
  const regStart = 20;
  wsSum[XLSX.utils.encode_cell({ r: regStart - 1, c: 0 })] = { t: 's', v: 'Regional Performance Summary (SUMIFS / COUNTIFS)' };
  ['Region', 'Orders', 'Units', 'Net Revenue', 'Gross Profit', 'Margin %', 'Avg Discount %'].forEach((h, c) => {
    wsSum[XLSX.utils.encode_cell({ r: regStart, c })] = { t: 's', v: h };
  });

  const byRegion = computeGroupBreakdown(cleanedRows, 'region');
  byRegion.forEach((reg, idx) => {
    const r = regStart + 1 + idx;
    const xlR = r + 1;
    wsSum[XLSX.utils.encode_cell({ r, c: 0 })] = { t: 's', v: reg.name };
    wsSum[XLSX.utils.encode_cell({ r, c: 1 })] = makeFormulaCell(`COUNTIFS('02_Cleaned_Data'!F2:F${lastDataRow},A${xlR})`, reg.orders, '#,##0');
    wsSum[XLSX.utils.encode_cell({ r, c: 2 })] = makeFormulaCell(`SUMIFS('02_Cleaned_Data'!L2:L${lastDataRow},'02_Cleaned_Data'!F2:F${lastDataRow},A${xlR})`, reg.units, '#,##0');
    wsSum[XLSX.utils.encode_cell({ r, c: 3 })] = makeFormulaCell(`SUMIFS('02_Cleaned_Data'!S2:S${lastDataRow},'02_Cleaned_Data'!F2:F${lastDataRow},A${xlR})`, reg.revenue, '$#,##0');
    wsSum[XLSX.utils.encode_cell({ r: r, c: 4 })] = makeFormulaCell(`SUMIFS('02_Cleaned_Data'!U2:U${lastDataRow},'02_Cleaned_Data'!F2:F${lastDataRow},A${xlR})`, reg.profit, '$#,##0');
    wsSum[XLSX.utils.encode_cell({ r, c: 5 })] = makeFormulaCell(`IF(D${xlR}=0,0,E${xlR}/D${xlR})`, Number(reg.margin.toFixed(4)), '0.0%');
    wsSum[XLSX.utils.encode_cell({ r, c: 6 })] = makeFormulaCell(`AVERAGEIFS('02_Cleaned_Data'!O2:O${lastDataRow},'02_Cleaned_Data'!F2:F${lastDataRow},A${xlR})`, Number(reg.avgDiscount.toFixed(4)), '0.0%');
  });

  wsSum['!ref'] = `A1:G${regStart + byRegion.length + 2}`;
  wsSum['!cols'] = [{ wch: 30 }, { wch: 18 }, { wch: 46 }, { wch: 16 }, { wch: 16 }, { wch: 12 }, { wch: 15 }];
  XLSX.utils.book_append_sheet(wb, wsSum, '03_Formula_Summary');

  // =========================================================================
  // SHEET 4: 04_Pivot_Analysis (Live SUMIFS Cross-Tab Matrix)
  // =========================================================================
  const categories = Array.from(new Set(cleanedRows.map((r) => r.category))).sort();
  const regions = byRegion.map((b) => b.name);
  const wsPivot = XLSX.utils.aoa_to_sheet([
    ['PivotTable Equivalent Matrix — Net Revenue by Region & Category (SUMIFS)'],
    [],
    ['Region', ...categories, 'Grand Total'],
  ]);

  regions.forEach((region, idx) => {
    const r = 3 + idx;
    const xlR = r + 1;
    wsPivot[XLSX.utils.encode_cell({ r, c: 0 })] = { t: 's', v: region };
    let rSum = 0;
    categories.forEach((cat, ci) => {
      const colLetter = XLSX.utils.encode_col(ci + 1);
      const val = Math.round(
        cleanedRows
          .filter((row) => row.region === region && row.category === cat)
          .reduce((a, b) => a + b.netRevenue, 0)
      );
      rSum += val;
      wsPivot[XLSX.utils.encode_cell({ r, c: ci + 1 })] = makeFormulaCell(
        `SUMIFS('02_Cleaned_Data'!$S$2:$S$${lastDataRow},'02_Cleaned_Data'!$F$2:$F$${lastDataRow},$A${xlR},'02_Cleaned_Data'!$H$2:$H$${lastDataRow},${colLetter}$3)`,
        val,
        '$#,##0'
      );
    });
    const lastCatCol = XLSX.utils.encode_col(categories.length);
    wsPivot[XLSX.utils.encode_cell({ r, c: categories.length + 1 })] = makeFormulaCell(
      `SUM(B${xlR}:${lastCatCol}${xlR})`,
      rSum,
      '$#,##0'
    );
  });

  // Grand total row
  const pTotR = 3 + regions.length;
  const pTotXl = pTotR + 1;
  wsPivot[XLSX.utils.encode_cell({ r: pTotR, c: 0 })] = { t: 's', v: 'Grand Total' };
  categories.forEach((cat, ci) => {
    const colLetter = XLSX.utils.encode_col(ci + 1);
    const colVal = Math.round(
      cleanedRows.filter((row) => row.category === cat).reduce((a, b) => a + b.netRevenue, 0)
    );
    wsPivot[XLSX.utils.encode_cell({ r: pTotR, c: ci + 1 })] = makeFormulaCell(
      `SUM(${colLetter}4:${colLetter}${pTotXl - 1})`,
      colVal,
      '$#,##0'
    );
  });
  const totColLetter = XLSX.utils.encode_col(categories.length + 1);
  wsPivot[XLSX.utils.encode_cell({ r: pTotR, c: categories.length + 1 })] = makeFormulaCell(
    `SUM(${totColLetter}4:${totColLetter}${pTotXl - 1})`,
    Math.round(metrics.netRevenue),
    '$#,##0'
  );

  // Second matrix: Orders by Quarter & Channel
  const qStart = pTotR + 3;
  const quarters = ['Q1', 'Q2', 'Q3', 'Q4'];
  const channels = Array.from(new Set(cleanedRows.map((r) => r.channel))).sort();
  wsPivot[XLSX.utils.encode_cell({ r: qStart - 1, c: 0 })] = { t: 's', v: 'Order Volume Matrix — Quarter by Channel (COUNTIFS)' };
  ['Quarter', ...channels, 'Total Orders'].forEach((h, c) => {
    wsPivot[XLSX.utils.encode_cell({ r: qStart, c })] = { t: 's', v: h };
  });
  quarters.forEach((q, idx) => {
    const r = qStart + 1 + idx;
    const xlR = r + 1;
    wsPivot[XLSX.utils.encode_cell({ r, c: 0 })] = { t: 's', v: q };
    let rowSum = 0;
    channels.forEach((ch, ci) => {
      const colLetter = XLSX.utils.encode_col(ci + 1);
      const val = cleanedRows.filter((row) => row.quarter === q && row.channel === ch).length;
      rowSum += val;
      wsPivot[XLSX.utils.encode_cell({ r, c: ci + 1 })] = makeFormulaCell(
        `COUNTIFS('02_Cleaned_Data'!$AE$2:$AE$${lastDataRow},$A${xlR},'02_Cleaned_Data'!$G$2:$G$${lastDataRow},${colLetter}$${qStart + 1})`,
        val,
        '#,##0'
      );
    });
    const lastChCol = XLSX.utils.encode_col(channels.length);
    wsPivot[XLSX.utils.encode_cell({ r, c: channels.length + 1 })] = makeFormulaCell(
      `SUM(B${xlR}:${lastChCol}${xlR})`,
      rowSum,
      '#,##0'
    );
  });

  wsPivot['!ref'] = `A1:${XLSX.utils.encode_col(Math.max(categories.length, channels.length) + 1)}${qStart + 6}`;
  wsPivot['!cols'] = [{ wch: 24 }, { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 18 }];
  XLSX.utils.book_append_sheet(wb, wsPivot, '04_Pivot_Analysis');

  // =========================================================================
  // SHEET 5: 05_Executive_Insights (Findings, Actions & Notes)
  // =========================================================================
  const insightAoa: Array<Array<string | number>> = [
    [`${meta.name} — Executive Insights & Methodology Report`],
    ['Generated', new Date().toISOString().slice(0, 10), 'Raw Rows', rawRows.length, 'Cleaned Rows', cleanedRows.length],
    ['Defects Detected', totalIssues, 'Duplicates Removed', removedDuplicates, 'Net Revenue', Math.round(metrics.netRevenue)],
    [],
    ['Priority', 'Category', 'Insight Title', 'Key Metric', 'Business Finding', 'Recommended Action', 'Expected Impact'],
    ...insights.map((ins) => [
      ins.priority,
      ins.category,
      ins.title,
      ins.metric,
      ins.detail,
      ins.recommendation,
      ins.impact,
    ]),
  ];

  if (customNotes.length > 0) {
    insightAoa.push([]);
    insightAoa.push(['Analyst Custom Notes']);
    insightAoa.push(['Category', 'Title', 'Observation', 'Date Added']);
    customNotes.forEach((n) => {
      insightAoa.push([n.category, n.title, n.body, n.createdAt]);
    });
  }

  const wsInsights = XLSX.utils.aoa_to_sheet(insightAoa);
  wsInsights['!cols'] = [
    { wch: 12 }, { wch: 16 }, { wch: 36 }, { wch: 26 }, { wch: 52 }, { wch: 48 }, { wch: 30 },
  ];
  XLSX.utils.book_append_sheet(wb, wsInsights, '05_Executive_Insights');

  const safeSlug = meta.shortName.toLowerCase().replace(/[^a-z0-9]+/g, '_');
  XLSX.writeFile(wb, `${safeSlug}_analysis_workbook.xlsx`);
}

export function exportCleanedCsv(meta: DatasetMeta, cleanedRows: CleanedRow[]) {
  const headers = [
    'Order ID', 'Order Date', 'Ship Date', 'Customer Name', 'Segment', 'Region',
    'Channel', 'Category', 'Sub-Category', 'Product Name', 'Sales Rep',
    'Quantity', 'Unit Price', 'Unit Cost', 'Discount', 'Shipping Mode',
    'Gross Sales', 'Net Revenue', 'Gross Profit', 'Profit Margin',
    'Order Tier', 'Margin Status', 'Discount Risk', 'Ship Days', 'Ship SLA', 'Quarter', 'Order Code',
  ];
  const data = cleanedRows.map((r) => [
    r.orderId, r.orderDate, r.shipDate, r.customerName, r.segment, r.region,
    r.channel, r.category, r.subCategory, r.productName, r.salesRep,
    r.quantity, r.unitPrice.toFixed(2), r.unitCost.toFixed(2), r.discount.toFixed(4), r.shippingMode,
    r.grossSales.toFixed(2), r.netRevenue.toFixed(2), r.grossProfit.toFixed(2), r.profitMargin.toFixed(4),
    r.orderTier, r.marginStatus, r.discountRisk, r.shipDays, r.shipSla, r.quarter, r.orderCode,
  ]);
  const ws = XLSX.utils.aoa_to_sheet([headers, ...data]);
  const csv = XLSX.utils.sheet_to_csv(ws);
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${meta.shortName.toLowerCase().replace(/[^a-z0-9]+/g, '_')}_cleaned.csv`;
  a.click();
  URL.revokeObjectURL(url);
}
