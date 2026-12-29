export type DatasetId = 'northwind' | 'horizon' | 'custom';

export type NavTab =
  | 'summary'
  | 'cleaning'
  | 'table'
  | 'formulas'
  | 'pivot'
  | 'insights';

export interface RawRecord {
  rowNum: number;
  orderId: string;
  orderDate: string;
  shipDate: string;
  customerName: string;
  segment: string;
  region: string;
  channel: string;
  category: string;
  subCategory: string;
  productName: string;
  salesRep: string;
  quantity: string;
  unitPrice: string;
  unitCost: string;
  discount: string;
  shippingMode: string;
}

export interface CleaningRules {
  trimWhitespace: boolean;
  standardizeCase: boolean;
  normalizeDates: boolean;
  parseNumericStrings: boolean;
  imputeMissingValues: boolean;
  removeDuplicates: boolean;
}

export type IssueType =
  | 'Whitespace'
  | 'Case Mismatch'
  | 'Date Format'
  | 'Numeric Text'
  | 'Missing Value'
  | 'Duplicate ID';

export interface QualityIssue {
  id: string;
  rowNum: number;
  orderId: string;
  field: keyof RawRecord;
  label: string;
  type: IssueType;
  rawValue: string;
  suggestedValue: string;
  ruleKey: keyof CleaningRules;
}

export interface CleaningLogEntry {
  rowNum: number;
  orderId: string;
  field: string;
  type: IssueType;
  before: string;
  after: string;
}

export interface CleanedRow {
  rowNum: number;
  orderId: string;
  orderDate: string; // ISO YYYY-MM-DD
  shipDate: string;  // ISO YYYY-MM-DD
  customerName: string;
  segment: string;
  region: string;
  channel: string;
  category: string;
  subCategory: string;
  productName: string;
  salesRep: string;
  quantity: number;
  unitPrice: number;
  unitCost: number;
  discount: number; // 0..1 decimal
  shippingMode: string;

  // Derived Excel formula columns
  grossSales: number;      // =Quantity * UnitPrice
  discountAmount: number;  // =GrossSales * Discount
  netRevenue: number;      // =GrossSales * (1 - Discount)
  totalCost: number;       // =Quantity * UnitCost
  grossProfit: number;     // =NetRevenue - TotalCost
  profitMargin: number;    // =IF(NetRevenue=0, 0, GrossProfit/NetRevenue)
  orderTier: 'Enterprise' | 'Mid-Market' | 'SMB'; // =IFS(...)
  marginStatus: 'Strong' | 'Healthy' | 'At Risk'; // =IFS(...)
  discountRisk: 'High Discount' | 'Moderate' | 'Standard'; // =IF(...)
  shipDays: number;        // =ShipDate - OrderDate
  shipSla: 'On Time' | 'Delayed'; // =IF(ShipDays<=SLA, ...)
  year: number;            // =YEAR(OrderDate)
  monthNum: number;        // =MONTH(OrderDate)
  monthName: string;       // =TEXT(OrderDate,"mmm")
  yearMonth: string;       // =TEXT(OrderDate,"yyyy-mm")
  quarter: string;         // ="Q"&ROUNDUP(MONTH(OrderDate)/3,0)
  weekday: string;         // =TEXT(OrderDate,"ddd")
  orderCode: string;       // =LEFT(OrderID,3)&"-"&UPPER(LEFT(Region,2))&"-"&YEAR(OrderDate)
  repInitials: string;     // =LEFT(SalesRep,1)&MID(SalesRep,FIND(" ",SalesRep)+1,1)
  customerLen: number;     // =LEN(CustomerName)

  // Quality flag for UI
  wasCleaned: boolean;
  issuesCount: number;
}

export interface DatasetMeta {
  id: DatasetId;
  name: string;
  shortName: string;
  description: string;
  fiscalPeriod: string;
  currencySymbol: string;
  industry: string;
  rowLabel: string;
}

export interface BusinessInsight {
  id: string;
  category: 'Revenue' | 'Profitability' | 'Pricing' | 'Operations' | 'Data Quality' | 'Portfolio';
  title: string;
  metric: string;
  detail: string;
  recommendation: string;
  impact: string;
  priority: 'High' | 'Medium';
}

export interface CustomNote {
  id: string;
  title: string;
  category: string;
  body: string;
  createdAt: string;
}

export type PivotDimension =
  | 'region'
  | 'category'
  | 'subCategory'
  | 'segment'
  | 'channel'
  | 'salesRep'
  | 'quarter'
  | 'monthName'
  | 'orderTier'
  | 'marginStatus'
  | 'shippingMode';

export type PivotMetric =
  | 'netRevenue'
  | 'grossProfit'
  | 'quantity'
  | 'profitMargin'
  | 'orderCount'
  | 'avgOrderValue';
