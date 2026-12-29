import * as XLSX from 'xlsx';
import type { DatasetId, DatasetMeta, RawRecord } from '../types/workbook';

export const DATASET_CATALOG: Record<Exclude<DatasetId, 'custom'>, DatasetMeta> = {
  northwind: {
    id: 'northwind',
    name: 'Northwind Retail & Commercial Sales',
    shortName: 'Northwind Sales',
    description:
      'B2B and retail order transactions across 4 regions, 3 product categories, and 4 sales channels with intentional data quality defects for cleaning.',
    fiscalPeriod: 'FY 2025 (Jan–Dec)',
    currencySymbol: '$',
    industry: 'Retail & Commercial Distribution',
    rowLabel: 'orders',
  },
  horizon: {
    id: 'horizon',
    name: 'Horizon Cloud & SaaS Renewals',
    shortName: 'Horizon SaaS',
    description:
      'Enterprise software subscription orders, multi-seat expansions, and annual renewals across global territories and billing tiers.',
    fiscalPeriod: 'FY 2025 (Jan–Dec)',
    currencySymbol: '$',
    industry: 'B2B Software & Cloud Services',
    rowLabel: 'subscriptions',
  },
};

// Deterministic pseudo-random generator so datasets remain identical across reloads
function mulberry32(seed: number) {
  let a = seed;
  return function () {
    a |= 0;
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function pad2(n: number) {
  return n < 10 ? `0${n}` : `${n}`;
}

function formatMonthShort(m: number) {
  return ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][m - 1];
}

function toIsoDate(year: number, month: number, day: number) {
  return `${year}-${pad2(month)}-${pad2(day)}`;
}

function addDays(iso: string, days: number) {
  const [y, m, d] = iso.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + days));
  return `${dt.getUTCFullYear()}-${pad2(dt.getUTCMonth() + 1)}-${pad2(dt.getUTCDate())}`;
}

function generateNorthwindRaw(): RawRecord[] {
  const rand = mulberry32(20250419);

  const regions = ['North', 'South', 'East', 'West'];
  const regionWeights = [0.24, 0.19, 0.30, 0.27];
  const segments = ['Enterprise', 'Corporate', 'SMB', 'Consumer'];
  const channels = ['Direct Sales', 'Partner', 'Online', 'Retail'];
  const shipModes = ['Standard', 'Express', 'Same-Day', 'Freight'];

  const repsByRegion: Record<string, string[]> = {
    North: ['Maya Lin', 'Daniel Brooks'],
    South: ['Carlos Mendez', 'Hannah Patel'],
    East: ['Claire Bennett', 'Devon Harper'],
    West: ['Nathan Cole', 'Priya Nair'],
  };

  const customers = [
    'Harborview Logistics', 'Crestline Medical', 'Alder & Co', 'Summit Builders',
    'Meridian Foods', 'Redwood Partners', 'Beacon Retail', 'Kestrel Manufacturing',
    'Clearwater Health', 'Evergreen Supply', 'Silverline Media', 'Northgate Energy',
    'Oakridge Schools', 'Vanguard Textiles', 'Pacific Freight', 'Solstice Hotels',
    'Pinecrest Homes', 'Bluebell Grocers', 'Ironwood Tools', 'Linden Labs',
  ];

  const catalog: Array<{
    cat: string;
    sub: string;
    prod: string;
    price: number;
    cost: number;
  }> = [
    { cat: 'Technology', sub: 'Workstations', prod: 'ProBook 15 Workstation', price: 1290, cost: 820 },
    { cat: 'Technology', sub: 'Monitors', prod: 'UltraSharp 27" 4K Display', price: 480, cost: 295 },
    { cat: 'Technology', sub: 'Networking', prod: 'MeshGate Enterprise Router', price: 640, cost: 380 },
    { cat: 'Technology', sub: 'Accessories', prod: 'DockStation Pro USB-C', price: 195, cost: 102 },
    { cat: 'Office Furniture', sub: 'Seating', prod: 'ErgoMesh Task Chair', price: 540, cost: 345 },
    { cat: 'Office Furniture', sub: 'Desks', prod: 'StandRise Dual-Motor Desk', price: 780, cost: 510 },
    { cat: 'Office Furniture', sub: 'Storage', prod: 'SteelCab 3-Drawer Pedestal', price: 290, cost: 198 },
    { cat: 'Office Furniture', sub: 'Tables', prod: 'Boardroom Oak Table 8ft', price: 1120, cost: 790 },
    { cat: 'Supplies', sub: 'Paper & Print', prod: 'Archive Laser Paper Case', price: 68, cost: 41 },
    { cat: 'Supplies', sub: 'Packaging', prod: 'Corrugated Mailer Bundle', price: 92, cost: 58 },
    { cat: 'Supplies', sub: 'Toner & Ink', prod: 'High-Yield Toner Quad Pack', price: 245, cost: 132 },
    { cat: 'Supplies', sub: 'Binders', prod: 'Executive Presentation Kit', price: 54, cost: 29 },
  ];

  function pickWeighted(items: string[], weights: number[]) {
    const r = rand();
    let acc = 0;
    for (let i = 0; i < items.length; i++) {
      acc += weights[i];
      if (r <= acc) return items[i];
    }
    return items[items.length - 1];
  }

  const rows: RawRecord[] = [];
  const total = 180;

  for (let i = 0; i < total; i++) {
    const rowNum = i + 2; // Excel row number (header is row 1)
    const orderId = `ORD-${25001 + i}`;

    // Realistic seasonal distribution: stronger Q3 & Q4
    const mr = rand();
    let month: number;
    if (mr < 0.06) month = 1;
    else if (mr < 0.12) month = 2;
    else if (mr < 0.20) month = 3;
    else if (mr < 0.27) month = 4;
    else if (mr < 0.35) month = 5;
    else if (mr < 0.44) month = 6;
    else if (mr < 0.52) month = 7;
    else if (mr < 0.60) month = 8;
    else if (mr < 0.69) month = 9;
    else if (mr < 0.78) month = 10;
    else if (mr < 0.89) month = 11;
    else month = 12;

    const maxDay = month === 2 ? 28 : [4, 6, 9, 11].includes(month) ? 30 : 31;
    const day = Math.floor(rand() * maxDay) + 1;
    const orderDate = toIsoDate(2025, month, day);

    const shippingMode = shipModes[Math.floor(rand() * shipModes.length)];
    const shipOffset =
      shippingMode === 'Same-Day'
        ? rand() < 0.85 ? 1 : 2
        : shippingMode === 'Express'
          ? Math.floor(rand() * 3) + 1
          : shippingMode === 'Freight'
            ? Math.floor(rand() * 6) + 4
            : Math.floor(rand() * 5) + 2;
    const shipDate = addDays(orderDate, shipOffset);

    const region = pickWeighted(regions, regionWeights);
    const repPool = repsByRegion[region];
    const salesRep = repPool[Math.floor(rand() * repPool.length)];
    const segment = segments[Math.floor(rand() * segments.length)];
    const channel =
      segment === 'Enterprise'
        ? rand() < 0.65 ? 'Direct Sales' : 'Partner'
        : segment === 'Consumer'
          ? rand() < 0.6 ? 'Online' : 'Retail'
          : channels[Math.floor(rand() * channels.length)];

    // Slightly favor Technology in East & West
    const itemIdx =
      (region === 'East' || region === 'West') && rand() < 0.55
        ? Math.floor(rand() * 4)
        : Math.floor(rand() * catalog.length);
    const item = catalog[itemIdx];

    const baseQty =
      item.cat === 'Supplies'
        ? Math.floor(rand() * 24) + 5
        : segment === 'Enterprise'
          ? Math.floor(rand() * 10) + 4
          : Math.floor(rand() * 6) + 1;

    // Deliberate business pattern: South & Furniture receive higher discounts (margin drag!)
    let discountPct = 0.05;
    const dr = rand();
    if (region === 'South' && dr < 0.48) {
      discountPct = [0.20, 0.25, 0.30][Math.floor(rand() * 3)];
    } else if (item.cat === 'Office Furniture' && dr < 0.38) {
      discountPct = [0.18, 0.22, 0.25][Math.floor(rand() * 3)];
    } else if (dr < 0.25) {
      discountPct = 0;
    } else if (dr < 0.65) {
      discountPct = [0.05, 0.08, 0.10][Math.floor(rand() * 3)];
    } else if (dr < 0.90) {
      discountPct = [0.12, 0.15][Math.floor(rand() * 2)];
    } else {
      discountPct = 0.20;
    }

    const customerName = customers[Math.floor(rand() * customers.length)];

    rows.push({
      rowNum,
      orderId,
      orderDate,
      shipDate,
      customerName,
      segment,
      region,
      channel,
      category: item.cat,
      subCategory: item.sub,
      productName: item.prod,
      salesRep,
      quantity: String(baseQty),
      unitPrice: item.price.toFixed(2),
      unitCost: item.cost.toFixed(2),
      discount: discountPct.toFixed(2),
      shippingMode,
    });
  }

  // Inject realistic, auditable dirty data defects across ~24 records
  // 1. Extra whitespace
  rows[3].customerName = '  harborview logistics  ';
  rows[11].salesRep = '  Claire Bennett ';
  rows[24].productName = ' ErgoMesh Task Chair  ';
  rows[42].region = ' east ';
  rows[67].customerName = '  Meridian   Foods ';
  rows[93].salesRep = ' Nathan  Cole ';

  // 2. Case mismatches
  rows[7].region = 'north';
  rows[19].category = 'TECHNOLOGY';
  rows[31].segment = 'enterprise';
  rows[52].channel = 'online';
  rows[74].region = 'WEST';
  rows[105].category = 'office furniture';
  rows[133].salesRep = 'maya lin';

  // 3. Inconsistent date formats
  const dateFormatSample = (idx: number, iso: string, mode: 'slash' | 'dmy') => {
    const [y, m, d] = iso.split('-').map(Number);
    if (mode === 'slash') return `${m}/${d}/${y}`;
    return `${pad2(d)}-${formatMonthShort(m)}-${y}`;
  };
  rows[5].orderDate = dateFormatSample(5, rows[5].orderDate, 'slash');
  rows[16].orderDate = dateFormatSample(16, rows[16].orderDate, 'dmy');
  rows[38].orderDate = dateFormatSample(38, rows[38].orderDate, 'slash');
  rows[61].shipDate = dateFormatSample(61, rows[61].shipDate, 'dmy');
  rows[88].orderDate = dateFormatSample(88, rows[88].orderDate, 'dmy');
  rows[119].orderDate = dateFormatSample(119, rows[119].orderDate, 'slash');

  // 4. Currency / percentage text strings instead of numbers
  rows[9].unitPrice = `$${rows[9].unitPrice}`;
  rows[27].unitCost = `$${rows[27].unitCost}`;
  rows[49].discount = `${Math.round(Number(rows[49].discount) * 100)}%`;
  rows[81].unitPrice = `$1,290.00`;
  rows[112].discount = `${Math.round(Number(rows[112].discount) * 100)}%`;

  // 5. Missing values
  rows[14].region = '';
  rows[33].discount = '';
  rows[58].salesRep = '';
  rows[79].segment = '';
  rows[101].region = '';
  rows[144].discount = '';

  // 6. Duplicate Order IDs (cloned rows appended at strategic spots)
  const dupA = { ...rows[20], rowNum: rows.length + 2 };
  const dupB = { ...rows[55], rowNum: rows.length + 3 };
  const dupC = { ...rows[90], rowNum: rows.length + 4 };
  const dupD = { ...rows[126], rowNum: rows.length + 5 };
  rows.push(dupA, dupB, dupC, dupD);

  return rows;
}

function generateHorizonRaw(): RawRecord[] {
  const rand = mulberry32(8842109);
  const regions = ['Americas', 'EMEA', 'APAC', 'LATAM'];
  const segments = ['Enterprise', 'Mid-Market', 'Growth', 'Startup'];
  const channels = ['Direct Sales', 'Reseller', 'Self-Serve', 'Marketplace'];
  const reps = ['Rachel Kim', 'Owen Foster', 'Sofia Alvarez', 'Liam OConnor', 'Aisha Khan', 'Ethan Park'];
  const shipModes = ['Auto-Provision', 'Guided Setup', 'Custom SLA'];
  const plans = [
    { cat: 'Core Platform', sub: 'Annual Suite', prod: 'CloudOps Enterprise Seat', price: 960, cost: 180 },
    { cat: 'Core Platform', sub: 'Annual Suite', prod: 'CloudOps Team Seat', price: 480, cost: 95 },
    { cat: 'Analytics', sub: 'BI Add-on', prod: 'InsightFlow Pro License', price: 360, cost: 70 },
    { cat: 'Analytics', sub: 'Warehouse', prod: 'DataSync Connector Pack', price: 620, cost: 145 },
    { cat: 'Security', sub: 'Compliance', prod: 'ZeroTrust SSO Module', price: 540, cost: 110 },
    { cat: 'Security', sub: 'Audit', prod: 'AuditVault Retention', price: 410, cost: 88 },
  ];
  const accounts = [
    'Stratos Bank', 'NovaBio Health', 'Kinetic Retail', 'Helios Energy', 'Cinder Logistics',
    'Quarry Systems', 'Bridgeway Insurance', 'Veridian Telecom', 'Atlas Shipping', 'Pulse Diagnostics',
    'Marrow Analytics', 'Bayside Freight', 'Cobalt Motors', 'Amberline Travel', 'Keystone Edu',
  ];

  const rows: RawRecord[] = [];
  for (let i = 0; i < 120; i++) {
    const month = Math.floor(rand() * 12) + 1;
    const day = Math.floor(rand() * 28) + 1;
    const orderDate = toIsoDate(2025, month, day);
    const shipMode = shipModes[Math.floor(rand() * shipModes.length)];
    const shipDate = addDays(orderDate, shipMode === 'Auto-Provision' ? 1 : shipMode === 'Guided Setup' ? 3 : 6);
    const plan = plans[Math.floor(rand() * plans.length)];
    const segment = segments[Math.floor(rand() * segments.length)];
    const qty = segment === 'Enterprise' ? Math.floor(rand() * 12) + 5 : Math.floor(rand() * 6) + 1;
    const discount = rand() < 0.3 ? 0 : rand() < 0.7 ? 0.1 : rand() < 0.9 ? 0.18 : 0.25;

    rows.push({
      rowNum: i + 2,
      orderId: `SUB-${41001 + i}`,
      orderDate,
      shipDate,
      customerName: accounts[Math.floor(rand() * accounts.length)],
      segment,
      region: regions[Math.floor(rand() * regions.length)],
      channel: channels[Math.floor(rand() * channels.length)],
      category: plan.cat,
      subCategory: plan.sub,
      productName: plan.prod,
      salesRep: reps[Math.floor(rand() * reps.length)],
      quantity: String(qty),
      unitPrice: plan.price.toFixed(2),
      unitCost: plan.cost.toFixed(2),
      discount: discount.toFixed(2),
      shippingMode: shipMode,
    });
  }

  // Dirty records
  rows[2].customerName = '  stratos bank  ';
  rows[8].region = 'emea';
  rows[14].unitPrice = `$${rows[14].unitPrice}`;
  rows[21].orderDate = '04/18/2025';
  rows[29].discount = '';
  rows[44].region = '';
  rows[52].category = 'CORE PLATFORM';
  rows[66].discount = '15%';
  rows[78].salesRep = ' rachel kim ';
  rows.push({ ...rows[10], rowNum: rows.length + 2 });
  rows.push({ ...rows[40], rowNum: rows.length + 3 });

  return rows;
}

export const INITIAL_DATASETS: Record<'northwind' | 'horizon', RawRecord[]> = {
  northwind: generateNorthwindRaw(),
  horizon: generateHorizonRaw(),
};

function findHeader(headers: string[], candidates: string[]): string | undefined {
  const lower = headers.map((h) => h.toLowerCase().replace(/[^a-z0-9]/g, ''));
  for (const c of candidates) {
    const idx = lower.findIndex((h) => h === c || h.includes(c));
    if (idx !== -1) return headers[idx];
  }
  return undefined;
}

export async function parseUploadedSpreadsheet(file: File): Promise<{
  records: RawRecord[];
  meta: DatasetMeta;
}> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array' });
  const sheetName = wb.SheetNames[0];
  const sheet = wb.Sheets[sheetName];
  const json = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '' });

  if (!json.length) {
    throw new Error('The uploaded file contains no data rows.');
  }

  const headers = Object.keys(json[0]);
  const mapCol = (cands: string[]) => findHeader(headers, cands);

  const colId = mapCol(['orderid', 'id', 'invoice', 'transaction', 'subid']);
  const colDate = mapCol(['orderdate', 'date', 'created', 'txndate']);
  const colShip = mapCol(['shipdate', 'delivery', 'fulfill', 'enddate']);
  const colCust = mapCol(['customer', 'client', 'account', 'company']);
  const colSeg = mapCol(['segment', 'tier', 'type', 'group']);
  const colReg = mapCol(['region', 'territory', 'area', 'country', 'state']);
  const colChan = mapCol(['channel', 'source', 'platform']);
  const colCat = mapCol(['category', 'department', 'line', 'productline']);
  const colSub = mapCol(['subcategory', 'sub', 'itemtype']);
  const colProd = mapCol(['product', 'item', 'plan', 'sku', 'description']);
  const colRep = mapCol(['salesrep', 'rep', 'owner', 'manager', 'agent']);
  const colQty = mapCol(['quantity', 'qty', 'units', 'seats', 'count']);
  const colPrice = mapCol(['unitprice', 'price', 'revenue', 'sales', 'amount', 'total']);
  const colCost = mapCol(['unitcost', 'cost', 'cogs']);
  const colDisc = mapCol(['discount', 'disc', 'rebate']);
  const colShipMode = mapCol(['shipmode', 'shipping', 'deliverymode', 'sla']);

  const records: RawRecord[] = json.slice(0, 1000).map((raw, i) => {
    const get = (col?: string, fallback = '') =>
      col && raw[col] !== undefined && raw[col] !== null ? String(raw[col]) : fallback;
    const rawPrice = get(colPrice, '100');
    const numericPrice = parseFloat(rawPrice.replace(/[^0-9.-]/g, '')) || 100;
    const rawCost = colCost ? get(colCost) : (numericPrice * 0.6).toFixed(2);
    const dStr = get(colDate, `2025-0${(i % 9) + 1}-15`);
    const sStr = colShip ? get(colShip, dStr) : addDays(dStr.match(/^\d{4}-\d{2}-\d{2}$/) ? dStr : '2025-06-15', 3);

    return {
      rowNum: i + 2,
      orderId: get(colId, `IMP-${10001 + i}`),
      orderDate: dStr,
      shipDate: sStr,
      customerName: get(colCust, `Account ${i + 1}`),
      segment: get(colSeg, 'Corporate'),
      region: get(colReg, 'General'),
      channel: get(colChan, 'Direct Sales'),
      category: get(colCat, 'General'),
      subCategory: get(colSub, 'Standard'),
      productName: get(colProd, 'Business Item'),
      salesRep: get(colRep, 'Unassigned Rep'),
      quantity: get(colQty, '1'),
      unitPrice: rawPrice,
      unitCost: rawCost,
      discount: get(colDisc, '0'),
      shippingMode: get(colShipMode, 'Standard'),
    };
  });

  const cleanName = file.name.replace(/\.(xlsx|xls|csv)$/i, '');
  return {
    records,
    meta: {
      id: 'custom',
      name: cleanName,
      shortName: cleanName.slice(0, 22),
      description: `Imported spreadsheet (${sheetName}) with ${records.length} rows mapped into the structured analysis model.`,
      fiscalPeriod: 'Imported Data',
      currencySymbol: '$',
      industry: 'Uploaded Business Dataset',
      rowLabel: 'rows',
    },
  };
}
