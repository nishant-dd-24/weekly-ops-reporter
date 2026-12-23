/**
 * Weekly operations report for Google Sheets.
 *
 * Reads three CSV exports from a Drive folder, fills the Cleaned_Orders and
 * Anomalies_Action_List tabs, and emails an HTML digest. The cleaning and anomaly rules
 * match the Python package in this repository.
 *
 * Setup: open Project Settings > Script Properties and add
 *   CSV_FOLDER_ID               ID of the Drive folder, from its URL
 *   DIGEST_RECIPIENTS           comma-separated email addresses
 *   STALLED_DAYS_THRESHOLD      optional, default 5
 *   REVENUE_DROP_THRESHOLD_PCT  optional, default 10
 * Then run installMondayTrigger() once and approve the permissions.
 */

const CURRENT_WEEK_FILE = 'orders_current_week.csv';
const PREVIOUS_WEEK_FILE = 'orders_prev_week.csv';
const CATEGORY_FILE = 'categories_lookup.csv';

const ORDER_COLUMNS = ['order_id', 'order_date', 'customer', 'sku', 'amount', 'status'];
const LOOKUP_COLUMNS = ['sku', 'product', 'category'];
const CLEANED_HEADERS = [
  'period', 'order_id', 'order_date', 'customer', 'sku', 'product', 'category', 'amount', 'status',
];
const ANOMALY_HEADERS = [
  'severity', 'anomaly_type', 'order_id', 'period', 'order_date', 'customer', 'amount', 'status',
  'details', 'recommended_action',
];

const STATUSES = ['SHIPPED', 'PENDING', 'CANCELLED', 'REFUNDED'];
// Valid orders that count as orders but bring in no money.
const NON_REVENUE_STATUSES = ['CANCELLED', 'REFUNDED'];
const STATUS_ALIASES = { CANCELED: 'CANCELLED' };
const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const UNCATEGORIZED = 'Uncategorized';

// Most urgent first. The order here is the order of the action list.
const ANOMALY_LABELS = {
  STALLED_ORDER: 'Stalled order',
  INVALID_AMOUNT: 'Invalid amount',
  UNREADABLE_RECORD: 'Unreadable record',
  WOW_REVENUE_DROP: 'Weekly revenue drop',
};

const COLORS = {
  ink: '#1B282D', muted: '#54646A', rule: '#D5DDDF', surface: '#FFFFFF', accent: '#00608A',
  HIGH: '#A3291D', MEDIUM: '#7F5200',
};
const FONT_STACK = 'Calibri, Carlito, Arial, sans-serif';
const MAX_DIGEST_ANOMALIES = 5;


// ---------------------------------------------------------------- Entry points

/** Runs the whole report. The Monday trigger calls this, and it is safe to run by hand. */
function runWeeklyOpsSync() {
  const config = readConfig_();
  const folder = DriveApp.getFolderById(config.folderId);
  const report = buildReport_(
    {
      current: readDriveFile_(folder, CURRENT_WEEK_FILE),
      previous: readDriveFile_(folder, PREVIOUS_WEEK_FILE),
      categories: readDriveFile_(folder, CATEGORY_FILE),
    },
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    config
  );

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  writeTable_(spreadsheet, 'Cleaned_Orders', CLEANED_HEADERS, report.orders);
  writeTable_(spreadsheet, 'Anomalies_Action_List', ANOMALY_HEADERS, report.anomalies);

  MailApp.sendEmail({
    to: config.recipients,
    subject: buildSubject_(report),
    body: headline_(report) + '\n\n' + spreadsheet.getUrl(),
    htmlBody: renderDigest_(report, spreadsheet.getUrl()),
  });
}

/** Schedules the report for Mondays between 8 and 9 AM. Running it again replaces the trigger. */
function installMondayTrigger() {
  readConfig_();
  ScriptApp.getProjectTriggers()
    .filter((trigger) => trigger.getHandlerFunction() === 'runWeeklyOpsSync')
    .forEach((trigger) => ScriptApp.deleteTrigger(trigger));
  ScriptApp.newTrigger('runWeeklyOpsSync')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(8)
    .create();
}


// ---------------------------------------------------------------- Google services

function readConfig_() {
  const properties = PropertiesService.getScriptProperties().getProperties();
  const missing = ['CSV_FOLDER_ID', 'DIGEST_RECIPIENTS'].filter((name) => !properties[name]);
  if (missing.length) {
    throw new Error(`Add ${missing.join(' and ')} in Project Settings > Script Properties.`);
  }
  return {
    folderId: properties.CSV_FOLDER_ID,
    recipients: properties.DIGEST_RECIPIENTS,
    stalledDays: numericProperty_(properties, 'STALLED_DAYS_THRESHOLD', 5),
    revenueDropPct: numericProperty_(properties, 'REVENUE_DROP_THRESHOLD_PCT', 10),
  };
}

function numericProperty_(properties, name, fallback) {
  const value = properties[name] ? Number(properties[name]) : fallback;
  if (!(value >= 0)) throw new Error(`Script property ${name} must be a number, 0 or higher.`);
  return value;
}

/** Drive allows several files with one name, so the most recently updated one is used. */
function readDriveFile_(folder, name) {
  const matches = folder.getFilesByName(name);
  let latest = null;
  while (matches.hasNext()) {
    const file = matches.next();
    if (!latest || file.getLastUpdated() > latest.getLastUpdated()) latest = file;
  }
  if (!latest) throw new Error(`${name} was not found in the Drive folder "${folder.getName()}".`);
  return latest.getBlob().getDataAsString('UTF-8');
}

function writeTable_(spreadsheet, name, headers, records) {
  const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  const rows = records.map((record) => headers.map((header) => toCell_(header, record[header])));
  sheet.clear();
  sheet.getRange(1, 1, rows.length + 1, headers.length).setValues([headers, ...rows]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setFontColor(COLORS.surface)
    .setBackground(COLORS.accent);
  if (rows.length) {
    sheet.getRange(2, headers.indexOf('order_date') + 1, rows.length, 1)
      .setNumberFormat('yyyy-mm-dd');
    sheet.getRange(2, headers.indexOf('amount') + 1, rows.length, 1)
      .setNumberFormat('$#,##0.00')
      .setHorizontalAlignment('right');
  }
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
}

/** A leading apostrophe keeps source text as text, so "=..." cannot become a formula. */
function toCell_(header, value) {
  if (typeof value === 'number') return value / 100; // Amounts are held in cents
  if (header === 'order_date' && parseDate_(value) === value) return value;
  return value ? `'${value}` : '';
}


// ---------------------------------------------------------------- Cleaning

/** Pure function from CSV text to report, with no Google services involved. */
function buildReport_(files, asOf, config) {
  const catalog = loadCatalog_(files.categories);
  const audit = { rawRows: 0, blankRows: 0, duplicates: 0, quarantined: 0, clean: 0 };
  const rows = [];
  [
    ['current', CURRENT_WEEK_FILE, files.current],
    ['previous', PREVIOUS_WEEK_FILE, files.previous],
  ].forEach(([period, sourceFile, text]) => {
    readRows_(text, sourceFile, ORDER_COLUMNS).forEach(({ line, row }) => {
      audit.rawRows += 1;
      if (ORDER_COLUMNS.every((column) => !row[column])) {
        audit.blankRows += 1;
      } else {
        rows.push({ period, sourceFile, line, ...normalize_(row, catalog) });
      }
    });
  });

  const kept = deduplicate_(rows);
  const orders = kept.filter((row) => !row.reason);
  const quarantined = kept.filter((row) => row.reason);
  audit.duplicates = rows.length - kept.length;
  audit.quarantined = quarantined.length;
  audit.clean = orders.length;

  const kpis = computeKpis_(orders);
  const anomalies = detectAnomalies_(orders, quarantined, kpis, asOf, config);
  return { asOf, orders, audit, kpis, anomalies };
}

function normalize_(row, catalog) {
  const orderDate = parseDate_(row.order_date);
  const amount = parseAmount_(row.amount);
  const status = parseStatus_(row.status);
  const sku = row.sku.toUpperCase();
  const { product, category } = catalog[sku] || { product: '', category: UNCATEGORIZED };

  const reasons = [];
  if (!row.order_id) reasons.push('order ID is missing');
  if (!orderDate) reasons.push(unreadable_('date', row.order_date));
  if (amount === null) reasons.push(unreadable_('amount', row.amount));
  else if (amount <= 0) reasons.push('amount is zero or negative');
  if (!status) reasons.push(unreadable_('status', row.status));

  return {
    order_id: row.order_id.toUpperCase(),
    order_date: orderDate || row.order_date,
    customer: row.customer,
    sku,
    product,
    category,
    amount: amount === null ? row.amount : amount,
    status: status || row.status,
    reason: reasons.join('; '),
  };
}

function unreadable_(field, text) {
  return text ? `${field} "${text}" is not recognized` : `${field} is missing`;
}

/** Reads 2026-12-21, 12/21/2026 (month first) or 21-Dec-2026. Returns ISO text or null. */
function parseDate_(text) {
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(text);
  const us = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(text);
  const named = /^(\d{1,2})-([a-z]{3})-(\d{4})$/i.exec(text);
  let parts;
  if (iso) parts = [iso[1], iso[2], iso[3]];
  else if (us) parts = [us[3], us[1], us[2]];
  else if (named) parts = [named[3], MONTHS.indexOf(named[2].toLowerCase()) + 1, named[1]];
  else return null;

  const [year, month, day] = parts.map(Number);
  const date = new Date(Date.UTC(year, month - 1, day));
  // Date.UTC rolls February 30 into March, so compare it with what was typed.
  const isReal = date.getUTCMonth() === month - 1 && date.getUTCDate() === day;
  return isReal ? date.toISOString().slice(0, 10) : null;
}

/** Reads "$1,250.00", "-50" or "(50.00)" as whole cents. Null if it is anything else. */
function parseAmount_(text) {
  const match =
    /^([-(])?\s*\$?\s*(-)?(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?\s*(\))?$/.exec(text);
  if (!match) return null;
  const [, lead, inner, whole, fraction = '', close] = match;
  if ((lead === '(') !== Boolean(close) || (lead && inner)) return null;
  const digits = `${fraction}000`;
  const roundUp = Number(digits[2]) >= 5 ? 1 : 0;
  const cents = Number(whole.replace(/,/g, '')) * 100 + Number(digits.slice(0, 2)) + roundUp;
  return lead || inner ? -cents : cents;
}

function parseStatus_(text) {
  const upper = text.toUpperCase();
  const status = STATUS_ALIASES[upper] || upper;
  return STATUSES.includes(status) ? status : null;
}

/** One row per order ID and week: valid first, then latest date, then last in the file. */
function deduplicate_(rows) {
  const best = new Map();
  rows.forEach((row, position) => {
    // Rows without an ID cannot be matched to each other, so each one is kept for review.
    const key = row.order_id ? `${row.period}|${row.order_id}` : `row ${position}`;
    if (!best.has(key) || !outranks_(rows[best.get(key)], row)) best.set(key, position);
  });
  return [...best.values()].sort((a, b) => a - b).map((position) => rows[position]);
}

function outranks_(a, b) {
  if (!a.reason !== !b.reason) return !a.reason;
  return (parseDate_(a.order_date) || '') > (parseDate_(b.order_date) || '');
}

function loadCatalog_(text) {
  const catalog = Object.create(null);
  const spellings = Object.create(null);
  readRows_(text, CATEGORY_FILE, LOOKUP_COLUMNS).forEach(({ row }) => {
    if (!row.sku) return;
    const name = row.category || UNCATEGORIZED;
    const key = name.toLowerCase();
    spellings[key] = spellings[key] || name;
    catalog[row.sku.toUpperCase()] = { product: row.product, category: spellings[key] };
  });
  return catalog;
}

function readRows_(text, name, required) {
  if (text.includes('\uFFFD')) throw new Error(`${name} is not UTF-8. Export it as CSV UTF-8.`);
  const [first, ...lines] = parseCsv_(text.replace(/^\uFEFF/, ''));
  const header = (first ? first.cells : [])
    .map((cell) => cell.trim().toLowerCase().replace(/\s+/g, '_'));
  const missing = required.filter((column) => !header.includes(column));
  if (missing.length) {
    const found = header.filter(Boolean).join(', ') || 'none';
    throw new Error(`${name} is missing the column(s) ${missing.join(', ')}. Found: ${found}.`);
  }
  const repeated = required.filter((column) => header.indexOf(column) !== header.lastIndexOf(column));
  if (repeated.length) {
    throw new Error(`${name} has more than one column named ${repeated.join(', ')}.`);
  }
  return lines.map(({ line, cells }) => {
    if (cells.slice(header.length).some((cell) => cell.trim())) {
      throw new Error(
        `${name} line ${line} has more values than the header has columns. ` +
          'Put quotes around values that contain commas, such as "$1,250.00".'
      );
    }
    const row = {};
    required.forEach((column) => {
      row[column] = (cells[header.indexOf(column)] || '').trim();
    });
    return { line, row };
  });
}

/** Keeps blank lines and line numbers, which the audit and the action list both need. */
function parseCsv_(text) {
  const records = [];
  let cells = [];
  let cell = '';
  let quoted = false;
  let line = 1;
  const endRecord = () => {
    records.push({ line, cells: [...cells, cell] });
    cells = [];
    cell = '';
  };
  const input = text.replace(/\r\n?/g, '\n');
  for (let i = 0; i < input.length; i += 1) {
    const char = input[i];
    if (quoted) {
      if (char === '"' && input[i + 1] === '"') {
        cell += '"';
        i += 1;
      } else if (char === '"') {
        quoted = false;
      } else {
        if (char === '\n') line += 1;
        cell += char;
      }
    } else if (char === '"' && cell === '') {
      quoted = true;
    } else if (char === ',') {
      cells.push(cell);
      cell = '';
    } else if (char === '\n') {
      endRecord();
      line += 1;
    } else {
      cell += char;
    }
  }
  if (cell || cells.length) endRecord();
  return records;
}


// ---------------------------------------------------------------- KPIs and anomalies

function computeKpis_(orders) {
  const current = weekMetrics_(orders.filter((order) => order.period === 'current'));
  const previous = weekMetrics_(orders.filter((order) => order.period === 'previous'));
  const change = {};
  Object.keys(current).forEach((metric) => {
    change[metric] = previous[metric] === 0
      ? null
      : ((current[metric] - previous[metric]) * 100) / previous[metric];
  });
  return { current, previous, change };
}

/** Cancelled and refunded orders count as orders, but not towards revenue. */
function weekMetrics_(orders) {
  const paying = orders.filter((order) => !NON_REVENUE_STATUSES.includes(order.status));
  const revenue = paying.reduce((total, order) => total + order.amount, 0);
  const shipped = orders.filter((order) => order.status === 'SHIPPED').length;
  const count = orders.length;
  return {
    revenue,
    orders: count,
    averageOrder: paying.length ? revenue / paying.length : 0,
    fulfillmentPct: count ? (shipped * 100) / count : 0,
  };
}

function detectAnomalies_(orders, quarantined, kpis, asOf, config) {
  const anomalies = [];
  // The previous week is a past snapshot. Orders still open today are in the current export.
  orders
    .filter((order) => order.period === 'current' && order.status === 'PENDING')
    .forEach((order) => {
      const days = Math.round((Date.parse(asOf) - Date.parse(order.order_date)) / 86400000);
      if (days <= config.stalledDays) return;
      anomalies.push({
        ...order,
        severity: 'HIGH',
        anomaly_type: 'STALLED_ORDER',
        details: `Pending for ${days} days (limit ${config.stalledDays})`,
        recommended_action: 'Confirm stock and ship date, then update the customer.',
      });
    });

  quarantined.forEach((row) => {
    const hasBadAmount = typeof row.amount === 'number' && row.amount <= 0;
    const reason = row.reason[0].toUpperCase() + row.reason.slice(1);
    anomalies.push({
      ...row,
      severity: 'HIGH',
      anomaly_type: hasBadAmount ? 'INVALID_AMOUNT' : 'UNREADABLE_RECORD',
      details: `${reason}. Excluded from all KPIs (${row.sourceFile} line ${row.line})`,
      recommended_action: hasBadAmount
        ? 'Check the invoice. Correct the amount or record it as a refund.'
        : 'Correct the row in the source system and export again.',
    });
  });

  const revenueChange = kpis.change.revenue;
  if (revenueChange !== null && revenueChange < -config.revenueDropPct) {
    anomalies.push({
      severity: 'MEDIUM',
      anomaly_type: 'WOW_REVENUE_DROP',
      order_id: '',
      period: 'current',
      order_date: '',
      customer: '',
      amount: '',
      status: '',
      details:
        `Revenue fell ${Math.abs(revenueChange).toFixed(1)}% week over week, from ` +
        `${money_(kpis.previous.revenue)} to ${money_(kpis.current.revenue)} ` +
        `(limit ${config.revenueDropPct}%)`,
      recommended_action: 'Compare the two weeks by category on the Cleaned_Orders tab.',
    });
  }

  const typeOrder = Object.keys(ANOMALY_LABELS);
  const sortKey = (item) => [
    typeOrder.indexOf(item.anomaly_type), item.order_date, item.order_id,
  ];
  return anomalies.sort((a, b) => compareKeys_(sortKey(a), sortKey(b)));
}

function compareKeys_(a, b) {
  const index = a.findIndex((value, i) => value !== b[i]);
  if (index === -1) return 0;
  return a[index] < b[index] ? -1 : 1;
}


// ---------------------------------------------------------------- Email digest

function buildSubject_(report) {
  const count = report.anomalies.length;
  return (
    `Weekly ops report ${report.asOf}: ${money_(report.kpis.current.revenue)} revenue ` +
    `(${change_(report.kpis.change.revenue)}), ${count} ${count === 1 ? 'anomaly' : 'anomalies'}`
  );
}

function headline_(report) {
  const delta = report.kpis.change.revenue;
  let revenue = 'Revenue is level with the previous week';
  if (delta === null) {
    revenue = 'Revenue has no previous week to compare with';
  } else if (delta !== 0) {
    const direction = delta < 0 ? 'down' : 'up';
    revenue = `Revenue is ${direction} ${Math.abs(delta).toFixed(1)}% on the previous week`;
  }
  const count = report.anomalies.length;
  return `${revenue}. ${count === 1 ? '1 item needs' : `${count || 'No'} items need`} attention.`;
}

/** Tables and inline styles, because email clients ignore most other layout CSS. */
function renderDigest_(report, spreadsheetUrl) {
  const { current, previous, change } = report.kpis;
  const rule = `border-bottom:1px solid ${COLORS.rule};`;
  const right = 'text-align:right;white-space:nowrap;';
  const muted = `color:${COLORS.muted};`;
  const table = '<table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;">';
  const heading = (text) => `<h2 style="margin:32px 0 8px;font-size:18px;">${text}</h2>`;

  const isFlagged = report.anomalies.some((item) => item.anomaly_type === 'WOW_REVENUE_DROP');
  const metricRow = (label, format, key) => {
    const flag = key === 'revenue' && isFlagged ? `font-weight:bold;color:${COLORS.MEDIUM};` : '';
    return (
      `<tr><th scope="row" style="${rule}padding:10px 0;text-align:left;font-weight:normal;">` +
      `${label}</th>` +
      `<td style="${rule}${right}padding:10px 0 10px 12px;font-weight:bold;">` +
      `${format(current[key])}</td>` +
      `<td style="${rule}${right}${muted}padding:10px 0 10px 12px;">${format(previous[key])}</td>` +
      `<td style="${rule}${right}${flag}padding:10px 0 10px 12px;">${change_(change[key])}</td></tr>`
    );
  };
  const metrics =
    metricRow('Total revenue', money_, 'revenue') +
    metricRow('Orders', String, 'orders') +
    metricRow('Average order value', money_, 'averageOrder') +
    metricRow('Fulfillment rate', (value) => `${value.toFixed(1)}%`, 'fulfillmentPct');
  const metricHeader = ['Metric', 'This week', 'Previous week', 'Change']
    .map((label, index) =>
      `<th scope="col" style="${rule}${muted}font-size:14px;font-weight:normal;` +
      `padding:8px 0 8px ${index ? 12 : 0}px;text-align:${index ? 'right' : 'left'};">${label}</th>`)
    .join('');

  const anomalies = report.anomalies.slice(0, MAX_DIGEST_ANOMALIES).map((item) => {
    const amount = typeof item.amount === 'number' ? money_(item.amount) : escape_(item.amount);
    const title = `${ANOMALY_LABELS[item.anomaly_type]} ${escape_(item.order_id)}`.trim();
    return (
      `<tr><td style="${rule}padding:12px 0;vertical-align:top;"><strong>${title}</strong>` +
      ` <span style="color:${COLORS[item.severity]};">(${item.severity.toLowerCase()})</span>` +
      (item.customer ? `<br>${escape_(item.customer)}` : '') +
      `<br><span style="${muted}">${escape_(item.details)}</span>` +
      `<br>${item.recommended_action}</td>` +
      `<td style="${rule}${right}padding:12px 0 12px 16px;vertical-align:top;">${amount}</td></tr>`
    );
  }).join('');
  const hiddenCount = report.anomalies.length - MAX_DIGEST_ANOMALIES;
  const more = hiddenCount > 0
    ? `<p style="${muted}font-size:14px;">${hiddenCount} more on the Anomalies_Action_List tab.</p>`
    : '';

  const audit = [
    ['Rows read', report.audit.rawRows],
    ['Blank rows dropped', report.audit.blankRows],
    ['Duplicates removed', report.audit.duplicates],
    ['Invalid rows quarantined', report.audit.quarantined],
    ['Clean orders', report.audit.clean],
  ].map(([label, value]) =>
    `<tr><td style="${rule}padding:6px 0;">${label}</td>` +
    `<td style="${rule}${right}padding:6px 0;">${value}</td></tr>`).join('');

  return (
    `<div style="max-width:640px;margin:0 auto;padding:24px 16px;font-family:${FONT_STACK};` +
    `font-size:16px;line-height:22px;color:${COLORS.ink};background:${COLORS.surface};">` +
    `<h1 style="margin:0;font-size:24px;line-height:30px;color:${COLORS.accent};">` +
    'Weekly operations report</h1>' +
    `<p style="margin:4px 0 0;font-size:14px;${muted}">As of ${report.asOf}</p>` +
    `<p style="margin:20px 0;font-size:18px;line-height:26px;">${headline_(report)}</p>` +
    `${table}<tr>${metricHeader}</tr>${metrics}</table>` +
    heading(`Needs attention (${report.anomalies.length})`) +
    (anomalies
      ? `${table}${anomalies}</table>${more}`
      : '<p>No stalled orders, invalid rows or large revenue drop this week.</p>') +
    `${heading('Data cleaning')}${table}${audit}</table>` +
    `<p style="margin:24px 0;"><a href="${spreadsheetUrl}" style="color:${COLORS.accent};">` +
    'Open the spreadsheet</a></p>' +
    `<p style="margin:0;font-size:14px;line-height:20px;${muted}">Revenue: Sum of shipped ` +
    'and pending orders. Cancelled and refunded orders, and rows with an invalid amount, are ' +
    'left out.<br>Fulfillment rate: Shipped orders as a share of all valid ' +
    'orders. The change is relative, not in percentage points.</p></div>'
  );
}

function money_(cents) {
  const dollars = (Math.abs(cents) / 100).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return `${cents < 0 ? '-' : ''}$${dollars}`;
}

function change_(delta) {
  return delta === null ? 'n/a' : `${delta < 0 ? '-' : '+'}${Math.abs(delta).toFixed(1)}%`;
}

function escape_(text) {
  const entities = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };
  return String(text).replace(/[&<>"']/g, (char) => entities[char]);
}
