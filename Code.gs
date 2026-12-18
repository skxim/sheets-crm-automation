/**
 * Google Sheets CRM Automation (Google Apps Script, V8 runtime)
 *
 * What it does
 *  - Turns a blank Google Sheet into a styled lead tracker (Leads + Settings + Dashboard + Log)
 *  - Dropdown statuses, currency & date formats, conditional highlighting of overdue follow-ups
 *  - Auto-fills "Last Updated" whenever a lead row is edited (onEdit)
 *  - Builds a live formula-driven Dashboard with a chart
 *  - Sends a daily HTML email digest: new leads, due today, overdue follow-ups, upcoming
 *  - Installs / removes its own daily time-based trigger
 *
 * Quick start: open the script editor (Extensions → Apps Script), paste this file,
 * reload the spreadsheet, then use the "⚡ CRM Automation" menu → "Set up CRM sheets".
 */

const LEADS_SHEET = 'Leads';
const SETTINGS_SHEET = 'Settings';
const DASHBOARD_SHEET = 'Dashboard';
const LOG_SHEET = 'Log';

const HEADERS = [
  'ID', 'Date Added', 'Name', 'Company', 'Email', 'Phone', 'Source', 'Status',
  'Deal Value', 'Owner', 'Next Follow-up', 'Notes', 'Last Updated'
];
const STATUSES = ['New', 'Contacted', 'Proposal Sent', 'Won', 'Lost'];
const OPEN_STATUSES = ['New', 'Contacted', 'Proposal Sent'];
const SOURCES = ['Website', 'Referral', 'LinkedIn', 'Cold email', 'Event', 'Other'];

const COL = {
  ID: 1, DATE_ADDED: 2, NAME: 3, COMPANY: 4, EMAIL: 5, PHONE: 6, SOURCE: 7,
  STATUS: 8, DEAL_VALUE: 9, OWNER: 10, FOLLOW_UP: 11, NOTES: 12, LAST_UPDATED: 13
};
const LAST_ROW = 1000;

const COLOR = {
  primary: '#1F3864',
  accent: '#2F5597',
  light: '#F3F6FB',
  border: '#D9E1F2',
  dangerBg: '#FCE8E6',
  dangerText: '#B3261E',
  successBg: '#E6F4EA',
  mutedBg: '#F1F3F4',
  warningBg: '#FEF7E0'
};

// ---------------------------------------------------------------------------
// Menu & triggers
// ---------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚡ CRM Automation')
    .addItem('1. Set up CRM sheets', 'setupWorkbook')
    .addItem('2. Add 12 demo leads', 'addSampleLeads')
    .addSeparator()
    .addItem('Rebuild dashboard', 'buildDashboard')
    .addItem('Send daily digest now', 'sendDailyDigestFromMenu')
    .addItem('Install daily digest trigger', 'installDailyTrigger')
    .addItem('Remove digest triggers', 'removeTriggers')
    .addSeparator()
    .addItem('Tidy leads (fill IDs, trim spaces)', 'tidyLeads')
    .addToUi();
}

/** Runs automatically on every manual edit (simple trigger, no authorization needed). */
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== LEADS_SHEET) return;
  const startRow = e.range.getRow();
  const endRow = e.range.getEndRow();
  const startCol = e.range.getColumn();
  const endCol = e.range.getEndColumn();
  if (endRow < 2 || endCol > COL.NOTES || startCol > COL.NOTES) return;
  const firstRow = Math.max(startRow, 2);
  const now = new Date();
  for (let r = firstRow; r <= endRow; r++) {
    sheet.getRange(r, COL.LAST_UPDATED).setValue(now);
  }
}

// ---------------------------------------------------------------------------
// 1. Setup
// ---------------------------------------------------------------------------
function setupWorkbook() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  setupLeadsSheet_(ss);
  setupSettingsSheet_(ss);
  setupLogSheet_(ss);
  buildDashboard();
  ss.toast('CRM is ready. Next: add demo leads or import your own.', 'CRM Automation', 6);
}

function setupLeadsSheet_(ss) {
  const sheet = ss.getSheetByName(LEADS_SHEET) || ss.insertSheet(LEADS_SHEET, 0);
  const settings = getSettings_();
  const moneyFormat = moneyFormat_(settings.CURRENCY);
  const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);

  headerRange.setValues([HEADERS]);
  styleTitleRow_(sheet, 1, HEADERS.length);
  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 30);

  const widths = [55, 105, 150, 150, 190, 125, 105, 115, 105, 110, 120, 260, 140];
  widths.forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });

  // Formats
  sheet.getRange(2, COL.DATE_ADDED, LAST_ROW, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, COL.FOLLOW_UP, LAST_ROW, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, COL.LAST_UPDATED, LAST_ROW, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  sheet.getRange(2, COL.DEAL_VALUE, LAST_ROW, 1).setNumberFormat(moneyFormat);
  sheet.getRange(2, COL.ID, LAST_ROW, 1).setHorizontalAlignment('center');

  // Status dropdown
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(STATUSES, true)
    .setAllowInvalid(false)
    .setHelpText('Choose one of: ' + STATUSES.join(', '))
    .build();
  sheet.getRange(2, COL.STATUS, LAST_ROW, 1).setDataValidation(statusRule);

  // Conditional formatting
  const dataRange = sheet.getRange(2, 1, LAST_ROW - 1, HEADERS.length);
  const rules = [];

  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($K2<>"",$K2<TODAY(),$H2<>"Won",$H2<>"Lost")')
    .setBackground(COLOR.dangerBg)
    .setRanges([dataRange])
    .build());

  const statusColors = {
    'Won': COLOR.successBg,
    'Lost': COLOR.mutedBg,
    'Proposal Sent': COLOR.warningBg,
    'Contacted': '#E8F0FE',
    'New': '#FFFFFF'
  };
  Object.keys(statusColors).forEach(function (status) {
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(status)
      .setBackground(statusColors[status])
      .setRanges([sheet.getRange(2, COL.STATUS, LAST_ROW - 1, 1)])
      .build());
  });
  sheet.setConditionalFormatRules(rules);

  // Light borders for the table area
  dataRange.setBorder(true, true, true, true, true, true, COLOR.border, SpreadsheetApp.BorderStyle.SOLID);
}

function setupSettingsSheet_(ss) {
  let sheet = ss.getSheetByName(SETTINGS_SHEET);
  if (!sheet) sheet = ss.insertSheet(SETTINGS_SHEET);
  let email = '';
  try { email = Session.getActiveUser().getEmail(); } catch (err) { /* ignore */ }
  const defaults = [
    ['Setting', 'Value', 'Notes'],
    ['OWNER_EMAIL', email, 'Daily digest recipient. Change to any email you want.'],
    ['DIGEST_HOUR', 8, 'Hour of the day (0–23) when the daily digest is sent.'],
    ['CURRENCY', 'USD', 'Currency code for deal values: USD, EUR, GBP, UAH, etc.'],
    ['COMPANY_NAME', 'My Studio', 'Shown in the digest email header.']
  ];
  if (sheet.getLastRow() < 2) {
    sheet.getRange(1, 1, defaults.length, 3).setValues(defaults);
  }
  styleTitleRow_(sheet, 1, 3);
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 160);
  sheet.setColumnWidth(2, 240);
  sheet.setColumnWidth(3, 420);
  sheet.getRange(2, 1, 4, 3).setBorder(true, true, true, true, true, true, COLOR.border, SpreadsheetApp.BorderStyle.SOLID);
}

function setupLogSheet_(ss) {
  const sheet = ss.getSheetByName(LOG_SHEET) || ss.insertSheet(LOG_SHEET);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 3).setValues([['Timestamp', 'Event', 'Details']]);
  }
  styleTitleRow_(sheet, 1, 3);
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 170);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 520);
  sheet.getRange(2, 1, LAST_ROW, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
}

// ---------------------------------------------------------------------------
// 2. Dashboard (live formulas + chart)
// ---------------------------------------------------------------------------
function buildDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(DASHBOARD_SHEET) || ss.insertSheet(DASHBOARD_SHEET);
  const settings = getSettings_();
  const moneyFormat = moneyFormat_(settings.CURRENCY);

  sheet.getCharts().forEach(function (chart) { sheet.removeChart(chart); });
  sheet.clear();
  sheet.setHiddenGridlines(true);

  // Title
  sheet.getRange('A1:F1').merge().setValue('Sales Pipeline Dashboard')
    .setFontSize(20).setFontWeight('bold').setFontColor(COLOR.primary)
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 38);
  sheet.getRange('A2:F2').merge()
    .setValue('Live formulas over the Leads sheet · last recalculated:')
    .setFontColor('#666666').setFontStyle('italic');
  sheet.getRange('G2').setFormula('=TEXT(NOW(),"yyyy-mm-dd hh:mm")').setFontColor('#666666').setFontStyle('italic');

  // Section headers
  sheet.getRange('A4:B4').merge().setValue('KEY METRICS');
  sheet.getRange('D4:F4').merge().setValue('PIPELINE BY STATUS');
  sheet.getRange('A14:C14').merge().setValue('LEAD SOURCES');
  ['A4', 'D4', 'A14'].forEach(function (a1) {
    sheet.getRange(a1).setBackground(COLOR.primary).setFontColor('#FFFFFF')
      .setFontWeight('bold').setHorizontalAlignment('left').setVerticalAlignment('middle');
  });

  const metrics = [
    ['Total leads', '=COUNTA(Leads!A2:A' + LAST_ROW + ')', '0'],
    ['New leads (last 7 days)', '=COUNTIFS(Leads!B2:B' + LAST_ROW + ',">="&TODAY()-7)', '0'],
    ['Open leads', '=COUNTIF(Leads!H2:H' + LAST_ROW + ',"New")+COUNTIF(Leads!H2:H' + LAST_ROW + ',"Contacted")+COUNTIF(Leads!H2:H' + LAST_ROW + ',"Proposal Sent")', '0'],
    ['Overdue follow-ups', '=COUNTIFS(Leads!K2:K' + LAST_ROW + ',"<"&TODAY(),Leads!K2:K' + LAST_ROW + ',"<>",Leads!H2:H' + LAST_ROW + ',"<>Won",Leads!H2:H' + LAST_ROW + ',"<>Lost")', '0'],
    ['Pipeline value (open deals)', '=SUMIFS(Leads!I2:I' + LAST_ROW + ',Leads!H2:H' + LAST_ROW + ',"New")+SUMIFS(Leads!I2:I' + LAST_ROW + ',Leads!H2:H' + LAST_ROW + ',"Contacted")+SUMIFS(Leads!I2:I' + LAST_ROW + ',Leads!H2:H' + LAST_ROW + ',"Proposal Sent")', moneyFormat],
    ['Won revenue', '=SUMIF(Leads!H2:H' + LAST_ROW + ',"Won",Leads!I2:I' + LAST_ROW + ')', moneyFormat],
    ['Win rate (closed deals)', '=IFERROR(COUNTIF(Leads!H2:H' + LAST_ROW + ',"Won")/(COUNTIF(Leads!H2:H' + LAST_ROW + ',"Won")+COUNTIF(Leads!H2:H' + LAST_ROW + ',"Lost")),0)', '0%']
  ];

  sheet.getRange('A5').setValue('Metric');
  sheet.getRange('B5').setValue('Value');
  styleTableHeader_(sheet.getRange('A5:B5'));
  metrics.forEach(function (m, i) {
    const r = 6 + i;
    sheet.getRange(r, 1).setValue(m[0]);
    sheet.getRange(r, 2).setFormula(m[1]).setNumberFormat(m[2]).setFontWeight('bold');
  });
  sheet.getRange('A6:A12').setBorder(true, true, true, true, false, false, COLOR.border, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange('B6:B12').setBorder(true, true, true, true, false, false, COLOR.border, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange('A9:B9').setBackground(COLOR.dangerBg).setFontColor(COLOR.dangerText);

  // Status table (drives the chart)
  sheet.getRange('D5').setValue('Status');
  sheet.getRange('E5').setValue('Leads');
  sheet.getRange('F5').setValue('Value');
  styleTableHeader_(sheet.getRange('D5:F5'));
  STATUSES.forEach(function (status, i) {
    const r = 6 + i;
    sheet.getRange(r, 4).setValue(status);
    sheet.getRange(r, 5).setFormula('=COUNTIF(Leads!$H$2:$H$' + LAST_ROW + ',$D' + r + ')').setHorizontalAlignment('center');
    sheet.getRange(r, 6).setFormula('=SUMIF(Leads!$H$2:$H$' + LAST_ROW + ',$D' + r + ',Leads!$I$2:$I$' + LAST_ROW + ')').setNumberFormat(moneyFormat);
  });
  sheet.getRange('D11').setValue('Total').setFontWeight('bold');
  sheet.getRange('E11').setFormula('=SUM(E6:E10)').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange('F11').setFormula('=SUM(F6:F10)').setFontWeight('bold').setNumberFormat(moneyFormat);
  sheet.getRange('D6:F11').setBorder(true, true, true, true, true, true, COLOR.border, SpreadsheetApp.BorderStyle.SOLID);

  // Source table
  sheet.getRange('A15').setValue('Source');
  sheet.getRange('B15').setValue('Leads');
  sheet.getRange('C15').setValue('Value');
  styleTableHeader_(sheet.getRange('A15:C15'));
  SOURCES.forEach(function (source, i) {
    const r = 16 + i;
    sheet.getRange(r, 1).setValue(source);
    sheet.getRange(r, 2).setFormula('=COUNTIF(Leads!$G$2:$G$' + LAST_ROW + ',$A' + r + ')').setHorizontalAlignment('center');
    sheet.getRange(r, 3).setFormula('=SUMIF(Leads!$G$2:$G$' + LAST_ROW + ',$A' + r + ',Leads!$I$2:$I$' + LAST_ROW + ')').setNumberFormat(moneyFormat);
  });
  sheet.getRange('A16:C21').setBorder(true, true, true, true, true, true, COLOR.border, SpreadsheetApp.BorderStyle.SOLID);

  // Chart: leads by status
  const chart = sheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(sheet.getRange('D5:E10'))
    .setPosition(13, 4, 0, 0)
    .setOption('title', 'Leads by status')
    .setOption('legend', { position: 'none' })
    .setOption('colors', [COLOR.accent])
    .setOption('width', 470)
    .setOption('height', 290)
    .build();
  sheet.insertChart(chart);

  // Column widths
  sheet.setColumnWidth(1, 230);
  sheet.setColumnWidth(2, 120);
  sheet.setColumnWidth(3, 110);
  sheet.setColumnWidth(4, 130);
  sheet.setColumnWidth(5, 70);
  sheet.setColumnWidth(6, 110);
  sheet.setColumnWidth(7, 120);

  return sheet;
}

// ---------------------------------------------------------------------------
// 3. Sample data & maintenance
// ---------------------------------------------------------------------------
function addSampleLeads() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(LEADS_SHEET)) setupWorkbook();
  const sheet = ss.getSheetByName(LEADS_SHEET);

  const last = sheet.getLastRow();
  let nextId = 1;
  if (last > 1) {
    const ids = sheet.getRange(2, COL.ID, last - 1, 1).getValues();
    ids.forEach(function (row) {
      const n = Number(row[0]);
      if (n >= nextId) nextId = n + 1;
    });
  }

  const samples = [
    ['Olivia Bennett', 'Northwind Interiors', 'olivia@northwind-interiors.example', '+1 415 555 0132', 'Website', 'New', 1800, 'Sam', 1, 'Asked for a landing page + booking bot'],
    ['Marcus Reed', 'Reed Logistics', 'marcus.reed@reedlogistics.example', '+1 312 555 0198', 'Referral', 'New', 4200, 'Sam', 0, 'Referral from Olivia; wants scope call'],
    ['Priya Shah', 'Bright Path Tutoring', 'priya@brightpath.example', '+44 20 7946 0112', 'LinkedIn', 'Contacted', 950, 'Sam', -2, 'Sent questionnaire, waiting for reply'],
    ['Daniel Kim', 'Kim & Co Accounting', 'daniel@kimco.example', '+1 646 555 0177', 'Cold email', 'Contacted', 2600, 'Alex', -1, 'Follow up about API integration budget'],
    ['Sofia Martinez', 'Casa Verde Studio', 'sofia@casaverde.example', '+34 91 555 0144', 'Website', 'Proposal Sent', 3100, 'Sam', 0, 'Proposal sent yesterday; decision expected today'],
    ['James O\'Connor', 'Harbor Fitness', 'james@harborfitness.example', '+353 1 555 0163', 'Event', 'Proposal Sent', 5400, 'Alex', 3, 'Wants CRM + daily digest for 3 locations'],
    ['Emma Wilson', 'Wilson Legal', 'emma@wilsonlegal.example', '+1 206 555 0189', 'Referral', 'Won', 3800, 'Sam', null, 'Signed; kickoff scheduled'],
    ['Liam Novak', 'Novak Auto Parts', 'liam@novakparts.example', '+420 2 555 0121', 'Website', 'Won', 2200, 'Alex', null, 'Delivered scraper + Excel report'],
    ['Chloe Dubois', 'Maison Dubois', 'chloe@maisondubois.example', '+33 1 55 55 01 23', 'LinkedIn', 'Lost', 1500, 'Sam', null, 'Chose a DIY builder — revisit in 3 months'],
    ['Noah Anderson', 'Anderson Roofing', 'noah@andersonroofing.example', '+1 720 555 0155', 'Cold email', 'Lost', 900, 'Alex', null, 'Budget frozen until next quarter'],
    ['Aisha Khan', 'Khan Digital', 'aisha@khandigital.example', '+44 161 555 0148', 'Other', 'New', 1200, 'Sam', 5, 'Inbound via partner; qualify on Monday'],
    ['Tom Fischer', 'Fischer Consulting', 'tom@fischerconsulting.example', '+49 30 555 0173', 'Referral', 'Contacted', 4700, 'Alex', -4, 'Overdue: confirm discovery call time']
  ];

  const now = new Date();
  const rows = samples.map(function (s, i) {
    return [
      nextId + i,
      dateOffset_(s[8] < 0 ? s[8] - 3 : -(i + 1)),
      s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7],
      s[8] === null ? '' : dateOffset_(s[8]),
      s[9],
      now
    ];
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
  ss.toast('Added ' + rows.length + ' demo leads. Open the Dashboard tab to see live numbers.', 'CRM Automation', 6);
}

function tidyLeads() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LEADS_SHEET);
  if (!sheet) {
    ss.toast('Run "Set up CRM sheets" first.', 'CRM Automation', 5);
    return;
  }
  const last = sheet.getLastRow();
  if (last < 2) return;

  const values = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  let nextId = 1;
  values.forEach(function (row) {
    const n = Number(row[COL.ID - 1]);
    if (n >= nextId) nextId = n + 1;
  });

  let fixed = 0;
  values.forEach(function (row, i) {
    const r = i + 2;
    const name = String(row[COL.NAME - 1] || '').trim();
    if (!name) return;
    if (!row[COL.ID - 1]) {
      sheet.getRange(r, COL.ID).setValue(nextId++);
      fixed++;
    }
    const trims = [[COL.NAME, name], [COL.COMPANY, String(row[COL.COMPANY - 1] || '').trim()],
      [COL.EMAIL, String(row[COL.EMAIL - 1] || '').trim()], [COL.PHONE, String(row[COL.PHONE - 1] || '').trim()],
      [COL.OWNER, String(row[COL.OWNER - 1] || '').trim()]];
    trims.forEach(function (pair) {
      if (row[pair[0] - 1] !== pair[1]) {
        sheet.getRange(r, pair[0]).setValue(pair[1]);
      }
    });
    if (!row[COL.DATE_ADDED - 1]) {
      sheet.getRange(r, COL.DATE_ADDED).setValue(new Date());
    }
  });
  ss.toast('Tidy complete. IDs filled: ' + fixed + '.', 'CRM Automation', 5);
}

// ---------------------------------------------------------------------------
// 4. Daily digest email
// ---------------------------------------------------------------------------
function sendDailyDigestFromMenu() {
  const result = sendDailyDigest();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Digest sent to ' + result.recipient + ' (' + result.overdue + ' overdue, ' +
    result.dueToday + ' due today, ' + result.newLeads + ' new).',
    'CRM Automation', 7
  );
}

/**
 * Main digest function. Can be called manually or by the installed daily trigger.
 * Returns a small summary object (useful for tests/logs).
 */
function sendDailyDigest() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getSettings_();
  const leads = readLeads_();
  const today = startOfDay_(new Date());
  const tomorrow = addDays_(today, 1);
  const weekAhead = addDays_(today, 7);
  const since = addDays_(today, -1);

  const isOpen = function (lead) { return OPEN_STATUSES.indexOf(lead.status) !== -1; };
  const newLeads = leads.filter(function (l) { return l.dateAdded && l.dateAdded >= since; });
  const overdue = leads.filter(function (l) {
    return isOpen(l) && l.followUp && l.followUp < today;
  }).sort(function (a, b) { return a.followUp - b.followUp; });
  const dueToday = leads.filter(function (l) {
    return isOpen(l) && l.followUp && l.followUp >= today && l.followUp < tomorrow;
  });
  const upcoming = leads.filter(function (l) {
    return isOpen(l) && l.followUp && l.followUp >= tomorrow && l.followUp < weekAhead;
  }).sort(function (a, b) { return a.followUp - b.followUp; });

  const openDeals = leads.filter(isOpen);
  const pipelineValue = openDeals.reduce(function (sum, l) { return sum + l.dealValue; }, 0);

  const recipient = String(settings.OWNER_EMAIL || '').trim() || safeActiveEmail_();
  if (!recipient) {
    throw new Error('No OWNER_EMAIL in Settings and no active user email available.');
  }

  const html = buildDigestHtml_({
    settings: settings, leads: leads, newLeads: newLeads, overdue: overdue,
    dueToday: dueToday, upcoming: upcoming, pipelineValue: pipelineValue
  });
  const subject = 'CRM Daily Digest — ' + overdue.length + ' overdue, ' + dueToday.length +
    ' due today, ' + newLeads.length + ' new';

  MailApp.sendEmail({ to: recipient, subject: subject, htmlBody: html });
  logEvent_('Daily digest', 'to=' + recipient + ', overdue=' + overdue.length +
    ', dueToday=' + dueToday.length + ', new=' + newLeads.length + ', upcoming=' + upcoming.length);

  return {
    recipient: recipient,
    overdue: overdue.length,
    dueToday: dueToday.length,
    newLeads: newLeads.length,
    upcoming: upcoming.length
  };
}

function buildDigestHtml_(data) {
  const s = data.settings;
  const currency = moneyFormat_(s.CURRENCY);
  const company = escapeHtml_(s.COMPANY_NAME || 'CRM');
  const dateLabel = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'EEEE, d MMMM yyyy');
  const money = function (v) { return s.CURRENCY + ' ' + formatNumber_(v); };
  const totalLeads = data.leads.length;
  const openCount = data.leads.filter(function (l) { return OPEN_STATUSES.indexOf(l.status) !== -1; }).length;

  const summaryCards =
    '<table role="presentation" cellpadding="0" cellspacing="0" width="100%" style="margin:18px 0 22px 0;">' +
      '<tr>' +
        card_('New (24h)', data.newLeads.length, '#1A73E8') +
        card_('Due today', data.dueToday.length, '#F9AB00') +
        card_('Overdue', data.overdue.length, '#D93025') +
        card_('Upcoming (7d)', data.upcoming.length, '#188038') +
      '</tr>' +
    '</table>';

  const intro = 'Here is your pipeline snapshot. Total leads in CRM: <b>' + totalLeads +
    '</b> · Open: <b>' + openCount + '</b> · Open pipeline value: <b>' + escapeHtml_(money(data.pipelineValue)) + '</b>.';

  const overdueSection = section_('🚨 Overdue follow-ups', data.overdue,
    'Nothing is overdue. Great job!', currency, true);
  const dueSection = section_('📅 Due today', data.dueToday,
    'No follow-ups scheduled for today.', currency, false);
  const newSection = section_('🆕 New leads (last 24h)', data.newLeads,
    'No new leads in the last 24 hours.', currency, false);
  const upcomingSection = data.upcoming.length
    ? section_('🗓 Coming up in the next 7 days', data.upcoming, '', currency, false)
    : '';

  return '' +
    '<div style="background:#F3F6FB;padding:24px 12px;font-family:Arial,Helvetica,sans-serif;color:#202124;">' +
      '<div style="max-width:680px;margin:0 auto;background:#FFFFFF;border:1px solid #D9E1F2;border-radius:10px;overflow:hidden;">' +
        '<div style="background:#1F3864;color:#FFFFFF;padding:22px 26px;">' +
          '<div style="font-size:12px;letter-spacing:1.2px;text-transform:uppercase;opacity:0.8;">' + company + ' · CRM Digest</div>' +
          '<div style="font-size:22px;font-weight:bold;margin-top:6px;">' + dateLabel + '</div>' +
        '</div>' +
        '<div style="padding:22px 26px 26px 26px;font-size:14px;line-height:1.5;">' +
          '<p style="margin:0 0 6px 0;">' + intro + '</p>' +
          summaryCards +
          overdueSection +
          dueSection +
          newSection +
          upcomingSection +
          '<p style="margin:26px 0 0 0;font-size:12px;color:#777777;">' +
            'Generated automatically by Google Sheets CRM Automation. ' +
            'Recipient and schedule can be changed in the <b>Settings</b> sheet.' +
          '</p>' +
        '</div>' +
      '</div>' +
    '</div>';
}

function card_(label, value, color) {
  return '<td width="25%" valign="top" style="padding:0 4px;">' +
    '<div style="background:#F8FAFD;border:1px solid #E3E9F4;border-top:4px solid ' + color +
    ';border-radius:8px;padding:12px 10px;text-align:center;">' +
      '<div style="font-size:24px;font-weight:bold;color:' + color + ';">' + value + '</div>' +
      '<div style="font-size:11px;color:#5F6368;text-transform:uppercase;letter-spacing:0.5px;margin-top:2px;">' +
        escapeHtml_(label) + '</div>' +
    '</div></td>';
}

function section_(title, items, emptyText, moneyFormat, highlight) {
  const color = highlight ? COLOR.dangerText : COLOR.primary;
  let html = '<h3 style="margin:22px 0 8px 0;font-size:15px;color:' + color + ';">' + title +
    ' <span style="display:inline-block;background:' + (highlight ? COLOR.dangerBg : COLOR.light) +
    ';color:' + color + ';border-radius:10px;padding:1px 8px;font-size:12px;">' + items.length + '</span></h3>';

  if (!items.length) {
    html += '<p style="margin:0;color:#777777;font-size:13px;">' + escapeHtml_(emptyText) + '</p>';
    return html;
  }

  html += '<table role="presentation" cellpadding="0" cellspacing="0" width="100%" ' +
    'style="border-collapse:collapse;font-size:13px;">' +
    '<tr style="background:' + COLOR.light + ';color:#1F3864;text-align:left;">' +
      '<th style="padding:8px 10px;border:1px solid #D9E1F2;">Lead</th>' +
      '<th style="padding:8px 10px;border:1px solid #D9E1F2;">Status</th>' +
      '<th style="padding:8px 10px;border:1px solid #D9E1F2;">Follow-up</th>' +
      '<th style="padding:8px 10px;border:1px solid #D9E1F2;text-align:right;">Deal value</th>' +
    '</tr>';

  items.forEach(function (l) {
    const followUp = l.followUp ? Utilities.formatDate(l.followUp, Session.getScriptTimeZone(), 'd MMM') : '—';
    html += '<tr>' +
      '<td style="padding:8px 10px;border:1px solid #D9E1F2;vertical-align:top;">' +
        '<b>' + escapeHtml_(l.name) + '</b>' +
        (l.company ? '<br><span style="color:#777777;">' + escapeHtml_(l.company) + '</span>' : '') +
        (l.email ? '<br><span style="color:#777777;">' + escapeHtml_(l.email) + '</span>' : '') +
      '</td>' +
      '<td style="padding:8px 10px;border:1px solid #D9E1F2;vertical-align:top;">' + escapeHtml_(l.status) + '</td>' +
      '<td style="padding:8px 10px;border:1px solid #D9E1F2;vertical-align:top;' +
        (highlight ? 'color:' + COLOR.dangerText + ';font-weight:bold;' : '') + '">' + followUp +
        (l.owner ? '<br><span style="color:#777777;">Owner: ' + escapeHtml_(l.owner) + '</span>' : '') +
      '</td>' +
      '<td style="padding:8px 10px;border:1px solid #D9E1F2;vertical-align:top;text-align:right;white-space:nowrap;">' +
        escapeHtml_(moneyFormat.replace(/^"|"#.*$/g, '') + ' ' + formatNumber_(l.dealValue)) +
      '</td>' +
    '</tr>';
  });
  html += '</table>';
  return html;
}

// ---------------------------------------------------------------------------
// 5. Trigger management
// ---------------------------------------------------------------------------
function installDailyTrigger() {
  const settings = getSettings_();
  let hour = Number(settings.DIGEST_HOUR);
  if (!(hour >= 0 && hour <= 23)) hour = 8;
  removeTriggers();
  ScriptApp.newTrigger('sendDailyDigest')
    .timeBased()
    .atHour(hour)
    .everyDays(1)
    .create();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Daily digest trigger installed for ~' + (hour < 10 ? '0' + hour : hour) + ':00 (script timezone).',
    'CRM Automation', 6
  );
}

function removeTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  triggers.forEach(function (t) {
    if (t.getHandlerFunction() === 'sendDailyDigest') {
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });
  return removed;
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------
function getSettings_() {
  const result = { OWNER_EMAIL: '', DIGEST_HOUR: 8, CURRENCY: 'USD', COMPANY_NAME: 'My Studio' };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SETTINGS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return result;
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  values.forEach(function (row) {
    const key = String(row[0] || '').trim();
    if (key) result[key] = row[1];
  });
  return result;
}

function readLeads_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LEADS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length).getValues();
  const leads = [];
  values.forEach(function (row, i) {
    const name = String(row[COL.NAME - 1] || '').trim();
    if (!name) return;
    leads.push({
      rowNumber: i + 2,
      id: row[COL.ID - 1],
      dateAdded: asDate_(row[COL.DATE_ADDED - 1]),
      name: name,
      company: String(row[COL.COMPANY - 1] || '').trim(),
      email: String(row[COL.EMAIL - 1] || '').trim(),
      phone: String(row[COL.PHONE - 1] || '').trim(),
      source: String(row[COL.SOURCE - 1] || '').trim(),
      status: String(row[COL.STATUS - 1] || 'New').trim(),
      dealValue: Number(row[COL.DEAL_VALUE - 1]) || 0,
      owner: String(row[COL.OWNER - 1] || '').trim(),
      followUp: asDate_(row[COL.FOLLOW_UP - 1]),
      notes: String(row[COL.NOTES - 1] || '')
    });
  });
  return leads;
}

function logEvent_(event, details) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(LOG_SHEET);
  if (!sheet) sheet = ss.insertSheet(LOG_SHEET);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 3).setValues([['Timestamp', 'Event', 'Details']]);
    styleTitleRow_(sheet, 1, 3);
  }
  sheet.appendRow([new Date(), event, details]);
}

function styleTitleRow_(sheet, row, cols) {
  sheet.getRange(row, 1, 1, cols)
    .setBackground(COLOR.primary)
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('left');
}

function styleTableHeader_(range) {
  range.setBackground(COLOR.accent).setFontColor('#FFFFFF').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
}

function asDate_(value) {
  if (!value) return null;
  if (Object.prototype.toString.call(value) === '[object Date]') {
    return isNaN(value.getTime()) ? null : value;
  }
  const parsed = new Date(value);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function startOfDay_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function addDays_(d, days) {
  const copy = new Date(d.getTime());
  copy.setDate(copy.getDate() + days);
  return copy;
}

function dateOffset_(days) {
  return addDays_(startOfDay_(new Date()), days);
}

function moneyFormat_(currency) {
  const symbols = { USD: '$', EUR: '€', GBP: '£', UAH: '₴', RUB: '₽', PLN: 'zł', CAD: 'C$', AUD: 'A$' };
  const symbol = symbols[String(currency || 'USD').toUpperCase()] || String(currency || 'USD');
  return '"' + symbol + '"#,##0';
}

function formatNumber_(value) {
  const n = Number(value) || 0;
  const decimals = Math.abs(n % 1) > 0.0001 ? 2 : 0;
  const parts = n.toFixed(decimals).split('.');
  parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return parts.join('.');
}

function escapeHtml_(value) {
  return String(value === null || value === undefined ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function safeActiveEmail_() {
  try {
    return Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '';
  } catch (err) {
    return '';
  }
}
