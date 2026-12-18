/**
 * Offline smoke test for Code.gs (runs in Node.js, no Google account needed).
 *
 *   node test_digest.js
 *
 * It stubs the few Apps Script globals used by pure functions (date/number/HTML helpers
 * and the digest HTML builder) and checks the generated email markup.
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const sandbox = {
  console,
  Utilities: {
    formatDate: function (date, tz, format) {
      const iso = date.toISOString();
      if (format === 'd MMM') {
        const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        const d = new Date(date);
        return d.getUTCDate() + ' ' + months[d.getUTCMonth()];
      }
      return iso.slice(0, 10);
    }
  },
  Session: { getScriptTimeZone: function () { return 'UTC'; } }
};
vm.createContext(sandbox);
const code = fs.readFileSync(path.join(__dirname, 'Code.gs'), 'utf8');
vm.runInContext(code, sandbox, { filename: 'Code.gs' });

let passed = 0;
function test(name, fn) {
  try {
    fn();
    console.log('  ok  - ' + name);
    passed++;
  } catch (err) {
    console.error('  FAIL - ' + name + '\n       ' + err.message);
    process.exitCode = 1;
  }
}

test('formatNumber_ adds thousands separators and decimals', function () {
  assert.strictEqual(sandbox.formatNumber_(1234567), '1,234,567');
  assert.strictEqual(sandbox.formatNumber_(1234.5), '1,234.50');
  assert.strictEqual(sandbox.formatNumber_(0), '0');
  assert.strictEqual(sandbox.formatNumber_('bad'), '0');
});

test('escapeHtml_ escapes dangerous characters', function () {
  assert.strictEqual(sandbox.escapeHtml_('<b>"A & B"</b>'), '&lt;b&gt;&quot;A &amp; B&quot;&lt;/b&gt;');
  assert.strictEqual(sandbox.escapeHtml_(null), '');
});

test('moneyFormat_ supports currencies', function () {
  assert.strictEqual(sandbox.moneyFormat_('USD'), '"$"#,##0');
  assert.strictEqual(sandbox.moneyFormat_('EUR'), '"€"#,##0');
  assert.strictEqual(sandbox.moneyFormat_('UAH'), '"₴"#,##0');
  assert.strictEqual(sandbox.moneyFormat_('XYZ'), '"XYZ"#,##0');
});

test('asDate_ handles Date, ISO strings and junk', function () {
  const d = new Date(2026, 0, 15);
  assert.strictEqual(sandbox.asDate_(d).getTime(), d.getTime());
  assert.strictEqual(Object.prototype.toString.call(sandbox.asDate_('2026-01-15')), '[object Date]');
  assert.strictEqual(sandbox.asDate_(''), null);
  assert.strictEqual(sandbox.asDate_('not a date'), null);
  assert.strictEqual(sandbox.asDate_(null), null);
});

test('date helpers do calendar-day math', function () {
  const base = new Date(2026, 11, 18, 15, 30);
  const start = sandbox.startOfDay_(base);
  assert.strictEqual(start.getHours(), 0);
  assert.strictEqual(sandbox.addDays_(start, 3).getDate(), 21);
  assert.strictEqual(sandbox.dateOffset_(0).getHours(), 0);
});

test('buildDigestHtml_ renders sections, leads and escaped HTML', function () {
  const settings = { CURRENCY: 'USD', COMPANY_NAME: 'Studio <X>' };
  const now = new Date();
  const lead = function (over) {
    return Object.assign({
      name: 'Olivia Bennett', company: 'Northwind', email: 'olivia@example.com', status: 'Contacted',
      dealValue: 1800, owner: 'Sam', followUp: now, notes: ''
    }, over);
  };
  const html = sandbox.buildDigestHtml_({
    settings: settings,
    leads: [lead(), lead({ name: 'Tom <script>alert(1)</script>', status: 'New' })],
    newLeads: [lead({ name: 'Tom <script>alert(1)</script>' }), lead({ name: '<img src=x>' })],
    overdue: [lead({ name: 'Tom Fischer', status: 'Proposal Sent', followUp: new Date(now.getTime() - 86400000 * 3) })],
    dueToday: [lead({ name: 'Sofia Martinez' })],
    upcoming: [lead({ name: 'Aisha Khan' })],
    pipelineValue: 6250
  });

  assert.ok(html.includes('Studio &lt;X&gt;'), 'company name should be escaped');
  assert.ok(html.includes('Tom Fischer'));
  assert.ok(html.includes('Overdue follow-ups'));
  assert.ok(html.includes('Due today'));
  assert.ok(html.includes('New leads (last 24h)'));
  assert.ok(html.includes('Coming up in the next 7 days'));
  assert.ok(html.includes('$ 1,800'), 'deal value should use currency symbol');
  assert.ok(html.includes('6,250'), 'pipeline value should be formatted');
  assert.ok(!html.includes('<script>alert(1)</script>'), 'raw script tag must never appear');
  assert.ok(html.includes('&lt;script&gt;alert(1)&lt;/script&gt;'));
  assert.ok(!html.includes('<img src=x>'));
});

test('buildDigestHtml_ shows friendly empty states', function () {
  const html = sandbox.buildDigestHtml_({
    settings: { CURRENCY: 'EUR', COMPANY_NAME: 'Studio' },
    leads: [], newLeads: [], overdue: [], dueToday: [], upcoming: [], pipelineValue: 0
  });
  assert.ok(html.includes('Nothing is overdue'));
  assert.ok(html.includes('No follow-ups scheduled for today'));
  assert.ok(html.includes('No new leads in the last 24 hours'));
  assert.ok(!html.includes('Coming up in the next 7 days'));
});

console.log('\n' + passed + ' checks passed.');
