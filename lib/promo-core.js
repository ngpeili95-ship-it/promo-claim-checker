/* Promo core logic: matches a promotion customer list against a sales/POS export.
   Works in the browser (window.PromoCore) and in Node (module.exports). Needs SheetJS (XLSX). */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory;
  else root.PromoCore = factory(root.XLSX);
})(typeof self !== 'undefined' ? self : this, function (XLSX) {
  'use strict';

  // ---------- Header detection ----------
  var PATTERNS = {
    name: /(customer|client|patient|member|pelanggan|contact)?\s*name|nama|^customer$|^client$|^patient$/i,
    phone: /phone|mobile|h\/?p|handphone|tel|contact\s*(no|num)|whatsapp|telefon|^contact$/i,
    date: /date|tarikh|time|day|created/i,
    receipt: /receipt|invoice|bill|order|txn|transaction|resit|ref/i,
    detail: /promo|code|voucher|coupon|item|product|description|remark|campaign/i
  };

  function guessColumn(headers, key, exclude) {
    exclude = exclude || [];
    for (var i = 0; i < headers.length; i++) {
      if (exclude.indexOf(i) >= 0) continue;
      var h = String(headers[i] || '').trim();
      if (!h) continue;
      if (key === 'name' && PATTERNS.phone.test(h) && !/name|nama/i.test(h)) continue;
      if (PATTERNS[key].test(h)) return i;
    }
    return -1;
  }

  // Read the first sheet, find the header row (first of the top 15 rows that has a phone-like header).
  function readTable(wb) {
    var ws = wb.Sheets[wb.SheetNames[0]];
    var rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
    var headerIdx = 0;
    for (var r = 0; r < Math.min(rows.length, 15); r++) {
      if (rows[r].some(function (c) { return PATTERNS.phone.test(String(c)); })) { headerIdx = r; break; }
    }
    var headers = (rows[headerIdx] || []).map(function (h) { return String(h).trim(); });
    var body = [];
    for (var j = headerIdx + 1; j < rows.length; j++) {
      body.push({ excelRow: j + 1, cells: rows[j] });
    }
    return { sheetName: wb.SheetNames[0], headers: headers, rows: body };
  }

  function guessCustomerMap(t) {
    var phone = guessColumn(t.headers, 'phone');
    return { name: guessColumn(t.headers, 'name', [phone]), phone: phone };
  }
  function guessSalesMap(t) {
    var phone = guessColumn(t.headers, 'phone');
    var date = guessColumn(t.headers, 'date', [phone]);
    var receipt = guessColumn(t.headers, 'receipt', [phone, date]);
    var detail = guessColumn(t.headers, 'detail', [phone, date, receipt]);
    return { phone: phone, date: date, receipt: receipt, detail: detail };
  }

  // ---------- Phone cleaning (Malaysia) ----------
  // Returns { list: [cleaned numbers], problem: '' | reason }
  function cleanPhones(value) {
    if (value === null || value === undefined || String(value).trim() === '') return { list: [], problem: 'Phone missing' };
    var s = typeof value === 'number' ? String(Math.round(value)) : String(value);
    if (/e\+/i.test(s)) return { list: [], problem: 'Phone damaged by Excel (shown as ' + s + ')' };
    var parts = s.split(/[\/,;&|]|\bor\b|\n/i);
    var out = [], bad = [];
    parts.forEach(function (p) {
      var d = p.replace(/\D/g, '');
      if (!d) return;
      if (d.indexOf('0060') === 0) d = d.slice(3);
      else if (d.indexOf('60') === 0 && d.length >= 10) d = d.slice(1);
      else if (d.charAt(0) !== '0' && d.length >= 8 && d.length <= 10) d = '0' + d; // leading zero dropped by Excel
      if (/^0\d{8,10}$/.test(d)) { if (out.indexOf(d) < 0) out.push(d); }
      else bad.push(p.trim());
    });
    if (out.length) return { list: out, problem: '' };
    return { list: [], problem: 'Phone not valid (' + s.trim() + ')' };
  }

  // ---------- Date reading ----------
  // Returns integer yyyymmdd or null. Text dates are read as DD/MM/YYYY (Malaysia).
  var MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12 };
  function ymd(y, m, d) {
    if (y < 100) y += 2000;
    if (m < 1 || m > 12 || d < 1 || d > 31) return null;
    var dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCMonth() !== m - 1) return null;
    return y * 10000 + m * 100 + d;
  }
  function readDate(v) {
    if (v === null || v === undefined || v === '') return null;
    if (v instanceof Date) return ymd(v.getFullYear(), v.getMonth() + 1, v.getDate());
    if (typeof v === 'number') {
      if (v >= 19000101 && v <= 29991231) return ymd(Math.floor(v / 10000), Math.floor(v / 100) % 100, v % 100);
      if (v > 20000 && v < 80000) { // Excel serial date
        var dt = new Date(Math.round((Math.floor(v) - 25569) * 86400000));
        return ymd(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
      }
      return null;
    }
    var s = String(v).trim(), m;
    if ((m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/))) return ymd(+m[1], +m[2], +m[3]);
    if ((m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})/))) return ymd(+m[3], +m[2], +m[1]);
    if ((m = s.match(/^(\d{1,2})[\s-]+([a-z]{3,9})[\s,-]+(\d{2,4})/i)) && MONTHS[m[2].slice(0, 3).toLowerCase()])
      return ymd(+m[3], MONTHS[m[2].slice(0, 3).toLowerCase()], +m[1]);
    return null;
  }
  function fmtDate(n) { if (!n) return ''; var s = String(n); return s.slice(6, 8) + '/' + s.slice(4, 6) + '/' + s.slice(0, 4); }
  function toSerial(n) { return Math.round(Date.UTC(Math.floor(n / 10000), Math.floor(n / 100) % 100 - 1, n % 100) / 86400000) + 25569; }
  function isoToInt(iso) { var m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? +m[1] * 10000 + +m[2] * 100 + +m[3] : null; }

  function isBlankRow(cells) { return !cells || cells.every(function (c) { return String(c).trim() === ''; }); }
  function cellText(v) { return v === null || v === undefined ? '' : (typeof v === 'number' ? String(v) : String(v).trim()); }

  // ---------- Main matching ----------
  // settings: { promoName, startIso, endIso, ruleColumn (index or -1), ruleText }
  function run(custTable, custMap, salesTable, salesMap, settings) {
    var start = isoToInt(settings.startIso), end = isoToInt(settings.endIso);
    var issues = [];
    var ruleText = String(settings.ruleText || '').trim().toLowerCase();
    var ruleCol = ruleText && settings.ruleColumn >= 0 ? settings.ruleColumn : -1;

    // 1. Qualifying claims from sales export, keyed by cleaned phone
    var claims = {}; // phone -> [{date, receipt, excelRow}]
    var badDatePhones = {}; // phone -> sales rows whose date could not be read
    var stats = { salesRows: 0, inPeriod: 0, qualifying: 0, noPhone: 0, badDate: 0, outOfPeriod: 0, ruleSkipped: 0 };
    salesTable.rows.forEach(function (r) {
      if (isBlankRow(r.cells)) return;
      stats.salesRows++;
      var d = readDate(r.cells[salesMap.date]);
      if (d === null) {
        stats.badDate++;
        cleanPhones(r.cells[salesMap.phone]).list.forEach(function (p) { (badDatePhones[p] = badDatePhones[p] || []).push(r.excelRow); });
        issues.push(['Sales export', r.excelRow, 'Date unreadable (' + cellText(r.cells[salesMap.date]) + ') - row not counted', cellText(r.cells[salesMap.phone])]);
        return;
      }
      if (d < start || d > end) { stats.outOfPeriod++; return; }
      stats.inPeriod++;
      if (ruleCol >= 0 && cellText(r.cells[ruleCol]).toLowerCase().indexOf(ruleText) < 0) { stats.ruleSkipped++; return; }
      var ph = cleanPhones(r.cells[salesMap.phone]);
      if (!ph.list.length) {
        stats.noPhone++;
        if (ph.problem !== 'Phone missing') issues.push(['Sales export', r.excelRow, ph.problem + ' - cannot match to a customer', '']);
        return;
      }
      stats.qualifying++;
      var receipt = salesMap.receipt >= 0 ? cellText(r.cells[salesMap.receipt]) : '';
      ph.list.forEach(function (p) {
        (claims[p] = claims[p] || []).push({ date: d, receipt: receipt, excelRow: r.excelRow });
      });
    });

    // 2. Customer list
    var customers = [], seenPhone = {}, matchedPhones = {};
    custTable.rows.forEach(function (r) {
      if (isBlankRow(r.cells)) return;
      var name = custMap.name >= 0 ? cellText(r.cells[custMap.name]) : '';
      var rawPhone = r.cells[custMap.phone];
      var ph = cleanPhones(rawPhone);
      var c = { excelRow: r.excelRow, name: name, phoneShown: cellText(rawPhone), status: 'No', firstDate: null, visits: 0, receipts: '', note: '' };
      var notes = [];
      if (!name) { notes.push('Name missing'); issues.push(['Customer list', r.excelRow, 'Name missing - kept in report', cellText(rawPhone)]); }
      if (!ph.list.length) {
        c.status = 'Check';
        notes.push(ph.problem + ' - cannot check');
        issues.push(['Customer list', r.excelRow, ph.problem + ' - marked Check', name]);
      } else {
        ph.list.forEach(function (p) {
          if (seenPhone[p]) {
            notes.push('Same phone as list row ' + seenPhone[p]);
            issues.push(['Customer list', r.excelRow, 'Same phone as row ' + seenPhone[p] + ' - kept both, please confirm', name]);
          } else seenPhone[p] = r.excelRow;
        });
        var hits = [];
        ph.list.forEach(function (p) { if (claims[p]) { hits = hits.concat(claims[p]); matchedPhones[p] = true; } });
        if (hits.length) {
          hits.sort(function (a, b) { return a.date - b.date; });
          c.status = 'Yes';
          c.firstDate = hits[0].date;
          var uniq = {};
          hits.forEach(function (h) { uniq[h.receipt || ('row' + h.excelRow)] = h; });
          c.visits = Object.keys(uniq).length;
          c.receipts = hits.map(function (h) { return h.receipt; }).filter(function (x, i, a) { return x && a.indexOf(x) === i; }).join(', ');
        } else {
          var bad = [];
          ph.list.forEach(function (p) { if (badDatePhones[p]) bad = bad.concat(badDatePhones[p]); });
          if (bad.length) { c.status = 'Check'; notes.push('Has a sale with unreadable date (sales row ' + bad.join(', ') + ') - check manually'); }
        }
      }
      c.note = notes.join('; ');
      customers.push(c);
    });

    // 3. Buyers in period who were not on the list (walk-ins / new customers)
    var notOnList = [];
    Object.keys(claims).forEach(function (p) {
      if (matchedPhones[p]) return;
      var h = claims[p].slice().sort(function (a, b) { return a.date - b.date; });
      notOnList.push({ phone: p, firstDate: h[0].date, visits: h.length, receipts: h.map(function (x) { return x.receipt; }).filter(Boolean).join(', ') });
    });

    var summary = {
      sent: customers.length,
      claimed: customers.filter(function (c) { return c.status === 'Yes'; }).length,
      notClaimed: customers.filter(function (c) { return c.status === 'No'; }).length,
      check: customers.filter(function (c) { return c.status === 'Check'; }).length
    };
    summary.rate = (summary.claimed + summary.notClaimed) ? summary.claimed / (summary.claimed + summary.notClaimed) : 0;
    return { customers: customers, notOnList: notOnList, issues: issues, stats: stats, summary: summary, settings: settings, start: start, end: end };
  }

  // ---------- Excel output ----------
  function buildWorkbook(res, info) {
    var wb = XLSX.utils.book_new();
    var n = res.customers.length, last = n + 1;
    var dateCell = function (d) { return d ? { t: 'n', v: toSerial(d), z: 'dd/mm/yyyy' } : { t: 's', v: '' }; };
    var statusLabel = { Yes: 'Yes', No: 'No', Check: 'Check' };

    // Sheet 1: Summary (formulas reconcile to the Customers sheet)
    var S = [
      ['Promo - Promotion Claim Report'],
      ['Promotion', res.settings.promoName || '(no name)'],
      ['Promotion period', fmtDate(res.start) + ' to ' + fmtDate(res.end)],
      ['Report created', info.createdText],
      ['Customer list file', info.customerFile],
      ['Sales export file', info.salesFile],
      ['Claim rule', info.ruleText],
      [],
      ['Measure', 'Count'],
      ['Customers who received the promotion', null],
      ['Claimed (Yes)', null],
      ['Not claimed (No)', null],
      ['Cannot check - see Note column (Check)', null],
      ['Claim rate (Yes / (Yes + No))', null],
      ['Totals reconcile?', null],
      [],
      ['Buyers in period not on the customer list', res.notOnList.length],
      ['Data issues to review', res.issues.length],
      ['Sales rows read / in period / counted as claims', res.stats.salesRows + ' / ' + res.stats.inPeriod + ' / ' + res.stats.qualifying]
    ];
    var ws1 = XLSX.utils.aoa_to_sheet(S);
    var rng = 'Customers!D2:D' + Math.max(last, 2);
    ws1['B10'] = { t: 'n', f: 'COUNTA(Customers!A2:A' + Math.max(last, 2) + ')', v: res.summary.sent };
    ws1['B11'] = { t: 'n', f: 'COUNTIF(' + rng + ',"Yes")', v: res.summary.claimed };
    ws1['B12'] = { t: 'n', f: 'COUNTIF(' + rng + ',"No")', v: res.summary.notClaimed };
    ws1['B13'] = { t: 'n', f: 'COUNTIF(' + rng + ',"Check")', v: res.summary.check };
    ws1['B14'] = { t: 'n', f: 'IF((B11+B12)=0,0,B11/(B11+B12))', v: res.summary.rate, z: '0.0%' };
    ws1['B15'] = { t: 's', f: 'IF(B11+B12+B13=B10,"OK","MISMATCH - check")', v: 'OK' };
    ws1['!cols'] = [{ wch: 48 }, { wch: 42 }];
    XLSX.utils.book_append_sheet(wb, ws1, 'Summary');

    // Sheet 2: Customers (one row per customer, original order and labels kept)
    var C = [['No.', 'Customer Name', 'Contact Number', 'Claimed Promotion', 'First Claim Date', 'Claim Visits', 'Receipt No.', 'Note', 'List Row']];
    res.customers.forEach(function (c, i) {
      C.push([i + 1, c.name, c.phoneShown, statusLabel[c.status], '', c.visits || (c.status === 'Yes' ? 1 : 0), c.receipts, c.note, c.excelRow]);
    });
    var ws2 = XLSX.utils.aoa_to_sheet(C);
    res.customers.forEach(function (c, i) {
      ws2['C' + (i + 2)] = { t: 's', v: c.phoneShown }; // keep as text so leading 0 is never lost
      ws2['E' + (i + 2)] = dateCell(c.firstDate);
    });
    ws2['!cols'] = [{ wch: 6 }, { wch: 30 }, { wch: 18 }, { wch: 18 }, { wch: 16 }, { wch: 12 }, { wch: 22 }, { wch: 44 }, { wch: 9 }];
    ws2['!autofilter'] = { ref: 'A1:I' + Math.max(last, 1) };
    XLSX.utils.book_append_sheet(wb, ws2, 'Customers');

    // Sheet 3: Buyers not on the list
    var B = [['Contact Number', 'First Purchase Date', 'Purchases in Period', 'Receipt No.']];
    res.notOnList.forEach(function (b) { B.push([b.phone, '', b.visits, b.receipts]); });
    var ws3 = XLSX.utils.aoa_to_sheet(B);
    res.notOnList.forEach(function (b, i) { ws3['A' + (i + 2)] = { t: 's', v: b.phone }; ws3['B' + (i + 2)] = dateCell(b.firstDate); });
    ws3['!cols'] = [{ wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 30 }];
    XLSX.utils.book_append_sheet(wb, ws3, 'Buyers Not On List');

    // Sheet 4: Data issues
    var I = [['File', 'Excel Row', 'Problem', 'Name / Phone']].concat(res.issues);
    var ws4 = XLSX.utils.aoa_to_sheet(I);
    ws4['!cols'] = [{ wch: 16 }, { wch: 10 }, { wch: 60 }, { wch: 28 }];
    XLSX.utils.book_append_sheet(wb, ws4, 'Data Issues');
    return wb;
  }

  function fileName(promoName, createdIso) {
    var safe = String(promoName || 'Promotion').replace(/[^A-Za-z0-9 _-]/g, '').trim().replace(/\s+/g, '_') || 'Promotion';
    var m = createdIso.match(/^(\d{4})-(\d{2})-(\d{2})/);
    return 'Promo_' + safe + '_Claim_Report_' + m[3] + '-' + m[2] + '-' + m[1] + '.xlsx';
  }

  return { readTable: readTable, guessCustomerMap: guessCustomerMap, guessSalesMap: guessSalesMap, cleanPhones: cleanPhones,
    readDate: readDate, fmtDate: fmtDate, run: run, buildWorkbook: buildWorkbook, fileName: fileName };
});
