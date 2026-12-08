// Choeng Doi Till backend. Lives in a Google Sheet (Extensions > Apps Script).
// Do not put the passcode, webhook or inbox address in this file. Set them in Project Settings > Script Properties:
//   PASSCODE        staff passcode typed into the till (required)
//   (transfer photos are saved to a Drive folder called Choeng Doi Till slips, created on first use)
//   PUMBLE_WEBHOOK  Pumble incoming webhook URL for the accounting channel (every sale is posted there; Peak reads from it)
function setup() {
  const ss = SpreadsheetApp.getActive();
  const make = (name, head) => { const s = ss.getSheetByName(name) || ss.insertSheet(name); if (!s.getLastRow()) s.appendRow(head); };
  make('Products', ['id', 'category', 'name', 'price', 'photo (still, tank, rice or https link)', 'unconfirmed (1/blank)']);
  make('Open bills', ['id', 'name', 'saved by', 'updated', 'locked by', 'locked device', 'locked at', 'bill (JSON)']);
  make('Sales', ['receipt', 'time', 'staff', 'items', 'subtotal', 'discount', 'discount type', 'total', 'VAT incl.', 'payment', 'email', 'emailed at', 'customer', 'sent to Pumble', 'details (JSON)', 'transfer slip']);
}

// Opening the web app address in a browser just shows this, so you can tell it is live.
function doGet() { return ContentService.createTextOutput('Choeng Doi Till is running.'); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const req = JSON.parse(e.postData.contents);
    const pass = PropertiesService.getScriptProperties().getProperty('PASSCODE');
    if (!pass || req.key !== pass) throw new Error('Wrong passcode');
    const ss = SpreadsheetApp.getActive();
    if (/^(bills|savebill|lockbill|delbill)$/.test(req.action)) return out(billAction(req, ss));
    if (req.action === 'products') {
      const rows = ss.getSheetByName('Products').getDataRange().getValues().slice(1);
      return out({ ok: true, products: rows.filter(r => r[0] && r[2]).map(r => ({ id: String(r[0]), cat: String(r[1]), name: String(r[2]), price: Number(r[3]), art: String(r[4]), check: !!r[5] })) });
    }
    if (req.action !== 'sale') throw new Error('Unknown action');
    lock.waitLock(20000);
    const s = req.sale, sheet = ss.getSheetByName('Sales');
    if (!/^CD-[0-9]{6}-[0-9]{6}-[A-Z0-9]{1,2}$/.test(s.no)) throw new Error('Bad receipt number');
    const found = sheet.getRange('A:A').createTextFinder(s.no).matchEntireCell(true).findNext();
    let row = found ? found.getRow() : 0;
    if (!row) {
      sheet.appendRow([s.no, new Date(s.time), safe(s.staff), safe(s.lines.map(l => l.qty + ' x ' + l.name + (l.free ? ' (free)' : l.note ? ' (' + l.note + ')' : '')).join(', ')), s.sub, s.discount, safe(s.label), s.total, s.vat, safe(s.method), '', '', safe(s.customer), '', JSON.stringify(detail(s))]);
      row = sheet.getLastRow();
    }
    if (req.photo && !sheet.getRange(row, 16).getValue()) {
      if (!/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(req.photo) || req.photo.length > 4000000) throw new Error('Bad transfer photo');
      const it = DriveApp.getFoldersByName('Choeng Doi Till slips'), folder = it.hasNext() ? it.next() : DriveApp.createFolder('Choeng Doi Till slips');
      const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(req.photo.split(',')[1]), 'image/jpeg', s.no + '.jpg'));
      sheet.getRange(row, 16).setValue(file.getUrl());
    }
    if (!sheet.getRange(row, 14).getValue()) postSale(sheet, row, detail(s, sheet.getRange(row, 16).getValue()));
    const email = String(req.email || '').trim();
    if (email) {
      if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(email)) throw new Error('Bad email address');
      MailApp.sendEmail({ to: email, name: 'Choeng Doi Distillery', subject: 'Your receipt from Choeng Doi Distillery (' + s.no + ')', htmlBody: html(s) });
      sheet.getRange(row, 11, 1, 2).setValues([[safe(email), new Date()]]);
    }
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const safe = v => String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&");
const esc = v => String(v).replace(/[&<>"']/g, c => '&#' + c.charCodeAt(0) + ';');
const baht = n => 'THB ' + Number(n).toLocaleString('en-US');

function html(s) {
  const line = (a, b) => '<tr><td style="padding:4px 0">' + a + '</td><td align="right">' + b + '</td></tr>';
  return '<div style="font-family:\'Glacial Indifference\',Arial,sans-serif;color:#000;max-width:420px"><h2 style="background:#22351C;color:#fff;font-weight:400;padding:20px">Choeng Doi Distillery</h2><p>Thank you for visiting, and for supporting local farmers and transparent craft distilling.</p>' +
    '<p style="color:#000">Receipt ' + esc(s.no) + '<br>' + Utilities.formatDate(new Date(s.time), 'Asia/Bangkok', 'd MMM yyyy, HH:mm') + '</p><table width="100%" style="border-collapse:collapse">' +
    s.lines.map(l => line(esc(l.qty + ' x ' + l.name + (l.note ? ' (' + l.note + ')' : '')), l.free ? 'Free' : baht(l.net == null ? l.price * l.qty : l.net))).join('') +
    line('Subtotal', baht(s.sub)) + (s.discount ? line(esc(s.label), '-' + baht(s.discount)) : '') +
    line('<b>Total</b>', '<b>' + baht(s.total) + '</b>') + line('VAT 7% included', baht(s.vat)) + line('Paid by', esc(s.method)) + '</table><p style="font-size:12px">The legal drinking age in Thailand is 20.</p></div>';
}

// What goes to Pumble and to the details column. No customer email is included.
function detail(s, slipUrl) {
  return {
    receipt: s.no, time: Utilities.formatDate(new Date(s.time), 'Asia/Bangkok', "yyyy-MM-dd'T'HH:mm:ssXXX"), staff: s.staff || '', table: s.customer || '',
    payment: s.method, subtotal: s.sub, discount: s.discount, discountType: s.label || '', total: s.total, vatIncluded: s.vat, currency: 'THB', transferSlip: slipUrl || (s.slip === 'none' ? 'none taken' : ''), vatMode: 'prices include 7% VAT',
    lines: s.lines.map(l => ({ qty: l.qty, name: l.name, unitPrice: l.price, free: !!l.free, note: l.note || '', lineTotal: l.free ? 0 : (l.net == null ? l.price * l.qty : l.net) }))
  };
}

// Posts one sale to the Pumble accounting channel and marks the row. If Pumble is down the cell stays empty; run resendUnsent to retry.
function postSale(sheet, row, d) {
  const hook = PropertiesService.getScriptProperties().getProperty('PUMBLE_WEBHOOK');
  if (!hook) return;
  const text = 'Visitor centre sale ' + d.receipt + '\n' + d.time + ' | ' + d.payment + (d.staff ? ' | served by ' + d.staff : '') + (d.table ? ' | ' + d.table : '') + '\n' +
    d.lines.map(l => l.qty + ' x ' + l.name + (l.note ? ' (' + l.note + ')' : '') + (l.free ? ' FREE' : ' ' + baht(l.lineTotal))).join('\n') + '\n' +
    'Subtotal ' + baht(d.subtotal) + (d.discount ? ' | ' + d.discountType + ' -' + baht(d.discount) : '') + ' | TOTAL ' + baht(d.total) + ' | VAT 7% included ' + baht(d.vatIncluded) + (d.payment === 'QR transfer' ? '\nTransfer slip: ' + (d.transferSlip || 'none') : '') + '\n```\n' + JSON.stringify(d) + '\n```';
  try {
    const res = UrlFetchApp.fetch(hook, { method: 'post', contentType: 'application/json', payload: JSON.stringify({ text: text }), muteHttpExceptions: true });
    if (res.getResponseCode() < 300) sheet.getRange(row, 14).setValue(new Date());
  } catch (err) { /* the sale is already saved */ }
}

function resendUnsent() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Sales');
  sheet.getDataRange().getValues().forEach((r, i) => { if (i && r[0] && !r[13] && r[14]) { const d = JSON.parse(r[14]); if (r[15]) d.transferSlip = r[15]; postSale(sheet, i + 1, d); }; });
}

// Saved bills shared by every phone. A bill opened on one phone is locked for 10 minutes (renewed while it stays open).
const LOCK_MS = 10 * 60 * 1000;
function billAction(req, ss) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ss.getSheetByName('Open bills') || (() => { const n = ss.insertSheet('Open bills'); n.appendRow(['id', 'name', 'saved by', 'updated', 'locked by', 'locked device', 'locked at', 'bill (JSON)']); return n; })();
    const rows = sh.getDataRange().getValues(), now = Date.now(), dev = String(req.dev || '');
    const find = id => { for (let i = 1; i < rows.length; i++) if (String(rows[i][0]) === id) return i + 1; return 0; };
    const fresh = r => r[6] && now - Number(r[6]) < LOCK_MS;
    const busy = r => !!(fresh(r) && r[5] && String(r[5]) !== dev);
    if (req.action === 'bills') {
      const hold = String(req.hold || ''), list = [];
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        if (!r[0]) continue;
        if (hold && String(r[0]) === hold && String(r[5]) === dev) sh.getRange(i + 1, 7).setValue(now);
        let b; try { b = JSON.parse(r[7]); } catch (e) { continue; }
        list.push({ id: String(r[0]), name: String(r[1]), staff: String(r[2]), time: b.time, cart: b.cart, disc: b.disc, busy: busy(r), by: busy(r) ? String(r[4]) : '' });
      }
      return { ok: true, bills: list };
    }
    const id = String(req.action === 'savebill' ? (req.bill && req.bill.id) : req.id || '');
    if (!/^[A-Za-z0-9_-]{1,40}$/.test(id)) throw new Error('Bad bill id');
    const row = find(id);
    if (req.action === 'savebill') {
      const b = req.bill, json = JSON.stringify({ time: b.time, cart: b.cart, disc: b.disc });
      if (!b.cart || typeof b.cart !== 'object' || json.length > 40000) throw new Error('Bad bill');
      const vals = [id, safe(String(b.name || '').slice(0, 80)), safe(req.staff), new Date(), '', '', '', json];
      if (row) sh.getRange(row, 1, 1, 8).setValues([vals]); else sh.appendRow(vals);
      return { ok: true };
    }
    if (req.action === 'delbill') {
      if (row) sh.deleteRow(row);
      return { ok: true };
    }
    // lockbill
    if (!row) throw new Error('That bill is no longer open. It may have been paid or cleared.');
    const r = rows[row - 1];
    if (busy(r)) throw new Error('Being edited by ' + (r[4] || 'another phone') + '.');
    sh.getRange(row, 5, 1, 3).setValues([[safe(req.staff || 'another phone'), dev, now]]);
    const b = JSON.parse(r[7]);
    return { ok: true, bill: { id: id, name: String(r[1]), time: b.time, cart: b.cart, disc: b.disc } };
  } finally {
    lock.releaseLock();
  }
}
