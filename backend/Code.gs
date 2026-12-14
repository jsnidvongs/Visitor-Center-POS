// Choeng Doi Till backend. Lives in a Google Sheet (Extensions > Apps Script).
// Do not put the passcode, webhook or inbox address in this file. Set them in Project Settings > Script Properties:
//   PASSCODE        staff passcode typed into the till (required)
//   (transfer photos are saved to a Drive folder called Choeng Doi Till slips, created on first use)
//   PUMBLE_WEBHOOK  Pumble incoming webhook URL for the accounting channel (every sale is posted there; Peak reads from it)
//   REVIEW_URL      (optional) overrides the built-in Google review link in the receipt email
//   MAPS_URL        (optional) Google Maps link shown in the receipt email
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
      MailApp.sendEmail({ to: email, name: 'Choeng Doi Distillery', subject: 'Your receipt from Choeng Doi Distillery (' + s.no + ')', htmlBody: html(s), inlineImages: logos() });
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

// Customer receipt email. Black and white, table layout and inline styles only, so it holds up in Gmail, Apple Mail and Outlook.
// Optional Script Properties: REVIEW_URL (Google review link) and MAPS_URL (Google Maps link). Without them the review button opens our Google review box and the other button opens our Google Maps page.
// The logo (drop mark and wordmark) travels inside the email as inline images, so nothing needs to be hosted.
const LOGO_MARK = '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';
const LOGO_WORD = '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';
function logos() {
  return {
    mark: Utilities.newBlob(Utilities.base64Decode(LOGO_MARK), 'image/png', 'choengdoi-mark.png'),
    wordmark: Utilities.newBlob(Utilities.base64Decode(LOGO_WORD), 'image/png', 'choengdoi-wordmark.png')
  };
}

function html(s) {
  const P = PropertiesService.getScriptProperties();
  const fallback = 'https://maps.app.goo.gl/VEvSqZ7bzp5NLMus7';
  const mapsUrl = P.getProperty('MAPS_URL') || fallback;
  const reviewUrl = P.getProperty('REVIEW_URL') || 'https://g.page/r/CTb7HCB80piVEBM/review';
  const F = "font-family:'Glacial Indifference',Helvetica,Arial,sans-serif;";
  const micro = F + 'font-size:11px;letter-spacing:2px;text-transform:uppercase;';
  const row = (a, b) => '<tr><td style="' + F + 'font-size:15px;line-height:22px;padding:9px 0;border-bottom:1px solid #dddddd;color:#000000">' + a + '</td><td align="right" style="' + F + 'font-size:15px;line-height:22px;padding:9px 0 9px 16px;border-bottom:1px solid #dddddd;color:#000000;white-space:nowrap">' + b + '</td></tr>';
  const btn = (url, label, solid) => '<a href="' + esc(url) + '" style="' + micro + 'display:block;text-align:center;text-decoration:none;padding:15px 12px;' + (solid ? 'background:#000000;color:#ffffff;border:1px solid #000000;' : 'background:#ffffff;color:#000000;border:1px solid #000000;') + '">' + label + '</a>';
  const when = Utilities.formatDate(new Date(s.time), 'Asia/Bangkok', 'd MMMM yyyy, HH:mm');
  const lines = s.lines.map(l => row(esc(l.qty + ' × ' + l.name + (l.note ? ' (' + l.note + ')' : '')), l.free ? 'Free' : baht(l.net == null ? l.price * l.qty : l.net))).join('');
  return '<!DOCTYPE html><html><body style="margin:0;padding:0;background:#f2f2f2">' +
    '<div style="display:none;max-height:0;overflow:hidden;opacity:0">Your receipt from Choeng Doi Distillery, ' + esc(s.no) + '. Thank you for visiting.</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#f2f2f2" style="background:#f2f2f2"><tr><td align="center" style="padding:24px 12px">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#ffffff" style="max-width:560px;background:#ffffff">' +
    // logo
    '<tr><td align="center" style="padding:40px 24px 28px;border-bottom:1px solid #000000">' +
      '<img src="cid:mark" width="46" alt="Choeng Doi" style="display:block;margin:0 auto 18px;width:46px;height:auto;border:0">' +
      '<img src="cid:wordmark" width="280" alt="Choeng Doi Distillery" style="display:block;margin:0 auto;width:280px;max-width:100%;height:auto;border:0"></td></tr>' +
    // thanks
    '<tr><td style="padding:36px 32px 8px">' +
      '<div style="' + F + 'font-size:24px;line-height:30px;color:#000000">Thank you for visiting.</div>' +
      '<p style="' + F + 'font-size:15px;line-height:24px;color:#333333;margin:12px 0 0">Every bottle starts with rice and sugarcane from farmers near the distillery. By visiting, you support local agriculture, Northern Thai traditions and transparent craft distilling. We hope to see you again.</p></td></tr>' +
    // receipt
    '<tr><td style="padding:28px 32px 8px">' +
      '<div style="' + micro + 'color:#666666">Receipt ' + esc(s.no) + '</div>' +
      '<div style="' + F + 'font-size:14px;color:#666666;padding:4px 0 12px">' + when + '</div>' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-top:1px solid #000000">' + lines +
      row('Subtotal', baht(s.sub)) + (s.discount ? row(esc(s.label || 'Discount'), '&minus;' + baht(s.discount)) : '') +
      '<tr><td style="' + F + 'font-size:18px;line-height:26px;padding:14px 0 6px;color:#000000"><b>Total</b></td><td align="right" style="' + F + 'font-size:18px;line-height:26px;padding:14px 0 6px;color:#000000"><b>' + baht(s.total) + '</b></td></tr>' +
      '<tr><td style="' + F + 'font-size:13px;color:#666666;padding:2px 0">VAT 7% included</td><td align="right" style="' + F + 'font-size:13px;color:#666666;padding:2px 0">' + baht(s.vat) + '</td></tr>' +
      '<tr><td style="' + F + 'font-size:13px;color:#666666;padding:2px 0">Paid by</td><td align="right" style="' + F + 'font-size:13px;color:#666666;padding:2px 0">' + esc(s.method) + '</td></tr></table></td></tr>' +
    // review
    '<tr><td style="padding:32px 32px 8px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #000000"><tr><td style="padding:26px 24px" align="center">' +
      '<div style="' + F + 'font-size:20px;line-height:26px;color:#000000">How was your visit?</div>' +
      '<p style="' + F + 'font-size:14px;line-height:22px;color:#333333;margin:8px 0 18px">If you enjoyed it, a short Google review helps other travellers find us, and tells our team their work mattered.</p>' +
      btn(reviewUrl, 'Leave a Google review', true) +
      '<div style="height:10px;line-height:10px;font-size:0">&nbsp;</div>' + btn(mapsUrl, 'Find us on Google Maps', false) +
    '</td></tr></table></td></tr>' +
    // footer
    '<tr><td style="padding:28px 32px 36px" align="center">' +
      '<div style="' + F + 'font-size:13px;line-height:20px;color:#666666">Choeng Doi Distillery<br>99 Moo 9, Wang Jom, Chiang Dao District, Chiang Mai 50170</div>' +
      '<div style="' + F + 'font-size:12px;line-height:18px;color:#666666;padding-top:14px">Please enjoy responsibly. The legal drinking age in Thailand is 20.</div></td></tr>' +
    '</table></td></tr></table></body></html>';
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
