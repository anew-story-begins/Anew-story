/**
 * Wedding guest list + website connection (free, runs on your Google account).
 *
 * Tab "Guests" (made automatically):
 *   Name | WhatsApp | Ladies | Gents | Children | Code | Invite link | Send invite |
 *   Answer | Answered on | Note
 * You fill: Name, WhatsApp (with country code, e.g. 254712345678), Ladies, Gents, Children.
 * Menu  Wedding > Make invite links  fills Code, Invite link and a "Send" link that opens
 * WhatsApp with a ready message to that guest.
 * When a guest answers on the website, Answer / Answered on (and Note) fill in by themselves.
 */
var SITE = 'https://anew-story-begins.github.io/Anew-story/';
// Wedding WhatsApp group (guests who turn on Updates & Reminders are invited to join it)
var GROUP = 'https://chat.whatsapp.com/NEW-GROUP-LINK';   // replace with your WhatsApp group link (optional)
var HEAD = ['Zafaf', 'Walima', 'Mehndi n Khato', 'Name', 'WhatsApp', 'Ladies', 'Gents', 'Children', 'Code', 'Invite link', 'Send invite', 'Answer', 'Answered on', 'Note', 'Coming: Ladies', 'Coming: Gents', 'Coming: Children', 'Coming: Total', 'Send reminder', 'Invite sent?', 'Reminder sent?', 'Wants updates', 'Wants reminder', 'Send update'];
var C = { zinv: 1, binv: 2, minv: 3, name: 4, phone: 5, ladies: 6, gents: 7, children: 8, code: 9, link: 10, send: 11, answer: 12, at: 13, note: 14, cl: 15, cg: 16, cc: 17, ct: 18, rem: 19, isent: 20, rsent: 21, wup: 22, wrem: 23, upd: 24 };
// Walima (internally 'barne') and Mehndi n Khato (internally 'mehndi') each have their own tab with their own numbers and answers
var FN_HEAD = ['Name', 'Code', 'Ladies', 'Gents', 'Children', 'Answer', 'Answered on', 'Coming: Ladies', 'Coming: Gents', 'Coming: Children', 'Coming: Total', 'Note'];
var F = { name: 1, code: 2, l: 3, g: 4, c: 5, ans: 6, at: 7, cl: 8, cg: 9, cc: 10, ct: 11, note: 12 };
// Reminder wording (change when the real date / venue is known)
var WHEN = 'Tuesday, 10 November 2026 at 4:45 PM (Kenya time)';
var VENUE = '';
var ANSWERS = { yes: 'Joyfully accepts', maybe: 'Maybe', no: 'Regretfully declines' };

// Run this once from the editor (choose "setup", press Run). It creates the Guests tab.
function setup() {
  guests(); summary(); functionsTab(); syncFns(); try { showSendLink(); } catch (e) {}
  SpreadsheetApp.getActive().toast('Guests tab is ready.', 'Wedding');
}

// Adds the "Wedding" menu every time the sheet is opened.
function onOpen() {
  try { SpreadsheetApp.getUi().createMenu('Wedding').addItem('Make invite links', 'makeLinks').addItem('Send invites one by one ➜', 'sendSidebar').addItem('Get my phone sending page link', 'showSendLink').addItem('Make reminder links (yes and maybe)', 'makeReminders').addItem('Send an event update…', 'makeUpdates').addToUi(); } catch (err) {}
}

// "Functions" tab: one row per function (date, time, venue). Walima and Mehndi n Khato details are only ever sent to guests ticked for that function.
function functionsTab() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Functions');
  if (!sh) {
    sh = ss.insertSheet('Functions');
    sh.getRange(1, 1, 3, 6).setValues([['Function', 'Date (YYYY-MM-DD)', 'Time (HH:MM, 24h)', 'Venue', 'Address', 'Map link'],
      ['Zafaf', '', '', '', '', ''], ['Walima', '', '', '', '', '']]);
    sh.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#f4e7cd'); sh.setFrozenRows(1);
    sh.getRange('B:C').setNumberFormat('@'); sh.setColumnWidth(4, 220); sh.setColumnWidth(5, 280); sh.setColumnWidth(6, 260);
  }
  var names = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 1).getValues().map(function (r) { return String(r[0]).trim().toLowerCase(); });
  if (names.indexOf('mehndi n khato') < 0) sh.appendRow(['Mehndi n Khato', '', '', '', '', '']);
  // a "WhatsApp group link" column: paste each function's group invite link (https://chat.whatsapp.com/...) in its row
  var lc = Math.max(6, sh.getLastColumn()), hd = sh.getRange(1, 1, 1, lc).getDisplayValues()[0];
  if (!hd.some(function (h) { return /group/i.test(h); })) {
    var at = hd.length + 1; for (var j = 6; j < hd.length; j++) if (!String(hd[j]).trim()) { at = j + 1; break; }
    sh.getRange(1, at).setValue('WhatsApp group link').setFontWeight('bold').setBackground('#f4e7cd'); sh.setColumnWidth(at, 300);
  }
  return sh;
}
function fnDetails(name) {
  /* finds the function's row even if the row is named a little differently ("Mehndi & Khato", "Zafaf / Wedding"),
     appears twice (the one with details wins) or the columns were moved (columns are found by their heading) */
  var sh = functionsTab(), last = sh.getLastRow(), lc = Math.max(6, sh.getLastColumn()); if (last < 2) return null;
  var head = sh.getRange(1, 1, 1, lc).getDisplayValues()[0].map(function (h) { return String(h).toLowerCase(); });
  function col(words, dflt) { for (var j = 0; j < head.length; j++) { if (/group|whatsapp/.test(head[j]) && words[0] !== 'group') continue; for (var w = 0; w < words.length; w++) if (head[j].indexOf(words[w]) >= 0) return j; } return dflt; }
  var cD = col(['date'], 1), cT = col(['time'], 2), cM = col(['map', 'link', 'location'], 5), cA = col(['address'], 4), cV = col(['venue', 'place', 'hall'], 3), cG = col(['group', 'whatsapp'], -1);
  var rg = sh.getRange(2, 1, last - 1, lc), raw = rg.getValues(), rows = rg.getDisplayValues();
  var key = name.split(' ')[0], best = null, bestScore = -1;
  for (var i = 0; i < rows.length; i++) {
    var nm = String(rows[i][0]).trim().toLowerCase().replace(/\s*&\s*/g, ' n ');
    if (!nm || (nm !== name && nm.indexOf(key) < 0)) continue;
    var d = { date: normDate(raw[i][cD], rows[i][cD]), time: normTime(raw[i][cT], rows[i][cT]), venue: clean(rows[i][cV], 120), address: clean(rows[i][cA], 200),
      map: /^https?:\/\//.test(String(rows[i][cM]).trim()) ? String(rows[i][cM]).trim().replace(/^http:/, 'https:').slice(0, 500) : '',
      group: cG >= 0 ? groupLink(rows[i][cG]) : '' };
    var sc = (d.date ? 1 : 0) + (d.time ? 1 : 0) + (d.venue ? 1 : 0) + (d.address ? 1 : 0) + (d.map ? 1 : 0) + (d.group ? 1 : 0) + (nm === name ? .5 : 0);
    if (sc > bestScore) { best = d; bestScore = sc; }
  }
  return best;
}
// only a real WhatsApp group invite link is ever sent to the website
function groupLink(v) { var m = /(?:https?:\/\/)?chat\.whatsapp\.com\/(?:invite\/)?([A-Za-z0-9]{10,40})/.exec(String(v || '')); return m ? 'https://chat.whatsapp.com/' + m[1] : ''; }
/* the date and time can be typed in any usual way (24/12/2026, 24 Dec 2026, 2026-12-24, 7:00 PM, 19:00, 7pm) */
var MON = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
function pad2(n) { return (n < 10 ? '0' : '') + n; }
function normDate(v, shown) {
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  var t = String(shown || v || '').trim(), m; if (!t) return '';
  if ((m = /^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/.exec(t))) return m[1] + '-' + pad2(+m[2]) + '-' + pad2(+m[3]);
  if ((m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})/.exec(t))) { var y = +m[3]; if (y < 100) y += 2000; return y + '-' + pad2(+m[2]) + '-' + pad2(+m[1]); }   // day first, as in Tanzania
  if ((m = /(\d{1,2})(?:st|nd|rd|th)?\s+([a-z]{3})[a-z]*,?\s+(\d{4})/i.exec(t)) && MON[m[2].toLowerCase()]) return m[3] + '-' + pad2(MON[m[2].toLowerCase()]) + '-' + pad2(+m[1]);
  if ((m = /([a-z]{3})[a-z]*\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})/i.exec(t)) && MON[m[1].toLowerCase()]) return m[3] + '-' + pad2(MON[m[1].toLowerCase()]) + '-' + pad2(+m[2]);
  return '';
}
function normTime(v, shown) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'HH:mm');
  var t = String(shown || v || '').trim().toLowerCase().replace(/\./g, ':'), m; if (!t) return '';
  if (!(m = /^(\d{1,2})(?::(\d{2}))?\s*(am|pm|a|p)?/.exec(t))) return '';
  var h = +m[1], mi = +(m[2] || 0), ap = m[3] || '';
  if (ap.charAt(0) === 'p' && h < 12) h += 12; if (ap.charAt(0) === 'a' && h === 12) h = 0;
  return h < 24 && mi < 60 ? pad2(h) + ':' + pad2(mi) : '';
}
function yes(v) { return v === true || /^(y|yes|true|1|✓|✔)$/i.test(String(v).trim()); }
function zafafInvited(r) { return yes(r[C.zinv - 1]); }

// Tabs "Walima" and "Mehndi n Khato": every guest ticked for that function gets a row (matched by Code) to fill in their numbers.
function fnTab(name) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, FN_HEAD.length).setValues([FN_HEAD]).setFontWeight('bold').setBackground(name === 'Walima' ? '#f3dfe1' : '#dfe8f6');
    sh.setFrozenRows(1); sh.setColumnWidth(1, 200);
  }
  if (!String(sh.getRange(1, F.note).getValue()).trim()) { sh.getRange(1, F.note).setValue('Note').setFontWeight('bold').setBackground(name === 'Walima' ? '#f3dfe1' : '#dfe8f6'); sh.setColumnWidth(F.note, 260); }   // this function's special notes
  return sh;
}
function fnRowOf(tab, code) {
  var last = tab.getLastRow(); if (last < 2 || !code) return 0;
  var codes = tab.getRange(2, F.code, last - 1, 1).getValues();
  for (var i = 0; i < codes.length; i++) if (String(codes[i][0]) === String(code)) return i + 2;
  return 0;
}
function syncFns() {
  /* only one copy runs at a time: two quick edits used to add the same guest twice */
  var lock = LockService.getDocumentLock(); if (!lock.tryLock(20000)) return;
  try {
    var sh = guests(), last = sh.getLastRow(); if (last < 2) return;
    var rows = sh.getRange(2, 1, last - 1, HEAD.length).getValues();
    [['Walima', C.binv], ['Mehndi n Khato', C.minv]].forEach(function (f) {
      var tab = fnTab(f[0]), keep = {};
      rows.forEach(function (r) { var nm = String(r[C.name - 1]).trim(), cd = String(r[C.code - 1]).trim(); if (nm && cd && yes(r[f[1] - 1])) keep[cd] = nm; });
      /* remove guests no longer ticked, and any repeated rows (keeps the row that has an answer or numbers) */
      var tl = tab.getLastRow(), seen = {}, del = [];
      if (tl >= 2) {
        var tv = tab.getRange(2, 1, tl - 1, FN_HEAD.length).getValues();
        var score = function (r) { return (String(r[F.ans - 1]).trim() ? 2 : 0) + (String(r[F.note - 1] || '').trim() ? 2 : 0) + ((+r[F.l - 1] || +r[F.g - 1] || +r[F.c - 1]) ? 1 : 0); };
        tv.forEach(function (r, i) {
          var cd = String(r[F.code - 1]).trim();
          if (!cd) { if (!String(r[F.name - 1]).trim()) return; del.push(i + 2); return; }
          if (!(cd in keep)) { del.push(i + 2); return; }
          if (cd in seen) { var j = seen[cd]; if (score(r) > score(tv[j])) { del.push(j + 2); seen[cd] = i; } else del.push(i + 2); }
          else seen[cd] = i;
        });
        del.sort(function (x, y) { return y - x; }).forEach(function (row) { tab.deleteRow(row); });
      }
      /* add new guests and keep names up to date */
      tl = tab.getLastRow();
      var have = {};
      if (tl >= 2) tab.getRange(2, 1, tl - 1, 2).getValues().forEach(function (r, i) { have[String(r[1]).trim()] = i + 2; });
      Object.keys(keep).forEach(function (cd) {
        if (have[cd]) { if (String(tab.getRange(have[cd], F.name).getValue()) !== keep[cd]) tab.getRange(have[cd], F.name).setValue(keep[cd]); }
        else { tab.appendRow([keep[cd], cd, 0, 0, 0, '', '', '', '', '', '', '']); have[cd] = tab.getLastRow(); }
      });
    });
  } finally { lock.releaseLock(); }
}
// ticking Walima or Mehndi n Khato adds the guest to that tab straight away
function onEdit(e) {
  try {
    var r = e && e.range; if (!r || r.getSheet().getName() !== 'Guests') return;
    /* ticking a function, or typing / changing a name, updates the Walima and Mehndi n Khato tabs */
    if (r.getColumn() <= C.name && r.getLastColumn() >= C.zinv) { if (r.getLastRow() > 1) { makeLinksQuiet(); syncFns(); } }
  } catch (err) {}
}
function makeLinksQuiet() { var lk = LockService.getScriptLock(); if (!lk.tryLock(20000)) return; try { var sh = guests(), last = sh.getLastRow(); if (last < 2) return; var rows = sh.getRange(2, C.name, last - 1, C.code - C.name + 1).getValues(); if (rows.some(function (r) { return String(r[0]).trim() && !r[C.code - C.name]; })) makeLinks(); } finally { lk.releaseLock(); } }

function guests() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Guests');
  if (!sh) {
    sh = ss.insertSheet('Guests', 0);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#f4e7cd');
    sh.setFrozenRows(1);
    sh.getRange(2, C.zinv, 299, 3).insertCheckboxes();
    sh.getRange(1, C.phone, 300, 1).setNumberFormat('@');
    sh.setColumnWidth(1, 60); sh.setColumnWidth(2, 70); sh.setColumnWidth(3, 120);
    sh.setColumnWidth(C.name, 200); sh.setColumnWidth(C.link, 260); sh.setColumnWidth(C.send, 120); sh.setColumnWidth(C.note, 260);
    return sh;
  }
  // an older sheet starts with "Name" in column A: move it to the new layout (tick boxes in A, B, C); nothing is lost
  if (String(sh.getRange(1, 1).getValue()).trim() === 'Name') {
    var oldTicks = String(sh.getRange(1, 22).getValue()).trim() === 'Zafaf';   // tick boxes from the earlier version (columns V, W, X)
    sh.insertColumnsBefore(1, 3);
    var last = sh.getLastRow();
    if (last >= 2) {
      if (oldTicks) sh.getRange(2, 1, last - 1, 3).setValues(sh.getRange(2, 25, last - 1, 3).getValues());
      else { var nm = sh.getRange(2, C.name, last - 1, 1).getValues(); sh.getRange(2, 1, last - 1, 3).setValues(nm.map(function (r) { return [!!String(r[0]).trim(), false, false]; })); }   // everyone already listed keeps their Zafaf invitation
    }
    if (oldTicks) sh.deleteColumns(25, 3);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#f4e7cd');
    sh.getRange(2, C.zinv, Math.max(sh.getLastRow(), 300) - 1, 3).insertCheckboxes();
    sh.setColumnWidth(1, 60); sh.setColumnWidth(2, 70); sh.setColumnWidth(3, 120);
    var su = ss.getSheetByName('Summary'); if (su) su.getRange(1, 1).setValue('');   // rebuild the summary for the new layout
  }
  if (sh.getLastColumn() < HEAD.length) sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#f4e7cd');
  return sh;
}

function newCode(used) {
  var chars = 'abcdefghjkmnpqrstuvwxyz23456789', c;
  do { c = ''; for (var i = 0; i < 8; i++) c += chars.charAt(Math.floor(Math.random() * chars.length)); } while (used[c]);
  used[c] = true; return c;
}

function counts(l, g, k) {
  var p = [];
  if (l > 0) p.push(l + (l == 1 ? ' Lady' : ' Ladies'));
  if (g > 0) p.push(g + (g == 1 ? ' Gent' : ' Gents'));
  if (k > 0) p.push(k + (k == 1 ? ' Child' : ' Children'));
  return p.join(', ');
}

function makeLinks() {
  var sh = guests(), last = sh.getLastRow();
  if (last < 2) { SpreadsheetApp.getActive().toast('Add guests first (from row 2).', 'Wedding'); return; }
  var rows = sh.getRange(2, 1, last - 1, HEAD.length).getValues(), used = {}, made = 0;
  rows.forEach(function (r) { if (r[C.code - 1]) used[r[C.code - 1]] = true; });
  rows.forEach(function (r, i) {
    var name = String(r[C.name - 1]).trim(); if (!name) return;
    var code = r[C.code - 1] || newCode(used), link = SITE + '?g=' + code;
    var phone = String(r[C.phone - 1]).replace(/\D/g, '');
    var msg = inviteMsg(r, link);
    var row = i + 2;
    sh.getRange(row, C.isent, 1, 2).insertCheckboxes();   // tick these after you send
    if (sh.getRange(row, C.zinv).getDataValidation() === null) sh.getRange(row, C.zinv, 1, 3).insertCheckboxes();
    sh.getRange(row, C.code).setValue(code);
    sh.getRange(row, C.link).setValue(link);
    if (phone.length >= 8) sh.getRange(row, C.send).setFormula('=HYPERLINK("https://wa.me/' + phone + '?text=' + encodeURIComponent(msg) + '","Send ➜")');
    else sh.getRange(row, C.send).setValue('Add WhatsApp number');
    made++;
  });
  summary(); syncFns();
  SpreadsheetApp.getActive().toast(made + ' invite link(s) ready. Click "Send ➜" for each guest.', 'Wedding');
}

// For every guest who answered "Joyfully accepts", puts a "Send reminder ➜" link in the
// Send reminder column. Click it: the guest's WhatsApp chat opens; attach the reminder picture and press send.
function makeReminders() {
  var sh = guests(), last = sh.getLastRow(), made = 0;
  if (last < 2) return;
  for (var row = 2; row <= last; row++) if (reminderCell(sh, row)) made++;
  summary();
  SpreadsheetApp.getActive().toast(made + ' reminder link(s) ready. Click "Send reminder ➜", attach the picture, send.', 'Wedding');
}

// Fills (or clears) the "Send reminder" link of one guest. Called by the menu and live after every RSVP.
function reminderCell(sh, row) {
  var r = sh.getRange(row, 1, 1, HEAD.length).getValues()[0], cell = sh.getRange(row, C.rem), name = String(r[C.name - 1]).trim();
  var ans = r[C.answer - 1];
  if (!name || (ans !== ANSWERS.yes && ans !== ANSWERS.maybe) || r[C.wrem - 1] === 'No') { cell.setValue(''); return false; }   // every yes/maybe guest, unless they switched reminders off
  var phone = String(r[C.phone - 1]).replace(/\D/g, '');
  if (phone.length < 8) { cell.setValue('Add WhatsApp number'); return false; }
  // picture only: the link just opens this guest's WhatsApp chat (no text). Attach the reminder picture and send.
  cell.setFormula('=HYPERLINK("https://wa.me/' + phone + '","Send reminder ➜")');
  return true;
}

// Asks you to type an update (e.g. "The venue is now ..."), then puts a "Send update ➜" WhatsApp link
// on every guest who has not declined (unless they switched updates off).
function makeUpdates() {
  var ui = SpreadsheetApp.getUi(), res = ui.prompt('Event update', 'Type the update to send to guests:', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var text = String(res.getResponseText() || '').trim(); if (!text) return;
  var sh = guests(), last = sh.getLastRow(), made = 0;
  if (last < 2) return;
  var rows = sh.getRange(2, 1, last - 1, HEAD.length).getValues();
  rows.forEach(function (r, i) {
    var cell = sh.getRange(i + 2, C.upd), name = String(r[C.name - 1]).trim(), phone = String(r[C.phone - 1]).replace(/\D/g, '');
    if (!name || r[C.answer - 1] === ANSWERS.no || r[C.wup - 1] === 'No') { cell.setValue(''); return; }   // everyone not declined, unless they switched updates off
    if (phone.length < 8) { cell.setValue('Add WhatsApp number'); return; }
    var msg = 'Hi\nWedding update: ' + text + '\nYour invitation: ' + (r[C.link - 1] || SITE);
    cell.setFormula('=HYPERLINK("https://wa.me/' + phone + '?text=' + encodeURIComponent(msg) + '","Send update ➜")');
    made++;
  });
  SpreadsheetApp.getActive().toast(made + ' update link(s) ready in the "Send update" column.', 'Wedding');
}

// "Summary" tab: every number is a live formula, so it updates by itself the moment a guest answers.
function summary() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Summary');
  if (sh && sh.getRange(1, 1).getValue() === 'ZAFAF') return lists(sh);
  if (!sh) sh = ss.insertSheet('Summary', 1); else sh.clear();
  var Z = { tick: 'Guests!A2:A', name: 'Guests!D2:D', l: 'Guests!F2:F', g: 'Guests!G2:G', c: 'Guests!H2:H', ans: 'Guests!L2:L', cl: 'Guests!O2:O', cg: 'Guests!P2:P', cc: 'Guests!Q2:Q', ct: 'Guests!R2:R' };
  function fnCol(tab) { var q = "'" + tab + "'!"; return { tick: '', name: q + 'A2:A', l: q + 'C2:C', g: q + 'D2:D', c: q + 'E2:E', ans: q + 'F2:F', cl: q + 'H2:H', cg: q + 'I2:I', cc: q + 'J2:J', ct: q + 'K2:K' }; }
  function col(x) {
    var w = x.tick ? x.tick + '=TRUE,' : '';                        // Zafaf counts only guests ticked for Zafaf
    var cnt = function (cond) { return x.tick ? 'COUNTIFS(' + x.tick + ',TRUE,' + x.name + ',"<>"' + (cond ? ',' + x.ans + ',"' + cond + '"' : '') + ')' : 'COUNTIFS(' + x.name + ',"<>"' + (cond ? ',' + x.ans + ',"' + cond + '"' : '') + ')'; };
    var sum = function (r, cond) { return x.tick ? 'SUMIFS(' + r + ',' + x.tick + ',TRUE' + (cond ? ',' + x.ans + ',"' + cond + '"' : '') + ')' : (cond ? 'SUMIFS(' + r + ',' + x.ans + ',"' + cond + '")' : 'SUM(' + r + ')'); };
    var names = function (cond) { return '=IFERROR(TEXTJOIN(CHAR(10),TRUE,FILTER(' + x.name + '&IF(' + x.ct + '<>""," ("&' + x.ct + '&")",""),' + w + x.name + '<>"",' + x.ans + '="' + cond + '")),"—")'; };
    var notAns = '=IFERROR(TEXTJOIN(CHAR(10),TRUE,FILTER(' + x.name + ',' + w + x.name + '<>"",' + x.ans + '="")),"Everyone has answered")';
    return [
      '="Invited families: "&' + cnt(''),
      '="Invited ladies: "&' + sum(x.l), '="Invited gents: "&' + sum(x.g), '="Invited children: "&' + sum(x.c),
      '="Invited in total: "&(' + sum(x.l) + '+' + sum(x.g) + '+' + sum(x.c) + ')',
      '',
      '="Joyfully accepts: "&' + cnt('Joyfully accepts'), '="Maybe: "&' + cnt('Maybe'), '="Regretfully declines: "&' + cnt('Regretfully declines'),
      '="Not answered yet: "&(' + cnt('') + '-' + cnt('Joyfully accepts') + '-' + cnt('Maybe') + '-' + cnt('Regretfully declines') + ')',
      '',
      '="Coming ladies: "&' + sum(x.cl, 'Joyfully accepts'), '="Coming gents: "&' + sum(x.cg, 'Joyfully accepts'), '="Coming children: "&' + sum(x.cc, 'Joyfully accepts'),
      '="COMING IN TOTAL: "&' + sum(x.ct, 'Joyfully accepts'), '="Maybe coming (people): "&' + sum(x.ct, 'Maybe'),
      '',
      'ACCEPTED (people coming)', names('Joyfully accepts'), 'SAID MAYBE', names('Maybe'), 'DECLINED', names('Regretfully declines'), 'NOT ANSWERED YET', notAns
    ];
  }
  fnTab('Walima'); fnTab('Mehndi n Khato');
  var cols = [col(Z), col(fnCol('Walima')), col(fnCol('Mehndi n Khato'))], n = cols[0].length;
  sh.getRange(1, 1, 1, 3).setValues([['ZAFAF', 'WALIMA', 'MEHNDI N KHATO']]).setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(1, 1).setBackground('#f4e7cd'); sh.getRange(1, 2).setBackground('#f3dfe1'); sh.getRange(1, 3).setBackground('#dfe8f6');
  var vals = []; for (var i = 0; i < n; i++) vals.push([cols[0][i], cols[1][i], cols[2][i]]);
  sh.getRange(2, 1, n, 3).setValues(vals);
  [16, 19, 21, 23, 25].forEach(function (r) { sh.getRange(r, 1, 1, 3).setFontWeight('bold'); });
  sh.getRange(2, 1, n + 1, 3).setVerticalAlignment('top').setWrap(true);
  sh.setColumnWidth(1, 240); sh.setColumnWidth(2, 240); sh.setColumnWidth(3, 240);
  sh.setFrozenRows(1);
  return lists(sh);
}

// Live name lists on the Summary tab (Zafaf): who has not answered, whose invite / reminder is not ticked as sent.
function lists(sh) {
  var T3 = 'ZAFAF: REMINDER NOT SENT YET (yes / maybe)';
  if (sh.getRange('M1').getValue() === T3) return sh;   // already up to date
  sh.getRange('E1:Z200').clear();
  var ok = '((Guests!L2:L="Joyfully accepts")+(Guests!L2:L="Maybe"))*(Guests!W2:W<>"No")*(Guests!U2:U<>TRUE)';
  var L = [
    ['E', 'ZAFAF: NOT ANSWERED YET', ['Name', 'WhatsApp'], '=IFERROR(FILTER(Guests!D2:E,Guests!D2:D<>"",Guests!A2:A=TRUE,Guests!L2:L=""),"Everyone has answered")'],
    ['I', 'INVITE NOT SENT YET', ['Name', 'WhatsApp'], '=IFERROR(FILTER(Guests!D2:E,Guests!D2:D<>"",Guests!T2:T<>TRUE),"All invites sent")'],
    ['M', T3, ['Name', 'WhatsApp', 'Answer'], '=IFERROR(FILTER({Guests!D2:E,Guests!L2:L},' + ok + '),"All reminders sent")']
  ];
  L.forEach(function (l) {
    var col = l[0].charCodeAt(0) - 64;
    sh.getRange(1, col).setValue(l[1]);
    sh.getRange(1, col, 1, l[2].length).setFontWeight('bold').setBackground('#f4e7cd');
    sh.getRange(2, col, 1, l[2].length).setValues([l[2]]).setFontWeight('bold');
    sh.getRange(3, col).setFormula(l[3]);
    sh.setColumnWidth(col, 200); sh.setColumnWidth(col + 1, 130); if (l[2].length > 2) sh.setColumnWidth(col + 2, 150);
  });
  sh.getRange('F:F').setNumberFormat('0'); sh.getRange('J:J').setNumberFormat('0'); sh.getRange('N:N').setNumberFormat('0');
  return sh;
}

// ---------- "Send invites one by one" panel ----------
// Opens a panel on the right. Each click on "Send to next guest" opens WhatsApp for the next guest
// whose "Invite sent?" box is not ticked (message and personal link already typed) and ticks the box.
function inviteMsg(r, link) {
  return 'A new story begins\n' + link;
}
function sendSidebar() {
  var html = '<div style="font:14px Arial;padding:6px">' +
    '<div id="info" style="margin-bottom:12px">Loading…</div>' +
    '<button id="go" style="width:100%;padding:12px;font-size:15px;background:#25D366;color:#fff;border:0;border-radius:6px;cursor:pointer" disabled>Send to next guest ➜</button>' +
    '<button id="skip" style="width:100%;margin-top:8px;padding:8px;border:1px solid #ccc;background:#fff;border-radius:6px;cursor:pointer" disabled>Skip this guest</button>' +
    '<p style="color:#666;font-size:12px;margin-top:14px">WhatsApp opens with the message ready. Press send there, then come back and click again.</p></div>' +
    '<script>var cur=null,after=1;' +
    'function show(g){cur=g;var go=document.getElementById("go"),sk=document.getElementById("skip");' +
    'if(!g){document.getElementById("info").innerHTML="<b>All invites are ticked as sent.</b>";go.disabled=sk.disabled=true;return}' +
    'document.getElementById("info").innerHTML="Next: <b>"+g.name.replace(/</g,"&lt;")+"</b><br>"+g.phone+"<br><span style=color:#666>"+g.left+" still to send</span>";go.disabled=sk.disabled=false}' +
    'function load(){google.script.run.withSuccessHandler(show).nextGuest(after)}' +
    'document.getElementById("go").onclick=function(){if(!cur)return;window.open(cur.url,"_blank");after=1;google.script.run.withSuccessHandler(load).markInviteSent(cur.row)};' +
    'document.getElementById("skip").onclick=function(){if(!cur)return;after=cur.row+1;load()};load();</script>';
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutput(html).setTitle('Send invites'));
}
function nextGuest(fromRow) {
  var sh = guests(), last = sh.getLastRow(); if (last < 2) return null;
  var rows = sh.getRange(2, 1, last - 1, HEAD.length).getValues(), left = 0, found = null;
  if (rows.some(function (r) { return String(r[C.name - 1]).trim() && !r[C.code - 1]; })) { makeLinks(); rows = sh.getRange(2, 1, last - 1, HEAD.length).getValues(); }
  rows.forEach(function (r, i) {
    var row = i + 2, name = String(r[C.name - 1]).trim(), phone = String(r[C.phone - 1]).replace(/\D/g, '');
    if (!name || phone.length < 8 || r[C.isent - 1] === true) return;
    left++;
    if (!found && row >= (fromRow || 1)) found = { row: row, name: name, phone: '+' + phone,
      url: 'https://wa.me/' + phone + '?text=' + encodeURIComponent(inviteMsg(r, r[C.link - 1] || SITE + '?g=' + r[C.code - 1])) };
  });
  if (found) found.left = left;
  return found;
}
function markInviteSent(row) { guests().getRange(row, C.isent).insertCheckboxes().setValue(true); }

// ---------- Private phone sending page ----------
// A page only you can open (secret key). It lists guests with big buttons that open the WhatsApp APP directly
// (not the Sheets in-app browser), and ticks "Invite sent?" / "Reminder sent?" for you.
function sendKey() {
  var pr = PropertiesService.getScriptProperties(), k = pr.getProperty('SEND_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 20); pr.setProperty('SEND_KEY', k); }
  return k;
}
var WEBAPP = 'https://script.google.com/macros/s/AKfycbwuvZbekDX9aSiS2oF7AhW2mTzWxUNwgvqHwbuwOkm1-fpn_Bffhw7hJOFWpvNjJEWm/exec';   // the deployed web app (Who has access: Anyone)
function sendPageUrl() { var u = WEBAPP || ScriptApp.getService().getUrl(); return u ? u + '?action=send&k=' + sendKey() : ''; }
function showSendLink() {
  var u = sendPageUrl(), sh = summary();
  sh.getRange('A28').setValue('Phone sending page (private, do not share):').setFontWeight('bold');
  sh.getRange('A29').setValue(u || 'Deploy the web app first (Deploy > Manage deployments).');
  sh.getRange('A31').setValue('Wedding WhatsApp group (send reminders and updates here):').setFontWeight('bold');
  sh.getRange('A32').setFormula('=HYPERLINK("' + GROUP + '","Open the wedding group ➜")');
  SpreadsheetApp.getActive().toast('Your private sending page link is on the Summary tab (cell A29).', 'Wedding', 8);
}
function esc(t) { return String(t).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function sendPage(k) {
  var sh = guests(), last = sh.getLastRow(), inv = [], rem = [];
  if (last >= 2) sh.getRange(2, 1, last - 1, HEAD.length).getValues().forEach(function (r, i) {
    var row = i + 2, name = String(r[C.name - 1]).trim(), phone = String(r[C.phone - 1]).replace(/\D/g, '');
    if (!name || phone.length < 8) return;
    var link = r[C.link - 1] || (r[C.code - 1] ? SITE + '?g=' + r[C.code - 1] : '');
    if (link) inv.push({ row: row, name: name, phone: phone, done: r[C.isent - 1] === true, text: inviteMsg(r, link) });
    var a = r[C.answer - 1];
    if ((a === ANSWERS.yes || a === ANSWERS.maybe) && r[C.wrem - 1] !== 'No') rem.push({ row: row, name: name, phone: phone, done: r[C.rsent - 1] === true, text: '' });
  });
  function list(arr, kind) {
    arr.sort(function (x, y) { return x.done - y.done; });
    if (!arr.length) return '<p class="m">Nobody here yet.</p>';
    return arr.map(function (g) {
      var q = 'phone=' + g.phone + (g.text ? '&text=' + encodeURIComponent(g.text) : '');
      return '<div class="g' + (g.done ? ' d' : '') + '" id="' + kind + g.row + '"><div><b>' + esc(g.name) + '</b><br><small>+' + g.phone + '</small></div>' +
        (kind === 'r'
          ? '<span class="bs"><a class="b2" target="_blank" rel="noopener" href="https://api.whatsapp.com/send?' + q + '">Chat</a>' +
            '<a class="b" target="_blank" rel="noopener" href="' + SITE + 'share.html?n=' + encodeURIComponent(g.name) + '" onclick="mk(\'r\',' + g.row + ')">' + (g.done ? 'Sent ✓ again' : 'Share picture ➜') + '</a></span>'
          : '<a class="b" target="_blank" rel="noopener" href="https://api.whatsapp.com/send?' + q + '" onclick="mk(\'' + kind + '\',' + g.row + ')">' + (g.done ? 'Sent ✓ again' : 'Send ➜') + '</a>') + '</div>';
    }).join('');
  }
  var html = '<!doctype html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><style>' +
    'body{font:16px Arial;margin:0;background:#f7f1e6;color:#3a160f}h2{margin:0;padding:14px 16px;background:#5a0f18;color:#f3e6cf;font-size:18px}' +
    '.t{display:flex}.t button{flex:1;padding:12px;border:0;background:#eadfcb;font-size:15px}.t button.on{background:#fff;font-weight:bold}' +
    '.g{display:flex;justify-content:space-between;align-items:center;padding:12px 16px;border-bottom:1px solid #e3d6bf;background:#fff}.g.d{opacity:.5}' +
    '.b{background:#25D366;color:#fff;text-decoration:none;padding:12px 16px;border-radius:8px;font-weight:bold;white-space:nowrap}.bs{display:flex;gap:8px;align-items:center}.b2{color:#5a0f18;text-decoration:none;padding:12px 10px;border:1px solid #c9b48f;border-radius:8px;white-space:nowrap}.m{padding:16px}.grp{margin:12px 16px;padding:14px;border:1px solid #c9b48f;border-radius:10px;background:#fff;display:flex;flex-direction:column;gap:8px}.grp span{font-size:13px;color:#6b4a2a}' +
    '.n{font-size:13px;padding:10px 16px;color:#6b4a2a}</style></head><body><h2>Send from your phone</h2>' +
    '<div class="t"><button id="ti" class="on" onclick="tab(1)">Invites</button><button id="tr" onclick="tab(0)">Reminders (picture)</button></div>' +
    '<div id="pi"><p class="n">Tap Send ➜, WhatsApp opens with the message ready, press send, come back for the next.</p>' + list(inv, 'i') + '</div>' +
    '<div id="pr" style="display:none">' +
    '<div class="grp"><b>Send to everyone in the wedding group</b><span>Share the picture, choose WhatsApp, then pick the group.</span>' +
    '<div class="bs"><a class="b2" target="_blank" rel="noopener" href="' + GROUP + '">Open group</a><a class="b" target="_blank" rel="noopener" href="' + SITE + 'share.html?n=' + encodeURIComponent('the wedding group') + '">Share picture ➜</a></div></div>' +
    '<p class="n">Or send to one guest at a time:</p>' + list(rem, 'r') + '</div>' +
    '<script>var K=' + JSON.stringify(k) + ';function tab(i){document.getElementById("pi").style.display=i?"":"none";document.getElementById("pr").style.display=i?"none":"";' +
    'document.getElementById("ti").className=i?"on":"";document.getElementById("tr").className=i?"":"on"}' +
    'function mk(kind,row){var e=document.getElementById(kind+row);e.className="g d";var bb=e.querySelector("a.b");if(bb)bb.textContent="Sent ✓ again";google.script.run.webMark(K,kind,row)}</script></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('Send invites').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function webMark(k, kind, row) {
  if (k !== sendKey()) return;
  row = parseInt(row, 10); if (!(row >= 2)) return;
  guests().getRange(row, kind === 'r' ? C.rsent : C.isent).insertCheckboxes().setValue(true);
}

function clean(v, max) {
  var t = String(v || '').replace(/[\r\n]+/g, ' ').trim().slice(0, max || 200);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}
var SCRIPT_VERSION = '2026-12-06h';
function reply(o) { o.ver = SCRIPT_VERSION; return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function findRow(sh, code) {
  code = String(code || '').trim(); if (!/^[a-z0-9]{6,12}$/.test(code)) return 0;
  var last = sh.getLastRow(); if (last < 2) return 0;
  var codes = sh.getRange(2, C.code, last - 1, 1).getValues();
  for (var i = 0; i < codes.length; i++) if (String(codes[i][0]) === code) return i + 2;
  return 0;
}
function log(name, headers, row) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(headers); sh.getRange(1, 1, 1, headers.length).setFontWeight('bold'); sh.setFrozenRows(1); }
  sh.appendRow(row);
}

function doGet(e) {
  var p = (e && e.parameter) || {}, sh = guests(), row = findRow(sh, p.g || p.code);
  if (p.action === 'check') {   // shows what the Functions tab holds (no guest details), so the setup can be checked
    var fs = functionsTab(), fl = fs.getLastRow(), lc = Math.max(6, fs.getLastColumn());
    var vals = fl >= 1 ? fs.getRange(1, 1, fl, lc).getDisplayValues() : [];
    var hide = function (d) { if (d) d.group = d.group ? 'set' : ''; return d; };   // group links are never shown here, only whether they are set
    vals = vals.map(function (r) { return r.map(function (v) { return /chat\.whatsapp\.com/i.test(v) ? (groupLink(v) ? 'group link set' : 'not a valid group link') : v; }); });
    return reply({ ok: true, sheetTabs: SpreadsheetApp.getActive().getSheets().map(function (x) { return x.getName(); }), functions: vals, zafaf: hide(fnDetails('zafaf')), walima: hide(fnDetails('walima')), mehndi: hide(fnDetails('mehndi n khato')) });
  }
  if (p.action === 'guest') {
    var zd = fnDetails('zafaf') || {};   // the Zafaf date, time, venue and map from the Functions tab
    var zg = zd.group || ''; delete zd.group; zd.hasGroup = !!zg;   // the group link goes only to guests who accepted; the site only learns that a group exists
    if (!row) return reply({ ok: false, zd: zd });
    var r = sh.getRange(row, 1, 1, HEAD.length).getValues()[0];
    var out = { ok: true, name: String(r[C.name - 1]), zafaf: zafafInvited(r), zd: zd };
    if (out.zafaf) { out.ladies = +r[C.ladies - 1] || 0; out.gents = +r[C.gents - 1] || 0; out.children = +r[C.children - 1] || 0; out.answer = String(r[C.answer - 1] || ''); }
    if (out.zafaf && /accept/i.test(out.answer)) zd.group = zg;   // only guests who accepted can join the group
    [['barne', 'Walima', C.binv], ['mehndi', 'Mehndi n Khato', C.minv]].forEach(function (f) {   // only for guests ticked for that function
      if (!yes(r[f[2] - 1])) return;
      var tab = fnTab(f[1]), at = fnRowOf(tab, r[C.code - 1]); if (!at) { syncFns(); at = fnRowOf(tab, r[C.code - 1]); }
      var t = at ? tab.getRange(at, 1, 1, FN_HEAD.length).getValues()[0] : [];
      var d = fnDetails(f[1].toLowerCase()) || {};
      out[f[0]] = { ladies: +t[F.l - 1] || 0, gents: +t[F.g - 1] || 0, children: +t[F.c - 1] || 0, answer: String(t[F.ans - 1] || ''),
        date: d.date || '', time: d.time || '', venue: d.venue || '', address: d.address || '', map: d.map || '', hasGroup: !!d.group, group: /accept/i.test(String(t[F.ans - 1] || '')) ? (d.group || '') : '' };   // group link only after accepting
    });
    return reply(out);
  }
  if (p.action === 'send') return p.k && p.k === sendKey() ? sendPage(p.k) : ContentService.createTextOutput('Not allowed');
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    summary();
    if (p.action === 'rsvp_open' && (p.fn === 'barne' || p.fn === 'mehndi')) {   // only for guests ticked for that function
      var af = ANSWERS[p.answer]; if (!af || !row) return reply({ ok: false });
      var rg = sh.getRange(row, 1, 1, HEAD.length).getValues()[0]; if (!yes(rg[(p.fn === 'barne' ? C.binv : C.minv) - 1])) return reply({ ok: false });
      var tb = fnTab(p.fn === 'barne' ? 'Walima' : 'Mehndi n Khato'), tr = fnRowOf(tb, rg[C.code - 1]); if (!tr) { syncFns(); tr = fnRowOf(tb, rg[C.code - 1]); } if (!tr) return reply({ ok: false });
      var tv = tb.getRange(tr, 1, 1, FN_HEAD.length).getValues()[0];
      var nf = function (v) { return Math.max(0, Math.min(20, parseInt(v, 10) || 0)); };
      var fl = Math.min(nf(p.ladies), +tv[F.l - 1] || 0), fg = Math.min(nf(p.gents), +tv[F.g - 1] || 0), fc = Math.min(nf(p.children), +tv[F.c - 1] || 0);
      if (p.answer === 'no') { fl = fg = fc = 0; }
      tb.getRange(tr, F.ans, 1, 2).setValues([[af, new Date()]]);
      tb.getRange(tr, F.cl, 1, 4).setValues([[fl, fg, fc, fl + fg + fc]]);
      var fd = fnDetails(p.fn === 'barne' ? 'walima' : 'mehndi n khato') || {};
      return reply({ ok: true, group: p.answer === 'yes' ? (fd.group || '') : '' });   // the group link comes back at once, only after accepting
    }
    if (p.action === 'rsvp_open') {
      var a = ANSWERS[p.answer], nm = clean(p.name, 80);
      if (!a) return reply({ ok: false });
      var n = function (v) { return Math.max(0, Math.min(20, parseInt(v, 10) || 0)); };
      var cl = n(p.ladies), cg = n(p.gents), cc = n(p.children);
      if (row) {
        var inv = sh.getRange(row, C.ladies, 1, 3).getValues()[0];
        cl = Math.min(cl, +inv[0] || 0); cg = Math.min(cg, +inv[1] || 0); cc = Math.min(cc, +inv[2] || 0);  // never more than invited
        if (p.answer === 'no') { cl = cg = cc = 0; }
        sh.getRange(row, C.answer, 1, 2).setValues([[a, new Date()]]);
        sh.getRange(row, C.cl, 1, 4).setValues([[cl, cg, cc, cl + cg + cc]]);
        reminderCell(sh, row);   // reminder link appears / disappears live
        var zr = sh.getRange(row, 1, 1, HEAD.length).getValues()[0];
        return reply({ ok: true, group: p.answer === 'yes' && zafafInvited(zr) ? ((fnDetails('zafaf') || {}).group || '') : '' });   // the group link comes back at once, only after accepting
      }
      else log('Other RSVPs', ['Date', 'Name', 'Answer', 'Ladies', 'Gents', 'Children', 'Total'], [new Date(), nm, a, cl, cg, cc, cl + cg + cc]);
      return reply({ ok: true });
    }
    if (p.action === 'prefs') {           // the two switches on the website
      if (row) {
        sh.getRange(row, C.wup, 1, 2).setValues([[p.updates === '1' ? 'Yes' : 'No', p.daybefore === '1' ? 'Yes' : 'No']]);
        reminderCell(sh, row);
      }
      return reply({ ok: true });
    }
    if (p.action === 'note_open') {
      var t = clean(p.text, 500); if (!t) return reply({ ok: false });
      var add = function (cell) { var old = String(cell.getValue() || '').trim(); cell.setValue(old ? old + '\n' + t : t); };   // notes are kept, one per line
      var fnN = p.fn === 'barne' ? 'Walima' : p.fn === 'mehndi' ? 'Mehndi n Khato' : '';
      if (row && fnN) {   // Mehndi n Khato and Walima notes go in the Note column of that function's own tab
        var gr = sh.getRange(row, 1, 1, HEAD.length).getValues()[0], ft = fnTab(fnN), fr = fnRowOf(ft, gr[C.code - 1]);
        if (!fr && yes(gr[(p.fn === 'barne' ? C.binv : C.minv) - 1])) { syncFns(); fr = fnRowOf(ft, gr[C.code - 1]); }
        if (fr) add(ft.getRange(fr, F.note)); else log('Other notes', ['Date', 'Name', 'Note'], [new Date(), clean(p.name, 80), '[' + fnN + '] ' + t]);
      }
      else if (row) add(sh.getRange(row, C.note));   // Zafaf notes: the Note column of the Guests tab
      else log('Other notes', ['Date', 'Name', 'Note'], [new Date(), clean(p.name, 80), (fnN ? '[' + fnN + '] ' : '') + t]);
      return reply({ ok: true });
    }
    return reply({ ok: true, message: 'Wedding sheet is connected.' });
  } finally { lock.releaseLock(); }
}
