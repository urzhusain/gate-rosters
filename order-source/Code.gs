/**
 * Al Jawhara: order source check (backend).
 * Lives in a Google Sheet Husain owns (Extensions > Apps Script). Run setup() once, then deploy as a Web app
 * (Execute as: Me, Who has access: Anyone).
 * Tabs: Answers (one row per order, updated whenever the form is submitted again) and Summary (counts by source).
 */
var TZ = 'Asia/Kolkata';
var SOURCES = [
  'Direct WhatsApp message from us',
  'Our WhatsApp status',
  'Instagram post, story or reel',
  'A friend or relative recommended us',
  'Customer contacted us on her own',
  'Other source',
  'Unsure'
];
var ORDERS = [
  ['INV-000555', 'Sharifa Burhani', 'Indore', 1150],
  ['INV-000556', 'Fatema Hamid Patrawala', 'Pune', 1150],
  ['INV-000557', 'Tasneem Burhanuddin', 'Bhilwara', 1150],
  ['INV-000558', 'Insiya Tajir', '', 2700],
  ['INV-000559', 'Durriya Vora', 'Palghar', 5650],
  ['INV-000560', 'Durriya Golawala', 'Mumbai', 5050],
  ['INV-000561', 'Butul Bharmal', 'Pune', 1300],
  ['INV-000562', 'Insiya Chalisa', 'Pune', 2450],
  ['INV-000563', 'Mariyam Sevak', 'Burhanpur', 1400],
  ['INV-000564', 'Fatema Malak', 'Bangalore', 5200],
  ['INV-000565', 'Munira Arsiwala', 'Mumbai', 1900],
  ['INV-000566', 'Zainab T Suru', 'Mumbai', 2100],
  ['INV-000567', 'Arwa M Aliakber', '', 650],
  ['INV-000568', 'Fatema Arsiwala', 'Surat', 1400]
];
var HEAD = ['Invoice', 'Customer', 'City', 'Amount', 'Source', 'Which post / reel / message', 'Answered at'];

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

/** Run once. Builds the Answers and Summary tabs. Safe to run again: it never overwrites answers. */
function setup() {
  var ss = ss_();
  var a = ss.getSheetByName('Answers') || ss.insertSheet('Answers');
  if (a.getLastRow() === 0) {
    a.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#1F3A5F').setFontColor('#FFFFFF');
    a.getRange(2, 1, ORDERS.length, 4).setValues(ORDERS);
    a.getRange(2, 4, ORDERS.length, 1).setNumberFormat('#,##0');
    a.setFrozenRows(1);
    a.setColumnWidths(1, 4, 120); a.setColumnWidth(2, 190); a.setColumnWidth(5, 260); a.setColumnWidth(6, 260); a.setColumnWidth(7, 150);
  }
  var s = ss.getSheetByName('Summary') || ss.insertSheet('Summary');
  s.clear();
  s.getRange(1, 1, 1, 4).setValues([['Source', 'Orders', 'Amount (Rs)', 'Share of amount']]).setFontWeight('bold').setBackground('#1F3A5F').setFontColor('#FFFFFF');
  s.getRange(2, 1, SOURCES.length, 1).setValues(SOURCES.map(function (x) { return [x]; }));
  var rows = SOURCES.map(function (x, i) {
    var r = i + 2;
    return ['=COUNTIF(Answers!$E$2:$E$15,A' + r + ')', '=SUMIF(Answers!$E$2:$E$15,A' + r + ',Answers!$D$2:$D$15)', '=IFERROR(C' + r + '/$C$10,0)'];
  });
  s.getRange(2, 2, rows.length, 3).setFormulas(rows);
  s.getRange(9, 1, 1, 4).setValues([['Not answered yet', '=COUNTA(Answers!$A$2:$A$15)-SUM(B2:B8)', '=SUM(Answers!$D$2:$D$15)-SUM(C2:C8)', '=IFERROR(C9/$C$10,0)']]);
  s.getRange(10, 1, 1, 4).setValues([['Total', '=SUM(B2:B9)', '=SUM(C2:C9)', '']]).setFontWeight('bold');
  s.getRange(2, 3, 9, 1).setNumberFormat('#,##0');
  s.getRange(2, 4, 8, 1).setNumberFormat('0%');
  s.setColumnWidth(1, 280); s.setColumnWidths(2, 3, 130);
  var def = ss.getSheetByName('Sheet1'); if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  ss.setActiveSheet(ss.getSheetByName('Summary'));
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() { return out_({ ok: true, service: 'Al Jawhara order source check' }); }

/** Body (text/plain JSON): {answers:[{inv, source, note}]}. Updates the matching row of each invoice. */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var body = JSON.parse(e.postData.contents || '{}');
    var list = body.answers || [];
    if (!list.length || list.length > 50) return out_({ ok: false, error: 'No answers' });
    var sh = ss_().getSheetByName('Answers');
    if (!sh) return out_({ ok: false, error: 'Run setup() first' });
    var ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues().map(function (r) { return String(r[0]); });
    var stamp = now_(), saved = 0;
    list.forEach(function (a) {
      var i = ids.indexOf(String(a.inv));
      var src = String(a.source || '');
      if (i < 0 || SOURCES.indexOf(src) < 0) return;
      var note = String(a.note || '').slice(0, 300).replace(/^[=+\-@]/, "'$&");
      sh.getRange(i + 2, 5, 1, 3).setValues([[src, note, stamp]]);
      saved++;
    });
    return out_({ ok: saved > 0, saved: saved });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}
