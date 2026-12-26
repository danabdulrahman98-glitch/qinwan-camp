// جسر مفكرة الأولاد «رحلتي في أرض التدبر» مع جوجل شيت
// doPost: يضيف إجابات كل نشاط (ورقة لكل نشاط + «كل الإجابات»)
// doGet:  يبحث عن اسم الطالب ويعيد آخر نسخة من إجاباته المرسلة

var ALL = 'كل الإجابات';
var HEAD = ['الوقت', 'الطالب', 'النشاط', 'الإجابات', 'state', 'key'];

function norm_(s) {
  return String(s || '')
    .replace(/[\u064B-\u0652\u0640]/g, '')
    .replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي')
    .replace(/\s+/g, ' ').trim();
}

function sheet_(ss, name) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEAD);
    sh.setRightToLeft(true);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#E7F2F0');
    sh.setFrozenRows(1);
    sh.setColumnWidth(4, 600);
    sh.hideColumns(5, 2);
  } else if (sh.getRange(1, 5).getValue() !== 'state') {
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#E7F2F0');
    sh.hideColumns(5, 2);
  }
  return sh;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var time = Utilities.formatDate(new Date(), 'Asia/Qatar', 'yyyy-MM-dd HH:mm');
    var row = [time, d.student || '', d.activity || '', d.answers || '', d.state || '', d.key || ''];
    [d.activity || 'أخرى', ALL].forEach(function (name) {
      var sh = sheet_(ss, name);
      sh.appendRow(row);
      sh.getRange(sh.getLastRow(), 4).setWrap(true);
    });
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  var name = norm_(e && e.parameter && e.parameter.name);
  var out = { found: false };
  if (name) {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ALL);
    if (sh && sh.getLastRow() > 1) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getValues();
      for (var i = rows.length - 1; i >= 0; i--) {
        if (norm_(rows[i][1]) === name && rows[i][4]) {
          out = { found: true, state: String(rows[i][4]) };
          break;
        }
      }
    }
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}
