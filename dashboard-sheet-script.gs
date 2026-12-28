/**
 * NH-34 Khurja Land — Website Dashboard sheet API
 *
 * Ye script Master Sheet ke andar chalega (Extensions > Apps Script).
 * Sheet tab ka naam: "Website Dashboard"
 * Columns: A = Company Name | B = Category | C = Email Sent Date | D = Reply | E = Follow-up Date | F = Status
 *
 * OWNER_CODE: khaali rakhein to koi code nahi maangega.
 * Apna code rakhna ho to niche quotes me likhein, jaise: var OWNER_CODE = '2468';
 */
var OWNER_CODE = '';
var SHEET_NAME = 'Website Dashboard';

function doGet() {
  var out = [];
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sh) {
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (String(r[0] || '').trim() === '') continue;
      out.push({
        name: String(r[0]).trim(),
        category: String(r[1] || '').trim(),
        emailDate: dateStr(r[2]),
        reply: String(r[3] || 'Nahi').trim(),
        followupDate: dateStr(r[4]),
        status: String(r[5] || 'Baaki').trim()
      });
    }
  }
  return json({ ok: true, companies: out });
}

function doPost(e) {
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (OWNER_CODE && String(d.code || '') !== OWNER_CODE) {
      return json({ ok: false, error: 'Owner code galat hai.' });
    }
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sh) return json({ ok: false, error: 'Sheet tab "Website Dashboard" nahi mila.' });

    var name = String(d.name || '').trim();
    if (!name) return json({ ok: false, error: 'Company ka naam khaali hai.' });

    var values = sh.getDataRange().getValues();
    var rowIndex = -1;
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim().toLowerCase() === name.toLowerCase()) { rowIndex = i + 1; break; }
    }

    if (d.action === 'add') {
      if (rowIndex > 0) {
        return json({ ok: false, error: 'Ye company sheet me pehle se hai. Status badalne ke liye "Status Badliye" use karein.' });
      }
      sh.appendRow([
        name,
        String(d.category || ''),
        String(d.emailDate || ''),
        String(d.reply || 'Nahi'),
        String(d.followupDate || ''),
        String(d.status || 'Baaki')
      ]);
    } else if (d.action === 'update') {
      if (rowIndex < 0) return json({ ok: false, error: 'Ye company sheet me nahi mili.' });
      sh.getRange(rowIndex, 4).setValue(String(d.reply || 'Nahi'));
      sh.getRange(rowIndex, 5).setValue(String(d.followupDate || ''));
      sh.getRange(rowIndex, 6).setValue(String(d.status || 'Baaki'));
    } else {
      return json({ ok: false, error: 'Action galat hai.' });
    }

    SpreadsheetApp.flush();
    return json({ ok: true, message: 'Sheet me save ho gaya.' });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function dateStr(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd-MM-yyyy');
  }
  return String(v || '').trim();
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
