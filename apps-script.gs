// Boîte aux lettres des votes du mini-foot.
// À coller dans une Google Sheet : Extensions > Apps Script, puis Déployer > Application Web
// (Exécuter en tant que : moi ; Qui a accès : Tout le monde).

function doPost(e) {
  var d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false }); }
  var voter = String(d.voter || '').replace(/[,\n\r]/g, ' ').trim().slice(0, 30);
  var key = String(d.key || '').slice(0, 20);
  var order = (d.order || []).map(function (p) { return String(p).slice(0, 30); }).slice(0, 20);
  if (!voter || !key || order.length < 2) return out({ ok: false });
  sheet().appendRow([new Date(), key, voter, order.join(',')]);
  return out({ ok: true });
}

// Ne renvoie que les totaux et la liste des votants, jamais le classement de chacun.
function doGet(e) {
  var key = String((e.parameter && e.parameter.key) || '');
  var rows = sheet().getDataRange().getValues().slice(1).filter(function (r) { return String(r[1]) === key; });
  var last = {};
  rows.forEach(function (r) { last[String(r[2]).toLowerCase()] = r; });
  var pts = {}, cnt = {}, voters = [];
  Object.keys(last).forEach(function (k) {
    var r = last[k];
    voters.push(String(r[2]));
    var o = String(r[3]).split(',');
    o.forEach(function (p, i) { pts[p] = (pts[p] || 0) + o.length - i; cnt[p] = (cnt[p] || 0) + 1; });
  });
  return out({ ok: true, voters: voters, pts: pts, cnt: cnt });
}

function sheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName('Votes');
  if (!s) { s = ss.insertSheet('Votes'); s.appendRow(['Horodatage', 'Match', 'Votant', 'Classement']); }
  return s;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
