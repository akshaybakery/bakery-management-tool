/**
 * Nightly backup of the Akshay Bakery ERP database into your Google Drive. Free.
 *
 * Setup (once):
 *  1. Go to script.google.com → New project → paste this file → Save.
 *  2. Project Settings (gear) → Script Properties → add:
 *       ERP_URL     = https://akshay-erp.<your-subdomain>.workers.dev
 *       EXPORT_KEY  = the same EXPORT_KEY you set on the Cloudflare Worker
 *  3. Select setupNightlyBackup → Run → allow access. Done.
 *
 * Every night at about 2 AM a full copy (all tables, as JSON) is saved to the Drive folder
 * "Akshay ERP Backups". The last 30 copies are kept. Cloudflare also keeps 7 days of
 * point-in-time recovery ("Time Travel") on its side.
 */

var FOLDER_NAME = 'Akshay ERP Backups';
var KEEP = 30;

function setupNightlyBackup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'nightlyBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('nightlyBackup').timeBased().everyDays(1).atHour(2).create();
  nightlyBackup();
  Logger.log('Nightly backup scheduled. First backup saved to "' + FOLDER_NAME + '".');
}

function nightlyBackup() {
  var props = PropertiesService.getScriptProperties();
  var base = String(props.getProperty('ERP_URL') || '').replace(/\/+$/, '');
  var key = props.getProperty('EXPORT_KEY');
  if (!base || !key) throw new Error('Set ERP_URL and EXPORT_KEY in Script Properties first.');

  var tables = call_(base + '/api/admin/export', key).tables;
  var dump = { exported_at: new Date().toISOString(), tables: {} };
  var counts = [];
  tables.forEach(function (t) {
    var rows = [];
    var after = 0;
    for (var page = 0; page < 500; page++) {
      var res = call_(base + '/api/admin/export?table=' + encodeURIComponent(t) + '&after=' + after, key);
      rows = rows.concat(res.rows);
      if (res.next === null || res.next === undefined) break;
      after = res.next;
    }
    dump.tables[t] = rows;
    counts.push(t + ': ' + rows.length);
  });

  var folders = DriveApp.getFoldersByName(FOLDER_NAME);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_NAME);
  var stamp = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd_HHmm');
  folder.createFile('akshay-erp-' + stamp + '.json', JSON.stringify(dump), MimeType.PLAIN_TEXT);

  var files = [];
  var it = folder.getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  for (var i = KEEP; i < files.length; i++) files[i].setTrashed(true);
  Logger.log('Backup saved. ' + counts.join(', '));
}

function call_(url, key) {
  var res = UrlFetchApp.fetch(url, { headers: { 'x-export-key': key }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) {
    throw new Error('Backup failed (' + res.getResponseCode() + '): ' + res.getContentText().slice(0, 300));
  }
  return JSON.parse(res.getContentText());
}
