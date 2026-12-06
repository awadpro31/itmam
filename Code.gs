/**
 * Dora Solutions — Recruitment form receiver
 * Saves every application from join.html into this Google Sheet,
 * and the Iqama photo / personal photo / CV into a private Google Drive folder.
 * Only the owner of this Sheet and Drive can see the data.
 */
const SHEET_NAME  = 'المتقدمون';
const FOLDER_NAME = 'Dora Solutions — مرفقات المتقدمين';
const STATUSES    = ['جديد', 'تم التواصل', 'مقابلة', 'مقبول', 'مرفوض', 'تم التوظيف'];

const COLS = [
  ['date',            'تاريخ التسجيل'],
  ['ref',             'رقم الطلب'],
  ['status',          'الحالة'],
  ['profession',      'المهنة'],
  ['name',            'الاسم الكامل'],
  ['nationality',     'الجنسية'],
  ['mobile',          'الجوال'],
  ['whatsapp',        'واتساب'],
  ['iqama',           'رقم الإقامة'],
  ['iqamaExpiry',     'انتهاء الإقامة'],
  ['daysLeft',        'الأيام المتبقية للإقامة'],
  ['iqamaProfession', 'المهنة في الإقامة'],
  ['transferable',    'قابل لنقل الكفالة'],
  ['experience',      'سنوات الخبرة'],
  ['salary',          'الراتب المتوقع (ريال)'],
  ['city',            'المدينة'],
  ['gender',          'الجنس'],
  ['dob',             'تاريخ الميلاد'],
  ['license',         'رخصة القيادة'],
  ['languages',       'اللغات'],
  ['iqamaPhoto',      'صورة الإقامة'],
  ['photo',           'الصورة الشخصية'],
  ['cv',              'السيرة / الشهادات'],
  ['notes',           'ملاحظات المتقدم'],
  ['duplicate',       'إقامة مكررة؟'],
  ['adminNotes',      'ملاحظاتك'],
];
const col = key => COLS.findIndex(c => c[0] === key) + 1;
const letter = key => String.fromCharCode(64 + col(key));

/** Run this once from the editor (▶ Run → setup) to prepare the sheet. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME, 0);
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map(c => c[1])])
    .setFontWeight('bold').setBackground('#0b1f4d').setFontColor('#ffffff')
    .setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(1, 42);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(0);
  sh.setRightToLeft(true);
  if (!sh.getFilter()) sh.getRange(1, 1, sh.getMaxRows(), COLS.length).createFilter();

  // Status dropdown
  sh.getRange(2, col('status'), sh.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build());

  // Iqama days-left colours: expired = red, under 30 days = orange
  const days = sh.getRange(2, col('daysLeft'), sh.getMaxRows() - 1, 1);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0)
      .setBackground('#fde2e2').setFontColor('#b91c1c').setRanges([days]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(0, 30)
      .setBackground('#fff1e0').setFontColor('#c2410c').setRanges([days]).build(),
  ]);
  [['date', 150], ['ref', 130], ['status', 110], ['profession', 180], ['name', 200], ['nationality', 150], ['notes', 260], ['adminNotes', 220]]
    .forEach(([k, w]) => sh.setColumnWidth(col(k), w));
  getFolder_();
  SpreadsheetApp.flush();
}

function getFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function saveFile_(folder, obj, name) {
  if (!obj || !obj.data) return '';
  const type = obj.type || 'application/octet-stream';
  if (!/^(image\/|application\/pdf)/.test(type)) return '';
  const ext = type === 'application/pdf' ? '.pdf' : '.jpg';
  const blob = Utilities.newBlob(Utilities.base64Decode(obj.data), type, name + ext);
  const url = folder.createFile(blob).getUrl();
  return '=HYPERLINK("' + url + '","فتح")';
}

const clean_ = v => String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, 1000);
const toDate_ = v => (/^\d{4}-\d{2}-\d{2}$/.test(v || '') ? new Date(v + 'T12:00:00') : '');

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return json_({ ok: true, ref: 'OK' });                 // spam trap
    if (!d.name || !d.mobile || !/^2\d{9}$/.test(d.iqama || '') || !d.iqamaPhoto || !d.photo)
      return json_({ ok: false, error: 'missing fields' });

    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) { setup(); sh = ss.getSheetByName(SHEET_NAME); }

    const now = new Date();
    const ref = 'DR-' + Utilities.formatDate(now, 'Asia/Riyadh', 'yyMMdd') + '-' + Math.floor(1000 + Math.random() * 9000);
    const sub = getFolder_().createFolder(ref + ' — ' + clean_(d.name));

    const last = sh.getLastRow();
    const existing = last > 1 ? sh.getRange(2, col('iqama'), last - 1, 1).getValues().flat().map(String) : [];
    const row = last + 1;

    const values = {
      date: now, ref: ref, status: 'جديد',
      profession: clean_(d.profession), name: clean_(d.name), nationality: clean_(d.nationality),
      mobile: "'" + String(d.mobile).replace(/[^\d+]/g, ''), whatsapp: "'" + String(d.whatsapp || d.mobile).replace(/[^\d+]/g, ''),
      iqama: "'" + d.iqama, iqamaExpiry: toDate_(d.iqamaExpiry),
      daysLeft: '=IF(' + letter('iqamaExpiry') + row + '="","",INT(' + letter('iqamaExpiry') + row + '-TODAY()))',
      iqamaProfession: clean_(d.iqamaProfession), transferable: clean_(d.transferable), experience: clean_(d.experience),
      salary: d.salary ? Number(d.salary) || clean_(d.salary) : '', city: clean_(d.city), gender: clean_(d.gender),
      dob: toDate_(d.dob), license: clean_(d.license), languages: clean_(d.languages),
      iqamaPhoto: saveFile_(sub, d.iqamaPhoto, 'iqama'),
      photo: saveFile_(sub, d.photo, 'photo'),
      cv: saveFile_(sub, d.cv, 'cv'),
      notes: clean_(d.notes),
      duplicate: existing.includes(String(d.iqama)) || existing.includes("'" + d.iqama) ? 'نعم' : '',
      adminNotes: '',
    };
    sh.getRange(row, 1, 1, COLS.length).setValues([COLS.map(c => values[c[0]])]);
    sh.getRange(row, col('date')).setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(row, col('iqamaExpiry')).setNumberFormat('yyyy-mm-dd');
    sh.getRange(row, col('dob')).setNumberFormat('yyyy-mm-dd');
    return json_({ ok: true, ref: ref });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return json_({ ok: true, service: 'dora-recruitment' }); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
