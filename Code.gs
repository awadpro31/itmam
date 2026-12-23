/**
 * Dora Link Solutions — Recruitment register (Google Sheets + Apps Script)
 * Receives applications from join.html, stores them in a styled register,
 * saves Iqama photo / personal photo / CV in a private Drive folder,
 * and keeps a live dashboard. Only the owner of this Sheet & Drive sees the data.
 */
const REG  = 'المتقدمون';
const DASH = 'لوحة المتابعة';
const FOLDER_NAME = 'Dora Link Solutions — مرفقات المتقدمين';
const STATUSES = ['جديد', 'تم التواصل', 'مقابلة', 'مقبول', 'تم التوظيف', 'مرفوض'];
const HEAD_ROW = 3, FIRST = 4;
const C = { navy: '#0b1f4d', blue: '#1d4ed8', blue2: '#2563eb', sky: '#3b82f6', orange: '#ff7a1a', slate: '#475569', head: '#e8eefc', ink: '#0b1530', band: '#f6f8fd', line: '#d6deec' };

// key, header, width, group
const COLS = [
  ['date', 'تاريخ التسجيل', 135, 'الطلب'], ['ref', 'رقم الطلب', 125, 'الطلب'], ['status', 'الحالة', 120, 'الطلب'],
  ['name', 'الاسم الكامل', 190, 'الطلب'], ['nationality', 'الجنسية', 140, 'البيانات الشخصية'], ['gender', 'الجنس', 70, 'البيانات الشخصية'],
  ['dob', 'تاريخ الميلاد', 105, 'البيانات الشخصية'], ['mobile', 'الجوال', 125, 'البيانات الشخصية'], ['whatsapp', 'واتساب', 125, 'البيانات الشخصية'], ['city', 'المدينة', 100, 'البيانات الشخصية'],
  ['profession', 'المهنة المطلوبة', 175, 'الإقامة والعمل'], ['iqamaProfession', 'المهنة في الإقامة', 130, 'الإقامة والعمل'], ['iqama', 'رقم الإقامة', 115, 'الإقامة والعمل'],
  ['iqamaExpiry', 'انتهاء الإقامة', 110, 'الإقامة والعمل'], ['daysLeft', 'متبقي (يوم)', 90, 'الإقامة والعمل'], ['transferable', 'نقل الكفالة', 90, 'الإقامة والعمل'],
  ['experience', 'الخبرة', 105, 'الإقامة والعمل'], ['salary', 'الراتب المتوقع', 105, 'الإقامة والعمل'], ['license', 'رخصة القيادة', 110, 'الإقامة والعمل'], ['languages', 'اللغات', 150, 'الإقامة والعمل'],
  ['iqamaPhoto', 'صورة الإقامة', 90, 'المرفقات'], ['photo', 'الصورة الشخصية', 95, 'المرفقات'], ['cv', 'السيرة / الشهادات', 100, 'المرفقات'],
  ['notes', 'ملاحظات المتقدم', 230, 'المتابعة'], ['duplicate', 'مكرر؟', 70, 'المتابعة'], ['adminNotes', 'ملاحظاتك الداخلية', 230, 'المتابعة'],
];
const GROUP_COLORS = { 'الطلب': C.navy, 'البيانات الشخصية': C.blue, 'الإقامة والعمل': C.orange, 'المرفقات': C.sky, 'المتابعة': C.slate };
const col = k => COLS.findIndex(c => c[0] === k) + 1;
const L = k => { let n = col(k), s = ''; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
const N = COLS.length;
const SHEET_ID = '1ZXGyeKyUFwYYSzos0OhQNBjR-gL36JD3eO0RUestgL0';
const ss_ = () => SpreadsheetApp.getActive() || SpreadsheetApp.openById(SHEET_ID);

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Dora').addItem('إعادة تنسيق الشيت ولوحة المتابعة', 'setup').addToUi();
}

/** Run once from the editor: builds the register, the dashboard and the Drive folder. */
function setup() {
  const ss = ss_();
  ss.setSpreadsheetTimeZone('Asia/Riyadh');
  ss.rename('Dora Link Solutions — سجل المتقدمين للعمل');
  const sh = ss.getSheetByName(REG) || ss.insertSheet(REG, 0);
  const rows = Math.max(sh.getMaxRows(), 2000);
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  if (sh.getMaxColumns() > N) sh.deleteColumns(N + 1, sh.getMaxColumns() - N);
  sh.setRightToLeft(true);
  sh.getRange(1, 1, 3, sh.getMaxColumns()).breakApart();
  sh.getRange(1, 1, rows, N).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle');

  // Row 1 — banner
  sh.getRange(1, 1, 1, N).setBackground(C.navy);
  sh.getRange(1, 1).setValue('Dora Link Solutions  |  سجل المتقدمين للعمل  —  Recruitment Register').setFontColor('#ffffff').setFontSize(15).setFontWeight('bold').setHorizontalAlignment('right');
  sh.setRowHeight(1, 46);
  // Row 2 — group bands
  let start = 1;
  for (let i = 1; i <= N; i++) {
    const g = COLS[i - 1][3];
    if (i === N || COLS[i][3] !== g) {
      sh.getRange(2, start, 1, i - start + 1).breakApart().merge().setValue(g)
        .setBackground(GROUP_COLORS[g]).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
      start = i + 1;
    }
  }
  sh.setRowHeight(2, 26);
  // Row 3 — headers
  sh.getRange(HEAD_ROW, 1, 1, N).setValues([COLS.map(c => c[1])]).setBackground(C.head).setFontColor(C.ink)
    .setFontWeight('bold').setHorizontalAlignment('center').setWrap(true)
    .setBorder(true, true, true, true, true, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(HEAD_ROW, 1, 1, N).setBorder(null, null, true, null, null, null, C.orange, SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setRowHeight(HEAD_ROW, 40);
  COLS.forEach((c, i) => sh.setColumnWidth(i + 1, c[2]));
  sh.setFrozenRows(HEAD_ROW);
  sh.setFrozenColumns(col('name'));

  // Data area
  const data = sh.getRange(FIRST, 1, rows - FIRST + 1, N);
  data.setHorizontalAlignment('center').setBorder(null, null, null, null, true, true, '#edf1f8', SpreadsheetApp.BorderStyle.SOLID);
  ['name', 'profession', 'notes', 'adminNotes', 'languages'].forEach(k => sh.getRange(FIRST, col(k), rows - FIRST + 1, 1).setHorizontalAlignment('right'));
  ['notes', 'adminNotes'].forEach(k => sh.getRange(FIRST, col(k), rows - FIRST + 1, 1).setWrap(true));
  sh.getRange(FIRST, col('date'), rows, 1).setNumberFormat('yyyy-mm-dd  hh:mm');
  sh.getRange(FIRST, col('iqamaExpiry'), rows, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(FIRST, col('dob'), rows, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(FIRST, col('salary'), rows, 1).setNumberFormat('#,##0 "ر.س"');
  sh.getRange(FIRST, col('daysLeft'), rows, 1).setNumberFormat('0');
  sh.getRange(FIRST, col('ref'), rows, 1).setFontWeight('bold').setFontColor(C.blue);
  sh.getRange(FIRST, col('name'), rows, 1).setFontWeight('bold');
  sh.setRowHeightsForced(FIRST, rows - FIRST + 1, 30);

  sh.getBandings().forEach(b => b.remove());
  sh.getRange(FIRST, 1, rows - FIRST + 1, N).applyRowBanding(SpreadsheetApp.BandingTheme.BLUE, false, false)
    .setFirstRowColor('#ffffff').setSecondRowColor(C.band);

  // Status dropdown
  sh.getRange(FIRST, col('status'), rows - FIRST + 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build()).setFontWeight('bold');

  // Conditional formats
  const R = k => sh.getRange(FIRST, col(k), rows - FIRST + 1, 1);
  const rule = () => SpreadsheetApp.newConditionalFormatRule();
  const st = { 'جديد': ['#dbe7ff', '#1d4ed8'], 'تم التواصل': ['#ede9fe', '#6d28d9'], 'مقابلة': ['#fff1e0', '#c2410c'], 'مقبول': ['#dcfce7', '#15803d'], 'تم التوظيف': ['#15803d', '#ffffff'], 'مرفوض': ['#fde2e2', '#b91c1c'] };
  const rules = Object.keys(st).map(s => rule().whenTextEqualTo(s).setBackground(st[s][0]).setFontColor(st[s][1]).setRanges([R('status')]).build());
  rules.push(rule().whenNumberLessThan(0).setBackground('#fde2e2').setFontColor('#b91c1c').setBold(true).setRanges([R('daysLeft')]).build());
  rules.push(rule().whenNumberBetween(0, 30).setBackground('#fff1e0').setFontColor('#c2410c').setBold(true).setRanges([R('daysLeft')]).build());
  rules.push(rule().whenNumberBetween(31, 90).setBackground('#fefce8').setFontColor('#a16207').setRanges([R('daysLeft')]).build());
  rules.push(rule().whenNumberGreaterThan(90).setFontColor('#15803d').setRanges([R('daysLeft')]).build());
  rules.push(rule().whenTextEqualTo('نعم').setBackground('#fde2e2').setFontColor('#b91c1c').setBold(true).setRanges([R('duplicate')]).build());
  sh.setConditionalFormatRules(rules);

  if (sh.getFilter()) sh.getFilter().remove();
  sh.getRange(HEAD_ROW, 1, rows - HEAD_ROW + 1, N).createFilter();

  buildDashboard_(ss);
  ['Sheet1', 'ورقة1', 'الورقة1'].forEach(n => { const s = ss.getSheetByName(n); if (s && ss.getSheets().length > 2 && s.getLastRow() === 0) ss.deleteSheet(s); });
  ss.setActiveSheet(ss.getSheetByName(DASH));
  getFolder_();
  SpreadsheetApp.flush();
}

function buildDashboard_(ss) {
  let d = ss.getSheetByName(DASH);
  if (d) { d.getCharts().forEach(c => d.removeChart(c)); d.clear(); d.clearConditionalFormatRules(); }
  else d = ss.insertSheet(DASH, 0);
  d.setRightToLeft(true); d.setHiddenGridlines(true);
  if (d.getMaxColumns() < 14) d.insertColumnsAfter(d.getMaxColumns(), 14 - d.getMaxColumns());
  d.getRange('A1:N60').setFontFamily('Arial').setVerticalAlignment('middle');
  [16, 150, 16, 150, 16, 150, 16, 150, 16, 150, 16, 150, 16, 16].forEach((w, i) => d.setColumnWidth(i + 1, w));
  const ref = k => `'${REG}'!${L(k)}${FIRST}:${L(k)}`;

  d.getRange('A1:N1').merge().setValue('Dora Link Solutions  |  لوحة متابعة التوظيف').setBackground(C.navy).setFontColor('#fff').setFontSize(16).setFontWeight('bold').setHorizontalAlignment('right');
  d.setRowHeight(1, 50);
  d.getRange('A2:N2').merge().setFormula('="آخر تحديث: "&TEXT(NOW(),"yyyy-mm-dd hh:mm")').setFontColor('#8592ad').setFontSize(9).setHorizontalAlignment('right');

  const kpis = [
    ['إجمالي المتقدمين', `=COUNTA(${ref('ref')})`, C.navy],
    ['جدد آخر 7 أيام', `=COUNTIFS(${ref('date')},">="&(TODAY()-7))`, C.blue],
    ['قيد المتابعة', `=COUNTIF(${ref('status')},"تم التواصل")+COUNTIF(${ref('status')},"مقابلة")`, '#6d28d9'],
    ['مقبول / تم التوظيف', `=COUNTIF(${ref('status')},"مقبول")+COUNTIF(${ref('status')},"تم التوظيف")`, '#15803d'],
    ['إقامات منتهية', `=COUNTIFS(${ref('daysLeft')},"<0")`, '#b91c1c'],
    ['تنتهي خلال 30 يوم', `=COUNTIFS(${ref('daysLeft')},">=0",${ref('daysLeft')},"<=30")`, C.orange],
  ];
  kpis.forEach(([lab, f, color], i) => {
    const c = 2 + i * 2;
    d.getRange(4, c).setValue(lab).setFontColor('#56617b').setFontSize(9).setFontWeight('bold').setHorizontalAlignment('center').setBackground('#ffffff');
    d.getRange(5, c).setFormula(f).setFontColor(color).setFontSize(26).setFontWeight('bold').setHorizontalAlignment('center').setBackground('#ffffff');
    d.getRange(6, c).setBackground(color);
    d.getRange(4, c, 3, 1).setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  });
  d.setRowHeight(3, 12); d.setRowHeight(4, 26); d.setRowHeight(5, 52); d.setRowHeight(6, 4); d.setRowHeight(7, 18);

  const title = (a1, t, color) => d.getRange(a1).merge().setValue(t).setBackground(color || C.blue).setFontColor('#fff').setFontWeight('bold').setHorizontalAlignment('right');
  const head = (a1, vals) => d.getRange(a1).setValues([vals]).setBackground(C.head).setFontWeight('bold').setHorizontalAlignment('center');

  // Status table (B..D)
  title('B8:D8', 'حسب الحالة');
  head('B9:D9', ['الحالة', 'العدد', 'النسبة']);
  STATUSES.forEach((s, i) => {
    const r = 10 + i;
    d.getRange(r, 2).setValue(s).setHorizontalAlignment('center');
    d.getRange(r, 3).setFormula(`=COUNTIF(${ref('status')},B${r})`).setHorizontalAlignment('center').setFontWeight('bold');
    d.getRange(r, 4).setFormula(`=IFERROR(C${r}/SUM($C$10:$C$15),0)`).setNumberFormat('0%').setHorizontalAlignment('center');
  });
  d.getRange('B9:D15').setBorder(true, true, true, true, true, true, C.line, SpreadsheetApp.BorderStyle.SOLID);

  // Profession (F..G) & Nationality (J..K) via QUERY
  title('F8:H8', 'حسب المهنة', C.orange);
  head('F9:G9', ['المهنة', 'العدد']);
  d.getRange('F10').setFormula(`=IFERROR(QUERY(${ref('profession')},"select Col1, count(Col1) where Col1 is not null group by Col1 order by count(Col1) desc label count(Col1) ''",0),"—")`);
  title('J8:L8', 'حسب الجنسية', C.sky);
  head('J9:K9', ['الجنسية', 'العدد']);
  d.getRange('J10').setFormula(`=IFERROR(QUERY(${ref('nationality')},"select Col1, count(Col1) where Col1 is not null group by Col1 order by count(Col1) desc label count(Col1) ''",0),"—")`);
  d.getRange('F10:G40').setHorizontalAlignment('center'); d.getRange('J10:K40').setHorizontalAlignment('center');
  d.setColumnWidth(6, 190); d.setColumnWidth(10, 170);

  // Expiring iqamas list
  title('B18:D18', 'إقامات منتهية أو تنتهي خلال 30 يوم', '#b91c1c');
  head('B19:D19', ['الاسم', 'الجوال', 'متبقي (يوم)']);
  d.getRange('B20').setFormula(`=IFERROR(SORT(FILTER({${ref('name')},${ref('mobile')},${ref('daysLeft')}},${ref('daysLeft')}<>"",${ref('daysLeft')}<=30),3,TRUE),"لا يوجد")`);
  d.getRange('B20:D45').setHorizontalAlignment('center');
  d.setColumnWidth(2, 170);

  // Charts
  d.insertChart(d.newChart().asPieChart().addRange(d.getRange('B9:C15')).setPosition(30, 6, 0, 0)
    .setOption('title', 'توزيع المتقدمين حسب الحالة').setOption('pieHole', 0.55).setOption('legend', { position: 'right' })
    .setOption('colors', ['#1d4ed8', '#6d28d9', '#ff7a1a', '#22c55e', '#15803d', '#ef4444']).setOption('width', 520).setOption('height', 300).build());
  d.insertChart(d.newChart().asBarChart().addRange(d.getRange('F10:G25')).setPosition(30, 10, 0, 0)
    .setOption('title', 'أكثر المهن طلباً').setOption('legend', { position: 'none' }).setOption('colors', ['#ff7a1a'])
    .setOption('width', 520).setOption('height', 300).build());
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
  const url = folder.createFile(Utilities.newBlob(Utilities.base64Decode(obj.data), type, name + ext)).getUrl();
  return '=HYPERLINK("' + url + '","🔗 فتح")';
}

const clean_ = v => String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, 1000);
const toDate_ = v => (/^\d{4}-\d{2}-\d{2}$/.test(v || '') ? new Date(v + 'T12:00:00') : '');
const phone_ = v => "'" + String(v || '').replace(/[^\d+]/g, '');

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return json_({ ok: true, ref: 'OK' });
    if (!d.name || !d.mobile || !/^2\d{9}$/.test(d.iqama || '') || !d.iqamaPhoto || !d.photo) return json_({ ok: false, error: 'missing fields' });

    const ss = ss_();
    let sh = ss.getSheetByName(REG);
    if (!sh) { setup(); sh = ss.getSheetByName(REG); }

    const now = new Date();
    const ref = 'DR-' + Utilities.formatDate(now, 'Asia/Riyadh', 'yyMMdd') + '-' + Math.floor(1000 + Math.random() * 9000);
    const sub = getFolder_().createFolder(ref + ' — ' + clean_(d.name));

    const refs = sh.getRange(FIRST, col('ref'), sh.getMaxRows() - FIRST + 1, 1).getValues();
    let row = FIRST; while (row - FIRST < refs.length && refs[row - FIRST][0] !== '') row++;
    const iqs = row > FIRST ? sh.getRange(FIRST, col('iqama'), row - FIRST, 1).getValues().flat().map(String) : [];
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);

    const v = {
      date: now, ref, status: 'جديد',
      name: clean_(d.name), nationality: clean_(d.nationality), gender: clean_(d.gender), dob: toDate_(d.dob),
      mobile: phone_(d.mobile), whatsapp: phone_(d.whatsapp || d.mobile), city: clean_(d.city),
      profession: clean_(d.profession), iqamaProfession: clean_(d.iqamaProfession), iqama: "'" + d.iqama,
      iqamaExpiry: toDate_(d.iqamaExpiry),
      daysLeft: `=IF(${L('iqamaExpiry')}${row}="","",INT(${L('iqamaExpiry')}${row}-TODAY()))`,
      transferable: clean_(d.transferable), experience: clean_(d.experience),
      salary: d.salary ? (Number(d.salary) || clean_(d.salary)) : '', license: clean_(d.license), languages: clean_(d.languages),
      iqamaPhoto: saveFile_(sub, d.iqamaPhoto, 'iqama'), photo: saveFile_(sub, d.photo, 'photo'), cv: saveFile_(sub, d.cv, 'cv'),
      notes: clean_(d.notes), duplicate: iqs.includes(String(d.iqama)) ? 'نعم' : '', adminNotes: '',
    };
    sh.getRange(row, 1, 1, N).setValues([COLS.map(c => v[c[0]])]);
    return json_({ ok: true, ref });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return json_({ ok: true, service: 'dora-recruitment' }); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
