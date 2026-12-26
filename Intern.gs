/**
 * Dora Link Solutions — Internship Training Center register (Google Sheets + Apps Script)
 * Receives applications from intern.html, stores them in a styled register,
 * saves the applicant's documents in a private Drive folder and keeps a live
 * marketing & admissions dashboard. The spreadsheet is created on first run.
 */
const REG  = 'المتقدمون للامتياز';
const DASH = 'لوحة المتابعة';
const FOLDER_NAME = 'Dora Link Solutions — مستندات متقدمي الامتياز';
const BOOK_NAME = 'Dora Link Solutions — تسجيل برنامج الامتياز';
const STATUSES = ['جديد', 'تم التواصل', 'مستندات ناقصة', 'مقابلة', 'مقبول', 'تم التسجيل', 'مرفوض', 'انسحب'];
const HEAD_ROW = 3, FIRST = 4;
const C = { navy: '#0b1f4d', blue: '#1d4ed8', sky: '#3b82f6', orange: '#ff7a1a', teal: '#0f766e', violet: '#6d28d9', slate: '#475569', head: '#e8eefc', ink: '#0b1530', band: '#f6f8fd', line: '#d6deec' };

// key, header, width, group
const COLS = [
  ['date', 'تاريخ التسجيل', 135, 'الطلب'], ['ref', 'رقم الطلب', 125, 'الطلب'], ['status', 'الحالة', 125, 'الطلب'], ['nameAr', 'الاسم (عربي)', 190, 'الطلب'],
  ['nameEn', 'الاسم (إنجليزي)', 190, 'البيانات الشخصية'], ['gender', 'الجنس', 70, 'البيانات الشخصية'], ['nationality', 'الجنسية', 110, 'البيانات الشخصية'],
  ['idType', 'نوع الإثبات', 100, 'البيانات الشخصية'], ['idNo', 'رقم الهوية / الإقامة / الحدود', 130, 'البيانات الشخصية'], ['dob', 'تاريخ الميلاد', 105, 'البيانات الشخصية'], ['age', 'العمر', 60, 'البيانات الشخصية'],
  ['mobile', 'الجوال', 120, 'البيانات الشخصية'], ['whatsapp', 'واتساب', 120, 'البيانات الشخصية'], ['email', 'البريد الإلكتروني', 190, 'البيانات الشخصية'], ['city', 'المدينة', 95, 'البيانات الشخصية'],
  ['specialty', 'التخصص', 160, 'البيانات الأكاديمية'], ['university', 'الجامعة / الكلية', 190, 'البيانات الأكاديمية'], ['uniLocation', 'مكان الجامعة', 100, 'البيانات الأكاديمية'],
  ['acadStatus', 'الوضع الأكاديمي', 150, 'البيانات الأكاديمية'], ['gradYear', 'سنة التخرج', 80, 'البيانات الأكاديمية'], ['gpa', 'المعدل', 85, 'البيانات الأكاديمية'],
  ['scfhs', 'رقم التصنيف (الهيئة)', 130, 'البيانات الأكاديمية'], ['equivalence', 'معادلة الشهادة', 110, 'البيانات الأكاديمية'],
  ['startMonth', 'بداية التدريب', 100, 'التدريب'], ['duration', 'مدة التدريب', 125, 'التدريب'], ['rotations', 'الأقسام المفضلة', 220, 'التدريب'],
  ['source', 'عرفنا عن طريق', 120, 'التسويق'], ['refCode', 'كود الإحالة', 100, 'التسويق'], ['utmSource', 'utm_source', 100, 'التسويق'], ['utmMedium', 'utm_medium', 95, 'التسويق'], ['utmCampaign', 'utm_campaign', 120, 'التسويق'],
  ['photo', 'الصورة الشخصية', 90, 'المرفقات'], ['idDoc', 'الهوية / التأشيرة', 95, 'المرفقات'], ['transcript', 'السجل الأكاديمي', 95, 'المرفقات'],
  ['uniLetter', 'خطاب الجامعة', 90, 'المرفقات'], ['cv', 'السيرة الذاتية', 90, 'المرفقات'], ['bls', 'شهادة BLS', 85, 'المرفقات'],
  ['notes', 'ملاحظات المتقدم', 230, 'المتابعة'], ['duplicate', 'مكرر؟', 70, 'المتابعة'], ['interview', 'موعد المقابلة', 120, 'المتابعة'], ['adminNotes', 'ملاحظاتك الداخلية', 230, 'المتابعة'],
];
const GROUP_COLORS = { 'الطلب': C.navy, 'البيانات الشخصية': C.blue, 'البيانات الأكاديمية': C.orange, 'التدريب': C.teal, 'التسويق': C.violet, 'المرفقات': C.sky, 'المتابعة': C.slate };
const col = k => COLS.findIndex(c => c[0] === k) + 1;
const L = k => { let n = col(k), s = ''; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
const N = COLS.length;

function ss_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create(BOOK_NAME);
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

/** Run once from the editor: creates the spreadsheet, the register, the dashboard and the Drive folder. */
function setup() {
  const ss = ss_();
  ss.setSpreadsheetTimeZone('Asia/Riyadh');
  ss.rename(BOOK_NAME);
  const sh = ss.getSheetByName(REG) || ss.insertSheet(REG, 0);
  const rows = Math.max(sh.getMaxRows(), 2000);
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  if (sh.getMaxColumns() < N) sh.insertColumnsAfter(sh.getMaxColumns(), N - sh.getMaxColumns());
  if (sh.getMaxColumns() > N) sh.deleteColumns(N + 1, sh.getMaxColumns() - N);
  sh.setRightToLeft(true);
  sh.getRange(1, 1, 3, N).breakApart();
  sh.getRange(1, 1, rows, N).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle');

  sh.getRange(1, 1, 1, N).setBackground(C.navy);
  sh.getRange(1, 1).setValue('Dora Link Solutions  |  سجل المتقدمين لبرنامج الامتياز  —  Internship Applications').setFontColor('#ffffff').setFontSize(15).setFontWeight('bold').setHorizontalAlignment('right');
  sh.setRowHeight(1, 46);
  let start = 1;
  for (let i = 1; i <= N; i++) {
    const g = COLS[i - 1][3];
    if (i === N || COLS[i][3] !== g) {
      sh.getRange(2, start, 1, i - start + 1).merge().setValue(g)
        .setBackground(GROUP_COLORS[g]).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
      start = i + 1;
    }
  }
  sh.setRowHeight(2, 26);
  sh.getRange(HEAD_ROW, 1, 1, N).setValues([COLS.map(c => c[1])]).setBackground(C.head).setFontColor(C.ink)
    .setFontWeight('bold').setHorizontalAlignment('center').setWrap(true)
    .setBorder(true, true, true, true, true, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(HEAD_ROW, 1, 1, N).setBorder(null, null, true, null, null, null, C.orange, SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setRowHeight(HEAD_ROW, 40);
  COLS.forEach((c, i) => sh.setColumnWidth(i + 1, c[2]));
  sh.setFrozenRows(HEAD_ROW);
  sh.setFrozenColumns(col('nameAr'));

  const n = rows - FIRST + 1;
  const R = k => sh.getRange(FIRST, col(k), n, 1);
  sh.getRange(FIRST, 1, n, N).setHorizontalAlignment('center').setBorder(null, null, null, null, true, true, '#edf1f8', SpreadsheetApp.BorderStyle.SOLID);
  ['nameAr', 'nameEn', 'university', 'rotations', 'notes', 'adminNotes', 'email'].forEach(k => R(k).setHorizontalAlignment('right'));
  ['notes', 'adminNotes', 'rotations'].forEach(k => R(k).setWrap(true));
  R('date').setNumberFormat('yyyy-mm-dd  hh:mm');
  R('dob').setNumberFormat('yyyy-mm-dd');
  R('interview').setNumberFormat('yyyy-mm-dd  hh:mm');
  R('age').setNumberFormat('0');
  R('ref').setFontWeight('bold').setFontColor(C.blue);
  R('nameAr').setFontWeight('bold');
  sh.setRowHeightsForced(FIRST, n, 30);

  sh.getBandings().forEach(b => b.remove());
  sh.getRange(FIRST, 1, n, N).applyRowBanding(SpreadsheetApp.BandingTheme.BLUE, false, false).setFirstRowColor('#ffffff').setSecondRowColor(C.band);

  R('status').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build()).setFontWeight('bold');
  R('interview').setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true).build());

  const rule = () => SpreadsheetApp.newConditionalFormatRule();
  const st = { 'جديد': ['#dbe7ff', '#1d4ed8'], 'تم التواصل': ['#ede9fe', '#6d28d9'], 'مستندات ناقصة': ['#fef3c7', '#b45309'], 'مقابلة': ['#fff1e0', '#c2410c'],
    'مقبول': ['#dcfce7', '#15803d'], 'تم التسجيل': ['#15803d', '#ffffff'], 'مرفوض': ['#fde2e2', '#b91c1c'], 'انسحب': ['#e2e8f0', '#475569'] };
  const rules = Object.keys(st).map(s => rule().whenTextEqualTo(s).setBackground(st[s][0]).setFontColor(st[s][1]).setRanges([R('status')]).build());
  rules.push(rule().whenTextEqualTo('نعم').setBackground('#fde2e2').setFontColor('#b91c1c').setBold(true).setRanges([R('duplicate')]).build());
  rules.push(rule().whenTextEqualTo('—').setFontColor('#b91c1c').setRanges([R('photo'), R('idDoc'), R('transcript')]).build());
  sh.setConditionalFormatRules(rules);

  if (sh.getFilter()) sh.getFilter().remove();
  sh.getRange(HEAD_ROW, 1, rows - HEAD_ROW + 1, N).createFilter();

  buildDashboard_(ss);
  ss.getSheets().forEach(s => { if (s.getName() !== REG && s.getName() !== DASH && s.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(s); });
  ss.setActiveSheet(ss.getSheetByName(DASH));
  getFolder_();
  SpreadsheetApp.flush();
  Logger.log('Sheet: ' + ss.getUrl());
}

function buildDashboard_(ss) {
  let d = ss.getSheetByName(DASH);
  if (d) { d.getCharts().forEach(c => d.removeChart(c)); d.clear(); d.clearConditionalFormatRules(); }
  else d = ss.insertSheet(DASH, 0);
  d.setRightToLeft(true); d.setHiddenGridlines(true);
  if (d.getMaxColumns() < 14) d.insertColumnsAfter(d.getMaxColumns(), 14 - d.getMaxColumns());
  d.getRange('A1:N80').setFontFamily('Arial').setVerticalAlignment('middle');
  [16, 170, 16, 150, 16, 190, 16, 150, 16, 190, 16, 150, 16, 16].forEach((w, i) => d.setColumnWidth(i + 1, w));
  const ref = k => `'${REG}'!${L(k)}${FIRST}:${L(k)}`;

  d.getRange('A1:N1').merge().setValue('Dora Link Solutions  |  لوحة متابعة تسجيل الامتياز').setBackground(C.navy).setFontColor('#fff').setFontSize(16).setFontWeight('bold').setHorizontalAlignment('right');
  d.setRowHeight(1, 50);
  d.getRange('A2:N2').merge().setFormula('="آخر تحديث: "&TEXT(NOW(),"yyyy-mm-dd hh:mm")').setFontColor('#8592ad').setFontSize(9).setHorizontalAlignment('right');

  const kpis = [
    ['إجمالي المسجلين', `=COUNTA(${ref('ref')})`, C.navy],
    ['اليوم', `=COUNTIFS(${ref('date')},">="&TODAY())`, C.orange],
    ['آخر 7 أيام', `=COUNTIFS(${ref('date')},">="&(TODAY()-7))`, C.blue],
    ['مستندات ناقصة', `=COUNTIF(${ref('status')},"مستندات ناقصة")`, '#b45309'],
    ['مقبول / تم التسجيل', `=COUNTIF(${ref('status')},"مقبول")+COUNTIF(${ref('status')},"تم التسجيل")`, '#15803d'],
    ['نسبة التحويل', `=IFERROR(COUNTIF(${ref('status')},"تم التسجيل")/COUNTA(${ref('ref')}),0)`, C.violet],
  ];
  kpis.forEach(([lab, f, color], i) => {
    const c = 2 + i * 2;
    d.getRange(4, c).setValue(lab).setFontColor('#56617b').setFontSize(9).setFontWeight('bold').setHorizontalAlignment('center').setBackground('#ffffff');
    d.getRange(5, c).setFormula(f).setFontColor(color).setFontSize(26).setFontWeight('bold').setHorizontalAlignment('center').setBackground('#ffffff');
    d.getRange(6, c).setBackground(color);
    d.getRange(4, c, 3, 1).setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  });
  d.getRange(5, 12).setNumberFormat('0%');
  d.setRowHeight(3, 12); d.setRowHeight(4, 26); d.setRowHeight(5, 52); d.setRowHeight(6, 4); d.setRowHeight(7, 18);

  const title = (a1, t, color) => d.getRange(a1).merge().setValue(t).setBackground(color || C.blue).setFontColor('#fff').setFontWeight('bold').setHorizontalAlignment('right');
  const head = (a1, vals) => d.getRange(a1).setValues([vals]).setBackground(C.head).setFontWeight('bold').setHorizontalAlignment('center');
  const q = k => `=IFERROR(QUERY(${ref(k)},"select Col1, count(Col1) where Col1 is not null and Col1 <> '' group by Col1 order by count(Col1) desc label count(Col1) ''",0),"—")`;

  title('B8:D8', 'حسب الحالة');
  head('B9:D9', ['الحالة', 'العدد', 'النسبة']);
  STATUSES.forEach((s, i) => {
    const r = 10 + i;
    d.getRange(r, 2).setValue(s).setHorizontalAlignment('center');
    d.getRange(r, 3).setFormula(`=COUNTIF(${ref('status')},B${r})`).setHorizontalAlignment('center').setFontWeight('bold');
    d.getRange(r, 4).setFormula(`=IFERROR(C${r}/SUM($C$10:$C$17),0)`).setNumberFormat('0%').setHorizontalAlignment('center');
  });
  d.getRange('B9:D17').setBorder(true, true, true, true, true, true, C.line, SpreadsheetApp.BorderStyle.SOLID);

  title('F8:H8', 'مصادر التسجيل (التسويق)', C.violet);
  head('F9:G9', ['المصدر', 'العدد']);
  d.getRange('F10').setFormula(q('source'));
  title('J8:L8', 'حسب التخصص', C.orange);
  head('J9:K9', ['التخصص', 'العدد']);
  d.getRange('J10').setFormula(q('specialty'));

  title('B21:D21', 'أكواد الإحالة / الحملات', C.teal);
  head('B22:C22', ['الكود', 'العدد']);
  d.getRange('B23').setFormula(q('refCode'));
  title('F21:H21', 'حسب الجامعة', C.sky);
  head('F22:G22', ['الجامعة', 'العدد']);
  d.getRange('F23').setFormula(q('university'));
  title('J21:L21', 'التسجيل اليومي (آخر 30 يوم)', C.navy);
  head('J22:K22', ['اليوم', 'العدد']);
  d.getRange('J23').setFormula(`=IFERROR(QUERY(ARRAYFORMULA(IF(${ref('date')}="","",INT(${ref('date')}))),"select Col1, count(Col1) where Col1 >= "&(TODAY()-30)&" group by Col1 order by Col1 label count(Col1) ''",0),"—")`);
  d.getRange('J23:J60').setNumberFormat('yyyy-mm-dd');
  ['B10:D40', 'F10:G60', 'J10:K60', 'B23:C60'].forEach(a => d.getRange(a).setHorizontalAlignment('center'));

  d.insertChart(d.newChart().asBarChart().addRange(d.getRange('F10:G20')).setPosition(42, 2, 0, 0)
    .setOption('title', 'أكثر مصادر التسجيل').setOption('legend', { position: 'none' }).setOption('colors', ['#6d28d9'])
    .setOption('width', 470).setOption('height', 300).build());
  d.insertChart(d.newChart().asPieChart().addRange(d.getRange('J10:K22')).setPosition(42, 6, 0, 0)
    .setOption('title', 'توزيع المسجلين حسب التخصص').setOption('pieHole', 0.55).setOption('legend', { position: 'right' })
    .setOption('width', 470).setOption('height', 300).build());
  d.insertChart(d.newChart().asColumnChart().addRange(d.getRange('J23:K53')).setPosition(42, 10, 0, 0)
    .setOption('title', 'التسجيل اليومي').setOption('legend', { position: 'none' }).setOption('colors', ['#ff7a1a'])
    .setOption('width', 470).setOption('height', 300).build());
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
  if (!obj || !obj.data) return '—';
  const type = obj.type || 'application/octet-stream';
  if (!/^(image\/|application\/pdf)/.test(type)) return '—';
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
    if (!d.nameAr || !d.mobile || !/^[1-4]\d{9}$/.test(d.idNo || '') || !d.photo || !d.idDoc || !d.transcript) return json_({ ok: false, error: 'missing fields' });

    const ss = ss_();
    let sh = ss.getSheetByName(REG);
    if (!sh) { setup(); sh = ss.getSheetByName(REG); }

    const now = new Date();
    const ref = 'IN-' + Utilities.formatDate(now, 'Asia/Riyadh', 'yyMMdd') + '-' + Math.floor(1000 + Math.random() * 9000);
    const sub = getFolder_().createFolder(ref + ' — ' + clean_(d.nameAr));

    const refs = sh.getRange(FIRST, col('ref'), sh.getMaxRows() - FIRST + 1, 1).getValues();
    let row = FIRST; while (row - FIRST < refs.length && refs[row - FIRST][0] !== '') row++;
    const ids = row > FIRST ? sh.getRange(FIRST, col('idNo'), row - FIRST, 1).getValues().flat().map(String) : [];
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);

    const v = {
      date: now, ref, status: 'جديد', nameAr: clean_(d.nameAr), nameEn: clean_(d.nameEn), gender: clean_(d.gender), nationality: clean_(d.nationality),
      idType: clean_(d.idType), idNo: "'" + d.idNo, dob: toDate_(d.dob), age: `=IF(${L('dob')}${row}="","",DATEDIF(${L('dob')}${row},TODAY(),"Y"))`,
      mobile: phone_(d.mobile), whatsapp: phone_(d.whatsapp || d.mobile), email: clean_(d.email), city: clean_(d.city),
      specialty: clean_(d.specialty), university: clean_(d.university), uniLocation: clean_(d.uniLocation), acadStatus: clean_(d.acadStatus),
      gradYear: clean_(d.gradYear), gpa: clean_(d.gpa), scfhs: clean_(d.scfhs), equivalence: clean_(d.equivalence),
      startMonth: clean_(d.startMonth), duration: clean_(d.duration), rotations: clean_(d.rotations),
      source: clean_(d.source), refCode: clean_(d.refCode), utmSource: clean_(d.utmSource), utmMedium: clean_(d.utmMedium), utmCampaign: clean_(d.utmCampaign),
      photo: saveFile_(sub, d.photo, 'photo'), idDoc: saveFile_(sub, d.idDoc, 'id'), transcript: saveFile_(sub, d.transcript, 'transcript'),
      uniLetter: saveFile_(sub, d.uniLetter, 'university-letter'), cv: saveFile_(sub, d.cv, 'cv'), bls: saveFile_(sub, d.bls, 'bls'),
      notes: clean_(d.notes), duplicate: ids.includes(String(d.idNo)) ? 'نعم' : '', interview: '', adminNotes: '',
    };
    sh.getRange(row, 1, 1, N).setValues([COLS.map(c => v[c[0]])]);
    return json_({ ok: true, ref });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return json_({ ok: true, service: 'dora-internship' }); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
