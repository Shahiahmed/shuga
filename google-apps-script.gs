/**
 * Google Apps Script — принимает ответы гостей с сайта-приглашения,
 * записывает их в Google Таблицу и обновляет листы «Тізім» и «Статистика».
 * Инструкция по установке — в README.md.
 */

const SHEET_NAME = 'Жауаптар';
const NO = 'Келе алмаймын';
const ANSWERS = ['Келемін', 'Жұбайыммен келемін', NO];
const WINE = '#7d1d2a', GOLD = '#b8893a', CREAM = '#f3e6cf', GREY = '#9e9e9e';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(['Уақыты', 'Аты-жөні', 'Жауабы', 'Адам саны', 'Телефон', 'Тілегі']);
      sheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground(CREAM);
      sheet.setFrozenRows(1);
    }
    const p = (e && e.parameter) || {};
    const clean = v => String(v || '').slice(0, 1000).replace(/^[=+\-@]/, "'$&");
    sheet.appendRow([
      new Date(),
      clean(p.name),
      clean(p.attend),
      Number(p.guests) || 0,
      clean(p.phone),
      clean(p.wish)
    ]);
    try { refreshStats(); } catch (err) { console.error(err); }
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('OK');
}

/** Меню «📊 Той» в таблице — чтобы обновить вручную после удаления строк. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('📊 Той')
    .addItem('Статистиканы жаңарту', 'refreshStats')
    .addToUi();
}

/**
 * Запустите ОДИН РАЗ вручную (выбрать setupStats → «Выполнить»).
 * Создаёт листы «Тізім» и «Статистика» с графиками.
 */
function setupStats() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ---------- Лист «Тізім» ----------
  let list = ss.getSheetByName('Тізім');
  if (list) ss.deleteSheet(list);
  list = ss.insertSheet('Тізім');

  list.getRange('A1').setValue('✅ Келетін қонақтар');
  list.getRange('A2:D2').setValues([['Аты-жөні', 'Адам саны', 'Телефон', 'Тілегі']]);
  list.getRange('F1').setValue('❌ Келе алмайтындар');
  list.getRange('F2:H2').setValues([['Аты-жөні', 'Телефон', 'Тілегі']]);
  list.getRange('A1:H1').setFontWeight('bold').setFontSize(13).setFontColor(WINE);
  list.getRange('A2:D2').setFontWeight('bold').setBackground(CREAM);
  list.getRange('F2:H2').setFontWeight('bold').setBackground(CREAM);
  list.setFrozenRows(2);
  [220, 90, 140, 280, 30, 220, 140, 280].forEach((w, i) => list.setColumnWidth(i + 1, w));
  list.getRange('D:D').setWrap(true);
  list.getRange('H:H').setWrap(true);
  list.getRange('B:B').setHorizontalAlignment('center');

  // ---------- Лист «Статистика» ----------
  let st = ss.getSheetByName('Статистика');
  if (st) ss.deleteSheet(st);
  st = ss.insertSheet('Статистика');

  st.getRange('A1').setValue('📊 60 жас мерейтой — статистика')
    .setFontWeight('bold').setFontSize(15).setFontColor(WINE);
  st.getRange('A3:B3').setValues([['Көрсеткіш', 'Саны']]);
  st.getRange('A4:A7').setValues([
    ['Барлық жауап'], ['Келетін қонақтар (адам)'], ['Келетін отбасы / жауап'], ['Келе алмайтындар']
  ]);
  st.getRange('D3:F3').setValues([['Жауап', 'Жауап саны', 'Адам саны']]);
  st.getRange('D4:D6').setValues(ANSWERS.map(a => [a]));

  [st.getRange('A3:B3'), st.getRange('D3:F3')].forEach(r => r.setFontWeight('bold').setBackground(CREAM));
  st.getRange('B4:B7').setFontWeight('bold').setFontSize(13).setFontColor(WINE).setHorizontalAlignment('center');
  st.getRange('E4:F6').setHorizontalAlignment('center');
  [230, 80, 30, 200, 110, 110].forEach((w, i) => st.setColumnWidth(i + 1, w));

  refreshStats(); // сначала заполняем цифры, потом строим графики

  st.insertChart(st.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(st.getRange('D3:E6'))
    .setNumHeaders(1)
    .setPosition(9, 1, 0, 0)
    .setOption('title', 'Жауаптар')
    .setOption('pieHole', 0.45)
    .setOption('colors', [GOLD, WINE, GREY])
    .setOption('legend', { position: 'right' })
    .setOption('pieSliceText', 'value')
    .setOption('width', 460).setOption('height', 300)
    .build());

  st.insertChart(st.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(st.getRange('D3:D6'))
    .addRange(st.getRange('F3:F6'))
    .setNumHeaders(1)
    .setPosition(9, 4, 0, 0)
    .setOption('title', 'Адам саны')
    .setOption('colors', [WINE])
    .setOption('legend', { position: 'none' })
    .setOption('vAxis', { minValue: 0, format: '0' })
    .setOption('width', 460).setOption('height', 300)
    .build());

  ss.setActiveSheet(st);
}

/** Пересчитывает списки и статистику (вызывается сам при каждом ответе). */
function refreshStats() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheetByName(SHEET_NAME);
  const list = ss.getSheetByName('Тізім');
  const st = ss.getSheetByName('Статистика');
  if (!src || !list || !st) return;

  const last = src.getLastRow();
  const rows = last > 1
    ? src.getRange(2, 1, last - 1, 6).getValues().filter(r => String(r[1]).trim() !== '')
    : [];

  const byName = (a, b) => String(a[0]).localeCompare(String(b[0]), 'kk');
  const coming = rows.filter(r => r[2] !== NO)
    .map(r => [r[1], Number(r[3]) || 0, r[4], r[5]]).sort(byName);
  const notComing = rows.filter(r => r[2] === NO)
    .map(r => [r[1], r[4], r[5]]).sort(byName);

  // Тізім
  list.getRange('A3:D').clearContent().setFontWeight('normal').setFontColor(null);
  list.getRange('F3:H').clearContent();
  if (coming.length) list.getRange(3, 1, coming.length, 4).setValues(coming);
  else list.getRange('A3').setValue('Әзірге жоқ');
  if (notComing.length) list.getRange(3, 6, notComing.length, 3).setValues(notComing);
  else list.getRange('F3').setValue('Әзірге жоқ');
  if (coming.length) {
    const r = 3 + coming.length;
    list.getRange(r, 1, 1, 2).setValues([['Барлығы', coming.reduce((s, x) => s + x[1], 0)]])
      .setFontWeight('bold').setFontColor(WINE);
  }

  // Статистика
  const totalGuests = coming.reduce((s, x) => s + x[1], 0);
  st.getRange('B4:B7').setValues([[rows.length], [totalGuests], [coming.length], [notComing.length]]);
  st.getRange('E4:F6').setValues(ANSWERS.map(a => {
    const m = rows.filter(r => r[2] === a);
    return [m.length, m.reduce((s, r) => s + (Number(r[3]) || 0), 0)];
  }));
}
