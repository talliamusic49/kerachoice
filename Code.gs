/**
 * Опрос No Frizz Home Care: приём анонимных ответов.
 * Пишет каждый ответ строкой в лист «Ответы» этой таблицы
 * и присылает письмо на EMAIL.
 */
const EMAIL = 'opros.ipr@gmail.com';
const SHEET = 'Ответы';
/** Таблица «Опрос No Frizz — ответы» на opros.ipr@gmail.com */
const SS_ID = '1oy9VGMv237PxXnvmq-5DSyzW9zQ7WLrDEBnMT4fiD0U';
function ss_() { return SpreadsheetApp.openById(SS_ID); }

const PRODUCTS = ['Smoothing Shampoo','Scalp Balance Shampoo','Keratin Care Conditioner','Weightless Conditioner','Smooth Finish',
  'Salt Off Shampoo','Wind & Wave Control','After Sun Rescue Mask','Sun Shield Spray','Sun Glow Body Butter','Tropic Breeze Body Mist',
  'Protein Care Mask','Lipid Care Mask'];

const COLS = [
  ['Дата', o => new Date()],
  ['ID ответа', o => o.id],
  ['Ссылка (сегмент)', o => o.seg],
  ['Кто', o => o.role],
  ['Как давно с нами', o => o.since],
  ...PRODUCTS.map(p => ['Статус: ' + p, o => (o.st || {})[p] || '']),
  ...PRODUCTS.map(p => ['Оценка: ' + p, o => (o.rt || {})[p] || '']),
  ['Любимое средство', o => o.fav],
  ['Чем нравится', o => o.favWhy],
  ['Не купили повторно', o => o.dis],
  ['Почему не купили', o => o.disWhy],
  ['Что мешает брать больше', o => o.bar],
  ['Барьеры своими словами', o => o.barTxt],
  ['Цена/качество', o => o.price],
  ['Surf в отопительный сезон', o => o.surf],
  ['Что поможет продавать (опт/салон)', o => o.help],
  ['Что говорят клиенты', o => o.said],
  ['Мастер рекомендует', o => o.mrec],
  ['Что мешает мастеру', o => o.mbar],
  ['Где покупает (розница)', o => o.where],
  ['Чего не хватает', o => o.miss],
  ['Чего не хватает: своё', o => o.missTxt],
  ['Упаковка, 1–5', o => o.pack],
  ['Упаковка: что изменить', o => o.packTxt],
  ['NPS 0–10', o => o.nps],
  ['Одна вещь, которую изменить', o => o.change],
  ['Время заполнения, мин', o => o.sec ? Math.round(o.sec / 6) / 10 : ''],
  ['Устройство', o => o.dev]
];

/** Ответ со страницы на своём хостинге (GitHub Pages): POST, тело = закодированные ответы. */
function doPost(e) {
  const d = e && e.postData && e.postData.contents;
  const r = save_(d);
  return ContentService.createTextOutput(r).setMimeType(ContentService.MimeType.TEXT);
}

/** Ответ со страницы на claude.ai: открывается новая вкладка с ?d=... */
function doGet(e) {
  const d = e && e.parameter && e.parameter.d;
  if (!d) return page_('Опрос No Frizz Home Care', 'Здесь принимаются ответы на опрос.');
  const r = save_(d);
  if (r === 'bad') return page_('Что-то пошло не так', 'Не удалось прочитать ответы. Вернитесь на страницу опроса и нажмите «Отправить ещё раз».');
  if (r === 'dup') return page_('Ответ уже сохранён', 'Спасибо! Ваши ответы уже у нас, повторно отправлять не нужно. Можно закрыть эту вкладку.');
  return page_('Спасибо, ответы сохранены!', 'Каждый ответ мы читаем сами. Можно закрыть эту вкладку и вернуться к подарку.');
}

/** Записывает ответ: 'ok' | 'dup' | 'bad'. */
function save_(d) {
  if (!d) return 'bad';
  d = String(d).trim();
  let o;
  try {
    const json = Utilities.newBlob(Utilities.base64DecodeWebSafe(d.padEnd(d.length + (4 - d.length % 4) % 4, '='))).getDataAsString('UTF-8');
    o = JSON.parse(json);
  } catch (err) {
    return 'bad';
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(Math.max(2, last - 300), 2, Math.min(300, last - 1), 1).getValues().flat();
      if (ids.indexOf(o.id) > -1) return 'dup';
    }
    sh.appendRow(COLS.map(c => clean_(c[1](o))));
  } finally { lock.releaseLock(); }
  try { MailApp.sendEmail(EMAIL, 'Новый ответ в опросе No Frizz: ' + (o.role || ''), letter_(o)); } catch (err) {}
  return 'ok';
}

function sheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(COLS.map(c => c[0]));
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, COLS.length).setFontWeight('bold').setBackground('#fbeef4').setWrap(true);
  }
  return sh;
}

function clean_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'string') { v = v.slice(0, 600); if (/^[=+\-@]/.test(v)) v = "'" + v; }
  return v;
}

function letter_(o) {
  const lines = COLS.slice(1).map(c => [c[0], clean_(c[1](o))]).filter(r => r[1] !== '' && r[1] !== null);
  return 'Новый анонимный ответ в опросе No Frizz Home Care\n\n' + lines.map(r => r[0] + ': ' + r[1]).join('\n') +
    '\n\nВсе ответы: ' + ss_().getUrl();
}

function page_(title, text) {
  const html = '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<link href="https://fonts.googleapis.com/css2?family=Manrope:wght@500;700&family=Unbounded:wght@600&display=swap" rel="stylesheet">' +
    '<style>body{margin:0;min-height:100vh;display:grid;place-items:center;font:17px/1.55 Manrope,sans-serif;color:#fff;' +
    'background:linear-gradient(120deg,#d81b74,#9b4dd6 55%,#0d7f80)}div{max-width:520px;padding:32px;text-align:center}' +
    'h1{font:600 30px/1.1 Unbounded,sans-serif;margin:0 0 14px}</style></head><body><div><h1>' + title + '</h1><p>' + text + '</p>' +
    '<p style="opacity:.8;font-size:14px">No Frizz Home Care · Kerachoice</p></div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle(title).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Запустите один раз вручную: создаст лист и попросит разрешения. */
function setup() { sheet_(); MailApp.getRemainingDailyQuota(); }
