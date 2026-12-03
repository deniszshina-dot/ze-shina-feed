// ZE-Shina: прохання про відгук у Google після шиномонтажу.
// Окремий файл у тому самому проєкті Apps Script, що й backend.gs: нічого в записі не змінює, лише читає таблицю «Записи»
// і пише позначку в стовпчик «відгук» (16-й).
//
// Як працює:
//  • клієнтам, які підключили бота при записі (є tg_клієнт), бот сам надсилає повідомлення через 2 години після часу запису;
//  • о 17:00 у чат «Монтаж» — список сьогоднішніх клієнтів без Telegram: телефон і посилання WhatsApp з уже вписаним текстом
//    (натиснув → відкрився чат з клієнтом → «Надіслати»).
// Просимо всіх, хто приїхав (не лише задоволених), і нічого не обіцяємо за відгук — так вимагає Google.
// Одного клієнта (за телефоном) просимо не частіше ніж раз на 180 днів.
//
// Встановлення: один раз запустити vidgukSetup() (додає лише свій тригер, чужі не чіпає).
// Увага: setup() з backend.gs видаляє ВСІ тригери — якщо колись його запустите, потім знову запустіть vidgukSetup().

var REVIEW_URL = 'https://g.page/r/CbkhOEDZoHuoEBM/review';
var REVIEW_TEXT = 'Дякуємо, що обрали ZE-Shina! 🙌\n' +
  'Якщо маєте хвилинку — залиште, будь ласка, відгук про шиномонтаж у Google. Нам важлива ваша чесна думка, ' +
  'а іншим водіям — легше обрати сервіс:\n' + REVIEW_URL + '\n\nГарної дороги! 🚗';
var REVIEW_COL = 16;          // стовпчик «відгук» у таблиці «Записи»
var REVIEW_DELAY_MIN = 120;   // через скільки хвилин після часу запису писати клієнту
var REVIEW_LIST_HOUR = 17;    // коли надсилати список у «Монтаж»
var REVIEW_REPEAT_DAYS = 180;

function vidgukSetup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'vidguk') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('vidguk').timeBased().everyHours(1).create();
  vidgukHead_();
}

function vidgukHead_() {
  var sh = bookSheet_();
  if (!sh.getRange(1, REVIEW_COL).getDisplayValue()) sh.getRange(1, REVIEW_COL).setValue('відгук');
  return sh;
}

// Щогодини: авто-повідомлення в Telegram і (о 17:00) список для ручної відправки.
function vidguk() {
  var sh = vidgukHead_();
  var v = sh.getDataRange().getDisplayValues();
  var today = todayYmd_(), now = nowMin_(), hour = Number(Utilities.formatDate(new Date(), TZ, 'H'));
  var manual = [];
  for (var i = 1; i < v.length; i++) {
    var r = v[i];
    if (r[C.date] !== today || r[REVIEW_COL - 1]) continue;
    if (cancelled_(r[C.status]) || /не приїхав/.test(r[C.status])) continue;
    var t = String(r[C.time]).split(':');
    if (Number(t[0]) * 60 + Number(t[1] || 0) + REVIEW_DELAY_MIN > now) continue;   // монтаж ще не закінчився
    if (askedRecently_(v, i)) { sh.getRange(i + 1, REVIEW_COL).setValue('вже просили'); continue; }
    if (r[C.client]) {
      var res = tg_('sendMessage', { chat_id: r[C.client], text: REVIEW_TEXT, disable_web_page_preview: true });
      if (res && res.ok) { sh.getRange(i + 1, REVIEW_COL).setValue('tg ' + Utilities.formatDate(new Date(), TZ, 'dd.MM')); continue; }
    }
    if (hour >= REVIEW_LIST_HOUR && digits9_(r[C.phone]).length === 9) manual.push(i);
  }
  if (manual.length && chatId_()) {
    var lines = manual.map(function (i) {
      var r = v[i], d = digits9_(r[C.phone]);
      var ph = '0' + d.slice(0, 2) + '-' + d.slice(2);   // формат 1С: 067-1234567
      return r[C.time] + '  ' + esc_(r[C.plate] || '') + (r[C.car] ? ' · ' + esc_(String(r[C.car]).slice(0, 40)) : '') +
             '\n        ' + ph + ' · <a href="https://wa.me/380' + d + '?text=' + encodeURIComponent(REVIEW_TEXT) + '">WhatsApp ➜ надіслати</a>';
    });
    var ok = tg_('sendMessage', { chat_id: chatId_(), parse_mode: 'HTML', disable_web_page_preview: true,
      text: '⭐ Попросити відгук у Google (сьогодні були, Telegram-бота не підключили):\n\n' + lines.join('\n') +
            '\n\nНатисніть «WhatsApp» — відкриється чат з клієнтом, текст уже вписано, лишиться «Надіслати».' });
    if (ok && ok.ok) {
      manual.forEach(function (i) { sh.getRange(i + 1, REVIEW_COL).setValue('у списку ' + Utilities.formatDate(new Date(), TZ, 'dd.MM')); });
    }
  }
}

function askedRecently_(v, i) {
  var d = digits9_(v[i][C.phone]);
  if (d.length !== 9) return false;
  var from = addDays_(todayYmd_(), -REVIEW_REPEAT_DAYS);
  for (var k = 1; k < v.length; k++) {
    if (k === i || !v[k][REVIEW_COL - 1] || /вже просили/.test(v[k][REVIEW_COL - 1])) continue;
    if (digits9_(v[k][C.phone]) === d && v[k][C.date] >= from) return true;
  }
  return false;
}
