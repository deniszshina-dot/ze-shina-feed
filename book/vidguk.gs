// ZE-Shina: прохання про відгук у Google після шиномонтажу.
// Окремий файл у тому самому проєкті Apps Script, що й backend.gs: нічого в записі не змінює, лише читає таблицю «Записи»
// і пише позначку в стовпчик «відгук» (додається в кінець таблиці).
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
var REVIEW_BODY = 'дякуємо, що обрали ZE-Shina! 🙌\n' +
  'Якщо маєте хвилинку — залиште, будь ласка, відгук про шиномонтаж у Google. Нам важлива ваша чесна думка, ' +
  'а іншим водіям — легше обрати сервіс:\n' + REVIEW_URL + '\n\nГарної дороги! 🚗';
var REVIEW_TEXT = 'Д' + REVIEW_BODY.slice(1);   // без імені

// Текст з ім'ям на початку: «Олександре, дякуємо…». Ім'я ставимо лише якщо впевнені в кличній формі, інакше — без імені.
function reviewText_(name) {
  var v = vocative_(name);
  return v ? v + ', ' + REVIEW_BODY : REVIEW_TEXT;
}

// Кличний відмінок українського імені (Олександр → Олександре, Андрій → Андрію, Олена → Олено, Наталія → Наталіє).
// Латиниця, російські літери, кілька слів, емодзі — повертає '' (тоді звертання без імені).
var VOC_EXC = { 'ігор': 'Ігорю', 'лазар': 'Лазаре', 'олег': 'Олегу', 'юрко': 'Юрку', 'дмитро': 'Дмитре', 'петро': 'Петре',
  'павло': 'Павле', 'марко': 'Марку', 'михайло': 'Михайле', 'данило': 'Даниле', 'гаврило': 'Гавриле', 'кирило': 'Кириле',
  'ольга': 'Ольго', 'любов': 'Любове', 'катерина': 'Катерино', 'настя': 'Насте', 'оля': 'Олю', 'коля': 'Колю', 'толя': 'Толю',
  'валя': 'Валю', 'юля': 'Юлю', 'ілля': 'Ілле', 'саша': 'Сашо', 'женя': 'Женю', 'вова': 'Вово', 'діма': 'Дімо',
  'макс': 'Максе', 'влад': 'Владе', 'яна': 'Яно', 'інна': 'Інно', 'алла': 'Алло' };
function vocative_(raw) {
  var n = String(raw || '').trim();
  if (!/^[А-ЩЬЮЯҐЄІЇа-щьюяґєії'’-]{2,20}$/.test(n)) return '';
  var lo = n.toLowerCase(), cap = function (x) { return x.charAt(0).toUpperCase() + x.slice(1); };
  if (VOC_EXC[lo]) return VOC_EXC[lo];
  if (/(ий|ей|ая|ья)$/.test(lo)) return '';                // російська форма (Дмитрий, Сергей) — без імені
  var w = cap(lo);
  if (/ія$/.test(lo)) return w.slice(0, -1) + 'є';          // Марія → Маріє
  if (/я$/.test(lo)) return w.slice(0, -1) + 'е';           // Наталя → Натале
  if (/а$/.test(lo)) return w.slice(0, -1) + 'о';           // Олена → Олено
  if (/[ій]$/.test(lo)) return w.slice(0, -1) + 'ю';        // Андрій → Андрію
  if (/ь$/.test(lo)) return w.slice(0, -1) + 'ю';           // Василь → Василю
  if (/[гкх]$/.test(lo)) return w + 'у';                    // Олег → Олегу
  if (/[бвдзлмнпрстфцчшщж]$/.test(lo)) return w + 'е';     // Олександр → Олександре, Денис → Денисе
  return '';
}

// Ім'я з форми запису: лише літери, апостроф і дефіс, перше слово, з великої літери.
function cleanName_(s) {
  var n = String(s || '').trim().split(/\s+/)[0].replace(/[^A-Za-zА-ЩЬЮЯҐЄІЇа-щьюяґєіїЁёЫыЭэЪъ'’-]/g, '').slice(0, 30);
  return n ? n.charAt(0).toUpperCase() + n.slice(1).toLowerCase() : '';
}

// Ім'я з Telegram-профілю клієнта (те, що він сам вказав).
function tgName_(chat) {
  var r = tg_('getChat', { chat_id: chat });
  return r && r.ok ? String(r.result.first_name || '').split(/\s+/)[0] : '';
}

// Стовпчики «відгук» і «ім'я» шукаються за назвою в першому рядку «Записи»; якщо їх немає — додаються в кінець
// (16-й, P, уже зайнятий «хоче раніше», тому номери не фіксуємо).
var REVIEW_DELAY_MIN = 120;   // через скільки хвилин після часу запису писати клієнту
var REVIEW_LIST_HOUR = 17;    // коли надсилати список у «Монтаж»
var REVIEW_REPEAT_DAYS = 180;

function vidgukSetup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'vidguk') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('vidguk').timeBased().everyHours(1).create();
  vidgukHead_();
}

function colOf_(sh, title) {
  var h = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0];
  var i = h.indexOf(title);
  if (i < 0) { i = h.length; sh.getRange(1, i + 1).setValue(title); }
  return i + 1;
}

function vidgukHead_() {
  var sh = bookSheet_();
  return { sh: sh, rev: colOf_(sh, 'відгук'), name: colOf_(sh, "ім'я") };
}

// Викликається з book_ (backend): зберігає ім'я з форми запису і повертає його (або '').
function saveName_(sh, row, raw) {
  var n = cleanName_(raw);
  if (n) sh.getRange(row, colOf_(sh, "ім'я")).setValue(n);
  return n;
}

// Щогодини: авто-повідомлення в Telegram і (о 17:00) список для ручної відправки.
function vidguk() {
  var hd = vidgukHead_(), sh = hd.sh, REVIEW_COL = hd.rev, NAME_COL = hd.name;
  var v = sh.getDataRange().getDisplayValues();
  var today = todayYmd_(), now = nowMin_(), hour = Number(Utilities.formatDate(new Date(), TZ, 'H'));
  var manual = [];
  for (var i = 1; i < v.length; i++) {
    var r = v[i];
    if (r[C.date] !== today || r[REVIEW_COL - 1]) continue;
    if (cancelled_(r[C.status]) || /не приїхав/.test(r[C.status])) continue;
    var t = String(r[C.time]).split(':');
    if (Number(t[0]) * 60 + Number(t[1] || 0) + REVIEW_DELAY_MIN > now) continue;   // монтаж ще не закінчився
    if (askedRecently_(v, i, REVIEW_COL)) { sh.getRange(i + 1, REVIEW_COL).setValue('вже просили'); continue; }
    if (r[C.client]) {
      var res = tg_('sendMessage', { chat_id: r[C.client], text: reviewText_(r[NAME_COL - 1] || tgName_(r[C.client])), disable_web_page_preview: true });
      if (res && res.ok) { sh.getRange(i + 1, REVIEW_COL).setValue('tg ' + Utilities.formatDate(new Date(), TZ, 'dd.MM')); continue; }
    }
    if (hour >= REVIEW_LIST_HOUR && digits9_(r[C.phone]).length === 9) manual.push(i);
  }
  if (manual.length && chatId_()) {
    var lines = manual.map(function (i) {
      var r = v[i], d = digits9_(r[C.phone]);
      var ph = '0' + d.slice(0, 2) + '-' + d.slice(2);   // формат 1С: 067-1234567
      return r[C.time] + '  ' + esc_(r[C.plate] || '') + (r[C.car] ? ' · ' + esc_(String(r[C.car]).slice(0, 40)) : '') +
             '\n        ' + ph + ' · <a href="https://wa.me/380' + d + '?text=' + encodeURIComponent(reviewText_(r[NAME_COL - 1])) + '">WhatsApp ➜ надіслати</a>';
    });
    var ok = tg_('sendMessage', { chat_id: chatId_(), parse_mode: 'HTML', disable_web_page_preview: true,
      text: '⭐ Попросити відгук у Google (сьогодні були, Telegram-бота не підключили):\n\n' + lines.join('\n') +
            '\n\nНатисніть «WhatsApp» — відкриється чат з клієнтом, текст уже вписано, лишиться «Надіслати».' });
    if (ok && ok.ok) {
      manual.forEach(function (i) { sh.getRange(i + 1, REVIEW_COL).setValue('у списку ' + Utilities.formatDate(new Date(), TZ, 'dd.MM')); });
    }
  }
}

function askedRecently_(v, i, REVIEW_COL) {
  var d = digits9_(v[i][C.phone]);
  if (d.length !== 9) return false;
  var from = addDays_(todayYmd_(), -REVIEW_REPEAT_DAYS);
  for (var k = 1; k < v.length; k++) {
    if (k === i || !v[k][REVIEW_COL - 1] || /вже просили/.test(v[k][REVIEW_COL - 1])) continue;
    if (digits9_(v[k][C.phone]) === d && v[k][C.date] >= from) return true;
  }
  return false;
}
