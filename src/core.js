/* ===== Логика по ПМС 90/2000 и Правилата на УниБИТ 2026/2027 ===== */
var CORE = (function () {
  var DEFAULTS = {
    quotas: { succ: '', prio: '', li: '', ach: '' },
    thr: { succ: 5.5, prio: 5.5, prioAlt: 5.0, ach: 5.0, li: 4.75, foreign: 4.0 },
    mwEur: 620.20,
    semStart: '2026-10-01', semEnd: '2027-02-28',
    prioFields: '2.2, 4.6',
    dict: [
      { k: 'платено', a: 'no' }, { k: 'защит', a: 'no' },
      { k: 'няма оценка', a: 'check' }, { k: 'няма зимен', a: 'check' },
      { k: 'задочно, прехвърлена', a: 'orange' }, { k: 'няма печати', a: 'orange' },
      { k: 'без ниски доходи', a: 'no_li' }, { k: 'няма документи за доходи', a: 'no_li' },
      { k: 'не може за ниски доходи', a: 'no_li' }
    ]
  };
  var ACTIONS = {
    no: 'недопуснат(а) за всички стипендии',
    check: 'за проверка (не се класира)',
    orange: 'класира се, но е за проверка (оранжево)',
    no_li: 'недопуснат(а) само за ниски доходи',
    info: 'само се показва'
  };
  var CATS = [
    ['succ', /успех над 5[.,]5/, 'по успех'],
    ['prio', /приоритетн/, 'приоритетни направления'],
    ['li', /ниски доходи/, 'ниски доходи'],
    ['dis', /неравностойно/, 'неравностойно положение'],
    ['par', /майки и бащи/, 'майки/бащи с деца до 6 г.'],
    ['for', /чуждестранни/, 'чуждестранни студенти'],
    ['ach', /значими постижения/, 'значими постижения']
  ];
  var CATNAME = {}; CATS.forEach(function (c) { CATNAME[c[0]] = c[2]; });

  var FORM_COLS = [
    ['ts', /клеймо/, 'Клеймо за време', false],
    ['phone', /телефон/, 'Мобилен телефон за контакт', false],
    ['email', /имейл/, 'Имейл адрес', true],
    ['name', /име, презиме/, 'Име, презиме и фамилия', true],
    ['pid', /егн/, 'ЕГН/ЛНЧ', false],
    ['fn', /факултетен/, 'Факултетен номер', true],
    ['course', /^курс/, 'Курс', true],
    ['oks', /^окс/, 'ОКС', true],
    ['specB', /бакалаври/, 'Бакалаври: направление, специалност', true],
    ['specM', /магистри/, 'Магистри: направление, специалност', true],
    ['kind', /стипендия за студенти/, 'СТИПЕНДИЯ ЗА СТУДЕНТИ:', true],
    ['grade', /^среден успех/, 'Среден успех', true],
    ['income', /доход на член/, 'Среден месечен доход на член от семейството', true],
    ['basis', /основание за стипендия за неравностойно/, 'Основание за стипендия за неравностойно положение', true],
    ['child', /име на детето/, 'Име на детето под 6 г.', true],
    ['dob', /дата на раждане на детето/, 'Дата на раждане на детето', true],
    ['final', /настоящото заявление/, 'Настоящото заявление:', true]
  ];
  var WORK_COLS = [
    ['name', /име, презиме/, 'Име, презиме и фамилия', true],
    ['email', /имейл/, 'Имейл адрес', true],
    ['ver', /след проверка/, 'Успех след проверка', true],
    ['vw', /верификация.*зимен/, 'уч. отдел верификация / зимен', false],
    ['vs', /верификация.*летен/, 'уч. отдел верификация / летен', false],
    ['comment', /^коментар/, 'Коментар', true]
  ];

  function norm(v) { return String(v == null ? '' : v).toLowerCase().replace(/\s+/g, ' ').trim(); }
  function num(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    var x = parseFloat(String(v).replace(',', '.').replace(/[^\d.\-]/g, ''));
    return isFinite(x) ? x : null;
  }
  function r3(x) { return Math.round(x * 1000) / 1000; }
  function fmt(x, d) { return x == null ? '-' : Number(x).toFixed(d == null ? 2 : d); }
  function day(d) {
    if (Object.prototype.toString.call(d) !== '[object Date]' || isNaN(d)) return null;
    var t = new Date(d.getTime() + 12 * 3600e3);
    return new Date(t.getFullYear(), t.getMonth(), t.getDate());
  }
  function parseDay(s) { var p = String(s).split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
  function dstr(d) { return d ? ('0' + d.getDate()).slice(-2) + '.' + ('0' + (d.getMonth() + 1)).slice(-2) + '.' + d.getFullYear() : '-'; }
  function findCols(headers, spec) {
    var out = {}, missing = [];
    spec.forEach(function (c) {
      var idx = -1;
      for (var i = 0; i < headers.length; i++) { if (c[1].test(norm(headers[i]))) { idx = i; break; } }
      out[c[0]] = idx;
      if (idx < 0 && c[3]) missing.push(c[2]);
    });
    return { cols: out, missing: missing };
  }
  function splitKind(k) { return String(k || '').split(/,\s*(?![^()]*\))/).map(function (x) { return x.trim(); }).filter(Boolean); }
  var REG = {}; var i;
  for (i = 41; i <= 49; i++) REG[i] = 'Северна Македония';
  for (i = 71; i <= 89; i++) REG[i] = 'Сърбия';
  for (i = 91; i <= 96; i++) REG[i] = 'Косово';
  function idHint(p) {
    var d = String(p || '').replace(/\D/g, '');
    if (d.length === 13) { var c = REG[+d.slice(7, 9)]; return c ? 'ЕМБГ → вероятно ' + c : 'ЕМБГ → държавата не личи'; }
    if (d.length === 10 && d.slice(0, 3) === '100') return 'ЛНЧ - държавата не личи';
    if (d.length === 10) return 'ЕГН - възможно постоянно пребиваващ (т. 5)';
    return 'нестандартен номер';
  }

  /* ---------- Четене и проверка на входа ---------- */
  function load(wb) {
    var errors = [], warnings = [];
    var names = wb.SheetNames;
    var fName = names.filter(function (n) { return /формуляр/i.test(n); })[0];
    var wName = names.filter(function (n) { return /работен/i.test(n); })[0];
    if (!fName) errors.push('Не намерих лист с отговорите от формуляра (името трябва да съдържа „формуляр“). Листове във файла: ' + names.join(', ') + '.');
    if (!wName) errors.push('Не намерих лист „Работен лист“ на учебния отдел (името трябва да съдържа „работен“). Листове във файла: ' + names.join(', ') + '.');
    if (errors.length) return { errors: errors, warnings: warnings };
    var F = XLSX.utils.sheet_to_json(wb.Sheets[fName], { header: 1, raw: true, defval: null });
    var W = XLSX.utils.sheet_to_json(wb.Sheets[wName], { header: 1, raw: true, defval: null });
    var fc = findCols(F[0] || [], FORM_COLS), wc = findCols(W[0] || [], WORK_COLS);
    fc.missing.forEach(function (m) { errors.push('В листа „' + fName + '“ липсва колона „' + m + '“.'); });
    wc.missing.forEach(function (m) { errors.push('В листа „' + wName + '“ липсва колона „' + m + '“.'); });
    if (errors.length) return { errors: errors, warnings: warnings };
    var C = fc.cols, D = wc.cols;
    if (/лв|лева/i.test(String(F[0][C.income]))) warnings.push('Заглавието на колоната за доход във формуляра е „' + String(F[0][C.income]).trim() + '“, но от 01.01.2026 доходите са в евро - стойностите се приемат за евро. Коригирайте формуляра за следващата кампания.');
    var work = {};
    for (var r = 1; r < W.length; r++) {
      var row = W[r]; if (!row || !row[D.name]) continue;
      var em = norm(row[D.email]); if (!em) continue;
      var extra = [];
      [D.vw, D.vs].forEach(function (ci) {
        if (ci < 0) return; var t = String(row[ci] == null ? '' : row[ci]);
        if (/[а-яa-z]/i.test(t) && !/не се търси/i.test(t)) extra.push(t.trim());
      });
      var ver = num(row[D.ver]);
      work[em] = { ver: ver && ver > 0 ? ver : null, verRaw: row[D.ver], comment: row[D.comment] ? String(row[D.comment]).trim() : '', extra: extra };
    }
    var students = [], seen = {}, unknownKinds = {};
    for (r = 1; r < F.length; r++) {
      row = F[r]; if (!row || !row[C.name]) continue;
      var email = norm(row[C.email]);
      var s = {
        row: r + 1, email: email,
        name: String(row[C.name]).replace(/\s+/g, ' ').trim(),
        ts: Object.prototype.toString.call(row[C.ts]) === '[object Date]' ? row[C.ts].getTime() : r,
        pidHint: C.pid >= 0 ? idHint(row[C.pid]) : '-',
        phone: C.phone >= 0 && row[C.phone] != null ? String(row[C.phone]).trim() : '',
        fn: row[C.fn] == null ? '' : String(row[C.fn]).trim(),
        course: num(row[C.course]), oks: row[C.oks] ? String(row[C.oks]).trim() : '',
        spec: String(row[C.specB] || row[C.specM] || '').trim(),
        kind: String(row[C.kind] || ''), decl: num(row[C.grade]),
        income: num(row[C.income]), basis: row[C.basis] ? String(row[C.basis]).trim() : '',
        child: row[C.child] ? String(row[C.child]).trim() : '', dob: day(row[C.dob]),
        final: /окончателно/i.test(String(row[C.final] || '')) && !/не е окончателно|ще прав/i.test(String(row[C.final] || ''))
      };
      var m = s.spec.match(/^\s*(\d+\.\d+)/); s.specCode = m ? m[1] : '';
      s.cats = {};
      splitKind(s.kind).forEach(function (piece) {
        var p = norm(piece), hit = false;
        CATS.forEach(function (c) { if (c[1].test(p)) { s.cats[c[0]] = true; hit = true; } });
        if (!hit) unknownKinds[piece] = (unknownKinds[piece] || 0) + 1;
      });
      if (!Object.keys(s.cats).length) warnings.push('Ред ' + s.row + ' (' + s.name + '): не е посочен разпознаваем вид стипендия.');
      if (s.decl == null) warnings.push('Ред ' + s.row + ' (' + s.name + '): деклариран успех „' + row[C.grade] + '“ не е число.');
      if (seen[email]) warnings.push('Имейлът ' + email + ' е подал повече от едно заявление (редове ' + seen[email] + ' и ' + s.row + '). Използват се и двете - проверете.');
      seen[email] = s.row;
      var w = work[email];
      if (!w) { warnings.push('Ред ' + s.row + ' (' + s.name + '): няма ред в „' + wName + '“ с имейл ' + email + ' - няма проверен успех и бележки.'); w = { ver: null, comment: '', extra: [] }; }
      s.ver = w.ver; s.note = [w.comment].concat(w.extra).filter(Boolean).join(' | ');
      students.push(s);
    }
    Object.keys(unknownKinds).forEach(function (k) {
      warnings.push('Непознат вид стипендия в колона „СТИПЕНДИЯ ЗА СТУДЕНТИ“: „' + k + '“ (' + unknownKinds[k] + ' заявл.). Не се отчита - проверете дали формулярът не е променен.');
    });
    if (!students.length) errors.push('В листа „' + fName + '“ няма заявления.');
    return { errors: errors, warnings: warnings, students: students, fName: fName, wName: wName };
  }

  /* ---------- Правила ---------- */
  function evaluate(students, P, choices) {
    choices = choices || {};
    var T = P.thr, mwBgn = P.mwEur;
    var semStart = parseDay(P.semStart), semEnd = parseDay(P.semEnd);
    var fields = String(P.prioFields).split(/[,;\s]+/).filter(Boolean);
    var q = {}; ['succ', 'prio', 'li', 'ach'].forEach(function (k) { var v = parseInt(P.quotas[k], 10); q[k] = isFinite(v) && v >= 0 ? v : null; });

    students.forEach(function (s) {
      var n = norm(s.note); s.act = {}; s.actNotes = {};
      (P.dict || []).forEach(function (d) {
        if (d.k && n.indexOf(norm(d.k)) >= 0) { s.act[d.a] = true; (s.actNotes[d.a] = s.actNotes[d.a] || []).push(d.k); }
      });
      s.dec = s.dec || {};
      if (s.dec.note === 'reject') { delete s.act.orange; delete s.act.check; }
      s.rejected = s.dec.note === 'confirm';
      if (s.rejected) s.act.no = true;
      s.g = s.ver != null ? r3(s.ver) : null;
    });
    function noteTxt(s) { return 'бележка на учебния отдел: „' + s.note + '“'; }
    function noTxt(s) { return s.rejected ? 'Отпада - бележката на учебния отдел е потвърдена („' + s.note + '“)' : null; }
    function hard(s) {
      var r = [];
      if (s.course === 1) r.push('I курс, I семестър - в първи семестър на първи курс стипендии не се отпускат (Правила, общи условия)');
      if (s.act.no) r.push(noTxt(s) || 'Недопуснат(а) - ' + noteTxt(s));
      return r;
    }
    function check(s) {
      var r = [];
      if (s.act.check) r.push('За проверка - ' + noteTxt(s));
      if (s.ver == null) r.push('Няма „Успех след проверка“ от учебния отдел');
      return r;
    }
    function orange(s) { return s.act.orange ? ['Класира се, но е за проверка - ' + noteTxt(s)] : []; }

    /* --- По право --- */
    var R = {};
    students.forEach(function (s) {
      R[s.row] = {};
      if (s.cats['for']) {
        var g = s.ver, o;
        if (s.act.no) o = { st: 'no', why: [noTxt(s) || 'Без право - ' + noteTxt(s)] };
        else if (s.act.check) o = { st: 'check', why: ['За проверка - ' + noteTxt(s)] };
        else if (s.course === 1) o = { st: 'ok', why: ['I курс - стипендия без оглед на успеха, 12 месеца (Правила, разд. VI)'] };
        else if (g == null) o = { st: 'check', why: ['II или по-горен курс - няма проверен успех от учебния отдел (деклариран: ' + fmt(s.decl) + '); въведете проверения успех (Правила, разд. VI: не по-нисък от ' + fmt(T.foreign) + ')'] };
        else if (r3(g) >= T.foreign) o = { st: 'ok', why: ['II или по-горен курс - успех ' + fmt(g) + ' ≥ ' + fmt(T.foreign) + ' (Правила, разд. VI)'] };
        else o = { st: 'no', why: ['II или по-горен курс - успех ' + fmt(g) + ' < ' + fmt(T.foreign) + ' (Правила, разд. VI)'] };
        if (s.dec.egn === 'reject' && o.st === 'ok') o = { st: 'no', why: ['Отпада след проверка: не е приет(а) по спогодба или акт на МС (т. 4)'] };
        o.why.push('Гражданство по идентификатора: ' + s.pidHint + ' - правото е само за граждани на Албания, Косово, Молдова, Сев. Македония, Украйна и Сърбия; да се потвърди');
        R[s.row]['for'] = o;
      }
      if (s.cats.dis) {
        if (s.act.no) o = { st: 'no', why: [noTxt(s) || 'Без право - ' + noteTxt(s)] };
        else if (s.act.check) o = { st: 'check', why: ['За проверка - ' + noteTxt(s)] };
        else if (!s.basis) o = { st: 'check', why: ['Не е посочено основание (А–Д) - за проверка'] };
        else o = { st: 'ok', why: ['Декларирано основание: ' + s.basis + ' (Правила, разд. I) - 12 месеца, без праг на успех', 'Документите (смъртен акт / ТЕЛК / мярка за закрила) не са проверявани; за основания А, Б и Г - до 26 г.'] };
        R[s.row].dis = o;
      }
      if (s.cats.par) {
        var six = s.dob ? new Date(s.dob.getFullYear() + 6, s.dob.getMonth(), s.dob.getDate()) : null;
        var cw = 'Дете: ' + (s.child || '?') + (s.dob ? ', родено ' + dstr(s.dob) + ' (навършва 6 г. на ' + dstr(six) + ')' : ', няма дата на раждане');
        if (s.act.no) o = { st: 'no', why: [cw, noTxt(s) || 'Без право - ' + noteTxt(s)] };
        else if (s.act.check) o = { st: 'check', why: [cw, 'За проверка - ' + noteTxt(s)] };
        else if (!six) o = { st: 'check', why: [cw, 'Липсва дата на раждане на детето - за проверка'] };
        else if (six <= semStart) o = { st: 'no', why: [cw, 'Детето е навършило 6 г. преди началото на семестъра (' + dstr(semStart) + ')'] };
        else if (six <= semEnd) o = { st: 'ok', short: true, why: [cw, 'Право по право само до края на семестъра, в който детето навършва 6 г. (ПМС 90, чл. 3, ал. 5) - НЕ за 12 месеца', 'Документите (акт за раждане) не са проверявани'] };
        else o = { st: 'ok', why: [cw, 'Дете под 6 г. - 12 месеца, без праг на успех (Правила, разд. II; ПМС 90, чл. 3)', 'Документите (акт за раждане) не са проверявани'] };
        if (s.dec.child === 'reject' && o.st === 'ok') o = { st: 'no', why: [cw, 'Отпада след проверка на правото (дете до 6 г.)'] };
        o.child = cw;
        R[s.row].par = o;
      }
      s.right = R[s.row];
      s.rightOk = ['for', 'dis', 'par'].some(function (k) { return R[s.row][k] && R[s.row][k].st === 'ok'; });
      s.choiceRight = (R[s.row].dis && R[s.row].dis.st === 'ok') || (R[s.row].par && R[s.row].par.st === 'ok');
    });

    /* --- Ниски доходи: допустимост --- */
    students.forEach(function (s) {
      if (!s.cats.li) return;
      var r = hard(s);
      if (s.act.no_li) r.push('Недопуснат(а) за ниски доходи - ' + noteTxt(s));
      if (s.income == null) r.push('Не е посочен доход на член от семейството');
      else if (s.income > mwBgn) r.push('Доход ' + fmt(s.income) + ' € > МРЗ ' + fmt(P.mwEur) + ' €');
      if (s.g != null && s.g < T.li) r.push('Проверен успех ' + fmt(s.g, 3) + ' < ' + fmt(T.li));
      if (r.length) { s.li = { st: 'no', why: r }; return; }
      var c = check(s);
      if (c.length) { s.li = { st: 'check', why: c }; return; }
      s.li = { st: 'ok', why: ['Доход ' + fmt(s.income) + ' € ≤ МРЗ ' + fmt(P.mwEur) + ' €', 'Проверен успех ' + fmt(s.g, 3) + ' ≥ ' + fmt(T.li) + ' (Правила, разд. III)'] };
    });

    /* --- Класиране по успех / приоритетни --- */
    function rankList(list, quota) {
      list.sort(function (a, b) { return (b.g - a.g) || (a.ts - b.ts); });
      list.forEach(function (s, i) {
        s._place = 1 + list.filter(function (x) { return x.g > s.g; }).length;
        s._appr = quota == null ? null : i < quota;
      });
      return list;
    }
    function succView() {
      var ok = [], choice = [], chk = [], no = [];
      students.forEach(function (s) {
        if (!s.cats.succ) return;
        var r = hard(s);
        if (s.cats['for']) r.push('Чуждестранен студент по спогодба - получава стипендия по право + приоритетни, не участва по успех (ПМС 90, чл. 2, ал. 1: средствата за успех са за студентите по т. 1 и т. 5). Ако е приет като постоянно пребиваващ (т. 5) - да се коригира');
        if (s.g != null && s.g < T.succ) r.push('Проверен успех ' + fmt(s.g, 3) + ' < ' + fmt(T.succ) + ' (Правила, разд. IV)');
        if (r.length) { no.push({ s: s, why: r }); return; }
        var c = check(s);
        if (c.length) { chk.push({ s: s, why: c }); return; }
        var base = ['Проверен успех ' + fmt(s.g, 3) + ' ≥ ' + fmt(T.succ) + ' (Правила, разд. IV)'];
        if (s.choiceRight && (choices[s.email] || 'right') !== 'succ') {
          choice.push({ s: s, why: base.concat(['Има право и на стипендия по право (' + (s.right.dis && s.right.dis.st === 'ok' ? 'неравностойно положение' : 'майка/баща') + '). По право и по успех не се съчетават - избира една. Избрано: по право']) }); return;
        }
        if (s.li && s.li.st === 'ok' && (choices[s.email] || 'succ') === 'li') {
          choice.push({ s: s, why: base.concat(['Има право и на стипендия за ниски доходи. Двете не се съчетават (ПМС 90, чл. 4, ал. 7) - избира една. Избрано: ниски доходи']) }); return;
        }
        ok.push({ s: s, why: base.concat(orange(s)) });
      });
      rankList(ok.map(function (x) { return x.s; }), q.succ);
      ok.sort(function (a, b) { return (b.s.g - a.s.g) || (a.s.ts - b.s.ts); });
      ok.forEach(function (x) { x.s.succ = { st: 'ok', place: x.s._place, appr: x.s._appr, why: x.why }; });
      var okS = ok.map(function (x) { return x.s; });
      choice.forEach(function (x) { var pl = 1 + okS.filter(function (y) { return y.g > x.s.g; }).length; x.place = pl; x.s.succ = { st: 'choice', place: pl, why: x.why.concat(['При избор „по успех“ - място ' + pl + (q.succ != null ? (pl <= q.succ ? ' (в рамките на бройките)' : ' (извън бройките)') : '')]) }; x.why = x.s.succ.why; });
      chk.forEach(function (x) { x.s.succ = { st: 'check', why: x.why }; });
      no.forEach(function (x) { x.s.succ = { st: 'no', why: x.why }; });
      return { ok: ok, choice: choice, check: chk, no: no, quota: q.succ };
    }
    function prioView(thr, key) {
      var ok = [], chk = [], no = [];
      students.forEach(function (s) {
        if (!s.cats.prio) return;
        var r = hard(s);
        if (fields.indexOf(s.specCode) < 0) r.push('Специалността (' + (s.spec || '-') + ') не е в приоритетно направление ' + fields.join(' / '));
        if (s.g != null && s.g < thr) r.push('Проверен успех ' + fmt(s.g, 3) + ' < ' + fmt(thr) + ' (Правила, разд. VII)');
        if (r.length) { no.push({ s: s, why: r }); return; }
        var c = check(s);
        if (c.length) { chk.push({ s: s, why: c }); return; }
        ok.push({ s: s, why: ['Специалност в приоритетно направление ' + s.specCode, 'Проверен успех ' + fmt(s.g, 3) + ' ≥ ' + fmt(thr) + ' (Правила, разд. VII)', 'Съчетава се с всяка друга стипендия (ПМС 90, чл. 4, ал. 7; Правила, разд. VII, т. 3)'].concat(orange(s)) });
      });
      rankList(ok.map(function (x) { return x.s; }), q.prio);
      ok.sort(function (a, b) { return (b.s.g - a.s.g) || (a.s.ts - b.s.ts); });
      ok.forEach(function (x) { x.s[key] = { st: 'ok', place: x.s._place, appr: x.s._appr, why: x.why }; });
      chk.forEach(function (x) { x.s[key] = { st: 'check', why: x.why }; });
      no.forEach(function (x) { x.s[key] = { st: 'no', why: x.why }; });
      return { ok: ok, choice: [], check: chk, no: no, quota: q.prio, thr: thr };
    }
    var succ = succView();
    var prio = prioView(T.prio, 'prio');
    var prioAlt = prioView(T.prioAlt, 'prioAlt');

    /* --- Ниски доходи: окончателно --- */
    var li = { ok: [], choice: [], check: [], no: [], quota: q.li };
    students.forEach(function (s) {
      if (!s.cats.li) return;
      if (s.li.st === 'no') { li.no.push({ s: s, why: s.li.why }); return; }
      if (s.li.st === 'check') { li.check.push({ s: s, why: s.li.why }); return; }
      if (s.succ && s.succ.st === 'ok') {
        var w = s.li.why.concat(['Класиран(а) и по успех (място ' + s.succ.place + '). Двете не се съчетават (ПМС 90, чл. 4, ал. 7) - избира една. Избрано: по успех']);
        li.choice.push({ s: s, why: w }); s.liFinal = 'choice'; return;
      }
      var w2 = s.li.why.slice();
      if (s.succ && s.succ.st === 'choice' && (choices[s.email] === 'li')) w2.push('Избрано: ниски доходи (вместо по успех)');
      li.ok.push({ s: s, why: w2.concat(orange(s)) }); s.liFinal = 'ok';
    });
    li.ok.sort(function (a, b) { return (a.s.income - b.s.income) || (b.s.g - a.s.g); });
    li.ok.forEach(function (x, i) { x.s.liPlace = 1 + li.ok.filter(function (y) { return y.s.income < x.s.income; }).length; x.s.liAppr = q.li == null ? null : i < q.li; });

    /* --- Значими постижения --- */
    var ach = { ok: [], choice: [], check: [], no: [], quota: q.ach };
    students.forEach(function (s) {
      if (!s.cats.ach) return;
      var r = hard(s);
      if (s.g != null && s.g < T.ach) r.push('Проверен успех ' + fmt(s.g, 3) + ' < ' + fmt(T.ach) + ' (Правила, разд. V)');
      if (r.length) { ach.no.push({ s: s, why: r }); s.ach = { st: 'no' }; return; }
      var c = check(s);
      if (c.length) { ach.check.push({ s: s, why: c }); s.ach = { st: 'check' }; return; }
      ach.ok.push({ s: s, why: ['Проверен успех ' + fmt(s.g, 3) + ' ≥ ' + fmt(T.ach) + ' (Правила, разд. V)', 'Самото постижение не е оценено - комисията преглежда документите и презентацията', 'Съчетава се с по успех и приоритетни'].concat(orange(s)) });
    });
    ach.ok.sort(function (a, b) { return (b.s.g - a.s.g) || (a.s.ts - b.s.ts); });
    ach.ok.forEach(function (x, i) { x.s.achPlace = 1 + ach.ok.filter(function (y) { return y.s.g > x.s.g; }).length; x.s.achAppr = q.ach == null ? null : i < q.ach; x.s.ach = { st: 'ok' }; });

    /* --- По право: окончателно (с избор) --- */
    function rightView(key) {
      var v = { ok: [], choice: [], check: [], no: [] };
      students.forEach(function (s) {
        var o = s.right[key]; if (!o) return;
        if (o.st !== 'ok') { v[o.st].push({ s: s, why: o.why }); return; }
        if (key !== 'for' && choices[s.email] === 'succ' && s.succ && s.succ.st === 'ok') {
          v.choice.push({ s: s, why: o.why.concat(['Избрано: по успех (място ' + s.succ.place + ') - не получава стипендия по право']) }); return;
        }
        v.ok.push({ s: s, why: o.why });
      });
      ['ok', 'choice', 'check', 'no'].forEach(function (b) { v[b].sort(function (a, c) { return (a.s.course - c.s.course) || ((c.s.g || 0) - (a.s.g || 0)) || a.s.name.localeCompare(c.s.name, 'bg'); }); });
      return v;
    }
    var rFor = rightView('for'), rDis = rightView('dis'), rPar = rightView('par');

    /* --- Избор на стипендия --- */
    var choiceList = [];
    students.forEach(function (s) {
      if (s.choiceRight && s.succ && (s.succ.st === 'ok' || s.succ.st === 'choice')) {
        var cur = choices[s.email] || 'right';
        var warn = s.right.par && s.right.par.short ? 'Внимание: детето навършва 6 г. през семестъра - правото по право е само до края му, не 12 месеца. Стипендията по успех може да е по-изгодна.' : '';
        choiceList.push({ s: s, type: 'right', options: [['right', 'по право'], ['succ', 'по успех']], cur: cur,
          why: ['Има право по право (' + (s.right.dis && s.right.dis.st === 'ok' ? 'неравностойно положение' : 'майка/баща с дете до 6 г.') + ') - 12 месеца', 'Допуснат(а) и по успех - място ' + s.succ.place, 'Правилата позволяват по право + приоритетни, но не и по право + по успех → избира една', 'По подразбиране: по право (изплаща се 12 месеца, а по успех - 5)'].concat(warn ? [warn] : []), warn: warn });
      } else if (s.li && s.li.st === 'ok' && s.succ && (s.succ.st === 'ok' || s.succ.st === 'choice')) {
        choiceList.push({ s: s, type: 'li', options: [['succ', 'по успех'], ['li', 'ниски доходи']], cur: choices[s.email] || 'succ',
          why: ['Допуснат(а) по успех - място ' + s.succ.place, 'Допуснат(а) и за ниски доходи (доход ' + fmt(s.income) + ' €)', 'ПМС 90, чл. 4, ал. 7: стипендиите по успех и по доход се получават по избор само една', 'По подразбиране: по успех - сменете, ако студентът заяви друго'] });
      }
    });

    /* --- Какво получава всеки --- */
    students.forEach(function (s) {
      var got = [];
      if (s.right['for'] && s.right['for'].st === 'ok') got.push('по право (чуждестранни)');
      if (s.right.dis && s.right.dis.st === 'ok' && choices[s.email] !== 'succ') got.push('по право (неравностойно)');
      if (s.right.par && s.right.par.st === 'ok' && choices[s.email] !== 'succ') got.push('по право (майки/бащи)');
      if (s.succ && s.succ.st === 'ok' && s.succ.appr !== false) got.push('по успех');
      if (s.prio && s.prio.st === 'ok' && s.prio.appr !== false) got.push('приоритетни');
      if (s.liFinal === 'ok' && s.liAppr !== false) got.push('ниски доходи');
      if (s.ach && s.ach.st === 'ok' && s.achAppr !== false) got.push('значими постижения');
      s.got = got;
    });

    /* --- За проверка (извън класирането) --- */
    var review = [];
    students.forEach(function (s) {
      var items = [];
      [['succ', 'По успех'], ['prio', 'Приоритетни'], ['li', 'Ниски доходи'], ['ach', 'Значими постижения']].forEach(function (k) {
        var o = k[0] === 'li' ? s.li : s[k[0]];
        if (o && o.st === 'check') items.push(k[1] + ': ' + (o.why || []).join('; '));
      });
      ['for', 'dis', 'par'].forEach(function (k) { var o = s.right[k]; if (o && o.st === 'check') items.push('По право (' + CATNAME[k] + '): ' + o.why.join('; ')); });
      if (items.length) review.push({ s: s, why: items });
    });
    students.forEach(function (s) {
      s.flagRight = { 'for': s.dec.egn !== 'confirm' && s.right['for'] && s.right['for'].st === 'ok' && /ЕГН/.test(s.pidHint), par: s.dec.child !== 'confirm' && !!(s.right.par && s.right.par.short) };
    });

    return { succ: succ, prio: prio, prioAlt: prioAlt, li: li, ach: ach, rFor: rFor, rDis: rDis, rPar: rPar,
      choices: choiceList, review: review, mwBgn: mwBgn, quotas: q, students: students };
  }

  return { DEFAULTS: DEFAULTS, ACTIONS: ACTIONS, CATNAME: CATNAME, load: load, evaluate: evaluate, fmt: fmt, dstr: dstr };
})();
if (typeof module !== 'undefined') module.exports = CORE;
